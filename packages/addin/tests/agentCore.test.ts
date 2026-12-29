import test from 'node:test';
import assert from 'node:assert/strict';
import { formatUserMessageForWire, runAgentConversationTurn } from '../src/core/agentRunner.ts';
import { TurnLifecycleManager } from '../src/core/turnManager.ts';
import { PdfHostAdapter } from '../src/hosts/pdf/pdfAdapter.ts';
import { WordHostAdapter, parseResolveTrackedChangesArgs } from '../src/hosts/word/wordAdapter.ts';
import { ExcelHostAdapter } from '../src/hosts/excel/excelAdapter.ts';
import { PowerPointHostAdapter } from '../src/hosts/powerpoint/pptAdapter.ts';
import type { HostAdapter } from '../src/core/hostAdapter.ts';
import type { UIMessage } from '@gemini-office/shared';

const sse = (events: unknown[]) =>
  new Response(events.map((e) => `data: ${JSON.stringify(e)}\n\n`).join(''), {
    headers: { 'Content-Type': 'text/event-stream' },
  });

test('TurnLifecycleManager isolates Stop-A + Start-B so A cleanup never clears B approval or controller', async () => {
  const mgr = new TurnLifecycleManager();

  const turnA = mgr.startTurn();
  turnA.hasInFlightWrite = true;

  // User stops Turn A while A's tool is still settling in host
  const stopRes = mgr.stopActiveTurn();
  assert.equal(stopRes.stopped, true);
  assert.equal(stopRes.hadInFlightWrite, true);
  assert.equal(turnA.signal.aborted, true);

  // User immediately starts Turn B which pauses waiting for approval
  const turnB = mgr.startTurn();
  const approvalBPromise = turnB.requestApproval('call_B');

  // Now Turn A finishes in background and runs its finally cleanup
  const aWasStillActive = turnA.finish();
  assert.equal(aWasStillActive, false);

  // Turn B must still be active and resolvable!
  assert.equal(turnB.isCurrent(), true);
  assert.equal(turnB.signal.aborted, false);
  const resolved = mgr.resolveApproval('call_B', 'approve');
  assert.equal(resolved, true);
  assert.equal(await approvalBPromise, 'approve');
  assert.equal(turnB.finish(), true);
  assert.equal(mgr.isActive(), false);
});

test('formatUserMessageForWire unifies citation numbering across doc quotes and inline chat quotes', () => {
  const msg: UIMessage = {
    id: 'u1',
    role: 'user',
    text: '',
    quotes: [
      { id: 'q_doc1', host: 'word', source: 'word:p:1', label: '第2段', text: '文档第一处原文', createdAt: 1 },
      { id: 'q_doc2', host: 'word', source: 'word:p:5', label: '第6段', text: '文档第二处原文', createdAt: 2 },
      { id: 'q_chat1', host: 'word', source: 'chat:quote', label: '对话引用', text: '上轮助手回答内容', createdAt: 3 },
    ],
    segments: [
      { type: 'text', text: '请对照 ' },
      { type: 'quote', quoteId: 'q_chat1' },
      { type: 'text', text: ' 修改上述两段' },
    ],
    createdAt: 4,
  };
  const wire = formatUserMessageForWire(msg);
  const ref1Matches = wire.match(/### 引用 #1（/g) || [];
  assert.equal(ref1Matches.length, 1, `Expected single ### 引用 #1, got:\n${wire}`);
  assert.ok(wire.includes('### 引用 #2（'));
  assert.ok(wire.includes('### 引用 #3（'));
  assert.ok(wire.includes('[引用 #1]'));
  assert.ok(wire.includes('[用户操作指令]'));
});

test('Read-only boundary blocks workspace_push_artifact & undeclared tools, while PDF review does not prompt for workspace_list_artifacts', async () => {
  const origFetch = globalThis.fetch;
  try {
    // 1) Ask mode must block workspace_push_artifact and undeclared tools without prompting
    const askApprovals: string[] = [];
    let callTurn = 0;
    const dummyAdapter: HostAdapter = {
      host: 'word',
      displayName: 'Word',
      detectCapabilities: async () => [],
      getContextSnapshot: async () => ({ badge: 'doc', promptContext: 'doc' }),
      getSystemPromptAddon: () => '',
      getTools: () => [],
      describeActionPreview: (c) => c.name,
      executeTool: async (c) => ({ callId: c.id, name: c.name, ok: true }),
      navigateToCitation: async () => {},
    };
    let reply: UIMessage = { id: 'a1', role: 'assistant', text: '', createdAt: 1 };
    globalThis.fetch = (async () => {
      callTurn += 1;
      if (callTurn === 1) {
        return sse([
          {
            type: 'tool_call',
            call: {
              id: 'tc_ws',
              name: 'workspace_push_artifact',
              args: { title: 't', kind: 'text', content: 'c' },
            },
          },
          {
            type: 'tool_call',
            call: { id: 'tc_evil', name: 'undeclared_secret_tool', args: {} },
          },
          { type: 'done', finishReason: 'STOP' },
        ]);
      }
      return sse([{ type: 'text_delta', text: 'done' }, { type: 'done', finishReason: 'STOP' }]);
    }) as typeof fetch;

    await runAgentConversationTurn({
      adapter: dummyAdapter,
      providerId: 'fake',
      model: 'demo',
      thinkingLevel: 'off',
      permissionMode: 'ask',
      enableWebSearch: false,
      workspaceArtifacts: [],
      history: [{ id: 'u1', role: 'user', text: 'test', createdAt: 1 }],
      signal: new AbortController().signal,
      onAssistantUpdate: (f) => {
        reply = f(reply);
      },
      requestApproval: async (r) => {
        askApprovals.push(r.request.name);
        return 'approve';
      },
    });
    assert.equal(askApprovals.length, 0);
    assert.equal(reply.toolCalls?.length, 2);
    assert.equal(reply.toolCalls?.[0]?.status, 'error');
    assert.equal(reply.toolCalls?.[1]?.status, 'error');

    // 2) PDF adapter classifyToolCall returns undefined for common tool workspace_list_artifacts
    const pdfAdapter = new PdfHostAdapter();
    assert.equal(
      pdfAdapter.classifyToolCall({ id: '1', name: 'workspace_list_artifacts', args: {} }),
      undefined,
    );
    assert.equal(
      pdfAdapter.classifyToolCall({ id: '2', name: 'pdf_redact', args: { dryRun: true } }),
      'read',
    );
    assert.equal(
      pdfAdapter.classifyToolCall({ id: '3', name: 'pdf_redact', args: { dryRun: false } }),
      'write',
    );
  } finally {
    globalThis.fetch = origFetch;
  }
});

test('Word resolve_tracked_changes requires explicit scope="all" when unfiltered and rejects unknown actions', () => {
  assert.equal(parseResolveTrackedChangesArgs({ action: 'reject', containsText: 'abc' }).ok, true);
  assert.equal(parseResolveTrackedChangesArgs({ action: 'accept' }).ok, false);
  assert.equal(parseResolveTrackedChangesArgs({ action: 'accept', scope: 'all' }).ok, true);
  assert.equal(parseResolveTrackedChangesArgs({ action: 'unknown' }).ok, false);
  assert.equal(parseResolveTrackedChangesArgs({ _raw: '{"action":"rej' }).ok, false);
});

test('Word getContextSnapshot avoids full-body text loads and refreshes manually edited headings immediately', async () => {
  const loadedProps: string[] = [];
  const headingPara = {
    style: 'Heading 1',
    text: 'Chapter 1 Introduction',
    load: (p: string) => loadedProps.push(`h:${p}`),
  };
  const bodyPara = {
    style: 'Normal',
    text: 'Body paragraph text',
    load: (p: string) => loadedProps.push(`b:${p}`),
  };
  (globalThis as Record<string, unknown>).Office = {
    context: {
      document: { url: 'C:\\docs\\paper.docx' },
      requirements: { isSetSupported: () => false },
    },
  };
  (globalThis as Record<string, unknown>).Word = {
    run: async (fn: (ctx: unknown) => Promise<unknown>) =>
      fn({
        document: {
          body: {
            paragraphs: {
              load: (p: string) => loadedProps.push(`paras:${p}`),
              items: [headingPara, bodyPara, bodyPara],
            },
            tables: { load: () => {}, items: [] },
          },
          getSelection: () => ({ load: () => {}, text: '' }),
        },
        sync: async () => {},
      }),
  };
  try {
    const adapter = new WordHostAdapter();
    const s1 = await adapter.getContextSnapshot();
    assert.ok(s1.promptContext.includes('Chapter 1 Introduction'));
    // Must load only items/style across paragraphs, NEVER items/text for all body paragraphs!
    assert.equal(loadedProps.includes('paras:items/style'), true);
    assert.equal(loadedProps.includes('paras:items/text,items/style'), false);
    assert.equal(loadedProps.some((p) => p.startsWith('b:')), false);

    // Manually editing heading text without changing paragraph count must show up immediately
    headingPara.text = 'Chapter 1 Revised Title';
    const s2 = await adapter.getContextSnapshot();
    assert.ok(s2.promptContext.includes('Chapter 1 Revised Title'));
    assert.equal(s2.promptContext.includes('Chapter 1 Introduction'), false);
    assert.equal(loadedProps.some((p) => p.startsWith('b:')), false);
  } finally {
    delete (globalThis as Record<string, unknown>).Word;
    delete (globalThis as Record<string, unknown>).Office;
  }
});

test('Excel 21st write tracks monotonic sequence boundary even when undo depth stays capped at 20', async () => {
  const range = {
    address: 'Sheet1!A1:A1',
    formulas: [['v0']] as unknown[][],
    numberFormat: [['General']],
    format: { autofitColumns: () => {} },
    rowIndex: 0,
    columnIndex: 0,
    load: () => {},
    get values() {
      return this.formulas;
    },
    getResizedRange() {
      return this;
    },
  };
  const ws = { name: 'Sheet1', load: () => {}, getRange: () => range };
  (globalThis as Record<string, unknown>).Excel = {
    CalculationType: { recalculate: 1 },
    run: async (fn: (ctx: unknown) => Promise<unknown>) =>
      fn({
        workbook: {
          worksheets: { getActiveWorksheet: () => ws, getItem: () => ws },
        },
        application: { calculate: () => {} },
        sync: async () => {},
      }),
  };
  try {
    const adapter = new ExcelHostAdapter();
    for (let i = 1; i <= 20; i++) {
      const r = await adapter.executeTool({
        id: `w${i}`,
        name: 'excel_write_range',
        args: { startCell: 'A1', data: [[`v${i}`]] },
      });
      assert.equal(r.ok, true);
    }
    assert.equal(adapter.getUndoDepth(), 20);
    const seqBefore21 = adapter.getMutationSequence();
    assert.equal(seqBefore21, 20);

    // 21st write keeps depth at 20, yet sequence advances to 21 and turn summary reports 1!
    const r21 = await adapter.executeTool({
      id: 'w21',
      name: 'excel_write_range',
      args: { startCell: 'A1', data: [['v21']] },
    });
    assert.equal(r21.ok, true);
    assert.equal(adapter.getUndoDepth(), 20);
    assert.equal(adapter.getMutationSequence(), 21);
    const summary = adapter.getTurnUndoSummary(seqBefore21);
    assert.equal(summary.count, 1);

    const rb = await adapter.undoSinceSequence(seqBefore21);
    assert.equal(rb.ok, true);
    assert.equal(rb.undoneCount, 1);
    assert.equal(range.formulas[0]?.[0], 'v20');
  } finally {
    delete (globalThis as Record<string, unknown>).Excel;
  }
});

test('AgentRunner stops host write when target lock drifts during approval', async () => {
  const origFetch = globalThis.fetch;
  let writes = 0;
  let activeDoc = 'A.pdf';
  const adapter: HostAdapter = {
    host: 'pdf',
    displayName: 'PDF',
    detectCapabilities: async () => [],
    getContextSnapshot: async () => ({ badge: activeDoc, promptContext: activeDoc }),
    getSystemPromptAddon: () => '',
    getTools: () => [
      {
        name: 'pdf_rotate_demo',
        description: 'rotate',
        category: 'write',
        host: 'pdf',
        parameters: { type: 'object', properties: {} },
      },
    ],
    describeActionPreview: () => 'rotate',
    captureTargetLock: async () => ({ targetId: activeDoc, version: 'v1', label: activeDoc }),
    verifyTargetLock: async (lock) =>
      lock.targetId === activeDoc
        ? { ok: true }
        : { ok: false, reason: `目标文档已从 ${lock.label} 切换为 ${activeDoc}` },
    executeTool: async (c) => {
      writes += 1;
      return { callId: c.id, name: c.name, ok: true };
    },
    navigateToCitation: async () => {},
  };

  let turn = 0;
  let reply: UIMessage = { id: 'a1', role: 'assistant', text: '', createdAt: 1 };
  globalThis.fetch = (async () => {
    turn += 1;
    if (turn === 1) {
      return sse([
        { type: 'tool_call', call: { id: 'c1', name: 'pdf_rotate_demo', args: {} } },
        { type: 'done', finishReason: 'STOP' },
      ]);
    }
    return sse([{ type: 'text_delta', text: 'stopped' }, { type: 'done', finishReason: 'STOP' }]);
  }) as typeof fetch;

  try {
    await runAgentConversationTurn({
      adapter,
      providerId: 'fake',
      model: 'demo',
      thinkingLevel: 'off',
      permissionMode: 'review',
      enableWebSearch: false,
      workspaceArtifacts: [],
      history: [{ id: 'u1', role: 'user', text: 'rotate', createdAt: 1 }],
      signal: new AbortController().signal,
      onAssistantUpdate: (f) => {
        reply = f(reply);
      },
      requestApproval: async () => {
        // User switches active PDF while approval card is open!
        activeDoc = 'B.pdf';
        return 'approve';
      },
    });
    assert.equal(writes, 0);
    assert.equal(reply.toolCalls?.[0]?.status, 'error');
    assert.match(reply.toolCalls?.[0]?.result?.error || '', /切换/);
  } finally {
    globalThis.fetch = origFetch;
  }
});

test('Excel mixed row & column visibility restores exact per-unit states across interleaved ranges', async () => {
  const rowState: Record<number, boolean> = { 5: true, 6: false, 7: false, 8: true, 9: false };
  const colState: Record<string, boolean> = { B: false, C: true, D: false };
  const colLetters = ['A', 'B', 'C', 'D', 'E'];

  const makeRange = (addr: string) => {
    const rowMatch = /^(\d+):(\d+)$/.exec(addr);
    if (rowMatch) {
      const s = Number(rowMatch[1]);
      const e = Number(rowMatch[2]);
      return {
        load: () => {},
        get rowHidden() {
          // Simulate real Desktop Excel returning first-row boolean on multi-row mixed ranges!
          return Boolean(rowState[s]);
        },
        set rowHidden(v: boolean) {
          for (let r = s; r <= e; r++) rowState[r] = v;
        },
      };
    }
    const colMatch = /^([A-Z]+):([A-Z]+)$/.exec(addr);
    if (colMatch) {
      const si = colLetters.indexOf(colMatch[1]!);
      const ei = colLetters.indexOf(colMatch[2]!);
      return {
        load: () => {},
        get columnHidden() {
          const vals: boolean[] = [];
          for (let i = si; i <= ei; i++) vals.push(Boolean(colState[colLetters[i]!]));
          return vals.every((v) => v === vals[0]) ? vals[0]! : null;
        },
        set columnHidden(v: boolean) {
          for (let i = si; i <= ei; i++) colState[colLetters[i]!] = v;
        },
      };
    }
    throw new Error(`unexpected addr ${addr}`);
  };

  const ws = { id: '{sheet-guid-1}', name: 'Sheet1', load: () => {}, getRange: makeRange };
  const worksheets = {
    items: [ws],
    load: () => {},
    getActiveWorksheet: () => ws,
    getItem: () => ws,
  };
  (globalThis as Record<string, unknown>).Excel = {
    run: async (fn: (ctx: unknown) => Promise<unknown>) =>
      fn({ workbook: { worksheets }, application: { calculate: () => {} }, sync: async () => {} }),
  };

  try {
    const adapter = new ExcelHostAdapter();
    // Hide interleaved rows 5..9 then undo -> must restore exact [true, false, false, true, false]
    const rHide = await adapter.executeTool({
      id: 'h1',
      name: 'excel_modify_rows_cols',
      args: { action: 'hide', target: 'row', start: '5', count: 5 },
    });
    assert.equal(rHide.ok, true);
    assert.deepEqual([rowState[5], rowState[6], rowState[7], rowState[8], rowState[9]], [true, true, true, true, true]);
    const rUndo = await adapter.undoLastMutation();
    assert.equal(rUndo.ok, true, rUndo.message);
    assert.deepEqual([rowState[5], rowState[6], rowState[7], rowState[8], rowState[9]], [true, false, false, true, false]);

    // Hide mixed columns B..D then undo -> must restore exact [false, true, false]
    const cHide = await adapter.executeTool({
      id: 'h2',
      name: 'excel_modify_rows_cols',
      args: { action: 'hide', target: 'column', start: 'B', count: 3 },
    });
    assert.equal(cHide.ok, true);
    assert.deepEqual([colState.B, colState.C, colState.D], [true, true, true]);
    const cUndo = await adapter.undoLastMutation();
    assert.equal(cUndo.ok, true, cUndo.message);
    assert.deepEqual([colState.B, colState.C, colState.D], [false, true, false]);
  } finally {
    delete (globalThis as Record<string, unknown>).Excel;
  }
});

test('Excel post-write audit failure marks pending_verification and worksheet ID survives rename on undo', async () => {
  let syncs = 0;
  let throwOnSync = 3; // sync 1: pre-load, sync 2: commit write, sync 3: post-write audit
  const rangeA = {
    address: 'SheetA!A1',
    rowIndex: 0,
    columnIndex: 0,
    formulas: [['origA']] as unknown[][],
    numberFormat: [['General']],
    format: { autofitColumns: () => {} },
    load: () => {},
    get values() {
      return this.formulas;
    },
    getResizedRange() {
      return this;
    },
  };
  const rangeB = {
    address: 'SheetB!A1',
    rowIndex: 0,
    columnIndex: 0,
    formulas: [['origB']] as unknown[][],
    numberFormat: [['General']],
    format: { autofitColumns: () => {} },
    load: () => {},
    get values() {
      return this.formulas;
    },
    getResizedRange() {
      return this;
    },
  };
  const wsA = { id: '{GUID-A}', name: 'SheetA', load: () => {}, getRange: () => rangeA };
  const wsB = { id: '{GUID-B}', name: 'SheetB', load: () => {}, getRange: () => rangeB };
  const sheets = [wsA, wsB];
  const worksheets = {
    items: sheets,
    load: () => {},
    getActiveWorksheet: () => wsA,
    getItem: (name: string) => {
      const hit = sheets.find((s) => s.name === name);
      if (!hit) throw new Error('missing ' + name);
      return hit;
    },
  };
  (globalThis as Record<string, unknown>).Excel = {
    CalculationType: { recalculate: 1 },
    run: async (fn: (ctx: unknown) => Promise<unknown>) =>
      fn({
        workbook: { worksheets },
        application: { calculate: () => {} },
        sync: async () => {
          if (++syncs === throwOnSync) throw new Error('audit timeout');
        },
      }),
  };

  try {
    const adapter = new ExcelHostAdapter();
    const res = await adapter.executeTool({
      id: 'w1',
      name: 'excel_write_range',
      args: { startCell: 'A1', data: [['updatedA']], autoFitColumns: false },
    });
    assert.equal(res.ok, true);
    assert.equal(rangeA.formulas[0]?.[0], 'updatedA');
    assert.equal((res.output as Record<string, unknown>).verificationStatus, 'pending_verification');
    assert.match(res.summary || '', /待核验/);
    assert.equal(adapter.getUndoDepth(), 1);

    // Rename SheetA -> SheetA-old, and reuse 'SheetA' on wsB! Undo must follow wsA's GUID!
    throwOnSync = 0;
    wsA.name = 'SheetA-old';
    wsB.name = 'SheetA';
    const rb = await adapter.undoLastMutation();
    assert.equal(rb.ok, true, rb.message);
    assert.equal(rangeA.formulas[0]?.[0], 'origA');
    assert.equal(rangeB.formulas[0]?.[0], 'origB');
  } finally {
    delete (globalThis as Record<string, unknown>).Excel;
  }
});

test('PowerPoint added-shape deletes cleanly when host supports shape.delete()', async () => {
  (globalThis as Record<string, unknown>).Office = {
    context: {
      document: { url: 'D:/Deck.pptx' },
      requirements: { isSetSupported: () => true },
    },
  };
  const shapes: Array<Record<string, unknown>> = [];
  const makeShape = (id: string, text: string) => {
    const sh: Record<string, unknown> = {
      id,
      name: `Box-${id}`,
      type: 'TextBox',
      load: () => {},
      textFrame: {
        load: () => {},
        hasText: true,
        textRange: { text, font: { load: () => {} }, load: () => {} },
      },
      delete() {
        const idx = shapes.indexOf(sh);
        if (idx >= 0) shapes.splice(idx, 1);
      },
    };
    return sh;
  };
  shapes.push(makeShape('title1', 'Old Title'));
  const slide = {
    id: 'S1',
    load: () => {},
    shapes: {
      items: shapes,
      load: () => {},
      getItem: (id: string) => {
        const hit = shapes.find((s) => s.id === id);
        if (!hit) throw new Error('missing ' + id);
        return hit;
      },
      addTextBox: (text: string) => {
        const created = makeShape(`added-${shapes.length}`, text);
        shapes.push(created);
        return created;
      },
    },
  };
  (globalThis as Record<string, unknown>).PowerPoint = {
    run: async (fn: (ctx: unknown) => Promise<unknown>) =>
      fn({
        presentation: {
          slides: { items: [slide], load: () => {}, getItem: () => slide },
          getSelectedSlides: () => ({ items: [slide], load: () => {} }),
        },
        sync: async () => {},
      }),
  };

  try {
    const adapter = new PowerPointHostAdapter();
    const startSeq = adapter.getMutationSequence();
    assert.equal(
      (await adapter.executeTool({
        id: 'p1',
        name: 'ppt_update_shape_text',
        args: { slideIndex: 1, shapeId: 'title1', text: 'New Title' },
      })).ok,
      true,
    );
    assert.equal(
      (await adapter.executeTool({
        id: 'p2',
        name: 'ppt_add_shape',
        args: { slideIndex: 1, text: 'Extra Box', left: 10, top: 10, width: 100, height: 30 },
      })).ok,
      true,
    );
    assert.equal(shapes.length, 2);
    assert.equal(adapter.getTurnUndoSummary(startSeq).count, 2);

    const rb = await adapter.undoSinceSequence(startSeq);
    assert.equal(rb.ok, true, rb.message);
    assert.equal(rb.undoneCount, 2);
    assert.equal(shapes.length, 1);
    assert.equal(
      ((shapes[0]!.textFrame as Record<string, unknown>).textRange as Record<string, unknown>).text,
      'Old Title',
    );
  } finally {
    delete (globalThis as Record<string, unknown>).PowerPoint;
    delete (globalThis as Record<string, unknown>).Office;
  }
});
