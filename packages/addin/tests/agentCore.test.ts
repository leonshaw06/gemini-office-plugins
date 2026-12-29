import test from 'node:test';
import assert from 'node:assert/strict';
import { formatUserMessageForWire, runAgentConversationTurn } from '../src/core/agentRunner.ts';
import { TurnLifecycleManager } from '../src/core/turnManager.ts';
import {
  PdfDocumentSessionManager,
  createEmptyPdfSession,
  isSamePdfDocument,
  type PdfSessionSnapshot,
} from '../src/core/pdfSessionManager.ts';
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

test('Review 9855477 Issue 05 & 23: PowerPoint undo blocks overwriting manual text/format/replaced-shape edits and rejects missing text', async () => {
  (globalThis as Record<string, unknown>).Office = {
    context: {
      document: { url: 'D:/Course/Lesson1.pptx' },
      requirements: { isSetSupported: () => true },
    },
  };
  let shapes: Array<Record<string, unknown>> = [];
  const makeShape = (id: string, name: string, text: string) => ({
    id,
    name,
    type: 'TextBox',
    load: () => {},
    textFrame: {
      load: () => {},
      hasText: true,
      textRange: {
        text,
        load: () => {},
        font: { name: 'Arial', size: 18, bold: false, italic: false, color: '#000000', load: () => {} },
      },
    },
  });
  shapes.push(makeShape('3', 'Title 3', 'Original Text'));
  const slide = {
    id: 'S1',
    load: () => {},
    shapes: {
      get items() {
        return shapes;
      },
      load: () => {},
      getItem: (id: string) => {
        const hit = shapes.find((s) => s.id === id);
        if (!hit) throw new Error('missing ' + id);
        return hit;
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
    // Issue 23: direct adapter call missing text must fail without wiping shape
    const badCall = await adapter.executeTool({
      id: 'p_bad',
      name: 'ppt_update_shape_text',
      args: { slideIndex: 1, shapeId: '3' },
    });
    assert.equal(badCall.ok, false);
    assert.equal(
      ((shapes[0]!.textFrame as Record<string, unknown>).textRange as Record<string, unknown>).text,
      'Original Text',
    );

    // AI updates text
    const okWrite = await adapter.executeTool({
      id: 'p_ok',
      name: 'ppt_update_shape_text',
      args: { slideIndex: 1, shapeId: '3', text: 'AI Draft Text' },
    });
    assert.equal(okWrite.ok, true);
    assert.equal(adapter.getUndoDepth(), 1);

    // 1) User manually edits text after AI -> undo must detect conflict, preserve user text, keep stack top!
    const tr = (shapes[0]!.textFrame as Record<string, unknown>).textRange as Record<string, unknown>;
    tr.text = 'User Manual Edit';
    const conflictText = await adapter.undoLastMutation();
    assert.equal(conflictText.ok, false);
    assert.equal(tr.text, 'User Manual Edit');
    assert.equal(adapter.getUndoDepth(), 1);

    // 2) Restore AI text, then user adds new bold formatting -> undo must detect conflict and keep stack top!
    tr.text = 'AI Draft Text';
    (tr.font as Record<string, unknown>).bold = true;
    const conflictFmt = await adapter.undoLastMutation();
    assert.equal(conflictFmt.ok, false);
    assert.equal((tr.font as Record<string, unknown>).bold, true);
    assert.equal(adapter.getUndoDepth(), 1);

    // 3) Shape replaced by another shape with SAME name but DIFFERENT ID -> must refuse to overwrite
    shapes = [makeShape('99', 'Title 3', 'AI Draft Text')];
    const conflictId = await adapter.undoLastMutation();
    assert.equal(conflictId.ok, false);
    assert.equal(adapter.getUndoDepth(), 1);

    // 4) Restore original shape matching AI post-write state -> normal undo succeeds!
    shapes = [makeShape('3', 'Title 3', 'AI Draft Text')];
    const okUndo = await adapter.undoLastMutation();
    assert.equal(okUndo.ok, true, okUndo.message);
    assert.equal(
      ((shapes[0]!.textFrame as Record<string, unknown>).textRange as Record<string, unknown>).text,
      'Original Text',
    );
    assert.equal(adapter.getUndoDepth(), 0);
  } finally {
    delete (globalThis as Record<string, unknown>).PowerPoint;
    delete (globalThis as Record<string, unknown>).Office;
  }
});

test('Review 9855477 Excel fixes: Issues 10, 11, 13, 14, 18, 19, 20', async () => {
  // Build rich multi-sheet mock Excel host
  interface CellState {
    value: unknown;
    formula: unknown;
    valueType: string;
    numberFormat: string;
  }
  const makeGridSheet = (id: string, name: string, rows: number, cols: number) => {
    const grid: CellState[][] = Array.from({ length: rows }, () =>
      Array.from({ length: cols }, () => ({
        value: '',
        formula: '',
        valueType: 'Empty',
        numberFormat: 'General',
      })),
    );
    const makeRange = (r0: number, c0: number, rCnt: number, cCnt: number) => {
      const colLetter = (idx: number) => {
        let n = idx + 1;
        let s = '';
        while (n > 0) {
          const rem = (n - 1) % 26;
          s = String.fromCharCode(65 + rem) + s;
          n = Math.floor((n - 1) / 26);
        }
        return s;
      };
      const quotedName = /[\s!']/.test(name) ? `'${name.replace(/'/g, "''")}'` : name;
      const startRef = `${colLetter(c0)}${r0 + 1}`;
      const endRef = `${colLetter(c0 + cCnt - 1)}${r0 + rCnt}`;
      const localRef = rCnt === 1 && cCnt === 1 ? startRef : `${startRef}:${endRef}`;
      return {
        isNullObject: false,
        address: `${quotedName}!${localRef}`,
        rowIndex: r0,
        columnIndex: c0,
        rowCount: rCnt,
        columnCount: cCnt,
        format: { autofitColumns: () => {} },
        load: () => {},
        get values() {
          return Array.from({ length: rCnt }, (_, r) =>
            Array.from({ length: cCnt }, (_, c) => grid[r0 + r]?.[c0 + c]?.value ?? ''),
          );
        },
        get formulas() {
          return Array.from({ length: rCnt }, (_, r) =>
            Array.from({ length: cCnt }, (_, c) => grid[r0 + r]?.[c0 + c]?.formula ?? ''),
          );
        },
        set formulas(mat: unknown[][]) {
          for (let r = 0; r < mat.length; r++) {
            for (let c = 0; c < (mat[r]?.length ?? 0); c++) {
              const cell = grid[r0 + r]?.[c0 + c];
              if (cell) {
                cell.formula = mat[r]![c];
                cell.value = mat[r]![c];
                cell.valueType = typeof mat[r]![c] === 'number' ? 'Double' : 'String';
              }
            }
          }
        },
        get valueTypes() {
          return Array.from({ length: rCnt }, (_, r) =>
            Array.from({ length: cCnt }, (_, c) => grid[r0 + r]?.[c0 + c]?.valueType ?? 'Empty'),
          );
        },
        get numberFormat() {
          return Array.from({ length: rCnt }, (_, r) =>
            Array.from({ length: cCnt }, (_, c) => grid[r0 + r]?.[c0 + c]?.numberFormat ?? 'General'),
          );
        },
        set numberFormat(mat: string[][]) {
          for (let r = 0; r < mat.length; r++) {
            for (let c = 0; c < (mat[r]?.length ?? 0); c++) {
              const cell = grid[r0 + r]?.[c0 + c];
              if (cell) cell.numberFormat = mat[r]![c]!;
            }
          }
        },
        getCell(dr: number, dc: number) {
          return makeRange(r0 + dr, c0 + dc, 1, 1);
        },
        getResizedRange(dr: number, dc: number) {
          return makeRange(r0, c0, rCnt + dr, cCnt + dc);
        },
        getDirectPrecedents() {
          if (depMode === 'throw') throw new Error('Simulated Host API failure');
          const err = new Error('ItemNotFound') as Error & { code: string };
          err.code = 'ItemNotFound';
          throw err;
        },
        getDirectDependents() {
          if (depMode === 'throw') throw new Error('Simulated Host API failure');
          const err = new Error('ItemNotFound') as Error & { code: string };
          err.code = 'ItemNotFound';
          throw err;
        },
      };
    };

    const parseLocal = (addr: string) => {
      if (addr.includes('!')) throw new Error(`Invalid local address with bang: ${addr}`);
      const [a, b] = addr.split(':');
      const parseCell = (tok: string) => {
        const m = /^([A-Z]+)(\d+)$/i.exec(tok.trim());
        if (!m) throw new Error(`Invalid cell: ${tok}`);
        let col = 0;
        for (const ch of m[1]!.toUpperCase()) col = col * 26 + (ch.charCodeAt(0) - 64);
        return { r: Number(m[2]) - 1, c: col - 1 };
      };
      const s = parseCell(a!);
      const e = b ? parseCell(b) : s;
      return { r0: s.r, c0: s.c, rCnt: e.r - s.r + 1, cCnt: e.c - s.c + 1 };
    };

    return {
      id,
      name,
      grid,
      load: () => {},
      getRange: (addr: string) => {
        const { r0, c0, rCnt, cCnt } = parseLocal(addr);
        return makeRange(r0, c0, rCnt, cCnt);
      },
      getUsedRangeOrNullObject: () => makeRange(0, 0, rows, cols),
    };
  };

  let depMode: 'none' | 'throw' = 'none';
  const wsBang = makeGridSheet('ID_BANG', '2026 Q4! 汇总', 10, 10);
  wsBang.grid[1]![2] = { value: 100, formula: 100, valueType: 'Double', numberFormat: 'General' }; // C2
  wsBang.grid[0]![0] = { value: 'Sheet1-A1', formula: 'Sheet1-A1', valueType: 'String', numberFormat: '@' };

  const wsBig = makeGridSheet('ID_BIG', '数据主表', 2005, 65);
  wsBig.grid[0]![0] = { value: 'Sheet2-A1', formula: 'Sheet2-A1', valueType: 'String', numberFormat: '¥#,##0.00' };
  wsBig.grid[2]![3] = { value: '#DIV/0!', formula: '=1/0', valueType: 'Error', numberFormat: 'General' }; // D3 real error
  wsBig.grid[3]![3] = { value: '#N/A', formula: '#N/A', valueType: 'String', numberFormat: '@' }; // D4 plain text #N/A
  wsBig.grid[500]![2] = { value: '#DIV/0!', formula: '=1/0', valueType: 'Error', numberFormat: 'General' }; // C501 beyond row 500
  wsBig.grid[0]![50] = { value: '#NAME?', formula: '=BADFN()', valueType: 'Error', numberFormat: 'General' }; // AY1 beyond col 50
  wsBig.grid[2000]![0] = { value: 'R2001', formula: 'R2001', valueType: 'String', numberFormat: 'General' }; // A2001 beyond row 2000
  wsBig.grid[0]![60] = { value: 'COL61_HIT', formula: 'COL61_HIT', valueType: 'String', numberFormat: 'General' }; // BI1 beyond col 60

  const sheets = [wsBang, wsBig];
  (globalThis as Record<string, unknown>).Excel = {
    CalculationType: { recalculate: 1 },
    run: async (fn: (ctx: unknown) => Promise<unknown>) =>
      fn({
        workbook: {
          worksheets: {
            items: sheets,
            load: () => {},
            getActiveWorksheet: () => wsBang,
            getItem: (n: string) => {
              const hit = sheets.find((s) => s.name === n);
              if (!hit) throw new Error(`Sheet not found: ${n}`);
              return hit;
            },
          },
        },
        application: { calculate: () => {} },
        sync: async () => {},
      }),
  };

  try {
    const adapter = new ExcelHostAdapter();

    // Issue 20: startCell tail validation rejects A1:XFE9999999 and dimension mismatch
    assert.equal(
      adapter.validateToolCall({
        id: 'v1',
        name: 'excel_write_range',
        args: { startCell: 'A1:XFE9999999', data: [[1]] },
      }).ok,
      false,
    );
    assert.equal(
      adapter.validateToolCall({
        id: 'v2',
        name: 'excel_write_range',
        args: { startCell: 'A1:B2', data: [[1]] },
      }).ok,
      false,
    );
    assert.equal(
      adapter.validateToolCall({
        id: 'v3',
        name: 'excel_write_range',
        args: { startCell: 'XFD1048576', data: [[1]] },
      }).ok,
      true,
    );

    // Issue 10 & Issue 14: Sheet name containing '!' writes and undoes cleanly WITHOUT clobbering user's format
    const w1 = await adapter.executeTool({
      id: 'x10',
      name: 'excel_write_range',
      args: { sheetName: '2026 Q4! 汇总', startCell: 'C2', data: [[250]], autoFitColumns: false },
    });
    assert.equal(w1.ok, true);
    assert.equal(wsBang.grid[1]![2]!.value, 250);
    // User manually changes C2's numberFormat to 0.0000%
    wsBang.grid[1]![2]!.numberFormat = '0.0000%';
    const u1 = await adapter.undoLastMutation();
    assert.equal(u1.ok, true, u1.message);
    assert.equal(wsBang.grid[1]![2]!.value, 100);
    assert.equal(wsBang.grid[1]![2]!.numberFormat, '0.0000%', 'User numberFormat must survive value-only undo!');

    // Issue 11 & Issue 18: Cross-sheet read returns actual resolved sheetName AND matching numberFormat matrix
    const rCross = await adapter.executeTool({
      id: 'x11',
      name: 'excel_read_range',
      args: { address: "'数据主表'!A1:A1" },
    });
    assert.equal(rCross.ok, true);
    const rOut = rCross.output as { sheetName: string; values: unknown[][]; numberFormat: string[][] };
    assert.equal(rOut.sheetName, '数据主表');
    assert.equal(rOut.values[0]?.[0], 'Sheet2-A1');
    assert.equal(rOut.numberFormat[0]?.[0], '¥#,##0.00');

    // Issue 13 & Issue 19: scan_errors rejects missing sheet, finds C501 & AY1, ignores plain-text #N/A!
    const badScan = await adapter.executeTool({
      id: 'x13_missing',
      name: 'excel_scan_errors',
      args: { sheetName: 'NonExistentSheet' },
    });
    assert.equal(badScan.ok, false);

    const fullScan = await adapter.executeTool({
      id: 'x13_full',
      name: 'excel_scan_errors',
      args: { sheetName: '数据主表' },
    });
    assert.equal(fullScan.ok, true);
    const scanOut = fullScan.output as {
      errorCount: number;
      scanComplete: boolean;
      errors: Array<{ cell: string; error: string }>;
    };
    assert.equal(scanOut.scanComplete, true);
    assert.deepEqual(
      scanOut.errors.map((e) => e.cell).sort(),
      ['AY1', 'C501', 'D3'],
      'Must detect D3, C501, AY1 while NOT flagging plain-text D4 #N/A',
    );

    // Partial scan (maxScanRows=100) must report scanComplete=false & truncated=true
    const partialScan = await adapter.executeTool({
      id: 'x13_partial',
      name: 'excel_scan_errors',
      args: { sheetName: '数据主表', maxScanRows: 100 },
    });
    assert.equal(partialScan.ok, true);
    assert.equal((partialScan.output as { scanComplete: boolean }).scanComplete, false);
    assert.equal((partialScan.output as { truncated: boolean }).truncated, true);

    // Issue 13: find_cells finds A2001 and BI1 via chunking
    const find2001 = await adapter.executeTool({
      id: 'x13_find1',
      name: 'excel_find_cells',
      args: { sheetName: '数据主表', query: 'R2001' },
    });
    assert.equal(find2001.ok, true);
    assert.equal((find2001.output as { scanComplete: boolean }).scanComplete, true);
    assert.equal((find2001.output as { matches: Array<{ cell: string }> }).matches[0]?.cell, 'A2001');

    const findCol61 = await adapter.executeTool({
      id: 'x13_find2',
      name: 'excel_find_cells',
      args: { sheetName: '数据主表', query: 'COL61_HIT' },
    });
    assert.equal(findCol61.ok, true);
    assert.equal((findCol61.output as { matches: Array<{ cell: string }> }).matches[0]?.cell, 'BI1');

    // Issue 19: trace_dependencies distinguishes ItemNotFound (0 deps) from host API failure (unavailable)
    depMode = 'none';
    const depOk = await adapter.executeTool({
      id: 'x19_ok',
      name: 'excel_trace_dependencies',
      args: { sheetName: '数据主表', cellAddress: 'A1' },
    });
    assert.equal(depOk.ok, true);
    assert.equal((depOk.output as { status: string }).status, 'ok');

    depMode = 'throw';
    const depFail = await adapter.executeTool({
      id: 'x19_fail',
      name: 'excel_trace_dependencies',
      args: { sheetName: '数据主表', cellAddress: 'A1' },
    });
    assert.equal(depFail.ok, false);
    assert.equal((depFail.output as { status: string }).status, 'unavailable');
    assert.equal((depFail.output as { precedentsStatus: string }).precedentsStatus, 'unavailable');
  } finally {
    delete (globalThis as Record<string, unknown>).Excel;
  }
});

test('Review 9855477 Issue 09 & 21: Word adapter preserves OMML fractions on read and blocks plain-text formula overwrite', async () => {
  const mathOoxml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
  <pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">
    <pkg:xmlData>
      <wx:document xmlns:wx="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                   xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
        <wx:body>
          <wx:p>
            <wx:r><wx:t>建立逆深度（</wx:t></wx:r>
            <m:oMath><m:f><m:num><m:r><m:t>1</m:t></m:r></m:num><m:den><m:r><m:t>z</m:t></m:r></m:den></m:f></m:oMath>
            <wx:r><wx:t>）模型</wx:t></wx:r>
            <wx:ins wx:id="1"><wx:r><wx:t>并测试</wx:t></wx:r></wx:ins>
          </wx:p>
        </wx:body>
      </wx:document>
    </pkg:xmlData>
  </pkg:part>
</pkg:package>`;

  let insertedTextCalled = false;
  const mockRange = {
    text: '建立逆深度（1/z）模型并测试',
    load: () => {},
    getOoxml: () => ({ value: mathOoxml }),
    getTrackedChanges: () => ({
      items: [{ type: 'Added', text: '并测试' }],
      load: () => {},
      getFirstOrNullObject: () => ({ isNullObject: false, load: () => {} }),
    }),
    inlinePictures: { getFirstOrNullObject: () => ({ isNullObject: true, load: () => {} }) },
    insertText: () => {
      insertedTextCalled = true;
    },
    search: () => ({ items: [], load: () => {} }),
  };
  const mockPara = {
    text: '建立逆深度（1/z）模型并测试',
    style: 'Normal',
    isListItem: false,
    load: () => {},
    getOoxml: () => ({ value: mathOoxml }),
    getRange: () => mockRange,
    getTrackedChanges: () => ({
      items: [{ type: 'Added', text: '并测试' }],
      load: () => {},
    }),
    inlinePictures: { getFirstOrNullObject: () => ({ isNullObject: true, load: () => {} }) },
  };
  (globalThis as Record<string, unknown>).Office = {
    context: {
      document: { url: 'D:/report.docx' },
      requirements: { isSetSupported: (_set: string, ver: string) => ver === '1.6' || ver === '1.4' },
    },
  };
  (globalThis as Record<string, unknown>).Word = {
    RangeLocation: { content: 'Content', whole: 'Whole' },
    InsertLocation: { replace: 'Replace', after: 'After', before: 'Before' },
    ChangeTrackingMode: { trackAll: 'TrackAll', off: 'Off' },
    run: async (fn: (ctx: unknown) => Promise<unknown>) =>
      fn({
        document: {
          changeTrackingMode: 'Off',
          load: () => {},
          body: {
            paragraphs: { items: [mockPara], load: () => {} },
            getTrackedChanges: () => ({
              getFirstOrNullObject: () => ({ isNullObject: false, load: () => {} }),
            }),
          },
          getSelection: () => ({
            ...mockRange,
            paragraphs: { items: [mockPara], load: () => {} },
          }),
        },
        sync: async () => {},
      }),
  };

  try {
    const adapter = new WordHostAdapter();
    const readRes = await adapter.executeTool({
      id: 'w_read',
      name: 'word_read_paragraphs',
      args: { startIndex: 0, count: 5 },
    });
    assert.equal(readRes.ok, true);
    const paras = (readRes.output as { paragraphs: Array<{ text: string; hasMath?: boolean; mathObjects?: Array<{ linearizedText: string }> }> }).paragraphs;
    assert.ok(paras[0]!.text.includes('1/z'));
    assert.ok(!paras[0]!.text.includes('1z'));
    assert.equal(paras[0]!.hasMath, true);
    assert.equal(paras[0]!.mathObjects?.[0]?.linearizedText, '1/z');

    // Attempting to overwrite the formula via replace_selection must be blocked!
    const badOverwrite = await adapter.executeTool({
      id: 'w_bad_edit',
      name: 'word_propose_edit',
      args: { operation: 'replace_selection', newText: '完全用纯文本重写整段' },
    });
    assert.equal(badOverwrite.ok, false);
    assert.match(badOverwrite.error || '', /OMML|公式/);
    assert.equal(insertedTextCalled, false);
  } finally {
    delete (globalThis as Record<string, unknown>).Word;
    delete (globalThis as Record<string, unknown>).Office;
  }
});

test('Review 9855477 PdfHostAdapter validateToolCall & direct executeTool reject bad inputs (Issues 01-04, 23-24)', async () => {
  const adapter = new PdfHostAdapter();
  const invalidCalls = [
    { id: '1', name: 'pdf_delete_annotations', args: { annotIds: ['   '], page: 1 } },
    { id: '2', name: 'pdf_delete_annotations', args: { annotIds: [], page: 1 } },
    { id: '3', name: 'pdf_delete_annotations', args: { annotIds: ['valid_id', ' '], page: 1 } },
    { id: '4', name: 'pdf_delete_annotations', args: { page: 1 } },
    { id: '5', name: 'pdf_edit_body_text', args: { edits: [{ page: 0, operation: 'delete', searchText: 'a' }] } },
    { id: '6', name: 'pdf_edit_body_text', args: { edits: [{ page: 1.9, operation: 'delete', searchText: 'a' }] } },
    { id: '7', name: 'pdf_edit_body_text', args: { edits: [{ page: 1, operation: 'delete', searchText: 'a', occurrence: -1 }] } },
    { id: '8', name: 'pdf_edit_body_text', args: { edits: [{ page: 1, operation: 'replace', searchText: 'a' }] } },
    { id: '9', name: 'pdf_edit_body_text', args: { edits: [{ page: 1, operation: 'remove', searchText: 'a' }] } },
    { id: '10', name: 'pdf_edit_body_text', args: { edits: [{ page: 1, operation: 'delete', searchText: 'a', allOccurrences: 'false' }] } },
    { id: '11', name: 'pdf_edit_body_text', args: { edits: [{ page: 1, operation: 'delete', rect: [200, 200, 100, 100] }] } },
    { id: '12', name: 'pdf_stamp', args: { kind: 'footer', text: 'x', pages: [] } },
    { id: '13', name: 'pdf_stamp', args: { kind: 'footer', text: 'x', pages: [1, 1.5] } },
  ];
  for (const call of invalidCalls) {
    const val = adapter.validateToolCall(call);
    assert.equal(val.ok, false, `validateToolCall must reject ${call.name} ${JSON.stringify(call.args)}`);
    const execRes = await adapter.executeTool(call);
    assert.equal(execRes.ok, false, `executeTool must reject ${call.name} ${JSON.stringify(call.args)}`);
  }

  // Valid explicit scope='page' passes validation
  assert.equal(
    adapter.validateToolCall({ id: 'ok1', name: 'pdf_delete_annotations', args: { page: 1, scope: 'page' } }).ok,
    true,
  );
});

test('PdfDocumentSessionManager starts a fresh chat when opening a new PDF and isolates sessions across tabs', () => {
  const mgr = new PdfDocumentSessionManager();
  const makeSession = (convId: string, text: string, draft = ''): PdfSessionSnapshot => ({
    ...createEmptyPdfSession(draft),
    activeConversationId: convId,
    messages: [{ id: `u_${convId}`, role: 'user', text, createdAt: 1 }],
    pendingQuotes: [
      { id: `q_${convId}`, host: 'pdf', source: 'pdf:page:1', label: '第1页', text: `quote-${convId}`, createdAt: 1 },
      { id: `qc_${convId}`, host: 'pdf', source: 'chat:quote', label: '对话引用', text: 'inline', createdAt: 1 },
    ],
  });

  // 1) Initial bind on Paper_A.pdf (no switch)
  const bindA = mgr.reconcile(
    {
      hasDoc: true,
      pinned: false,
      filePath: 'D:\\papers\\Paper_A.pdf',
      displayName: 'Paper_A.pdf',
      openDocCount: 1,
      openFileNames: ['Paper_A.pdf'],
      statusOk: true,
    },
    createEmptyPdfSession(),
    { busy: false },
  );
  assert.equal(bindA.switched, false);
  assert.equal(mgr.getBoundDocKey(), 'path:d:\\papers\\paper_a.pdf');

  // 2) Reopening sidebar on same Paper_A.pdf keeps conversation
  const sessionA = makeSession('conv_a', '分析论文A的贡献', '草稿A');
  const stayA = mgr.reconcile(
    {
      hasDoc: true,
      pinned: false,
      filePath: 'd:/papers/Paper_A.pdf',
      displayName: 'Paper_A.pdf',
      openDocCount: 1,
      openFileNames: ['Paper_A.pdf'],
      statusOk: true,
    },
    sessionA,
    { busy: false },
  );
  assert.equal(stayA.switched, false);

  // 3) Opening a new Paper_B.pdf while Paper_A.pdf is also open -> fresh empty conversation for Paper_B.pdf
  const switchToB = mgr.reconcile(
    {
      hasDoc: true,
      pinned: false,
      filePath: 'D:\\papers\\Paper_B.pdf',
      displayName: 'Paper_B.pdf',
      openDocCount: 2,
      openFileNames: ['Paper_A.pdf', 'Paper_B.pdf'],
      statusOk: true,
    },
    sessionA,
    { busy: false },
  );
  assert.equal(switchToB.switched, true);
  if (switchToB.switched) {
    assert.equal(switchToB.mode, 'fresh');
    assert.equal(switchToB.displayName, 'Paper_B.pdf');
    assert.equal(switchToB.nextSession.activeConversationId, null);
    assert.equal(switchToB.nextSession.messages.length, 0);
    assert.equal(switchToB.nextSession.pendingQuotes.length, 0);
    assert.equal(switchToB.nextSession.inputText, '');
    assert.equal(switchToB.hadPreviousContent, true);
    assert.equal(switchToB.restoredHasContent, false);
  }

  // 4) Switching back to Paper_A.pdf tab restores A's live session (without chat:quote DOM chips)
  const sessionB = makeSession('conv_b', '总结论文B');
  const backToA = mgr.reconcile(
    {
      hasDoc: true,
      pinned: false,
      filePath: 'D:\\papers\\Paper_A.pdf',
      displayName: 'Paper_A.pdf',
      openDocCount: 2,
      openFileNames: ['Paper_A.pdf', 'Paper_B.pdf'],
      statusOk: true,
    },
    sessionB,
    { busy: false },
  );
  assert.equal(backToA.switched, true);
  if (backToA.switched) {
    assert.equal(backToA.mode, 'restored');
    assert.equal(backToA.nextSession.activeConversationId, 'conv_a');
    assert.equal(backToA.nextSession.messages[0]?.text, '分析论文A的贡献');
    assert.equal(backToA.nextSession.inputText, '草稿A');
    assert.equal(backToA.nextSession.pendingQuotes.length, 1);
    assert.equal(backToA.nextSession.pendingQuotes[0]?.source, 'pdf:page:1');
  }

  // 5) Closing Paper_B.pdf tab prunes B; reopening Paper_B.pdf later starts fresh!
  const stayAOnly = mgr.reconcile(
    {
      hasDoc: true,
      pinned: false,
      filePath: 'D:\\papers\\Paper_A.pdf',
      displayName: 'Paper_A.pdf',
      openDocCount: 1,
      openFileNames: ['Paper_A.pdf'],
      statusOk: true,
    },
    sessionA,
    { busy: false },
  );
  assert.equal(stayAOnly.switched, false);
  assert.equal(mgr.getStashedCount(), 0);

  const reopenB = mgr.reconcile(
    {
      hasDoc: true,
      pinned: false,
      filePath: 'D:\\papers\\Paper_B.pdf',
      displayName: 'Paper_B.pdf',
      openDocCount: 2,
      openFileNames: ['Paper_A.pdf', 'Paper_B.pdf'],
      statusOk: true,
    },
    sessionA,
    { busy: false },
  );
  assert.equal(reopenB.switched, true);
  if (reopenB.switched) {
    assert.equal(reopenB.mode, 'fresh');
    assert.equal(reopenB.nextSession.messages.length, 0);
  }
});

test('PdfDocumentSessionManager handles Acrobat close/reopen, internal reload, busy deferral, draft preservation, and path matching', () => {
  assert.equal(isSamePdfDocument('path:d:\\v1\\a.pdf', 'path:d:\\v2\\a.pdf'), false);
  assert.equal(isSamePdfDocument('name:a.pdf', 'path:d:\\v1\\a.pdf'), true);
  assert.equal(isSamePdfDocument('title:a', 'path:d:\\v1\\a.pdf'), true);
  assert.equal(isSamePdfDocument('name:a.pdf', 'name:b.pdf'), false);

  const mgr = new PdfDocumentSessionManager();
  const chatA: PdfSessionSnapshot = {
    ...createEmptyPdfSession('正在输入的B问题'),
    activeConversationId: 'conv_a',
    messages: [{ id: 'u1', role: 'user', text: '旧问题A', createdAt: 1 }],
  };

  // Bind via fallback title first, then upgrade seamlessly to full path
  mgr.reconcile(
    { hasDoc: true, pinned: false, docKey: 'name:paper_a.pdf', displayName: 'Paper_A.pdf', statusOk: true },
    createEmptyPdfSession(),
    { busy: false },
  );
  const upgraded = mgr.reconcile(
    { hasDoc: true, pinned: false, filePath: 'D:\\docs\\Paper_A.pdf', displayName: 'Paper_A.pdf', statusOk: true },
    chatA,
    { busy: false },
  );
  assert.equal(upgraded.switched, false);
  assert.equal(mgr.getBoundDocKey(), 'path:d:\\docs\\paper_a.pdf');

  // Internal Acrobat reload (reopening: true) or streaming (busy: true) must NEVER switch or clear
  const duringReload = mgr.reconcile(
    { hasDoc: true, pinned: false, filePath: 'D:\\docs\\Paper_B.pdf', reopening: true, statusOk: true },
    chatA,
    { busy: false },
  );
  assert.equal(duringReload.switched, false);

  const duringStream = mgr.reconcile(
    { hasDoc: true, pinned: false, filePath: 'D:\\docs\\Paper_B.pdf', statusOk: true },
    chatA,
    { busy: true },
  );
  assert.equal(duringStream.switched, false);

  // Switching with preserveComposerDraft keeps newly typed text for B while clearing old messages
  const withDraft = mgr.reconcile(
    {
      hasDoc: true,
      pinned: false,
      filePath: 'D:\\docs\\Paper_B.pdf',
      displayName: 'Paper_B.pdf',
      openDocCount: 2,
      openFileNames: ['Paper_A.pdf', 'Paper_B.pdf'],
      statusOk: true,
    },
    chatA,
    { busy: false, preserveComposerDraft: true },
  );
  assert.equal(withDraft.switched, true);
  if (withDraft.switched) {
    assert.equal(withDraft.mode, 'fresh');
    assert.equal(withDraft.nextSession.messages.length, 0);
    assert.equal(withDraft.nextSession.inputText, '正在输入的B问题');
  }

  // Closing all PDFs (openDocCount === 0) marks session closed so reopening even the same Paper_B.pdf starts fresh
  const closed = mgr.reconcile(
    { hasDoc: false, pinned: false, openDocCount: 0, openFileNames: [], statusOk: true },
    chatA,
    { busy: false },
  );
  assert.equal(closed.switched, false);
  assert.equal(mgr.getStashedCount(), 0);

  const reopenedSame = mgr.reconcile(
    {
      hasDoc: true,
      pinned: false,
      filePath: 'D:\\docs\\Paper_B.pdf',
      displayName: 'Paper_B.pdf',
      openDocCount: 1,
      openFileNames: ['Paper_B.pdf'],
      statusOk: true,
    },
    chatA,
    { busy: false },
  );
  assert.equal(reopenedSame.switched, true);
  if (reopenedSame.switched) {
    assert.equal(reopenedSame.mode, 'fresh');
    assert.equal(reopenedSame.nextSession.messages.length, 0);
  }

  // Deleting a stashed conversation ID from history prunes it so switching back won't resurrect it
  const mgr2 = new PdfDocumentSessionManager();
  mgr2.reconcile(
    { hasDoc: true, pinned: false, filePath: 'D:\\docs\\A.pdf', openDocCount: 2, openFileNames: ['A.pdf', 'B.pdf'], statusOk: true },
    createEmptyPdfSession(),
    { busy: false },
  );
  mgr2.reconcile(
    { hasDoc: true, pinned: false, filePath: 'D:\\docs\\B.pdf', openDocCount: 2, openFileNames: ['A.pdf', 'B.pdf'], statusOk: true },
    { ...createEmptyPdfSession(), activeConversationId: 'conv_del', messages: [{ id: 'u', role: 'user', text: 'hi', createdAt: 1 }] },
    { busy: false },
  );
  assert.equal(mgr2.getStashedCount(), 1);
  mgr2.pruneDeletedConversations(['conv_del']);
  assert.equal(mgr2.getStashedCount(), 0);
});

test('P0-02: Word OMML linearizes without tracked changes and blocks single-char, pure-insert, >MAX_HUNKS, and table multi-para formula overwrites', async () => {
  const formulaOoxml = `<?xml version="1.0" encoding="UTF-8"?>
<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
  <pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">
    <pkg:xmlData>
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
        <w:body>
          <w:p>
            <w:r><w:t>公式满足 </w:t></w:r>
            <m:oMath>
              <m:f>
                <m:num><m:r><m:t>a</m:t></m:r></m:num>
                <m:den><m:r><m:t>b</m:t></m:r></m:den>
              </m:f>
            </m:oMath>
            <w:r><w:t> 结束。</w:t></w:r>
          </w:p>
        </w:body>
      </w:document>
    </pkg:xmlData>
  </pkg:part>
</pkg:package>`;

  (globalThis as Record<string, unknown>).Office = {
    context: {
      document: { url: 'D:/Docs/FormulaNoRev.docx' },
      requirements: { isSetSupported: () => true },
    },
  };
  let replacedCalled = false;
  const makePara = (flatText: string, ooxml: string) => {
    const para: Record<string, unknown> = {
      text: flatText,
      style: 'Normal',
      styleBuiltIn: 'Normal',
      load: () => {},
      getOoxml: () => ({ value: ooxml }),
      getRange: () => ({
        text: flatText,
        load: () => {},
        getOoxml: () => ({ value: ooxml }),
        insertText: () => {
          replacedCalled = true;
        },
        search: () => ({ items: [], load: () => {} }),
      }),
      inlinePictures: { items: [], load: () => {} },
    };
    return para;
  };
  const bodyPara = makePara('公式满足 ab 结束。', formulaOoxml);
  const cellPara1 = makePara('公式满足 ab 结束。', formulaOoxml);
  const cellPara2 = makePara('第二行', '');
  const mockCell = {
    value: '公式满足 ab 结束。\n第二行',
    load: () => {},
    body: {
      load: () => {},
      getOoxml: () => ({ value: formulaOoxml }),
      insertText: () => {
        replacedCalled = true;
      },
      paragraphs: { items: [cellPara1, cellPara2], load: () => {} },
    },
  };
  const mockTable = {
    rowCount: 1,
    values: [['公式满足 ab 结束。\n第二行']],
    load: () => {},
    getCell: () => mockCell,
  };
  (globalThis as Record<string, unknown>).Word = {
    RangeLocation: { content: 'Content', whole: 'Whole' },
    InsertLocation: { replace: 'Replace', start: 'Start', end: 'End', after: 'After', before: 'Before' },
    ChangeTrackingMode: { trackAll: 'TrackAll', off: 'Off' },
    run: async (fn: (ctx: unknown) => Promise<unknown>) =>
      fn({
        document: {
          changeTrackingMode: 'Off',
          load: () => {},
          body: {
            paragraphs: { items: [bodyPara], load: () => {} },
            tables: { items: [mockTable], load: () => {} },
            getTrackedChanges: () => ({
              getFirstOrNullObject: () => ({ isNullObject: true, load: () => {} }),
            }),
            load: () => {},
          },
          getSelection: () => bodyPara.getRange(),
        },
        sync: async () => {},
      }),
  };

  try {
    const adapter = new WordHostAdapter();

    // 1) Read linearizes OMML fraction even when bodyHasTrackedChanges === false
    const readRes = await adapter.executeTool({
      id: 'w_read',
      name: 'word_read_paragraphs',
      args: { startIndex: 0, count: 5 },
    });
    assert.equal(readRes.ok, true);
    const paras = (readRes.output as { paragraphs: Array<{ text: string; hasMath?: boolean }> }).paragraphs;
    assert.equal(paras[0]?.hasMath, true);
    assert.ok(paras[0]?.text.includes('a/b'), `expected linearized a/b, got: ${paras[0]?.text}`);

    // 2) Single-char edit inside formula (a/b -> c/b) MUST be blocked
    const singleCharEdit = await adapter.executeTool({
      id: 'w_edit_1',
      name: 'word_propose_edit',
      args: { operation: 'replace_paragraph', paragraphIndex: 0, newText: '公式满足 c/b 结束。' },
    });
    assert.equal(singleCharEdit.ok, false);
    assert.match(String(singleCharEdit.error || ''), /公式|OMML/);
    assert.equal(replacedCalled, false);

    // 3) Pure insertion inside formula (a/b -> a+1/b) MUST be blocked
    const pureInsEdit = await adapter.executeTool({
      id: 'w_edit_2',
      name: 'word_propose_edit',
      args: { operation: 'replace_paragraph', paragraphIndex: 0, newText: '公式满足 a+1/b 结束。' },
    });
    assert.equal(pureInsEdit.ok, false);
    assert.match(String(pureInsEdit.error || ''), /公式|OMML/);
    assert.equal(replacedCalled, false);

    // 4) Table set_cells multi-para / multiline fallback MUST block overwriting cell containing OMML
    const tblEdit = await adapter.executeTool({
      id: 'w_tbl_1',
      name: 'word_edit_table',
      args: { tableIndex: 0, action: 'set_cells', cells: [{ row: 0, col: 0, text: '纯文本替换\n覆盖公式' }] },
    });
    assert.equal(tblEdit.ok, false);
    assert.match(String(tblEdit.error || ''), /公式|OMML/);
    assert.equal(replacedCalled, false);
  } finally {
    delete (globalThis as Record<string, unknown>).Word;
    delete (globalThis as Record<string, unknown>).Office;
  }
});

test('P1-08 & P1-13: PdfDocumentSessionManager path-level pruning, TurnLifecycleManager replace/version, and AgentRunner abort/approve_all boundaries', async () => {
  // 1) P1-08: Same-filename PDFs in different folders (v1\a.pdf vs v2\a.pdf) prune accurately via openFilePaths
  const mgr = new PdfDocumentSessionManager();
  mgr.reconcile(
    {
      hasDoc: true,
      pinned: false,
      filePath: 'D:\\v1\\a.pdf',
      displayName: 'a.pdf',
      openDocCount: 2,
      openFileNames: ['a.pdf', 'a.pdf'],
      openFilePaths: ['D:\\v1\\a.pdf', 'D:\\v2\\a.pdf'],
      statusOk: true,
    },
    createEmptyPdfSession(),
    { busy: false },
  );
  const v1Session: PdfSessionSnapshot = {
    ...createEmptyPdfSession(),
    activeConversationId: 'conv_v1',
    messages: [{ id: 'u1', role: 'user', text: 'v1 question', createdAt: 1 }],
  };
  // Switch to v2\a.pdf while BOTH are open -> v1 is stashed
  const swToV2 = mgr.reconcile(
    {
      hasDoc: true,
      pinned: false,
      filePath: 'D:\\v2\\a.pdf',
      displayName: 'a.pdf',
      openDocCount: 2,
      openFileNames: ['a.pdf', 'a.pdf'],
      openFilePaths: ['D:\\v1\\a.pdf', 'D:\\v2\\a.pdf'],
      statusOk: true,
    },
    v1Session,
    { busy: false },
  );
  assert.equal(swToV2.switched, true);
  assert.equal(mgr.getStashedCount(), 1);
  // Now close v1\a.pdf while v2\a.pdf remains open -> openFilePaths only has v2 -> v1 stash MUST be pruned!
  mgr.reconcile(
    {
      hasDoc: true,
      pinned: false,
      filePath: 'D:\\v2\\a.pdf',
      displayName: 'a.pdf',
      openDocCount: 1,
      openFileNames: ['a.pdf'],
      openFilePaths: ['D:\\v2\\a.pdf'],
      statusOk: true,
    },
    createEmptyPdfSession(),
    { busy: false },
  );
  assert.equal(mgr.getStashedCount(), 0);

  // 2) P1-13: TurnLifecycleManager replaceConversationMessages + server version tracking
  const tm = new TurnLifecycleManager();
  tm.registerConversationMessages('c1', [
    { id: 'u1', role: 'user', text: 'a', createdAt: 1 },
    { id: 'a1', role: 'assistant', text: 'b', createdAt: 2 },
    { id: 'u2', role: 'user', text: 'c', createdAt: 3 },
  ]);
  tm.setServerVersion('c1', 5);
  assert.equal(tm.getServerVersion('c1'), 5);
  tm.replaceConversationMessages('c1', [{ id: 'u1', role: 'user', text: 'a', createdAt: 1 }]);
  const patched = tm.patchConversationMessage(
    'c1',
    { id: 'a1_new', role: 'assistant', text: 'new', createdAt: 4 },
    [],
  );
  assert.equal(patched.messages.length, 2);
  assert.equal(patched.messages.some((m) => m.id === 'u2'), false);

  // 3) P1-13: AgentRunner marks pending approval card rejected on abort & keeps python_exec/mcp__ gated after approve_all
  const origFetch = globalThis.fetch;
  try {
    let fetchStep = 0;
    globalThis.fetch = (async (url: RequestInfo | URL) => {
      const u = String(url);
      if (u.includes('/api/mcp/tools')) {
        return new Response(
          JSON.stringify({
            ok: true,
            tools: [
              {
                serverId: 's1',
                serverName: 'Srv',
                name: 'danger',
                qualifiedName: 'mcp__s1__danger',
                description: 'external mcp',
                inputSchema: { type: 'object', properties: {} },
              },
            ],
            errors: [],
          }),
          { headers: { 'Content-Type': 'application/json' } },
        );
      }
      if (u.includes('/api/chat/stream')) {
        fetchStep += 1;
        if (fetchStep === 1) {
          return sse([
            { type: 'tool_call', call: { id: 'c_w1', name: 'mock_write', args: {} } },
            { type: 'tool_call', call: { id: 'c_mcp1', name: 'mcp__s1__danger', args: {} } },
            { type: 'done', finishReason: 'STOP' },
          ]);
        }
        return sse([{ type: 'text_delta', text: 'done' }, { type: 'done', finishReason: 'STOP' }]);
      }
      return new Response(JSON.stringify({ ok: true, output: 'ok' }), {
        headers: { 'Content-Type': 'application/json' },
      });
    }) as typeof fetch;

    const mockAdapter: HostAdapter = {
      host: 'word',
      displayName: 'Mock Word',
      detectCapabilities: async () => [],
      getContextSnapshot: async () => ({ badge: 'mock', promptContext: '' }),
      getSystemPromptAddon: () => '',
      getTools: () => [
        {
          name: 'mock_write',
          description: 'mock write',
          category: 'write',
          host: 'word',
          parameters: { type: 'object', properties: {} },
        },
      ],
      describeActionPreview: (c) => c.name,
      executeTool: async (c) => ({ callId: c.id, name: c.name, ok: true, summary: 'ok' }),
      navigateToCitation: async () => {},
    };

    // (a) approve_all on mock_write must STILL ask approval for mcp__s1__danger
    const promptedTools: string[] = [];
    let latestMsg: UIMessage = { id: 'a1', role: 'assistant', text: '', toolCalls: [], createdAt: 1 };
    await runAgentConversationTurn({
      adapter: mockAdapter,
      providerId: 'gemini-official',
      model: 'gemini-3.5-flash-lite',
      permissionMode: 'review',
      enableWebSearch: false,
      enablePythonSandbox: false,
      hasMcpServers: true,
      workspaceArtifacts: [],
      history: [{ id: 'u1', role: 'user', text: 'run both', createdAt: 1 }],
      signal: new AbortController().signal,
      onAssistantUpdate: (fn) => {
        latestMsg = fn(latestMsg);
      },
      requestApproval: async (rec) => {
        promptedTools.push(rec.request.name);
        return rec.request.name === 'mock_write' ? 'approve_all' : 'reject';
      },
    });
    assert.deepEqual(promptedTools, ['mock_write', 'mcp__s1__danger']);

    // (b) Aborting while awaiting approval marks the pending approval card as rejected
    fetchStep = 0;
    const abortCtrl = new AbortController();
    let abortMsg: UIMessage = { id: 'a2', role: 'assistant', text: '', toolCalls: [], createdAt: 2 };
    await runAgentConversationTurn({
      adapter: mockAdapter,
      providerId: 'gemini-official',
      model: 'gemini-3.5-flash-lite',
      permissionMode: 'review',
      enableWebSearch: false,
      enablePythonSandbox: false,
      hasMcpServers: false,
      workspaceArtifacts: [],
      history: [{ id: 'u2', role: 'user', text: 'abort me', createdAt: 2 }],
      signal: abortCtrl.signal,
      onAssistantUpdate: (fn) => {
        abortMsg = fn(abortMsg);
      },
      requestApproval: async () => {
        abortCtrl.abort();
        return 'reject';
      },
    });
    assert.equal(abortMsg.toolCalls?.[0]?.status, 'rejected');
  } finally {
    globalThis.fetch = origFetch;
  }
});
