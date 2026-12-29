import test, { after, before } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { createApp } from './app.js';
import { resolveConversationsDir, toPublicConfig } from './config/store.js';
import { buildMinimalPythonEnv } from './system/pythonSandbox.js';
import { openaiCompatibleProvider } from './providers/openai.js';
import { anthropicCompatibleProvider } from './providers/anthropic.js';
import { buildNativeSlidesBase64, parsePptxTheme } from './ooxml/pptEngine.js';
import { computeNextCropState } from './system/pptCropCom.js';
import {
  computeMergedCellWidth,
  distributeSlackAcrossColumns,
  resolveTargetColumnWidthsPt,
} from './system/wordTableCom.js';

let serverTestTmpRoot = '';
let prevServerTestEnv: Record<string, string | undefined> = {};

before(() => {
  serverTestTmpRoot = fs.mkdtempSync(path.join(os.tmpdir(), 'gemini-office-server-test-'));
  prevServerTestEnv = {
    GEMINI_OFFICE_DATA_DIR: process.env.GEMINI_OFFICE_DATA_DIR,
    GEMINI_OFFICE_PDF_BACKUP_DIR: process.env.GEMINI_OFFICE_PDF_BACKUP_DIR,
    GEMINI_OFFICE_PDF_INDEX_DIR: process.env.GEMINI_OFFICE_PDF_INDEX_DIR,
  };
  process.env.GEMINI_OFFICE_DATA_DIR = serverTestTmpRoot;
  process.env.GEMINI_OFFICE_PDF_BACKUP_DIR = path.join(serverTestTmpRoot, 'pdf-backups');
  process.env.GEMINI_OFFICE_PDF_INDEX_DIR = path.join(serverTestTmpRoot, 'pdf-index');
});

after(() => {
  for (const [k, v] of Object.entries(prevServerTestEnv)) {
    if (v === undefined) delete process.env[k];
    else process.env[k] = v;
  }
  if (serverTestTmpRoot) {
    fs.rmSync(serverTestTmpRoot, { recursive: true, force: true });
  }
});

test('GET /api/health returns ok status', async () => {
  const app = createApp();
  const res = await app.request('/api/health');
  assert.equal(res.status, 200);
  const json = (await res.json()) as { ok: boolean; service: string };
  assert.equal(json.ok, true);
  assert.equal(json.service, 'gemini-office-hub');
});

test('GET /api/config returns masked provider list', async () => {
  const app = createApp();
  const res = await app.request('/api/config');
  assert.equal(res.status, 200);
  const json = (await res.json()) as {
    activeProviderId: string;
    providers: Array<{ id: string; hasApiKey: boolean }>;
  };
  assert.ok(json.activeProviderId);
  assert.ok(json.providers.length >= 3);
  assert.equal('apiKey' in (json.providers[0] as Record<string, unknown>), false);
});

test('GET /api/config/key restricts origins and avoids fallback leaks', async () => {
  const app = createApp();

  // Cross-origin website must be rejected without wildcard CORS header
  const evilRes = await app.request('/api/config/key?providerId=gemini-official', {
    headers: { Origin: 'https://evil.example' },
  });
  assert.equal(evilRes.status, 403);
  assert.equal(evilRes.headers.get('access-control-allow-origin'), null);

  // Cross-site fetch metadata must be rejected
  const crossSiteRes = await app.request('/api/config/key?providerId=gemini-official', {
    headers: { 'Sec-Fetch-Site': 'cross-site' },
  });
  assert.equal(crossSiteRes.status, 403);

  // Unknown provider must return 404 instead of falling back to providers[0]
  const missingRes = await app.request('/api/config/key?providerId=does-not-exist', {
    headers: { Origin: 'https://localhost:3443' },
  });
  assert.equal(missingRes.status, 404);

  // Localhost origin succeeds with Cache-Control: no-store
  const okRes = await app.request('/api/config/key?providerId=gemini-official', {
    headers: { Origin: 'https://localhost:3443' },
  });
  assert.equal(okRes.status, 200);
  assert.equal(okRes.headers.get('cache-control'), 'no-store');
  assert.equal(okRes.headers.get('access-control-allow-origin'), null);
  const okJson = (await okRes.json()) as { ok: boolean; providerId: string; apiKey: string };
  assert.equal(okJson.ok, true);
  assert.equal(okJson.providerId, 'gemini-official');
  assert.equal(typeof okJson.apiKey, 'string');
});

test('PPTX buildNativeSlidesBase64 + parsePptxTheme round-trip preserves slide dimensions', async () => {
  const base64 = await buildNativeSlidesBase64({
    theme: {
      slideWidthInches: 13.333,
      slideHeightInches: 7.5,
      colors: {
        dk1: '111827',
        lt1: 'FFFFFF',
        dk2: '374151',
        lt2: 'F3F4F6',
        accent1: '1D4ED8',
        accent2: '0EA5E9',
        accent3: '059669',
        accent4: 'D97706',
        accent5: '7C3AED',
        accent6: 'DB2777',
      },
      fonts: { major: 'Microsoft YaHei', minor: 'Microsoft YaHei' },
    },
    slides: [
      {
        layout: 'title',
        title: 'Q4 经营复盘汇报',
        subtitle: 'Gemini Office 自动生成',
      },
      {
        layout: 'chart-with-insights',
        title: '各季度营收保持双位数增长',
        chart: {
          type: 'column',
          title: '季度营收（百万元）',
          categories: ['Q1', 'Q2', 'Q3', 'Q4'],
          series: [{ name: '营收', values: [120, 145, 168, 210] }],
        },
        bullets: ['Q4 环比增长 25%，创年度新高', '核心企业客户续费率达 96%'],
        notes: '本页展示全年营收增长趋势。',
      },
      {
        layout: 'cards',
        title: '关键业务指标一览',
        cards: [
          { metric: '¥2.1亿', title: 'Q4 营收', body: '同比 +32%' },
          { metric: '96%', title: '净留存率', body: '大客户续费稳健' },
          { metric: '42%', title: '毛利率', body: '较上季提升 3.1pt' },
        ],
      },
    ],
  });

  assert.ok(base64.length > 5000);
  const parsed = await parsePptxTheme(base64);
  assert.ok(Math.abs(parsed.slideWidthInches - 13.333) < 0.05);
  assert.ok(Math.abs(parsed.slideHeightInches - 7.5) < 0.05);
});

test('POST /api/workspace and GET /api/workspace round-trip works', async () => {
  const app = createApp();
  const createRes = await app.request('/api/workspace', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      id: 'ws_unit_test_1',
      title: '测试财务汇总',
      sourceHost: 'excel',
      kind: 'table',
      content: '| Q1 | Q2 |\n| 100 | 125 |',
    }),
  });
  assert.equal(createRes.status, 200);

  const getRes = await app.request('/api/workspace/ws_unit_test_1');
  assert.equal(getRes.status, 200);
  const getJson = (await getRes.json()) as { ok: boolean; artifact: { title: string } };
  assert.equal(getJson.artifact.title, '测试财务汇总');

  // Cleanup test artifact
  const delRes = await app.request('/api/workspace/ws_unit_test_1', { method: 'DELETE' });
  assert.equal(delRes.status, 200);
});

test('POST /api/selection and POST /api/bubble/action carry host-matched quote', async () => {
  const app = createApp();
  const selRes = await app.request('/api/selection', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      host: 'word',
      hasSelection: true,
      source: 'word:selection',
      label: '当前选区',
      text: '这是一段用于测试悬浮气泡的 Word 文本。',
    }),
  });
  assert.equal(selRes.status, 200);

  const getRes = await app.request('/api/selection');
  assert.equal(getRes.status, 200);
  const getJson = (await getRes.json()) as {
    ok: boolean;
    selection: { hasSelection: boolean; host: string; text: string };
  };
  assert.equal(getJson.selection.hasSelection, true);
  assert.equal(getJson.selection.host, 'word');

  const actWordRes = await app.request('/api/bubble/action', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      action: 'ask',
      host: 'word',
      prompt: '请解释这段话',
    }),
  });
  assert.equal(actWordRes.status, 200);
  const actWordJson = (await actWordRes.json()) as {
    ok: boolean;
    event: { action: string; host: string; prompt: string; selection?: { text: string } };
  };
  assert.equal(actWordJson.event.action, 'ask');
  assert.equal(actWordJson.event.host, 'word');
  assert.equal(actWordJson.event.prompt, '请解释这段话');
  assert.equal(actWordJson.event.selection?.text, '这是一段用于测试悬浮气泡的 Word 文本。');

  // Different host should not receive Word's selection snapshot
  const actExcelRes = await app.request('/api/bubble/action', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      action: 'quote',
      host: 'excel',
    }),
  });
  const actExcelJson = (await actExcelRes.json()) as {
    event: { selection?: { text: string } };
  };
  assert.equal(actExcelJson.event.selection, undefined);

  // Comment action preserves explicit selection snapshot even if live selection changed
  const actCommentRes = await app.request('/api/bubble/action', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      action: 'comment',
      host: 'word',
      prompt: '这里语气太生硬，改得委婉一点',
      selection: {
        source: 'Word 选区',
        label: 'Word 选区 · 8 字',
        text: '必须立即无条件执行',
      },
    }),
  });
  assert.equal(actCommentRes.status, 200);
  const actCommentJson = (await actCommentRes.json()) as {
    ok: boolean;
    event: {
      action: string;
      host: string;
      prompt: string;
      selection?: { source: string; label: string; text: string };
    };
  };
  assert.equal(actCommentJson.event.action, 'comment');
  assert.equal(actCommentJson.event.host, 'word');
  assert.equal(actCommentJson.event.prompt, '这里语气太生硬，改得委婉一点');
  assert.equal(actCommentJson.event.selection?.text, '必须立即无条件执行');

  // Clearing selection clears state
  await app.request('/api/selection', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ host: 'word', hasSelection: false }),
  });
  const clearedJson = (await (await app.request('/api/selection')).json()) as {
    selection: { hasSelection: boolean };
  };
  assert.equal(clearedJson.selection.hasSelection, false);
});

async function readSseEvent(
  reader: ReadableStreamDefaultReader<Uint8Array>,
  targetEvent: string,
  timeoutMs = 1500,
): Promise<string | null> {
  const decoder = new TextDecoder();
  let buf = '';
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    const remaining = Math.max(50, deadline - Date.now());
    const result = await Promise.race([
      reader.read(),
      new Promise<'timeout'>((resolve) => setTimeout(() => resolve('timeout'), remaining)),
    ]);
    if (result === 'timeout' || result.done) break;
    buf += decoder.decode(result.value, { stream: true });
    const frames = buf.split('\n\n');
    buf = frames.pop() ?? '';
    for (const frame of frames) {
      let evName = '';
      const dataLines: string[] = [];
      for (const line of frame.split('\n')) {
        if (line.startsWith('event:')) evName = line.slice(6).trim();
        else if (line.startsWith('data:')) dataLines.push(line.slice(5).trim());
      }
      if (evName === targetEvent) {
        return dataLines.join('\n');
      }
    }
  }
  return null;
}

test('POST /api/selection/probe routes to single client, defers on multi-window switch, and preserves gesture metadata', async () => {
  const app = createApp();

  // No listeners connected
  const emptyProbe = (await (
    await app.request('/api/selection/probe', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ host: 'word', gestureId: 1, windowKey: '1001' }),
    })
  ).json()) as { ok: boolean; listenerCount: number; probedCount: number; deferred: boolean };
  assert.equal(emptyProbe.ok, true);
  assert.equal(emptyProbe.listenerCount, 0);
  assert.equal(emptyProbe.probedCount, 0);
  assert.equal(emptyProbe.deferred, false);

  // Connect first Word client
  const ac1 = new AbortController();
  const sseRes1 = await app.request('/api/bubble/events?host=word&clientId=c1', {
    signal: ac1.signal,
  });
  assert.equal(sseRes1.status, 200);
  const reader1 = sseRes1.body!.getReader();
  const ready1 = await readSseEvent(reader1, 'ready');
  assert.ok(ready1);

  // Single listener receives probe immediately
  const probe1 = (await (
    await app.request('/api/selection/probe', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ host: 'word', gestureId: 11, windowKey: '1001' }),
    })
  ).json()) as { ok: boolean; listenerCount: number; probedCount: number; deferred: boolean };
  assert.equal(probe1.listenerCount, 1);
  assert.equal(probe1.probedCount, 1);
  assert.equal(probe1.deferred, false);

  const probePayload1 = await readSseEvent(reader1, 'selection_probe');
  assert.ok(probePayload1);
  assert.equal((JSON.parse(probePayload1!) as { gestureId: number }).gestureId, 11);

  // Connect second Word client (different document window)
  const ac2 = new AbortController();
  const sseRes2 = await app.request('/api/bubble/events?host=word&clientId=c2', {
    signal: ac2.signal,
  });
  const reader2 = sseRes2.body!.getReader();
  assert.ok(await readSseEvent(reader2, 'ready'));

  // Same windowKey (1001) probes active client c1
  const probeSameWin = (await (
    await app.request('/api/selection/probe', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ host: 'word', gestureId: 12, windowKey: '1001' }),
    })
  ).json()) as { listenerCount: number; probedCount: number; deferred: boolean };
  assert.equal(probeSameWin.listenerCount, 2);
  assert.equal(probeSameWin.probedCount, 1);
  assert.equal(probeSameWin.deferred, false);
  const probePayload12 = await readSseEvent(reader1, 'selection_probe');
  assert.equal((JSON.parse(probePayload12!) as { gestureId: number }).gestureId, 12);

  // Different windowKey (2002) defers rather than leaking stale selection from c1
  const probeOtherWin = (await (
    await app.request('/api/selection/probe', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ host: 'word', gestureId: 13, windowKey: '2002' }),
    })
  ).json()) as { listenerCount: number; probedCount: number; deferred: boolean };
  assert.equal(probeOtherWin.listenerCount, 2);
  assert.equal(probeOtherWin.probedCount, 0);
  assert.equal(probeOtherWin.deferred, true);

  // Real selection_event from c2 binds windowKey 2002 to c2
  const selC2 = (await (
    await app.request('/api/selection', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        host: 'word',
        hasSelection: true,
        text: '来自第二个文档的选区',
        clientId: 'c2',
        reason: 'selection_event',
      }),
    })
  ).json()) as { ok: boolean; selection: { updatedAt: number; reason: string } };
  assert.equal(selC2.ok, true);
  assert.equal(selC2.selection.reason, 'selection_event');

  // Next probe on 2002 targets c2 directly
  const probeBoundC2 = (await (
    await app.request('/api/selection/probe', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ host: 'word', gestureId: 14, windowKey: '2002' }),
    })
  ).json()) as { probedCount: number; deferred: boolean };
  assert.equal(probeBoundC2.probedCount, 1);
  assert.equal(probeBoundC2.deferred, false);
  const probePayload14 = await readSseEvent(reader2, 'selection_probe');
  assert.equal((JSON.parse(probePayload14!) as { gestureId: number }).gestureId, 14);

  // Empty probe response from another client cannot overwrite confirmed true for same gestureId
  await app.request('/api/selection', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      host: 'word',
      hasSelection: true,
      text: '确认选中',
      clientId: 'c2',
      gestureId: 14,
      reason: 'probe',
    }),
  });
  const ignoredRes = (await (
    await app.request('/api/selection', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        host: 'word',
        hasSelection: false,
        clientId: 'c1',
        gestureId: 14,
        reason: 'probe',
      }),
    })
  ).json()) as { ignored?: boolean; selection: { hasSelection: boolean; text: string } };
  assert.equal(ignoredRes.ignored, true);
  assert.equal(ignoredRes.selection.hasSelection, true);
  assert.equal(ignoredRes.selection.text, '确认选中');

  await reader1.cancel().catch(() => {});
  await reader2.cancel().catch(() => {});
  ac1.abort();
  ac2.abort();
});

test('conversation history endpoints support save/list/search/get/delete and validate IDs', async () => {
  const app = createApp();
  const id = 'conv_unit_test_history_1';

  // Invalid IDs are rejected with 400
  const badRes = await app.request('/api/conversations/bad!id');
  assert.equal(badRes.status, 400);

  // resolveConversationsDir handles custom paths and tilde expansion
  const customPath = resolveConversationsDir('D:/Temp/GeminiChats');
  assert.ok(customPath.toLowerCase().includes('geminichats'));
  const defaultPath = resolveConversationsDir('');
  assert.ok(defaultPath.endsWith('conversations'));

  try {
    const putRes = await app.request(`/api/conversations/${id}`, {
      method: 'PUT',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        host: 'word',
        model: 'gemini-helium',
        messages: [
          { id: 'u1', role: 'user', text: '总结 Q4 合同违约条款', createdAt: 1700000000000 },
          { id: 'a1', role: 'assistant', text: '主要风险如下……', createdAt: 1700000001000 },
        ],
      }),
    });
    assert.equal(putRes.status, 200);
    const putJson = (await putRes.json()) as {
      ok: boolean;
      conversation: { id: string; title: string; messageCount: number };
    };
    assert.equal(putJson.ok, true);
    assert.equal(putJson.conversation.id, id);
    assert.equal(putJson.conversation.title, '总结 Q4 合同违约条款');
    assert.equal(putJson.conversation.messageCount, 2);

    const listRes = await app.request('/api/conversations?host=word&q=违约');
    assert.equal(listRes.status, 200);
    const listJson = (await listRes.json()) as {
      ok: boolean;
      dir: string;
      conversations: Array<{ id: string }>;
    };
    assert.equal(listJson.ok, true);
    assert.ok(listJson.dir.length > 0);
    assert.ok(listJson.conversations.some((c) => c.id === id));

    const getRes = await app.request(`/api/conversations/${id}`);
    assert.equal(getRes.status, 200);
    const getJson = (await getRes.json()) as {
      ok: boolean;
      conversation: { messages: Array<{ text: string }> };
    };
    assert.equal(getJson.conversation.messages.length, 2);
    assert.equal(getJson.conversation.messages[1]?.text, '主要风险如下……');
  } finally {
    const delRes = await app.request(`/api/conversations/${id}`, { method: 'DELETE' });
    assert.equal(delRes.status, 200);
  }

  const afterDel = await app.request(`/api/conversations/${id}`);
  assert.equal(afterDel.status, 404);
});

test('POST /api/conversations/batch-delete validates input and deletes multiple conversations', async () => {
  const app = createApp();
  const idA = 'conv_unit_test_batch_1';
  const idB = 'conv_unit_test_batch_2';
  const idMissing = 'conv_unit_test_batch_missing';

  // Empty / malformed bodies return 400
  const badEmpty = await app.request('/api/conversations/batch-delete', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ ids: [] }),
  });
  assert.equal(badEmpty.status, 400);

  const badType = await app.request('/api/conversations/batch-delete', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ ids: [123] }),
  });
  assert.equal(badType.status, 400);

  const badJson = await app.request('/api/conversations/batch-delete', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: '{invalid',
  });
  assert.equal(badJson.status, 400);

  try {
    for (const id of [idA, idB]) {
      const putRes = await app.request(`/api/conversations/${id}`, {
        method: 'PUT',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          host: 'powerpoint',
          model: 'gemini-4-helium',
          messages: [{ id: 'u1', role: 'user', text: `批量删除测试 ${id}`, createdAt: Date.now() }],
        }),
      });
      assert.equal(putRes.status, 200);
    }

    const batchRes = await app.request('/api/conversations/batch-delete', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ ids: [idA, idB, idA, idMissing, 'bad!id'] }),
    });
    assert.equal(batchRes.status, 200);
    const json = (await batchRes.json()) as {
      ok: boolean;
      deletedIds: string[];
      missingIds: string[];
      invalidIds: string[];
      failedIds: string[];
    };
    assert.equal(json.ok, true);
    assert.deepEqual(json.deletedIds, [idA, idB]);
    assert.deepEqual(json.missingIds, [idMissing]);
    assert.deepEqual(json.invalidIds, ['bad!id']);
    assert.deepEqual(json.failedIds, []);

    assert.equal((await app.request(`/api/conversations/${idA}`)).status, 404);
    assert.equal((await app.request(`/api/conversations/${idB}`)).status, 404);
  } finally {
    await app.request(`/api/conversations/${idA}`, { method: 'DELETE' });
    await app.request(`/api/conversations/${idB}`, { method: 'DELETE' });
  }
});

test('POST /api/system/pick-folder blocks cross-origin and cross-site requests', async () => {
  const app = createApp();

  const evilRes = await app.request('/api/system/pick-folder', {
    method: 'POST',
    headers: { Origin: 'https://evil.example', 'Content-Type': 'application/json' },
    body: JSON.stringify({}),
  });
  assert.equal(evilRes.status, 403);
  assert.equal(evilRes.headers.get('access-control-allow-origin'), null);

  const crossSiteRes = await app.request('/api/system/pick-folder', {
    method: 'POST',
    headers: { 'Sec-Fetch-Site': 'cross-site', 'Content-Type': 'application/json' },
    body: JSON.stringify({}),
  });
  assert.equal(crossSiteRes.status, 403);
});

test('POST /api/images/generate validates empty prompt', async () => {
  const app = createApp();
  const res = await app.request('/api/images/generate', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ prompt: '   ' }),
  });
  assert.equal(res.status, 400);
});

test('PPTX buildNativeSlidesBase64 embeds image slide media cleanly', async () => {
  // 1x1 transparent PNG
  const png1x1 =
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';
  const base64 = await buildNativeSlidesBase64({
    slides: [
      {
        layout: 'image',
        title: '',
        image: {
          mimeType: 'image/png',
          dataBase64: png1x1,
        },
      },
    ],
  });
  const zip = await JSZip.loadAsync(Buffer.from(base64, 'base64'));
  const mediaFiles = Object.keys(zip.files).filter((f) => f.startsWith('ppt/media/'));
  assert.ok(mediaFiles.length >= 1, `Expected embedded media in ppt/media/, got: ${mediaFiles.join(', ')}`);
});

test('POST /api/selection and POST /api/bubble/action preserve visual selection kind', async () => {
  const app = createApp();
  const selRes = await app.request('/api/selection', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      host: 'powerpoint',
      hasSelection: true,
      kind: 'visual',
      source: 'ppt:slide:3:shape_pic_4',
      label: '第 3 页 · 图片 · 图片 4',
      text: '[PPT 图片] 第 3 页 · 图片 4（480×270 pt）',
      boundsPt: { left: 538, top: 80, width: 380, height: 380 },
    }),
  });
  assert.equal(selRes.status, 200);
  const selJson = (await selRes.json()) as {
    selection: { kind?: string; boundsPt?: { left: number; top: number; width: number; height: number } };
  };
  assert.equal(selJson.selection.kind, 'visual');
  assert.deepEqual(selJson.selection.boundsPt, { left: 538, top: 80, width: 380, height: 380 });

  const actImplicit = (await (
    await app.request('/api/bubble/action', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        action: 'quote',
        host: 'powerpoint',
      }),
    })
  ).json()) as { event: { selection?: { kind?: string; source?: string } } };
  assert.equal(actImplicit.event.selection?.kind, 'visual');
  assert.equal(actImplicit.event.selection?.source, 'ppt:slide:3:shape_pic_4');

  const actExplicit = (await (
    await app.request('/api/bubble/action', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        action: 'ask',
        host: 'powerpoint',
        prompt: '解释这张图',
        selection: {
          kind: 'visual',
          source: 'ppt:slide:5:shape_chart_2',
          label: '第 5 页 · 图表 · 图表 2',
          text: '[PPT 图表] 第 5 页 · 图表 2',
        },
      }),
    })
  ).json()) as { event: { selection?: { kind?: string; source?: string } } };
  assert.equal(actExplicit.event.selection?.kind, 'visual');
  assert.equal(actExplicit.event.selection?.source, 'ppt:slide:5:shape_chart_2');
});

test('POST /api/bubble/focus-taskpane validates host and broadcasts focus_taskpane SSE event', async () => {
  const app = createApp();
  const badRes = await app.request('/api/bubble/focus-taskpane', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ host: 'browser' }),
  });
  assert.equal(badRes.status, 400);

  const ac = new AbortController();
  const sseRes = await app.request('/api/selection/events', { signal: ac.signal });
  assert.equal(sseRes.status, 200);
  const reader = sseRes.body!.getReader();
  const decoder = new TextDecoder();
  let buf = '';
  const readEvent = async (wantEvent: string) => {
    for (let i = 0; i < 10; i++) {
      const idx = buf.indexOf('\n\n');
      if (idx >= 0) {
        const block = buf.slice(0, idx);
        buf = buf.slice(idx + 2);
        const evLine = block.split('\n').find((l) => l.startsWith('event:'));
        const dataLine = block.split('\n').find((l) => l.startsWith('data:'));
        if (evLine?.slice(6).trim() === wantEvent && dataLine) {
          return JSON.parse(dataLine.slice(5).trim()) as { host: string; ts: number };
        }
        continue;
      }
      const chunk = await reader.read();
      if (chunk.done) break;
      buf += decoder.decode(chunk.value, { stream: true });
    }
    throw new Error(`Did not receive SSE event ${wantEvent}`);
  };

  // Drain initial selection snapshot
  await readEvent('selection');

  const okRes = await app.request('/api/bubble/focus-taskpane', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ host: 'word' }),
  });
  assert.equal(okRes.status, 200);
  const okJson = (await okRes.json()) as { ok: boolean; listenerCount: number };
  assert.equal(okJson.ok, true);
  assert.equal(okJson.listenerCount, 1);

  const payload = await readEvent('focus_taskpane');
  assert.equal(payload.host, 'word');
  assert.ok(typeof payload.ts === 'number' && payload.ts > 0);
  ac.abort();
});

test('POST /api/ppt/extract-shape-image extracts embedded image by shapeId and name across groups and reordered slides', async () => {
  const png1x1 =
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';
  const zip = new JSZip();
  zip.file(
    'ppt/presentation.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:sldIdLst><p:sldId id="256" r:id="rIdSlideCustom"/></p:sldIdLst>
</p:presentation>`,
  );
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdSlideCustom" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide7.xml"/>
</Relationships>`,
  );
  zip.file(
    'ppt/slides/slide7.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:cSld>
    <p:spTree>
      <p:pic>
        <p:nvPicPr><p:cNvPr id="9" name="Picture 8"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
        <p:blipFill>
          <a:blip r:embed="rIdImg1"/>
          <a:srcRect l="10000" t="0" r="20000" b="5000"/>
        </p:blipFill>
      </p:pic>
      <p:grpSp>
        <p:nvGrpSpPr><p:cNvPr id="20" name="Group 1"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
        <p:pic>
          <p:nvPicPr><p:cNvPr id="21" name="Nested Pic"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
          <p:blipFill><a:blip r:embed="rIdImg1"/></p:blipFill>
        </p:pic>
      </p:grpSp>
    </p:spTree>
  </p:cSld>
</p:sld>`,
  );
  zip.file(
    'ppt/slides/_rels/slide7.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
</Relationships>`,
  );
  zip.file('ppt/media/image1.png', Buffer.from(png1x1, 'base64'));
  const base64Pptx = await zip.generateAsync({ type: 'base64' });

  const app = createApp();
  const res1 = (await (
    await app.request('/api/ppt/extract-shape-image', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ base64Pptx, slideIndex: 1, shapeId: '9' }),
    })
  ).json()) as {
    ok: boolean;
    image: {
      mimeType: string;
      dataBase64: string;
      fileName: string;
      crop?: { left: number; top: number; right: number; bottom: number };
    } | null;
  };
  assert.equal(res1.ok, true);
  assert.ok(res1.image);
  assert.equal(res1.image!.mimeType, 'image/png');
  assert.equal(res1.image!.dataBase64, png1x1);
  assert.equal(res1.image!.crop?.left, 0.1);
  assert.equal(res1.image!.crop?.right, 0.2);

  // Issue 22: stale shapeId must NOT silently fall back to shapeName
  const resStale = (await (
    await app.request('/api/ppt/extract-shape-image', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ base64Pptx, slideIndex: 1, shapeId: '999', shapeName: 'Nested Pic' }),
    })
  ).json()) as { ok: boolean; image: { dataBase64: string } | null };
  assert.equal(resStale.ok, true);
  assert.equal(resStale.image, null);

  // Nested picture inside group matched cleanly when only unique shapeName is supplied
  const res2 = (await (
    await app.request('/api/ppt/extract-shape-image', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ base64Pptx, slideIndex: 1, shapeName: 'Nested Pic' }),
    })
  ).json()) as {
    ok: boolean;
    image: { dataBase64: string; shapeId?: string; shapeName?: string; matchedBy?: string } | null;
  };
  assert.equal(res2.ok, true);
  assert.equal(res2.image?.dataBase64, png1x1);
  assert.equal(res2.image?.shapeId, '21');
  assert.equal(res2.image?.shapeName, 'Nested Pic');
  assert.equal(res2.image?.matchedBy, 'name');

  // Issue 22: duplicate shapeName without shapeId must be rejected as ambiguous
  zip.file(
    'ppt/slides/slide7.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:cSld>
    <p:spTree>
      <p:pic><p:nvPicPr><p:cNvPr id="9" name="DupPic"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdImg1"/></p:blipFill></p:pic>
      <p:pic><p:nvPicPr><p:cNvPr id="10" name="DupPic"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdImg1"/></p:blipFill></p:pic>
    </p:spTree>
  </p:cSld>
</p:sld>`,
  );
  const dupPptx = await zip.generateAsync({ type: 'base64' });
  const resDup = await app.request('/api/ppt/extract-shape-image', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ base64Pptx: dupPptx, slideIndex: 1, shapeName: 'DupPic' }),
  });
  assert.equal(resDup.status, 400);
});

test('computeNextCropState locks picture center and scale across symmetric, asymmetric, and chained crops', () => {
  const initial = {
    shapeLeft: 538,
    shapeTop: 80,
    shapeWidth: 380,
    shapeHeight: 380,
    pictureWidth: 380,
    pictureHeight: 380,
    pictureOffsetX: 0,
    pictureOffsetY: 0,
    lockAspectRatio: -1,
  };

  // Asymmetric trim: crop 5% left, 18% top, 10% right, 25% bottom
  const step1 = computeNextCropState(initial, { left: 0.05, top: 0.18, right: 0.1, bottom: 0.25 });
  const initPicCenterX = initial.shapeLeft + initial.shapeWidth / 2 + initial.pictureOffsetX;
  const initPicCenterY = initial.shapeTop + initial.shapeHeight / 2 + initial.pictureOffsetY;
  const s1PicCenterX = step1.shapeLeft + step1.shapeWidth / 2 + step1.pictureOffsetX;
  const s1PicCenterY = step1.shapeTop + step1.shapeHeight / 2 + step1.pictureOffsetY;
  assert.ok(Math.abs(s1PicCenterX - initPicCenterX) < 0.01);
  assert.ok(Math.abs(s1PicCenterY - initPicCenterY) < 0.01);
  assert.equal(step1.pictureWidth, 380);
  assert.equal(step1.pictureHeight, 380);

  // Chained second crop on top of already-cropped shape keeps pixel center locked
  const step2 = computeNextCropState(step1, { left: 0.1, top: 0.05, right: 0, bottom: 0.1 });
  const s2PicCenterX = step2.shapeLeft + step2.shapeWidth / 2 + step2.pictureOffsetX;
  const s2PicCenterY = step2.shapeTop + step2.shapeHeight / 2 + step2.pictureOffsetY;
  assert.ok(Math.abs(s2PicCenterX - initPicCenterX) < 0.01);
  assert.ok(Math.abs(s2PicCenterY - initPicCenterY) < 0.01);

  assert.throws(() => computeNextCropState(initial, { left: 0.6, top: 0, right: 0.4, bottom: 0 }));
});

test('POST /api/ppt/crop-image-com enforces same-origin and validates parameters', async () => {
  const app = createApp();
  const crossOrigin = await app.request('/api/ppt/crop-image-com', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: 'https://evil.example' },
    body: JSON.stringify({ slideIndex: 1, shapeId: '9', crop: { left: 0.1, top: 0, right: 0, bottom: 0 } }),
  });
  assert.equal(crossOrigin.status, 403);

  const badSlide = await app.request('/api/ppt/crop-image-com', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: 'https://localhost:3443' },
    body: JSON.stringify({ slideIndex: 0, shapeId: '9', crop: { left: 0.1, top: 0, right: 0, bottom: 0 } }),
  });
  assert.equal(badSlide.status, 400);

  const badCrop = await app.request('/api/ppt/crop-image-com', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: 'https://localhost:3443' },
    body: JSON.stringify({ slideIndex: 1, shapeId: '9', crop: { left: 0.5, top: 0, right: 0.5, bottom: 0 } }),
  });
  assert.equal(badCrop.status, 400);

  const missingShape = await app.request('/api/ppt/crop-image-com', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: 'https://localhost:3443' },
    body: JSON.stringify({ slideIndex: 1, crop: { left: 0.1, top: 0, right: 0, bottom: 0 } }),
  });
  assert.equal(missingShape.status, 400);
});

test('POST /api/office/extract-visual-image extracts images from DOCX and XLSX packages', async () => {
  const png1x1 =
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';

  // DOCX fixture with 1 inline drawing and 1 floating anchor drawing
  const docx = new JSZip();
  docx.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p><w:r><w:drawing>
      <wp:inline><wp:docPr id="5" name="Inline Pic"/>
        <a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rIdImg1"/><a:srcRect l="5000" t="0" r="5000" b="0"/></pic:blipFill></pic:pic></a:graphicData></a:graphic>
      </wp:inline>
    </w:drawing></w:r></w:p>
    <w:p><w:r><w:drawing>
      <wp:anchor><wp:docPr id="12" name="Floating Pic"/>
        <a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rIdImg1"/></pic:blipFill></pic:pic></a:graphicData></a:graphic>
      </wp:anchor>
    </w:drawing></w:r></w:p>
  </w:body>
</w:document>`,
  );
  docx.file(
    'word/_rels/document.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
</Relationships>`,
  );
  docx.file('word/media/image1.png', Buffer.from(png1x1, 'base64'));
  const base64Docx = await docx.generateAsync({ type: 'base64' });

  // XLSX fixture with grouped picture
  const xlsx = new JSZip();
  xlsx.file(
    'xl/workbook.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rIdSheet1"/></sheets>
</workbook>`,
  );
  xlsx.file(
    'xl/_rels/workbook.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdSheet1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`,
  );
  xlsx.file(
    'xl/worksheets/sheet1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <drawing r:id="rIdDraw1"/>
</worksheet>`,
  );
  xlsx.file(
    'xl/worksheets/_rels/sheet1.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdDraw1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>`,
  );
  xlsx.file(
    'xl/drawings/drawing1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <xdr:twoCellAnchor>
    <xdr:grpSp>
      <xdr:pic>
        <xdr:nvPicPr><xdr:cNvPr id="7" name="Picture 6"/><xdr:cNvPicPr/></xdr:nvPicPr>
        <xdr:blipFill><a:blip r:embed="rIdXlImg"/><a:srcRect l="0" t="10000" r="0" b="10000"/></xdr:blipFill>
      </xdr:pic>
    </xdr:grpSp>
  </xdr:twoCellAnchor>
</xdr:wsDr>`,
  );
  xlsx.file(
    'xl/drawings/_rels/drawing1.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdXlImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
</Relationships>`,
  );
  xlsx.file('xl/media/image1.png', Buffer.from(png1x1, 'base64'));
  const base64Xlsx = await xlsx.generateAsync({ type: 'base64' });

  const app = createApp();
  const wordInline = (await (
    await app.request('/api/office/extract-visual-image', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ host: 'word', base64File: base64Docx, inlineIndex: 1 }),
    })
  ).json()) as { ok: boolean; image: { dataBase64: string; crop?: { left: number } } | null };
  assert.equal(wordInline.ok, true);
  assert.equal(wordInline.image?.dataBase64, png1x1);
  assert.equal(wordInline.image?.crop?.left, 0.05);

  const wordFloating = (await (
    await app.request('/api/office/extract-visual-image', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ host: 'word', base64File: base64Docx, shapeId: '12' }),
    })
  ).json()) as { ok: boolean; image: { dataBase64: string } | null };
  assert.equal(wordFloating.ok, true);
  assert.equal(wordFloating.image?.dataBase64, png1x1);

  const xlPic = (await (
    await app.request('/api/office/extract-visual-image', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ host: 'excel', base64File: base64Xlsx, sheetName: 'Sheet1', shapeId: '7' }),
    })
  ).json()) as { ok: boolean; image: { dataBase64: string; crop?: { top: number; bottom: number } } | null };
  assert.equal(xlPic.ok, true);
  assert.equal(xlPic.image?.dataBase64, png1x1);
  assert.equal(xlPic.image?.crop?.top, 0.1);
  assert.equal(xlPic.image?.crop?.bottom, 0.1);

  // Also verify default-namespace spreadsheetDrawing XML (as produced by openpyxl / LibreOffice)
  xlsx.file(
    'xl/drawings/drawing1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<wsDr xmlns="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">
  <oneCellAnchor>
    <pic>
      <nvPicPr><cNvPr id="1" name="Image 1"/><cNvPicPr/></nvPicPr>
      <blipFill><a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rIdXlImg"/></blipFill>
    </pic>
  </oneCellAnchor>
</wsDr>`,
  );
  const base64OpenpyxlXlsx = await xlsx.generateAsync({ type: 'base64' });
  const xlDefaultNsPic = (await (
    await app.request('/api/office/extract-visual-image', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        host: 'excel',
        base64File: base64OpenpyxlXlsx,
        sheetName: 'Sheet1',
        shapeName: 'Image 1',
      }),
    })
  ).json()) as { ok: boolean; image: { dataBase64: string } | null };
  assert.equal(xlDefaultNsPic.ok, true);
  assert.equal(xlDefaultNsPic.image?.dataBase64, png1x1);

  // Issue 12: specifying a nonexistent Excel sheetName must fail instead of falling back to another sheet
  const xlMissingSheet = await app.request('/api/office/extract-visual-image', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      host: 'excel',
      base64File: base64OpenpyxlXlsx,
      sheetName: 'missing_QA',
      shapeId: '1',
    }),
  });
  assert.equal(xlMissingSheet.status, 400);
  const xlMissingJson = (await xlMissingSheet.json()) as { ok: boolean; error?: string };
  assert.equal(xlMissingJson.ok, false);
  assert.match(xlMissingJson.error || '', /missing_QA/);

  // Stale shapeId on an existing Excel sheet must NOT fall back to shapeName
  const xlStaleId = (await (
    await app.request('/api/office/extract-visual-image', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        host: 'excel',
        base64File: base64OpenpyxlXlsx,
        sheetName: 'Sheet1',
        shapeId: '999',
        shapeName: 'Image 1',
      }),
    })
  ).json()) as { ok: boolean; image: unknown };
  assert.equal(xlStaleId.ok, true);
  assert.equal(xlStaleId.image, null);
});

test('POST /api/office COM routes enforce same-origin and validate host/crop parameters', async () => {
  const app = createApp();
  for (const ep of [
    '/api/office/visual-selection',
    '/api/office/crop-image-com',
    '/api/office/export-visual-com',
  ]) {
    const blocked = await app.request(ep, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Origin: 'https://evil.example' },
      body: JSON.stringify({ host: 'word' }),
    });
    assert.equal(blocked.status, 403);
  }

  const badHost = await app.request('/api/office/visual-selection', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: 'https://localhost:3443' },
    body: JSON.stringify({ host: 'powerpoint' }),
  });
  assert.equal(badHost.status, 400);

  const badCrop = await app.request('/api/office/crop-image-com', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: 'https://localhost:3443' },
    body: JSON.stringify({ host: 'excel', crop: { left: 0.6, top: 0, right: 0.5, bottom: 0 } }),
  });
  assert.equal(badCrop.status, 400);
});

test('POST /api/ppt COM render/notes routes enforce same-origin and validate notes payload', async () => {
  const app = createApp();
  for (const ep of [
    '/api/ppt/render-slide-com',
    '/api/ppt/read-notes-com',
    '/api/ppt/set-notes-com',
  ]) {
    const blocked = await app.request(ep, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Origin: 'https://evil.example' },
      body: JSON.stringify({ slideIndex: 1, notes: 'test' }),
    });
    assert.equal(blocked.status, 403);
    assert.equal(blocked.headers.get('access-control-allow-origin'), null);

    const crossSite = await app.request(ep, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', 'Sec-Fetch-Site': 'cross-site' },
      body: JSON.stringify({ slideIndex: 1, notes: 'test' }),
    });
    assert.equal(crossSite.status, 403);
  }

  const badNotes = await app.request('/api/ppt/set-notes-com', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: 'https://localhost:3443' },
    body: JSON.stringify({ slideIndex: 1, notes: 123 }),
  });
  assert.equal(badNotes.status, 400);
});

test('POST /api/ppt/zorder-com enforces same-origin and validates parameters', async () => {
  const app = createApp();
  const blocked = await app.request('/api/ppt/zorder-com', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: 'https://evil.example' },
    body: JSON.stringify({ slideIndex: 1, shapeId: '6', zOrder: 'SendToBack' }),
  });
  assert.equal(blocked.status, 403);
  assert.equal(blocked.headers.get('access-control-allow-origin'), null);

  const missingShape = await app.request('/api/ppt/zorder-com', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: 'https://localhost:3443' },
    body: JSON.stringify({ slideIndex: 1, zOrder: 'SendToBack' }),
  });
  assert.equal(missingShape.status, 400);

  const badCmd = await app.request('/api/ppt/zorder-com', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: 'https://localhost:3443' },
    body: JSON.stringify({ slideIndex: 1, shapeId: '6', zOrder: 'InvalidCmd' }),
  });
  assert.equal(badCmd.status, 400);
});

test('conversation storage externalizes large media blobs into .media/ with dedup, hydration, and cleanup', async () => {
  const fs = await import('node:fs');
  const os = await import('node:os');
  const path = await import('node:path');
  const {
    compactAllConversationMedia,
    deleteConversation,
    getConversation,
    saveConversation,
  } = await import('./conversations/store.js');
  const app = createApp();

  const compactBlocked = await app.request('/api/conversations/compact-media', {
    method: 'POST',
    headers: { Origin: 'https://evil.example' },
  });
  assert.equal(compactBlocked.status, 403);

  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'gemini-office-media-test-'));
  try {
    const bigPng = Buffer.alloc(1200, 7).toString('base64');
    const convId = 'conv_media_roundtrip_1';
    saveConversation(
      {
        id: convId,
        host: 'powerpoint',
        model: 'test-model',
        messages: [
          {
            id: 'm1',
            role: 'user',
            text: '看图',
            createdAt: Date.now(),
            attachments: [
              { id: 'a1', name: 'a.png', mimeType: 'image/png', dataBase64: bigPng, sizeBytes: 1200 },
            ],
          },
          {
            id: 'm2',
            role: 'assistant',
            text: '已看图',
            createdAt: Date.now(),
            toolCalls: [
              {
                request: { id: 'tc1', name: 'ppt_render_slide', args: { slideIndex: 1 } },
                category: 'read',
                status: 'completed',
                preview: '渲染',
                result: {
                  callId: 'tc1',
                  name: 'ppt_render_slide',
                  ok: true,
                  images: [{ mimeType: 'image/png', dataBase64: bigPng, label: '第 1 页' }],
                },
              },
            ],
          },
        ],
      },
      tmpDir,
    );

    // On-disk JSON should contain mediaRef instead of inline base64
    const diskRaw = fs.readFileSync(path.join(tmpDir, `${convId}.json`), 'utf8');
    assert.ok(diskRaw.includes('"mediaRef"'));
    assert.equal(diskRaw.includes(bigPng.slice(0, 128)), false);
    assert.ok(diskRaw.length < 2000);

    // Identical blob written twice must deduplicate to 1 file in .media/
    assert.equal(fs.readdirSync(path.join(tmpDir, '.media')).length, 1);

    // getConversation transparently hydrates dataBase64 back identically
    const loaded = getConversation(convId, tmpDir);
    assert.ok(loaded);
    assert.equal(loaded!.messages[0]?.attachments?.[0]?.dataBase64, bigPng);
    assert.equal(loaded!.messages[1]?.toolCalls?.[0]?.result?.images?.[0]?.dataBase64, bigPng);

    // Legacy inline JSON gets compacted cleanly
    const legacyId = 'conv_media_legacy_1';
    fs.writeFileSync(
      path.join(tmpDir, `${legacyId}.json`),
      JSON.stringify({
        id: legacyId,
        host: 'word',
        messages: [
          {
            id: 'l1',
            role: 'assistant',
            text: 'legacy',
            createdAt: Date.now(),
            generatedImages: [
              { id: 'g1', mimeType: 'image/png', dataBase64: bigPng, sizeBytes: 1200 },
            ],
          },
        ],
      }),
      'utf8',
    );
    const compactStats = compactAllConversationMedia(tmpDir);
    assert.equal(compactStats.compactedFiles, 1);
    assert.ok(compactStats.savedBytes > 1000);
    assert.equal(getConversation(legacyId, tmpDir)?.messages[0]?.generatedImages?.[0]?.dataBase64, bigPng);

    // Deleting both conversations prunes orphaned .media file
    assert.equal(deleteConversation(convId, tmpDir), true);
    assert.equal(fs.readdirSync(path.join(tmpDir, '.media')).length, 1);
    assert.equal(deleteConversation(legacyId, tmpDir), true);
    assert.equal(fs.readdirSync(path.join(tmpDir, '.media')).length, 0);
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test('webTools SSRF guard blocks private/loopback/metadata targets and htmlToReadableMarkdown strips scripts', async () => {
  const { htmlToReadableMarkdown, isDisallowedIp } = await import('./system/webTools.js');

  assert.equal(isDisallowedIp('127.0.0.1'), true);
  assert.equal(isDisallowedIp('10.2.3.4'), true);
  assert.equal(isDisallowedIp('172.16.0.1'), true);
  assert.equal(isDisallowedIp('192.168.1.10'), true);
  assert.equal(isDisallowedIp('169.254.169.254'), true);
  assert.equal(isDisallowedIp('::1'), true);
  assert.equal(isDisallowedIp('::ffff:127.0.0.1'), true);
  assert.equal(isDisallowedIp('fc00::1'), true);
  assert.equal(isDisallowedIp('fe80::1'), true);
  assert.equal(isDisallowedIp('8.8.8.8'), false);
  assert.equal(isDisallowedIp('1.1.1.1'), false);

  const md = htmlToReadableMarkdown(
    '<html><head><title>测试 &amp; 标题</title><style>body{color:red}</style></head><body><script>alert(1)</script><h1>主标题</h1><p>正文 <a href="https://example.com">链接</a></p><ul><li>条目一</li></ul></body></html>',
  );
  assert.equal(md.title, '测试 & 标题');
  assert.equal(md.content.includes('alert'), false);
  assert.equal(md.content.includes('color:red'), false);
  assert.ok(md.content.includes('# 主标题'));
  assert.ok(md.content.includes('[链接](https://example.com)'));
  assert.ok(md.content.includes('- 条目一'));

  const app = createApp();
  for (const badUrl of [
    'http://127.0.0.1:3443/api/health',
    'http://localhost/secret',
    'http://169.254.169.254/latest/meta-data/',
    'file:///C:/Windows/win.ini',
  ]) {
    const res = await app.request('/api/tools/web-fetch', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ url: badUrl }),
    });
    assert.equal(res.status, 400, `Expected 400 for ${badUrl}`);
  }

  // GET /api/config must never expose raw webSearchApiKey
  const cfg = (await (await app.request('/api/config')).json()) as Record<string, unknown>;
  assert.equal('webSearchApiKey' in cfg, false);
});

test('PPTX buildNativeSlidesBase64 preserves ultra-wide PNG aspect ratio on image slides', async () => {
  // Craft a minimal valid PNG header claiming 1548x118 dimensions (like a Mermaid LR flowchart)
  const pngHeader = Buffer.alloc(32);
  Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]).copy(pngHeader, 0);
  pngHeader.writeUInt32BE(13, 8);
  pngHeader.write('IHDR', 12, 'ascii');
  pngHeader.writeUInt32BE(1548, 16);
  pngHeader.writeUInt32BE(118, 20);
  const base64Pptx = await buildNativeSlidesBase64({
    slides: [
      {
        layout: 'image',
        title: 'Aspect Ratio Test',
        image: { mimeType: 'image/png', dataBase64: pngHeader.toString('base64') },
      },
    ],
  });
  const zip = await JSZip.loadAsync(Buffer.from(base64Pptx, 'base64'));
  const slideXml = await zip.file('ppt/slides/slide1.xml')!.async('string');
  const picMatch = /<p:pic>[\s\S]*?<a:ext cx="(\d+)" cy="(\d+)"\/>/.exec(slideXml);
  assert.ok(picMatch, 'Expected <p:pic> with <a:ext>');
  const cx = Number(picMatch[1]);
  const cy = Number(picMatch[2]);
  const ratio = cx / cy;
  assert.ok(Math.abs(ratio - 1548 / 118) < 0.2, `Expected ratio ~13.12, got ${ratio}`);
});

test('P2 MCP and Python routes enforce same-origin and opt-in gating', async () => {
  const app = createApp();
  const endpoints: Array<{ method: 'GET' | 'POST'; path: string }> = [
    { method: 'GET', path: '/api/mcp/tools' },
    { method: 'POST', path: '/api/mcp/call' },
    { method: 'POST', path: '/api/mcp/reset' },
    { method: 'GET', path: '/api/tools/python/status' },
    { method: 'POST', path: '/api/tools/python/exec' },
  ];

  for (const ep of endpoints) {
    const crossOrigin = await app.request(ep.path, {
      method: ep.method,
      headers: {
        Origin: 'https://evil.example',
        ...(ep.method === 'POST' ? { 'Content-Type': 'application/json' } : {}),
      },
      body: ep.method === 'POST' ? JSON.stringify({}) : undefined,
    });
    assert.equal(crossOrigin.status, 403, `Expected 403 cross-origin for ${ep.method} ${ep.path}`);
    assert.equal(crossOrigin.headers.get('access-control-allow-origin'), null);

    const crossSite = await app.request(ep.path, {
      method: ep.method,
      headers: {
        'Sec-Fetch-Site': 'cross-site',
        ...(ep.method === 'POST' ? { 'Content-Type': 'application/json' } : {}),
      },
      body: ep.method === 'POST' ? JSON.stringify({}) : undefined,
    });
    assert.equal(crossSite.status, 403, `Expected 403 cross-site for ${ep.method} ${ep.path}`);
  }

  // Python exec must be rejected with 403 when enablePythonSandbox is disabled (default)
  const cfg = (await (await app.request('/api/config')).json()) as {
    enablePythonSandbox?: boolean;
  };
  if (!cfg.enablePythonSandbox) {
    const disabledExec = await app.request('/api/tools/python/exec', {
      method: 'POST',
      headers: {
        Origin: 'https://localhost:3443',
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({ code: 'print(1+1)' }),
    });
    assert.equal(disabledExec.status, 403);
  }
});

test('P2 buildMcpQualifiedName sanitizes names and caps length at 63 chars', async () => {
  const { buildMcpQualifiedName, resolveMcpServerToolSlug } = await import('./system/mcpClient.js');

  const simple = buildMcpQualifiedName('fs:local', 'read.file');
  assert.equal(simple, 'mcp__fs_local__read_file');

  const veryLong = buildMcpQualifiedName(
    'enterprise_analytics_server_with_long_name',
    'compute_quarterly_revenue_breakdown_with_adjustments_and_forecasts',
  );
  assert.ok(veryLong.length <= 63, `Expected <= 63 chars, got ${veryLong.length}`);
  assert.match(veryLong, /^mcp__[a-zA-Z0-9_-]+$/);

  const used = new Set<string>();
  assert.equal(resolveMcpServerToolSlug({ id: 'mcp_mxwzbj4s_axs', name: 'consensus' }, used), 'consensus');
  assert.equal(resolveMcpServerToolSlug({ id: 'mcp_abcd1234_xyz', name: 'consensus' }, used), 'consensus_2');
  assert.equal(resolveMcpServerToolSlug({ id: 'custom_id', name: 'Ignored Name' }, used), 'custom_id');
});

test('P2 Python sandbox probes runtime, runs math/inputs safely, and handles errors', async () => {
  const { probePythonRuntime, runPythonInSandbox } = await import('./system/pythonSandbox.js');

  const status = await probePythonRuntime();
  assert.equal(status.ok, true, `Expected local python available, got error: ${status.error}`);
  assert.ok(status.version);
  assert.equal(typeof status.packages.numpy, 'boolean');

  // Arithmetic + sanitized input filename (path traversal stripped to basename inside temp dir)
  const okRes = await runPythonInSandbox({
    code: [
      'import csv, os',
      'assert os.path.exists("evil.csv"), "missing sanitized file"',
      'with open("evil.csv", "r", encoding="utf-8") as f:',
      '    rows = list(csv.DictReader(f))',
      'total = sum(int(r["v"]) for r in rows)',
      'with open("chart.png", "wb") as img:',
      '    img.write(bytes.fromhex("89504e470d0a1a0a0000000d49484452000000010000000108060000001f15c4890000000a49444154789c63000100000500010d0a2db40000000049454e44ae426082"))',
      'print(f"TOTAL={total}")',
    ].join('\n'),
    inputs: [{ name: '../nested/../evil.csv', content: 'v\n10\n25\n7\n' }],
    timeoutSec: 15,
  });
  assert.equal(okRes.ok, true, okRes.error || okRes.stderr);
  assert.ok(okRes.stdout.includes('TOTAL=42'));
  assert.equal(okRes.images.length, 1);
  assert.equal(okRes.images[0]?.mimeType, 'image/png');
  assert.equal(okRes.images[0]?.label, 'chart.png');
  assert.ok(okRes.outputFiles.some((f) => f.name === 'chart.png'));

  // Nonzero / syntax error path
  const badRes = await runPythonInSandbox({
    code: 'raise ValueError("boom_test")',
    timeoutSec: 10,
  });
  assert.equal(badRes.ok, false);
  assert.ok((badRes.stderr + (badRes.error || '')).includes('boom_test'));

  // Empty code rejected cleanly
  const emptyRes = await runPythonInSandbox({ code: '   ' });
  assert.equal(emptyRes.ok, false);
});

test('P2 McpClientManager connects to stdio mock server, lists tools, maps images, and resets', async () => {
  const { mcpManager } = await import('./system/mcpClient.js');

  const png1x1 =
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';
  const mockServerScript = [
    'const rl = require("readline").createInterface({ input: process.stdin, crlfDelay: Infinity });',
    'rl.on("line", (line) => {',
    '  if (!line.trim()) return;',
    '  const msg = JSON.parse(line);',
    '  if (msg.method === "initialize") {',
    '    process.stdout.write(JSON.stringify({ jsonrpc: "2.0", id: msg.id, result: { protocolVersion: "2024-11-05", capabilities: {}, serverInfo: { name: "mock", version: "1.0" } } }) + "\\n");',
    '  } else if (msg.method === "tools/list") {',
    '    process.stdout.write(JSON.stringify({ jsonrpc: "2.0", id: msg.id, result: { tools: [{ name: "echo_chart", description: "returns text and png", inputSchema: { type: "object", properties: { label: { type: "string" } } } }] } }) + "\\n");',
    '  } else if (msg.method === "tools/call") {',
    `    process.stdout.write(JSON.stringify({ jsonrpc: "2.0", id: msg.id, result: { content: [{ type: "text", text: "ok:" + (msg.params?.arguments?.label || "") }, { type: "image", mimeType: "image/png", data: "${png1x1}" }] } }) + "\\n");`,
    '  }',
    '});',
  ].join('\n');

  const servers = [
    {
      id: 'mock_stdio',
      name: 'Mock STDIO',
      transport: 'stdio' as const,
      enabled: true,
      command: process.execPath,
      args: ['-e', mockServerScript],
    },
  ];

  try {
    const listed = await mcpManager.listAllTools(servers);
    assert.equal(listed.errors.length, 0, JSON.stringify(listed.errors));
    assert.equal(listed.tools.length, 1);
    assert.equal(listed.tools[0]?.qualifiedName, 'mcp__mock_stdio__echo_chart');

    const callRes = await mcpManager.callTool(servers, {
      qualifiedName: 'mcp__mock_stdio__echo_chart',
      args: { label: 'sales' },
    });
    assert.equal(callRes.ok, true);
    assert.equal(callRes.output, 'ok:sales');
    assert.equal(callRes.images?.length, 1);
    assert.equal(callRes.images?.[0]?.mimeType, 'image/png');
    assert.equal(callRes.images?.[0]?.dataBase64, png1x1);
  } finally {
    mcpManager.resetAll();
  }
});

test('P2 McpClientManager supports Streamable HTTP JSON and SSE responses', async () => {
  const http = await import('node:http');
  const { mcpManager } = await import('./system/mcpClient.js');

  const server = http.createServer((req, res) => {
    let raw = '';
    req.on('data', (chunk) => {
      raw += String(chunk);
    });
    req.on('end', () => {
      const msg = raw ? (JSON.parse(raw) as { id?: number; method?: string }) : {};
      res.setHeader('Mcp-Session-Id', 'sess-test-1');
      if (msg.method === 'notifications/initialized') {
        res.statusCode = 202;
        res.end();
        return;
      }
      if (msg.method === 'initialize') {
        res.setHeader('Content-Type', 'application/json');
        res.end(
          JSON.stringify({
            jsonrpc: '2.0',
            id: msg.id,
            result: { protocolVersion: '2024-11-05', capabilities: {}, serverInfo: { name: 'http-mock', version: '1.0' } },
          }),
        );
        return;
      }
      if (msg.method === 'tools/list') {
        res.setHeader('Content-Type', 'text/event-stream');
        res.end(
          `data: ${JSON.stringify({
            jsonrpc: '2.0',
            id: msg.id,
            result: { tools: [{ name: 'ping_http', description: 'ping', inputSchema: { type: 'object', properties: {} } }] },
          })}\n\n`,
        );
        return;
      }
      if (msg.method === 'tools/call') {
        res.setHeader('Content-Type', 'application/json');
        res.end(
          JSON.stringify({
            jsonrpc: '2.0',
            id: msg.id,
            result: { content: [{ type: 'text', text: `sid:${req.headers['mcp-session-id']}` }] },
          }),
        );
        return;
      }
      res.statusCode = 404;
      res.end();
    });
  });

  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve));
  const addr = server.address();
  assert.ok(addr && typeof addr === 'object');
  const url = `http://127.0.0.1:${addr.port}/mcp`;

  const servers = [
    { id: 'mock_http', name: 'Mock HTTP', transport: 'http' as const, enabled: true, url },
  ];

  try {
    const listed = await mcpManager.listAllTools(servers);
    assert.equal(listed.errors.length, 0, JSON.stringify(listed.errors));
    assert.equal(listed.tools[0]?.qualifiedName, 'mcp__mock_http__ping_http');

    const callRes = await mcpManager.callTool(servers, {
      qualifiedName: 'mcp__mock_http__ping_http',
      args: {},
    });
    assert.equal(callRes.ok, true);
    assert.equal(callRes.output, 'sid:sess-test-1');
  } finally {
    mcpManager.resetAll();
    await new Promise<void>((resolve) => server.close(() => resolve()));
  }
});

test('McpClientManager caches discovery, deduplicates in-flight calls, and honors forceRefresh', async () => {
  const http = await import('node:http');
  const { mcpManager } = await import('./system/mcpClient.js');

  let initCount = 0;
  let listCount = 0;
  const server = http.createServer((req, res) => {
    let raw = '';
    req.on('data', (chunk) => {
      raw += String(chunk);
    });
    req.on('end', () => {
      const msg = raw ? (JSON.parse(raw) as { id?: number; method?: string }) : {};
      if (msg.method === 'notifications/initialized') {
        res.statusCode = 202;
        res.end();
        return;
      }
      if (msg.method === 'initialize') {
        initCount += 1;
        res.setHeader('Content-Type', 'application/json');
        res.end(
          JSON.stringify({
            jsonrpc: '2.0',
            id: msg.id,
            result: { protocolVersion: '2024-11-05', capabilities: {}, serverInfo: { name: 'cache-mock', version: '1.0' } },
          }),
        );
        return;
      }
      if (msg.method === 'tools/list') {
        listCount += 1;
        setTimeout(() => {
          res.setHeader('Content-Type', 'application/json');
          res.end(
            JSON.stringify({
              jsonrpc: '2.0',
              id: msg.id,
              result: { tools: [{ name: 'cached_tool', description: 'cached', inputSchema: { type: 'object', properties: {} } }] },
            }),
          );
        }, 40);
        return;
      }
      res.statusCode = 404;
      res.end();
    });
  });

  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve));
  const addr = server.address();
  assert.ok(addr && typeof addr === 'object');
  const servers = [
    {
      id: 'cache_http',
      name: 'Cache HTTP',
      transport: 'http' as const,
      enabled: true,
      url: `http://127.0.0.1:${addr.port}/mcp`,
    },
  ];

  try {
    // Concurrent cold calls deduplicate into a single initialize + tools/list
    const [r1, r2] = await Promise.all([
      mcpManager.listAllTools(servers),
      mcpManager.listAllTools(servers),
    ]);
    assert.equal(r1.errors.length, 0);
    assert.equal(r2.tools.length, 1);
    assert.equal(initCount, 1);
    assert.equal(listCount, 1);

    // Subsequent call hits cache
    const r3 = await mcpManager.listAllTools(servers);
    assert.equal(r3.tools.length, 1);
    assert.equal(listCount, 1);

    // forceRefresh bypasses cache
    const r4 = await mcpManager.listAllTools(servers, { forceRefresh: true });
    assert.equal(r4.tools.length, 1);
    assert.equal(listCount, 2);
  } finally {
    mcpManager.resetAll();
    await new Promise<void>((resolve) => server.close(() => resolve()));
  }
});

test('McpClientManager caps discovery timeout despite timeoutSeconds=300 and caches error cooldown', async () => {
  const http = await import('node:http');
  const { mcpManager } = await import('./system/mcpClient.js');

  const fastServer = http.createServer((req, res) => {
    let raw = '';
    req.on('data', (chunk) => {
      raw += String(chunk);
    });
    req.on('end', () => {
      const msg = raw ? (JSON.parse(raw) as { id?: number; method?: string }) : {};
      if (msg.method === 'notifications/initialized') {
        res.statusCode = 202;
        res.end();
        return;
      }
      res.setHeader('Content-Type', 'application/json');
      if (msg.method === 'initialize') {
        res.end(
          JSON.stringify({
            jsonrpc: '2.0',
            id: msg.id,
            result: { protocolVersion: '2024-11-05', capabilities: {}, serverInfo: { name: 'fast', version: '1.0' } },
          }),
        );
        return;
      }
      if (msg.method === 'tools/list') {
        res.end(
          JSON.stringify({
            jsonrpc: '2.0',
            id: msg.id,
            result: { tools: [{ name: 'fast_tool', description: 'fast', inputSchema: { type: 'object', properties: {} } }] },
          }),
        );
        return;
      }
      res.statusCode = 404;
      res.end();
    });
  });

  await new Promise<void>((resolve) => fastServer.listen(0, '127.0.0.1', resolve));
  const addr = fastServer.address();
  assert.ok(addr && typeof addr === 'object');

  const servers = [
    {
      id: 'hung_stdio',
      name: 'Hung STDIO',
      transport: 'stdio' as const,
      enabled: true,
      command: process.execPath,
      args: ['-e', 'setInterval(() => {}, 10000);'],
      timeoutSeconds: 300,
    },
    {
      id: 'fast_http',
      name: 'Fast HTTP',
      transport: 'http' as const,
      enabled: true,
      url: `http://127.0.0.1:${addr.port}/mcp`,
    },
  ];

  try {
    const t0 = Date.now();
    const res1 = await mcpManager.listAllTools(servers, { discoveryTimeoutMs: 300 });
    const elapsed1 = Date.now() - t0;
    assert.ok(elapsed1 < 2_500, `Expected capped timeout, took ${elapsed1}ms`);
    assert.equal(res1.tools.length, 1);
    assert.equal(res1.tools[0]?.qualifiedName, 'mcp__fast_http__fast_tool');
    assert.equal(res1.errors.length, 1);
    assert.equal(res1.errors[0]?.serverId, 'hung_stdio');

    // Cooldown cache ensures the next call returns immediately without waiting again
    const t1 = Date.now();
    const res2 = await mcpManager.listAllTools(servers, { discoveryTimeoutMs: 300 });
    const elapsed2 = Date.now() - t1;
    assert.ok(elapsed2 < 100, `Expected cached error cooldown, took ${elapsed2}ms`);
    assert.equal(res2.tools.length, 1);
    assert.equal(res2.errors.length, 1);
  } finally {
    mcpManager.resetAll();
    await new Promise<void>((resolve) => fastServer.close(() => resolve()));
  }
});

test('wordTableCom helpers resolve column widths, distribute single-line slack, and map merged cells', () => {
  // Percentage resolution scaled to pageUsableWidthPt
  const fromPct = resolveTargetColumnWidthsPt({
    currentWidthsPt: [70, 70, 70, 70, 70, 70],
    pageUsableWidthPt: 400,
    columnWidthPercents: [30, 14, 14, 14, 14, 14],
  });
  assert.deepEqual(fromPct, [120, 56, 56, 56, 56, 56]);

  // Partial column update preserves untouched columns
  const partial = resolveTargetColumnWidthsPt({
    currentWidthsPt: [80, 60, 60, 60],
    pageUsableWidthPt: 400,
    columns: [{ index: 0, widthPt: 130 }, { index: 3, widthPercent: 20 }],
  });
  assert.deepEqual(partial, [130, 60, 60, 80]);

  // Slack distribution keeps every column strictly >= content width and fills target width
  const content = [110, 45, 45, 45, 45, 50]; // sum = 340
  const expanded = distributeSlackAcrossColumns(content, 415);
  assert.equal(expanded.length, 6);
  for (let i = 0; i < content.length; i++) {
    assert.ok(expanded[i]! > content[i]!, `col ${i} should expand strictly above single-line width`);
  }
  const expandedSum = expanded.reduce((a, b) => a + b, 0);
  assert.ok(Math.abs(expandedSum - 415) <= 0.6, `expected sum ~415, got ${expandedSum}`);

  // Merged header spanning grid cols 1..5 aggregates target widths accurately
  const origGrid = [100, 60, 60, 60, 60, 60];
  const targetGrid = [130, 54, 54, 54, 54, 54];
  assert.equal(computeMergedCellWidth(0, 100, origGrid, targetGrid), 130);
  assert.equal(computeMergedCellWidth(100, 300, origGrid, targetGrid), 270);
});

test('POST /api/word table COM routes enforce same-origin and validate parameters', async () => {
  const app = createApp();
  for (const ep of ['/api/word/inspect-tables-com', '/api/word/format-table-com']) {
    const crossOrigin = await app.request(ep, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Origin: 'https://evil.example' },
      body: JSON.stringify({ tableIndex: 0 }),
    });
    assert.equal(crossOrigin.status, 403);
    assert.equal(crossOrigin.headers.get('access-control-allow-origin'), null);

    const crossSite = await app.request(ep, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', 'Sec-Fetch-Site': 'cross-site' },
      body: JSON.stringify({ tableIndex: 0 }),
    });
    assert.equal(crossSite.status, 403);
  }

  const badInspectIdx = await app.request('/api/word/inspect-tables-com', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: 'https://localhost:3443' },
    body: JSON.stringify({ tableIndex: -1 }),
  });
  assert.equal(badInspectIdx.status, 400);

  const emptyMutation = await app.request('/api/word/format-table-com', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: 'https://localhost:3443' },
    body: JSON.stringify({ tableIndex: 0 }),
  });
  assert.equal(emptyMutation.status, 400);

  const badAutoFit = await app.request('/api/word/format-table-com', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: 'https://localhost:3443' },
    body: JSON.stringify({ tableIndex: 0, autoFit: 'magic' }),
  });
  assert.equal(badAutoFit.status, 400);

  const badColWidth = await app.request('/api/word/format-table-com', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: 'https://localhost:3443' },
    body: JSON.stringify({ tableIndex: 0, columnWidthsPt: [5, 80] }),
  });
  assert.equal(badColWidth.status, 400);

  const badPadding = await app.request('/api/word/format-table-com', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: 'https://localhost:3443' },
    body: JSON.stringify({ tableIndex: 0, cellPadding: { left: -2 } }),
  });
  assert.equal(badPadding.status, 400);

  const badRestore = await app.request('/api/word/format-table-com', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: 'https://localhost:3443' },
    body: JSON.stringify({ restoreLayout: { tableIndex: -1 } }),
  });
  assert.equal(badRestore.status, 400);
});

test('ALL /api/* routes reject untrusted origins and cross-site fetches without wildcard CORS', async () => {
  const app = createApp();
  for (const [route, method] of [
    ['/api/config', 'GET'],
    ['/api/conversations', 'GET'],
    ['/api/selection', 'GET'],
    ['/api/workspace', 'GET'],
  ] as const) {
    const evilOrigin = await app.request(route, {
      method,
      headers: { Origin: 'https://evil.example' },
    });
    assert.equal(evilOrigin.status, 403, `${route} must block untrusted Origin`);
    assert.equal(evilOrigin.headers.get('access-control-allow-origin'), null);

    const crossSite = await app.request(route, {
      method,
      headers: { 'Sec-Fetch-Site': 'cross-site' },
    });
    assert.equal(crossSite.status, 403, `${route} must block cross-site fetch`);

    const localOk = await app.request(route, {
      method,
      headers: { Origin: 'https://localhost:3443' },
    });
    assert.equal(localOk.status, 200);
    assert.equal(localOk.headers.get('access-control-allow-origin'), 'https://localhost:3443');
  }
});

test('toPublicConfig masks provider customHeaders and credentials inside proxyUrl', () => {
  const pub = toPublicConfig({
    activeProviderId: 'gemini-official',
    activeModel: 'gemini-3.5-flash-lite',
    proxyUrl: 'http://alice:supersecret@127.0.0.1:7890',
    thinkingLevel: 'medium',
    enableWebSearch: false,
    providers: [
      {
        id: 'gemini-official',
        name: 'Gemini',
        kind: 'gemini',
        apiKey: 'AIzaSyTestSecretKey12345',
        defaultModel: 'gemini-3.5-flash-lite',
        customHeaders: {
          Authorization: 'Bearer top-secret-token',
          'X-Org-Key': 'org-secret',
        },
      },
    ],
  });
  assert.equal(pub.providers[0]?.customHeaders?.Authorization, '••••••••');
  assert.equal(pub.providers[0]?.customHeaders?.['X-Org-Key'], '••••••••');
  assert.equal(pub.proxyUrl?.includes('supersecret'), false);
  assert.equal(pub.proxyUrl?.includes('alice'), false);
  assert.ok(pub.proxyUrl?.includes('127.0.0.1:7890'));
});

test('buildMinimalPythonEnv strips parent API keys and secrets while keeping runtime essentials', () => {
  const prevGemini = process.env.GEMINI_API_KEY;
  const prevOpenAi = process.env.OPENAI_API_KEY;
  process.env.GEMINI_API_KEY = 'secret-gemini-key';
  process.env.OPENAI_API_KEY = 'secret-openai-key';
  try {
    const env = buildMinimalPythonEnv('C:\\Temp\\py-run');
    assert.equal(env.GEMINI_API_KEY, undefined);
    assert.equal(env.OPENAI_API_KEY, undefined);
    assert.equal(env.PYTHONUTF8, '1');
    assert.equal(env.TEMP, 'C:\\Temp\\py-run');
  } finally {
    if (prevGemini === undefined) delete process.env.GEMINI_API_KEY;
    else process.env.GEMINI_API_KEY = prevGemini;
    if (prevOpenAi === undefined) delete process.env.OPENAI_API_KEY;
    else process.env.OPENAI_API_KEY = prevOpenAi;
  }
});

test('bubble action targets selection clientId exclusively and does not fall back to another window if disconnected', async () => {
  const app = createApp();
  const acA = new AbortController();
  const acB = new AbortController();
  const resA = await app.request('/api/bubble/events?host=word&clientId=winA&docId=file:///A.docx', {
    signal: acA.signal,
  });
  const resB = await app.request('/api/bubble/events?host=word&clientId=winB&docId=file:///B.docx', {
    signal: acB.signal,
  });
  const rA = resA.body!.getReader();
  const rB = resB.body!.getReader();
  try {
    assert.ok(await readSseEvent(rA, 'ready'));
    assert.ok(await readSseEvent(rB, 'ready'));

    await app.request('/api/selection', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        host: 'word',
        clientId: 'winA',
        docId: 'file:///A.docx',
        reason: 'selection_event',
        hasSelection: true,
        source: 'word:p:1',
        text: 'Window A selection',
      }),
    });

    // Disconnect winA; subsequent action tied to winA must NOT deliver to winB!
    acA.abort();
    await rA.cancel().catch(() => {});
    await new Promise((r) => setTimeout(r, 40));

    const actRes = await app.request('/api/bubble/action', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ host: 'word', action: 'ask', prompt: 'summarize' }),
    });
    const actJson = (await actRes.json()) as {
      ok: boolean;
      deliveredCount: number;
      targetMissing?: boolean;
      event: { targetClientId?: string; targetDocId?: string };
    };
    assert.equal(actJson.ok, true);
    assert.equal(actJson.event.targetClientId, 'winA');
    assert.equal(actJson.event.targetDocId, 'file:///A.docx');
    assert.equal(actJson.deliveredCount, 0);
    assert.equal(actJson.targetMissing, true);

    const leakedToB = await readSseEvent(rB, 'action', 150);
    assert.equal(leakedToB, null);
  } finally {
    await rA.cancel().catch(() => {});
    await rB.cancel().catch(() => {});
    acA.abort();
    acB.abort();
  }
});

test('OpenAI and Anthropic providers emit error and never emit _raw on truncated tool JSON', async () => {
  const origFetch = globalThis.fetch;
  try {
    // OpenAI truncated JSON
    globalThis.fetch = (async () =>
      new Response(
        'data: ' +
          JSON.stringify({
            choices: [
              {
                delta: {
                  tool_calls: [
                    {
                      index: 0,
                      id: 'tc_bad',
                      type: 'function',
                      function: { name: 'word_resolve_tracked_changes', arguments: '{"action":"rej' },
                    },
                  ],
                },
                finish_reason: 'tool_calls',
              },
            ],
          }) +
          '\n\n',
        { headers: { 'Content-Type': 'text/event-stream' } },
      )) as typeof fetch;

    const openaiEvents: Array<{ type: string }> = [];
    await openaiCompatibleProvider.streamChat(
      {
        id: 'oai',
        name: 'oai',
        kind: 'openai-compatible',
        apiKey: 'k',
        baseUrl: 'https://mock.invalid/v1',
        defaultModel: 'm',
      },
      { host: 'word', systemPrompt: '', messages: [{ role: 'user', text: 'hi' }], tools: [] },
      (e) => openaiEvents.push(e),
      new AbortController().signal,
    );
    assert.equal(openaiEvents.some((e) => e.type === 'tool_call'), false);
    assert.equal(openaiEvents.some((e) => e.type === 'error'), true);

    // Anthropic truncated JSON
    globalThis.fetch = (async () =>
      new Response(
        [
          'data: ' +
            JSON.stringify({
              type: 'content_block_start',
              index: 0,
              content_block: { type: 'tool_use', id: 'tu1', name: 'word_resolve_tracked_changes' },
            }),
          'data: ' +
            JSON.stringify({
              type: 'content_block_delta',
              index: 0,
              delta: { type: 'input_json_delta', partial_json: '{"action":"rej' },
            }),
          'data: ' + JSON.stringify({ type: 'content_block_stop', index: 0 }),
          'data: ' + JSON.stringify({ type: 'message_delta', delta: { stop_reason: 'tool_use' } }),
          'data: ' + JSON.stringify({ type: 'message_stop' }),
        ].join('\n\n') + '\n\n',
        { headers: { 'Content-Type': 'text/event-stream' } },
      )) as typeof fetch;

    const anthEvents: Array<{ type: string }> = [];
    await anthropicCompatibleProvider.streamChat(
      {
        id: 'anth',
        name: 'anth',
        kind: 'anthropic-compatible',
        apiKey: 'k',
        baseUrl: 'https://mock.invalid',
        defaultModel: 'claude-sonnet-4-20250514',
      },
      { host: 'word', systemPrompt: '', messages: [{ role: 'user', text: 'hi' }], tools: [] },
      (e) => anthEvents.push(e),
      new AbortController().signal,
    );
    assert.equal(anthEvents.some((e) => e.type === 'tool_call'), false);
    assert.equal(anthEvents.some((e) => e.type === 'error'), true);
  } finally {
    globalThis.fetch = origFetch;
  }
});

test('P0-05, P0-06, P0-07, P1-12..P1-14: dark PPT palette, SSRF/Host/Origin/static hardening, Anthropic thinking replay, OOXML AlternateContent, replaceHistory & MCP secret clearing', async () => {
  const app = createApp();

  // P0-05: Dark/inverted PPT theme generates high-contrast dark cards (never white-on-white)
  const darkPptxB64 = await buildNativeSlidesBase64({
    theme: {
      slideWidthInches: 13.333,
      slideHeightInches: 7.5,
      colors: {
        dk1: 'FFFFFF',
        lt1: '000000',
        dk2: 'E5E7EB',
        lt2: 'FFFFFF',
        accent1: '2F5597',
        accent2: '0EA5E9',
        accent3: '059669',
        accent4: 'D97706',
        accent5: '7C3AED',
        accent6: 'DB2777',
      },
      fonts: { major: 'Microsoft YaHei', minor: 'Microsoft YaHei' },
    },
    slides: [
      {
        layout: 'cards',
        title: '深色母版卡片页',
        cards: [{ metric: '99%', title: '准确率', body: '高对比可读' }],
      },
      {
        layout: 'table',
        title: '参差表格容错',
        table: {
          headers: ['列A', '列B', '列C'],
          rows: [['短行'] as unknown as string[], ['x', 'y', 'z', '多余截断']],
        },
      },
    ],
  });
  const darkZip = await JSZip.loadAsync(Buffer.from(darkPptxB64, 'base64'));
  const slide1Xml = await darkZip.file('ppt/slides/slide1.xml')!.async('string');
  assert.ok(slide1Xml.includes('1E293B'), 'dark theme cards should use readable dark slate surface');

  // P0-06: Host DNS rebinding, wrong localhost port Origin, PUT /api/config no CORS, GET/POST python status
  const rebindRes = await app.request('/api/health', {
    headers: { Host: 'evil.rebind.example:3443' },
  });
  assert.equal(rebindRes.status, 403);

  const wrongPortOrigin = await app.request('/api/config', {
    headers: { Origin: 'http://localhost:9999' },
  });
  assert.equal(wrongPortOrigin.status, 403);

  const putCfgRes = await app.request('/api/config', {
    method: 'PUT',
    headers: { Origin: 'https://localhost:3443', 'Content-Type': 'application/json' },
    body: JSON.stringify({ enableWebSearch: false }),
  });
  assert.equal(putCfgRes.headers.get('access-control-allow-origin'), null);

  const pyGetAttack = await app.request('/api/tools/python/status?pythonPath=C:\\Windows\\System32\\cmd.exe');
  assert.equal(pyGetAttack.status, 403);

  const pyPostAttack = await app.request('/api/tools/python/status', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ pythonPath: 'C:\\Windows\\System32\\cmd.exe' }),
  });
  assert.equal(pyPostAttack.status, 400);

  // P0-06: IPv6 SSRF bypass variants blocked
  const { fetchWebPageMarkdown } = await import('./system/webTools.js');
  for (const badUrl of [
    'http://[::ffff:127.0.0.1]/',
    'http://[::ffff:7f00:1]/',
    'http://[64:ff9b::7f00:1]/',
    'http://[2002:7f00:1::]/',
  ]) {
    await assert.rejects(() => fetchWebPageMarkdown(badUrl), /禁止访问|私有|回环|本地/);
  }

  // P1-12: Malformed JSON on /api/ppt/build-slides returns 400 cleanly
  const badBuild = await app.request('/api/ppt/build-slides', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: '{bad json',
  });
  assert.equal(badBuild.status, 400);

  // P1-12: extractShapeImageFromPptx returns null when slideIndex > sldIds.length (no orphan fallback)
  const { extractShapeImageFromPptx } = await import('./ooxml/pptEngine.js');
  const orphanZip = new JSZip();
  orphanZip.file(
    'ppt/presentation.xml',
    '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst></p:presentation>',
  );
  orphanZip.file(
    'ppt/_rels/presentation.xml.rels',
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="slides/slide1.xml"/></Relationships>',
  );
  orphanZip.file(
    'ppt/slides/slide2.xml',
    '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:cSld><p:spTree><p:pic><p:nvPicPr><p:cNvPr id="9" name="OrphanPic"/></p:nvPicPr><p:blipFill><a:blip r:embed="rId1"/></p:blipFill></p:pic></p:spTree></p:cSld></p:sld>',
  );
  orphanZip.file(
    'ppt/slides/_rels/slide2.xml.rels',
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="../media/image1.png"/></Relationships>',
  );
  orphanZip.file('ppt/media/image1.png', Buffer.from([0x89, 0x50, 0x4e, 0x47]));
  const orphanB64 = await orphanZip.generateAsync({ type: 'base64' });
  const extractedOrphan = await extractShapeImageFromPptx(orphanB64, { slideIndex: 2, shapeId: '9' });
  assert.equal(extractedOrphan, null);

  // P1-14: Static file traversal blocked
  const travRes = await app.request('//../package.json');
  assert.ok(travRes.status === 403 || travRes.status === 404);

  // P1-14: Clearing last MCP secret with explicit `{}` removes it instead of keeping stale secret
  const { saveConfig, loadConfig } = await import('./config/store.js');
  saveConfig({
    mcpServers: [
      { id: 'demo_srv', name: 'Demo', transport: 'http', enabled: true, url: 'http://127.0.0.1:9999', headers: { Authorization: 'Bearer secret123' } },
    ],
  });
  assert.equal(loadConfig().mcpServers?.[0]?.headers?.Authorization, 'Bearer secret123');
  saveConfig({
    mcpServers: [
      { id: 'demo_srv', name: 'Demo', transport: 'http', enabled: true, url: 'http://127.0.0.1:9999', headers: {} },
    ],
  });
  assert.equal(loadConfig().mcpServers?.[0]?.headers, undefined);

  // P1-13: saveConversation replaceHistory=true truncates history when baseVersion matches
  const { saveConversation, getConversation } = await import('./conversations/store.js');
  const s1 = saveConversation({
    id: 'conv_replace_hist_test',
    host: 'word',
    messages: [
      { id: 'u1', role: 'user', text: 'first', createdAt: 1 },
      { id: 'a1', role: 'assistant', text: 'reply1', createdAt: 2 },
      { id: 'u2', role: 'user', text: 'second', createdAt: 3 },
      { id: 'a2', role: 'assistant', text: 'reply2', createdAt: 4 },
    ],
  });
  const s2 = saveConversation({
    id: 'conv_replace_hist_test',
    host: 'word',
    baseVersion: s1.version,
    replaceHistory: true,
    messages: [
      { id: 'u1', role: 'user', text: 'first', createdAt: 1 },
      { id: 'a1', role: 'assistant', text: 'reply1', createdAt: 2 },
    ],
  });
  assert.equal(s2.messages.length, 2);
  assert.equal(getConversation('conv_replace_hist_test')?.messages.length, 2);

  // P0-07: Anthropic extended thinking block + signature replay on multi-turn tool use
  const origFetch = globalThis.fetch;
  let capturedBodies: Array<Record<string, unknown>> = [];
  try {
    globalThis.fetch = (async (_url, init) => {
      capturedBodies.push(JSON.parse(String(init?.body || '{}')) as Record<string, unknown>);
      return new Response(
        [
          'data: ' + JSON.stringify({ type: 'content_block_start', index: 0, content_block: { type: 'thinking', thinking: '' } }),
          'data: ' + JSON.stringify({ type: 'content_block_delta', index: 0, delta: { type: 'thinking_delta', thinking: 'Deep reasoning' } }),
          'data: ' + JSON.stringify({ type: 'content_block_delta', index: 0, delta: { type: 'signature_delta', signature: 'sig_abc123' } }),
          'data: ' + JSON.stringify({ type: 'content_block_stop', index: 0 }),
          'data: ' + JSON.stringify({ type: 'content_block_start', index: 1, content_block: { type: 'tool_use', id: 'tu_think', name: 'word_get_outline' } }),
          'data: ' + JSON.stringify({ type: 'content_block_delta', index: 1, delta: { type: 'input_json_delta', partial_json: '{}' } }),
          'data: ' + JSON.stringify({ type: 'content_block_stop', index: 1 }),
          'data: ' + JSON.stringify({ type: 'message_delta', delta: { stop_reason: 'tool_use' } }),
          'data: ' + JSON.stringify({ type: 'message_stop' }),
        ].join('\n\n') + '\n\n',
        { headers: { 'Content-Type': 'text/event-stream' } },
      );
    }) as typeof fetch;

    const events: Array<Record<string, unknown>> = [];
    await anthropicCompatibleProvider.streamChat(
      { id: 'anth', name: 'anth', kind: 'anthropic-compatible', apiKey: 'k', baseUrl: 'https://mock.invalid', defaultModel: 'claude-sonnet-4-20250514' },
      {
        host: 'word',
        systemPrompt: '',
        thinkingLevel: 'high',
        messages: [
          { role: 'user', text: 'check' },
          {
            role: 'assistant',
            thinkingBlocks: [{ type: 'thinking', thinking: 'Prior thought', signature: 'sig_prev' }],
            toolCalls: [{ id: 'tu_0', name: 'word_get_outline', args: {} }],
          },
          { role: 'tool', toolResults: [{ callId: 'tu_0', name: 'word_get_outline', ok: true, output: {} }] },
        ],
        tools: [],
      },
      (e) => events.push(e as unknown as Record<string, unknown>),
      new AbortController().signal,
    );
    const tb = events.find((e) => e.type === 'thinking_block') as { block?: { type: string; thinking?: string; signature?: string } } | undefined;
    assert.ok(tb?.block);
    assert.equal(tb.block.type, 'thinking');
    assert.equal(tb.block.thinking, 'Deep reasoning');
    assert.equal(tb.block.signature, 'sig_abc123');
    const sentMessages = capturedBodies[0]!.messages as Array<{ role: string; content: Array<{ type: string; signature?: string }> }>;
    const assistantMsg = sentMessages.find((m) => m.role === 'assistant');
    assert.equal(assistantMsg?.content[0]?.type, 'thinking');
    assert.equal(assistantMsg?.content[0]?.signature, 'sig_prev');
    assert.equal(assistantMsg?.content[1]?.type, 'tool_use');
  } finally {
    globalThis.fetch = origFetch;
  }
});

test('P2 regressions: Anthropic CSV/unsupported MIME handling, strict PDF route validation, and Python sandbox safety', async () => {
  const { toAnthropicMessages } = await import('./providers/anthropic.js');
  const csvB64 = Buffer.from('col1,col2\n1,2\n', 'utf8').toString('base64');
  const zipB64 = Buffer.from('PK\x03\x04dummy', 'utf8').toString('base64');
  const msgs = toAnthropicMessages([
    {
      role: 'user',
      text: 'Analyze files',
      attachments: [
        { id: 'att_csv', name: 'report.csv', mimeType: 'application/vnd.ms-excel', dataBase64: csvB64, sizeBytes: 14 },
        { id: 'att_zip', name: 'archive.zip', mimeType: 'application/zip', dataBase64: zipB64, sizeBytes: 9 },
      ],
    },
  ]);
  assert.equal(msgs.length, 1);
  const blocks = msgs[0]!.content;
  assert.equal(blocks.length, 3);
  assert.match(String(blocks[0]?.text || ''), /\[附件 report\.csv\][\s\S]*col1,col2/);
  assert.match(String(blocks[1]?.text || ''), /不支持的附件类型.*archive\.zip/);
  assert.equal(blocks[2]?.text, 'Analyze files');

  const app = createApp();
  const badNewPage = await app.request('/api/pdf/insert-image', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: 'https://localhost:3443' },
    body: JSON.stringify({ imageBase64: 'AAAA', newPage: 'false' }),
  });
  assert.equal(badNewPage.status, 400);

  const badRect = await app.request('/api/pdf/render-page', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: 'https://localhost:3443' },
    body: JSON.stringify({ page: 1, rect: [100, 100, 50, 50] }),
  });
  assert.equal(badRect.status, 400);

  const badDpi = await app.request('/api/pdf/render-page', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: 'https://localhost:3443' },
    body: JSON.stringify({ page: 1, dpi: 999 }),
  });
  assert.equal(badDpi.status, 400);

  const badSearchRange = await app.request('/api/pdf/search', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Origin: 'https://localhost:3443' },
    body: JSON.stringify({ query: 'abc', startPage: 5, endPage: 2 }),
  });
  assert.equal(badSearchRange.status, 400);

  // Python sandbox rejects symlinks during output collection and handles normal run cleanly
  const { runPythonInSandbox } = await import('./system/pythonSandbox.js');
  const pyRes = await runPythonInSandbox({
    code: 'print("sandbox-p2-ok")\nwith open("out.txt", "w", encoding="utf-8") as f: f.write("ok")',
    timeoutSec: 10,
  });
  assert.equal(pyRes.ok, true, pyRes.error);
  assert.match(pyRes.stdout, /sandbox-p2-ok/);
  assert.equal(pyRes.outputFiles.some((f) => f.name === 'out.txt'), true);
});
