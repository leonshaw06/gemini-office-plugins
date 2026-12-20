import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { createApp } from './app.js';
import { resolveConversationsDir } from './config/store.js';
import { buildNativeSlidesBase64, parsePptxTheme } from './ooxml/pptEngine.js';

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
