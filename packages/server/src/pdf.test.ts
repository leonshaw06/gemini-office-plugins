import test from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { createApp } from './app.js';
import {
  acrobatDiPathToWindowsPath,
  windowsPathToAcrobatDiPath,
} from './system/acrobatCom.js';
import {
  createPdfBackupSnapshot,
  restorePdfBackupFile,
} from './system/pdfBackupStore.js';
import {
  probePdfEngine,
  runPdfWorker,
} from './system/pdfEngine.js';

test('acrobatDiPathToWindowsPath and windowsPathToAcrobatDiPath handle drive, Chinese, and UNC paths', () => {
  assert.equal(
    acrobatDiPathToWindowsPath('/D/OneDrive/文档/测试报告.pdf'),
    'D:\\OneDrive\\文档\\测试报告.pdf',
  );
  assert.equal(
    acrobatDiPathToWindowsPath('/c/Users/Alice/My File.pdf'),
    'C:\\Users\\Alice\\My File.pdf',
  );
  assert.equal(
    acrobatDiPathToWindowsPath('//fileserver/share/folder/doc.pdf'),
    '\\\\fileserver\\share\\folder\\doc.pdf',
  );
  assert.equal(
    windowsPathToAcrobatDiPath('D:\\OneDrive\\文档\\测试报告.pdf'),
    '/D/OneDrive/文档/测试报告.pdf',
  );
  assert.equal(
    windowsPathToAcrobatDiPath('\\\\fileserver\\share\\folder\\doc.pdf'),
    '//fileserver/share/folder/doc.pdf',
  );
});

test('/api/pdf/* routes strictly reject cross-origin and cross-site requests', async () => {
  const app = createApp();
  const routes: Array<[string, 'GET' | 'POST']> = [
    ['/api/pdf/status', 'GET'],
    ['/api/pdf/active', 'GET'],
    ['/api/pdf/navigate', 'POST'],
    ['/api/pdf/outline', 'POST'],
    ['/api/pdf/read-pages', 'POST'],
    ['/api/pdf/search', 'POST'],
    ['/api/pdf/extract-selection', 'POST'],
    ['/api/pdf/annotations/read', 'POST'],
    ['/api/pdf/annotations/add', 'POST'],
    ['/api/pdf/annotations/delete', 'POST'],
    ['/api/pdf/annotations/undo', 'POST'],
    ['/api/pdf/edit-body-text', 'POST'],
    ['/api/pdf/render-page', 'POST'],
    ['/api/pdf/extract-tables', 'POST'],
    ['/api/pdf/insert-image', 'POST'],
    ['/api/pdf/manage-pages', 'POST'],
    ['/api/pdf/restore-snapshot', 'POST'],
  ];

  for (const [route, method] of routes) {
    const evilOrigin = await app.request(route, {
      method,
      headers: { Origin: 'https://evil.example', 'Content-Type': 'application/json' },
      body: method === 'POST' ? '{}' : undefined,
    });
    assert.equal(evilOrigin.status, 403, `${method} ${route} must block evil Origin`);
    assert.equal(evilOrigin.headers.get('access-control-allow-origin'), null);

    const crossSite = await app.request(route, {
      method,
      headers: { 'Sec-Fetch-Site': 'cross-site', 'Content-Type': 'application/json' },
      body: method === 'POST' ? '{}' : undefined,
    });
    assert.equal(crossSite.status, 403, `${method} ${route} must block cross-site fetch`);
  }
});

test('selection and bubble actions support pdf host with offline buffering and flush', async () => {
  const app = createApp();

  const selRes = await app.request('/api/selection', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      host: 'pdf',
      hasSelection: true,
      kind: 'text',
      source: 'pdf:page:3',
      label: '第 3 页',
      text: '关键违约责任条款内容',
      reason: 'probe',
      gestureId: 7,
    }),
  });
  assert.equal(selRes.status, 200);
  const selJson = (await selRes.json()) as {
    ok: boolean;
    selection: { host: string; hasSelection: boolean; source: string; text: string };
  };
  assert.equal(selJson.ok, true);
  assert.equal(selJson.selection.host, 'pdf');
  assert.equal(selJson.selection.source, 'pdf:page:3');

  // Send action while no PDF sidebar SSE client is connected -> should queue
  const actRes = await app.request('/api/bubble/action', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      host: 'pdf',
      action: 'quote',
      selection: { source: 'pdf:page:3', label: '第 3 页', text: '关键违约责任条款内容' },
    }),
  });
  assert.equal(actRes.status, 200);
  const actJson = (await actRes.json()) as { ok: boolean; queued?: boolean };
  assert.equal(actJson.ok, true);
  assert.equal(actJson.queued, true);

  // Connecting to /api/bubble/events?host=pdf must immediately flush the buffered action
  const sseAbort = new AbortController();
  const sseRes = await app.request('/api/bubble/events?host=pdf&clientId=test_pdf_1', {
    signal: sseAbort.signal,
  });
  assert.equal(sseRes.status, 200);
  const reader = sseRes.body!.getReader();
  const decoder = new TextDecoder();
  let text = '';
  const deadline = Date.now() + 2000;
  while (Date.now() < deadline && !text.includes('关键违约责任条款内容')) {
    const chunk = await reader.read();
    if (chunk.done) break;
    text += decoder.decode(chunk.value, { stream: true });
  }
  await reader.cancel().catch(() => {});
  sseAbort.abort();
  assert.ok(text.includes('event: ready'));
  assert.ok(text.includes('event: action'));
  assert.ok(text.includes('关键违约责任条款内容'));
});

test('connected PDF sidebar still emits focus_taskpane on ask/comment bubble actions', async () => {
  const app = createApp();

  // Connect a PDF sidebar SSE client (simulating a collapsed/hidden sidebar that stayed connected)
  const bubbleAbort = new AbortController();
  const bubbleRes = await app.request('/api/bubble/events?host=pdf&clientId=test_pdf_hidden', {
    signal: bubbleAbort.signal,
  });
  assert.equal(bubbleRes.status, 200);
  const bubbleReader = bubbleRes.body!.getReader();
  // Drain initial ready event so registration is active
  await bubbleReader.read();

  // Connect a selection/focus SSE listener (simulating GeminiPdfSidebar.exe)
  const selAbort = new AbortController();
  const selRes = await app.request('/api/selection/events', {
    signal: selAbort.signal,
  });
  assert.equal(selRes.status, 200);
  const selReader = selRes.body!.getReader();
  const decoder = new TextDecoder();
  await selReader.read();

  const askRes = await app.request('/api/bubble/action', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      host: 'pdf',
      action: 'ask',
      prompt: '解释这段文字',
      selection: { source: 'pdf:page:2', label: '第 2 页', text: 'Despite these advances' },
    }),
  });
  assert.equal(askRes.status, 200);
  const askJson = (await askRes.json()) as { ok: boolean; queued?: boolean };
  assert.equal(askJson.ok, true);
  assert.equal(askJson.queued, false);

  const commentRes = await app.request('/api/bubble/action', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      host: 'pdf',
      action: 'comment',
      prompt: '补充背景引用',
      selection: { source: 'pdf:page:2', label: '第 2 页', text: 'Despite these advances' },
    }),
  });
  assert.equal(commentRes.status, 200);

  let selEvents = '';
  const deadline = Date.now() + 2000;
  while (Date.now() < deadline && !selEvents.includes('"expandOnly":true')) {
    const chunk = await selReader.read();
    if (chunk.done) break;
    selEvents += decoder.decode(chunk.value, { stream: true });
  }

  await bubbleReader.cancel().catch(() => {});
  await selReader.cancel().catch(() => {});
  bubbleAbort.abort();
  selAbort.abort();

  assert.ok(selEvents.includes('event: focus_taskpane'));
  assert.ok(selEvents.includes('"expandOnly":false'));
  assert.ok(selEvents.includes('"expandOnly":true'));
});

test('PyMuPDF end-to-end pipeline: read, search, annotate, direct body edit, render, tables, insert image, manage pages, backup/restore', async (t) => {
  const probe = await probePdfEngine();
  if (!probe.ok) {
    t.skip(`PyMuPDF not available: ${probe.error}`);
    return;
  }

  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'gemini-pdf-e2e-'));
  const pdfPath = path.join(tmpDir, 'synthetic_test.pdf');
  const extractPath = path.join(tmpDir, 'extracted.pdf');
  const pythonExe = process.platform === 'win32' ? 'python' : 'python3';

  t.after(() => {
    try {
      fs.rmSync(tmpDir, { recursive: true, force: true });
    } catch {
      // ignore cleanup errors
    }
  });

  // Synthesize a 2-page PDF with English + Chinese text and a real bordered table
  const createScript = `
import fitz
doc = fitz.open()
p1 = doc.new_page(width=595, height=842)
font_path = r"C:\\Windows\\Fonts\\msyh.ttc"
try:
    p1.insert_font(fontname="zh", fontfile=font_path)
    zh_font = "zh"
except Exception:
    zh_font = "china-ss"

p1.insert_text((50, 70), "Contract Draft Title", fontname="helv", fontsize=18, color=(0.1, 0.1, 0.3))
p1.insert_text((50, 115), "English clause: Payment is due within 30 days.", fontname="helv", fontsize=12)
p1.insert_text((50, 150), "中文条款：乙方应于十五日内完成交付。", fontname=zh_font, fontsize=12)
p1.insert_text((50, 185), "DeleteMeToken should disappear after edit.", fontname="helv", fontsize=11)

# Draw a simple 3x3 bordered table
x_cols = [50, 200, 350, 500]
y_rows = [240, 275, 310, 345]
for y in y_rows:
    p1.draw_line((x_cols[0], y), (x_cols[-1], y), color=(0, 0, 0), width=0.8)
for x in x_cols:
    p1.draw_line((x, y_rows[0]), (x, y_rows[-1]), color=(0, 0, 0), width=0.8)
cells = [
    ["Item", "Region", "Amount"],
    ["Alpha", "North", "100"],
    ["Beta", "South", "200"],
]
for r_i, row in enumerate(cells):
    for c_i, val in enumerate(row):
        p1.insert_text((x_cols[c_i] + 8, y_rows[r_i] + 22), val, fontname="helv", fontsize=11)

p2 = doc.new_page(width=595, height=842)
p2.insert_text((50, 80), "Second Page Appendix", fontname="helv", fontsize=14)
doc.set_toc([[1, "Contract Draft", 1], [1, "Appendix", 2]])
doc.save(r"${pdfPath.replace(/\\/g, '\\\\')}")
doc.close()
`;
  execFileSync(pythonExe, ['-c', createScript], { windowsHide: true });
  const originalBytes = fs.readFileSync(pdfPath);

  // Create backup snapshot BEFORE any edits
  const snap = createPdfBackupSnapshot(pdfPath, 'E2E initial backup');

  // 1. Outline + read_pages + search
  const outline = await runPdfWorker<Record<string, unknown>>({
    command: 'outline',
    filePath: pdfPath,
  });
  assert.equal(outline.ok, true);
  assert.equal(outline.pageCount, 2);
  assert.equal((outline.toc as unknown[]).length, 2);

  const pages = await runPdfWorker<{
    ok: boolean;
    pages: Array<{ page: number; text: string; blocks?: unknown[] }>;
  }>({
    command: 'read_pages',
    filePath: pdfPath,
    startPage: 1,
    endPage: 2,
    includeBlocks: true,
  });
  assert.equal(pages.ok, true);
  assert.equal(pages.pages.length, 2);
  assert.ok(pages.pages[0]!.text.includes('30 days'));
  assert.ok(pages.pages[0]!.text.includes('十五日'));
  assert.ok((pages.pages[0]!.blocks || []).length > 0);

  const searchRes = await runPdfWorker<{
    ok: boolean;
    totalMatches: number;
    matches: Array<{ page: number; snippet: string }>;
  }>({
    command: 'search',
    filePath: pdfPath,
    query: '十五日内完成交付',
  });
  assert.equal(searchRes.ok, true);
  assert.ok(searchRes.totalMatches >= 1);
  assert.equal(searchRes.matches[0]!.page, 1);

  // 1b. Character-accurate out-of-process selection extraction (drag, double-click, blank margin rejection)
  const appForSel = createApp();
  const selDrag = await appForSel.request('/api/pdf/extract-selection', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      filePath: pdfPath,
      page: 1,
      x0: 48,
      y0: 110,
      x1: 280,
      y1: 152,
      clickCount: 1,
    }),
  });
  assert.equal(selDrag.status, 200);
  const selDragJson = (await selDrag.json()) as {
    ok: boolean;
    hasSelection: boolean;
    text: string;
    rect?: number[];
  };
  assert.equal(selDragJson.ok, true);
  assert.equal(selDragJson.hasSelection, true);
  assert.ok(selDragJson.text.includes('Payment is due within 30 days'));
  assert.ok(selDragJson.text.includes('十五日'));
  assert.equal(Array.isArray(selDragJson.rect) && selDragJson.rect.length === 4, true);

  const selBlank = await appForSel.request('/api/pdf/extract-selection', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      filePath: pdfPath,
      page: 1,
      x0: 5,
      y0: 10,
      x1: 18,
      y1: 25,
      clickCount: 1,
    }),
  });
  const selBlankJson = (await selBlank.json()) as { ok: boolean; hasSelection: boolean };
  assert.equal(selBlankJson.ok, true);
  assert.equal(selBlankJson.hasSelection, false);

  // 2. Plan-only mode (must not modify PDF bytes)
  const shaBeforePlan = crypto.createHash('sha256').update(fs.readFileSync(pdfPath)).digest('hex');
  const planItems = [
    { kind: 'highlight', page: 1, searchText: '30 days', comment: '核对账期' },
    { kind: 'note', page: 1, searchText: 'Contract Draft', comment: '标题审阅意见' },
    { kind: 'strikeout', page: 1, searchText: 'DeleteMeToken', comment: '建议删去' },
    {
      kind: 'replace',
      page: 1,
      searchText: '十五日内',
      replacementText: '三十日内',
      comment: '延长交付周期',
    },
  ];
  const planAnnot = await runPdfWorker<{
    ok: boolean;
    addedCount: number;
    addedIds: string[];
    acroSpecs: Array<{
      type: string;
      page: number;
      rect: number[];
      quads?: number[][];
      author: string;
      name: string;
    }>;
  }>({
    command: 'add_annotations',
    filePath: pdfPath,
    author: 'Gemini Test',
    planOnly: true,
    annotations: planItems,
  });
  assert.equal(planAnnot.ok, true);
  assert.equal(planAnnot.addedCount, 5);
  assert.equal(planAnnot.acroSpecs.length, 5);
  const specTypes = new Set(planAnnot.acroSpecs.map((s) => s.type));
  for (const expectedType of ['Highlight', 'Text', 'StrikeOut', 'Caret']) {
    assert.ok(specTypes.has(expectedType), `Missing spec type: ${expectedType}`);
  }
  for (const spec of planAnnot.acroSpecs) {
    assert.equal(spec.rect.length, 4);
    assert.equal(spec.author, 'Gemini Test');
    if (['Highlight', 'Underline', 'Squiggly', 'StrikeOut'].includes(spec.type)) {
      assert.ok(Array.isArray(spec.quads) && spec.quads.length > 0);
      for (const q of spec.quads!) {
        assert.equal(q.length, 8);
      }
    }
  }
  const shaAfterPlan = crypto.createHash('sha256').update(fs.readFileSync(pdfPath)).digest('hex');
  assert.equal(shaAfterPlan, shaBeforePlan);

  // 2b. Add, read (with highlightedText), and cascade-delete annotations
  const addAnnot = await runPdfWorker<{ ok: boolean; addedCount: number; addedIds: string[] }>({
    command: 'add_annotations',
    filePath: pdfPath,
    author: 'Gemini Test',
    annotations: planItems,
  });
  assert.equal(addAnnot.ok, true);
  // highlight (1) + note (1) + strikeout (1) + replace (strikeout + caret = 2) = 5
  assert.equal(addAnnot.addedCount, 5);

  const readAnnot = await runPdfWorker<{
    ok: boolean;
    total: number;
    annotations: Array<{ id: string; type: string; highlightedText: string; content: string }>;
  }>({
    command: 'read_annotations',
    filePath: pdfPath,
    author: 'Gemini Test',
  });
  assert.equal(readAnnot.ok, true);
  assert.equal(readAnnot.total, 5);
  const hl = readAnnot.annotations.find((a) => a.type === 'Highlight');
  assert.ok(hl && hl.highlightedText.includes('30 days'));
  const repStrike = readAnnot.annotations.find((a) => a.type === 'StrikeOut' && a.content.includes('三十日内'));
  assert.ok(repStrike);

  // Deleting replace base ID must cascade-delete its paired _caret annotation
  const delAnnot = await runPdfWorker<{ ok: boolean; deletedCount: number }>({
    command: 'delete_annotations',
    filePath: pdfPath,
    annotIds: [repStrike!.id],
  });
  assert.equal(delAnnot.ok, true);
  assert.equal(delAnnot.deletedCount, 2);

  // 3. Direct body text edit (English, Chinese, table cell, and deletion) + preview PNG verification
  const editRes = await runPdfWorker<{
    ok: boolean;
    appliedCount: number;
    previews: Array<{ mimeType: string; dataBase64: string; widthPx: number; heightPx: number }>;
  }>({
    command: 'edit_body_text',
    filePath: pdfPath,
    edits: [
      { page: 1, operation: 'replace', searchText: '30 days', newText: '45 days' },
      { page: 1, operation: 'replace', searchText: '十五日内', newText: '三十日内' },
      { page: 1, operation: 'replace', searchText: '200', newText: '350' },
      { page: 1, operation: 'delete', searchText: 'DeleteMeToken' },
    ],
  });
  assert.equal(editRes.ok, true);
  assert.equal(editRes.appliedCount, 4);
  assert.ok(editRes.previews.length >= 1);
  const firstPng = Buffer.from(editRes.previews[0]!.dataBase64, 'base64');
  assert.equal(firstPng[0], 0x89);
  assert.equal(firstPng[1], 0x50); // P
  assert.equal(firstPng[2], 0x4e); // N
  assert.equal(firstPng[3], 0x47); // G

  const afterPages = await runPdfWorker<{
    ok: boolean;
    pages: Array<{ text: string }>;
  }>({
    command: 'read_pages',
    filePath: pdfPath,
    startPage: 1,
    endPage: 1,
  });
  assert.ok(afterPages.pages[0]!.text.includes('45 days'));
  assert.ok(!afterPages.pages[0]!.text.includes('30 days'));
  assert.ok(afterPages.pages[0]!.text.includes('三十日内'));
  assert.ok(afterPages.pages[0]!.text.includes('350'));
  assert.ok(!afterPages.pages[0]!.text.includes('DeleteMeToken'));

  // 4. Table extraction (table grid lines must survive redaction!)
  const tablesRes = await runPdfWorker<{
    ok: boolean;
    tableCount: number;
    tables: Array<{ rowCount: number; colCount: number; rows: string[][] }>;
  }>({
    command: 'extract_tables',
    filePath: pdfPath,
    startPage: 1,
    endPage: 1,
  });
  assert.equal(tablesRes.ok, true);
  assert.ok(tablesRes.tableCount >= 1);
  const gridTable = tablesRes.tables.find((tbl) => {
    const flat = JSON.stringify(tbl.rows);
    return tbl.rowCount === 3 && tbl.colCount === 3 && flat.includes('Alpha') && flat.includes('350');
  });
  assert.ok(gridTable, `Expected 3x3 table with Alpha & 350, got: ${JSON.stringify(tablesRes.tables)}`);

  // 5. Render page (full & cropNormalized)
  const renderFull = await runPdfWorker<{ ok: boolean; widthPx: number; heightPx: number; dataBase64: string }>({
    command: 'render_page',
    filePath: pdfPath,
    page: 1,
    dpi: 96,
  });
  assert.equal(renderFull.ok, true);
  assert.ok(renderFull.widthPx > 100 && renderFull.heightPx > 100);

  const renderCrop = await runPdfWorker<{ ok: boolean; widthPx: number; heightPx: number }>({
    command: 'render_page',
    filePath: pdfPath,
    page: 1,
    dpi: 96,
    cropNormalized: { x: 0.1, y: 0.1, w: 0.5, h: 0.3 },
  });
  assert.equal(renderCrop.ok, true);
  assert.ok(renderCrop.widthPx < renderFull.widthPx);

  // 6. Insert image (1x1 PNG)
  const tinyPngB64 =
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
  const imgRes = await runPdfWorker<{ ok: boolean; page: number }>({
    command: 'insert_image',
    filePath: pdfPath,
    page: 2,
    imageBase64: tinyPngB64,
    mimeType: 'image/png',
  });
  assert.equal(imgRes.ok, true);
  assert.equal(imgRes.page, 2);

  // 7. Manage pages (rotate + extract_pages)
  const rotRes = await runPdfWorker<{ ok: boolean }>({
    command: 'manage_pages',
    filePath: pdfPath,
    action: 'rotate',
    pages: [2],
    angle: 90,
  });
  assert.equal(rotRes.ok, true);

  const extRes = await runPdfWorker<{ ok: boolean; outputPath: string; pageCount: number }>({
    command: 'manage_pages',
    filePath: pdfPath,
    action: 'extract_pages',
    pages: [2],
    outputPath: extractPath,
  });
  assert.equal(extRes.ok, true);
  assert.equal(extRes.pageCount, 1);
  assert.equal(fs.existsSync(extractPath), true);

  // 8. Backup snapshot restore -> byte-for-byte identical to original
  const restored = await restorePdfBackupFile(snap.snapshotId);
  assert.equal(restored.ok, true);
  const restoredBytes = fs.readFileSync(pdfPath);
  assert.equal(Buffer.compare(originalBytes, restoredBytes), 0);
});
