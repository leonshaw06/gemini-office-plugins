import test, { after, before, beforeEach } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { createApp } from './app.js';
import {
  __setAcrobatReloadHooksForTests,
  acrobatDiPathToWindowsPath,
  flushPendingReopens,
  getMostRecentPendingReopen,
  windowsPathToAcrobatDiPath,
  withAcrobatReloadLock,
} from './system/acrobatCom.js';
import {
  createPdfBackupSnapshot,
  deletePdfBackupSnapshot,
  listPdfBackupSnapshots,
  pruneGlobalSnapshots,
  restorePdfBackupFile,
} from './system/pdfBackupStore.js';
import {
  getPinnedPdf,
  managePdfPages,
  probePdfEngine,
  resolveActiveOrExplicitPdfPath,
  restorePdfSnapshot,
  runPdfWorker,
  setPinnedPdf,
  shutdownWarmPdfWorker,
} from './system/pdfEngine.js';
import { groupPagesIntoSections, runPdfOp } from './system/pdfAdvanced.js';
import { isWindowsOcrAvailable } from './system/windowsOcr.js';

let pdfTestTmpRoot = '';
let prevPdfTestEnv: Record<string, string | undefined> = {};

const DEFAULT_NOOP_ACROBAT_HOOKS = {
  saveAndClose: async () => ({ ok: true, wasOpen: false }),
  reopen: async () => ({ ok: true }),
};

before(() => {
  pdfTestTmpRoot = fs.mkdtempSync(path.join(os.tmpdir(), 'gemini-office-pdf-test-'));
  prevPdfTestEnv = {
    GEMINI_OFFICE_DATA_DIR: process.env.GEMINI_OFFICE_DATA_DIR,
    GEMINI_OFFICE_PDF_BACKUP_DIR: process.env.GEMINI_OFFICE_PDF_BACKUP_DIR,
    GEMINI_OFFICE_PDF_INDEX_DIR: process.env.GEMINI_OFFICE_PDF_INDEX_DIR,
  };
  process.env.GEMINI_OFFICE_DATA_DIR = pdfTestTmpRoot;
  process.env.GEMINI_OFFICE_PDF_BACKUP_DIR = path.join(pdfTestTmpRoot, 'pdf-backups');
  process.env.GEMINI_OFFICE_PDF_INDEX_DIR = path.join(pdfTestTmpRoot, 'pdf-index');
  __setAcrobatReloadHooksForTests(DEFAULT_NOOP_ACROBAT_HOOKS);
});

beforeEach(() => {
  // Prevent any unit test from touching the live Adobe Acrobat desktop session or real user dirs
  __setAcrobatReloadHooksForTests(DEFAULT_NOOP_ACROBAT_HOOKS);
  process.env.GEMINI_OFFICE_DATA_DIR = pdfTestTmpRoot;
  process.env.GEMINI_OFFICE_PDF_BACKUP_DIR = path.join(pdfTestTmpRoot, 'pdf-backups');
  process.env.GEMINI_OFFICE_PDF_INDEX_DIR = path.join(pdfTestTmpRoot, 'pdf-index');
});

after(() => {
  shutdownWarmPdfWorker();
  __setAcrobatReloadHooksForTests(null);
  for (const [k, v] of Object.entries(prevPdfTestEnv)) {
    if (v === undefined) delete process.env[k];
    else process.env[k] = v;
  }
  if (pdfTestTmpRoot) {
    fs.rmSync(pdfTestTmpRoot, { recursive: true, force: true });
  }
});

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
    ['/api/pdf/context-hint', 'POST'],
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
    ['/api/pdf/unlock', 'POST'],
    ['/api/pdf/lock', 'POST'],
    ['/api/pdf/pin', 'POST'],
    ['/api/pdf/snapshots', 'POST'],
    ['/api/pdf/op', 'POST'],
    ['/api/system/pick-pdf-file', 'POST'],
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

test('read_pages preserves two-column reading order (all LEFT before first RIGHT)', async (t) => {
  const probe = await probePdfEngine();
  if (!probe.ok) {
    t.skip(`PyMuPDF not available: ${probe.error}`);
    return;
  }
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'gemini-pdf-cols-'));
  const pdfPath = path.join(tmpDir, 'two_col.pdf');
  const pythonExe = process.platform === 'win32' ? 'python' : 'python3';
  t.after(() => {
    try {
      fs.rmSync(tmpDir, { recursive: true, force: true });
    } catch {
      // ignore
    }
  });

  const createScript = `
import fitz
doc = fitz.open()
p = doc.new_page(width=595, height=842)
for i in range(6):
    y = 100 + i * 24
    p.insert_text((50, y), f"LEFT-{i} alpha content line", fontname="helv", fontsize=11)
    p.insert_text((320, y), f"RIGHT-{i} beta content line", fontname="helv", fontsize=11)
doc.save(r"${pdfPath.replace(/\\/g, '\\\\')}")
doc.close()
`;
  execFileSync(pythonExe, ['-c', createScript], { windowsHide: true });

  const res = await runPdfWorker<{ ok: boolean; pages: Array<{ text: string }> }>({
    command: 'read_pages',
    filePath: pdfPath,
    startPage: 1,
    endPage: 1,
  });
  assert.equal(res.ok, true);
  const text = res.pages[0]!.text;
  const firstRight = text.indexOf('RIGHT-');
  assert.ok(firstRight > 0, `Expected RIGHT- in text: ${text}`);
  for (let i = 0; i < 6; i++) {
    const leftPos = text.indexOf(`LEFT-${i}`);
    assert.ok(leftPos >= 0 && leftPos < firstRight, `Expected LEFT-${i} before first RIGHT- in:\n${text}`);
  }
});

test('encrypted PDF returns needsPassword, unlocks with password, and preserves encryption on write', async (t) => {
  const probe = await probePdfEngine();
  if (!probe.ok) {
    t.skip(`PyMuPDF not available: ${probe.error}`);
    return;
  }
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'gemini-pdf-enc-'));
  const pdfPath = path.join(tmpDir, 'secret.pdf');
  const pythonExe = process.platform === 'win32' ? 'python' : 'python3';
  t.after(() => {
    try {
      fs.rmSync(tmpDir, { recursive: true, force: true });
    } catch {
      // ignore
    }
  });

  const createScript = `
import fitz
doc = fitz.open()
p = doc.new_page(width=595, height=842)
p.insert_text((50, 100), "Secret clause token XYZ999", fontname="helv", fontsize=12)
doc.save(r"${pdfPath.replace(/\\/g, '\\\\')}", encryption=fitz.PDF_ENCRYPT_AES_256, user_pw="u123", owner_pw="o123")
doc.close()
`;
  execFileSync(pythonExe, ['-c', createScript], { windowsHide: true });

  const noPw = await runPdfWorker<{ ok: boolean; needsPassword?: boolean }>({
    command: 'outline',
    filePath: pdfPath,
  });
  assert.equal(noPw.ok, false);
  assert.equal(noPw.needsPassword, true);

  const unlockBad = await runPdfWorker<{ ok: boolean; valid?: boolean }>({
    command: 'unlock',
    filePath: pdfPath,
    password: 'wrong',
  });
  assert.equal(unlockBad.ok, true);
  assert.equal(unlockBad.valid, false);

  const unlockGood = await runPdfWorker<{ ok: boolean; valid?: boolean }>({
    command: 'unlock',
    filePath: pdfPath,
    password: 'u123',
  });
  assert.equal(unlockGood.ok, true);
  assert.equal(unlockGood.valid, true);

  const withPw = await runPdfWorker<{ ok: boolean; pageCount?: number }>({
    command: 'outline',
    filePath: pdfPath,
    passwords: { [pdfPath]: 'u123' },
  });
  assert.equal(withPw.ok, true);
  assert.equal(withPw.pageCount, 1);

  const addRes = await runPdfWorker<{ ok: boolean; addedCount?: number }>({
    command: 'add_annotations',
    filePath: pdfPath,
    passwords: { [pdfPath]: 'u123' },
    annotations: [
      { kind: 'highlight', page: 1, searchText: 'XYZ999', comment: 'check secret' },
    ],
  });
  assert.equal(addRes.ok, true);
  assert.equal(addRes.addedCount, 1);

  // Reopen without password -> must still be encrypted
  const afterNoPw = await runPdfWorker<{ ok: boolean; needsPassword?: boolean }>({
    command: 'outline',
    filePath: pdfPath,
  });
  assert.equal(afterNoPw.ok, false);
  assert.equal(afterNoPw.needsPassword, true);

  // Reopen with password -> annotation persisted
  const afterWithPw = await runPdfWorker<{ ok: boolean; total?: number }>({
    command: 'read_annotations',
    filePath: pdfPath,
    passwords: { [pdfPath]: 'u123' },
  });
  assert.equal(afterWithPw.ok, true);
  assert.equal(afterWithPw.total, 1);

  // Server unlock/lock cache flow via HTTP routes
  const app = createApp();
  const unlockBadRes = await app.request('/api/pdf/unlock', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ filePath: pdfPath, password: 'bad' }),
  });
  assert.equal(unlockBadRes.status, 200);
  const unlockBadJson = (await unlockBadRes.json()) as { ok: boolean; valid?: boolean };
  assert.equal(unlockBadJson.valid, false);

  const unlockOkRes = await app.request('/api/pdf/unlock', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ filePath: pdfPath, password: 'u123' }),
  });
  assert.equal(unlockOkRes.status, 200);
  const unlockOkJson = (await unlockOkRes.json()) as { ok: boolean; valid?: boolean };
  assert.equal(unlockOkJson.valid, true);

  const outlineCached = await app.request('/api/pdf/outline', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ filePath: pdfPath }),
  });
  assert.equal(outlineCached.status, 200);
  const outlineCachedJson = (await outlineCached.json()) as { ok: boolean; pageCount?: number };
  assert.equal(outlineCachedJson.ok, true);
  assert.equal(outlineCachedJson.pageCount, 1);

  const lockRes = await app.request('/api/pdf/lock', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ filePath: pdfPath }),
  });
  assert.equal(lockRes.status, 200);

  const afterLock = await app.request('/api/pdf/outline', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ filePath: pdfPath }),
  });
  assert.equal(afterLock.status, 400);
  const afterLockJson = (await afterLock.json()) as { ok: boolean; needsPassword?: boolean };
  assert.equal(afterLockJson.needsPassword, true);
});

test('pruneGlobalSnapshots removes expired and over-quota snapshots while keeping protected IDs', () => {
  const prevDir = process.env.GEMINI_OFFICE_PDF_BACKUP_DIR;
  const tmpRoot = fs.mkdtempSync(path.join(os.tmpdir(), 'gemini-pdf-snaps-'));
  process.env.GEMINI_OFFICE_PDF_BACKUP_DIR = path.join(tmpRoot, 'backups');
  try {
    const dummyPdf = path.join(tmpRoot, 'sample.pdf');
    fs.writeFileSync(dummyPdf, Buffer.alloc(1024, 0x41));
    const sOld = createPdfBackupSnapshot(dummyPdf, 'old');
    const sMid = createPdfBackupSnapshot(dummyPdf, 'mid');
    const sKeep = createPdfBackupSnapshot(dummyPdf, 'keep');

    const bucketDir = path.dirname(sOld.backupPdfPath);
    const oldMetaPath = path.join(bucketDir, `${sOld.snapshotId}.json`);
    const midMetaPath = path.join(bucketDir, `${sMid.snapshotId}.json`);
    const now = Date.now();
    const oldMeta = JSON.parse(fs.readFileSync(oldMetaPath, 'utf8')) as { createdAt: number };
    oldMeta.createdAt = now - 40 * 86_400_000;
    fs.writeFileSync(oldMetaPath, JSON.stringify(oldMeta), 'utf8');

    const midMeta = JSON.parse(fs.readFileSync(midMetaPath, 'utf8')) as { createdAt: number };
    midMeta.createdAt = now - 2 * 86_400_000;
    fs.writeFileSync(midMetaPath, JSON.stringify(midMeta), 'utf8');

    const pruned = pruneGlobalSnapshots({
      maxAgeMs: 30 * 86_400_000,
      maxTotalBytes: 1500,
      now,
      force: true,
      keepIds: [sKeep.snapshotId],
    });
    assert.equal(pruned.prunedCount, 2);
    const list = listPdfBackupSnapshots(dummyPdf);
    assert.equal(list.length, 1);
    assert.equal(list[0]!.snapshotId, sKeep.snapshotId);
  } finally {
    if (prevDir === undefined) {
      delete process.env.GEMINI_OFFICE_PDF_BACKUP_DIR;
    } else {
      process.env.GEMINI_OFFICE_PDF_BACKUP_DIR = prevDir;
    }
    try {
      fs.rmSync(tmpRoot, { recursive: true, force: true });
    } catch {
      // ignore
    }
  }
});

test('pin mode sets, retrieves, clears, and resolves when no Acrobat doc is active', async (t) => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'gemini-pdf-pin-'));
  const pdfPath = path.join(tmpDir, 'pinned.pdf');
  fs.writeFileSync(pdfPath, '%PDF-1.4\n%%EOF\n');
  t.after(() => {
    setPinnedPdf(null);
    try {
      fs.rmSync(tmpDir, { recursive: true, force: true });
    } catch {
      // ignore
    }
  });

  const setRes = setPinnedPdf(pdfPath);
  assert.equal(setRes.ok, true);
  assert.equal(getPinnedPdf(), path.resolve(pdfPath));

  const resolved = await resolveActiveOrExplicitPdfPath();
  assert.equal(resolved.ok, true);
  // If Acrobat happens to be running with another doc, still verify pin helpers worked.
  if (resolved.ok && getPinnedPdf() === path.resolve(pdfPath)) {
    assert.ok(resolved.filePath.endsWith('.pdf'));
  }

  const badRes = setPinnedPdf(path.join(tmpDir, 'not.txt'));
  assert.equal(badRes.ok, false);

  const clrRes = setPinnedPdf(null);
  assert.equal(clrRes.ok, true);
  assert.equal(getPinnedPdf(), null);
});

test('groupPagesIntoSections respects char cap and grows limit when exceeding maxSections', () => {
  const pages = Array.from({ length: 10 }, (_, idx) => ({
    page: idx + 1,
    text: 'A'.repeat(2500),
  }));
  const secs = groupPagesIntoSections(pages, 6000, 3);
  assert.ok(secs.length >= 1 && secs.length <= 3, `Expected <=3 sections, got ${secs.length}`);
  assert.equal(secs[0]!.startPage, 1);
  assert.equal(secs[secs.length - 1]!.endPage, 10);
});

test('pdf_index builds/caches BM25 index and ranks Chinese and English queries first', async (t) => {
  const probe = await probePdfEngine();
  if (!probe.ok) {
    t.skip(`PyMuPDF not available: ${probe.error}`);
    return;
  }
  const prevIdx = process.env.GEMINI_OFFICE_PDF_INDEX_DIR;
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'gemini-pdf-idx-'));
  const pdfPath = path.join(tmpDir, 'long.pdf');
  const idxDir = path.join(tmpDir, 'idx');
  process.env.GEMINI_OFFICE_PDF_INDEX_DIR = idxDir;
  const pythonExe = process.platform === 'win32' ? 'python' : 'python3';

  t.after(() => {
    if (prevIdx === undefined) {
      delete process.env.GEMINI_OFFICE_PDF_INDEX_DIR;
    } else {
      process.env.GEMINI_OFFICE_PDF_INDEX_DIR = prevIdx;
    }
    try {
      fs.rmSync(tmpDir, { recursive: true, force: true });
    } catch {
      // ignore
    }
  });

  const createScript = `
import fitz
doc = fitz.open()
font_path = r"C:\\Windows\\Fonts\\msyh.ttc"
p1 = doc.new_page(width=595, height=842)
p1.insert_text((50, 100), "Overview introduction and project scope.", fontname="helv", fontsize=12)
p2 = doc.new_page(width=595, height=842)
try:
    p2.insert_font(fontname="zh", fontfile=font_path)
    p2.insert_text((50, 100), "违约责任条款：违约金按合同总额百分之十计算。", fontname="zh", fontsize=12)
except Exception:
    p2.insert_text((50, 100), "Penalty clause: 违约金 10 percent.", fontname="china-ss", fontsize=12)
p3 = doc.new_page(width=595, height=842)
p3.insert_text((50, 100), "Architecture benchmark latency throughput metrics.", fontname="helv", fontsize=12)
doc.save(r"${pdfPath.replace(/\\/g, '\\\\')}")
doc.close()
`;
  execFileSync(pythonExe, ['-c', createScript], { windowsHide: true });

  const build1 = await runPdfOp('index_status', { filePath: pdfPath });
  assert.equal(build1.ok, true);
  assert.equal(build1.cached, false);
  assert.equal(build1.pageCount, 3);

  const build2 = await runPdfOp('index_status', { filePath: pdfPath });
  assert.equal(build2.ok, true);
  assert.equal(build2.cached, true);

  const qZh = await runPdfOp('query', { filePath: pdfPath, query: '违约金' });
  assert.equal(qZh.ok, true);
  const zhMatches = qZh.matches as Array<{ page: number; score: number }>;
  assert.ok(zhMatches.length >= 1);
  assert.equal(zhMatches[0]!.page, 2);

  const qEn = await runPdfOp('query', { filePath: pdfPath, query: 'throughput latency' });
  assert.equal(qEn.ok, true);
  const enMatches = qEn.matches as Array<{ page: number; score: number }>;
  assert.ok(enMatches.length >= 1);
  assert.equal(enMatches[0]!.page, 3);
});

test('Windows OCR recognizes scanned PDF page and writes searchable invisible text layer', async (t) => {
  if (process.platform !== 'win32') {
    t.skip('Windows OCR only available on win32');
    return;
  }
  const ocrAvail = await isWindowsOcrAvailable();
  if (!ocrAvail.available) {
    t.skip('Windows OCR language packs unavailable');
    return;
  }
  const probe = await probePdfEngine();
  if (!probe.ok) {
    t.skip(`PyMuPDF not available: ${probe.error}`);
    return;
  }

  const prevIdx = process.env.GEMINI_OFFICE_PDF_INDEX_DIR;
  const prevBak = process.env.GEMINI_OFFICE_PDF_BACKUP_DIR;
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'gemini-pdf-ocr-test-'));
  const pdfPath = path.join(tmpDir, 'scan.pdf');
  process.env.GEMINI_OFFICE_PDF_INDEX_DIR = path.join(tmpDir, 'idx');
  process.env.GEMINI_OFFICE_PDF_BACKUP_DIR = path.join(tmpDir, 'bak');
  const pythonExe = 'python';

  t.after(() => {
    if (prevIdx === undefined) delete process.env.GEMINI_OFFICE_PDF_INDEX_DIR;
    else process.env.GEMINI_OFFICE_PDF_INDEX_DIR = prevIdx;
    if (prevBak === undefined) delete process.env.GEMINI_OFFICE_PDF_BACKUP_DIR;
    else process.env.GEMINI_OFFICE_PDF_BACKUP_DIR = prevBak;
    try {
      fs.rmSync(tmpDir, { recursive: true, force: true });
    } catch {
      // ignore
    }
  });

  const createScript = `
import fitz
src = fitz.open()
sp = src.new_page(width=595, height=300)
sp.insert_text((40, 120), "INVOICE TOTAL 12345", fontname="helv", fontsize=36, color=(0, 0, 0))
pix = sp.get_pixmap(dpi=200, alpha=False)
img_bytes = pix.tobytes("png")
src.close()

dst = fitz.open()
dp = dst.new_page(width=595, height=300)
dp.insert_image(dp.rect, stream=img_bytes)
dst.save(r"${pdfPath.replace(/\\/g, '\\\\')}")
dst.close()
`;
  execFileSync(pythonExe, ['-c', createScript], { windowsHide: true });

  const beforeSearch = await runPdfWorker<{ ok: boolean; totalMatches: number }>({
    command: 'search',
    filePath: pdfPath,
    query: 'INVOICE',
  });
  assert.equal(beforeSearch.ok, true);
  assert.equal(beforeSearch.totalMatches, 0);

  const ocrRes = await runPdfOp('ocr', {
    filePath: pdfPath,
    pages: [1],
    writeTextLayer: true,
    language: 'en-US',
  });
  assert.equal(ocrRes.ok, true, JSON.stringify(ocrRes));
  assert.equal(ocrRes.textLayerWritten, true, JSON.stringify(ocrRes));

  const afterSearch = await runPdfWorker<{ ok: boolean; totalMatches: number }>({
    command: 'search',
    filePath: pdfPath,
    query: 'INVOICE',
  });
  assert.equal(afterSearch.ok, true);
  assert.ok(afterSearch.totalMatches >= 1, 'Expected INVOICE after OCR text layer write');
});

test('Stage 4: locate_quote finds adjacent page, anchorRect picks second duplicate, and /api/selection attaches pdfAnchor', async (t) => {
  const probe = await probePdfEngine();
  if (!probe.ok) {
    t.skip(`PyMuPDF not available: ${probe.error}`);
    return;
  }
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'gemini-pdf-s4-'));
  const pdfPath = path.join(tmpDir, 'stage4.pdf');
  const pythonExe = process.platform === 'win32' ? 'python' : 'python3';
  t.after(() => {
    try {
      fs.rmSync(tmpDir, { recursive: true, force: true });
    } catch {
      // ignore
    }
  });

  const createScript = `
import fitz
doc = fitz.open()
p1 = doc.new_page(width=595, height=842)
p1.insert_text((50, 120), "DupWord appears first here.", fontname="helv", fontsize=12)
p1.insert_text((50, 320), "DupWord appears second here.", fontname="helv", fontsize=12)
p2 = doc.new_page(width=595, height=842)
p2.insert_text((50, 180), "UniquePhraseOnPageTwo clause text", fontname="helv", fontsize=12)
doc.save(r"${pdfPath.replace(/\\/g, '\\\\')}")
doc.close()
`;
  execFileSync(pythonExe, ['-c', createScript], { windowsHide: true });

  // 1) locate_quote finds page 2 phrase when passed page 1
  const loc = await runPdfWorker<{
    ok: boolean;
    found: boolean;
    page: number;
    firstLineText: string;
    pdfPoint: { x: number; y: number };
    rotation: number;
  }>({
    command: 'locate_quote',
    filePath: pdfPath,
    page: 1,
    query: 'UniquePhraseOnPageTwo',
  });
  assert.equal(loc.ok, true);
  assert.equal(loc.found, true);
  assert.equal(loc.page, 2);
  assert.ok(loc.firstLineText.includes('UniquePhraseOnPageTwo'));
  assert.equal(typeof loc.pdfPoint.x, 'number');
  assert.equal(typeof loc.pdfPoint.y, 'number');
  assert.equal(loc.rotation, 0);

  // 2) anchorRect selects second DupWord (around y=308..324)
  const addRes = await runPdfWorker<{ ok: boolean; addedCount: number }>({
    command: 'add_annotations',
    filePath: pdfPath,
    annotations: [
      {
        kind: 'highlight',
        page: 1,
        searchText: 'DupWord',
        anchorRect: [48, 305, 110, 326],
        comment: 'second dup',
      },
    ],
  });
  assert.equal(addRes.ok, true);
  assert.equal(addRes.addedCount, 1);

  const annots = await runPdfWorker<{
    ok: boolean;
    annotations: Array<{ rect: [number, number, number, number] }>;
  }>({
    command: 'read_annotations',
    filePath: pdfPath,
  });
  assert.equal(annots.ok, true);
  assert.equal(annots.annotations.length, 1);
  assert.ok(
    annots.annotations[0]!.rect[1] > 280,
    `Expected second DupWord annotation y > 280, got ${JSON.stringify(annots.annotations[0]!.rect)}`,
  );

  // 3) /api/pdf/extract-selection followed by /api/selection attaches pdfAnchor
  const app = createApp();
  const extRes = await app.request('/api/pdf/extract-selection', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      filePath: pdfPath,
      page: 1,
      x0: 48,
      y0: 306,
      x1: 210,
      y1: 325,
    }),
  });
  assert.equal(extRes.status, 200);
  const extJson = (await extRes.json()) as { ok: boolean; hasSelection?: boolean; text?: string };
  assert.equal(extJson.ok, true);
  assert.equal(extJson.hasSelection, true);

  const selRes = await app.request('/api/selection', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      host: 'pdf',
      hasSelection: true,
      text: extJson.text,
      source: 'pdf:page:1',
      label: '第 1 页',
    }),
  });
  assert.equal(selRes.status, 200);
  const selJson = (await selRes.json()) as {
    ok: boolean;
    selection: { pdfAnchor?: { page: number; rect?: number[]; filePath?: string } };
  };
  assert.ok(selJson.selection.pdfAnchor, 'Expected pdfAnchor to be attached');
  assert.equal(selJson.selection.pdfAnchor!.page, 1);
  assert.ok(Array.isArray(selJson.selection.pdfAnchor!.rect));
  assert.equal(selJson.selection.pdfAnchor!.rect!.length, 4);
});

test('Stage 5: forms, redact, compare, translate_apply, manage_pages extensions, stamp, structure, export, review, preview_edit', async (t) => {
  const probe = await probePdfEngine();
  if (!probe.ok) {
    t.skip(`PyMuPDF not available: ${probe.error}`);
    return;
  }

  const prevBak = process.env.GEMINI_OFFICE_PDF_BACKUP_DIR;
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'gemini-pdf-s5-'));
  process.env.GEMINI_OFFICE_PDF_BACKUP_DIR = path.join(tmpDir, 'bak');
  const pythonExe = process.platform === 'win32' ? 'python' : 'python3';

  t.after(() => {
    if (prevBak === undefined) delete process.env.GEMINI_OFFICE_PDF_BACKUP_DIR;
    else process.env.GEMINI_OFFICE_PDF_BACKUP_DIR = prevBak;
    try {
      fs.rmSync(tmpDir, { recursive: true, force: true });
    } catch {
      // ignore
    }
  });

  // 1) Forms: form_read / form_fill
  const formPdf = path.join(tmpDir, 'form.pdf');
  execFileSync(
    pythonExe,
    [
      '-c',
      `
import fitz
doc = fitz.open()
p = doc.new_page(width=595, height=842)
w_txt = fitz.Widget()
w_txt.field_name = "FullName"
w_txt.field_type = fitz.PDF_WIDGET_TYPE_TEXT
w_txt.rect = fitz.Rect(50, 50, 250, 75)
w_txt.field_value = ""
p.add_widget(w_txt)

w_chk = fitz.Widget()
w_chk.field_name = "Agree"
w_chk.field_type = fitz.PDF_WIDGET_TYPE_CHECKBOX
w_chk.rect = fitz.Rect(50, 90, 70, 110)
w_chk.field_value = "Off"
p.add_widget(w_chk)
doc.save(r"${formPdf.replace(/\\/g, '\\\\')}")
doc.close()
`,
    ],
    { windowsHide: true },
  );

  const fRead1 = await runPdfOp('form_read', { filePath: formPdf });
  assert.equal(fRead1.ok, true);
  assert.equal(fRead1.total, 2);

  const fFill = await runPdfOp('form_fill', {
    filePath: formPdf,
    values: { FullName: 'Alice Zhang', Agree: true },
  });
  assert.equal(fFill.ok, true);
  assert.equal(fFill.updatedCount, 2);

  const fRead2 = await runPdfOp('form_read', { filePath: formPdf });
  const fields2 = fRead2.fields as Array<{ name: string; value: string }>;
  assert.equal(fields2.find((f) => f.name === 'FullName')?.value, 'Alice Zhang');
  assert.notEqual(fields2.find((f) => f.name === 'Agree')?.value, 'Off');

  // 2) Redact: phone_cn dryRun + copy removes phone from text layer
  const redactPdf = path.join(tmpDir, 'redact_src.pdf');
  execFileSync(
    pythonExe,
    [
      '-c',
      `
import fitz
doc = fitz.open()
p = doc.new_page(width=595, height=842)
p.insert_text((50, 100), "Contact phone: 13812345678 and keep public info.", fontname="helv", fontsize=12)
doc.save(r"${redactPdf.replace(/\\/g, '\\\\')}")
doc.close()
`,
    ],
    { windowsHide: true },
  );
  const redDry = await runPdfOp('redact', {
    filePath: redactPdf,
    targets: [{ preset: 'phone_cn' }],
    dryRun: true,
  });
  assert.equal(redDry.ok, true);
  assert.equal(redDry.dryRun, true);
  assert.ok(Number(redDry.matchCount) >= 1);

  const redExec = await runPdfOp('redact', {
    filePath: redactPdf,
    targets: [{ preset: 'phone_cn' }],
    dryRun: false,
    inPlace: false,
    scrubMetadata: true,
  });
  assert.equal(redExec.ok, true);
  const redOutPath = String(redExec.outputPath);
  assert.equal(fs.existsSync(redOutPath), true);
  const redPages = await runPdfWorker<{ ok: boolean; pages: Array<{ text: string }> }>({
    command: 'read_pages',
    filePath: redOutPath,
    startPage: 1,
    endPage: 1,
  });
  assert.ok(!redPages.pages[0]!.text.includes('13812345678'));
  assert.ok(redPages.pages[0]!.text.includes('public info'));

  // 3) Compare two versions + annotate
  const oldPdf = path.join(tmpDir, 'v1.pdf');
  const newPdf = path.join(tmpDir, 'v2.pdf');
  execFileSync(
    pythonExe,
    [
      '-c',
      `
import fitz
d1 = fitz.open()
p1 = d1.new_page(width=595, height=842)
p1.insert_text((50, 100), "Payment due within 30 days. RemoveOldWord here.", fontname="helv", fontsize=12)
d1.save(r"${oldPdf.replace(/\\/g, '\\\\')}")
d1.close()

d2 = fitz.open()
p2 = d2.new_page(width=595, height=842)
p2.insert_text((50, 100), "Payment due within 60 days. BrandNewClause here.", fontname="helv", fontsize=12)
d2.save(r"${newPdf.replace(/\\/g, '\\\\')}")
d2.close()
`,
    ],
    { windowsHide: true },
  );
  const cmpRes = await runPdfOp('compare', {
    filePath: newPdf,
    otherFilePath: oldPdf,
    annotate: true,
  });
  assert.equal(cmpRes.ok, true);
  assert.ok(Number(cmpRes.totalChanges) >= 1);
  assert.equal(cmpRes.annotated, true);

  // 4) translate_apply (overlay & bilingual)
  const trSrc = path.join(tmpDir, 'en.pdf');
  execFileSync(
    pythonExe,
    [
      '-c',
      `
import fitz
d = fitz.open()
p = d.new_page(width=595, height=842)
p.insert_text((50, 100), "Hello world agreement clause.", fontname="helv", fontsize=12)
d.save(r"${trSrc.replace(/\\/g, '\\\\')}")
d.close()
`,
    ],
    { windowsHide: true },
  );
  const trExt = await runPdfWorker<{ ok: boolean; blocks: Array<{ id: string; page: number; bbox: number[]; fontSize: number; color: string }> }>({
    command: 'translate_extract',
    filePath: trSrc,
  });
  assert.equal(trExt.ok, true);
  assert.ok(trExt.blocks.length >= 1);
  const trApply = await runPdfWorker<{ ok: boolean; outputPath: string; pageCount: number }>({
    command: 'translate_apply',
    filePath: trSrc,
    mode: 'bilingual',
    blocks: trExt.blocks,
    translations: { [trExt.blocks[0]!.id]: '你好世界协议条款' },
  });
  assert.equal(trApply.ok, true);
  assert.equal(trApply.pageCount, 2);
  const trRead = await runPdfWorker<{ ok: boolean; pages: Array<{ text: string }> }>({
    command: 'read_pages',
    filePath: trApply.outputPath,
    startPage: 2,
    endPage: 2,
  });
  assert.ok(trRead.pages[0]!.text.includes('你好世界'));

  // 5) manage_pages extensions + stamp + structure + export + review + preview_edit
  const multiPdf = path.join(tmpDir, 'multi.pdf');
  const mergeSrc = path.join(tmpDir, 'merge_src.pdf');
  execFileSync(
    pythonExe,
    [
      '-c',
      `
import fitz
d = fitz.open()
p1 = d.new_page(width=595, height=842)
p1.insert_text((50, 80), "Header Alpha Title", fontname="helv", fontsize=18)
p1.insert_text((50, 130), "OriginalBodyToken stays untouched on preview.", fontname="helv", fontsize=12)
p1.insert_text((50, 170), "ClickHereLink", fontname="helv", fontsize=12)
# Embed a 100x100 PNG image for extract_images test
pix = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 100, 100), False)
pix.clear_with(128)
p1.insert_image(fitz.Rect(50, 220, 150, 320), stream=pix.tobytes("png"))
p2 = d.new_page(width=595, height=842)
p2.insert_text((50, 100), "Page Two Body", fontname="helv", fontsize=12)
d.save(r"${multiPdf.replace(/\\/g, '\\\\')}")
d.close()

m = fitz.open()
mp = m.new_page(width=595, height=842)
mp.insert_text((50, 100), "Merged Extra Page", fontname="helv", fontsize=12)
m.save(r"${mergeSrc.replace(/\\/g, '\\\\')}")
m.close()
`,
    ],
    { windowsHide: true },
  );

  // Stamp page numbers on 2-page PDF
  const stampRes = await runPdfOp('stamp', {
    filePath: multiPdf,
    kind: 'page_number',
    text: '第 {page} 页 / 共 {total} 页',
  });
  assert.equal(stampRes.ok, true);
  const stampRead = await runPdfWorker<{ ok: boolean; pages: Array<{ text: string }> }>({
    command: 'read_pages',
    filePath: multiPdf,
    startPage: 2,
    endPage: 2,
  });
  assert.ok(stampRead.pages[0]!.text.includes('第 2 页'), `Got: ${stampRead.pages[0]!.text}`);

  // preview_edit must NOT mutate bytes on disk
  const bytesBeforePreview = fs.readFileSync(multiPdf);
  const prevRes = await runPdfOp('preview_edit', {
    filePath: multiPdf,
    edits: [{ page: 1, operation: 'replace', searchText: 'OriginalBodyToken', newText: 'PreviewNewToken' }],
  });
  assert.equal(prevRes.ok, true);
  assert.equal(prevRes.dryRun, true);
  assert.ok((prevRes.previews as unknown[]).length >= 2);
  assert.equal(Buffer.compare(bytesBeforePreview, fs.readFileSync(multiPdf)), 0);

  // Structure: set_toc, add_link, read_links, set_metadata
  const tocRes = await runPdfOp('structure', {
    filePath: multiPdf,
    action: 'set_toc',
    toc: [[1, 'Chapter 1', 1], [1, 'Chapter 2', 2]],
  });
  assert.equal(tocRes.ok, true);
  const linkAdd = await runPdfOp('structure', {
    filePath: multiPdf,
    action: 'add_link',
    page: 1,
    searchText: 'ClickHereLink',
    uri: 'https://example.com',
  });
  assert.equal(linkAdd.ok, true);
  const linkRead = await runPdfOp('structure', { filePath: multiPdf, action: 'read_links' });
  assert.equal(linkRead.ok, true);
  assert.equal(linkRead.total, 1);
  const metaRes = await runPdfOp('structure', {
    filePath: multiPdf,
    action: 'set_metadata',
    metadata: { title: 'Test Meta Title' },
  });
  assert.equal(metaRes.ok, true);

  // Review: add annot -> reply -> set_status -> summary
  const baseAnn = await runPdfWorker<{ ok: boolean; addedIds: string[] }>({
    command: 'add_annotations',
    filePath: multiPdf,
    annotations: [{ kind: 'highlight', page: 1, searchText: 'Header Alpha', comment: 'check header' }],
  });
  assert.equal(baseAnn.ok, true);
  const parentAnnotId = baseAnn.addedIds[0]!;
  const repRes = await runPdfOp('review', {
    filePath: multiPdf,
    action: 'reply',
    annotId: parentAnnotId,
    text: 'Looks good to me',
  });
  assert.equal(repRes.ok, true);
  const stRes = await runPdfOp('review', {
    filePath: multiPdf,
    action: 'set_status',
    annotId: parentAnnotId,
    status: 'Accepted',
  });
  assert.equal(stRes.ok, true);
  const sumRes = await runPdfOp('review', { filePath: multiPdf, action: 'summary' });
  assert.equal(sumRes.ok, true);
  const rows = sumRes.rows as Array<{ id: string; status: string; isReply: boolean }>;
  assert.equal(rows.find((r) => r.id === parentAnnotId)?.status, 'Accepted');
  assert.ok(rows.some((r) => r.isReply));

  // Export: extract_images, to_markdown, compress
  const expImg = await runPdfOp('export', {
    filePath: multiPdf,
    action: 'extract_images',
    outputDir: path.join(tmpDir, 'imgs'),
  });
  assert.equal(expImg.ok, true);
  assert.ok(Number(expImg.imageCount) >= 1);
  const expMd = await runPdfOp('export', { filePath: multiPdf, action: 'to_markdown' });
  assert.equal(expMd.ok, true);
  assert.equal(fs.existsSync(String(expMd.outputPath)), true);
  const expCmp = await runPdfOp('export', { filePath: multiPdf, action: 'compress' });
  assert.equal(expCmp.ok, true);
  assert.equal(fs.existsSync(String(expCmp.outputPath)), true);

  // manage_pages extensions: insert_blank, reorder, merge, split, crop, set_page_labels
  const insBlank = await runPdfWorker<{ ok: boolean; pageCount: number }>({
    command: 'manage_pages',
    filePath: multiPdf,
    action: 'insert_blank',
    afterPage: 1,
    count: 1,
  });
  assert.equal(insBlank.ok, true);
  assert.equal(insBlank.pageCount, 3);

  const reord = await runPdfWorker<{ ok: boolean; pageCount: number }>({
    command: 'manage_pages',
    filePath: multiPdf,
    action: 'reorder',
    newOrder: [3, 1, 2],
  });
  assert.equal(reord.ok, true);

  const merged = await runPdfWorker<{ ok: boolean; pageCount: number }>({
    command: 'manage_pages',
    filePath: multiPdf,
    action: 'merge',
    sourcePath: mergeSrc,
    afterPage: 3,
  });
  assert.equal(merged.ok, true);
  assert.equal(merged.pageCount, 4);

  const splitDir = path.join(tmpDir, 'splits');
  fs.mkdirSync(splitDir, { recursive: true });
  const splitRes = await runPdfWorker<{ ok: boolean; outputs: Array<{ outputPath: string }> }>({
    command: 'manage_pages',
    filePath: multiPdf,
    action: 'split',
    ranges: [[1, 2], [3, 4]],
    outputDir: splitDir,
  });
  assert.equal(splitRes.ok, true);
  assert.equal(splitRes.outputs.length, 2);
  assert.equal(fs.existsSync(splitRes.outputs[0]!.outputPath), true);

  const cropRes = await runPdfWorker<{ ok: boolean }>({
    command: 'manage_pages',
    filePath: multiPdf,
    action: 'crop',
    pages: [1],
    margins: { top: 20, right: 20, bottom: 20, left: 20 },
  });
  assert.equal(cropRes.ok, true);

  const labelRes = await runPdfWorker<{ ok: boolean }>({
    command: 'manage_pages',
    filePath: multiPdf,
    action: 'set_page_labels',
    labels: [{ startpage: 0, prefix: 'A-', style: 'D', firstpagenum: 1 }],
  });
  assert.equal(labelRes.ok, true);
});

test('Stage 7: deferred Acrobat reopen coalesces consecutive writes, flushes cleanly, and honors linger=0', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'gemini-pdf-linger-'));
  const fp = path.join(tmpDir, 'linger.pdf');
  fs.writeFileSync(fp, '%PDF-1.4\n%%EOF\n');
  const prevEnv = process.env.GEMINI_OFFICE_PDF_REOPEN_LINGER_MS;

  const reset = () => {
    __setAcrobatReloadHooksForTests(null);
    if (prevEnv === undefined) delete process.env.GEMINI_OFFICE_PDF_REOPEN_LINGER_MS;
    else process.env.GEMINI_OFFICE_PDF_REOPEN_LINGER_MS = prevEnv;
  };

  try {
    // Case (a): consecutive writes coalesce saveAndClose=1 and reopen=1 after linger
    let closeCalls = 0;
    let reopenCalls = 0;
    process.env.GEMINI_OFFICE_PDF_REOPEN_LINGER_MS = '150';
    __setAcrobatReloadHooksForTests({
      saveAndClose: async () => {
        closeCalls += 1;
        return { ok: true, wasOpen: true, savedPage: 3 };
      },
      reopen: async (_p, page) => {
        reopenCalls += 1;
        return { ok: true, page };
      },
    });

    const r1 = await withAcrobatReloadLock(fp, async () => ({ ok: true }));
    assert.equal(r1.reopenScheduled, true);
    const r2 = await withAcrobatReloadLock(fp, async () => ({ ok: true }));
    assert.equal(r2.reopenScheduled, true);
    assert.equal(closeCalls, 1);
    assert.equal(reopenCalls, 0);

    await new Promise((r) => setTimeout(r, 320));
    assert.equal(reopenCalls, 1);

    // Case (b): explicit flush reopens synchronously once and timer does not double-fire
    closeCalls = 0;
    reopenCalls = 0;
    await withAcrobatReloadLock(fp, async () => ({ ok: true }));
    assert.equal(reopenCalls, 0);
    await flushPendingReopens(fp);
    assert.equal(reopenCalls, 1);
    await new Promise((r) => setTimeout(r, 250));
    assert.equal(reopenCalls, 1);

    // Case (c): linger=0 reopens immediately without reopenScheduled
    closeCalls = 0;
    reopenCalls = 0;
    process.env.GEMINI_OFFICE_PDF_REOPEN_LINGER_MS = '0';
    const r3 = await withAcrobatReloadLock(fp, async () => ({ ok: true }));
    assert.equal(r3.reopenScheduled, undefined);
    assert.equal(r3.reloaded, true);
    assert.equal(reopenCalls, 1);

    // Case (d): immediateReopen=true overrides positive linger
    closeCalls = 0;
    reopenCalls = 0;
    process.env.GEMINI_OFFICE_PDF_REOPEN_LINGER_MS = '5000';
    const r4 = await withAcrobatReloadLock(fp, async () => ({ ok: true }), {
      immediateReopen: true,
    });
    assert.equal(r4.reopenScheduled, undefined);
    assert.equal(r4.reloaded, true);
    assert.equal(reopenCalls, 1);
  } finally {
    await flushPendingReopens(fp).catch(() => {});
    reset();
    try {
      fs.rmSync(tmpDir, { recursive: true, force: true });
    } catch {
      // ignore
    }
  }
});

test('Stage 8 audit fixes: deletePdfBackupSnapshot, encrypted outline flag, booktabs table fallback, clean search clip, markdown pages', async (t) => {
  const probe = await probePdfEngine();
  if (!probe.ok) {
    t.skip(`PyMuPDF not available: ${probe.error}`);
    return;
  }
  const prevBackupDir = process.env.GEMINI_OFFICE_PDF_BACKUP_DIR;
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'gemini-pdf-audit-'));
  process.env.GEMINI_OFFICE_PDF_BACKUP_DIR = path.join(tmpDir, 'backups');
  const pythonExe = process.platform === 'win32' ? 'python' : 'python3';

  t.after(() => {
    if (prevBackupDir === undefined) delete process.env.GEMINI_OFFICE_PDF_BACKUP_DIR;
    else process.env.GEMINI_OFFICE_PDF_BACKUP_DIR = prevBackupDir;
    try {
      fs.rmSync(tmpDir, { recursive: true, force: true });
    } catch {
      // ignore
    }
  });

  // 1. deletePdfBackupSnapshot removes files and empty bucket dir
  const dummyPdf = path.join(tmpDir, 'dummy.pdf');
  fs.writeFileSync(dummyPdf, Buffer.alloc(256, 0x25));
  const snap = createPdfBackupSnapshot(dummyPdf, 'temp');
  assert.equal(listPdfBackupSnapshots(dummyPdf).length, 1);
  assert.equal(deletePdfBackupSnapshot(snap.snapshotId), true);
  assert.equal(listPdfBackupSnapshots(dummyPdf).length, 0);
  assert.equal(deletePdfBackupSnapshot(snap.snapshotId), false);

  // 2. Create encrypted PDF, booktabs table PDF, and tight-line search PDF
  const encPdf = path.join(tmpDir, 'enc.pdf');
  const booktabsPdf = path.join(tmpDir, 'booktabs.pdf');
  const mdOut = path.join(tmpDir, 'p2.md');
  const pyScript = `
import fitz

# Encrypted PDF
d1 = fitz.open()
p1 = d1.new_page(width=595, height=842)
p1.insert_text((50, 100), "Encrypted Audit Doc", fontname="helv", fontsize=12)
d1.save(r"${encPdf.replace(/\\/g, '\\\\')}", encryption=fitz.PDF_ENCRYPT_AES_256, user_pw="pw1", owner_pw="ow1")
d1.close()

# Booktabs (three-line) academic table + tight vertical lines for descender clipping check
d2 = fitz.open()
pa = d2.new_page(width=595, height=842)
pa.insert_text((50, 100), "PageOneMarker Alpha", fontname="helv", fontsize=12)
pb = d2.new_page(width=595, height=842)
pb.insert_text((50, 90), "PageTwoMarker typography jumping", fontname="helv", fontsize=11)
pb.insert_text((50, 101.5), "Table 2 Performance Comparison", fontname="helv", fontsize=11)
# Three-line academic table (horizontal rules only, no vertical rules)
pb.draw_line((50, 140), (420, 140), width=1.2)
pb.draw_line((50, 162), (420, 162), width=0.8)
pb.draw_line((50, 215), (420, 215), width=1.2)
headers = [(60, "Model"), (180, "IoU"), (270, "Dice"), (350, "Acc")]
for x, txt in headers:
    pb.insert_text((x, 155), txt, fontname="helv", fontsize=10)
rows = [
    ["UNet++", "81.2", "89.6", "94.1"],
    ["FSS-UNet++", "86.5", "92.8", "96.4"],
]
for ri, row in enumerate(rows):
    y = 180 + ri * 20
    for (x, _), val in zip(headers, row):
        pb.insert_text((x, y), val, fontname="helv", fontsize=10)
d2.save(r"${booktabsPdf.replace(/\\/g, '\\\\')}")
d2.close()
`;
  execFileSync(pythonExe, ['-c', pyScript], { windowsHide: true });

  // Verify outline reports isEncrypted: true
  const encOutline = await runPdfWorker<{ ok: boolean; isEncrypted?: boolean }>({
    command: 'outline',
    filePath: encPdf,
    passwords: { [encPdf]: 'pw1' },
  });
  assert.equal(encOutline.ok, true);
  assert.equal(encOutline.isEncrypted, true);

  // Verify search matchedText is clean (no descender bleed like "yp g")
  const srch = await runPdfWorker<{ ok: boolean; matches: Array<{ matchedText: string }> }>({
    command: 'search',
    filePath: booktabsPdf,
    query: 'Table 2',
  });
  assert.equal(srch.ok, true);
  assert.ok(srch.matches.length >= 1);
  assert.equal(srch.matches[0]!.matchedText, 'Table 2');

  // Verify three-line booktabs table fallback detects table cleanly
  const tbl = await runPdfWorker<{
    ok: boolean;
    tableCount: number;
    tables: Array<{ rowCount: number; colCount: number; rows: string[][] }>;
  }>({
    command: 'extract_tables',
    filePath: booktabsPdf,
    startPage: 2,
    endPage: 2,
  });
  assert.equal(tbl.ok, true);
  assert.ok(tbl.tableCount >= 1, `Expected >=1 booktabs table, got ${tbl.tableCount}`);
  assert.ok(tbl.tables[0]!.colCount >= 3);
  assert.ok(tbl.tables[0]!.rowCount >= 2);

  // Verify to_markdown honors pages filter
  const md = await runPdfWorker<{ ok: boolean; outputPath: string }>({
    command: 'export',
    filePath: booktabsPdf,
    action: 'to_markdown',
    pages: [2],
    outputPath: mdOut,
  });
  assert.equal(md.ok, true);
  const mdText = fs.readFileSync(md.outputPath, 'utf8');
  assert.equal(mdText.includes('PageTwoMarker'), true);
  assert.equal(mdText.includes('PageOneMarker'), false);
});

test('Stage 9 UX polish: redact id_cn vs bank_card deduplication, translate skips rotated watermarks and merges inline-split lines', async (t) => {
  const probe = await probePdfEngine();
  if (!probe.ok) {
    t.skip(`PyMuPDF not available: ${probe.error}`);
    return;
  }
  const prevBak = process.env.GEMINI_OFFICE_PDF_BACKUP_DIR;
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'gemini-pdf-polish-'));
  process.env.GEMINI_OFFICE_PDF_BACKUP_DIR = path.join(tmpDir, 'bak');
  const polishPdf = path.join(tmpDir, 'polish.pdf');
  const xOnlyPdf = path.join(tmpDir, 'x_only.pdf');
  const pythonExe = process.platform === 'win32' ? 'python' : 'python3';

  t.after(() => {
    if (prevBak === undefined) delete process.env.GEMINI_OFFICE_PDF_BACKUP_DIR;
    else process.env.GEMINI_OFFICE_PDF_BACKUP_DIR = prevBak;
    try {
      fs.rmSync(tmpDir, { recursive: true, force: true });
    } catch {
      // ignore
    }
  });

  const pyScript = `
import fitz

d = fitz.open()
p1 = d.new_page(width=595, height=842)
p1.insert_text((50, 80), "Phone: 13812345678", fontname="helv", fontsize=11)
p1.insert_text((50, 105), "ID1: 110101199003071234", fontname="helv", fontsize=11)
p1.insert_text((50, 130), "ID2: 11010119900307123X", fontname="helv", fontsize=11)
p1.insert_text((50, 155), "Email: alice@example.com", fontname="helv", fontsize=11)
p1.insert_text((50, 180), "Card: 6222021234567890123", fontname="helv", fontsize=11)

p2 = d.new_page(width=595, height=842)
# ORCID-style split author block: left chunk separated by ~9pt gap from right chunk,
# followed by a full-width second line
p2.insert_text((38, 215), "Changjiang Xiao a,b,*", fontname="helv", fontsize=9.5)
p2.insert_text((143, 215), ", Jialu Tang a,b, Yongjiu Feng a,b,", fontname="helv", fontsize=9.5)
p2.insert_text((38, 228), "Xinyue Tan a,b, Yanmin Jin a,b", fontname="helv", fontsize=9.5)
# Two distinct two-column body paragraphs
p2.insert_text((38, 360), "Left column line one about lunar landing.", fontname="helv", fontsize=10)
p2.insert_text((38, 374), "Left column line two continues here cleanly.", fontname="helv", fontsize=10)
p2.insert_text((310, 360), "Right column line one about LiDAR sensing.", fontname="helv", fontsize=10)
p2.insert_text((310, 374), "Right column line two stays completely separate.", fontname="helv", fontsize=10)
d.save(r"${polishPdf.replace(/\\/g, '\\\\')}")
d.close()

dx = fitz.open()
px = dx.new_page(width=595, height=842)
px.insert_text((50, 100), "Only X ID: 11010119900307123X", fontname="helv", fontsize=11)
dx.save(r"${xOnlyPdf.replace(/\\/g, '\\\\')}")
dx.close()
`;
  execFileSync(pythonExe, ['-c', pyScript], { windowsHide: true });

  // 1) bank_card intentionally placed BEFORE id_cn -> must still yield 5 unique hits with 2 id_cn & 1 bank_card
  const dryAll = await runPdfOp('redact', {
    filePath: polishPdf,
    dryRun: true,
    targets: [
      { page: 1, preset: 'bank_card' },
      { page: 1, preset: 'phone_cn' },
      { page: 1, preset: 'id_cn' },
      { page: 1, preset: 'email' },
    ],
  });
  assert.equal(dryAll.ok, true, JSON.stringify(dryAll));
  assert.equal(dryAll.matchCount, 5, JSON.stringify(dryAll));
  assert.equal(dryAll.regionCount, 5, JSON.stringify(dryAll));
  const matches = dryAll.matches as Array<{ kind: string }>;
  assert.equal(matches.filter((m) => m.kind === 'id_cn').length, 2, JSON.stringify(matches));
  assert.equal(matches.filter((m) => m.kind === 'bank_card').length, 1, JSON.stringify(matches));
  assert.equal(matches.filter((m) => m.kind === 'phone_cn').length, 1, JSON.stringify(matches));
  assert.equal(matches.filter((m) => m.kind === 'email').length, 1, JSON.stringify(matches));

  // 2) bank_card alone must NOT match the 17-digit prefix of an X-ending ID
  const dryX = await runPdfOp('redact', {
    filePath: xOnlyPdf,
    dryRun: true,
    targets: [{ preset: 'bank_card' }],
  });
  assert.equal(dryX.ok, true, JSON.stringify(dryX));
  assert.equal(dryX.matchCount, 0, JSON.stringify(dryX));

  // 3) Overlapping searchText + preset must deduplicate to 1 match / 1 region
  const dryDup = await runPdfOp('redact', {
    filePath: polishPdf,
    dryRun: true,
    targets: [
      { page: 1, searchText: '13812345678' },
      { page: 1, preset: 'phone_cn' },
    ],
  });
  assert.equal(dryDup.ok, true, JSON.stringify(dryDup));
  assert.equal(dryDup.matchCount, 1, JSON.stringify(dryDup));
  assert.equal(dryDup.regionCount, 1, JSON.stringify(dryDup));

  // 4) Stamp diagonal -35° watermark on page 2 and extract translation blocks
  const stampRes = await runPdfOp('stamp', {
    filePath: polishPdf,
    kind: 'watermark',
    text: '内部审阅样稿',
    pages: [2],
  });
  assert.equal(stampRes.ok, true, JSON.stringify(stampRes));

  const ext = await runPdfWorker<{
    ok: boolean;
    blocks: Array<{ id: string; text: string; bbox: number[]; lineRects?: number[][] }>;
  }>({
    command: 'translate_extract',
    filePath: polishPdf,
    pages: [2],
  });
  assert.equal(ext.ok, true, JSON.stringify(ext));
  assert.equal(
    ext.blocks.some((b) => b.text.includes('内部审阅样稿')),
    false,
    `Watermark should be skipped: ${JSON.stringify(ext.blocks)}`,
  );

  // Author line split around ORCID gap should be merged into a single block
  const authorBlocks = ext.blocks.filter(
    (b) => b.text.includes('Changjiang Xiao') || b.text.includes('Jialu Tang'),
  );
  assert.equal(authorBlocks.length, 1, `Expected 1 merged author block: ${JSON.stringify(authorBlocks)}`);
  assert.equal(authorBlocks[0]!.text.includes('Changjiang Xiao'), true);
  assert.equal(authorBlocks[0]!.text.includes('Jialu Tang'), true);
  assert.ok(Array.isArray(authorBlocks[0]!.lineRects) && authorBlocks[0]!.lineRects.length >= 1);

  // Two-column paragraphs must remain 2 distinct blocks
  const leftCols = ext.blocks.filter((b) => b.text.includes('Left column line one'));
  const rightCols = ext.blocks.filter((b) => b.text.includes('Right column line one'));
  assert.equal(leftCols.length, 1, JSON.stringify(ext.blocks));
  assert.equal(rightCols.length, 1, JSON.stringify(ext.blocks));
  assert.notEqual(leftCols[0]!.id, rightCols[0]!.id, 'Two-column paragraphs must not merge');
});

test('Stage 10 safety: save failure aborts without mutating/reopening, concurrent writes serialize, and empty translate_apply fails', async (t) => {
  const probe = await probePdfEngine();
  if (!probe.ok) {
    t.skip(`PyMuPDF not available: ${probe.error}`);
    return;
  }
  const prevBak = process.env.GEMINI_OFFICE_PDF_BACKUP_DIR;
  const prevLinger = process.env.GEMINI_OFFICE_PDF_REOPEN_LINGER_MS;
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'gemini-pdf-safety-'));
  process.env.GEMINI_OFFICE_PDF_BACKUP_DIR = path.join(tmpDir, 'bak');
  process.env.GEMINI_OFFICE_PDF_REOPEN_LINGER_MS = '0';
  const pdfPath = path.join(tmpDir, 'doc.pdf');
  const pythonExe = process.platform === 'win32' ? 'python' : 'python3';

  t.after(async () => {
    await flushPendingReopens().catch(() => {});
    __setAcrobatReloadHooksForTests(null);
    if (prevBak === undefined) delete process.env.GEMINI_OFFICE_PDF_BACKUP_DIR;
    else process.env.GEMINI_OFFICE_PDF_BACKUP_DIR = prevBak;
    if (prevLinger === undefined) delete process.env.GEMINI_OFFICE_PDF_REOPEN_LINGER_MS;
    else process.env.GEMINI_OFFICE_PDF_REOPEN_LINGER_MS = prevLinger;
    try {
      fs.rmSync(tmpDir, { recursive: true, force: true });
    } catch {
      // ignore
    }
  });

  execFileSync(
    pythonExe,
    [
      '-c',
      `import fitz; d=fitz.open(); p=d.new_page(); p.insert_text((60,60),"Hello World Safety Test"); d.save(r"${pdfPath.replace(/\\/g, '\\\\')}"); d.close()`,
    ],
    { windowsHide: true },
  );

  // 1) Acrobat saveAndClose returns ok=false (unsaved dirty save failure) -> must abort, NOT mutate, NOT call reopen
  let reopenCalled = 0;
  let mutateCalled = 0;
  __setAcrobatReloadHooksForTests({
    saveAndClose: async () => ({
      ok: false,
      wasOpen: true,
      savedDirty: false,
      error: 'simulated read-only save failure',
    }),
    reopen: async () => {
      reopenCalled += 1;
      return { ok: true, page: 1 };
    },
  });
  await assert.rejects(
    withAcrobatReloadLock(pdfPath, async () => {
      mutateCalled += 1;
      return { ok: true };
    }),
    /simulated read-only save failure/,
  );
  assert.equal(mutateCalled, 0);
  assert.equal(reopenCalled, 0);

  // 2) Concurrent two mutations on the same file serialize safely with two distinct valid snapshots
  __setAcrobatReloadHooksForTests({
    saveAndClose: async () => ({ ok: true, wasOpen: false }),
    reopen: async () => ({ ok: true, page: 1 }),
  });
  const [rot1, rot2] = await Promise.all([
    managePdfPages({ filePath: pdfPath, action: 'rotate', pages: [1], angle: 90 }),
    managePdfPages({ filePath: pdfPath, action: 'rotate', pages: [1], angle: 90 }),
  ]);
  assert.equal(rot1.ok, true);
  assert.equal(rot2.ok, true);
  assert.notEqual(rot1.snapshotId, rot2.snapshotId);
  const rotAfterTwo = execFileSync(
    pythonExe,
    ['-c', `import fitz; d=fitz.open(r"${pdfPath.replace(/\\/g, '\\\\')}"); print(d[0].rotation); d.close()`],
    { encoding: 'utf8', windowsHide: true },
  ).trim();
  assert.equal(rotAfterTwo, '180');

  // Restoring second snapshot brings rotation back to 90; restoring first brings it to 0
  const restore2 = await restorePdfSnapshot(String(rot2.snapshotId));
  assert.equal(restore2.ok, true);
  const rotAfterR2 = execFileSync(
    pythonExe,
    ['-c', `import fitz; d=fitz.open(r"${pdfPath.replace(/\\/g, '\\\\')}"); print(d[0].rotation); d.close()`],
    { encoding: 'utf8', windowsHide: true },
  ).trim();
  assert.equal(rotAfterR2, '90');

  // 3) translate_apply with empty translations array must return ok=false and NOT create fake translated PDF
  const fakeOut = path.join(tmpDir, 'empty_out.pdf');
  const emptyTrans = await runPdfWorker<{ ok: boolean; error?: string }>({
    command: 'translate_apply',
    filePath: pdfPath,
    outputPath: fakeOut,
    mode: 'overlay',
    blocks: [{ id: 'p1b0', page: 1, bbox: [50, 50, 200, 80], text: 'Hello World' }],
    translations: [],
  });
  assert.equal(emptyTrans.ok, false);
  assert.equal(fs.existsSync(fakeOut), false);
});

test('Stage 11 edge hardening: expectedDocVersion lock guard, unique xref annot IDs, ambiguous ID rejection, and bilingual alignment', async (t) => {
  const probe = await probePdfEngine();
  if (!probe.ok) {
    t.skip(`PyMuPDF not available: ${probe.error}`);
    return;
  }
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'gemini-pdf-s11-'));
  const backupDir = path.join(tmpDir, 'backups');
  const prevBackupDir = process.env.GEMINI_OFFICE_PDF_BACKUP_DIR;
  process.env.GEMINI_OFFICE_PDF_BACKUP_DIR = backupDir;
  const pdfPath = path.join(tmpDir, 'edge.pdf');
  const otherPath = path.join(tmpDir, 'other.pdf');
  const pythonExe = process.platform === 'win32' ? 'python' : 'python3';

  t.after(() => {
    __setAcrobatReloadHooksForTests(null);
    if (prevBackupDir === undefined) delete process.env.GEMINI_OFFICE_PDF_BACKUP_DIR;
    else process.env.GEMINI_OFFICE_PDF_BACKUP_DIR = prevBackupDir;
    try {
      fs.rmSync(tmpDir, { recursive: true, force: true });
    } catch {
      // ignore
    }
  });

  execFileSync(
    pythonExe,
    [
      '-c',
      `
import fitz, sys
d = fitz.open()
for i in range(3):
  p = d.new_page(width=400, height=500)
  p.insert_text((40, 80), f"PAGE {i+1}")
  a = p.add_text_annot((100, 150), f"Sticky {i+1}", icon="Note")
  a.set_info(title=f"User{i+1}")
  a.update()
d.save(sys.argv[1])
d.save(sys.argv[2])
d.close()
`,
      pdfPath,
      otherPath,
    ],
    { windowsHide: true },
  );

  __setAcrobatReloadHooksForTests({
    saveAndClose: async () => ({ ok: true, wasOpen: false }),
    reopen: async () => ({ ok: true, page: 1 }),
  });

  // 1) Server-side file lock rejects stale expectedDocVersion without modifying file
  const staleRes = await managePdfPages({
    filePath: pdfPath,
    action: 'rotate',
    pages: [1],
    angle: 90,
    expectedDocVersion: '0:0',
  });
  assert.equal(staleRes.ok, false);
  assert.match(String(staleRes.error || ''), /版本/);

  // 2) Ambiguous manual ID "Note" rejects with 0 deletions and returns candidate xref IDs
  const ambigRes = await runPdfWorker<{
    ok: boolean;
    ambiguous?: boolean;
    deletedCount?: number;
    ambiguousMatches?: Array<{ candidates: Array<{ id: string }> }>;
  }>({
    command: 'delete_annotations',
    filePath: pdfPath,
    annotIds: ['Note'],
  });
  assert.equal(ambigRes.ok, false);
  assert.equal(ambigRes.ambiguous, true);
  assert.equal(ambigRes.deletedCount, 0);
  assert.equal(ambigRes.ambiguousMatches?.[0]?.candidates.length, 3);

  // 3) read_annotations assigns unique xref IDs; deleting 1st leaves 2nd & 3rd untouched
  const readRes = await runPdfWorker<{
    ok: boolean;
    annotations: Array<{ id: string; content: string }>;
  }>({
    command: 'read_annotations',
    filePath: pdfPath,
  });
  assert.equal(readRes.ok, true);
  assert.equal(readRes.annotations.length, 3);
  assert.equal(new Set(readRes.annotations.map((a) => a.id)).size, 3);
  const delOne = await runPdfWorker<{ ok: boolean; deletedCount: number }>({
    command: 'delete_annotations',
    filePath: pdfPath,
    annotIds: [readRes.annotations[0]!.id],
  });
  assert.equal(delOne.ok, true);
  assert.equal(delOne.deletedCount, 1);
  const afterDel = await runPdfWorker<{
    ok: boolean;
    annotations: Array<{ content: string }>;
  }>({ command: 'read_annotations', filePath: pdfPath });
  assert.deepEqual(
    afterDel.annotations.map((a) => a.content),
    ['Sticky 2', 'Sticky 3'],
  );

  // 4) Cross-file snapshot restore is rejected when expectedFilePath differs
  const rotOk = await managePdfPages({
    filePath: pdfPath,
    action: 'rotate',
    pages: [1],
    angle: 90,
  });
  assert.equal(rotOk.ok, true);
  const crossRestore = await restorePdfSnapshot(String(rotOk.snapshotId), {
    backupCurrent: true,
    expectedFilePath: otherPath,
  });
  assert.equal(crossRestore.ok, false);
  assert.match(String(crossRestore.error || ''), /归属不符/);

  // 5) Bilingual output preserves original page 2 + pending placeholder when page 2 translation is missing
  const biOut = path.join(tmpDir, 'bilingual_partial.pdf');
  const biRes = await runPdfWorker<{ ok: boolean; outputPath?: string }>({
    command: 'translate_apply',
    filePath: pdfPath,
    outputPath: biOut,
    mode: 'bilingual',
    pages: [1, 2, 3],
    blocks: [
      { id: 'b1', page: 1, bbox: [35, 65, 160, 95], text: 'PAGE 1', fontSize: 11 },
      { id: 'b2', page: 2, bbox: [35, 65, 160, 95], text: 'PAGE 2', fontSize: 11 },
      { id: 'b3', page: 3, bbox: [35, 65, 160, 95], text: 'PAGE 3', fontSize: 11 },
    ],
    translations: { b1: 'TRANS 1', b3: 'TRANS 3' },
  });
  assert.equal(biRes.ok, true);
  const biTexts = JSON.parse(
    execFileSync(
      pythonExe,
      ['-c', 'import fitz,sys,json; d=fitz.open(sys.argv[1]); print(json.dumps([p.get_text().strip() for p in d]))', biOut],
      { encoding: 'utf8', windowsHide: true },
    ),
  ) as string[];
  assert.equal(biTexts.length, 6);
  assert.ok(biTexts[2]!.includes('PAGE 2'));
  assert.match(biTexts[3]!, /待补译|Translation Pending/);
});

test('Review 9855477 PDF fixes: Issues 01-04, 06-08, 15-17, 23-24 end-to-end verification', async (t) => {
  const probe = await probePdfEngine();
  if (!probe.ok) {
    t.skip(`PyMuPDF not available: ${probe.error}`);
    return;
  }

  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'gemini-pdf-review-9855477-'));
  const pythonExe = process.platform === 'win32' ? 'python' : 'python3';
  const sha256 = (p: string) => crypto.createHash('sha256').update(fs.readFileSync(p)).digest('hex');

  t.after(() => {
    try {
      fs.rmSync(tmpDir, { recursive: true, force: true });
    } catch {
      // ignore cleanup
    }
  });

  const basePdf = path.join(tmpDir, 'base.pdf');
  execFileSync(
    pythonExe,
    [
      '-c',
      `
import fitz
doc = fitz.open()
p1 = doc.new_page(width=595, height=842)
p1.insert_text((50, 80), "landing alpha landing beta landing gamma", fontname="helv", fontsize=12)
p1.insert_text((50, 120), "SecretToken123 should be redacted cleanly.", fontname="helv", fontsize=12)
p1.insert_text((50, 160), "KeepThisText intact forever.", fontname="helv", fontsize=12)
p2 = doc.new_page(width=595, height=842)
p2.insert_text((50, 80), "Second page body content.", fontname="helv", fontsize=12)
p3 = doc.new_page(width=595, height=842)
p3.insert_text((50, 80), "Third page appendix.", fontname="helv", fontsize=12)
doc.set_toc([[1, "Section 1", 1], [2, "Subsection 1.1", 1], [1, "Section 2", 2], [1, "Appendix", 3]])
doc.save(r"${basePdf.replace(/\\/g, '\\\\')}")
doc.close()
`,
    ],
    { windowsHide: true },
  );

  const app = createApp();

  // Issue 01: Blank/empty/mixed annotIds or unauthorized page-only delete must NOT delete page annotations
  {
    const p = path.join(tmpDir, 'issue01.pdf');
    fs.copyFileSync(basePdf, p);
    const addRes = await runPdfWorker<{ ok: boolean; addedIds: string[] }>({
      command: 'add_annotations',
      filePath: p,
      annotations: [
        { kind: 'highlight', page: 1, searchText: 'alpha', comment: 'c1' },
        { kind: 'highlight', page: 1, searchText: 'beta', comment: 'c2' },
      ],
    });
    assert.equal(addRes.ok, true);
    const hashBefore = sha256(p);

    for (const badPayload of [
      { filePath: p, annotIds: ['   '], page: 1 },
      { filePath: p, annotIds: [''], page: 1 },
      { filePath: p, annotIds: [], page: 1 },
      { filePath: p, annotIds: [addRes.addedIds[0], '   '], page: 1 },
      { filePath: p, page: 1 },
    ]) {
      const httpRes = await app.request('/api/pdf/annotations/delete', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(badPayload),
      });
      assert.equal(httpRes.status, 400, `Expected 400 for ${JSON.stringify(badPayload)}`);
      const wRes = await runPdfWorker<{ ok: boolean; deletedCount: number }>({
        command: 'delete_annotations',
        ...badPayload,
      });
      assert.equal(wRes.ok, false, `Worker must reject ${JSON.stringify(badPayload)}`);
    }
    assert.equal(sha256(p), hashBefore);

    // Valid single ID deletes 1
    const del1 = await runPdfWorker<{ ok: boolean; deletedCount: number }>({
      command: 'delete_annotations',
      filePath: p,
      annotIds: [addRes.addedIds[0]],
    });
    assert.equal(del1.ok, true);
    assert.equal(del1.deletedCount, 1);

    // Add back one more, then explicit scope='page' deletes all 2
    await runPdfWorker({
      command: 'add_annotations',
      filePath: p,
      annotations: [{ kind: 'highlight', page: 1, searchText: 'gamma', comment: 'c3' }],
    });
    const delPage = await runPdfWorker<{ ok: boolean; deletedCount: number }>({
      command: 'delete_annotations',
      filePath: p,
      page: 1,
      scope: 'page',
    });
    assert.equal(delPage.ok, true);
    assert.equal(delPage.deletedCount, 2);
  }

  // Issue 02 & Issue 03 & Issue 23 & Issue 24: invalid page/occurrence, missing newText, string "false", unknown op, off-page rect
  {
    const p = path.join(tmpDir, 'issue02_03_23_24.pdf');
    fs.copyFileSync(basePdf, p);
    const hashBefore = sha256(p);

    const badEdits = [
      [{ page: 0, operation: 'delete', searchText: 'landing' }],
      [{ page: 999, operation: 'delete', searchText: 'landing' }],
      [{ page: 1.9, operation: 'delete', searchText: 'landing' }],
      [{ page: 1, operation: 'delete', searchText: 'landing', occurrence: -1 }],
      [{ page: 1, operation: 'delete', searchText: 'landing', occurrence: 3 }],
      [{ page: 1, operation: 'delete', searchText: 'landing', occurrence: 999 }],
      [{ page: 1, operation: 'replace', searchText: 'landing' }],
      [{ page: 1, operation: 'replace', searchText: 'landing', newText: '   ' }],
      [{ page: 1, operation: 'insert', searchText: 'landing' }],
      [{ page: 1, operation: 'remove', searchText: 'landing' }],
      [{ page: 1, operation: 'delete', searchText: 'landing', allOccurrences: 'false' }],
      [{ page: 1, operation: 'delete', rect: [2000, 2000, 2100, 2100] }],
      [{ page: 1, operation: 'delete', rect: [200, 200, 100, 100] }],
      [{ page: 1, operation: 'delete', rect: [40, 600, 120, 640], searchText: 'landing' }],
    ];
    for (const edits of badEdits) {
      const httpRes = await app.request('/api/pdf/edit-body-text', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ filePath: p, edits }),
      });
      assert.equal(httpRes.status, 400, `HTTP must reject ${JSON.stringify(edits)}`);
      const wRes = await runPdfWorker<{ ok: boolean }>({
        command: 'edit_body_text',
        filePath: p,
        edits,
      });
      assert.equal(wRes.ok, false, `Worker must reject ${JSON.stringify(edits)}`);
    }
    assert.equal(sha256(p), hashBefore, 'No invalid edit may mutate file hash');

    // Valid last occurrence (index 2 of 3) replacement succeeds and verifies visibility
    const okReplace = await runPdfWorker<{
      ok: boolean;
      appliedCount: number;
      results: Array<{ visibilityVerified?: boolean }>;
    }>({
      command: 'edit_body_text',
      filePath: p,
      edits: [{ page: 1, operation: 'replace', searchText: 'landing', occurrence: 2, newText: 'TOUCHDOWN' }],
    });
    assert.equal(okReplace.ok, true);
    assert.equal(okReplace.appliedCount, 1);
    assert.equal(okReplace.results[0]?.visibilityVerified, true);
    const afterRead = await runPdfWorker<{ ok: boolean; pages: Array<{ text: string }> }>({
      command: 'read_pages',
      filePath: p,
      startPage: 1,
      endPage: 1,
    });
    assert.ok(afterRead.pages[0]!.text.includes('TOUCHDOWN'));
  }

  // Issue 04: stamp rejects pages=[] and mixed out-of-range [1, 999]; valid [1] only stamps page 1
  {
    const p = path.join(tmpDir, 'issue04.pdf');
    fs.copyFileSync(basePdf, p);
    const hashBefore = sha256(p);

    for (const badPages of [[], [1, 999], [0], [1.5]]) {
      const opRes = await runPdfOp('stamp', {
        filePath: p,
        kind: 'footer',
        text: 'SHOULD_NOT_WRITE',
        pages: badPages,
      });
      assert.equal(opRes.ok, false, `stamp must reject pages=${JSON.stringify(badPages)}`);
    }
    assert.equal(sha256(p), hashBefore);

    const okStamp = await runPdfOp('stamp', {
      filePath: p,
      kind: 'footer',
      text: 'ONLY_PAGE_ONE_MARK',
      pages: [1],
    });
    assert.equal(okStamp.ok, true);
    const r = await runPdfWorker<{ ok: boolean; pages: Array<{ text: string }> }>({
      command: 'read_pages',
      filePath: p,
      startPage: 1,
      endPage: 3,
    });
    assert.ok(r.pages[0]!.text.includes('ONLY_PAGE_ONE_MARK'));
    assert.ok(!r.pages[1]!.text.includes('ONLY_PAGE_ONE_MARK'));
    assert.ok(!r.pages[2]!.text.includes('ONLY_PAGE_ONE_MARK'));
  }

  // Issue 06: same-icon Comment sticky notes on page 1 & page 2 have unique interchangeable IDs; reply hits page 2; "Comment" rejected
  {
    const p = path.join(tmpDir, 'issue06.pdf');
    fs.copyFileSync(basePdf, p);
    execFileSync(
      pythonExe,
      [
        '-c',
        `
import fitz
doc = fitz.open(r"${p.replace(/\\/g, '\\\\')}")
a1 = doc[0].add_text_annot((100, 100), "Note on Page 1", icon="Comment")
a1.update()
a2 = doc[1].add_text_annot((100, 100), "Note on Page 2", icon="Comment")
a2.update()
doc.saveIncr()
doc.close()
`,
      ],
      { windowsHide: true },
    );
    const readA = await runPdfWorker<{ ok: boolean; annotations: Array<{ id: string; xrefId: string; page: number }> }>({
      command: 'read_annotations',
      filePath: p,
    });
    const sumA = await runPdfOp('review', { filePath: p, action: 'summary' });
    assert.equal(readA.ok, true);
    assert.equal(sumA.ok, true);
    const sumRows = sumA.rows as Array<{ id: string; xrefId: string; page: number }>;
    assert.equal(sumRows.length, 2);
    assert.deepEqual(
      sumRows.map((r) => r.id),
      readA.annotations.map((a) => a.id),
      'review summary IDs must match read_annotations IDs identically',
    );
    assert.notEqual(sumRows[0]!.id, sumRows[1]!.id);

    // Ambiguous icon name "Comment" must be rejected
    const ambReply = await runPdfOp('review', {
      filePath: p,
      action: 'reply',
      annotId: 'Comment',
      text: 'Ambiguous reply',
    });
    assert.equal(ambReply.ok, false);
    assert.equal(ambReply.ambiguous, true);

    // Exact second row ID replies on page 2 and links to page 2 parent!
    const rep2 = await runPdfOp('review', {
      filePath: p,
      action: 'reply',
      annotId: sumRows[1]!.id,
      text: 'Reply specifically to page 2',
    });
    assert.equal(rep2.ok, true, JSON.stringify(rep2));
    assert.equal(rep2.page, 2);
    assert.equal(rep2.parentId, sumRows[1]!.id);

    // set_status on second row ID also targets page 2 cleanly
    const st2 = await runPdfOp('review', {
      filePath: p,
      action: 'set_status',
      annotId: sumRows[1]!.xrefId,
      status: 'Accepted',
    });
    assert.equal(st2.ok, true, JSON.stringify(st2));
    assert.equal(st2.page, 2);
    const sumAfter = await runPdfOp('review', { filePath: p, action: 'summary' });
    const rowsAfter = sumAfter.rows as Array<{ id: string; page: number; status: string; isReply: boolean; parentId: string }>;
    const replyRow = rowsAfter.find((r) => r.isReply);
    assert.equal(replyRow?.page, 2);
    assert.equal(replyRow?.parentId, sumRows[1]!.id);
    assert.equal(rowsAfter.find((r) => r.id === sumRows[1]!.id)?.status, 'Accepted');
  }

  // Issue 07: conflicting overlapping replacements abort cleanly; identical repeats dedup idempotently; adjacent succeed
  {
    const p = path.join(tmpDir, 'issue07.pdf');
    fs.copyFileSync(basePdf, p);
    const hashBefore = sha256(p);

    const conflict = await runPdfWorker<{ ok: boolean; conflict?: boolean }>({
      command: 'edit_body_text',
      filePath: p,
      edits: [
        { page: 1, operation: 'replace', searchText: 'landing', occurrence: 0, newText: 'ABC' },
        { page: 1, operation: 'replace', searchText: 'landing', occurrence: 0, newText: 'XYZ' },
      ],
    });
    assert.equal(conflict.ok, false);
    assert.equal(conflict.conflict, true);
    assert.equal(sha256(p), hashBefore);

    // Identical duplicate is deduplicated idempotently; adjacent occurrence 1 also succeeds
    const idemp = await runPdfWorker<{ ok: boolean; appliedCount: number }>({
      command: 'edit_body_text',
      filePath: p,
      edits: [
        { page: 1, operation: 'replace', searchText: 'landing', occurrence: 0, newText: 'FIRST' },
        { page: 1, operation: 'replace', searchText: 'landing', occurrence: 0, newText: 'FIRST' },
        { page: 1, operation: 'replace', searchText: 'landing', occurrence: 1, newText: 'SECOND' },
      ],
    });
    assert.equal(idemp.ok, true);
    assert.equal(idemp.appliedCount, 2);
  }

  // Issue 08: redact rejects out-of-range targets and aborts on zero-match unless allowPartial=true, with output verification
  {
    const p = path.join(tmpDir, 'issue08.pdf');
    const out1 = path.join(tmpDir, 'issue08_out1.pdf');
    const out2 = path.join(tmpDir, 'issue08_out2.pdf');
    fs.copyFileSync(basePdf, p);

    const invRed = await runPdfOp('redact', {
      filePath: p,
      dryRun: false,
      outputPath: out1,
      targets: [
        { page: 1, searchText: 'SecretToken123' },
        { page: 999, searchText: 'SecretToken123' },
      ],
    });
    assert.equal(invRed.ok, false);
    assert.equal((invRed.invalidTargets as unknown[]).length, 1);
    assert.equal(fs.existsSync(out1), false);

    // Valid range + zero-match target aborts by default
    const zeroRed = await runPdfOp('redact', {
      filePath: p,
      dryRun: false,
      outputPath: out1,
      targets: [
        { page: 1, searchText: 'SecretToken123' },
        { page: 1, searchText: 'NonExistentSecret999' },
      ],
    });
    assert.equal(zeroRed.ok, false);
    assert.equal(zeroRed.partialUnmatched, true);
    assert.equal((zeroRed.unmatchedTargets as unknown[]).length, 1);
    assert.equal(fs.existsSync(out1), false);

    // Explicit allowPartial=true executes valid redaction and verifies output
    const partialOk = await runPdfOp('redact', {
      filePath: p,
      dryRun: false,
      allowPartial: true,
      outputPath: out2,
      targets: [
        { page: 1, searchText: 'SecretToken123' },
        { page: 1, searchText: 'NonExistentSecret999' },
      ],
    });
    assert.equal(partialOk.ok, true);
    assert.equal(partialOk.partial, true);
    assert.equal((partialOk.verification as { verified: boolean }).verified, true);
    assert.equal(fs.existsSync(out2), true);
  }

  // Issue 15: deleting replace suggestion by exact xrefId removes paired Caret too
  {
    const p = path.join(tmpDir, 'issue15.pdf');
    fs.copyFileSync(basePdf, p);
    const addRep = await runPdfWorker<{ ok: boolean; addedIds: string[] }>({
      command: 'add_annotations',
      filePath: p,
      annotations: [
        { kind: 'replace', page: 1, searchText: 'alpha', replacementText: 'ALPHA2' },
        { kind: 'note', page: 1, searchText: 'KeepThisText', comment: 'Unrelated note' },
      ],
    });
    assert.equal(addRep.ok, true);
    const before = await runPdfWorker<{ ok: boolean; annotations: Array<{ type: string; xrefId: string; id: string }> }>({
      command: 'read_annotations',
      filePath: p,
    });
    const strike = before.annotations.find((a) => a.type === 'StrikeOut');
    assert.ok(strike);
    const delByXref = await runPdfWorker<{ ok: boolean; deletedCount: number; pairedDeletedIds?: string[] }>({
      command: 'delete_annotations',
      filePath: p,
      annotIds: [strike!.xrefId],
    });
    assert.equal(delByXref.ok, true);
    assert.equal(delByXref.deletedCount, 2);
    assert.equal(delByXref.pairedDeletedIds?.length, 1);

    const after = await runPdfWorker<{ ok: boolean; annotations: Array<{ type: string; content: string }> }>({
      command: 'read_annotations',
      filePath: p,
    });
    assert.equal(after.annotations.length, 1);
    assert.equal(after.annotations[0]!.type, 'Text');
    assert.equal(after.annotations[0]!.content, 'Unrelated note');
  }

  // Issue 16: extract_pages preserves bookmarks (full extraction & subset remapping)
  {
    const fullExt = path.join(tmpDir, 'issue16_full.pdf');
    const resFull = await runPdfWorker<{ ok: boolean; bookmarksPreserved: number; bookmarksDropped: number }>({
      command: 'manage_pages',
      filePath: basePdf,
      action: 'extract_pages',
      pages: [1, 2, 3],
      outputPath: fullExt,
    });
    assert.equal(resFull.ok, true);
    assert.equal(resFull.bookmarksPreserved, 4);
    assert.equal(resFull.bookmarksDropped, 0);
    const outOutline = await runPdfWorker<{ ok: boolean; toc: Array<{ level: number; title: string; page: number }> }>({
      command: 'outline',
      filePath: fullExt,
    });
    assert.equal(outOutline.toc.length, 4);
    assert.deepEqual(
      outOutline.toc.map((t) => [t.level, t.title, t.page]),
      [[1, 'Section 1', 1], [2, 'Subsection 1.1', 1], [1, 'Section 2', 2], [1, 'Appendix', 3]],
    );

    // Subset extraction [2, 3] remaps pages to [1, 2] and drops page-1 bookmarks
    const subExt = path.join(tmpDir, 'issue16_sub.pdf');
    const resSub = await runPdfWorker<{ ok: boolean; bookmarksPreserved: number; bookmarksDropped: number }>({
      command: 'manage_pages',
      filePath: basePdf,
      action: 'extract_pages',
      pages: [2, 3],
      outputPath: subExt,
    });
    assert.equal(resSub.ok, true);
    assert.equal(resSub.bookmarksPreserved, 2);
    assert.equal(resSub.bookmarksDropped, 2);
    const subOutline = await runPdfWorker<{ ok: boolean; toc: Array<{ level: number; title: string; page: number }> }>({
      command: 'outline',
      filePath: subExt,
    });
    assert.deepEqual(
      subOutline.toc.map((t) => [t.level, t.title, t.page]),
      [[1, 'Section 2', 1], [1, 'Appendix', 2]],
    );
  }

  // Issue 17: out-of-bounds read_pages fails cleanly; 301 annotations paginate completely with true total & hasMore
  {
    const oobRead = await runPdfWorker<{ ok: boolean; outOfRange?: boolean }>({
      command: 'read_pages',
      filePath: basePdf,
      startPage: 4,
      endPage: 4,
    });
    assert.equal(oobRead.ok, false);
    assert.equal(oobRead.outOfRange, true);

    const manyNotesPdf = path.join(tmpDir, 'issue17_301.pdf');
    fs.copyFileSync(basePdf, manyNotesPdf);
    execFileSync(
      pythonExe,
      [
        '-c',
        `
import fitz
doc = fitz.open(r"${manyNotesPdf.replace(/\\/g, '\\\\')}")
p1 = doc[0]
for i in range(301):
    a = p1.add_text_annot((20 + (i % 25) * 20, 20 + (i // 25) * 25), f"Note #{i}", icon="Note")
    a.set_name(f"n_{i}")
    a.update()
doc.saveIncr()
doc.close()
`,
      ],
      { windowsHide: true },
    );

    const pg1 = await runPdfWorker<{
      ok: boolean;
      total: number;
      returned: number;
      truncated: boolean;
      hasMore: boolean;
      nextOffset: number | null;
      annotations: Array<{ id: string }>;
    }>({ command: 'read_annotations', filePath: manyNotesPdf, offset: 0, limit: 300 });
    assert.equal(pg1.ok, true);
    assert.equal(pg1.total, 301);
    assert.equal(pg1.returned, 300);
    assert.equal(pg1.truncated, true);
    assert.equal(pg1.hasMore, true);
    assert.equal(pg1.nextOffset, 300);

    const pg2 = await runPdfWorker<{
      ok: boolean;
      total: number;
      returned: number;
      hasMore: boolean;
      nextOffset: number | null;
      annotations: Array<{ id: string }>;
    }>({ command: 'read_annotations', filePath: manyNotesPdf, offset: 300, limit: 300 });
    assert.equal(pg2.ok, true);
    assert.equal(pg2.total, 301);
    assert.equal(pg2.returned, 1);
    assert.equal(pg2.hasMore, false);
    assert.equal(pg2.nextOffset, null);

    const allIds = new Set([...pg1.annotations.map((a) => a.id), ...pg2.annotations.map((a) => a.id)]);
    assert.equal(allIds.size, 301);
  }
});

test('/api/pdf/context-hint pushes pdf_context_changed SSE only to PDF clients', async () => {
  const app = createApp();

  const pdfAbort = new AbortController();
  const pdfRes = await app.request('/api/bubble/events?host=pdf&clientId=pdf_hint_client', {
    signal: pdfAbort.signal,
  });
  assert.equal(pdfRes.status, 200);
  const pdfReader = pdfRes.body!.getReader();
  const decoder = new TextDecoder();
  await pdfReader.read(); // drain ready

  const wordAbort = new AbortController();
  const wordRes = await app.request('/api/bubble/events?host=word&clientId=word_hint_client', {
    signal: wordAbort.signal,
  });
  assert.equal(wordRes.status, 200);
  const wordReader = wordRes.body!.getReader();
  await wordReader.read(); // drain ready

  const hintRes = await app.request('/api/pdf/context-hint', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      reason: 'acrobat_doc_changed',
      windowTitle: 'NewPaper.pdf - Adobe Acrobat Pro',
    }),
  });
  assert.equal(hintRes.status, 200);
  const hintJson = (await hintRes.json()) as { ok: boolean; deliveredCount: number };
  assert.equal(hintJson.ok, true);
  assert.equal(hintJson.deliveredCount, 1);

  let pdfChunk = '';
  const deadline = Date.now() + 2000;
  while (Date.now() < deadline && !pdfChunk.includes('NewPaper.pdf')) {
    const res = await pdfReader.read();
    if (res.done) break;
    pdfChunk += decoder.decode(res.value, { stream: true });
  }
  await pdfReader.cancel().catch(() => {});
  await wordReader.cancel().catch(() => {});
  pdfAbort.abort();
  wordAbort.abort();

  assert.ok(pdfChunk.includes('event: pdf_context_changed'));
  assert.ok(pdfChunk.includes('acrobat_doc_changed'));
  assert.ok(pdfChunk.includes('NewPaper.pdf'));
});

test('withAcrobatReloadLock exposes active in-flight reload via getMostRecentPendingReopen during mutateFn', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'gemini-reload-inflight-'));
  const dummyPdf = path.join(tmpDir, 'reloading.pdf');
  fs.writeFileSync(dummyPdf, '%PDF-1.4\n%%EOF\n', 'utf8');

  let seenDuringMutate: string | null = null;
  __setAcrobatReloadHooksForTests({
    saveAndClose: async (fp) => ({
      ok: true,
      wasOpen: true,
      savedPage: 2,
      filePath: fp,
    }),
    reopen: async () => ({ ok: true, page: 3 }),
  });

  try {
    await withAcrobatReloadLock(
      dummyPdf,
      async () => {
        const pending = getMostRecentPendingReopen();
        seenDuringMutate = pending?.filePath ?? null;
        return { ok: true };
      },
      { immediateReopen: true },
    );
    assert.equal(seenDuringMutate, dummyPdf);
    assert.equal(getMostRecentPendingReopen(), null);
  } finally {
    __setAcrobatReloadHooksForTests(null);
    await flushPendingReopens().catch(() => {});
    try {
      fs.rmSync(tmpDir, { recursive: true, force: true });
    } catch {
      // ignore
    }
  }
});

test('P0-03, P0-04, P1-01..P1-06: CJK redaction, translate short PDF, encrypted non-inplace redact, rotated 90/180/270 PDF, TOC remap, /NM ID, extract_selection filePath & compare version lock', async (t) => {
  const probe = await probePdfEngine();
  if (!probe.ok) {
    t.skip('PyMuPDF not available');
    return;
  }
  const pythonExe = process.platform === 'win32' ? 'python' : 'python3';
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'gemini-p0p1-pdf-'));
  t.after(() => {
    try {
      fs.rmSync(tmpDir, { recursive: true, force: true });
    } catch {
      // ignore
    }
  });

  // 1) P0-03: Repeated CJK redaction on single line removes every occurrence cleanly
  const cjkPdf = path.join(tmpDir, 'cjk_redact.pdf');
  execFileSync(
    pythonExe,
    [
      '-c',
      `
import fitz, sys
doc = fitz.open()
p = doc.new_page(width=595, height=842)
p.insert_text((72, 100), '1.(i)条款内容：机密人名完成，且不超过机密人名交付。', fontname='china-s', fontsize=12)
doc.save(sys.argv[1])
doc.close()
`,
      cjkPdf,
    ],
    { windowsHide: true },
  );
  const cjkRed = await runPdfOp('redact', {
    filePath: cjkPdf,
    dryRun: false,
    inPlace: false,
    targets: [{ page: 1, searchText: '机密人名' }],
  });
  assert.equal(cjkRed.ok, true, String(cjkRed.error || ''));
  assert.equal((cjkRed.verification as { verified: boolean }).verified, true);
  const cjkAfter = await runPdfWorker<{ ok: boolean; pages: Array<{ text: string }> }>({
    command: 'read_pages',
    filePath: String(cjkRed.outputPath),
    startPage: 1,
    endPage: 1,
  });
  assert.ok(!cjkAfter.pages[0]!.text.includes('机密人名'));
  assert.ok(cjkAfter.pages[0]!.text.includes('条款内容'));
  assert.ok(cjkAfter.pages[0]!.text.includes('交付'));

  // 2) P0-04: translate_extract clamps omitted endPage on 2-page PDF and rejects explicit out-of-range endPage
  const shortPdf = path.join(tmpDir, 'short2.pdf');
  execFileSync(
    pythonExe,
    [
      '-c',
      `
import fitz, sys
doc = fitz.open()
doc.new_page().insert_text((72, 80), 'Hello page one content.', fontsize=12)
doc.new_page().insert_text((72, 80), 'Hello page two content.', fontsize=12)
doc.save(sys.argv[1])
doc.close()
`,
      shortPdf,
    ],
    { windowsHide: true },
  );
  const trOk = await runPdfWorker<{ ok: boolean; pages: number[] }>({
    command: 'translate_extract',
    filePath: shortPdf,
    startPage: 1,
    defaultPageWindow: 5,
  });
  assert.equal(trOk.ok, true);
  assert.deepEqual(trOk.pages, [1, 2]);
  const trBad = await runPdfWorker<{ ok: boolean; error?: string }>({
    command: 'translate_extract',
    filePath: shortPdf,
    startPage: 1,
    endPage: 5,
  });
  assert.equal(trBad.ok, false);

  // 3) P1-01: Encrypted PDF non-in-place redaction verifies output & caches password for outputPath
  const encPdf = path.join(tmpDir, 'enc_secret.pdf');
  execFileSync(
    pythonExe,
    [
      '-c',
      `
import fitz, sys
doc = fitz.open()
doc.new_page().insert_text((72, 100), 'Keep this. SecretPhone 13912345678 end.', fontsize=12)
doc.save(sys.argv[1], encryption=fitz.PDF_ENCRYPT_AES_256, user_pw='pass123', owner_pw='owner123')
doc.close()
`,
      encPdf,
    ],
    { windowsHide: true },
  );
  const { unlockPdf } = await import('./system/pdfEngine.js');
  const unlocked = await unlockPdf(encPdf, 'pass123');
  assert.equal(unlocked.ok, true);
  assert.equal(unlocked.valid, true);
  const encRed = await runPdfOp('redact', {
    filePath: encPdf,
    dryRun: false,
    inPlace: false,
    targets: [{ preset: 'phone_cn' }],
  });
  assert.equal(encRed.ok, true, String(encRed.error || ''));
  assert.equal((encRed.verification as { verified: boolean }).verified, true);
  const encRedOut = String(encRed.outputPath);
  const readEncRed = await runPdfWorker<{ ok: boolean; pages: Array<{ text: string }> }>({
    command: 'read_pages',
    filePath: encRedOut,
    startPage: 1,
    endPage: 1,
  });
  assert.equal(readEncRed.ok, true, 'outputPath password should be auto-cached');
  assert.ok(!readEncRed.pages[0]!.text.includes('13912345678'));

  // 4) P1-02 & P1-05: Rotated 90° PDF annotation (/NM check), edit_body_text, and crop
  const rotPdf = path.join(tmpDir, 'rot90.pdf');
  execFileSync(
    pythonExe,
    [
      '-c',
      `
import fitz, sys
doc = fitz.open()
p = doc.new_page(width=595, height=842)
p.insert_text((100, 700), 'RotatedBottomWord Alpha', fontsize=14)
p.set_rotation(90)
doc.save(sys.argv[1])
doc.close()
`,
      rotPdf,
    ],
    { windowsHide: true },
  );
  const rotAdd = await runPdfWorker<{ ok: boolean; addedIds: string[] }>({
    command: 'add_annotations',
    filePath: rotPdf,
    annotations: [{ kind: 'highlight', page: 1, searchText: 'RotatedBottomWord', comment: 'rot-check' }],
  });
  assert.equal(rotAdd.ok, true);
  // Verify /NM (PDF unique ID) is actually set on the annotation xref
  const nmCheck = execFileSync(
    pythonExe,
    [
      '-c',
      `
import fitz, sys
doc = fitz.open(sys.argv[1])
ann = next(doc[0].annots())
print(ann.info.get('id') or '')
doc.close()
`,
      rotPdf,
    ],
    { encoding: 'utf8', windowsHide: true },
  ).trim();
  assert.ok(nmCheck.startsWith('gemini_'), `expected /NM starting with gemini_, got: ${nmCheck}`);

  const rotEdit = await runPdfWorker<{ ok: boolean; appliedCount: number }>({
    command: 'edit_body_text',
    filePath: rotPdf,
    edits: [{ page: 1, operation: 'replace', searchText: 'Alpha', newText: 'Beta' }],
  });
  assert.equal(rotEdit.ok, true);
  assert.equal(rotEdit.appliedCount, 1);

  const rotCrop = await managePdfPages({
    filePath: rotPdf,
    action: 'crop',
    pages: [1],
    margins: { top: 20, right: 10, bottom: 30, left: 15 },
  });
  assert.equal(rotCrop.ok, true);

  // 5) P1-04: TOC remap on delete_pages & reorder without mis-reparenting children of deleted parent
  const tocPdf = path.join(tmpDir, 'toc_test.pdf');
  execFileSync(
    pythonExe,
    [
      '-c',
      `
import fitz, sys
doc = fitz.open()
for i in range(1, 5):
    doc.new_page().insert_text((72, 80), f'Page {i}', fontsize=12)
doc.set_toc([
    [1, 'Ch1', 1],
    [1, 'Ch2_DeletedParent', 2],
    [2, 'Sec2_1_KeptChild', 3],
    [1, 'Ch3', 4],
])
doc.save(sys.argv[1])
doc.close()
`,
      tocPdf,
    ],
    { windowsHide: true },
  );
  const delRes = await managePdfPages({ filePath: tocPdf, action: 'delete_pages', pages: [2] });
  assert.equal(delRes.ok, true);
  const tocAfter = JSON.parse(
    execFileSync(
      pythonExe,
      ['-c', 'import fitz, json, sys; d=fitz.open(sys.argv[1]); print(json.dumps(d.get_toc())); d.close()', tocPdf],
      { encoding: 'utf8', windowsHide: true },
    ).trim(),
  ) as Array<[number, string, number]>;
  assert.deepEqual(tocAfter, [
    [1, 'Ch1', 1],
    [1, 'Sec2_1_KeptChild', 2],
    [1, 'Ch3', 3],
  ]);

  // 6) P1-06: extract_selection returns filePath & compare(annotate=true) enforces expectedDocVersion
  const { extractPdfSelection } = await import('./system/pdfEngine.js');
  const selRes = await extractPdfSelection({
    filePath: shortPdf,
    page: 1,
    x0: 65,
    y0: 70,
    x1: 200,
    y1: 90,
  });
  assert.equal(selRes.ok, true);
  assert.equal(selRes.filePath, path.resolve(shortPdf));

  const cmpVersionBad = await runPdfOp(
    'compare',
    { filePath: shortPdf, otherFilePath: cjkPdf, annotate: true },
    { expectedDocVersion: '999999:123456' },
  );
  assert.equal(cmpVersionBad.ok, false);
  assert.equal(cmpVersionBad.versionMismatch, true);

  // 7) P2-01 & P2-02: strict page bounds on search/extract_tables/compare/read_links, booktabs filled-rect rules,
  // review(summary, page) filter, and encryption preserved on extract_pages
  const oobSearch = await runPdfWorker<{ ok: boolean; error?: string }>({
    command: 'search',
    filePath: shortPdf,
    query: 'Hello',
    startPage: 999,
  });
  assert.equal(oobSearch.ok, false);

  const oobTables = await runPdfWorker<{ ok: boolean; error?: string }>({
    command: 'extract_tables',
    filePath: shortPdf,
    startPage: 999,
  });
  assert.equal(oobTables.ok, false);

  const oobCompare = await runPdfOp('compare', {
    filePath: shortPdf,
    otherFilePath: shortPdf,
    startPage: 999,
  });
  assert.equal(oobCompare.ok, false);

  const oobLinks = await runPdfOp('structure', {
    filePath: shortPdf,
    action: 'read_links',
    startPage: 999,
  });
  assert.equal(oobLinks.ok, false);

  // Filled-rect booktabs table extraction
  const btPdf = path.join(tmpDir, 'booktabs_rect.pdf');
  execFileSync(
    pythonExe,
    [
      '-c',
      `
import fitz, sys
doc = fitz.open()
p = doc.new_page(width=595, height=842)
# Draw 3 thin filled rectangles (common in Elsevier/IEEE PDFs)
p.draw_rect(fitz.Rect(70, 100, 500, 101.2), fill=(0, 0, 0), color=None)
p.insert_text((80, 114), 'Method', fontsize=10)
p.insert_text((240, 114), 'Accuracy', fontsize=10)
p.insert_text((390, 114), 'Latency', fontsize=10)
p.draw_rect(fitz.Rect(70, 120, 500, 120.8), fill=(0, 0, 0), color=None)
p.insert_text((80, 136), 'Baseline', fontsize=10)
p.insert_text((240, 136), '88.5%', fontsize=10)
p.insert_text((390, 136), '12ms', fontsize=10)
p.insert_text((80, 152), 'Proposed', fontsize=10)
p.insert_text((240, 152), '95.2%', fontsize=10)
p.insert_text((390, 152), '9ms', fontsize=10)
p.draw_rect(fitz.Rect(70, 160, 500, 161.2), fill=(0, 0, 0), color=None)
doc.save(sys.argv[1])
doc.close()
`,
      btPdf,
    ],
    { windowsHide: true },
  );
  const btRes = await runPdfWorker<{
    ok: boolean;
    tableCount: number;
    tables: Array<{ rowCount: number; colCount: number; rows: string[][] }>;
  }>({
    command: 'extract_tables',
    filePath: btPdf,
    startPage: 1,
    endPage: 1,
  });
  assert.equal(btRes.ok, true);
  assert.equal(btRes.tableCount, 1);
  assert.equal(btRes.tables[0]!.colCount, 3);
  assert.equal(btRes.tables[0]!.rowCount, 3);
  assert.deepEqual(btRes.tables[0]!.rows[0], ['Method', 'Accuracy', 'Latency']);

  // review(summary) honors page filter
  const revPdf = path.join(tmpDir, 'review_page_filter.pdf');
  fs.copyFileSync(shortPdf, revPdf);
  await runPdfWorker({
    command: 'add_annotations',
    filePath: revPdf,
    annotations: [
      { kind: 'note', page: 1, rect: [72, 72, 92, 92], comment: 'P1 note' },
      { kind: 'note', page: 2, rect: [72, 72, 92, 92], comment: 'P2 note' },
    ],
  });
  const revPage2 = await runPdfOp('review', { filePath: revPdf, action: 'summary', page: 2 });
  assert.equal(revPage2.ok, true);
  assert.equal(revPage2.total, 1);
  assert.equal((revPage2.rows as Array<{ page: number }>)[0]?.page, 2);

  // extract_pages preserves encryption when source PDF is encrypted
  const encExtractOut = path.join(tmpDir, 'enc_extracted.pdf');
  const encExtRes = await managePdfPages({
    filePath: encPdf,
    action: 'extract_pages',
    pages: [1],
    outputPath: encExtractOut,
  });
  assert.equal(encExtRes.ok, true, String(encExtRes.error || ''));
  const encCheck = execFileSync(
    pythonExe,
    ['-c', 'import fitz, sys; d=fitz.open(sys.argv[1]); print(bool(d.needs_pass), bool(d.authenticate("pass123"))); d.close()', encExtractOut],
    { encoding: 'utf8', windowsHide: true },
  ).trim();
  assert.equal(encCheck, 'True True', 'extract_pages on encrypted PDF must preserve encryption and password');
});
