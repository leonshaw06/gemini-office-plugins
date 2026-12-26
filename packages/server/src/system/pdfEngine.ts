import { execFile } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { loadConfig } from '../config/store.js';
import { getActiveAcrobatDoc, withAcrobatReloadLock } from './acrobatCom.js';
import { createPdfBackupSnapshot, restorePdfBackupFile } from './pdfBackupStore.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const WORKER_SCRIPT_PATH = path.resolve(__dirname, '..', '..', 'scripts', 'pdf_worker.py');

const MAX_STDIO_BUFFER_BYTES = 24 * 1024 * 1024;
const DEFAULT_TIMEOUT_MS = 35_000;

export interface PdfEngineProbeResult {
  ok: boolean;
  pymupdfVersion?: string;
  pythonVersion?: string;
  hasPillow?: boolean;
  availableFonts?: string[];
  error?: string;
}

export interface PdfAnnotationInput {
  kind: 'highlight' | 'underline' | 'squiggly' | 'strikeout' | 'note' | 'replace' | 'freetext';
  page: number;
  searchText?: string;
  comment?: string;
  replacementText?: string;
  color?: string;
  author?: string;
  subject?: string;
  occurrence?: number;
  rect?: [number, number, number, number];
  fontSize?: number;
}

export interface PdfBodyTextEditInput {
  page: number;
  operation?: 'replace' | 'delete' | 'insert';
  searchText?: string;
  newText?: string;
  occurrence?: number;
  allOccurrences?: boolean;
  rect?: [number, number, number, number];
  position?: 'above' | 'below' | 'right';
  mode?: 'auto' | 'inline' | 'block';
  fontSize?: number;
  color?: string;
  fontFamily?: string;
  align?: 'left' | 'center' | 'right' | 'justify';
  allowShrinkToFit?: boolean;
}

function resolvePythonExe(): string {
  try {
    const cfg = loadConfig();
    if (cfg.pythonPath && cfg.pythonPath.trim()) {
      return cfg.pythonPath.trim();
    }
  } catch {
    // ignore config read error during early init/tests
  }
  return process.platform === 'win32' ? 'python' : 'python3';
}

export function validatePdfFilePath(rawPath: string, mustExist = true): string {
  const trimmed = String(rawPath || '').trim();
  if (!trimmed || trimmed.includes('\0')) {
    throw new Error('无效的 PDF 文件路径');
  }
  const resolved = path.resolve(trimmed);
  if (path.extname(resolved).toLowerCase() !== '.pdf') {
    throw new Error('仅支持 .pdf 格式文件');
  }
  if (mustExist && !fs.existsSync(resolved)) {
    throw new Error(`找不到 PDF 文件：${resolved}`);
  }
  return resolved;
}

export async function resolveActiveOrExplicitPdfPath(explicitPath?: string): Promise<{
  ok: true;
  filePath: string;
} | { ok: false; error: string }> {
  if (explicitPath && explicitPath.trim()) {
    try {
      return { ok: true, filePath: validatePdfFilePath(explicitPath, true) };
    } catch (err) {
      return { ok: false, error: err instanceof Error ? err.message : String(err) };
    }
  }

  const active = await getActiveAcrobatDoc();
  if (!active.ok) {
    return { ok: false, error: active.error || '检测 Adobe Acrobat 当前文档失败' };
  }
  if (!active.acrobatRunning) {
    return { ok: false, error: 'Adobe Acrobat 当前未运行，请先打开一个 PDF 文档' };
  }
  if (!active.hasActiveDoc) {
    return { ok: false, error: 'Adobe Acrobat 中没有打开的 PDF 文档' };
  }
  if (!active.filePath) {
    return {
      ok: false,
      error: `无法解析当前文档「${active.fileName || active.title || '未命名'}」的磁盘绝对路径，请确保该文件已保存到本机磁盘。`,
    };
  }
  try {
    return { ok: true, filePath: validatePdfFilePath(active.filePath, true) };
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) };
  }
}

export function runPdfWorker<T extends object>(
  payload: Record<string, unknown>,
  timeoutMs = DEFAULT_TIMEOUT_MS,
): Promise<T> {
  if (!fs.existsSync(WORKER_SCRIPT_PATH)) {
    return Promise.resolve({
      ok: false,
      error: `找不到 PDF 引擎脚本：${WORKER_SCRIPT_PATH}`,
    } as unknown as T);
  }
  const pythonExe = resolvePythonExe();
  return new Promise((resolve) => {
    const child = execFile(
      pythonExe,
      [WORKER_SCRIPT_PATH],
      {
        encoding: 'utf8',
        windowsHide: true,
        timeout: timeoutMs,
        maxBuffer: MAX_STDIO_BUFFER_BYTES,
        env: {
          ...process.env,
          PYTHONIOENCODING: 'utf-8',
          PYTHONUTF8: '1',
        },
      },
      (err, stdout, stderr) => {
        const trimmed = (stdout || '').trim();
        if (trimmed) {
          const lines = trimmed.split(/\r?\n/);
          const last = lines[lines.length - 1]!.trim();
          if (last.startsWith('{') && last.endsWith('}')) {
            try {
              resolve(JSON.parse(last) as T);
              return;
            } catch {
              // fall through
            }
          }
        }
        if (err) {
          resolve({
            ok: false,
            error: (stderr || trimmed || err.message || 'PyMuPDF Worker 执行失败').trim(),
          } as unknown as T);
          return;
        }
        resolve({
          ok: false,
          error: 'PDF Worker 未返回有效的 JSON 结果',
        } as unknown as T);
      },
    );

    if (child.stdin) {
      child.stdin.on('error', () => {
        // ignore broken pipe if python exited early
      });
      child.stdin.end(JSON.stringify(payload), 'utf8');
    }
  });
}

export async function probePdfEngine(): Promise<PdfEngineProbeResult> {
  return runPdfWorker<PdfEngineProbeResult>({ command: 'probe' }, 10_000);
}

export async function getPdfOutline(explicitPath?: string): Promise<Record<string, unknown>> {
  const resolved = await resolveActiveOrExplicitPdfPath(explicitPath);
  if (!resolved.ok) return { ok: false, error: resolved.error };
  return runPdfWorker({ command: 'outline', filePath: resolved.filePath });
}

export async function readPdfPages(req: {
  filePath?: string;
  startPage?: number;
  endPage?: number;
  includeBlocks?: boolean;
}): Promise<Record<string, unknown>> {
  const resolved = await resolveActiveOrExplicitPdfPath(req.filePath);
  if (!resolved.ok) return { ok: false, error: resolved.error };
  return runPdfWorker({
    command: 'read_pages',
    filePath: resolved.filePath,
    startPage: req.startPage ?? 1,
    endPage: req.endPage,
    includeBlocks: Boolean(req.includeBlocks),
  });
}

export async function searchPdfText(req: {
  filePath?: string;
  query: string;
  startPage?: number;
  endPage?: number;
  maxMatches?: number;
}): Promise<Record<string, unknown>> {
  const resolved = await resolveActiveOrExplicitPdfPath(req.filePath);
  if (!resolved.ok) return { ok: false, error: resolved.error };
  return runPdfWorker({
    command: 'search',
    filePath: resolved.filePath,
    query: req.query,
    startPage: req.startPage,
    endPage: req.endPage,
    maxMatches: req.maxMatches ?? 30,
  });
}

export async function readPdfAnnotations(req: {
  filePath?: string;
  startPage?: number;
  endPage?: number;
  author?: string;
}): Promise<Record<string, unknown>> {
  const resolved = await resolveActiveOrExplicitPdfPath(req.filePath);
  if (!resolved.ok) return { ok: false, error: resolved.error };
  return runPdfWorker({
    command: 'read_annotations',
    filePath: resolved.filePath,
    startPage: req.startPage,
    endPage: req.endPage,
    author: req.author,
  });
}

export async function addPdfAnnotations(req: {
  filePath?: string;
  annotations: PdfAnnotationInput[];
  author?: string;
}): Promise<Record<string, unknown>> {
  const resolved = await resolveActiveOrExplicitPdfPath(req.filePath);
  if (!resolved.ok) return { ok: false, error: resolved.error };

  const snap = createPdfBackupSnapshot(
    resolved.filePath,
    `添加 ${req.annotations.length} 条 PDF 批注前备份`,
  );
  const res = await withAcrobatReloadLock(resolved.filePath, () =>
    runPdfWorker({
      command: 'add_annotations',
      filePath: resolved.filePath,
      annotations: req.annotations,
      author: req.author || 'Gemini Office',
    }),
  );
  return { ...res, snapshotId: snap.snapshotId, filePath: resolved.filePath };
}

export async function deletePdfAnnotations(req: {
  filePath?: string;
  annotIds?: string[];
  page?: number;
  author?: string;
}): Promise<Record<string, unknown>> {
  const resolved = await resolveActiveOrExplicitPdfPath(req.filePath);
  if (!resolved.ok) return { ok: false, error: resolved.error };

  const snap = createPdfBackupSnapshot(resolved.filePath, '删除 PDF 批注前备份');
  const res = await withAcrobatReloadLock(resolved.filePath, () =>
    runPdfWorker({
      command: 'delete_annotations',
      filePath: resolved.filePath,
      annotIds: req.annotIds,
      page: req.page,
      author: req.author,
    }),
  );
  return { ...res, snapshotId: snap.snapshotId, filePath: resolved.filePath };
}

export async function editPdfBodyText(req: {
  filePath?: string;
  edits: PdfBodyTextEditInput[];
}): Promise<Record<string, unknown>> {
  const resolved = await resolveActiveOrExplicitPdfPath(req.filePath);
  if (!resolved.ok) return { ok: false, error: resolved.error };

  const snap = createPdfBackupSnapshot(
    resolved.filePath,
    `直接修改 ${req.edits.length} 处 PDF 正文前备份`,
  );
  const res = await withAcrobatReloadLock(resolved.filePath, () =>
    runPdfWorker(
      {
        command: 'edit_body_text',
        filePath: resolved.filePath,
        edits: req.edits,
      },
      45_000,
    ),
  );
  return { ...res, snapshotId: snap.snapshotId, filePath: resolved.filePath };
}

export async function renderPdfPage(req: {
  filePath?: string;
  page?: number;
  dpi?: number;
  rect?: [number, number, number, number];
  cropNormalized?: { x: number; y: number; w: number; h: number };
}): Promise<Record<string, unknown>> {
  const resolved = await resolveActiveOrExplicitPdfPath(req.filePath);
  if (!resolved.ok) return { ok: false, error: resolved.error };
  return runPdfWorker({
    command: 'render_page',
    filePath: resolved.filePath,
    page: req.page ?? 1,
    dpi: req.dpi ?? 150,
    rect: req.rect,
    cropNormalized: req.cropNormalized,
  });
}

export async function extractPdfTables(req: {
  filePath?: string;
  startPage?: number;
  endPage?: number;
}): Promise<Record<string, unknown>> {
  const resolved = await resolveActiveOrExplicitPdfPath(req.filePath);
  if (!resolved.ok) return { ok: false, error: resolved.error };
  return runPdfWorker(
    {
      command: 'extract_tables',
      filePath: resolved.filePath,
      startPage: req.startPage ?? 1,
      endPage: req.endPage ?? req.startPage ?? 1,
    },
    45_000,
  );
}

export async function insertPdfImage(req: {
  filePath?: string;
  page?: number;
  newPage?: boolean;
  imageBase64: string;
  mimeType?: string;
  rect?: [number, number, number, number];
}): Promise<Record<string, unknown>> {
  const resolved = await resolveActiveOrExplicitPdfPath(req.filePath);
  if (!resolved.ok) return { ok: false, error: resolved.error };

  const snap = createPdfBackupSnapshot(resolved.filePath, '插入图片到 PDF 前备份');
  const res = await withAcrobatReloadLock(resolved.filePath, () =>
    runPdfWorker({
      command: 'insert_image',
      filePath: resolved.filePath,
      page: req.page ?? 1,
      newPage: Boolean(req.newPage),
      imageBase64: req.imageBase64,
      mimeType: req.mimeType || 'image/png',
      rect: req.rect,
    }),
  );
  return { ...res, snapshotId: snap.snapshotId, filePath: resolved.filePath };
}

export async function managePdfPages(req: {
  filePath?: string;
  action: 'rotate' | 'delete_pages' | 'extract_pages' | 'save_copy';
  pages?: number[];
  angle?: number;
  outputPath?: string;
}): Promise<Record<string, unknown>> {
  const resolved = await resolveActiveOrExplicitPdfPath(req.filePath);
  if (!resolved.ok) return { ok: false, error: resolved.error };

  const validatedOutput = req.outputPath?.trim()
    ? validatePdfFilePath(req.outputPath.trim(), false)
    : undefined;

  if (req.action === 'extract_pages' || req.action === 'save_copy') {
    const res = await runPdfWorker({
      command: 'manage_pages',
      filePath: resolved.filePath,
      action: req.action,
      pages: req.pages,
      angle: req.angle,
      outputPath: validatedOutput,
    });
    return { ...res, filePath: resolved.filePath };
  }

  const snap = createPdfBackupSnapshot(
    resolved.filePath,
    `PDF 页面操作 (${req.action}) 前备份`,
  );
  const res = await withAcrobatReloadLock(resolved.filePath, () =>
    runPdfWorker({
      command: 'manage_pages',
      filePath: resolved.filePath,
      action: req.action,
      pages: req.pages,
      angle: req.angle,
      outputPath: validatedOutput,
    }),
  );
  return { ...res, snapshotId: snap.snapshotId, filePath: resolved.filePath };
}

export async function restorePdfSnapshot(snapshotId: string): Promise<{
  ok: boolean;
  filePath?: string;
  description?: string;
  reloaded?: boolean;
  reopenedPage?: number;
  error?: string;
}> {
  const { getPdfBackupSnapshot } = await import('./pdfBackupStore.js');
  const snap = getPdfBackupSnapshot(snapshotId);
  if (!snap) {
    return { ok: false, error: `未找到快照或快照已过期：${snapshotId}` };
  }
  return withAcrobatReloadLock(snap.filePath, () => restorePdfBackupFile(snapshotId));
}
