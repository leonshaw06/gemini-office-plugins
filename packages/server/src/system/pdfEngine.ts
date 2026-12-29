import { execFile, spawn, type ChildProcessWithoutNullStreams } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { loadConfig } from '../config/store.js';
import {
  applyAnnotationsLiveInAcrobat,
  ensureAcrobatDocSaved,
  flushPendingReopens,
  getActiveAcrobatDoc,
  getMostRecentPendingReopen,
  getMostRecentPendingReopenPath,
  navigateAcrobatPage,
  removeAnnotationsLiveInAcrobat,
  withAcrobatFileMutex,
  withAcrobatReloadLock,
  withAcrobatReloadUnlocked,
  type AcrobatActiveDocResult,
  type AcrobatAnnotSpec,
  type AcrobatNavigateResult,
} from './acrobatCom.js';
import {
  createPdfBackupSnapshot,
  deletePdfBackupSnapshot,
  restorePdfBackupFile,
} from './pdfBackupStore.js';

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
  anchorRect?: [number, number, number, number];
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
  anchorRect?: [number, number, number, number];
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

const pdfPasswordCache = new Map<string, string>();
let pinnedPdfPath: string | null = null;

function normalizePdfCacheKey(filePath: string): string {
  const resolved = path.resolve(String(filePath || '').trim());
  return process.platform === 'win32' ? resolved.toLowerCase() : resolved;
}

function attachCachedPasswords(payload: Record<string, unknown>): Record<string, unknown> {
  if (pdfPasswordCache.size === 0) return payload;
  const attached: Record<string, string> = {};
  const existing = payload.passwords;
  if (existing && typeof existing === 'object') {
    for (const [k, v] of Object.entries(existing as Record<string, unknown>)) {
      if (typeof v === 'string') attached[k] = v;
    }
  }
  for (const field of ['filePath', 'otherFilePath', 'sourcePath'] as const) {
    const raw = payload[field];
    if (typeof raw !== 'string' || !raw.trim()) continue;
    const key = normalizePdfCacheKey(raw);
    const cached = pdfPasswordCache.get(key);
    if (cached !== undefined) {
      attached[path.resolve(raw.trim())] = cached;
    }
  }
  if (Object.keys(attached).length === 0) return payload;
  return { ...payload, passwords: attached };
}

export function setPinnedPdf(rawPath: string | null): {
  ok: true;
  filePath: string | null;
} | {
  ok: false;
  error: string;
} {
  if (rawPath === null || rawPath === undefined || !String(rawPath).trim()) {
    pinnedPdfPath = null;
    return { ok: true, filePath: null };
  }
  try {
    const validated = validatePdfFilePath(rawPath, true);
    pinnedPdfPath = validated;
    return { ok: true, filePath: validated };
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) };
  }
}

export function getPinnedPdf(): string | null {
  if (pinnedPdfPath && !fs.existsSync(pinnedPdfPath)) {
    pinnedPdfPath = null;
  }
  return pinnedPdfPath;
}

export function getPdfFileVersion(filePath: string): string | undefined {
  try {
    const stat = fs.statSync(filePath);
    return `${stat.size}:${Math.floor(stat.mtimeMs)}`;
  } catch {
    return undefined;
  }
}

export function checkExpectedPdfVersion(
  filePath: string,
  expectedDocVersion?: string,
): { ok: true } | { ok: false; error: string } {
  if (!expectedDocVersion || !expectedDocVersion.trim()) {
    return { ok: true };
  }
  const current = getPdfFileVersion(filePath);
  if (current && current !== expectedDocVersion.trim()) {
    return {
      ok: false,
      error: `目标 PDF 文件在加锁写入前内容版本已变化（期望 ${expectedDocVersion}，当前 ${current}），已中止写入以防覆盖最新修改。`,
    };
  }
  return { ok: true };
}

export async function getActivePdfDocWithPin(): Promise<
  AcrobatActiveDocResult & {
    pinned?: boolean;
    needsPassword?: boolean;
    reopening?: boolean;
    docVersion?: string;
  }
> {
  const pinned = getPinnedPdf();
  if (pinned) {
    const countRes = await runPdfWorker<{
      ok: boolean;
      pageCount?: number;
      needsPassword?: boolean;
    }>({ command: 'page_count', filePath: pinned }, 10_000);
    const fileName = path.basename(pinned);
    return {
      ok: true,
      acrobatRunning: false,
      hasActiveDoc: true,
      pinned: true,
      filePath: pinned,
      fileName,
      title: fileName,
      currentPage: 1,
      pageCount: countRes.ok ? countRes.pageCount : undefined,
      needsPassword: countRes.needsPassword ? true : undefined,
      docVersion: getPdfFileVersion(pinned),
    };
  }
  const active = await getActiveAcrobatDoc().catch(
    (): AcrobatActiveDocResult => ({
      ok: false,
      acrobatRunning: false,
      hasActiveDoc: false,
    }),
  );
  if (active.ok && active.hasActiveDoc && active.filePath) {
    return {
      ...active,
      currentPage: active.currentPage && active.currentPage >= 1 ? active.currentPage : 1,
      docVersion: getPdfFileVersion(active.filePath),
    };
  }
  const pending = getMostRecentPendingReopen();
  if (pending && fs.existsSync(pending.filePath)) {
    const fileName = path.basename(pending.filePath);
    return {
      ok: true,
      acrobatRunning: true,
      hasActiveDoc: true,
      filePath: pending.filePath,
      fileName,
      title: fileName,
      currentPage: Math.max(1, pending.closedState.savedPage || 1),
      reopening: true,
      docVersion: getPdfFileVersion(pending.filePath),
    };
  }
  return active;
}

export async function unlockPdf(
  explicitPath?: string,
  password = '',
): Promise<{
  ok: boolean;
  valid?: boolean;
  encrypted?: boolean;
  filePath?: string;
  error?: string;
}> {
  const resolved = await resolveActiveOrExplicitPdfPath(explicitPath);
  if (!resolved.ok) return { ok: false, error: resolved.error };
  const res = await runPdfWorker<{
    ok: boolean;
    valid?: boolean;
    encrypted?: boolean;
    error?: string;
  }>({ command: 'unlock', filePath: resolved.filePath, password }, 15_000);
  if (res.ok && res.valid) {
    pdfPasswordCache.set(normalizePdfCacheKey(resolved.filePath), password);
  }
  return { ...res, filePath: resolved.filePath };
}

export function copyCachedPdfPassword(srcPath: string, destPath: string): boolean {
  const srcKey = normalizePdfCacheKey(srcPath);
  const cached = pdfPasswordCache.get(srcKey);
  if (cached === undefined) return false;
  pdfPasswordCache.set(normalizePdfCacheKey(destPath), cached);
  return true;
}

export async function lockPdf(explicitPath?: string): Promise<{ ok: boolean; cleared: boolean }> {
  if (explicitPath && explicitPath.trim()) {
    try {
      const key = normalizePdfCacheKey(validatePdfFilePath(explicitPath, false));
      const cleared = pdfPasswordCache.delete(key);
      return { ok: true, cleared };
    } catch {
      return { ok: true, cleared: false };
    }
  }
  const resolved = await resolveActiveOrExplicitPdfPath();
  if (resolved.ok) {
    const cleared = pdfPasswordCache.delete(normalizePdfCacheKey(resolved.filePath));
    return { ok: true, cleared };
  }
  const hadAny = pdfPasswordCache.size > 0;
  pdfPasswordCache.clear();
  return { ok: true, cleared: hadAny };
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

  // Unified resolution order matching getActivePdfDocWithPin():
  // 1) Pinned PDF takes strict priority over any deferred reopen from another file
  const pinned = getPinnedPdf();
  if (pinned) {
    return { ok: true, filePath: pinned };
  }

  const fallbackToPendingOrPinned = (): { ok: true; filePath: string } | null => {
    const p = getPinnedPdf();
    if (p) return { ok: true, filePath: p };
    const pendingPath = getMostRecentPendingReopenPath();
    if (pendingPath && fs.existsSync(pendingPath)) {
      return { ok: true, filePath: pendingPath };
    }
    return null;
  };

  // 2) Live active Adobe Acrobat document
  const active = await getActiveAcrobatDoc().catch(
    (): AcrobatActiveDocResult => ({
      ok: false,
      acrobatRunning: false,
      hasActiveDoc: false,
      error: '检测 Adobe Acrobat 当前文档失败',
    }),
  );
  if (!active.ok) {
    return (
      fallbackToPendingOrPinned() ?? {
        ok: false,
        error: active.error || '检测 Adobe Acrobat 当前文档失败',
      }
    );
  }
  if (!active.acrobatRunning) {
    return (
      fallbackToPendingOrPinned() ?? {
        ok: false,
        error: 'Adobe Acrobat 当前未运行，请先打开一个 PDF 文档或选择本地 PDF 文件',
      }
    );
  }
  if (!active.hasActiveDoc) {
    return (
      fallbackToPendingOrPinned() ?? {
        ok: false,
        error: 'Adobe Acrobat 中没有打开的 PDF 文档，请打开或固定一个 PDF 文件',
      }
    );
  }
  if (!active.filePath) {
    return (
      fallbackToPendingOrPinned() ?? {
        ok: false,
        error: `无法解析当前文档「${active.fileName || active.title || '未命名'}」的磁盘绝对路径，请确保该文件已保存到本机磁盘。`,
      }
    );
  }
  try {
    const validated = validatePdfFilePath(active.filePath, true);
    if (active.fileName) {
      cachedPdfPathByFileName.set(active.fileName.trim().toLowerCase(), validated);
    }
    return { ok: true, filePath: validated };
  } catch (err) {
    return (
      fallbackToPendingOrPinned() ?? {
        ok: false,
        error: err instanceof Error ? err.message : String(err),
      }
    );
  }
}

const cachedPdfPathByFileName = new Map<string, string>();

let warmWorkerProc: ChildProcessWithoutNullStreams | null = null;
let warmWorkerExe = '';
let warmWorkerBuf = '';
let warmIdleTimer: NodeJS.Timeout | null = null;
const warmPendingQueue: Array<{
  resolve: (val: Record<string, unknown>) => void;
  timer: NodeJS.Timeout;
}> = [];

export function shutdownWarmPdfWorker(): void {
  if (warmIdleTimer) {
    clearTimeout(warmIdleTimer);
    warmIdleTimer = null;
  }
  const proc = warmWorkerProc;
  warmWorkerProc = null;
  warmWorkerBuf = '';
  while (warmPendingQueue.length > 0) {
    const item = warmPendingQueue.shift()!;
    clearTimeout(item.timer);
    item.resolve({ ok: false, error: 'PDF daemon worker restarted' });
  }
  if (proc) {
    try {
      proc.stdin.end();
      proc.kill();
    } catch {
      // ignore
    }
  }
}

process.once('exit', () => {
  shutdownWarmPdfWorker();
});

function resetWarmIdleTimer(): void {
  if (warmIdleTimer) clearTimeout(warmIdleTimer);
  warmIdleTimer = setTimeout(() => {
    if (warmPendingQueue.length === 0) {
      shutdownWarmPdfWorker();
    }
  }, 45_000);
  warmIdleTimer.unref();
}

function runWarmPdfWorker<T extends object>(
  payload: Record<string, unknown>,
  timeoutMs = 5_000,
): Promise<T> {
  if (!fs.existsSync(WORKER_SCRIPT_PATH)) {
    return Promise.resolve({
      ok: false,
      error: `找不到 PDF 引擎脚本：${WORKER_SCRIPT_PATH}`,
    } as unknown as T);
  }

  const pythonExe = resolvePythonExe();
  if (warmWorkerProc && warmWorkerExe !== pythonExe) {
    shutdownWarmPdfWorker();
  }

  if (!warmWorkerProc) {
    try {
      const child = spawn(pythonExe, [WORKER_SCRIPT_PATH, '--daemon'], {
        windowsHide: true,
        stdio: ['pipe', 'pipe', 'pipe'],
        env: {
          ...process.env,
          PYTHONIOENCODING: 'utf-8',
          PYTHONUTF8: '1',
        },
      });
      child.unref();
      warmWorkerProc = child;
      warmWorkerExe = pythonExe;
      warmWorkerBuf = '';

      child.stdout.setEncoding('utf8');
      child.stdout.on('data', (chunk: string) => {
        if (warmWorkerProc !== child) return;
        warmWorkerBuf += chunk;
        let nlIdx = warmWorkerBuf.indexOf('\n');
        while (nlIdx >= 0) {
          const line = warmWorkerBuf.slice(0, nlIdx).trim();
          warmWorkerBuf = warmWorkerBuf.slice(nlIdx + 1);
          if (line.startsWith('{') && line.endsWith('}')) {
            const nextReq = warmPendingQueue.shift();
            if (nextReq) {
              clearTimeout(nextReq.timer);
              try {
                nextReq.resolve(JSON.parse(line) as Record<string, unknown>);
              } catch {
                nextReq.resolve({ ok: false, error: '无效的 PDF Worker JSON 响应' });
              }
            }
          }
          nlIdx = warmWorkerBuf.indexOf('\n');
        }
      });

      child.stderr.on('data', () => {
        // Drain stderr so warnings never deadlock the daemon pipe
      });

      child.on('error', () => {
        if (warmWorkerProc === child) shutdownWarmPdfWorker();
      });
      child.on('close', () => {
        if (warmWorkerProc === child) shutdownWarmPdfWorker();
      });
    } catch {
      return runPdfWorker<T>(payload, timeoutMs);
    }
  }

  resetWarmIdleTimer();

  return new Promise<T>((resolve) => {
    const timer = setTimeout(() => {
      const idx = warmPendingQueue.findIndex((x) => x.timer === timer);
      if (idx >= 0) warmPendingQueue.splice(idx, 1);
      shutdownWarmPdfWorker();
      resolve({ ok: false, error: 'PDF 选区提取超时' } as unknown as T);
    }, timeoutMs);
    timer.unref();

    warmPendingQueue.push({
      resolve: (val) => resolve(val as unknown as T),
      timer,
    });

    try {
      const payloadWithPw = attachCachedPasswords(payload);
      warmWorkerProc!.stdin.write(`${JSON.stringify(payloadWithPw)}\n`, 'utf8');
    } catch {
      const idx = warmPendingQueue.findIndex((x) => x.timer === timer);
      if (idx >= 0) warmPendingQueue.splice(idx, 1);
      clearTimeout(timer);
      shutdownWarmPdfWorker();
      void runPdfWorker<T>(payload, timeoutMs).then(resolve);
    }
  });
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
      const payloadWithPw = attachCachedPasswords(payload);
      child.stdin.end(JSON.stringify(payloadWithPw), 'utf8');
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

export async function navigatePdfToQuote(req: {
  filePath?: string;
  page: number;
  searchText: string;
}): Promise<AcrobatNavigateResult> {
  await flushPendingReopens(req.filePath);
  const resolved = await resolveActiveOrExplicitPdfPath(req.filePath);
  if (resolved.ok) {
    try {
      const loc = await runPdfWorker<{
        ok: boolean;
        found?: boolean;
        page?: number;
        firstLineText?: string;
        pdfPoint?: { x: number; y: number };
        pageTopY?: number;
        rotation?: number;
      }>(
        {
          command: 'locate_quote',
          filePath: resolved.filePath,
          page: req.page,
          query: req.searchText,
        },
        15_000,
      );
      if (loc.ok && loc.found && typeof loc.page === 'number') {
        const firstLine = (loc.firstLineText || req.searchText).split(/\r?\n/)[0]?.slice(0, 80) || '';
        return navigateAcrobatPage({
          filePath: resolved.filePath,
          page: loc.page,
          searchText: firstLine,
          scrollTo:
            loc.rotation === 0 && loc.pdfPoint
              ? {
                  x: 0,
                  y:
                    typeof loc.pageTopY === 'number'
                      ? Math.min(loc.pageTopY, loc.pdfPoint.y + 220)
                      : loc.pdfPoint.y + 220,
                }
              : undefined,
        });
      }
    } catch {
      // fall through to standard navigate
    }
  }
  return navigateAcrobatPage({
    filePath: req.filePath,
    page: req.page,
    searchText: req.searchText,
  });
}

export async function readPdfAnnotations(req: {
  filePath?: string;
  startPage?: number;
  endPage?: number;
  author?: string;
  offset?: number;
  limit?: number;
}): Promise<Record<string, unknown>> {
  const resolved = await resolveActiveOrExplicitPdfPath(req.filePath);
  if (!resolved.ok) return { ok: false, error: resolved.error };
  return runPdfWorker({
    command: 'read_annotations',
    filePath: resolved.filePath,
    startPage: req.startPage,
    endPage: req.endPage,
    author: req.author,
    offset: req.offset,
    limit: req.limit,
  });
}

export function getCurrentPdfAuthorName(): string {
  try {
    const u = os.userInfo().username;
    if (u && u.trim()) return u.trim();
  } catch {
    // ignore os.userInfo failure
  }
  const envUser = process.env.USERNAME || process.env.USER;
  if (envUser && envUser.trim()) return envUser.trim();
  return 'User';
}

export async function addPdfAnnotations(req: {
  filePath?: string;
  annotations: PdfAnnotationInput[];
  author?: string;
  expectedDocVersion?: string;
}): Promise<Record<string, unknown>> {
  const resolved = await resolveActiveOrExplicitPdfPath(req.filePath);
  if (!resolved.ok) return { ok: false, error: resolved.error };

  const author = getCurrentPdfAuthorName();
  const sanitizedAnnotations = req.annotations.map((item) => {
    if (!item || typeof item !== 'object') return item;
    const { author: _ignored, ...rest } = item;
    return rest;
  });

  const res = await withAcrobatFileMutex(resolved.filePath, async () => {
    // Confirm any dirty unsaved edits in Acrobat are flushed to disk BEFORE planning & snapshotting
    const savedBefore = await ensureAcrobatDocSaved(resolved.filePath);
    if (!savedBefore.ok) {
      return {
        ok: false,
        reloaded: false,
        error: savedBefore.error || '无法保存 Acrobat 中未保存的手工修改，已中止批注写入。',
      };
    }

    const verCheck = checkExpectedPdfVersion(resolved.filePath, req.expectedDocVersion);
    if (!verCheck.ok) {
      return { ok: false, reloaded: false, versionMismatch: true, error: verCheck.error };
    }

    const plan = await runPdfWorker<{
      ok: boolean;
      addedCount?: number;
      addedIds?: string[];
      acroSpecs?: AcrobatAnnotSpec[];
      failedItems?: unknown[];
      needsPassword?: boolean;
      error?: string | null;
    }>({
      command: 'add_annotations',
      filePath: resolved.filePath,
      annotations: sanitizedAnnotations,
      author,
      planOnly: true,
    });
    if (!plan.ok) {
      return { ...plan, reloaded: false };
    }

    const snap = createPdfBackupSnapshot(
      resolved.filePath,
      `添加 ${sanitizedAnnotations.length} 条 PDF 批注前备份`,
    );

    try {
      const specs = Array.isArray(plan.acroSpecs) ? plan.acroSpecs : [];
      const liveRes = await applyAnnotationsLiveInAcrobat(resolved.filePath, specs);

      if (liveRes.notOpen) {
        const diskRes = await runPdfWorker<Record<string, unknown>>({
          command: 'add_annotations',
          filePath: resolved.filePath,
          annotations: sanitizedAnnotations,
          author,
        });
        if (diskRes.ok === false) {
          deletePdfBackupSnapshot(snap.snapshotId);
          return { ...diskRes, reloaded: false };
        }
        return {
          ...diskRes,
          reloaded: false,
          snapshotId: snap.snapshotId,
          docVersion: getPdfFileVersion(resolved.filePath),
        };
      }

      if (liveRes.ok && liveRes.saved) {
        return {
          ok: true,
          addedCount: plan.addedCount ?? specs.length,
          addedIds: plan.addedIds ?? [],
          failedItems: plan.failedItems ?? [],
          live: true,
          reloaded: false,
          saved: true,
          snapshotId: snap.snapshotId,
          docVersion: getPdfFileVersion(resolved.filePath),
        };
      }

      // If live addAnnot succeeded in Acrobat memory but Save returned false, clean up those unsaved
      // in-memory annotations BEFORE saveAndClose inside reload lock, otherwise saveAndClose would
      // flush them to disk and PyMuPDF would write duplicates on top (and poison the backup snapshot).
      if (liveRes.ok && !liveRes.saved) {
        const dirtyNames = (liveRes.names || []).filter((n) => typeof n === 'string' && n.trim().length > 0);
        if (dirtyNames.length > 0) {
          const cleanup = await removeAnnotationsLiveInAcrobat(resolved.filePath, dirtyNames);
          if (!cleanup.ok && !cleanup.notOpen) {
            deletePdfBackupSnapshot(snap.snapshotId);
            return {
              ok: false,
              error: `Acrobat 实时保存失败且清理内存批注失败（${cleanup.error || '未知错误'}），已中止回退以避免重复批注`,
              liveError: 'Acrobat live Save returned false',
            };
          }
        }
      }

      // Remove pre-live snapshot and take a fresh snapshot AFTER saveAndClose inside reload lock
      deletePdfBackupSnapshot(snap.snapshotId);
      let fallbackSnapId: string | undefined;
      const fallbackRes = await withAcrobatReloadUnlocked(resolved.filePath, async () => {
        const freshSnap = createPdfBackupSnapshot(
          resolved.filePath,
          `添加 ${sanitizedAnnotations.length} 条 PDF 批注前备份`,
        );
        fallbackSnapId = freshSnap.snapshotId;
        try {
          const workerRes = await runPdfWorker<Record<string, unknown>>({
            command: 'add_annotations',
            filePath: resolved.filePath,
            annotations: sanitizedAnnotations,
            author,
          });
          if (workerRes.ok === false) {
            deletePdfBackupSnapshot(freshSnap.snapshotId);
            fallbackSnapId = undefined;
          }
          return workerRes;
        } catch (err) {
          deletePdfBackupSnapshot(freshSnap.snapshotId);
          fallbackSnapId = undefined;
          throw err;
        }
      });
      if (fallbackRes.ok === false) {
        return {
          ...fallbackRes,
          liveError: liveRes.ok ? 'Acrobat live Save returned false' : liveRes.error,
        };
      }
      return {
        ...fallbackRes,
        saved: true,
        liveError: liveRes.ok ? 'Acrobat live Save returned false' : liveRes.error,
        snapshotId: fallbackSnapId,
        docVersion: getPdfFileVersion(resolved.filePath),
      };
    } catch (err) {
      deletePdfBackupSnapshot(snap.snapshotId);
      throw err;
    }
  });

  return { ...res, filePath: resolved.filePath };
}

export async function deletePdfAnnotations(req: {
  filePath?: string;
  annotIds?: unknown;
  page?: unknown;
  author?: string;
  scope?: 'ids' | 'author' | 'page';
  deleteAllOnPage?: boolean;
  expectedDocVersion?: string;
}): Promise<Record<string, unknown>> {
  const resolved = await resolveActiveOrExplicitPdfPath(req.filePath);
  if (!resolved.ok) return { ok: false, error: resolved.error };

  if (req.annotIds !== undefined) {
    if (!Array.isArray(req.annotIds) || req.annotIds.length === 0) {
      return {
        ok: false,
        deletedCount: 0,
        deletedIds: [],
        filePath: resolved.filePath,
        error: 'annotIds 必须为非空字符串数组（不可为空数组），已中止删除',
      };
    }
    const hasInvalid = req.annotIds.some((id) => typeof id !== 'string' || !id.trim());
    if (hasInvalid) {
      return {
        ok: false,
        deletedCount: 0,
        deletedIds: [],
        filePath: resolved.filePath,
        error: 'annotIds 包含空白或非法批注 ID，已整批拒绝且未删除任何批注',
      };
    }
  }
  if (req.page !== undefined) {
    if (typeof req.page !== 'number' || !Number.isSafeInteger(req.page) || req.page < 1) {
      return {
        ok: false,
        deletedCount: 0,
        deletedIds: [],
        filePath: resolved.filePath,
        error: `无效的页码 page=${String(req.page)}（必须为 >= 1 的整数）`,
      };
    }
  }

  let snapshotId: string | undefined;
  const res = await withAcrobatReloadLock(resolved.filePath, async () => {
    const verCheck = checkExpectedPdfVersion(resolved.filePath, req.expectedDocVersion);
    if (!verCheck.ok) {
      return { ok: false, versionMismatch: true, error: verCheck.error };
    }
    const snap = createPdfBackupSnapshot(resolved.filePath, '删除 PDF 批注前备份');
    snapshotId = snap.snapshotId;
    try {
      const workerRes = await runPdfWorker<Record<string, unknown>>({
        command: 'delete_annotations',
        filePath: resolved.filePath,
        annotIds: req.annotIds,
        page: req.page,
        author: req.author,
        scope: req.scope,
        deleteAllOnPage: req.deleteAllOnPage,
      });
      if (workerRes.ok === false || Number(workerRes.deletedCount || 0) === 0) {
        deletePdfBackupSnapshot(snap.snapshotId);
        snapshotId = undefined;
      }
      return workerRes;
    } catch (err) {
      deletePdfBackupSnapshot(snap.snapshotId);
      snapshotId = undefined;
      throw err;
    }
  });
  if (res.ok === false || Number(res.deletedCount || 0) === 0) {
    return { ...res, filePath: resolved.filePath };
  }
  return { ...res, snapshotId, filePath: resolved.filePath, docVersion: getPdfFileVersion(resolved.filePath) };
}

export function validatePdfBodyEdits(edits: unknown): string | null {
  if (!Array.isArray(edits) || edits.length === 0) {
    return 'edits 必须是非空数组';
  }
  const validOps = new Set(['replace', 'delete', 'insert']);
  for (let i = 0; i < edits.length; i += 1) {
    const ed = edits[i] as Record<string, unknown> | null;
    if (!ed || typeof ed !== 'object' || Array.isArray(ed)) {
      return `edits[${i}] 必须是对象`;
    }
    if (typeof ed.page !== 'number' || !Number.isSafeInteger(ed.page) || ed.page < 1) {
      return `edits[${i}].page=${String(ed.page)} 必须为 >= 1 的整数`;
    }
    const op = ed.operation === undefined ? 'replace' : ed.operation;
    if (typeof op !== 'string' || !validOps.has(op.trim().toLowerCase())) {
      return `edits[${i}].operation=${String(op)} 无效，仅支持 replace / delete / insert`;
    }
    const normOp = op.trim().toLowerCase();
    if (normOp === 'replace' || normOp === 'insert') {
      if (typeof ed.newText !== 'string' || !ed.newText.trim()) {
        return `edits[${i}] (${normOp}) 必须提供非空的 newText 字符串（若需删除原文请显式使用 operation="delete"）`;
      }
    }
    if (ed.occurrence !== undefined) {
      if (typeof ed.occurrence !== 'number' || !Number.isSafeInteger(ed.occurrence) || ed.occurrence < 0) {
        return `edits[${i}].occurrence=${String(ed.occurrence)} 必须为 >= 0 的整数`;
      }
    }
    if (ed.allOccurrences !== undefined && typeof ed.allOccurrences !== 'boolean') {
      return `edits[${i}].allOccurrences 必须为布尔值 true/false（收到 ${JSON.stringify(ed.allOccurrences)}）`;
    }
    if (ed.allowShrinkToFit !== undefined && typeof ed.allowShrinkToFit !== 'boolean') {
      return `edits[${i}].allowShrinkToFit 必须为布尔值 true/false`;
    }
    if (ed.rect !== undefined) {
      if (
        !Array.isArray(ed.rect) ||
        ed.rect.length !== 4 ||
        ed.rect.some((v) => typeof v !== 'number' || !Number.isFinite(v))
      ) {
        return `edits[${i}].rect 必须是 4 元有限数字数组 [x0, y0, x1, y1]`;
      }
      const [x0, y0, x1, y1] = ed.rect as [number, number, number, number];
      if (x1 <= x0 || y1 <= y0) {
        return `edits[${i}].rect 方向无效或面积为 0（须满足 x1 > x0 且 y1 > y0）`;
      }
    }
  }
  return null;
}

export async function editPdfBodyText(req: {
  filePath?: string;
  edits: PdfBodyTextEditInput[];
  expectedDocVersion?: string;
}): Promise<Record<string, unknown>> {
  const resolved = await resolveActiveOrExplicitPdfPath(req.filePath);
  if (!resolved.ok) return { ok: false, error: resolved.error };

  const validationErr = validatePdfBodyEdits(req.edits);
  if (validationErr) {
    return { ok: false, appliedCount: 0, filePath: resolved.filePath, error: validationErr };
  }

  let snapshotId: string | undefined;
  const res = await withAcrobatReloadLock(resolved.filePath, async () => {
    const verCheck = checkExpectedPdfVersion(resolved.filePath, req.expectedDocVersion);
    if (!verCheck.ok) {
      return { ok: false, versionMismatch: true, error: verCheck.error };
    }
    const snap = createPdfBackupSnapshot(
      resolved.filePath,
      `直接修改 ${req.edits.length} 处 PDF 正文前备份`,
    );
    snapshotId = snap.snapshotId;
    try {
      const workerRes = await runPdfWorker<Record<string, unknown>>(
        {
          command: 'edit_body_text',
          filePath: resolved.filePath,
          edits: req.edits,
        },
        45_000,
      );
      if (workerRes.ok === false) {
        deletePdfBackupSnapshot(snap.snapshotId);
        snapshotId = undefined;
      }
      return workerRes;
    } catch (err) {
      deletePdfBackupSnapshot(snap.snapshotId);
      snapshotId = undefined;
      throw err;
    }
  });
  if (res.ok === false) {
    return { ...res, filePath: resolved.filePath };
  }
  return { ...res, snapshotId, filePath: resolved.filePath, docVersion: getPdfFileVersion(resolved.filePath) };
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
  expectedDocVersion?: string;
}): Promise<Record<string, unknown>> {
  const resolved = await resolveActiveOrExplicitPdfPath(req.filePath);
  if (!resolved.ok) return { ok: false, error: resolved.error };

  let snapshotId: string | undefined;
  const res = await withAcrobatReloadLock(resolved.filePath, async () => {
    const verCheck = checkExpectedPdfVersion(resolved.filePath, req.expectedDocVersion);
    if (!verCheck.ok) {
      return { ok: false, versionMismatch: true, error: verCheck.error };
    }
    const snap = createPdfBackupSnapshot(resolved.filePath, '插入图片到 PDF 前备份');
    snapshotId = snap.snapshotId;
    try {
      const workerRes = await runPdfWorker<Record<string, unknown>>({
        command: 'insert_image',
        filePath: resolved.filePath,
        page: req.page ?? 1,
        newPage: Boolean(req.newPage),
        imageBase64: req.imageBase64,
        mimeType: req.mimeType || 'image/png',
        rect: req.rect,
      });
      if (workerRes.ok === false) {
        deletePdfBackupSnapshot(snap.snapshotId);
        snapshotId = undefined;
      }
      return workerRes;
    } catch (err) {
      deletePdfBackupSnapshot(snap.snapshotId);
      snapshotId = undefined;
      throw err;
    }
  });
  if (res.ok === false) {
    return { ...res, filePath: resolved.filePath };
  }
  return { ...res, snapshotId, filePath: resolved.filePath, docVersion: getPdfFileVersion(resolved.filePath) };
}

export type PdfManagePagesAction =
  | 'rotate'
  | 'delete_pages'
  | 'extract_pages'
  | 'save_copy'
  | 'insert_blank'
  | 'reorder'
  | 'merge'
  | 'split'
  | 'crop'
  | 'set_page_labels';

export async function managePdfPages(req: {
  filePath?: string;
  action: PdfManagePagesAction;
  pages?: number[];
  angle?: number;
  outputPath?: string;
  afterPage?: number;
  count?: number;
  newOrder?: number[];
  sourcePath?: string;
  sourcePages?: number[];
  ranges?: Array<[number, number]>;
  outputDir?: string;
  margins?: { top?: number; right?: number; bottom?: number; left?: number };
  labels?: Array<{ startpage: number; prefix?: string; style?: string; firstpagenum?: number }>;
  expectedDocVersion?: string;
}): Promise<Record<string, unknown>> {
  const resolved = await resolveActiveOrExplicitPdfPath(req.filePath);
  if (!resolved.ok) return { ok: false, error: resolved.error };

  const validatedOutput = req.outputPath?.trim()
    ? validatePdfFilePath(req.outputPath.trim(), false)
    : undefined;
  const validatedSource = req.sourcePath?.trim()
    ? validatePdfFilePath(req.sourcePath.trim(), true)
    : undefined;

  const payload: Record<string, unknown> = {
    command: 'manage_pages',
    filePath: resolved.filePath,
    action: req.action,
    pages: req.pages,
    angle: req.angle,
    outputPath: validatedOutput,
    afterPage: req.afterPage,
    count: req.count,
    newOrder: req.newOrder,
    sourcePath: validatedSource,
    sourcePages: req.sourcePages,
    ranges: req.ranges,
    outputDir: req.outputDir,
    margins: req.margins,
    labels: req.labels,
  };

  if (req.action === 'extract_pages' || req.action === 'save_copy' || req.action === 'split') {
    const res = await runPdfWorker(payload, 45_000);
    return { ...res, filePath: resolved.filePath };
  }

  let snapshotId: string | undefined;
  const res = await withAcrobatReloadLock(resolved.filePath, async () => {
    const verCheck = checkExpectedPdfVersion(resolved.filePath, req.expectedDocVersion);
    if (!verCheck.ok) {
      return { ok: false, versionMismatch: true, error: verCheck.error };
    }
    const snap = createPdfBackupSnapshot(
      resolved.filePath,
      `PDF 页面操作 (${req.action}) 前备份`,
    );
    snapshotId = snap.snapshotId;
    try {
      const workerRes = await runPdfWorker<Record<string, unknown>>(payload, 45_000);
      if (workerRes.ok === false) {
        deletePdfBackupSnapshot(snap.snapshotId);
        snapshotId = undefined;
      }
      return workerRes;
    } catch (err) {
      deletePdfBackupSnapshot(snap.snapshotId);
      snapshotId = undefined;
      throw err;
    }
  });
  if (res.ok === false) {
    return { ...res, filePath: resolved.filePath };
  }
  return { ...res, snapshotId, filePath: resolved.filePath, docVersion: getPdfFileVersion(resolved.filePath) };
}

export async function extractPdfSelection(req: {
  filePath?: string;
  fileName?: string;
  page: number;
  x0: number;
  y0: number;
  x1: number;
  y1: number;
  clickCount?: number;
}): Promise<Record<string, unknown>> {
  let targetPath = req.filePath?.trim();
  const reqFileName = req.fileName?.trim();
  if (!targetPath) {
    // Prefer pinned or currently active Acrobat document over basename cache so
    // same-filename PDFs in different folders never stick to a stale path.
    const liveResolved = await resolveActiveOrExplicitPdfPath(undefined);
    if (liveResolved.ok) {
      if (
        !reqFileName ||
        path.basename(liveResolved.filePath).toLowerCase() === reqFileName.toLowerCase()
      ) {
        targetPath = liveResolved.filePath;
      }
    }
    if (!targetPath && reqFileName) {
      const cached = cachedPdfPathByFileName.get(reqFileName.toLowerCase());
      if (cached && fs.existsSync(cached)) {
        targetPath = cached;
      }
    }
  }
  const resolved = await resolveActiveOrExplicitPdfPath(targetPath);
  if (!resolved.ok) return { ok: false, error: resolved.error };
  if (reqFileName) {
    cachedPdfPathByFileName.set(reqFileName.toLowerCase(), resolved.filePath);
  }
  const res = await runWarmPdfWorker(
    {
      command: 'extract_selection',
      filePath: resolved.filePath,
      page: Math.max(1, Math.floor(Number(req.page) || 1)),
      x0: Number(req.x0) || 0,
      y0: Number(req.y0) || 0,
      x1: Number(req.x1) || 0,
      y1: Number(req.y1) || 0,
      clickCount: Math.max(1, Math.floor(Number(req.clickCount) || 1)),
    },
    4_000,
  );
  return { ...res, filePath: resolved.filePath };
}

export async function undoPdfAnnotations(req: {
  snapshotId: string;
  annotIds: string[];
  filePath?: string;
}): Promise<{
  ok: boolean;
  live?: boolean;
  reloaded?: boolean;
  removedCount?: number;
  saved?: boolean;
  filePath?: string;
  backupSnapshotId?: string;
  description?: string;
  reopenedPage?: number;
  liveError?: string;
  error?: string;
}> {
  const { getPdfBackupSnapshot } = await import('./pdfBackupStore.js');
  const snap = getPdfBackupSnapshot(req.snapshotId);
  if (!snap) {
    return { ok: false, error: `未找到快照或快照已过期：${req.snapshotId}` };
  }
  if (req.filePath && normalizePdfCacheKey(req.filePath) !== normalizePdfCacheKey(snap.filePath)) {
    return { ok: false, error: '目标文件与快照归属不符，已阻止跨文件撤销。' };
  }
  await flushPendingReopens(snap.filePath);
  const cleanIds = Array.isArray(req.annotIds)
    ? req.annotIds.map((id) => String(id || '').trim()).filter(Boolean)
    : [];
  if (cleanIds.length === 0) {
    return { ok: false, error: 'annotIds 必须是非空数组' };
  }

  const outcome = await withAcrobatFileMutex(snap.filePath, async () => {
    const live = await removeAnnotationsLiveInAcrobat(snap.filePath, cleanIds);
    if (live.ok && !live.notOpen && live.saved) {
      return {
        done: true as const,
        payload: {
          ok: true,
          live: true,
          reloaded: false,
          removedCount: live.removedCount ?? 0,
          saved: true,
          filePath: snap.filePath,
          docVersion: getPdfFileVersion(snap.filePath),
        },
      };
    }
    if (live.ok && !live.notOpen && !live.saved) {
      return {
        done: false as const,
        liveError: 'Acrobat live Save returned false after undo; falling back to snapshot restore',
      };
    }
    if (live.notOpen) {
      // Back up current disk state before restoring snapshot so later manual edits are never lost
      let backupSnapshotId: string | undefined;
      if (fs.existsSync(snap.filePath)) {
        try {
          const curSnap = createPdfBackupSnapshot(
            snap.filePath,
            '撤销批注前自动备份当前版本',
            [req.snapshotId],
          );
          backupSnapshotId = curSnap.snapshotId;
        } catch (err) {
          return {
            done: true as const,
            payload: {
              ok: false,
              filePath: snap.filePath,
              error: `撤销前自动备份当前版本失败，已中止：${err instanceof Error ? err.message : String(err)}`,
            },
          };
        }
      }
      const restored = await restorePdfBackupFile(req.snapshotId);
      return {
        done: true as const,
        payload: { ...restored, reloaded: false, ...(backupSnapshotId ? { backupSnapshotId } : {}) },
      };
    }
    return { done: false as const, liveError: live.error };
  });

  if (outcome.done) {
    return outcome.payload;
  }

  // Fallback runs after mutex is released so restorePdfSnapshot won't deadlock
  const fallback = await restorePdfSnapshot(req.snapshotId, {
    backupCurrent: true,
    expectedFilePath: req.filePath,
  });
  return { ...fallback, liveError: outcome.liveError };
}

export async function restorePdfSnapshot(
  snapshotId: string,
  opts?: { backupCurrent?: boolean; expectedFilePath?: string },
): Promise<{
  ok: boolean;
  filePath?: string;
  description?: string;
  backupSnapshotId?: string;
  reloaded?: boolean;
  reopenedPage?: number;
  error?: string;
}> {
  const { getPdfBackupSnapshot } = await import('./pdfBackupStore.js');
  const snap = getPdfBackupSnapshot(snapshotId);
  if (!snap) {
    return { ok: false, error: `未找到快照或快照已过期：${snapshotId}` };
  }
  if (
    opts?.expectedFilePath &&
    opts.expectedFilePath.trim() &&
    normalizePdfCacheKey(opts.expectedFilePath) !== normalizePdfCacheKey(snap.filePath)
  ) {
    return {
      ok: false,
      error: `目标文件与快照归属不符（当前目标与快照所属「${path.basename(snap.filePath)}」不一致），已阻止跨文件恢复。`,
    };
  }
  await flushPendingReopens(snap.filePath);
  let backupSnapshotId: string | undefined;
  try {
    const res = await withAcrobatReloadLock(
      snap.filePath,
      async () => {
        if (opts?.backupCurrent && fs.existsSync(snap.filePath)) {
          try {
            const curSnap = createPdfBackupSnapshot(
              snap.filePath,
              '恢复快照前自动备份当前版本',
              [snapshotId],
            );
            backupSnapshotId = curSnap.snapshotId;
          } catch (err) {
            const msg = err instanceof Error ? err.message : String(err);
            return {
              ok: false,
              filePath: snap.filePath,
              error: `恢复历史快照前自动备份当前版本失败，已中止恢复：${msg}`,
            };
          }
        }
        return restorePdfBackupFile(snapshotId);
      },
      { immediateReopen: true },
    );
    return backupSnapshotId ? { ...res, backupSnapshotId } : res;
  } catch (err) {
    return {
      ok: false,
      filePath: snap.filePath,
      error: err instanceof Error ? err.message : String(err),
    };
  }
}
