import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { replaceFileAtomicWithRetry } from './acrobatCom.js';

export interface PdfBackupSnapshot {
  snapshotId: string;
  filePath: string;
  backupPdfPath: string;
  description: string;
  createdAt: number;
  sizeBytes: number;
}

export const MAX_SNAPSHOTS_PER_FILE = 30;
const DEFAULT_MAX_TOTAL_BYTES = 2 * 1024 * 1024 * 1024;
const DEFAULT_MAX_AGE_MS = 30 * 86_400_000;
const GLOBAL_PRUNE_INTERVAL_MS = 10 * 60_000;
const SNAPSHOT_ID_PATTERN = /^pdfsnap_[a-zA-Z0-9_-]{8,64}$/;

let lastGlobalPruneAt = 0;

function getBackupsRootDir(): string {
  const override = process.env.GEMINI_OFFICE_PDF_BACKUP_DIR?.trim();
  if (override) {
    return path.resolve(override);
  }
  return path.join(os.homedir(), '.gemini-office', 'pdf-backups');
}

function getFileBucketDir(filePath: string): string {
  const normalized =
    process.platform === 'win32'
      ? path.resolve(filePath).toLowerCase()
      : path.resolve(filePath);
  const hash = crypto.createHash('sha1').update(normalized).digest('hex').slice(0, 20);
  return path.join(getBackupsRootDir(), hash);
}

export function isValidSnapshotId(snapshotId: string): boolean {
  return SNAPSHOT_ID_PATTERN.test(snapshotId);
}

function pruneOldSnapshots(bucketDir: string, keepIds: string[] = []): void {
  try {
    const keepSet = new Set(keepIds);
    const entries = fs
      .readdirSync(bucketDir)
      .filter((f) => f.endsWith('.json') && f.startsWith('pdfsnap_'))
      .map((f) => {
        const metaPath = path.join(bucketDir, f);
        const snapshotId = path.basename(f, '.json');
        try {
          const raw = JSON.parse(fs.readFileSync(metaPath, 'utf8')) as Partial<PdfBackupSnapshot>;
          return {
            snapshotId,
            metaPath,
            pdfPath: metaPath.replace(/\.json$/, '.pdf'),
            createdAt: Number(raw.createdAt || 0),
          };
        } catch {
          return {
            snapshotId,
            metaPath,
            pdfPath: metaPath.replace(/\.json$/, '.pdf'),
            createdAt: 0,
          };
        }
      })
      .sort((a, b) => b.createdAt - a.createdAt);

    const excess = Math.max(0, entries.length - MAX_SNAPSHOTS_PER_FILE);
    if (excess === 0) return;

    // Never evict protected snapshots (e.g. both the newly created backup AND the restore target)
    const expendableOldestFirst = entries
      .filter((e) => !keepSet.has(e.snapshotId))
      .reverse();

    for (const stale of expendableOldestFirst.slice(0, excess)) {
      try {
        if (fs.existsSync(stale.metaPath)) fs.unlinkSync(stale.metaPath);
      } catch {
        // ignore
      }
      try {
        if (fs.existsSync(stale.pdfPath)) fs.unlinkSync(stale.pdfPath);
      } catch {
        // ignore
      }
    }
  } catch {
    // ignore pruning errors
  }
}

export function createPdfBackupSnapshot(
  filePath: string,
  description: string,
  protectIds: string[] = [],
): PdfBackupSnapshot {
  const resolved = path.resolve(filePath);
  if (!fs.existsSync(resolved)) {
    throw new Error(`找不到要备份的 PDF 文件：${resolved}`);
  }
  const bucketDir = getFileBucketDir(resolved);
  fs.mkdirSync(bucketDir, { recursive: true });

  const ts = Date.now().toString(36);
  const rand = crypto.randomBytes(4).toString('hex');
  const snapshotId = `pdfsnap_${ts}_${rand}`;
  const backupPdfPath = path.join(bucketDir, `${snapshotId}.pdf`);
  const metaPath = path.join(bucketDir, `${snapshotId}.json`);

  fs.copyFileSync(resolved, backupPdfPath);
  const stat = fs.statSync(backupPdfPath);
  const meta: PdfBackupSnapshot = {
    snapshotId,
    filePath: resolved,
    backupPdfPath,
    description: String(description || 'PDF 修改前备份').slice(0, 200),
    createdAt: Date.now(),
    sizeBytes: stat.size,
  };
  fs.writeFileSync(metaPath, JSON.stringify(meta, null, 2), 'utf8');
  const keepIds = [snapshotId, ...protectIds];
  pruneOldSnapshots(bucketDir, keepIds);
  pruneGlobalSnapshots({ keepIds });
  return meta;
}

export function listPdfBackupSnapshots(filePath: string): PdfBackupSnapshot[] {
  if (!filePath || !filePath.trim()) return [];
  const bucketDir = getFileBucketDir(filePath);
  if (!fs.existsSync(bucketDir)) return [];
  try {
    return fs
      .readdirSync(bucketDir)
      .filter((f) => f.endsWith('.json') && f.startsWith('pdfsnap_'))
      .map((f) => {
        const metaPath = path.join(bucketDir, f);
        try {
          const meta = JSON.parse(fs.readFileSync(metaPath, 'utf8')) as PdfBackupSnapshot;
          if (!meta || !meta.snapshotId || !meta.backupPdfPath || !fs.existsSync(meta.backupPdfPath)) {
            return null;
          }
          return meta;
        } catch {
          return null;
        }
      })
      .filter((item): item is PdfBackupSnapshot => item !== null)
      .sort((a, b) => Number(b.createdAt || 0) - Number(a.createdAt || 0));
  } catch {
    return [];
  }
}

export function pruneGlobalSnapshots(opts?: {
  maxTotalBytes?: number;
  maxAgeMs?: number;
  now?: number;
  force?: boolean;
  keepIds?: string[];
}): { prunedCount: number; freedBytes: number; remainingBytes: number; skipped?: boolean } {
  const maxTotalBytes = opts?.maxTotalBytes ?? DEFAULT_MAX_TOTAL_BYTES;
  const maxAgeMs = opts?.maxAgeMs ?? DEFAULT_MAX_AGE_MS;
  const now = opts?.now ?? Date.now();
  const force = Boolean(opts?.force);
  const keepSet = new Set(opts?.keepIds ?? []);

  if (!force && lastGlobalPruneAt > 0 && now - lastGlobalPruneAt < GLOBAL_PRUNE_INTERVAL_MS) {
    return { prunedCount: 0, freedBytes: 0, remainingBytes: 0, skipped: true };
  }
  lastGlobalPruneAt = now;

  const root = getBackupsRootDir();
  if (!fs.existsSync(root)) {
    return { prunedCount: 0, freedBytes: 0, remainingBytes: 0 };
  }

  interface SnapDiskEntry {
    bucketDir: string;
    metaPath: string;
    pdfPath: string;
    snapshotId: string;
    createdAt: number;
    sizeBytes: number;
    removed: boolean;
  }

  const entries: SnapDiskEntry[] = [];
  let buckets: string[] = [];
  try {
    buckets = fs.readdirSync(root);
  } catch {
    return { prunedCount: 0, freedBytes: 0, remainingBytes: 0 };
  }

  for (const bucket of buckets) {
    const bucketDir = path.join(root, bucket);
    try {
      if (!fs.statSync(bucketDir).isDirectory()) continue;
    } catch {
      continue;
    }
    let files: string[] = [];
    try {
      files = fs.readdirSync(bucketDir);
    } catch {
      continue;
    }
    for (const f of files) {
      if (!f.endsWith('.json') || !f.startsWith('pdfsnap_')) continue;
      const metaPath = path.join(bucketDir, f);
      const pdfPath = metaPath.replace(/\.json$/, '.pdf');
      const snapshotId = f.replace(/\.json$/, '');
      let createdAt = 0;
      let sizeBytes = 0;
      try {
        const raw = JSON.parse(fs.readFileSync(metaPath, 'utf8')) as Partial<PdfBackupSnapshot>;
        createdAt = Number(raw.createdAt || 0);
        sizeBytes = Number(raw.sizeBytes || 0);
      } catch {
        createdAt = 0;
      }
      if (sizeBytes <= 0 && fs.existsSync(pdfPath)) {
        try {
          sizeBytes = fs.statSync(pdfPath).size;
        } catch {
          sizeBytes = 0;
        }
      }
      entries.push({
        bucketDir,
        metaPath,
        pdfPath,
        snapshotId,
        createdAt,
        sizeBytes,
        removed: false,
      });
    }
  }

  let prunedCount = 0;
  let freedBytes = 0;

  const removeEntry = (entry: SnapDiskEntry) => {
    if (entry.removed) return;
    entry.removed = true;
    try {
      if (fs.existsSync(entry.metaPath)) fs.unlinkSync(entry.metaPath);
    } catch {
      // ignore
    }
    try {
      if (fs.existsSync(entry.pdfPath)) fs.unlinkSync(entry.pdfPath);
    } catch {
      // ignore
    }
    prunedCount += 1;
    freedBytes += entry.sizeBytes;
  };

  // Phase 1: age-based pruning
  for (const entry of entries) {
    if (keepSet.has(entry.snapshotId)) continue;
    if (maxAgeMs >= 0 && now - entry.createdAt > maxAgeMs) {
      removeEntry(entry);
    }
  }

  // Phase 2: size-based pruning (oldest first)
  const remaining = entries
    .filter((e) => !e.removed)
    .sort((a, b) => a.createdAt - b.createdAt);
  let totalBytes = remaining.reduce((sum, e) => sum + e.sizeBytes, 0);

  for (const entry of remaining) {
    if (totalBytes <= maxTotalBytes) break;
    if (keepSet.has(entry.snapshotId)) continue;
    removeEntry(entry);
    totalBytes = Math.max(0, totalBytes - entry.sizeBytes);
  }

  // Phase 3: remove empty bucket dirs
  for (const bucket of buckets) {
    const bucketDir = path.join(root, bucket);
    try {
      if (fs.statSync(bucketDir).isDirectory() && fs.readdirSync(bucketDir).length === 0) {
        fs.rmdirSync(bucketDir);
      }
    } catch {
      // ignore
    }
  }

  return { prunedCount, freedBytes, remainingBytes: totalBytes };
}

export function getPdfBackupSnapshot(snapshotId: string): PdfBackupSnapshot | null {
  if (!isValidSnapshotId(snapshotId)) return null;
  const root = getBackupsRootDir();
  if (!fs.existsSync(root)) return null;

  let buckets: string[] = [];
  try {
    buckets = fs.readdirSync(root);
  } catch {
    return null;
  }

  for (const bucket of buckets) {
    const metaPath = path.join(root, bucket, `${snapshotId}.json`);
    if (!fs.existsSync(metaPath)) continue;
    try {
      const meta = JSON.parse(fs.readFileSync(metaPath, 'utf8')) as PdfBackupSnapshot;
      if (meta && meta.backupPdfPath && fs.existsSync(meta.backupPdfPath)) {
        return meta;
      }
    } catch {
      return null;
    }
  }
  return null;
}

export function deletePdfBackupSnapshot(snapshotId: string): boolean {
  if (!isValidSnapshotId(snapshotId)) return false;
  const root = getBackupsRootDir();
  if (!fs.existsSync(root)) return false;

  let buckets: string[] = [];
  try {
    buckets = fs.readdirSync(root);
  } catch {
    return false;
  }

  let deleted = false;
  for (const bucket of buckets) {
    const bucketDir = path.join(root, bucket);
    const metaPath = path.join(bucketDir, `${snapshotId}.json`);
    const pdfPath = path.join(bucketDir, `${snapshotId}.pdf`);
    if (fs.existsSync(metaPath) || fs.existsSync(pdfPath)) {
      try {
        if (fs.existsSync(metaPath)) fs.unlinkSync(metaPath);
      } catch {
        // ignore
      }
      try {
        if (fs.existsSync(pdfPath)) fs.unlinkSync(pdfPath);
      } catch {
        // ignore
      }
      try {
        if (fs.statSync(bucketDir).isDirectory() && fs.readdirSync(bucketDir).length === 0) {
          fs.rmdirSync(bucketDir);
        }
      } catch {
        // ignore
      }
      deleted = true;
    }
  }
  return deleted;
}

export async function restorePdfBackupFile(snapshotId: string): Promise<{
  ok: boolean;
  filePath?: string;
  description?: string;
  error?: string;
}> {
  const snap = getPdfBackupSnapshot(snapshotId);
  if (!snap) {
    return { ok: false, error: `未找到快照或快照已过期：${snapshotId}` };
  }
  const targetDir = path.dirname(snap.filePath);
  fs.mkdirSync(targetDir, { recursive: true });
  const tmpRestorePath = path.join(
    targetDir,
    `.gemini_restore_${Date.now()}_${crypto.randomBytes(3).toString('hex')}.pdf`,
  );
  try {
    fs.copyFileSync(snap.backupPdfPath, tmpRestorePath);
    await replaceFileAtomicWithRetry(tmpRestorePath, snap.filePath);
    return {
      ok: true,
      filePath: snap.filePath,
      description: snap.description,
    };
  } catch (err) {
    try {
      if (fs.existsSync(tmpRestorePath)) fs.unlinkSync(tmpRestorePath);
    } catch {
      // ignore
    }
    return {
      ok: false,
      error: err instanceof Error ? err.message : String(err),
    };
  }
}
