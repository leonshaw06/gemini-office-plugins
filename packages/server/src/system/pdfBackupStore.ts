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

const MAX_SNAPSHOTS_PER_FILE = 30;
const SNAPSHOT_ID_PATTERN = /^pdfsnap_[a-zA-Z0-9_-]{8,64}$/;

function getBackupsRootDir(): string {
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

function pruneOldSnapshots(bucketDir: string): void {
  try {
    const entries = fs
      .readdirSync(bucketDir)
      .filter((f) => f.endsWith('.json') && f.startsWith('pdfsnap_'))
      .map((f) => {
        const metaPath = path.join(bucketDir, f);
        try {
          const raw = JSON.parse(fs.readFileSync(metaPath, 'utf8')) as Partial<PdfBackupSnapshot>;
          return {
            metaPath,
            pdfPath: metaPath.replace(/\.json$/, '.pdf'),
            createdAt: Number(raw.createdAt || 0),
          };
        } catch {
          return {
            metaPath,
            pdfPath: metaPath.replace(/\.json$/, '.pdf'),
            createdAt: 0,
          };
        }
      })
      .sort((a, b) => b.createdAt - a.createdAt);

    for (const stale of entries.slice(MAX_SNAPSHOTS_PER_FILE)) {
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
  pruneOldSnapshots(bucketDir);
  return meta;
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
