import React, { useCallback, useEffect, useRef, useState } from 'react';
import { History, RefreshCw, RotateCcw, X } from 'lucide-react';
import {
  listPdfSnapshotsApi,
  restorePdfSnapshotApi,
  type PdfSnapshotSummary,
} from '../../core/api';

interface PdfSnapshotsDrawerProps {
  filePath?: string;
  hasDoc?: boolean;
  onRestored: (info?: { backupSnapshotId?: string; filePath?: string }) => Promise<void>;
  onClose: () => void;
  onAutoClose?: (reasonMessage: string) => void;
}

function normalizePdfPath(p?: string): string {
  return p ? p.trim().replace(/\//g, '\\').toLowerCase() : '';
}

function formatBytes(bytes: number): string {
  if (!Number.isFinite(bytes) || bytes <= 0) return '0 B';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

export const PdfSnapshotsDrawer: React.FC<PdfSnapshotsDrawerProps> = ({
  filePath,
  hasDoc,
  onRestored,
  onClose,
  onAutoClose,
}) => {
  const [items, setItems] = useState<PdfSnapshotSummary[]>([]);
  const [resolvedPath, setResolvedPath] = useState<string | undefined>(filePath);
  const [loading, setLoading] = useState(false);
  const [busyId, setBusyId] = useState<string | null>(null);
  const [confirmingId, setConfirmingId] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [notice, setNotice] = useState<string | null>(null);
  const anchoredPathRef = useRef<string>(normalizePdfPath(filePath));

  const load = useCallback(async () => {
    setLoading(true);
    setError(null);
    try {
      const res = await listPdfSnapshotsApi(filePath);
      if (res.ok) {
        setItems(res.snapshots || []);
        setResolvedPath(res.filePath || filePath);
        if (res.filePath && !anchoredPathRef.current) {
          anchoredPathRef.current = normalizePdfPath(res.filePath);
        }
      } else {
        setError(res.error || '加载快照列表失败');
      }
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err));
    } finally {
      setLoading(false);
    }
  }, [filePath]);

  useEffect(() => {
    void load();
  }, [load]);

  useEffect(() => {
    if (busyId !== null) return;
    const anchored = anchoredPathRef.current;
    const current = normalizePdfPath(filePath);
    if (anchored && current && current !== anchored) {
      if (onAutoClose) {
        onAutoClose('检测到已切换 PDF 文档，历史快照抽屉已自动关闭');
      } else {
        onClose();
      }
      return;
    }
    if (anchored && hasDoc === false && !current && !loading) {
      if (onAutoClose) {
        onAutoClose('当前 PDF 文档已关闭，历史快照抽屉已自动关闭');
      } else {
        onClose();
      }
      return;
    }
    if (!anchored && current) {
      anchoredPathRef.current = current;
      setConfirmingId(null);
      setError(null);
      setNotice(null);
      void load();
    }
  }, [filePath, hasDoc, busyId, loading, load, onAutoClose, onClose]);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        if (confirmingId) {
          setConfirmingId(null);
        } else if (!busyId) {
          onClose();
        }
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [confirmingId, busyId, onClose]);

  const handleRestore = async (snap: PdfSnapshotSummary) => {
    setBusyId(snap.snapshotId);
    setConfirmingId(null);
    setError(null);
    setNotice(null);
    try {
      const res = await restorePdfSnapshotApi(snap.snapshotId, true);
      if (!res.ok) {
        setError(res.error || '恢复快照失败');
        return;
      }
      await onRestored({
        backupSnapshotId: res.backupSnapshotId,
        filePath: res.filePath || resolvedPath || filePath,
      });
      setNotice('已恢复到此版本，原版本已自动备份并可撤销');
      await load();
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err));
    } finally {
      setBusyId(null);
    }
  };

  const displayFileName = resolvedPath ? resolvedPath.split(/[/\\]/).pop() : '';

  return (
    <div
      className="fixed inset-0 z-40 bg-slate-900/35 flex justify-end text-black"
      onClick={() => {
        if (!busyId) onClose();
      }}
    >
      <div
        className="w-full max-w-[360px] h-full bg-white shadow-xl border-l border-slate-300 flex flex-col"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="px-4 py-3 border-b border-slate-200 bg-slate-50 flex items-center justify-between">
          <div className="flex items-center gap-1.5 font-bold text-black text-[15px]">
            <History className="w-4 h-4 text-violet-600" />
            <span>PDF 历史快照</span>
          </div>
          <div className="flex items-center gap-1">
            <button
              type="button"
              onClick={() => void load()}
              title="刷新快照"
              className="p-1.5 rounded hover:bg-slate-200 text-black cursor-pointer"
            >
              <RefreshCw className={`w-4 h-4 ${loading ? 'animate-spin' : ''}`} />
            </button>
            <button
              type="button"
              onClick={onClose}
              title="关闭"
              aria-label="关闭"
              className="p-1.5 rounded hover:bg-slate-200 text-black cursor-pointer"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        <div className="px-3.5 py-2 bg-violet-50/70 border-b border-violet-200 text-[12.5px] text-slate-800 space-y-1">
          {displayFileName && (
            <div className="font-semibold text-violet-950 truncate" title={resolvedPath}>
              当前文件：{displayFileName}
            </div>
          )}
          <div>每次写入前自动备份（单文件最多 30 份，全局上限 2GB / 30 天）。恢复前会自动保存当前版本。</div>
        </div>

        {notice && (
          <div className="mx-3 mt-2.5 px-3 py-2 rounded-lg bg-emerald-50 border border-emerald-200 text-[12.5px] text-emerald-900">
            {notice}
          </div>
        )}

        {error && (
          <div className="mx-3 mt-2.5 px-3 py-2 rounded-lg bg-rose-50 border border-rose-200 text-[12.5px] text-rose-800">
            {error}
          </div>
        )}

        <div className="flex-1 overflow-y-auto p-3 space-y-2.5">
          {!loading && items.length === 0 ? (
            <div className="text-center py-10 px-4 text-[13.5px] text-slate-600 leading-relaxed">
              当前 PDF 暂无历史快照。执行批注、正文编辑、页面调整或表单填写等写入操作时会自动创建。
            </div>
          ) : (
            items.map((snap) => (
              <div
                key={snap.snapshotId}
                className="p-3 rounded-lg border border-slate-300 bg-slate-50/60 hover:border-violet-400 transition-colors space-y-2"
              >
                <div className="font-semibold text-[13.5px] text-black">{snap.description}</div>
                <div className="flex items-center justify-between text-[12px] text-slate-600">
                  <span>{new Date(snap.createdAt).toLocaleString()}</span>
                  <span>{formatBytes(snap.sizeBytes)}</span>
                </div>
                {confirmingId === snap.snapshotId ? (
                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      disabled={busyId !== null}
                      onClick={() => void handleRestore(snap)}
                      className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md bg-violet-600 text-white hover:bg-violet-700 text-[12.5px] font-medium cursor-pointer disabled:opacity-50"
                    >
                      <RotateCcw className="w-3.5 h-3.5" />
                      {busyId === snap.snapshotId ? '恢复中…' : '确认恢复'}
                    </button>
                    <button
                      type="button"
                      disabled={busyId !== null}
                      onClick={() => setConfirmingId(null)}
                      className="px-2.5 py-1 rounded-md bg-white border border-slate-300 hover:bg-slate-100 text-[12.5px] text-black cursor-pointer disabled:opacity-50"
                    >
                      取消
                    </button>
                  </div>
                ) : (
                  <button
                    type="button"
                    disabled={busyId !== null}
                    onClick={() => setConfirmingId(snap.snapshotId)}
                    className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md bg-white border border-slate-300 hover:border-violet-400 text-[12.5px] font-medium text-black cursor-pointer disabled:opacity-50"
                  >
                    <RotateCcw className="w-3.5 h-3.5 text-violet-600" />
                    {busyId === snap.snapshotId ? '恢复中…' : '恢复到此版本'}
                  </button>
                )}
              </div>
            ))
          )}
        </div>
      </div>
    </div>
  );
};
