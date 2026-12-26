import React, { useEffect, useMemo, useState } from 'react';
import {
  Check,
  FileText,
  FolderOpen,
  History,
  Loader2,
  Minus,
  Presentation,
  RefreshCw,
  Search,
  Table2,
  Trash2,
  X,
} from 'lucide-react';
import type { ConversationSummary, OfficeHostType } from '@gemini-office/shared';

interface HistoryDrawerProps {
  host: OfficeHostType;
  items: ConversationSummary[];
  storageDir: string;
  activeConversationId: string | null;
  loading: boolean;
  error: string | null;
  onRefresh: () => Promise<void>;
  onSelect: (id: string) => Promise<void>;
  onDelete: (id: string) => Promise<void>;
  onDeleteMany: (ids: string[]) => Promise<void>;
  onOpenSettings: () => void;
  onClose: () => void;
}

function HostBadge({ host }: { host: OfficeHostType }) {
  if (host === 'word') {
    return (
      <span className="inline-flex items-center gap-0.5 px-1.5 py-px rounded text-[11px] bg-blue-50 text-black border border-blue-200 shrink-0">
        <FileText className="w-3 h-3 text-blue-600" /> Word
      </span>
    );
  }
  if (host === 'excel') {
    return (
      <span className="inline-flex items-center gap-0.5 px-1.5 py-px rounded text-[11px] bg-emerald-50 text-black border border-emerald-200 shrink-0">
        <Table2 className="w-3 h-3 text-emerald-600" /> Excel
      </span>
    );
  }
  if (host === 'powerpoint') {
    return (
      <span className="inline-flex items-center gap-0.5 px-1.5 py-px rounded text-[11px] bg-orange-50 text-black border border-orange-200 shrink-0">
        <Presentation className="w-3 h-3 text-orange-600" /> PPT
      </span>
    );
  }
  if (host === 'pdf') {
    return (
      <span className="inline-flex items-center gap-0.5 px-1.5 py-px rounded text-[11px] bg-violet-50 text-black border border-violet-200 shrink-0">
        <FileText className="w-3 h-3 text-violet-600" /> PDF
      </span>
    );
  }
  return (
    <span className="inline-flex items-center px-1.5 py-px rounded text-[11px] bg-slate-100 text-slate-700 shrink-0">
      浏览器
    </span>
  );
}

function formatRelativeTime(ts: number): string {
  const d = new Date(ts);
  const now = new Date();
  const timeStr = `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
  const isSameDay =
    d.getFullYear() === now.getFullYear() &&
    d.getMonth() === now.getMonth() &&
    d.getDate() === now.getDate();
  if (isSameDay) return `今天 ${timeStr}`;

  const yesterday = new Date(now);
  yesterday.setDate(now.getDate() - 1);
  const isYesterday =
    d.getFullYear() === yesterday.getFullYear() &&
    d.getMonth() === yesterday.getMonth() &&
    d.getDate() === yesterday.getDate();
  if (isYesterday) return `昨天 ${timeStr}`;

  if (d.getFullYear() === now.getFullYear()) {
    return `${String(d.getMonth() + 1).padStart(2, '0')}/${String(d.getDate()).padStart(2, '0')} ${timeStr}`;
  }
  return `${d.getFullYear()}/${String(d.getMonth() + 1).padStart(2, '0')}/${String(d.getDate()).padStart(2, '0')}`;
}

export const HistoryDrawer: React.FC<HistoryDrawerProps> = ({
  host,
  items,
  storageDir,
  activeConversationId,
  loading,
  error,
  onRefresh,
  onSelect,
  onDelete,
  onDeleteMany,
  onOpenSettings,
  onClose,
}) => {
  const [scope, setScope] = useState<'all' | 'host'>(() =>
    host === 'browser' ? 'all' : 'host',
  );
  const [query, setQuery] = useState('');
  const [openingId, setOpeningId] = useState<string | null>(null);
  const [deletingId, setDeletingId] = useState<string | null>(null);
  const [selectedIds, setSelectedIds] = useState<Set<string>>(() => new Set());
  const [confirmingBatchDelete, setConfirmingBatchDelete] = useState(false);
  const [batchDeleting, setBatchDeleting] = useState(false);

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    return items.filter((item) => {
      if (scope === 'host' && item.host !== host) return false;
      if (
        q &&
        !item.title.toLowerCase().includes(q) &&
        !(item.model || '').toLowerCase().includes(q)
      ) {
        return false;
      }
      return true;
    });
  }, [items, scope, host, query]);

  const selectedVisibleIds = useMemo(
    () => filtered.filter((item) => selectedIds.has(item.id)).map((item) => item.id),
    [filtered, selectedIds],
  );
  const hasVisibleSelection = selectedVisibleIds.length > 0;
  const allVisibleSelected =
    filtered.length > 0 && selectedVisibleIds.length === filtered.length;
  const someVisibleSelected =
    selectedVisibleIds.length > 0 && selectedVisibleIds.length < filtered.length;

  useEffect(() => {
    const validIds = new Set(items.map((item) => item.id));
    setSelectedIds((prev) => {
      let changed = false;
      const next = new Set<string>();
      for (const id of prev) {
        if (validIds.has(id)) {
          next.add(id);
        } else {
          changed = true;
        }
      }
      return changed ? next : prev;
    });
  }, [items]);

  useEffect(() => {
    if (!batchDeleting) {
      setConfirmingBatchDelete(false);
    }
  }, [scope, query, selectedVisibleIds.length, batchDeleting]);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        if (batchDeleting) return;
        if (confirmingBatchDelete) {
          setConfirmingBatchDelete(false);
        } else if (hasVisibleSelection) {
          setSelectedIds(new Set());
        } else {
          onClose();
        }
      }
    };
    document.addEventListener('keydown', onKeyDown);
    return () => document.removeEventListener('keydown', onKeyDown);
  }, [batchDeleting, confirmingBatchDelete, hasVisibleSelection, onClose]);

  const toggleSelect = (id: string) => {
    if (batchDeleting) return;
    setSelectedIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) {
        next.delete(id);
      } else {
        next.add(id);
      }
      return next;
    });
  };

  const handleToggleSelectAll = () => {
    if (batchDeleting || filtered.length === 0) return;
    setSelectedIds((prev) => {
      const next = new Set(prev);
      if (allVisibleSelected) {
        for (const item of filtered) next.delete(item.id);
      } else {
        for (const item of filtered) next.add(item.id);
      }
      return next;
    });
  };

  const handleClearSelection = () => {
    if (batchDeleting) return;
    setSelectedIds(new Set());
    setConfirmingBatchDelete(false);
  };

  const handleOpen = async (id: string) => {
    if (batchDeleting) return;
    setOpeningId(id);
    try {
      await onSelect(id);
    } finally {
      setOpeningId(null);
    }
  };

  const handleDelete = async (e: React.MouseEvent, id: string) => {
    e.stopPropagation();
    if (batchDeleting) return;
    setDeletingId(id);
    try {
      await onDelete(id);
    } finally {
      setDeletingId(null);
    }
  };

  const handleBatchDelete = async () => {
    if (selectedVisibleIds.length === 0 || batchDeleting) return;
    setBatchDeleting(true);
    try {
      await onDeleteMany(selectedVisibleIds);
    } finally {
      setBatchDeleting(false);
      setConfirmingBatchDelete(false);
    }
  };

  return (
    <div
      className="fixed inset-0 z-40 bg-slate-900/35 flex justify-end text-black"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget && !batchDeleting) onClose();
      }}
    >
      <div className="w-full max-w-[360px] h-full bg-white shadow-xl border-l border-slate-300 flex flex-col">
        {/* Header */}
        <div className="px-3.5 py-2.5 border-b border-slate-200 bg-slate-50 flex items-center justify-between gap-2">
          <div className="flex items-center gap-1.5 font-semibold text-black text-[13.5px]">
            <History className="w-4 h-4 text-blue-600" />
            <span>历史对话</span>
          </div>
          <div className="flex items-center gap-0.5">
            <button
              type="button"
              onClick={() => void onRefresh()}
              disabled={loading || batchDeleting}
              title="刷新历史对话"
              className="p-1 rounded-md hover:bg-slate-200 text-black cursor-pointer disabled:opacity-50"
            >
              {loading ? (
                <Loader2 className="w-4 h-4 animate-spin" />
              ) : (
                <RefreshCw className="w-4 h-4" />
              )}
            </button>
            <button
              type="button"
              onClick={onClose}
              disabled={batchDeleting}
              title="关闭"
              className="p-1 rounded-md hover:bg-slate-200 text-black cursor-pointer disabled:opacity-50"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        {/* Search + Scope Filter */}
        <div className="px-3 py-2 border-b border-slate-200 bg-white space-y-2">
          <div className="relative flex items-center">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 pointer-events-none" />
            <input
              type="text"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
              placeholder="搜索历史对话或模型…"
              className="w-full rounded-md border border-slate-300 bg-white pl-8 pr-7 py-1 text-[12.5px] leading-[18px] text-black placeholder:text-slate-400 focus:outline-none focus:border-blue-500"
            />
            {query && (
              <button
                type="button"
                onClick={() => setQuery('')}
                title="清空搜索"
                className="absolute right-1.5 p-0.5 rounded text-slate-400 hover:text-black cursor-pointer"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            )}
          </div>

          <div className="flex items-center justify-between gap-2">
            <div className="inline-flex rounded-md bg-slate-100 p-0.5 border border-slate-200 text-[11.5px] shrink-0">
              <button
                type="button"
                onClick={() => setScope('host')}
                className={`px-2 py-0.5 rounded cursor-pointer transition-colors ${
                  scope === 'host'
                    ? 'bg-white text-black font-medium shadow-xs'
                    : 'text-slate-600 hover:text-black'
                }`}
              >
                当前应用
              </button>
              <button
                type="button"
                onClick={() => setScope('all')}
                className={`px-2 py-0.5 rounded cursor-pointer transition-colors ${
                  scope === 'all'
                    ? 'bg-white text-black font-medium shadow-xs'
                    : 'text-slate-600 hover:text-black'
                }`}
              >
                全部
              </button>
            </div>
            <div className="flex items-center gap-2 text-[11.5px] text-slate-500 shrink-0">
              {filtered.length > 0 && (
                <button
                  type="button"
                  role="checkbox"
                  aria-checked={
                    allVisibleSelected ? 'true' : someVisibleSelected ? 'mixed' : 'false'
                  }
                  onClick={handleToggleSelectAll}
                  disabled={batchDeleting}
                  className="inline-flex items-center gap-1 text-slate-700 hover:text-blue-700 cursor-pointer disabled:opacity-50"
                >
                  <span
                    className={`w-3.5 h-3.5 rounded-[4px] border flex items-center justify-center transition-colors ${
                      allVisibleSelected || someVisibleSelected
                        ? 'bg-blue-600 border-blue-600 text-white'
                        : 'bg-white border-slate-300'
                    }`}
                  >
                    {allVisibleSelected ? (
                      <Check className="w-2.5 h-2.5 stroke-[3]" />
                    ) : someVisibleSelected ? (
                      <Minus className="w-2.5 h-2.5 stroke-[3]" />
                    ) : null}
                  </span>
                  <span>全选</span>
                </button>
              )}
              <span>{filtered.length > 0 ? `${filtered.length} 条` : '0 条记录'}</span>
            </div>
          </div>
        </div>

        {/* List */}
        <div className="flex-1 overflow-y-auto p-2.5 space-y-1.5">
          {error && (
            <div className="px-2.5 py-1.5 rounded-md bg-rose-50 border border-rose-200 text-[12px] text-rose-800 break-words">
              {error}
            </div>
          )}

          {loading && items.length === 0 ? (
            <div className="py-10 flex items-center justify-center gap-1.5 text-[12.5px] text-slate-500">
              <Loader2 className="w-4 h-4 animate-spin" />
              加载中…
            </div>
          ) : filtered.length === 0 ? (
            <div className="py-10 px-4 text-center text-[12.5px] text-slate-500 leading-relaxed">
              {query.trim()
                ? '没有找到匹配的历史对话'
                : '暂无历史对话。每次发送消息并完成后会自动保存到本机。'}
            </div>
          ) : (
            filtered.map((item) => {
              const isActive = item.id === activeConversationId;
              const isSelected = selectedIds.has(item.id);
              const isOpening = openingId === item.id;
              const isDeleting = deletingId === item.id;
              return (
                <div
                  key={item.id}
                  role="button"
                  tabIndex={0}
                  onClick={() => {
                    if (batchDeleting) return;
                    if (hasVisibleSelection) {
                      toggleSelect(item.id);
                    } else {
                      void handleOpen(item.id);
                    }
                  }}
                  onKeyDown={(e) => {
                    if (e.target !== e.currentTarget) return;
                    if (e.key === 'Enter' || e.key === ' ') {
                      e.preventDefault();
                      if (batchDeleting) return;
                      if (hasVisibleSelection) {
                        toggleSelect(item.id);
                      } else {
                        void handleOpen(item.id);
                      }
                    }
                  }}
                  title={item.title}
                  className={`p-2.5 rounded-lg border transition-colors cursor-pointer space-y-1.5 ${
                    isSelected
                      ? 'border-blue-500 bg-blue-50/80 ring-1 ring-blue-500/20'
                      : isActive
                        ? 'border-blue-400 bg-blue-50/45'
                        : 'border-slate-200 bg-slate-50/50 hover:border-blue-300 hover:bg-white'
                  }`}
                >
                  <div className="flex items-start justify-between gap-2">
                    <div className="flex items-start gap-2 min-w-0 flex-1">
                      <button
                        type="button"
                        role="checkbox"
                        aria-checked={isSelected}
                        aria-label={`选择对话：${item.title}`}
                        disabled={batchDeleting || isDeleting || isOpening}
                        onClick={(e) => {
                          e.stopPropagation();
                          toggleSelect(item.id);
                        }}
                        className="p-1 -m-1 mt-[-2px] shrink-0 cursor-pointer disabled:opacity-40"
                      >
                        <span
                          className={`w-4 h-4 rounded-[4px] border flex items-center justify-center transition-colors ${
                            isSelected
                              ? 'bg-blue-600 border-blue-600 text-white'
                              : 'bg-white border-slate-300 hover:border-blue-400'
                          }`}
                        >
                          {isSelected && <Check className="w-3 h-3 stroke-[3]" />}
                        </span>
                      </button>
                      <div className="text-[12.5px] font-medium text-black leading-snug line-clamp-2 min-w-0 flex-1">
                        {item.title}
                      </div>
                    </div>
                    <button
                      type="button"
                      onClick={(e) => void handleDelete(e, item.id)}
                      disabled={isDeleting || isOpening || batchDeleting}
                      title="删除这条对话"
                      className="p-1 rounded text-slate-400 hover:text-rose-700 hover:bg-rose-50 cursor-pointer shrink-0 disabled:opacity-40"
                    >
                      {isDeleting ? (
                        <Loader2 className="w-3.5 h-3.5 animate-spin" />
                      ) : (
                        <Trash2 className="w-3.5 h-3.5" />
                      )}
                    </button>
                  </div>

                  <div className="flex items-center justify-between gap-2 pl-6 text-[11px] text-slate-500">
                    <div className="flex items-center gap-1.5 min-w-0">
                      <HostBadge host={item.host} />
                      <span>{item.messageCount} 条</span>
                      {item.model && (
                        <span className="truncate max-w-[100px]" title={item.model}>
                          {item.model}
                        </span>
                      )}
                    </div>
                    <span className="shrink-0">
                      {isOpening ? '载入中…' : formatRelativeTime(item.updatedAt)}
                    </span>
                  </div>
                </div>
              );
            })
          )}
        </div>

        {/* Batch Delete Bar */}
        {hasVisibleSelection && (
          <div
            className={`px-3 py-2 border-t flex items-center justify-between gap-2 text-[12px] ${
              confirmingBatchDelete
                ? 'bg-rose-50 border-rose-200'
                : 'bg-blue-50 border-blue-200'
            }`}
          >
            <span
              className={`min-w-0 truncate ${
                confirmingBatchDelete ? 'text-rose-800 font-medium' : 'text-slate-700'
              }`}
            >
              {confirmingBatchDelete
                ? `确认删除 ${selectedVisibleIds.length} 条对话？`
                : `已选 ${selectedVisibleIds.length}${
                    selectedVisibleIds.length < filtered.length ? ` / ${filtered.length}` : ''
                  } 条`}
            </span>
            <div className="flex items-center gap-1.5 shrink-0">
              <button
                type="button"
                disabled={batchDeleting}
                onClick={() => {
                  if (confirmingBatchDelete) {
                    setConfirmingBatchDelete(false);
                  } else {
                    handleClearSelection();
                  }
                }}
                className="px-2 py-1 rounded text-slate-600 hover:text-black hover:bg-white/70 cursor-pointer disabled:opacity-50"
              >
                取消
              </button>
              {confirmingBatchDelete ? (
                <button
                  type="button"
                  disabled={batchDeleting}
                  onClick={() => void handleBatchDelete()}
                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md bg-rose-600 hover:bg-rose-700 text-white font-medium cursor-pointer disabled:opacity-60"
                >
                  {batchDeleting ? (
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  ) : (
                    <Trash2 className="w-3.5 h-3.5" />
                  )}
                  <span>{batchDeleting ? '删除中…' : '确认删除'}</span>
                </button>
              ) : (
                <button
                  type="button"
                  onClick={() => setConfirmingBatchDelete(true)}
                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md bg-rose-600 hover:bg-rose-700 text-white font-medium cursor-pointer"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                  <span>删除</span>
                </button>
              )}
            </div>
          </div>
        )}

        {/* Footer showing active local storage path */}
        <div className="px-3 py-2 border-t border-slate-200 bg-slate-50 flex items-center justify-between gap-2 text-[11.5px]">
          <div
            className="flex items-center gap-1 min-w-0 text-slate-500"
            title={storageDir || '默认 ~/.gemini-office/conversations'}
          >
            <FolderOpen className="w-3.5 h-3.5 shrink-0" />
            <span className="truncate">{storageDir || '~/.gemini-office/conversations'}</span>
          </div>
          <button
            type="button"
            disabled={batchDeleting}
            onClick={() => {
              onClose();
              onOpenSettings();
            }}
            className="shrink-0 text-blue-700 hover:underline font-medium cursor-pointer disabled:opacity-50"
          >
            更改
          </button>
        </div>
      </div>
    </div>
  );
};
