import React, { useEffect, useMemo, useState } from 'react';
import {
  FileText,
  FolderOpen,
  History,
  Loader2,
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
  onOpenSettings,
  onClose,
}) => {
  const [scope, setScope] = useState<'all' | 'host'>('host');
  const [query, setQuery] = useState('');
  const [openingId, setOpeningId] = useState<string | null>(null);
  const [deletingId, setDeletingId] = useState<string | null>(null);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        onClose();
      }
    };
    document.addEventListener('keydown', onKeyDown);
    return () => document.removeEventListener('keydown', onKeyDown);
  }, [onClose]);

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

  const handleOpen = async (id: string) => {
    setOpeningId(id);
    try {
      await onSelect(id);
    } finally {
      setOpeningId(null);
    }
  };

  const handleDelete = async (e: React.MouseEvent, id: string) => {
    e.stopPropagation();
    setDeletingId(id);
    try {
      await onDelete(id);
    } finally {
      setDeletingId(null);
    }
  };

  return (
    <div
      className="fixed inset-0 z-40 bg-slate-900/35 flex justify-end text-black"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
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
              disabled={loading}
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
              title="关闭"
              className="p-1 rounded-md hover:bg-slate-200 text-black cursor-pointer"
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
            <div className="inline-flex rounded-md bg-slate-100 p-0.5 border border-slate-200 text-[11.5px]">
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
            <span className="text-[11.5px] text-slate-500">{filtered.length} 条记录</span>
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
              const isOpening = openingId === item.id;
              const isDeleting = deletingId === item.id;
              return (
                <div
                  key={item.id}
                  role="button"
                  tabIndex={0}
                  onClick={() => void handleOpen(item.id)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter' || e.key === ' ') {
                      e.preventDefault();
                      void handleOpen(item.id);
                    }
                  }}
                  title={item.title}
                  className={`p-2.5 rounded-lg border transition-colors cursor-pointer space-y-1.5 ${
                    isActive
                      ? 'border-blue-400 bg-blue-50/60'
                      : 'border-slate-200 bg-slate-50/50 hover:border-blue-300 hover:bg-white'
                  }`}
                >
                  <div className="flex items-start justify-between gap-2">
                    <div className="text-[12.5px] font-medium text-black leading-snug line-clamp-2 min-w-0 flex-1">
                      {item.title}
                    </div>
                    <button
                      type="button"
                      onClick={(e) => void handleDelete(e, item.id)}
                      disabled={isDeleting || isOpening}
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

                  <div className="flex items-center justify-between gap-2 text-[11px] text-slate-500">
                    <div className="flex items-center gap-1.5 min-w-0">
                      <HostBadge host={item.host} />
                      <span>{item.messageCount} 条</span>
                      {item.model && (
                        <span className="truncate max-w-[115px]" title={item.model}>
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
            onClick={() => {
              onClose();
              onOpenSettings();
            }}
            className="shrink-0 text-blue-700 hover:underline font-medium cursor-pointer"
          >
            更改
          </button>
        </div>
      </div>
    </div>
  );
};
