import React, { useEffect, useRef, useState } from 'react';
import {
  Check,
  ChevronDown,
  ChevronUp,
  Crosshair,
  MessageSquareText,
  Pencil,
  Trash2,
  X,
} from 'lucide-react';
import type { PendingCommentItem } from '@gemini-office/shared';

interface PendingCommentsTrayProps {
  comments: PendingCommentItem[];
  expanded: boolean;
  onToggleExpanded: () => void;
  onUpdateComment: (id: string, nextComment: string) => void;
  onDeleteComment: (id: string) => void;
  onClearAll: () => void;
  onLocateComment?: (item: PendingCommentItem) => void;
  /** Optional ref populated with a flush function so parent can commit any active inline edit before sending */
  flushEditRef?: React.MutableRefObject<(() => PendingCommentItem[]) | null>;
}

export const PendingCommentsTray: React.FC<PendingCommentsTrayProps> = ({
  comments,
  expanded,
  onToggleExpanded,
  onUpdateComment,
  onDeleteComment,
  onClearAll,
  onLocateComment,
  flushEditRef,
}) => {
  const [editingId, setEditingId] = useState<string | null>(null);
  const [editDraft, setEditDraft] = useState('');
  const [expandedQuotes, setExpandedQuotes] = useState<Record<string, boolean>>({});
  const editTextareaRef = useRef<HTMLTextAreaElement | null>(null);
  const listEndRef = useRef<HTMLDivElement | null>(null);
  const prevCountRef = useRef(comments.length);

  // Focus textarea when entering inline edit mode
  useEffect(() => {
    if (editingId) {
      const el = editTextareaRef.current;
      if (el) {
        el.focus();
        const len = el.value.length;
        el.setSelectionRange(len, len);
      }
    }
  }, [editingId]);

  // If the item being edited was removed externally, exit edit mode
  useEffect(() => {
    if (editingId && !comments.some((c) => c.id === editingId)) {
      setEditingId(null);
      setEditDraft('');
    }
  }, [comments, editingId]);

  // Auto-scroll newest comment into view when a new comment is appended
  useEffect(() => {
    if (comments.length > prevCountRef.current && expanded) {
      listEndRef.current?.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    }
    prevCountRef.current = comments.length;
  }, [comments.length, expanded]);

  // Allow parent to flush any open inline edit synchronously before sending
  useEffect(() => {
    if (!flushEditRef) return;
    flushEditRef.current = () => {
      if (!editingId) return comments;
      const trimmed = editDraft.trim();
      if (!trimmed) {
        setEditingId(null);
        setEditDraft('');
        return comments;
      }
      const now = Date.now();
      const updated = comments.map((c) =>
        c.id === editingId ? { ...c, comment: trimmed, updatedAt: now } : c,
      );
      onUpdateComment(editingId, trimmed);
      setEditingId(null);
      setEditDraft('');
      return updated;
    };
    return () => {
      flushEditRef.current = null;
    };
  }, [flushEditRef, editingId, editDraft, comments, onUpdateComment]);

  if (comments.length === 0) return null;

  const startEdit = (item: PendingCommentItem) => {
    setEditingId(item.id);
    setEditDraft(item.comment);
  };

  const cancelEdit = () => {
    setEditingId(null);
    setEditDraft('');
  };

  const commitEdit = () => {
    if (!editingId) return;
    const trimmed = editDraft.trim();
    if (!trimmed) return;
    onUpdateComment(editingId, trimmed);
    setEditingId(null);
    setEditDraft('');
  };

  return (
    <div className="rounded-xl border border-blue-200 bg-white shadow-2xs overflow-hidden text-black">
      {/* Collapsible Header Bar */}
      <div className="px-2.5 py-1.5 bg-blue-50/70 flex items-center justify-between gap-2">
        <button
          type="button"
          onClick={onToggleExpanded}
          className="inline-flex items-center gap-1.5 min-w-0 text-[12.5px] font-semibold text-blue-800 cursor-pointer hover:underline"
          title={expanded ? '收起待发送评论列表' : '展开查看或编辑全部评论'}
        >
          <MessageSquareText className="w-3.5 h-3.5 text-blue-600 shrink-0" />
          <span className="truncate">待发送评论</span>
          <span className="shrink-0 min-w-[18px] h-[18px] px-1 rounded-full bg-blue-600 text-white text-[11px] font-bold inline-flex items-center justify-center">
            {comments.length}
          </span>
          {expanded ? (
            <ChevronDown className="w-3.5 h-3.5 text-blue-700 shrink-0" />
          ) : (
            <ChevronUp className="w-3.5 h-3.5 text-blue-700 shrink-0" />
          )}
        </button>

        <div className="flex items-center gap-2 shrink-0">
          {!expanded && (
            <span className="text-[11.5px] text-neutral-600 truncate max-w-[115px]">
              点击展开编辑
            </span>
          )}
          <button
            type="button"
            onClick={() => {
              cancelEdit();
              onClearAll();
            }}
            title="清空全部待发送评论"
            className="text-[12px] text-neutral-600 hover:text-rose-700 hover:underline cursor-pointer"
          >
            清空
          </button>
        </div>
      </div>

      {/* Expanded Comment Cards List */}
      {expanded && (
        <div className="max-h-[220px] overflow-y-auto divide-y divide-slate-200/80 bg-white">
          {comments.map((item, idx) => {
            const isEditing = editingId === item.id;
            const quoteExpanded = Boolean(expandedQuotes[item.id]);
            const canLocate =
              Boolean(onLocateComment) &&
              (item.host === 'word' || item.host === 'excel' || item.host === 'pdf');

            return (
              <div key={item.id} className="px-2.5 py-2 space-y-1.5">
                {/* Item Header: #index + locate/edit/delete actions */}
                <div className="flex items-center justify-between gap-1.5">
                  <span className="shrink-0 px-1.5 py-0.2 rounded bg-blue-50 border border-blue-200 text-blue-700 text-[11px] font-semibold">
                    #{idx + 1}
                  </span>

                  <div className="flex items-center gap-0.5 shrink-0">
                    {canLocate && (
                      <button
                        type="button"
                        onClick={() => onLocateComment?.(item)}
                        title="定位到文档中的对应内容"
                        className="p-1 rounded text-neutral-600 hover:text-blue-700 hover:bg-blue-50 cursor-pointer"
                      >
                        <Crosshair className="w-3.5 h-3.5" />
                      </button>
                    )}
                    {!isEditing && (
                      <button
                        type="button"
                        onClick={() => startEdit(item)}
                        title="编辑此条评论"
                        className="p-1 rounded text-neutral-600 hover:text-blue-700 hover:bg-blue-50 cursor-pointer"
                      >
                        <Pencil className="w-3.5 h-3.5" />
                      </button>
                    )}
                    <button
                      type="button"
                      onClick={() => {
                        if (isEditing) cancelEdit();
                        onDeleteComment(item.id);
                      }}
                      title="删除此条评论"
                      className="p-1 rounded text-neutral-600 hover:text-rose-700 hover:bg-rose-50 cursor-pointer"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  </div>
                </div>

                {/* Anchored Document Excerpt */}
                {item.quotedText && (
                  <div
                    onClick={() =>
                      setExpandedQuotes((prev) => ({
                        ...prev,
                        [item.id]: !prev[item.id],
                      }))
                    }
                    className={`border-l-2 border-slate-300 bg-slate-50/90 rounded-r px-2 py-1 text-[12px] text-neutral-700 leading-snug whitespace-pre-wrap break-words cursor-pointer ${
                      quoteExpanded ? 'max-h-28 overflow-y-auto' : 'line-clamp-2'
                    }`}
                  >
                    {item.quotedText}
                  </div>
                )}

                {/* Comment Body or Inline Editor */}
                {isEditing ? (
                  <div className="space-y-1.5">
                    <textarea
                      ref={editTextareaRef}
                      rows={2}
                      value={editDraft}
                      onChange={(e) => setEditDraft(e.target.value)}
                      onKeyDown={(e) => {
                        if (e.key === 'Escape') {
                          e.preventDefault();
                          cancelEdit();
                        } else if (e.key === 'Enter' && (!e.shiftKey || e.ctrlKey || e.metaKey)) {
                          e.preventDefault();
                          commitEdit();
                        }
                      }}
                      placeholder="修改你的评论意见..."
                      className="w-full px-2 py-1.5 rounded-lg border border-blue-400 ring-2 ring-blue-100 bg-white text-[13px] text-black focus:outline-none resize-y"
                    />
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-[11px] text-neutral-500">
                        Enter 保存 · Shift+Enter 换行
                      </span>
                      <div className="flex items-center gap-1">
                        <button
                          type="button"
                          onClick={cancelEdit}
                          className="inline-flex items-center gap-0.5 px-2 py-0.5 rounded-md border border-slate-300 bg-white hover:bg-slate-100 text-[12px] text-black cursor-pointer"
                        >
                          <X className="w-3 h-3" />
                          <span>取消</span>
                        </button>
                        <button
                          type="button"
                          onClick={commitEdit}
                          disabled={!editDraft.trim()}
                          className="inline-flex items-center gap-0.5 px-2.5 py-0.5 rounded-md bg-blue-600 hover:bg-blue-700 disabled:bg-slate-300 text-white text-[12px] font-medium cursor-pointer"
                        >
                          <Check className="w-3 h-3" />
                          <span>保存</span>
                        </button>
                      </div>
                    </div>
                  </div>
                ) : (
                  <div
                    onClick={() => startEdit(item)}
                    className="text-[13px] text-black leading-snug whitespace-pre-wrap break-words rounded-md px-1.5 py-1 -mx-1.5 hover:bg-blue-50/70 transition-colors cursor-text"
                  >
                    {item.comment}
                  </div>
                )}
              </div>
            );
          })}
          <div ref={listEndRef} />
        </div>
      )}
    </div>
  );
};
