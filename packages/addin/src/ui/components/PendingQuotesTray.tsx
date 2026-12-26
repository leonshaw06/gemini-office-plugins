import React, { useEffect, useRef, useState } from 'react';
import {
  ChevronDown,
  ChevronRight,
  ChevronUp,
  Crosshair,
  MapPin,
  Quote,
  Trash2,
  X,
} from 'lucide-react';
import type { ComposerSegment, PendingQuoteItem } from '@gemini-office/shared';

export const CHAT_QUOTE_SOURCE = 'chat:quote';

export function isChatQuote(item: PendingQuoteItem): boolean {
  return item.source === CHAT_QUOTE_SOURCE;
}

function summarizeQuoteText(text: string): string {
  const singleLine = text.replace(/\s+/g, ' ').trim();
  return singleLine || 'Quote';
}

function canLocateQuote(item: PendingQuoteItem, hasHandler: boolean): boolean {
  if (!hasHandler || isChatQuote(item)) return false;
  if (item.host === 'word') {
    return !/^word:(inline|shape):/.test(item.source);
  }
  if (item.host === 'excel') {
    return !/^excel:visual:/.test(item.source);
  }
  if (item.host === 'powerpoint' && /^ppt:slide:\d+/.test(item.source)) return true;
  if (item.host === 'pdf' && /^pdf:page:\d+/.test(item.source)) return true;
  return false;
}

interface MessageInlineSegmentsProps {
  segments: ComposerSegment[];
  quotes: PendingQuoteItem[];
}

/**
 * Renders sent user prose interleaved with clickable Antigravity-style inline quote chips.
 */
export const MessageInlineSegments: React.FC<MessageInlineSegmentsProps> = ({
  segments,
  quotes,
}) => {
  const [expandedId, setExpandedId] = useState<string | null>(null);
  const quoteById = new Map(quotes.map((q) => [q.id, q]));
  const expandedQuote = expandedId ? quoteById.get(expandedId) : undefined;

  return (
    <div className="space-y-1.5">
      <div className="whitespace-pre-wrap break-words leading-relaxed">
        {segments.map((seg, idx) => {
          if (seg.type === 'text') {
            return <React.Fragment key={`t_${idx}`}>{seg.text}</React.Fragment>;
          }
          const q = quoteById.get(seg.quoteId);
          if (!q) return null;
          const isOpen = expandedId === q.id;
          return (
            <button
              key={`q_${q.id}_${idx}`}
              type="button"
              onClick={() => setExpandedId(isOpen ? null : q.id)}
              title={`${q.text}\n（点击${isOpen ? '收起' : '展开'}完整引用）`}
              className={`inline-flex items-center gap-1 max-w-[210px] mx-0.5 align-baseline rounded-md border px-1.5 py-px text-[12px] leading-[18px] transition-colors cursor-pointer ${
                isOpen
                  ? 'bg-white/25 border-white/50 text-white'
                  : 'bg-white/15 hover:bg-white/22 border-white/25 text-white/95'
              }`}
            >
              <Quote className="w-3 h-3 text-white/85 shrink-0" />
              <span className="truncate font-medium">{summarizeQuoteText(q.text)}</span>
            </button>
          );
        })}
      </div>

      {expandedQuote && (
        <div className="rounded-md bg-white/12 border-l-2 border-white/75 px-2 py-1 text-[12px] leading-snug text-white/95 whitespace-pre-wrap break-words max-h-28 overflow-y-auto">
          {expandedQuote.text}
        </div>
      )}
    </div>
  );
};

interface PendingQuotesTrayProps {
  quotes: PendingQuoteItem[];
  expanded: boolean;
  onToggleExpanded: () => void;
  onDeleteQuote: (id: string) => void;
  onClearAll: () => void;
  onLocateQuote?: (item: PendingQuoteItem) => void;
}

export const PendingQuotesTray: React.FC<PendingQuotesTrayProps> = ({
  quotes,
  expanded,
  onToggleExpanded,
  onDeleteQuote,
  onClearAll,
  onLocateQuote,
}) => {
  const [expandedTextIds, setExpandedTextIds] = useState<Record<string, boolean>>({});
  const listEndRef = useRef<HTMLDivElement | null>(null);
  const prevCountRef = useRef(quotes.length);

  // Auto-scroll newest quote into view when appended while the multi-quote tray is expanded
  useEffect(() => {
    if (quotes.length > prevCountRef.current && quotes.length >= 2 && expanded) {
      listEndRef.current?.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    }
    prevCountRef.current = quotes.length;
  }, [quotes.length, expanded]);

  if (quotes.length === 0) return null;

  const toggleItemText = (id: string) => {
    setExpandedTextIds((prev) => ({ ...prev, [id]: !prev[id] }));
  };

  // Single quote: display directly with location info at top and one-click remove
  if (quotes.length === 1) {
    const item = quotes[0]!;
    const locLabel = item.label || item.source || '当前选区';
    const canLocate = canLocateQuote(item, Boolean(onLocateQuote));
    const textExpanded = Boolean(expandedTextIds[item.id]);

    return (
      <div className="rounded-xl border border-slate-200 border-l-[3px] border-l-blue-500 bg-white shadow-2xs overflow-hidden text-black">
        {/* Top Location Bar */}
        <div className="px-2.5 py-1.5 bg-slate-50/90 border-b border-slate-200/70 flex items-center justify-between gap-1.5">
          <div className="flex items-center gap-1.5 min-w-0 flex-1">
            <Quote className="w-3.5 h-3.5 text-blue-600 shrink-0" />
            <MapPin className="w-3 h-3 text-slate-500 shrink-0" />
            {canLocate ? (
              <button
                type="button"
                onClick={() => onLocateQuote?.(item)}
                title={`${locLabel}（点击定位到文档）`}
                className="min-w-0 truncate text-left text-[12px] font-medium text-slate-800 hover:text-blue-700 hover:underline cursor-pointer"
              >
                {locLabel}
              </button>
            ) : (
              <span
                title={locLabel}
                className="min-w-0 truncate text-[12px] font-medium text-slate-800"
              >
                {locLabel}
              </span>
            )}
          </div>

          <div className="flex items-center gap-0.5 shrink-0">
            {canLocate && (
              <button
                type="button"
                onClick={() => onLocateQuote?.(item)}
                title="定位到文档中的对应位置"
                className="p-0.5 rounded text-neutral-600 hover:text-blue-700 hover:bg-blue-50 cursor-pointer"
              >
                <Crosshair className="w-3.5 h-3.5" />
              </button>
            )}
            <button
              type="button"
              onClick={() => onDeleteQuote(item.id)}
              title="移除此条引用"
              className="p-0.5 rounded text-neutral-600 hover:text-rose-700 hover:bg-rose-50 cursor-pointer"
            >
              <X className="w-3.5 h-3.5" />
            </button>
          </div>
        </div>

        {/* Quoted Content Excerpt */}
        <div className="px-2.5 py-1.5 bg-white">
          <div
            onClick={() => toggleItemText(item.id)}
            title={textExpanded ? '点击收起文本' : '点击展开完整引用文本'}
            className={`text-[12.5px] text-neutral-800 leading-snug whitespace-pre-wrap break-words cursor-pointer ${
              textExpanded ? 'max-h-32 overflow-y-auto' : 'line-clamp-2'
            }`}
          >
            {item.text}
          </div>
        </div>
      </div>
    );
  }

  // Multiple quotes (>= 2): collapsed by default with count badge, expand toggle, per-item delete & clear all
  return (
    <div className="rounded-xl border border-slate-200 bg-white shadow-2xs overflow-hidden text-black">
      {/* Collapsible Header Bar */}
      <div className="px-2.5 py-1.5 bg-slate-50/90 flex items-center justify-between gap-2">
        <button
          type="button"
          onClick={onToggleExpanded}
          className="inline-flex items-center gap-1.5 min-w-0 text-[12.5px] font-semibold text-slate-800 cursor-pointer hover:text-blue-700"
          title={expanded ? '收起已引用内容列表' : '展开查看或管理全部引用'}
        >
          <Quote className="w-3.5 h-3.5 text-blue-600 shrink-0" />
          <span className="truncate">已引用内容</span>
          <span className="shrink-0 min-w-[18px] h-[18px] px-1 rounded-full bg-blue-600 text-white text-[11px] font-bold inline-flex items-center justify-center">
            {quotes.length}
          </span>
          {expanded ? (
            <ChevronDown className="w-3.5 h-3.5 text-slate-600 shrink-0" />
          ) : (
            <ChevronUp className="w-3.5 h-3.5 text-slate-600 shrink-0" />
          )}
        </button>

        <div className="flex items-center gap-2 shrink-0">
          {!expanded && (
            <button
              type="button"
              onClick={onToggleExpanded}
              className="text-[11.5px] text-neutral-600 hover:text-blue-700 hover:underline truncate max-w-[110px] cursor-pointer"
            >
              点击展开查看
            </button>
          )}
          <button
            type="button"
            onClick={onClearAll}
            title="清空全部引用"
            className="text-[12px] text-neutral-600 hover:text-rose-700 hover:underline cursor-pointer"
          >
            清空
          </button>
        </div>
      </div>

      {/* Expanded Quotes List */}
      {expanded && (
        <div className="max-h-[220px] overflow-y-auto divide-y divide-slate-200/80 bg-white border-t border-slate-200/70">
          {quotes.map((item, idx) => {
            const locLabel = item.label || item.source || '当前选区';
            const canLocate = canLocateQuote(item, Boolean(onLocateQuote));
            const textExpanded = Boolean(expandedTextIds[item.id]);

            return (
              <div key={item.id} className="px-2.5 py-2 space-y-1.5">
                {/* Item Header: #index + in-file location + locate/delete actions */}
                <div className="flex items-center justify-between gap-1.5">
                  <div className="flex items-center gap-1.5 min-w-0 flex-1">
                    <span className="shrink-0 px-1.5 rounded bg-blue-50 border border-blue-200 text-blue-700 text-[11px] font-semibold">
                      #{idx + 1}
                    </span>
                    <MapPin className="w-3 h-3 text-slate-500 shrink-0" />
                    {canLocate ? (
                      <button
                        type="button"
                        onClick={() => onLocateQuote?.(item)}
                        title={`${locLabel}（点击定位到文档）`}
                        className="min-w-0 truncate text-left text-[12px] font-medium text-slate-700 hover:text-blue-700 hover:underline cursor-pointer"
                      >
                        {locLabel}
                      </button>
                    ) : (
                      <span
                        title={locLabel}
                        className="min-w-0 truncate text-[12px] font-medium text-slate-700"
                      >
                        {locLabel}
                      </span>
                    )}
                  </div>

                  <div className="flex items-center gap-0.5 shrink-0">
                    {canLocate && (
                      <button
                        type="button"
                        onClick={() => onLocateQuote?.(item)}
                        title="定位到文档中的对应位置"
                        className="p-1 rounded text-neutral-600 hover:text-blue-700 hover:bg-blue-50 cursor-pointer"
                      >
                        <Crosshair className="w-3.5 h-3.5" />
                      </button>
                    )}
                    <button
                      type="button"
                      onClick={() => onDeleteQuote(item.id)}
                      title="删除此条引用"
                      className="p-1 rounded text-neutral-600 hover:text-rose-700 hover:bg-rose-50 cursor-pointer"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  </div>
                </div>

                {/* Quoted Text Body */}
                <div
                  onClick={() => toggleItemText(item.id)}
                  title={textExpanded ? '点击收起文本' : '点击展开完整引用文本'}
                  className={`border-l-2 border-blue-400/80 bg-slate-50/90 rounded-r px-2 py-1 text-[12px] text-neutral-800 leading-snug whitespace-pre-wrap break-words cursor-pointer ${
                    textExpanded ? 'max-h-28 overflow-y-auto' : 'line-clamp-2'
                  }`}
                >
                  {item.text}
                </div>
              </div>
            );
          })}
          <div ref={listEndRef} />
        </div>
      )}
    </div>
  );
};

interface MessageQuotesBlockProps {
  quotes: PendingQuoteItem[];
  onLocateQuote?: (item: PendingQuoteItem) => void;
}

export const MessageQuotesBlock: React.FC<MessageQuotesBlockProps> = ({
  quotes,
  onLocateQuote,
}) => {
  const [expanded, setExpanded] = useState(false);
  const [expandedChatQuoteId, setExpandedChatQuoteId] = useState<string | null>(null);

  if (quotes.length === 0) return null;

  const chatQuotes = quotes.filter(isChatQuote);
  const docQuotes = quotes.filter((q) => !isChatQuote(q));
  const activeChatQuote = expandedChatQuoteId
    ? chatQuotes.find((q) => q.id === expandedChatQuoteId)
    : undefined;

  return (
    <div className="space-y-1.5">
      {/* Inline chat quote chips (Antigravity-style) */}
      {chatQuotes.length > 0 && (
        <div className="space-y-1">
          <div className="flex flex-wrap items-center gap-1">
            {chatQuotes.map((q) => {
              const isOpen = expandedChatQuoteId === q.id;
              return (
                <button
                  key={q.id}
                  type="button"
                  onClick={() => setExpandedChatQuoteId(isOpen ? null : q.id)}
                  title={`${q.text}\n（点击${isOpen ? '收起' : '展开'}完整引用）`}
                  className={`inline-flex items-center gap-1 max-w-full rounded-md border px-1.5 py-0.5 text-[12px] leading-[18px] transition-colors cursor-pointer ${
                    isOpen
                      ? 'bg-white/25 border-white/45 text-white'
                      : 'bg-white/15 hover:bg-white/22 border-white/25 text-white/95'
                  }`}
                >
                  <Quote className="w-3 h-3 text-white/85 shrink-0" />
                  <span className="truncate max-w-[210px] font-medium">
                    {summarizeQuoteText(q.text)}
                  </span>
                </button>
              );
            })}
          </div>
          {activeChatQuote && (
            <div className="rounded-md bg-white/12 border-l-2 border-white/75 px-2 py-1 text-[12px] leading-snug text-white/95 whitespace-pre-wrap break-words max-h-28 overflow-y-auto">
              {activeChatQuote.text}
            </div>
          )}
        </div>
      )}

      {/* Document quotes with source location & click-to-locate */}
      {docQuotes.length === 1 &&
        (() => {
          const q = docQuotes[0]!;
          const locLabel = q.label || q.source || '引用';
          const canLocate = canLocateQuote(q, Boolean(onLocateQuote));

          return (
            <div className="rounded-lg bg-white/15 border-l-2 border-white/85 px-2.5 py-1.5 text-[12.5px] space-y-1">
              <div className="flex items-center gap-1 text-[11.5px] font-medium opacity-95 min-w-0">
                <Quote className="w-3 h-3 shrink-0" />
                <MapPin className="w-3 h-3 shrink-0 opacity-85" />
                {canLocate ? (
                  <button
                    type="button"
                    onClick={() => onLocateQuote?.(q)}
                    title={`${locLabel}（点击定位到文档）`}
                    className="truncate text-left hover:underline cursor-pointer"
                  >
                    {locLabel}
                  </button>
                ) : (
                  <span title={locLabel} className="truncate">
                    {locLabel}
                  </span>
                )}
              </div>
              <div className="whitespace-pre-wrap break-words line-clamp-3 opacity-95">
                {q.text}
              </div>
            </div>
          );
        })()}

      {docQuotes.length > 1 && (
        <div className="space-y-1.5">
          <button
            type="button"
            onClick={() => setExpanded((v) => !v)}
            className="w-full flex items-center justify-between gap-2 rounded-lg bg-white/15 hover:bg-white/20 px-2.5 py-1.5 text-[12px] font-semibold transition-colors cursor-pointer"
            title={expanded ? '收起引用列表' : '展开查看全部引用'}
          >
            <span className="inline-flex items-center gap-1.5 min-w-0">
              <Quote className="w-3.5 h-3.5 shrink-0" />
              <span className="truncate">已引用（{docQuotes.length} 处）</span>
            </span>
            {expanded ? (
              <ChevronDown className="w-3.5 h-3.5 shrink-0 opacity-90" />
            ) : (
              <ChevronRight className="w-3.5 h-3.5 shrink-0 opacity-90" />
            )}
          </button>

          {expanded && (
            <div className="space-y-1.5">
              {docQuotes.map((q, idx) => {
                const locLabel = q.label || q.source || '当前选区';
                const canLocate = canLocateQuote(q, Boolean(onLocateQuote));

                return (
                  <div
                    key={q.id}
                    className="rounded-lg bg-white/15 border-l-2 border-white/85 px-2.5 py-1.5 text-[12.5px] space-y-1"
                  >
                    <div className="flex items-center gap-1.5 text-[11.5px] font-medium opacity-95 min-w-0">
                      <span className="px-1 rounded bg-white/20 text-[11px] font-semibold shrink-0">
                        #{idx + 1}
                      </span>
                      <MapPin className="w-3 h-3 shrink-0 opacity-85" />
                      {canLocate ? (
                        <button
                          type="button"
                          onClick={() => onLocateQuote?.(q)}
                          title={`${locLabel}（点击定位到文档）`}
                          className="truncate text-left hover:underline cursor-pointer"
                        >
                          {locLabel}
                        </button>
                      ) : (
                        <span title={locLabel} className="truncate">
                          {locLabel}
                        </span>
                      )}
                    </div>
                    <div className="whitespace-pre-wrap break-words line-clamp-3 opacity-90 text-[12px]">
                      {q.text}
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </div>
      )}
    </div>
  );
};
