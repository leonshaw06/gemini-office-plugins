import React, {
  forwardRef,
  useCallback,
  useEffect,
  useImperativeHandle,
  useRef,
  useState,
} from 'react';
import type { ComposerSegment, PendingQuoteItem } from '@gemini-office/shared';
import { extractClipboardPaste } from '../../core/clipboardFiles';

export interface RichComposerChangePayload {
  segments: ComposerSegment[];
  plainText: string;
  quoteIds: string[];
}

export interface TriggerState {
  trigger: '/' | '@' | null;
  query: string;
}

export interface RichComposerHandle {
  focus: () => void;
  clear: () => void;
  setText: (text: string) => void;
  appendText: (text: string) => void;
  insertQuote: (quote: PendingQuoteItem) => void;
  replaceActiveTriggerToken: (replacement: string) => void;
  getSegments: () => ComposerSegment[];
  getPlainText: () => string;
}

interface RichComposerInputProps {
  placeholder: string;
  quotes: PendingQuoteItem[];
  onFocus?: () => void;
  onSubmit: () => void;
  onChange: (payload: RichComposerChangePayload) => void;
  onRemoveQuote: (quoteId: string) => void;
  onPasteFiles?: (files: File[]) => void;
  onTriggerChange?: (state: TriggerState) => void;
  onAutocompleteKey?: (key: 'ArrowUp' | 'ArrowDown' | 'Enter' | 'Tab' | 'Escape') => boolean;
}

const TRIGGER_TOKEN_RE = /(?:^|\s)([/@])([^\s/@]*)$/;

function findActiveTriggerMatch(
  editor: HTMLElement,
): { trigger: '/' | '@'; query: string; node: Text; start: number; end: number } | null {
  const sel = window.getSelection();
  if (!sel || !sel.isCollapsed || sel.rangeCount === 0) return null;
  const range = sel.getRangeAt(0);
  if (!editor.contains(range.startContainer) || range.startContainer.nodeType !== Node.TEXT_NODE) {
    return null;
  }
  const textNode = range.startContainer as Text;
  const caretOffset = range.startOffset;
  const beforeCaret = (textNode.nodeValue || '').slice(0, caretOffset);
  const m = TRIGGER_TOKEN_RE.exec(beforeCaret);
  if (!m) return null;
  const trigger = m[1] as '/' | '@';
  const query = m[2] || '';
  const tokenLen = 1 + query.length;
  return {
    trigger,
    query,
    node: textNode,
    start: caretOffset - tokenLen,
    end: caretOffset,
  };
}

function summarizeQuoteText(text: string): string {
  const singleLine = text.replace(/\s+/g, ' ').trim();
  return singleLine || 'Quote';
}

function createSvgIcon(paths: string[], className: string): SVGSVGElement {
  const ns = 'http://www.w3.org/2000/svg';
  const svg = document.createElementNS(ns, 'svg');
  svg.setAttribute('viewBox', '0 0 24 24');
  svg.setAttribute('fill', 'none');
  svg.setAttribute('stroke', 'currentColor');
  svg.setAttribute('stroke-width', '2');
  svg.setAttribute('stroke-linecap', 'round');
  svg.setAttribute('stroke-linejoin', 'round');
  svg.setAttribute('aria-hidden', 'true');
  svg.setAttribute('class', className);
  for (const d of paths) {
    const p = document.createElementNS(ns, 'path');
    p.setAttribute('d', d);
    svg.appendChild(p);
  }
  return svg;
}

function createQuoteChipElement(quote: PendingQuoteItem): HTMLSpanElement {
  const chip = document.createElement('span');
  chip.contentEditable = 'false';
  chip.dataset.quoteId = quote.id;
  chip.title = `${quote.text}\n（点击展开完整引用，或按 Backspace / 点击 × 移除）`;
  chip.className =
    'inline-flex items-center gap-1 max-w-[190px] rounded-md bg-slate-100 hover:bg-slate-200/80 border border-slate-200 px-1.5 py-px mx-0.5 align-baseline text-[12px] leading-[18px] text-slate-700 select-none cursor-pointer transition-colors';

  const quoteIcon = createSvgIcon(
    [
      'M16 3a2 2 0 0 0-2 2v6a2 2 0 0 0 2 2 1 1 0 0 1 1 1v1a2 2 0 0 1-2 2 1 1 0 0 0-1 1v2a1 1 0 0 0 1 1 6 6 0 0 0 6-6V5a2 2 0 0 0-2-2z',
      'M5 3a2 2 0 0 0-2 2v6a2 2 0 0 0 2 2 1 1 0 0 1 1 1v1a2 2 0 0 1-2 2 1 1 0 0 0-1 1v2a1 1 0 0 0 1 1 6 6 0 0 0 6-6V5a2 2 0 0 0-2-2z',
    ],
    'w-3 h-3 text-slate-500 shrink-0',
  );
  chip.appendChild(quoteIcon);

  const label = document.createElement('span');
  label.className = 'truncate font-medium';
  label.textContent = summarizeQuoteText(quote.text);
  chip.appendChild(label);

  const removeBtn = document.createElement('button');
  removeBtn.type = 'button';
  removeBtn.dataset.quoteRemove = 'true';
  removeBtn.title = '移除此引用';
  removeBtn.setAttribute('aria-label', '移除此引用');
  removeBtn.className =
    'inline-flex items-center justify-center rounded p-0.5 -mr-0.5 text-slate-400 hover:text-rose-700 hover:bg-white/80 cursor-pointer shrink-0';
  removeBtn.appendChild(createSvgIcon(['M18 6 6 18', 'm6 6 12 12'], 'w-3 h-3'));
  chip.appendChild(removeBtn);

  return chip;
}

function parseEditorSegments(root: HTMLElement): ComposerSegment[] {
  const raw: ComposerSegment[] = [];
  let textBuf = '';

  const flushText = () => {
    if (textBuf.length > 0) {
      raw.push({ type: 'text', text: textBuf });
      textBuf = '';
    }
  };

  const walk = (node: Node) => {
    if (node.nodeType === Node.TEXT_NODE) {
      textBuf += node.nodeValue || '';
      return;
    }
    if (node.nodeType !== Node.ELEMENT_NODE) return;

    const el = node as HTMLElement;
    const quoteId = el.dataset.quoteId;
    if (quoteId) {
      flushText();
      raw.push({ type: 'quote', quoteId });
      return;
    }

    if (el.tagName === 'BR') {
      textBuf += '\n';
      return;
    }

    const isBlock = el.tagName === 'DIV' || el.tagName === 'P';
    if (isBlock && (textBuf.length > 0 || raw.length > 0) && !textBuf.endsWith('\n')) {
      textBuf += '\n';
    }

    for (const child of Array.from(el.childNodes)) {
      walk(child);
    }
  };

  for (const child of Array.from(root.childNodes)) {
    walk(child);
  }
  flushText();

  // Merge adjacent text runs
  const merged: ComposerSegment[] = [];
  for (const seg of raw) {
    if (seg.type === 'text') {
      const prev = merged[merged.length - 1];
      if (prev && prev.type === 'text') {
        prev.text += seg.text;
      } else {
        merged.push({ type: 'text', text: seg.text });
      }
    } else {
      merged.push(seg);
    }
  }
  return merged;
}

function extractPlainText(segments: ComposerSegment[]): string {
  return segments
    .filter((s): s is { type: 'text'; text: string } => s.type === 'text')
    .map((s) => s.text)
    .join('');
}

function extractQuoteIds(segments: ComposerSegment[]): string[] {
  const seen = new Set<string>();
  const ids: string[] = [];
  for (const seg of segments) {
    if (seg.type === 'quote' && !seen.has(seg.quoteId)) {
      seen.add(seg.quoteId);
      ids.push(seg.quoteId);
    }
  }
  return ids;
}

function isSegmentsEmpty(plainText: string, quoteIds: string[]): boolean {
  return quoteIds.length === 0 && plainText.replace(/\n/g, '').length === 0;
}

/**
 * Rich inline composer allowing users to type freely before, between, and after
 * atomic inline quote chips (Antigravity-style).
 */
export const RichComposerInput = forwardRef<RichComposerHandle, RichComposerInputProps>(
  (
    {
      placeholder,
      quotes,
      onFocus,
      onSubmit,
      onChange,
      onRemoveQuote,
      onPasteFiles,
      onTriggerChange,
      onAutocompleteKey,
    },
    ref,
  ) => {
    const editorRef = useRef<HTMLDivElement | null>(null);
    const savedRangeRef = useRef<Range | null>(null);
    const isComposingRef = useRef(false);
    const [isEmpty, setIsEmpty] = useState(true);
    const [previewQuoteId, setPreviewQuoteId] = useState<string | null>(null);

    const saveSelection = useCallback(() => {
      const editor = editorRef.current;
      const sel = window.getSelection();
      if (!editor || !sel || sel.rangeCount === 0) return;
      const range = sel.getRangeAt(0);
      if (editor.contains(range.commonAncestorContainer)) {
        savedRangeRef.current = range.cloneRange();
      }
    }, []);

    const syncEmptyState = useCallback((hasPendingComposition = false) => {
      if (hasPendingComposition) {
        setIsEmpty(false);
        return;
      }
      const editor = editorRef.current;
      if (!editor) return;
      const segments = parseEditorSegments(editor);
      setIsEmpty(isSegmentsEmpty(extractPlainText(segments), extractQuoteIds(segments)));
    }, []);

    const emitTrigger = useCallback(() => {
      if (!onTriggerChange) return;
      const editor = editorRef.current;
      if (!editor || isComposingRef.current) {
        onTriggerChange({ trigger: null, query: '' });
        return;
      }
      const match = findActiveTriggerMatch(editor);
      onTriggerChange(
        match ? { trigger: match.trigger, query: match.query } : { trigger: null, query: '' },
      );
    }, [onTriggerChange]);

    const emitChange = useCallback(() => {
      const editor = editorRef.current;
      if (!editor) return;
      const segments = parseEditorSegments(editor);
      const plainText = extractPlainText(segments);
      const quoteIds = extractQuoteIds(segments);
      setIsEmpty(isSegmentsEmpty(plainText, quoteIds));
      onChange({ segments, plainText, quoteIds });
      emitTrigger();
    }, [onChange, emitTrigger]);

    useEffect(() => {
      if (previewQuoteId && !quotes.some((q) => q.id === previewQuoteId)) {
        setPreviewQuoteId(null);
      }
    }, [quotes, previewQuoteId]);

    const placeCaretAfter = useCallback((node: Node) => {
      const editor = editorRef.current;
      if (!editor) return;
      const sel = window.getSelection();
      if (!sel) return;
      const range = document.createRange();
      range.setStartAfter(node);
      range.collapse(true);
      sel.removeAllRanges();
      sel.addRange(range);
      savedRangeRef.current = range.cloneRange();
    }, []);

    useImperativeHandle(
      ref,
      () => ({
        focus: () => {
          const editor = editorRef.current;
          if (!editor) return;
          editor.focus();
          const sel = window.getSelection();
          if (sel && (!sel.rangeCount || !editor.contains(sel.anchorNode))) {
            const range =
              savedRangeRef.current && editor.contains(savedRangeRef.current.commonAncestorContainer)
                ? savedRangeRef.current.cloneRange()
                : (() => {
                    const r = document.createRange();
                    r.selectNodeContents(editor);
                    r.collapse(false);
                    return r;
                  })();
            sel.removeAllRanges();
            sel.addRange(range);
          }
        },
        clear: () => {
          const editor = editorRef.current;
          if (!editor) return;
          editor.innerHTML = '';
          savedRangeRef.current = null;
          setPreviewQuoteId(null);
          emitChange();
        },
        setText: (text: string) => {
          const editor = editorRef.current;
          if (!editor) return;
          editor.textContent = text;
          const range = document.createRange();
          range.selectNodeContents(editor);
          range.collapse(false);
          const sel = window.getSelection();
          sel?.removeAllRanges();
          sel?.addRange(range);
          savedRangeRef.current = range.cloneRange();
          emitChange();
        },
        appendText: (text: string) => {
          const editor = editorRef.current;
          if (!editor) return;
          const currentPlain = extractPlainText(parseEditorSegments(editor));
          const prefix = currentPlain && !currentPlain.endsWith(' ') && !currentPlain.endsWith('\n') ? ' ' : '';
          const node = document.createTextNode(`${prefix}${text}`);
          editor.appendChild(node);
          placeCaretAfter(node);
          editor.focus();
          emitChange();
        },
        insertQuote: (quote: PendingQuoteItem) => {
          const editor = editorRef.current;
          if (!editor) return;

          const chip = createQuoteChipElement(quote);
          let range = savedRangeRef.current;
          if (!range || !editor.contains(range.commonAncestorContainer)) {
            range = document.createRange();
            range.selectNodeContents(editor);
            range.collapse(false);
          } else {
            range = range.cloneRange();
          }

          range.deleteContents();
          range.insertNode(chip);

          // Place a landing space after the chip when inserted at end or right before another chip
          const next = chip.nextSibling;
          let anchor: Node = chip;
          if (
            !next ||
            (next.nodeType === Node.ELEMENT_NODE &&
              Boolean((next as HTMLElement).dataset.quoteId))
          ) {
            const spacer = document.createTextNode(' ');
            chip.parentNode?.insertBefore(spacer, chip.nextSibling);
            anchor = spacer;
          }

          editor.focus();
          placeCaretAfter(anchor);
          emitChange();
        },
        replaceActiveTriggerToken: (replacement: string) => {
          const editor = editorRef.current;
          if (!editor) return;
          const match = findActiveTriggerMatch(editor);
          if (!match) {
            const currentPlain = extractPlainText(parseEditorSegments(editor));
            const prefix =
              currentPlain && !currentPlain.endsWith(' ') && !currentPlain.endsWith('\n') ? ' ' : '';
            const node = document.createTextNode(`${prefix}${replacement}`);
            editor.appendChild(node);
            editor.focus();
            placeCaretAfter(node);
            emitChange();
            return;
          }
          const range = document.createRange();
          range.setStart(match.node, match.start);
          range.setEnd(match.node, match.end);
          range.deleteContents();
          const inserted = document.createTextNode(replacement);
          range.insertNode(inserted);
          editor.focus();
          placeCaretAfter(inserted);
          emitChange();
        },
        getSegments: () => {
          const editor = editorRef.current;
          return editor ? parseEditorSegments(editor) : [];
        },
        getPlainText: () => {
          const editor = editorRef.current;
          return editor ? extractPlainText(parseEditorSegments(editor)) : '';
        },
      }),
      [emitChange, placeCaretAfter],
    );

    const handleClick = (e: React.MouseEvent<HTMLDivElement>) => {
      const target = e.target as HTMLElement | null;
      if (!target) return;

      const removeBtn = target.closest('[data-quote-remove]') as HTMLElement | null;
      if (removeBtn) {
        e.preventDefault();
        e.stopPropagation();
        const chip = removeBtn.closest('[data-quote-id]') as HTMLElement | null;
        const quoteId = chip?.dataset.quoteId;
        if (chip && quoteId) {
          if (previewQuoteId === quoteId) {
            setPreviewQuoteId(null);
          }
          chip.remove();
          onRemoveQuote(quoteId);
          editorRef.current?.focus();
          saveSelection();
          emitChange();
        }
        return;
      }

      const chip = target.closest('[data-quote-id]') as HTMLElement | null;
      if (chip?.dataset.quoteId) {
        e.preventDefault();
        const id = chip.dataset.quoteId;
        setPreviewQuoteId((prev) => (prev === id ? null : id));
        return;
      }

      saveSelection();
    };

    const handleKeyDown = (e: React.KeyboardEvent<HTMLDivElement>) => {
      if (e.nativeEvent.isComposing || isComposingRef.current) {
        return;
      }
      if (
        onAutocompleteKey &&
        (e.key === 'ArrowUp' ||
          e.key === 'ArrowDown' ||
          e.key === 'Enter' ||
          e.key === 'Tab' ||
          e.key === 'Escape')
      ) {
        if (onAutocompleteKey(e.key)) {
          e.preventDefault();
          return;
        }
      }
      if (e.key === 'Enter' && !e.shiftKey) {
        e.preventDefault();
        onSubmit();
      }
    };

    const handlePaste = (e: React.ClipboardEvent<HTMLDivElement>) => {
      e.preventDefault();
      const { files, plainText } = extractClipboardPaste(e.clipboardData);
      if (files.length > 0 && onPasteFiles) {
        onPasteFiles(files);
      }
      if (!plainText) return;
      const inserted = document.execCommand?.('insertText', false, plainText);
      if (!inserted) {
        const sel = window.getSelection();
        if (sel && sel.rangeCount > 0) {
          const range = sel.getRangeAt(0);
          range.deleteContents();
          const node = document.createTextNode(plainText);
          range.insertNode(node);
          placeCaretAfter(node);
        }
      }
      saveSelection();
      emitChange();
    };

    const previewQuote = previewQuoteId
      ? quotes.find((q) => q.id === previewQuoteId)
      : undefined;

    return (
      <div className="relative">
        {previewQuote && (
          <div className="mx-2.5 mt-2 mb-0.5 rounded-md bg-slate-50 border border-slate-200 border-l-2 border-l-blue-400 px-2 py-1.5 text-[12px] text-slate-800 leading-snug whitespace-pre-wrap break-words max-h-24 overflow-y-auto">
            {previewQuote.text}
          </div>
        )}
        <div className="relative">
          {isEmpty && (
            <span
              aria-hidden="true"
              className="pointer-events-none select-none absolute left-2.5 right-2.5 top-2.5 text-[13px] leading-[22px] text-neutral-600 whitespace-nowrap overflow-hidden"
            >
              {placeholder}
            </span>
          )}
          <div
            ref={editorRef}
            id="gemini-office-composer"
            contentEditable
            suppressContentEditableWarning
            role="textbox"
            aria-multiline="true"
            aria-label={placeholder}
            onFocus={() => {
              saveSelection();
              onFocus?.();
            }}
            onBlur={saveSelection}
            onMouseUp={() => {
              saveSelection();
              emitTrigger();
            }}
            onKeyUp={() => {
              saveSelection();
              emitTrigger();
            }}
            onClick={handleClick}
            onKeyDown={handleKeyDown}
            onPaste={handlePaste}
            onCompositionStart={(e) => {
              isComposingRef.current = true;
              syncEmptyState(Boolean(e.data));
            }}
            onCompositionUpdate={(e) => {
              syncEmptyState(Boolean(e.data));
            }}
            onCompositionEnd={() => {
              isComposingRef.current = false;
              saveSelection();
              emitChange();
            }}
            onInput={() => {
              saveSelection();
              if (isComposingRef.current) {
                syncEmptyState();
              } else {
                emitChange();
              }
            }}
            className="block w-full min-h-[42px] max-h-[180px] overflow-y-auto rounded-t-xl px-2.5 pt-2.5 pb-2 bg-transparent text-[13px] leading-[22px] text-black focus:outline-none whitespace-pre-wrap break-words"
          />
        </div>
      </div>
    );
  },
);

RichComposerInput.displayName = 'RichComposerInput';
