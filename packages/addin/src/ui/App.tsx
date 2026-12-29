import React, { Suspense, lazy, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  Check,
  ChevronDown,
  Clock,
  Copy,
  Download,
  FolderOpen,
  Globe,
  HelpCircle,
  History,
  ImagePlus,
  Layers,
  Loader2,
  Lock,
  MessageSquareText,
  Paperclip,
  Pin,
  Plus,
  Quote,
  RotateCcw,
  RotateCw,
  Send,
  Settings,
  Shield,
  ShieldAlert,
  Sparkles,
  Square,
  Wand2,
  X,
} from 'lucide-react';
import {
  BUILTIN_SKILLS,
  type AppConfigPublic,
  type AttachmentItem,
  type CitationTarget,
  type ConversationSummary,
  type GeneratedImageItem,
  type PendingCommentItem,
  type PendingQuoteItem,
  type PermissionMode,
  type PromptSkill,
  type SelectionSyncReason,
  type WorkspaceArtifact,
} from '@gemini-office/shared';
import {
  deleteConversation,
  deleteConversations,
  fetchConfig,
  getConversation,
  listConversations,
  listWorkspaceArtifacts,
  reportSelectionState,
  requestTaskpaneFocus,
  saveConfig,
  saveConversation,
  subscribeBubbleActions,
  pickPdfFileApi,
  pinPdfApi,
} from '../core/api';
import {
  runAgentConversationTurn,
  type ApprovalDecision,
  type UIMessage,
  type UIMessageToolRecord,
} from '../core/agentRunner';
import type { HostAdapter, HostContextSnapshot, SelectionQuote } from '../core/hostAdapter';
import { getOfficeDocumentFileName } from '../core/hostAdapter';
import { TurnLifecycleManager } from '../core/turnManager';
import {
  PdfDocumentSessionManager,
  type PdfReconcileResult,
  type PdfSessionSnapshot,
} from '../core/pdfSessionManager';
import { extractClipboardPaste, inferMimeType } from '../core/clipboardFiles';
import { MarkdownWithCitations } from './components/MarkdownWithCitations';
import { ExecutionTracePanel } from './components/ExecutionTracePanel';
import { ModelPickerPopover } from './components/ModelPickerPopover';
import { PendingCommentsTray } from './components/PendingCommentsTray';
import {
  CHAT_QUOTE_SOURCE,
  MessageInlineSegments,
  MessageQuotesBlock,
  PendingQuotesTray,
  isChatQuote,
} from './components/PendingQuotesTray';
import {
  RichComposerInput,
  type RichComposerChangePayload,
  type RichComposerHandle,
  type TriggerState,
} from './components/RichComposerInput';

const ImagePreviewModal = lazy(() =>
  import('./components/ImagePreviewModal').then((m) => ({ default: m.ImagePreviewModal })),
);
const HistoryDrawer = lazy(() =>
  import('./components/HistoryDrawer').then((m) => ({ default: m.HistoryDrawer })),
);
const PdfPasswordModal = lazy(() =>
  import('./components/PdfPasswordModal').then((m) => ({ default: m.PdfPasswordModal })),
);
const PdfSnapshotsDrawer = lazy(() =>
  import('./components/PdfSnapshotsDrawer').then((m) => ({ default: m.PdfSnapshotsDrawer })),
);
const SettingsModal = lazy(() =>
  import('./components/SettingsModal').then((m) => ({ default: m.SettingsModal })),
);
const WorkspaceDrawer = lazy(() =>
  import('./components/WorkspaceDrawer').then((m) => ({ default: m.WorkspaceDrawer })),
);

interface AppProps {
  adapter: HostAdapter;
}

const MAX_ATTACHMENT_BYTES = 12 * 1024 * 1024; // 12 MB

const PERMISSION_MODE_OPTIONS: ReadonlyArray<{
  id: PermissionMode;
  label: string;
  desc: string;
  Icon: React.FC<{ className?: string }>;
}> = [
  { id: 'ask', label: '只读', desc: '仅读取与回答', Icon: Lock },
  { id: 'review', label: '确认', desc: '写入前预览批准', Icon: Shield },
  { id: 'auto', label: '自动', desc: '自动执行读写', Icon: ShieldAlert },
];

function getCommentsStorageKey(host: HostAdapter['host'], docKey?: string | null): string | null {
  if (host === 'pdf') {
    const clean = docKey?.trim();
    return clean ? `gemini-office:pending-comments:v1:pdf:${clean}` : null;
  }
  return `gemini-office:pending-comments:v1:${host}`;
}

function loadPendingComments(host: HostAdapter['host'], docKey?: string | null): PendingCommentItem[] {
  try {
    const key = getCommentsStorageKey(host, docKey);
    if (!key) return [];
    const raw = sessionStorage.getItem(key);
    if (!raw) return [];
    const parsed = JSON.parse(raw) as unknown;
    return Array.isArray(parsed) ? (parsed as PendingCommentItem[]) : [];
  } catch {
    return [];
  }
}

function getQuotesStorageKey(host: HostAdapter['host'], docKey?: string | null): string | null {
  if (host === 'pdf') {
    const clean = docKey?.trim();
    return clean ? `gemini-office:pending-quotes:v1:pdf:${clean}` : null;
  }
  return `gemini-office:pending-quotes:v1:${host}`;
}

function loadPendingQuotes(host: HostAdapter['host'], docKey?: string | null): PendingQuoteItem[] {
  try {
    const key = getQuotesStorageKey(host, docKey);
    if (!key) return [];
    const raw = sessionStorage.getItem(key);
    if (!raw) return [];
    const parsed = JSON.parse(raw) as unknown;
    return Array.isArray(parsed)
      ? (parsed as PendingQuoteItem[]).filter((q) => q.source !== CHAT_QUOTE_SOURCE)
      : [];
  } catch {
    return [];
  }
}

function formatByteSize(bytes: number): string {
  if (!Number.isFinite(bytes) || bytes <= 0) return '0 B';
  if (bytes >= 1024 * 1024) return `${(bytes / (1024 * 1024)).toFixed(2)} MiB`;
  if (bytes >= 1024) return `${(bytes / 1024).toFixed(1)} KiB`;
  return `${bytes} B`;
}

function readFileAsAttachment(file: File): Promise<AttachmentItem> {
  return new Promise((resolve, reject) => {
    if (file.size > MAX_ATTACHMENT_BYTES) {
      reject(
        new Error(
          `文件「${file.name}」超过单文件 12 MiB 限制（当前 ${formatByteSize(file.size)}）`,
        ),
      );
      return;
    }
    const reader = new FileReader();
    reader.onload = () => {
      const dataUrl = String(reader.result || '');
      const commaIdx = dataUrl.indexOf(',');
      const base64 = commaIdx >= 0 ? dataUrl.slice(commaIdx + 1) : dataUrl;
      resolve({
        id: `att_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`,
        name: file.name,
        mimeType: inferMimeType(file),
        dataBase64: base64,
        sizeBytes: file.size,
      });
    };
    reader.onerror = () =>
      reject(
        new Error(
          `读取文件「${file.name}」失败（${reader.error?.message || '文件不可读或已被占用'}）`,
        ),
      );
    reader.readAsDataURL(file);
  });
}

export const App: React.FC<AppProps> = ({ adapter }) => {
  const [config, setConfig] = useState<AppConfigPublic | null>(null);
  const [workspaceArtifacts, setWorkspaceArtifacts] = useState<WorkspaceArtifact[]>([]);
  const [contextSnap, setContextSnap] = useState<HostContextSnapshot>({
    badge: '正在读取文档上下文...',
    promptContext: '',
  });
  const [permissionMode, setPermissionMode] = useState<PermissionMode>('review');
  const [messages, setMessages] = useState<UIMessage[]>([]);
  const [inputText, setInputText] = useState('');
  const [attachments, setAttachments] = useState<AttachmentItem[]>([]);
  const [pendingQuotes, setPendingQuotes] = useState<PendingQuoteItem[]>(() =>
    loadPendingQuotes(adapter.host),
  );
  const [quotesTrayExpanded, setQuotesTrayExpanded] = useState(false);
  const [pendingComments, setPendingComments] = useState<PendingCommentItem[]>(() =>
    loadPendingComments(adapter.host),
  );
  const [commentsTrayExpanded, setCommentsTrayExpanded] = useState(false);
  const [isStreaming, setIsStreaming] = useState(false);

  const [showSettings, setShowSettings] = useState(false);
  const [showWorkspace, setShowWorkspace] = useState(false);
  const [showHistory, setShowHistory] = useState(false);
  const [showPdfSnapshots, setShowPdfSnapshots] = useState(false);
  const [pdfPasswordTarget, setPdfPasswordTarget] = useState<{
    open: boolean;
    filePath?: string;
  }>({ open: false });
  const [needsPasswordPath, setNeedsPasswordPath] = useState<string | null>(null);
  const [pdfPinBusy, setPdfPinBusy] = useState(false);
  const [statusToast, setStatusToast] = useState<{
    tone: 'info' | 'error';
    message: string;
  } | null>(null);
  const [activeConversationId, setActiveConversationId] = useState<string | null>(null);
  const [historyItems, setHistoryItems] = useState<ConversationSummary[]>([]);
  const [historyDir, setHistoryDir] = useState('');
  const [loadingHistory, setLoadingHistory] = useState(false);
  const [historyError, setHistoryError] = useState<string | null>(null);
  const [showHelp, setShowHelp] = useState(false);
  const [previewImage, setPreviewImage] = useState<{
    src: string;
    name: string;
  } | null>(null);
  const [showSkillsMenu, setShowSkillsMenu] = useState(false);
  const [showPermissionMenu, setShowPermissionMenu] = useState(false);
  const [copiedId, setCopiedId] = useState<string | null>(null);
  const [insertingImageId, setInsertingImageId] = useState<string | null>(null);
  const [imageInsertStatus, setImageInsertStatus] = useState<
    Record<string, { ok: boolean; message: string }>
  >({});
  const [undoVersion, setUndoVersion] = useState(0);
  const [undoBusy, setUndoBusy] = useState(false);
  const [stoppingInFlightCount, setStoppingInFlightCount] = useState(0);
  const [pendingResendConfirm, setPendingResendConfirm] = useState<{
    userIndex: number;
    targetMsg: UIMessage;
    priorWriteSummaries: string[];
  } | null>(null);
  const [turnCheckpoints, setTurnCheckpoints] = useState<
    Record<string, { startDepth: number; startSeq?: number; count: number; filePath?: string }>
  >({});
  const [triggerState, setTriggerState] = useState<TriggerState>({ trigger: null, query: '' });
  const [autocompleteIdx, setAutocompleteIdx] = useState(0);
  const [composerHighlight, setComposerHighlight] = useState(false);
  const [chatSelectionBubble, setChatSelectionBubble] = useState<{
    text: string;
    top: number;
    left: number;
  } | null>(null);

  const turnManagerRef = useRef<TurnLifecycleManager>(new TurnLifecycleManager());
  const pdfSessionManagerRef = useRef<PdfDocumentSessionManager>(new PdfDocumentSessionManager());
  const seenBubbleEventIdsRef = useRef<Set<string>>(new Set());
  const contextSnapRef = useRef<HostContextSnapshot>(contextSnap);
  const messagesRef = useRef<UIMessage[]>(messages);
  const pdfSessionStateRef = useRef<PdfSessionSnapshot>({
    activeConversationId: null,
    messages: [],
    turnCheckpoints: {},
    pendingQuotes: [],
    quotesTrayExpanded: false,
    pendingComments: [],
    commentsTrayExpanded: false,
    attachments: [],
    inputText: '',
  });
  const scrollEndRef = useRef<HTMLDivElement | null>(null);
  const messageFeedRef = useRef<HTMLElement | null>(null);
  const isDraggingInFeedRef = useRef(false);
  const undoBusyRef = useRef(false);
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const composerRef = useRef<RichComposerHandle | null>(null);
  const permissionMenuRef = useRef<HTMLDivElement | null>(null);
  const skillsMenuRef = useRef<HTMLDivElement | null>(null);
  const skillsTriggerRef = useRef<HTMLButtonElement | null>(null);
  const flushCommentEditRef = useRef<(() => PendingCommentItem[]) | null>(null);
  const lastReportedSelectionKeyRef = useRef<string | null>(null);
  const selectionInFlightRef = useRef(false);
  const selectionQueuedRef = useRef<{
    reason: SelectionSyncReason;
    gestureId?: number;
  } | null>(null);
  const selectionRetryTimerRef = useRef<number | null>(null);
  const selectionFollowupTimerRef = useRef<number | null>(null);
  const selectionDebounceRef = useRef<number | null>(null);
  const selectionSyncEpochRef = useRef(0);
  const lastPdfFocusRefreshRef = useRef(0);
  const lastPdfContextRefreshAtRef = useRef(0);
  const contextRefreshInFlightRef = useRef<Promise<HostContextSnapshot> | null>(null);
  const contextRefreshQueuedRef = useRef(false);
  const contextRefreshPreserveDraftRef = useRef(false);
  const lastComposerEditAtRef = useRef(0);
  const suppressComposerEditTrackRef = useRef(false);
  const sendPendingRef = useRef(false);
  const historySelectReqIdRef = useRef(0);
  const toastTimerRef = useRef<number | null>(null);
  const clientIdRef = useRef<string>(
    `tp_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 8)}`,
  );
  const isStreamingRef = useRef(false);
  const activeConversationIdRef = useRef<string | null>(null);
  const handleSendRef = useRef<
    (
      overrideText?: string,
      overrideMode?: PermissionMode,
      overrideQuote?: SelectionQuote,
      extraAttachments?: AttachmentItem[],
    ) => Promise<void>
  >(async () => {});

  messagesRef.current = messages;
  pdfSessionStateRef.current = {
    activeConversationId: activeConversationIdRef.current,
    messages,
    turnCheckpoints,
    pendingQuotes,
    quotesTrayExpanded,
    pendingComments,
    commentsTrayExpanded,
    attachments,
    inputText,
  };

  const showToast = useCallback((tone: 'info' | 'error', message: string) => {
    setStatusToast({ tone, message });
    if (toastTimerRef.current !== null) {
      window.clearTimeout(toastTimerRef.current);
    }
    toastTimerRef.current = window.setTimeout(() => {
      toastTimerRef.current = null;
      setStatusToast(null);
    }, 3500);
  }, []);

  useEffect(() => {
    return () => {
      if (toastTimerRef.current !== null) {
        window.clearTimeout(toastTimerRef.current);
      }
    };
  }, []);

  const applyPdfSessionSwitch = useCallback(
    (res: Extract<PdfReconcileResult, { switched: true }>) => {
      const next = res.nextSession;
      activeConversationIdRef.current = next.activeConversationId;
      messagesRef.current = next.messages;
      pdfSessionStateRef.current = next;

      setActiveConversationId(next.activeConversationId);
      setMessages(next.messages);
      setTurnCheckpoints(next.turnCheckpoints);
      setPendingComments(next.pendingComments);
      setCommentsTrayExpanded(next.commentsTrayExpanded);
      setAttachments(next.attachments);
      setInputText(next.inputText);
      setPendingResendConfirm(null);
      setChatSelectionBubble(null);
      setImageInsertStatus({});
      setShowPdfSnapshots(false);
      setPdfPasswordTarget({ open: false });

      suppressComposerEditTrackRef.current = true;
      try {
        if (next.inputText) {
          composerRef.current?.setText(next.inputText);
        } else {
          composerRef.current?.clear();
        }
      } finally {
        suppressComposerEditTrackRef.current = false;
      }

      setPendingQuotes(next.pendingQuotes);
      setQuotesTrayExpanded(next.quotesTrayExpanded);

      if (
        typeof document !== 'undefined' &&
        !document.hidden &&
        (res.hadPreviousContent || res.restoredHasContent)
      ) {
        showToast(
          'info',
          res.mode === 'restored'
            ? `已切换回「${res.displayName}」的当前对话`
            : `已切换至「${res.displayName}」，已开启新对话`,
        );
      }
    },
    [showToast],
  );

  const resetConversationUiState = useCallback(
    (nextConvId: string | null, nextMessages: UIMessage[]) => {
      const nextSession: PdfSessionSnapshot = {
        activeConversationId: nextConvId,
        messages: nextMessages,
        turnCheckpoints: {},
        pendingQuotes: [],
        quotesTrayExpanded: false,
        pendingComments: [],
        commentsTrayExpanded: false,
        attachments: [],
        inputText: '',
      };
      activeConversationIdRef.current = nextConvId;
      messagesRef.current = nextMessages;
      pdfSessionStateRef.current = nextSession;

      setActiveConversationId(nextConvId);
      setMessages(nextMessages);
      setTurnCheckpoints({});
      setPendingQuotes([]);
      setQuotesTrayExpanded(false);
      setPendingComments([]);
      setCommentsTrayExpanded(false);
      setAttachments([]);
      setInputText('');
      setPendingResendConfirm(null);
      setChatSelectionBubble(null);
      setImageInsertStatus({});

      suppressComposerEditTrackRef.current = true;
      try {
        composerRef.current?.clear();
      } finally {
        suppressComposerEditTrackRef.current = false;
      }
    },
    [],
  );

  const runContextRefreshOnce = useCallback(
    async (forcePreserveDraft = false): Promise<HostContextSnapshot> => {
      const refreshStartedAt = Date.now();
      try {
        const snap = await adapter.getContextSnapshot();
        contextSnapRef.current = snap;
        setContextSnap(snap);
        if (adapter.host === 'pdf') {
          lastPdfContextRefreshAtRef.current = Date.now();
          if (snap.pdfState?.filePath) {
            setNeedsPasswordPath((prev) => {
              if (!prev) return null;
              const norm = (p: string) => p.trim().replace(/\//g, '\\').toLowerCase();
              return norm(prev) === norm(snap.pdfState!.filePath!) ? prev : null;
            });
          }
          const prevBoundKey = pdfSessionManagerRef.current.getBoundDocKey();
          const preserveComposerDraft =
            (forcePreserveDraft || lastComposerEditAtRef.current >= refreshStartedAt) &&
            pdfSessionStateRef.current.inputText.trim().length > 0;
          const switchRes = pdfSessionManagerRef.current.reconcile(
            snap.pdfState,
            pdfSessionStateRef.current,
            {
              busy: isStreamingRef.current || undoBusyRef.current,
              preserveComposerDraft,
            },
          );
          if (switchRes.switched) {
            applyPdfSessionSwitch(switchRes);
          } else if (prevBoundKey === null) {
            const boundNow = pdfSessionManagerRef.current.getBoundDocKey();
            if (boundNow) {
              const savedComments = loadPendingComments('pdf', boundNow);
              const savedQuotes = loadPendingQuotes('pdf', boundNow);
              if (
                savedComments.length > 0 &&
                pdfSessionStateRef.current.pendingComments.length === 0
              ) {
                pdfSessionStateRef.current = {
                  ...pdfSessionStateRef.current,
                  pendingComments: savedComments,
                };
                setPendingComments(savedComments);
              }
              if (
                savedQuotes.length > 0 &&
                pdfSessionStateRef.current.pendingQuotes.length === 0
              ) {
                pdfSessionStateRef.current = {
                  ...pdfSessionStateRef.current,
                  pendingQuotes: savedQuotes,
                };
                setPendingQuotes(savedQuotes);
              }
            }
          }
        }
        return snap;
      } catch (err) {
        const errSnap: HostContextSnapshot = {
          badge: '未能读取选区',
          promptContext: err instanceof Error ? err.message : String(err),
        };
        contextSnapRef.current = errSnap;
        setContextSnap(errSnap);
        return errSnap;
      }
    },
    [adapter, applyPdfSessionSwitch],
  );

  const refreshContext = useCallback(
    async (options?: {
      force?: boolean;
      preserveComposerDraft?: boolean;
    }): Promise<HostContextSnapshot> => {
      if (adapter.host !== 'pdf') {
        return runContextRefreshOnce();
      }
      if (options?.preserveComposerDraft) {
        contextRefreshPreserveDraftRef.current = true;
      }
      if (contextRefreshInFlightRef.current) {
        if (options?.force) {
          contextRefreshQueuedRef.current = true;
        }
        const inFlightSnap = await contextRefreshInFlightRef.current;
        if (contextRefreshInFlightRef.current) {
          return contextRefreshInFlightRef.current;
        }
        return inFlightSnap;
      }

      const loop = (async () => {
        const takePreserveDraft = () => {
          const v = contextRefreshPreserveDraftRef.current;
          contextRefreshPreserveDraftRef.current = false;
          return v;
        };
        let latest = await runContextRefreshOnce(takePreserveDraft());
        while (contextRefreshQueuedRef.current) {
          contextRefreshQueuedRef.current = false;
          latest = await runContextRefreshOnce(takePreserveDraft());
        }
        return latest;
      })();

      contextRefreshInFlightRef.current = loop;
      try {
        return await loop;
      } finally {
        if (contextRefreshInFlightRef.current === loop) {
          contextRefreshInFlightRef.current = null;
        }
      }
    },
    [adapter.host, runContextRefreshOnce],
  );

  const getCurrentDocId = useCallback((): string | undefined => {
    if (adapter.host === 'pdf') {
      const fp = contextSnapRef.current?.pdfState?.filePath?.trim();
      return fp ? fp.replace(/\//g, '\\').toLowerCase() : undefined;
    }
    try {
      const rawUrl = typeof Office !== 'undefined' ? Office?.context?.document?.url : '';
      if (typeof rawUrl === 'string' && rawUrl.trim()) {
        return rawUrl.trim().replace(/\//g, '\\').toLowerCase();
      }
    } catch {
      // ignore
    }
    const name = getOfficeDocumentFileName();
    return name ? name.toLowerCase() : undefined;
  }, [adapter.host]);

  const refreshWorkspace = useCallback(async () => {
    try {
      const list = await listWorkspaceArtifacts();
      setWorkspaceArtifacts(list);
    } catch {
      // ignore if server still booting
    }
  }, []);

  const refreshHistory = useCallback(async () => {
    setLoadingHistory(true);
    setHistoryError(null);
    try {
      const res = await listConversations();
      setHistoryItems(res.conversations);
      setHistoryDir(res.dir);
    } catch (err) {
      setHistoryError(err instanceof Error ? err.message : String(err));
    } finally {
      setLoadingHistory(false);
    }
  }, []);

  const pushSelectionToHub = useCallback(
    async (
      quote: SelectionQuote | null,
      options: { force?: boolean; reason: SelectionSyncReason; gestureId?: number },
    ) => {
      if (adapter.host === 'browser') return;
      const bKey = quote?.boundsPt
        ? `${Math.round(quote.boundsPt.left)},${Math.round(quote.boundsPt.top)},${Math.round(quote.boundsPt.width)},${Math.round(quote.boundsPt.height)}`
        : '';
      const reportKey = quote
        ? `1\0${quote.kind || 'text'}\0${bKey}\0${quote.source}\0${quote.label}\0${quote.text}`
        : '0';
      if (!options.force && lastReportedSelectionKeyRef.current === reportKey) {
        return;
      }
      const docId = getCurrentDocId();
      const ok = await reportSelectionState(
        quote
          ? {
              host: adapter.host,
              hasSelection: true,
              kind: quote.kind,
              boundsPt: quote.boundsPt,
              source: quote.source,
              label: quote.label,
              text: quote.text,
              clientId: clientIdRef.current,
              docId,
              gestureId: options.gestureId,
              reason: options.reason,
            }
          : {
              host: adapter.host,
              hasSelection: false,
              clientId: clientIdRef.current,
              docId,
              gestureId: options.gestureId,
              reason: options.reason,
            },
      );
      if (ok) {
        lastReportedSelectionKeyRef.current = reportKey;
      }
    },
    [adapter.host, getCurrentDocId],
  );

  const syncLiveSelection = useCallback(
    (reason: SelectionSyncReason, gestureId?: number, attempt = 0, isProbeFollowup = false) => {
      if (!adapter.getLiveSelection) return;

      if (!isProbeFollowup && selectionFollowupTimerRef.current !== null) {
        window.clearTimeout(selectionFollowupTimerRef.current);
        selectionFollowupTimerRef.current = null;
      }
      if (attempt === 0 && selectionRetryTimerRef.current !== null) {
        window.clearTimeout(selectionRetryTimerRef.current);
        selectionRetryTimerRef.current = null;
      }

      if (selectionInFlightRef.current) {
        const prev = selectionQueuedRef.current;
        const nextReason: SelectionSyncReason =
          reason === 'probe' || prev?.reason === 'probe' ? 'probe' : reason;
        const nextGestureId = gestureId ?? prev?.gestureId;
        selectionQueuedRef.current = { reason: nextReason, gestureId: nextGestureId };
        return;
      }

      selectionInFlightRef.current = true;
      const epoch = ++selectionSyncEpochRef.current;

      void (async () => {
        try {
          const next = await adapter.getLiveSelection!({ reason });

          // Report true Office selection state to Hub so the floating bubble knows when text is selected.
          // Do NOT auto-populate the composer quote; quotes are only added explicitly from the floating bubble.
          if (next || !(reason === 'focus' && adapter.host === 'powerpoint')) {
            await pushSelectionToHub(next, {
              force: reason === 'selection_event' || reason === 'manual' || reason === 'probe',
              reason,
              gestureId,
            });
          }

          // On double/triple-click, Office may commit the text selection a few dozen ms after WM_LBUTTONUP.
          // Schedule one quick follow-up read when the first probe returns empty.
          if (
            reason === 'probe' &&
            !next &&
            !isProbeFollowup &&
            epoch === selectionSyncEpochRef.current &&
            !selectionQueuedRef.current
          ) {
            selectionFollowupTimerRef.current = window.setTimeout(() => {
              selectionFollowupTimerRef.current = null;
              syncLiveSelection('probe', gestureId, 0, true);
            }, 120);
          }
        } catch {
          // Retry transient Office host-busy errors (e.g. during rapid clicks or dialogs)
          if (attempt < 2 && epoch === selectionSyncEpochRef.current && !selectionQueuedRef.current) {
            const delayMs = attempt === 0 ? 70 : 180;
            selectionRetryTimerRef.current = window.setTimeout(() => {
              selectionRetryTimerRef.current = null;
              syncLiveSelection(reason, gestureId, attempt + 1, isProbeFollowup);
            }, delayMs);
          }
        } finally {
          selectionInFlightRef.current = false;
          const queued = selectionQueuedRef.current;
          if (queued) {
            selectionQueuedRef.current = null;
            syncLiveSelection(queued.reason, queued.gestureId);
          }
        }
      })();
    },
    [adapter, pushSelectionToHub],
  );

  const appendPendingQuote = useCallback(
    (quote: SelectionQuote) => {
      const trimmedText = quote.text.trim();
      if (!trimmedText) return;
      const normalizedSource = quote.source || `${adapter.host}:selection`;
      const normalizedLabel = quote.label || '当前选区';
      setPendingQuotes((prev) => {
        const duplicate = prev.some(
          (item) =>
            item.source === normalizedSource &&
            item.label === normalizedLabel &&
            item.text === trimmedText,
        );
        if (duplicate) return prev;
        const now = Date.now();
        return [
          ...prev,
          {
            id: `qt_${now.toString(36)}_${Math.random().toString(36).slice(2, 6)}`,
            host: adapter.host,
            source: normalizedSource,
            label: normalizedLabel,
            text: trimmedText,
            createdAt: now,
          },
        ];
      });
    },
    [adapter.host],
  );

  const handleDeleteQuote = useCallback((id: string) => {
    setPendingQuotes((prev) => {
      const next = prev.filter((q) => q.id !== id);
      if (next.length <= 1) {
        setQuotesTrayExpanded(false);
      }
      return next;
    });
  }, []);

  const chatQuotes = useMemo(
    () => pendingQuotes.filter(isChatQuote),
    [pendingQuotes],
  );
  const docQuotes = useMemo(
    () => pendingQuotes.filter((q) => !isChatQuote(q)),
    [pendingQuotes],
  );

  const handleClearDocQuotes = useCallback(() => {
    setPendingQuotes((prev) => prev.filter(isChatQuote));
    setQuotesTrayExpanded(false);
  }, []);

  const updateChatSelectionBubble = useCallback(() => {
    const feed = messageFeedRef.current;
    const sel = window.getSelection();
    if (!feed || !sel || sel.isCollapsed || sel.rangeCount === 0) {
      setChatSelectionBubble(null);
      return;
    }
    const text = sel.toString().trim();
    if (!text) {
      setChatSelectionBubble(null);
      return;
    }
    const range = sel.getRangeAt(0);
    if (!feed.contains(range.commonAncestorContainer)) {
      setChatSelectionBubble(null);
      return;
    }
    const rect = range.getBoundingClientRect();
    if (rect.width === 0 && rect.height === 0) {
      setChatSelectionBubble(null);
      return;
    }
    const top =
      rect.top >= 44
        ? Math.max(8, Math.round(rect.top - 34))
        : Math.min(window.innerHeight - 40, Math.round(rect.bottom + 6));
    const desiredLeft = Math.round(rect.left + rect.width / 2 - 30);
    const left = Math.max(8, Math.min(desiredLeft, window.innerWidth - 76));
    setChatSelectionBubble({ text, top, left });
  }, []);

  const handleAddChatQuote = useCallback(() => {
    if (!chatSelectionBubble) return;
    const trimmed = chatSelectionBubble.text.trim();
    if (!trimmed) {
      setChatSelectionBubble(null);
      return;
    }
    const newQuote: PendingQuoteItem = {
      id: `qt_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`,
      host: adapter.host,
      source: CHAT_QUOTE_SOURCE,
      label: '对话引用',
      text: trimmed,
      createdAt: Date.now(),
    };
    setPendingQuotes((prev) => [...prev, newQuote]);
    window.getSelection()?.removeAllRanges();
    setChatSelectionBubble(null);
    setComposerHighlight(true);
    window.setTimeout(() => setComposerHighlight(false), 600);
    composerRef.current?.insertQuote(newQuote);
  }, [adapter.host, chatSelectionBubble]);

  const handleComposerChange = useCallback((payload: RichComposerChangePayload) => {
    if (!suppressComposerEditTrackRef.current) {
      lastComposerEditAtRef.current = Date.now();
    }
    pdfSessionStateRef.current = {
      ...pdfSessionStateRef.current,
      inputText: payload.plainText,
    };
    setInputText(payload.plainText);
    const keepIds = new Set(payload.quoteIds);
    setPendingQuotes((prev) => {
      const next = prev.filter((q) => !isChatQuote(q) || keepIds.has(q.id));
      return next.length === prev.length ? prev : next;
    });
  }, []);

  useEffect(() => {
    const onSelectionChange = () => {
      if (isDraggingInFeedRef.current) return;
      const feed = messageFeedRef.current;
      const sel = window.getSelection();
      if (
        !feed ||
        !sel ||
        sel.isCollapsed ||
        sel.rangeCount === 0 ||
        !sel.toString().trim() ||
        !feed.contains(sel.getRangeAt(0).commonAncestorContainer)
      ) {
        setChatSelectionBubble(null);
      }
    };
    const onMouseUp = () => {
      if (!isDraggingInFeedRef.current) return;
      isDraggingInFeedRef.current = false;
      window.requestAnimationFrame(() => {
        updateChatSelectionBubble();
      });
    };
    const onResize = () => {
      setChatSelectionBubble(null);
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setChatSelectionBubble(null);
      }
    };
    document.addEventListener('selectionchange', onSelectionChange);
    window.addEventListener('mouseup', onMouseUp);
    window.addEventListener('resize', onResize);
    document.addEventListener('keydown', onKeyDown);
    return () => {
      document.removeEventListener('selectionchange', onSelectionChange);
      window.removeEventListener('mouseup', onMouseUp);
      window.removeEventListener('resize', onResize);
      document.removeEventListener('keydown', onKeyDown);
    };
  }, [updateChatSelectionBubble]);

  useEffect(() => {
    void (async () => {
      try {
        const cfg = await fetchConfig();
        setConfig(cfg);
      } catch {
        // ignore if server is still booting
      }
    })();
    void refreshContext();
    void refreshWorkspace();
    syncLiveSelection('init');

    const unsubscribeSelection = adapter.subscribeSelectionChanged?.(() => {
      if (selectionDebounceRef.current !== null) {
        window.clearTimeout(selectionDebounceRef.current);
      }
      selectionDebounceRef.current = window.setTimeout(() => {
        selectionDebounceRef.current = null;
        syncLiveSelection('selection_event');
      }, 30);
    });

    const handleFocusSync = () => {
      // Only refresh local Hub workspace over HTTP on window focus.
      // Calling Office.js (Word.run/Excel.run/PowerPoint.run) or Office COM here
      // while a picture/shape is selected causes Office to reclaim Win32 focus
      // back to the selected object right as the user clicks into the composer.
      void refreshWorkspace();
      if (adapter.host === 'pdf') {
        const now = Date.now();
        if (now - lastPdfFocusRefreshRef.current >= 200) {
          lastPdfFocusRefreshRef.current = now;
          void refreshContext({ force: true });
        }
      }
    };
    const handleVisibilitySync = () => {
      if (adapter.host === 'pdf' && document.visibilityState === 'visible') {
        lastPdfFocusRefreshRef.current = Date.now();
        void refreshContext({ force: true });
      }
    };
    window.addEventListener('focus', handleFocusSync);
    document.addEventListener('visibilitychange', handleVisibilitySync);
    return () => {
      window.removeEventListener('focus', handleFocusSync);
      document.removeEventListener('visibilitychange', handleVisibilitySync);
      unsubscribeSelection?.();
      if (selectionDebounceRef.current !== null) {
        window.clearTimeout(selectionDebounceRef.current);
        selectionDebounceRef.current = null;
      }
      if (selectionRetryTimerRef.current !== null) {
        window.clearTimeout(selectionRetryTimerRef.current);
        selectionRetryTimerRef.current = null;
      }
      if (selectionFollowupTimerRef.current !== null) {
        window.clearTimeout(selectionFollowupTimerRef.current);
        selectionFollowupTimerRef.current = null;
      }
    };
  }, [adapter, refreshContext, refreshWorkspace, syncLiveSelection]);

  useEffect(() => {
    scrollEndRef.current?.scrollIntoView({ behavior: 'smooth' });
  }, [messages]);

  useEffect(() => {
    isStreamingRef.current = isStreaming;
  }, [isStreaming]);

  useEffect(() => {
    if (!showPermissionMenu) return;
    const handlePointerDown = (e: MouseEvent) => {
      if (permissionMenuRef.current && !permissionMenuRef.current.contains(e.target as Node)) {
        setShowPermissionMenu(false);
      }
    };
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setShowPermissionMenu(false);
      }
    };
    document.addEventListener('mousedown', handlePointerDown);
    document.addEventListener('keydown', handleKeyDown);
    return () => {
      document.removeEventListener('mousedown', handlePointerDown);
      document.removeEventListener('keydown', handleKeyDown);
    };
  }, [showPermissionMenu]);

  useEffect(() => {
    if (!showSkillsMenu) return;
    const handlePointerDown = (e: MouseEvent) => {
      const target = e.target as Node;
      if (
        skillsMenuRef.current &&
        !skillsMenuRef.current.contains(target) &&
        !(skillsTriggerRef.current && skillsTriggerRef.current.contains(target))
      ) {
        setShowSkillsMenu(false);
      }
    };
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setShowSkillsMenu(false);
      }
    };
    document.addEventListener('mousedown', handlePointerDown);
    document.addEventListener('keydown', handleKeyDown);
    return () => {
      document.removeEventListener('mousedown', handlePointerDown);
      document.removeEventListener('keydown', handleKeyDown);
    };
  }, [showSkillsMenu]);

  useEffect(() => {
    if (!showHelp) return;
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setShowHelp(false);
      }
    };
    document.addEventListener('keydown', handleKeyDown);
    return () => document.removeEventListener('keydown', handleKeyDown);
  }, [showHelp]);

  useEffect(() => {
    if (adapter.host !== 'pdf' || !showPdfSnapshots) return;
    let polling = false;
    const timer = window.setInterval(() => {
      if (polling || isStreamingRef.current) return;
      polling = true;
      void refreshContext().finally(() => {
        polling = false;
      });
    }, 2000);
    return () => window.clearInterval(timer);
  }, [adapter.host, showPdfSnapshots, refreshContext]);

  const activePermissionOption = useMemo(
    () =>
      PERMISSION_MODE_OPTIONS.find((opt) => opt.id === permissionMode) ||
      PERMISSION_MODE_OPTIONS[1]!,
    [permissionMode],
  );

  useEffect(() => {
    try {
      const docKey =
        adapter.host === 'pdf'
          ? contextSnap.pdfState?.docKey || pdfSessionManagerRef.current.getBoundDocKey()
          : undefined;
      const key = getCommentsStorageKey(adapter.host, docKey);
      if (!key) return;
      if (pendingComments.length === 0) {
        sessionStorage.removeItem(key);
      } else {
        sessionStorage.setItem(key, JSON.stringify(pendingComments));
      }
    } catch {
      // ignore storage quota errors
    }
  }, [adapter.host, contextSnap.pdfState?.docKey, pendingComments]);

  useEffect(() => {
    try {
      const docKey =
        adapter.host === 'pdf'
          ? contextSnap.pdfState?.docKey || pdfSessionManagerRef.current.getBoundDocKey()
          : undefined;
      const key = getQuotesStorageKey(adapter.host, docKey);
      if (!key) return;
      const docOnly = pendingQuotes.filter((q) => !isChatQuote(q));
      if (docOnly.length === 0) {
        sessionStorage.removeItem(key);
      } else {
        sessionStorage.setItem(key, JSON.stringify(docOnly));
      }
    } catch {
      // ignore storage quota errors
    }
  }, [adapter.host, contextSnap.pdfState?.docKey, pendingQuotes]);

  useEffect(() => {
    if (adapter.host === 'browser') return;

    const focusComposer = () => {
      setComposerHighlight(true);
      composerRef.current?.focus();
      window.setTimeout(() => {
        composerRef.current?.focus();
      }, 30);
      window.setTimeout(() => setComposerHighlight(false), 900);
    };

    const unsubscribe = subscribeBubbleActions(
      (ev) => {
      if (ev.host && ev.host !== adapter.host) return;
      if (ev.targetClientId && ev.targetClientId !== clientIdRef.current) return;
      if (ev.id) {
        if (seenBubbleEventIdsRef.current.has(ev.id)) return;
        seenBubbleEventIdsRef.current.add(ev.id);
        if (seenBubbleEventIdsRef.current.size > 200) {
          const oldest = seenBubbleEventIdsRef.current.values().next().value;
          if (oldest) seenBubbleEventIdsRef.current.delete(oldest);
        }
      }
      void (async () => {
        if (adapter.host === 'pdf') {
          await refreshContext({ force: true });
        }
        const curDocId = getCurrentDocId();
        const normDoc = (d: string) => d.trim().replace(/\//g, '\\').toLowerCase();
        const docMismatch = Boolean(
          ev.targetDocId && curDocId && normDoc(ev.targetDocId) !== normDoc(curDocId),
        );
        let resolvedQuote: SelectionQuote | null = ev.selection?.text
          ? {
              source: ev.selection.source || `${adapter.host}:selection`,
              label: ev.selection.label || '当前选区',
              text: ev.selection.text,
              kind: ev.selection.kind,
            }
          : null;

        if (!resolvedQuote && !docMismatch) {
          try {
            if (adapter.getLiveSelection) {
              resolvedQuote = await adapter.getLiveSelection();
            }
          } catch {
            // ignore if Office is transiently busy
          }
        }

        const appendCapturedImages = (items: AttachmentItem[]) => {
          if (items.length === 0) return;
          setAttachments((prev) => {
            const existing = new Set(prev.map((a) => `${a.name}\0${a.sizeBytes}`));
            const added = items.filter((a) => !existing.has(`${a.name}\0${a.sizeBytes}`));
            return added.length > 0 ? [...prev, ...added] : prev;
          });
        };

        if (docMismatch) {
          if (resolvedQuote) appendPendingQuote(resolvedQuote);
          if (ev.prompt?.trim()) {
            setInputText(ev.prompt.trim());
            composerRef.current?.setText(ev.prompt.trim());
          }
          showToast('info', '悬浮操作来自另一份文档，已保留为草稿而未自动发送');
          focusComposer();
          return;
        }

        if (ev.action === 'quote') {
          if (resolvedQuote) {
            appendPendingQuote(resolvedQuote);
          }
          focusComposer();
          if (resolvedQuote?.kind === 'visual' && adapter.captureSelectionImages) {
            let capturedImages: AttachmentItem[] = [];
            try {
              capturedImages = await adapter.captureSelectionImages(resolvedQuote);
            } catch {
              capturedImages = [];
            }
            appendCapturedImages(capturedImages);
            focusComposer();
          }
          void requestTaskpaneFocus(adapter.host);
          return;
        }

        let capturedImages: AttachmentItem[] = [];
        if (resolvedQuote?.kind === 'visual' && adapter.captureSelectionImages) {
          try {
            capturedImages = await adapter.captureSelectionImages(resolvedQuote);
          } catch {
            capturedImages = [];
          }
        }

        if (ev.action === 'comment') {
          const commentText = (ev.prompt || '').trim();
          if (!commentText) return;
          const now = Date.now();
          const newItem: PendingCommentItem = {
            id: `cmt_${now.toString(36)}_${Math.random().toString(36).slice(2, 6)}`,
            host: adapter.host,
            source: resolvedQuote?.source || `${adapter.host}:selection`,
            label: resolvedQuote?.label || '当前选区',
            quotedText: resolvedQuote?.text || '',
            comment: commentText,
            createdAt: now,
            updatedAt: now,
          };
          setPendingComments((prev) => [...prev, newItem]);
          appendCapturedImages(capturedImages);
          return;
        }

        if (ev.action === 'ask' && ev.prompt?.trim()) {
          if (isStreamingRef.current) {
            if (resolvedQuote) {
              appendPendingQuote(resolvedQuote);
            }
            appendCapturedImages(capturedImages);
            setInputText(ev.prompt.trim());
            composerRef.current?.setText(ev.prompt.trim());
            focusComposer();
          } else {
            await handleSendRef.current(
              ev.prompt.trim(),
              undefined,
              resolvedQuote || undefined,
              capturedImages.length > 0 ? capturedImages : undefined,
            );
          }
        } else {
          if (resolvedQuote) {
            appendPendingQuote(resolvedQuote);
          }
          appendCapturedImages(capturedImages);
          focusComposer();
        }
      })();
    },
    {
      host: adapter.host,
      clientId: clientIdRef.current,
      docId: getCurrentDocId(),
      onSelectionProbe: (probe) => {
        if (probe.host !== adapter.host) return;
        if (selectionDebounceRef.current !== null) {
          window.clearTimeout(selectionDebounceRef.current);
          selectionDebounceRef.current = null;
        }
        syncLiveSelection('probe', probe.gestureId);
      },
      onPdfContextChanged:
        adapter.host === 'pdf'
          ? () => {
              void refreshContext({ force: true });
            }
          : undefined,
    },
    );

    return () => unsubscribe();
  }, [adapter, appendPendingQuote, getCurrentDocId, refreshContext, showToast, syncLiveSelection]);

  const activeProvider = useMemo(() => {
    if (!config) return undefined;
    return (
      config.providers.find((p) => p.id === config.activeProviderId) || config.providers[0]
    );
  }, [config]);

  const hostSkills = useMemo(() => {
    const merged = [...BUILTIN_SKILLS, ...(config?.customSkills || [])];
    return merged.filter((s) => s.host === adapter.host || s.host === 'common');
  }, [adapter.host, config?.customSkills]);

  const autocompleteItems = useMemo(() => {
    if (!triggerState.trigger) return [] as Array<{
      id: string;
      kind: 'skill' | 'workspace';
      title: string;
      subtitle: string;
      replacement: string;
      badge?: string;
    }>;
    const q = triggerState.query.trim().toLowerCase();
    if (triggerState.trigger === '/') {
      return hostSkills
        .filter(
          (s) =>
            !q ||
            s.name.toLowerCase().includes(q) ||
            (s.description || '').toLowerCase().includes(q),
        )
        .slice(0, 15)
        .map((s) => ({
          id: `sk_${s.id}`,
          kind: 'skill' as const,
          title: s.name,
          subtitle: s.description || s.prompt.slice(0, 40),
          replacement: s.prompt,
          badge: s.id.startsWith('custom_') ? '自定义' : undefined,
        }));
    }
    return workspaceArtifacts
      .filter(
        (a) =>
          !q ||
          a.title.toLowerCase().includes(q) ||
          a.sourceHost.toLowerCase().includes(q),
      )
      .slice(0, 8)
      .map((a) => ({
        id: `ws_${a.id}`,
        kind: 'workspace' as const,
        title: a.title,
        subtitle: `${a.sourceHost} · ${a.kind}`,
        replacement: `@「${a.title}」 `,
        badge: a.sourceHost,
      }));
  }, [triggerState, hostSkills, workspaceArtifacts]);

  useEffect(() => {
    setAutocompleteIdx(0);
  }, [triggerState.trigger, triggerState.query]);

  const handleSelectAutocomplete = useCallback(
    (item: (typeof autocompleteItems)[number]) => {
      composerRef.current?.replaceActiveTriggerToken(item.replacement);
      setTriggerState({ trigger: null, query: '' });
      setAutocompleteIdx(0);
    },
    [],
  );

  const handleAutocompleteKey = useCallback(
    (key: 'ArrowUp' | 'ArrowDown' | 'Enter' | 'Tab' | 'Escape'): boolean => {
      if (!triggerState.trigger || autocompleteItems.length === 0) {
        if (key === 'Escape' && triggerState.trigger) {
          setTriggerState({ trigger: null, query: '' });
          return true;
        }
        return false;
      }
      if (key === 'ArrowDown') {
        setAutocompleteIdx((i) => (i + 1) % autocompleteItems.length);
        return true;
      }
      if (key === 'ArrowUp') {
        setAutocompleteIdx((i) => (i - 1 + autocompleteItems.length) % autocompleteItems.length);
        return true;
      }
      if (key === 'Enter' || key === 'Tab') {
        const chosen = autocompleteItems[autocompleteIdx] || autocompleteItems[0];
        if (chosen) {
          handleSelectAutocomplete(chosen);
          return true;
        }
      }
      if (key === 'Escape') {
        setTriggerState({ trigger: null, query: '' });
        return true;
      }
      return false;
    },
    [triggerState.trigger, autocompleteItems, autocompleteIdx, handleSelectAutocomplete],
  );

  const undoState = useMemo(() => {
    void undoVersion;
    void contextSnap.pdfState?.filePath;
    return adapter.getUndoState ? adapter.getUndoState() : { canUndo: false };
  }, [adapter, undoVersion, contextSnap.pdfState?.filePath]);

  const undoDepth = useMemo(() => {
    void undoVersion;
    void contextSnap.pdfState?.filePath;
    return adapter.getUndoDepth ? adapter.getUndoDepth() : 0;
  }, [adapter, undoVersion, contextSnap.pdfState?.filePath]);

  const latestTurnCheckpoint = useMemo(() => {
    void undoVersion;
    const norm = (p: string) => p.trim().replace(/\//g, '\\').toLowerCase();
    const activeFp = contextSnap.pdfState?.filePath ? norm(contextSnap.pdfState.filePath) : '';
    for (let i = messages.length - 1; i >= 0; i -= 1) {
      const m = messages[i]!;
      const cp = turnCheckpoints[m.id];
      if (!cp) continue;
      if (adapter.host === 'pdf' && cp.filePath && activeFp && norm(cp.filePath) !== activeFp) {
        continue;
      }
      if (cp.startSeq !== undefined && adapter.getTurnUndoSummary) {
        const summary = adapter.getTurnUndoSummary(cp.startSeq, undefined, cp.filePath);
        if (summary.count <= 0) continue;
        return {
          msgId: m.id,
          startDepth: cp.startDepth,
          startSeq: cp.startSeq,
          filePath: cp.filePath,
          remaining: summary.count,
          restorableCount: summary.restorableCount,
          nonRestorableLabels: summary.nonRestorableLabels,
        };
      }
      if (undoDepth <= cp.startDepth) continue;
      return {
        msgId: m.id,
        startDepth: cp.startDepth,
        startSeq: cp.startSeq,
        filePath: cp.filePath,
        remaining: undoDepth - cp.startDepth,
        restorableCount: undoDepth - cp.startDepth,
        nonRestorableLabels: [] as string[],
      };
    }
    return null;
  }, [adapter, contextSnap.pdfState?.filePath, messages, turnCheckpoints, undoDepth, undoVersion]);

  const historyAttachments = useMemo(() => {
    const out: Array<{
      msgId: string;
      attId: string;
      name: string;
      mimeType: string;
      sizeBytes: number;
    }> = [];
    for (const msg of messages) {
      if (msg.role === 'user' && msg.attachments && msg.attachments.length > 0) {
        for (const att of msg.attachments) {
          out.push({
            msgId: msg.id,
            attId: att.id,
            name: att.name,
            mimeType: att.mimeType,
            sizeBytes: att.sizeBytes,
          });
        }
      }
    }
    return out;
  }, [messages]);

  const handleRemoveHistoryAttachment = useCallback((msgId: string, attId: string) => {
    setMessages((prev) =>
      prev.map((m) => {
        if (m.id !== msgId || !m.attachments) return m;
        const nextAtts = m.attachments.filter((a) => a.id !== attId);
        return { ...m, attachments: nextAtts.length > 0 ? nextAtts : undefined };
      }),
    );
  }, []);

  const handleClearAllHistoryAttachments = useCallback(() => {
    setMessages((prev) =>
      prev.map((m) =>
        m.role === 'user' && m.attachments?.length ? { ...m, attachments: undefined } : m,
      ),
    );
    showToast('info', '已从历史上下文移除旧附件，后续请求不再重复发送');
  }, [showToast]);

  const handleToggleWebSearch = async () => {
    if (!config) return;
    const nextVal = !config.enableWebSearch;
    setConfig({ ...config, enableWebSearch: nextVal });
    try {
      const saved = await saveConfig({ enableWebSearch: nextVal });
      setConfig(saved);
    } catch {
      // keep optimistic state
    }
  };

  const handleFilesSelected = async (fileList: FileList | File[] | null) => {
    if (!fileList || fileList.length === 0) return;
    const added: AttachmentItem[] = [];
    const errors: string[] = [];
    for (const f of Array.from(fileList)) {
      try {
        added.push(await readFileAsAttachment(f));
      } catch (err) {
        errors.push(err instanceof Error ? err.message : `文件「${f.name}」读取失败`);
      }
    }
    if (added.length > 0) {
      setAttachments((prev) => [...prev, ...added]);
    }
    if (errors.length > 0) {
      showToast('error', errors.join('；'));
    }
  };

  const locateSelectionAnchor = useCallback(
    async (anchor: {
      host: HostAdapter['host'];
      source: string;
      label: string;
      text: string;
    }) => {
      try {
        if (anchor.host === 'word') {
          if (/^word:(inline|shape):/.test(anchor.source)) return;
          const firstLine = anchor.text
            .split(/\r?\n/)
            .map((l) => l.trim())
            .find((l) => l.length > 0);
          const query = (firstLine || anchor.text.trim()).slice(0, 120).trim();
          if (query) {
            try {
              await adapter.navigateToCitation({
                host: 'word',
                kind: 'search',
                query,
                label: anchor.label,
              });
              return;
            } catch {
              // Fall back to paragraph index if text was edited or spans multiple paragraphs
            }
          }
          const paraMatch = /^word:p:(\d+)/.exec(anchor.source);
          if (paraMatch) {
            await adapter.navigateToCitation({
              host: 'word',
              kind: 'paragraph',
              index: Number.parseInt(paraMatch[1]!, 10),
              label: anchor.label,
            });
          }
        } else if (anchor.host === 'excel' && anchor.source) {
          if (/^excel:visual:/.test(anchor.source)) return;
          await adapter.navigateToCitation({
            host: 'excel',
            kind: 'range',
            address: anchor.source,
            label: anchor.label,
          });
        } else if (anchor.host === 'powerpoint' && anchor.source) {
          const slideMatch = /^ppt:slide:(\d+)(?::(.+))?$/.exec(anchor.source);
          if (slideMatch) {
            await adapter.navigateToCitation({
              host: 'powerpoint',
              kind: 'slide',
              slideIndex: Number.parseInt(slideMatch[1]!, 10),
              shapeId: slideMatch[2] || undefined,
              label: anchor.label,
            });
          }
        } else if (anchor.host === 'pdf' && anchor.source) {
          const pageMatch = /^pdf:page:(\d+)/.exec(anchor.source);
          const pageNum = pageMatch ? Number.parseInt(pageMatch[1]!, 10) : 1;
          const firstLine = anchor.text
            .split(/\r?\n/)
            .map((l) => l.trim())
            .find((l) => l.length >= 2);
          await adapter.navigateToCitation({
            host: 'pdf',
            kind: 'page',
            page: pageNum,
            search: firstLine ? firstLine.slice(0, 60) : undefined,
            label: anchor.label,
          });
        }
      } catch (err) {
        if (anchor.host === 'pdf') {
          showToast('error', err instanceof Error ? err.message : 'PDF 定位失败');
        }
      }
    },
    [adapter, showToast],
  );

  const handleLocateComment = useCallback(
    async (item: PendingCommentItem) => {
      await locateSelectionAnchor({
        host: item.host,
        source: item.source,
        label: item.label,
        text: item.quotedText,
      });
    },
    [locateSelectionAnchor],
  );

  const handleLocateQuote = useCallback(
    async (item: PendingQuoteItem) => {
      await locateSelectionAnchor({
        host: item.host,
        source: item.source,
        label: item.label,
        text: item.text,
      });
    },
    [locateSelectionAnchor],
  );

  const handleCitationClick = async (target: CitationTarget) => {
    try {
      await adapter.navigateToCitation(target);
    } catch (err) {
      if (target.host === 'pdf') {
        showToast('error', err instanceof Error ? err.message : 'PDF 定位失败');
      }
    }
  };

  const handleUndoMutation = async () => {
    if (!adapter.undoLastMutation || undoBusyRef.current) return;
    undoBusyRef.current = true;
    setUndoBusy(true);
    try {
      const res = await adapter.undoLastMutation();
      showToast(res.ok ? 'info' : 'error', res.message);
      setUndoVersion((v) => v + 1);
      await refreshContext();
    } catch (err) {
      showToast('error', err instanceof Error ? err.message : '撤销失败');
    } finally {
      undoBusyRef.current = false;
      setUndoBusy(false);
    }
  };

  const handleRollbackTurn = async (startDepth: number, startSeq?: number, filePath?: string) => {
    if ((!adapter.undoSinceSequence && !adapter.undoToDepth) || undoBusyRef.current) return;
    undoBusyRef.current = true;
    setUndoBusy(true);
    try {
      const res =
        startSeq !== undefined && adapter.undoSinceSequence
          ? await adapter.undoSinceSequence(startSeq, undefined, filePath)
          : await adapter.undoToDepth!(startDepth);
      showToast(res.ok ? 'info' : 'error', res.message);
      if (res.ok) {
        setTurnCheckpoints((prev) => {
          const next: Record<
            string,
            { startDepth: number; startSeq?: number; count: number; filePath?: string }
          > = {};
          for (const [k, v] of Object.entries(prev)) {
            if (startSeq !== undefined && v.startSeq !== undefined) {
              if (v.startSeq < startSeq) next[k] = v;
            } else if (v.startDepth < startDepth) {
              next[k] = v;
            }
          }
          return next;
        });
      }
      setUndoVersion((v) => v + 1);
      await refreshContext();
    } catch (err) {
      showToast('error', err instanceof Error ? err.message : '回滚失败');
    } finally {
      undoBusyRef.current = false;
      setUndoBusy(false);
    }
  };

  const handleStop = () => {
    const res = turnManagerRef.current.stopActiveTurn();
    if (res.hadInFlightWrite) {
      setStoppingInFlightCount((c) => c + 1);
      showToast('info', '正在结束，等待宿主确认已发出写入的执行结果…');
    }
    isStreamingRef.current = false;
    setIsStreaming(false);
  };

  const executeTurn = async (
    nextHistory: UIMessage[],
    effectiveMode: PermissionMode,
    options?: { replaceHistory?: boolean },
  ) => {
    if (!config || !activeProvider || isStreamingRef.current) return;

    const turnBoundFilePath = contextSnapRef.current?.pdfState?.filePath;
    const turnBoundDocKey =
      adapter.host === 'pdf' ? pdfSessionManagerRef.current.getBoundDocKey() : null;

    const assistantId = `a_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 5)}`;
    const assistantMsg: UIMessage = {
      id: assistantId,
      role: 'assistant',
      text: '',
      thinking: '',
      toolCalls: [],
      createdAt: Date.now(),
    };

    const convId =
      activeConversationIdRef.current ||
      `conv_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 8)}`;
    if (!activeConversationIdRef.current) {
      activeConversationIdRef.current = convId;
      setActiveConversationId(convId);
    }
    const modelUsed = config.activeModel || activeProvider.defaultModel;
    let finalAssistantMsg = assistantMsg;

    const initialTurnMessages = [...nextHistory, assistantMsg];
    if (options?.replaceHistory) {
      turnManagerRef.current.replaceConversationMessages(convId, initialTurnMessages);
    } else {
      turnManagerRef.current.registerConversationMessages(convId, initialTurnMessages);
    }
    messagesRef.current = initialTurnMessages;
    setMessages(initialTurnMessages);
    setShowSkillsMenu(false);
    isStreamingRef.current = true;
    setIsStreaming(true);

    const turnHandle = turnManagerRef.current.startTurn();
    let stoppedWithInFlightWrite = false;

    const updateAssistant = (updater: (prev: UIMessage) => UIMessage) => {
      finalAssistantMsg = updater(finalAssistantMsg);
      turnHandle.hasInFlightWrite = Boolean(
        finalAssistantMsg.toolCalls?.some(
          (tc) => tc.category === 'write' && tc.status === 'running',
        ),
      );
      const snapshot = finalAssistantMsg;
      turnManagerRef.current.patchConversationMessage(convId, snapshot, initialTurnMessages);
      if (turnHandle.isCurrent() || activeConversationIdRef.current === convId) {
        setMessages((prev) => {
          const next = prev.map((m) => (m.id === assistantId ? snapshot : m));
          messagesRef.current = next;
          return next;
        });
      }
    };

    const onAbortNotify = () => {
      if (turnHandle.hasInFlightWrite) {
        stoppedWithInFlightWrite = true;
      }
    };
    turnHandle.signal.addEventListener('abort', onAbortNotify, { once: true });

    const requestApproval = (record: UIMessageToolRecord): Promise<ApprovalDecision> =>
      turnHandle.requestApproval(record.request.id);

    const turnStartDepth = adapter.getUndoDepth ? adapter.getUndoDepth() : 0;
    const turnStartSeq = adapter.beginTurn
      ? adapter.beginTurn(turnHandle.token)
      : adapter.getMutationSequence
        ? adapter.getMutationSequence()
        : undefined;

    let turnAppliedMutation = false;
    try {
      await runAgentConversationTurn({
        adapter,
        providerId: activeProvider.id,
        model: modelUsed,
        permissionMode: effectiveMode,
        thinkingLevel: config.thinkingLevel,
        enableWebSearch: config.enableWebSearch,
        enablePythonSandbox: Boolean(config.enablePythonSandbox),
        hasMcpServers: Boolean(config.mcpServers?.some((s) => s.enabled)),
        customSystemPrompt: config.customSystemPrompt,
        brandMemory: config.brandMemory,
        brandRulesEnabled: config.brandRulesEnabled,
        brandRules: config.brandRules,
        workspaceArtifacts,
        history: nextHistory,
        signal: turnHandle.signal,
        turnId: turnHandle.token,
        onAssistantUpdate: updateAssistant,
        requestApproval,
        onWorkspaceChanged: () => void refreshWorkspace(),
        onMutationApplied: () => {
          turnAppliedMutation = true;
          setUndoVersion((v) => v + 1);
        },
      });
    } catch (err) {
      if (!turnHandle.signal.aborted) {
        const errMsg = err instanceof Error ? err.message : String(err);
        updateAssistant((prev) => ({ ...prev, error: errMsg }));
      }
    } finally {
      turnHandle.signal.removeEventListener('abort', onAbortNotify);
      const endDepth = adapter.getUndoDepth ? adapter.getUndoDepth() : 0;
      const endSeq = adapter.getMutationSequence ? adapter.getMutationSequence() : undefined;
      const turnSummary =
        turnStartSeq !== undefined && adapter.getTurnUndoSummary
          ? adapter.getTurnUndoSummary(turnStartSeq, turnHandle.token, turnBoundFilePath)
          : null;
      const recordedCount = turnSummary
        ? turnSummary.count
        : turnStartSeq !== undefined && endSeq !== undefined
          ? Math.max(0, endSeq - turnStartSeq)
          : Math.max(0, endDepth - turnStartDepth);
      const stillOnTurnDoc =
        adapter.host !== 'pdf' ||
        !turnBoundDocKey ||
        pdfSessionManagerRef.current.getBoundDocKey() === turnBoundDocKey;
      if (recordedCount > 0 && stillOnTurnDoc && activeConversationIdRef.current === convId) {
        setTurnCheckpoints((prev) => ({
          ...prev,
          [assistantId]: {
            startDepth: turnStartDepth,
            startSeq: turnStartSeq,
            count: recordedCount,
            filePath: turnBoundFilePath,
          },
        }));
      }
      setUndoVersion((v) => v + 1);
      // Only clean up global streaming state if THIS turn is still the active turn
      const wasStillActive = turnHandle.finish();
      if (wasStillActive) {
        isStreamingRef.current = false;
        setIsStreaming(false);
      }
      if (stoppedWithInFlightWrite) {
        setStoppingInFlightCount((c) => Math.max(0, c - 1));
      }
      const patched = turnManagerRef.current.patchConversationMessage(
        convId,
        finalAssistantMsg,
        initialTurnMessages,
      );
      if (wasStillActive && activeConversationIdRef.current === convId) {
        messagesRef.current = patched.messages;
        pdfSessionStateRef.current = {
          ...pdfSessionStateRef.current,
          activeConversationId: activeConversationIdRef.current,
          messages: patched.messages,
        };
      }
      // Refresh host snapshot on demand (only when a mutation happened or for PDF live state)
      if (turnAppliedMutation || adapter.host === 'pdf') {
        void refreshContext();
      }
      const observedServerVer = turnManagerRef.current.getServerVersion(convId);
      void saveConversation(convId, {
        host: adapter.host,
        model: modelUsed,
        messages: patched.messages,
        ...(observedServerVer !== undefined ? { baseVersion: observedServerVer } : {}),
        ...(options?.replaceHistory && wasStillActive ? { replaceHistory: true } : {}),
        ...(wasStillActive ? {} : { patchMessageId: assistantId }),
      })
        .then((saved) => {
          turnManagerRef.current.setServerVersion(convId, saved.version);
          return refreshHistory();
        })
        .catch(() => {
          // Non-fatal: keep active chat usable if disk write fails transiently
        });
    }
  };

  const handleSend = async (
    overrideText?: string,
    overrideMode?: PermissionMode,
    overrideQuote?: SelectionQuote,
    extraAttachments?: AttachmentItem[],
  ) => {
    if (isStreamingRef.current || sendPendingRef.current) {
      return;
    }

    const isManualComposerSend = overrideText === undefined;
    const prevPdfDocKey =
      adapter.host === 'pdf' ? pdfSessionManagerRef.current.getBoundDocKey() : null;
    if (adapter.host === 'pdf') {
      sendPendingRef.current = true;
      try {
        await refreshContext({ force: true, preserveComposerDraft: isManualComposerSend });
      } finally {
        sendPendingRef.current = false;
      }
      if (isStreamingRef.current) {
        return;
      }
      const afterPdfDocKey = pdfSessionManagerRef.current.getBoundDocKey();
      if (isManualComposerSend && prevPdfDocKey && afterPdfDocKey && prevPdfDocKey !== afterPdfDocKey) {
        showToast('info', '检测到已切换 PDF 文档，已切至当前文档会话，请确认后再发送');
        return;
      }
    }

    const text = (overrideText ?? pdfSessionStateRef.current.inputText).trim();
    const latestPendingComments = pdfSessionStateRef.current.pendingComments;
    const latestPendingQuotes = pdfSessionStateRef.current.pendingQuotes;
    const latestAttachments = pdfSessionStateRef.current.attachments;
    const latestMessages = messagesRef.current;

    const committedComments = isManualComposerSend
      ? (flushCommentEditRef.current ? flushCommentEditRef.current() : latestPendingComments)
      : [];
    const liveSegments = isManualComposerSend ? composerRef.current?.getSegments() || [] : [];
    const hasInlineQuotes = isManualComposerSend && liveSegments.some((s) => s.type === 'quote');
    const attachmentsToSend: AttachmentItem[] = isManualComposerSend
      ? [...latestAttachments, ...(extraAttachments || [])]
      : [...(extraAttachments || [])];
    if (
      (!text && !hasInlineQuotes && attachmentsToSend.length === 0 && committedComments.length === 0) ||
      isStreamingRef.current
    ) {
      return;
    }

    if (!config || !activeProvider) {
      return;
    }

    if (
      !activeProvider.hasApiKey &&
      !activeProvider.baseUrl?.includes('localhost') &&
      !activeProvider.baseUrl?.includes('127.0.0.1')
    ) {
      setShowSettings(true);
      return;
    }

    const effectiveMode = overrideMode ?? permissionMode;
    if (overrideMode && overrideMode !== permissionMode) {
      setPermissionMode(overrideMode);
    }

    const quotesToSend: PendingQuoteItem[] | undefined = overrideQuote
      ? [
          {
            id: `qt_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`,
            host: adapter.host,
            source: overrideQuote.source || `${adapter.host}:selection`,
            label: overrideQuote.label || '当前选区',
            text: overrideQuote.text,
            createdAt: Date.now(),
          },
        ]
      : latestPendingQuotes.length > 0
        ? latestPendingQuotes.map((q) => ({ ...q }))
        : undefined;
    const commentsToSend =
      committedComments.length > 0 ? committedComments.map((c) => ({ ...c })) : undefined;

    const userMsg: UIMessage = {
      id: `u_${Date.now().toString(36)}`,
      role: 'user',
      text: text || (commentsToSend || hasInlineQuotes ? '' : '请分析我上传的附件内容。'),
      segments: hasInlineQuotes ? liveSegments : undefined,
      quotes: quotesToSend,
      comments: commentsToSend,
      attachments: attachmentsToSend.length > 0 ? attachmentsToSend : undefined,
      createdAt: Date.now(),
    };

    const nextHistory = [...latestMessages, userMsg];
    if (isManualComposerSend) {
      setInputText('');
      suppressComposerEditTrackRef.current = true;
      try {
        composerRef.current?.clear();
      } finally {
        suppressComposerEditTrackRef.current = false;
      }
      setAttachments([]);
    }
    if (quotesToSend && !overrideQuote) {
      setPendingQuotes([]);
      setQuotesTrayExpanded(false);
    }
    if (commentsToSend) {
      setPendingComments([]);
    }

    await executeTurn(nextHistory, effectiveMode);
  };

  handleSendRef.current = handleSend;

  const cloneUserMessageForResend = (src: UIMessage): UIMessage => ({
    ...src,
    id: `u_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 5)}`,
    segments: src.segments?.map((s) => ({ ...s })),
    quotes: src.quotes?.map((q) => ({ ...q })),
    comments: src.comments?.map((c) => ({ ...c })),
    attachments: src.attachments?.map((a) => ({ ...a })),
    createdAt: Date.now(),
  });

  const runResendConfirmed = async (
    userIndex: number,
    strategy: 'answer_only' | 'reexecute_preserve_history' | 'replace_readonly_turn',
  ) => {
    const srcUser = messages[userIndex];
    if (!srcUser) return;
    const resentUserMsg = cloneUserMessageForResend(srcUser);

    if (strategy === 'replace_readonly_turn') {
      const removedIds = new Set(messages.slice(userIndex).map((m) => m.id));
      setTurnCheckpoints((prev) => {
        let changed = false;
        const next: Record<
          string,
          { startDepth: number; startSeq?: number; count: number; filePath?: string }
        > = {};
        for (const [k, v] of Object.entries(prev)) {
          if (removedIds.has(k)) {
            changed = true;
          } else {
            next[k] = v;
          }
        }
        return changed ? next : prev;
      });
      await executeTurn([...messages.slice(0, userIndex), resentUserMsg], permissionMode, {
        replaceHistory: true,
      });
      return;
    }

    // Preserve prior executed-write history so the user never loses visibility of applied changes
    const nextHistory = [...messages, resentUserMsg];
    const modeForTurn: PermissionMode =
      strategy === 'answer_only'
        ? 'ask'
        : permissionMode === 'auto'
          ? 'review'
          : permissionMode;
    await executeTurn(nextHistory, modeForTurn);
  };

  const handleResend = async (targetMsg: UIMessage) => {
    if (isStreamingRef.current || !config || !activeProvider) return;
    if (stoppingInFlightCount > 0) {
      showToast('info', '上一轮写入仍在确认结果，请等待完成后再重新发送');
      return;
    }

    if (
      !activeProvider.hasApiKey &&
      !activeProvider.baseUrl?.includes('localhost') &&
      !activeProvider.baseUrl?.includes('127.0.0.1')
    ) {
      setShowSettings(true);
      return;
    }

    const targetIndex = messages.findIndex((m) => m.id === targetMsg.id);
    if (targetIndex < 0) return;

    let userIndex = -1;
    if (targetMsg.role === 'user') {
      userIndex = targetIndex;
    } else {
      for (let i = targetIndex - 1; i >= 0; i -= 1) {
        if (messages[i]?.role === 'user') {
          userIndex = i;
          break;
        }
      }
    }
    if (userIndex < 0) return;

    const isLastUserTurn = !messages.slice(userIndex + 1).some((m) => m.role === 'user');
    // Check if the corresponding assistant response(s) already executed or committed document writes
    let nextUserIdx = messages.length;
    for (let i = userIndex + 1; i < messages.length; i += 1) {
      if (messages[i]?.role === 'user') {
        nextUserIdx = i;
        break;
      }
    }
    const turnSlice = messages.slice(userIndex + 1, nextUserIdx);
    const priorWriteSummaries = turnSlice.flatMap((m) =>
      (m.toolCalls || [])
        .filter((tc) => {
          if (tc.category !== 'write') return false;
          if (tc.status === 'completed' || tc.status === 'running') return true;
          const out = tc.result?.output as { mutationCommitted?: unknown } | undefined;
          return out?.mutationCommitted === true;
        })
        .map((tc) => tc.result?.summary || tc.preview),
    );

    if (priorWriteSummaries.length > 0) {
      setPendingResendConfirm({
        userIndex,
        targetMsg,
        priorWriteSummaries,
      });
      return;
    }

    await runResendConfirmed(
      userIndex,
      isLastUserTurn ? 'replace_readonly_turn' : 'reexecute_preserve_history',
    );
  };

  const handleDecision = (callId: string, decision: ApprovalDecision) => {
    turnManagerRef.current.resolveApproval(callId, decision);
  };

  const handleRunSkill = (skill: PromptSkill) => {
    void handleSend(skill.prompt, skill.recommendedMode);
  };

  const getMessageCopyText = (msg: UIMessage): string => {
    if (msg.role === 'assistant') {
      return msg.text || msg.error || '';
    }

    const hasInlineQuotes = Boolean(
      msg.segments?.some((s) => s.type === 'quote') && msg.quotes?.length,
    );
    const hasComments = Boolean(msg.comments?.length);
    const hasQuotes = Boolean(msg.quotes?.length);

    if (!hasComments && !hasQuotes && !hasInlineQuotes) {
      return msg.text;
    }

    const sections: string[] = [];

    if (msg.comments && msg.comments.length > 0) {
      for (const [idx, c] of msg.comments.entries()) {
        const lines: string[] = [];
        const header = c.label || c.source;
        lines.push(header ? `#${idx + 1} (${header})` : `#${idx + 1}`);
        if (c.quotedText?.trim()) {
          lines.push(`> ${c.quotedText.trim().replace(/\n/g, '\n> ')}`);
        }
        if (c.comment?.trim()) {
          lines.push(c.comment.trim());
        }
        sections.push(lines.join('\n'));
      }
    }

    const inlineQuoteIds = new Set<string>();
    const quoteById = new Map((msg.quotes || []).map((q) => [q.id, q]));
    let inlineBody = '';

    if (hasInlineQuotes && msg.segments) {
      inlineBody = msg.segments
        .map((seg) => {
          if (seg.type === 'text') return seg.text;
          const q = quoteById.get(seg.quoteId);
          if (!q) return '';
          inlineQuoteIds.add(q.id);
          return `「${q.text.trim()}」`;
        })
        .join('')
        .trim();
    }

    const separateQuotes = (msg.quotes || []).filter((q) => !inlineQuoteIds.has(q.id));
    for (const q of separateQuotes) {
      const trimmed = q.text.trim();
      if (!trimmed) continue;
      const prefix = q.source !== CHAT_QUOTE_SOURCE && q.label ? `[${q.label}]\n` : '';
      sections.push(`${prefix}> ${trimmed.replace(/\n/g, '\n> ')}`);
    }

    const body = inlineBody || msg.text.trim();
    if (body) {
      sections.push(body);
    }

    return sections.join('\n\n');
  };

  const handleCopy = async (msg: UIMessage) => {
    const text = getMessageCopyText(msg);
    if (!text) return;
    try {
      await navigator.clipboard.writeText(text);
    } catch {
      const textarea = document.createElement('textarea');
      textarea.value = text;
      textarea.style.position = 'fixed';
      textarea.style.opacity = '0';
      document.body.appendChild(textarea);
      textarea.select();
      let copied = false;
      try {
        copied = document.execCommand('copy');
      } finally {
        document.body.removeChild(textarea);
      }
      if (!copied) return;
    }
    setCopiedId(msg.id);
    window.setTimeout(() => setCopiedId((prev) => (prev === msg.id ? null : prev)), 1500);
  };

  const handleInsertGeneratedImage = async (img: GeneratedImageItem) => {
    if (!adapter.insertGeneratedImage || insertingImageId) return;
    setInsertingImageId(img.id);
    setImageInsertStatus((prev) => {
      const next = { ...prev };
      delete next[img.id];
      return next;
    });
    try {
      const res = await adapter.insertGeneratedImage(img);
      setImageInsertStatus((prev) => ({ ...prev, [img.id]: res }));
      if (res.ok) {
        setUndoVersion((v) => v + 1);
        void refreshContext();
      }
    } catch (err) {
      setImageInsertStatus((prev) => ({
        ...prev,
        [img.id]: { ok: false, message: err instanceof Error ? err.message : String(err) },
      }));
    } finally {
      setInsertingImageId(null);
    }
  };

  const openImagePreview = (src: string, name: string) => {
    setPreviewImage({ src, name });
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    void handleFilesSelected(e.dataTransfer.files);
  };

  useEffect(() => {
    if (adapter.host !== 'pdf') return;
    const onNeedPw = (ev: Event) => {
      const detail = (ev as CustomEvent<{ filePath?: string }>).detail;
      if (detail?.filePath) {
        setNeedsPasswordPath(detail.filePath);
      }
      setPdfPasswordTarget({ open: true, filePath: detail?.filePath });
    };
    window.addEventListener('gemini-office:pdf-password-required', onNeedPw);
    return () => window.removeEventListener('gemini-office:pdf-password-required', onNeedPw);
  }, [adapter.host]);

  const handlePickAndPinPdf = async () => {
    if (pdfPinBusy) return;
    setPdfPinBusy(true);
    try {
      const picked = await pickPdfFileApi();
      if (picked.ok && !picked.canceled && picked.path) {
        const pinned = await pinPdfApi(picked.path);
        if (pinned.ok) {
          const snap = await refreshContext({ force: true });
          if (snap.pdfState?.needsPassword) {
            setPdfPasswordTarget({
              open: true,
              filePath: snap.pdfState.filePath || picked.path,
            });
          }
        }
      }
    } finally {
      setPdfPinBusy(false);
    }
  };

  const handleUnpinPdf = async () => {
    if (pdfPinBusy) return;
    setPdfPinBusy(true);
    try {
      await pinPdfApi(null);
      await refreshContext({ force: true });
    } finally {
      setPdfPinBusy(false);
    }
  };

  const handleContainerPaste = (e: React.ClipboardEvent<HTMLDivElement>) => {
    if (
      e.defaultPrevented ||
      showSettings ||
      showHistory ||
      showWorkspace ||
      showPdfSnapshots ||
      pdfPasswordTarget.open ||
      showHelp ||
      previewImage
    ) {
      return;
    }
    if (
      e.target instanceof Element &&
      e.target.closest('input, textarea, [contenteditable]:not([contenteditable="false"])')
    ) {
      return;
    }
    const { files } = extractClipboardPaste(e.clipboardData);
    if (files.length === 0) return;
    e.preventDefault();
    void handleFilesSelected(files);
    composerRef.current?.focus();
  };

  return (
    <div
      className="h-screen w-full flex flex-col bg-white text-black select-text"
      onDragOver={(e) => e.preventDefault()}
      onDrop={handleDrop}
      onPaste={handleContainerPaste}
    >
      {/* Top Bar */}
      <header className="shrink-0 bg-white border-b border-slate-200 pl-1.5 pr-6 py-1.5 flex items-center justify-between gap-1.5">
        <div className="flex items-center shrink-0">
          <button
            type="button"
            onClick={() => {
              if (isStreaming) handleStop();
              pdfSessionManagerRef.current.resetCurrentSession();
              resetConversationUiState(null, []);
              void refreshContext();
            }}
            title="开启新对话"
            className="p-1 rounded-md text-black hover:bg-slate-100 cursor-pointer"
          >
            <Plus className="w-4 h-4" />
          </button>

          <button
            type="button"
            onClick={() => {
              setShowHistory(true);
              void refreshHistory();
            }}
            title="历史对话"
            className="p-1 rounded-md text-black hover:bg-slate-100 cursor-pointer"
          >
            <History className="w-4 h-4" />
          </button>

          <button
            type="button"
            onClick={() => {
              setShowWorkspace(true);
              void refreshContext();
              void refreshWorkspace();
            }}
            title="跨应用共享工作区"
            className="relative p-1 rounded-md text-black hover:bg-slate-100 cursor-pointer"
          >
            <Layers className="w-4 h-4" />
            {workspaceArtifacts.length > 0 && (
              <span className="absolute -top-0.5 -right-0.5 min-w-[15px] h-[15px] px-0.5 rounded-full bg-blue-600 text-white text-[10px] font-bold flex items-center justify-center">
                {workspaceArtifacts.length}
              </span>
            )}
          </button>

          {adapter.host === 'pdf' && (
            <>
              <button
                type="button"
                disabled={pdfPinBusy}
                onClick={() => void handlePickAndPinPdf()}
                title="固定本地 PDF 文件"
                className={`p-1 rounded-md hover:bg-slate-100 cursor-pointer disabled:opacity-50 ${
                  contextSnap.pdfState?.pinned ? 'bg-violet-50 text-violet-700' : 'text-black'
                }`}
              >
                <Pin className={`w-4 h-4 ${contextSnap.pdfState?.pinned ? 'text-violet-700' : 'text-violet-600'}`} />
              </button>
              <button
                type="button"
                onClick={() => {
                  void (async () => {
                    await refreshContext();
                    setShowPdfSnapshots(true);
                  })();
                }}
                title="PDF 历史快照"
                className="p-1 rounded-md text-black hover:bg-slate-100 cursor-pointer"
              >
                <Clock className="w-4 h-4 text-violet-600" />
              </button>
            </>
          )}

          <span
            className="mx-0.5 h-3.5 w-px bg-slate-200 shrink-0"
            aria-hidden="true"
          />

          <button
            type="button"
            onClick={() => setShowSettings(true)}
            title="API 与模型设置"
            className="p-1 rounded-md text-black hover:bg-slate-100 cursor-pointer"
          >
            <Settings className="w-4 h-4" />
          </button>

          <button
            type="button"
            onClick={() => setShowHelp(true)}
            title="插件功能说明"
            className="p-1 rounded-md text-black hover:bg-slate-100 cursor-pointer"
          >
            <HelpCircle className="w-4 h-4" />
          </button>
        </div>

        <div className="flex items-center justify-end gap-1.5 min-w-0 flex-1">
          {config && (
            <ModelPickerPopover
              config={config}
              placement="down"
              onConfigUpdated={(next) => {
                setConfig(next);
              }}
              onOpenSettings={() => setShowSettings(true)}
            />
          )}
        </div>
      </header>

      {/* PDF Direct File Pin / Password Bar (works with or without Adobe Acrobat open) */}
      {adapter.host === 'pdf' &&
        contextSnap.pdfState &&
        (() => {
          const norm = (p: string) => p.trim().replace(/\//g, '\\').toLowerCase();
          const activeFp = contextSnap.pdfState.filePath || '';
          const pwMatchesActive = Boolean(
            contextSnap.pdfState.needsPassword ||
              (needsPasswordPath && activeFp && norm(needsPasswordPath) === norm(activeFp)),
          );
          if (contextSnap.pdfState.hasDoc && !contextSnap.pdfState.pinned && !pwMatchesActive) {
            return null;
          }
          return (
            <div className="shrink-0 bg-violet-50/80 border-b border-violet-200 px-3 py-1.5 flex items-center justify-between gap-2 text-[12.5px] text-slate-900">
              {contextSnap.pdfState.pinned ? (
                <>
                  <span className="inline-flex items-center gap-1 min-w-0 truncate font-medium">
                    <Pin className="w-3.5 h-3.5 text-violet-600 shrink-0" />
                    <span className="truncate">
                      {contextSnap.pdfState.filePath?.split(/[/\\]/).pop() || '已固定 PDF'}
                    </span>
                  </span>
                  <span className="flex items-center gap-1.5 shrink-0">
                    {pwMatchesActive && (
                      <button
                        type="button"
                        onClick={() =>
                          setPdfPasswordTarget({
                            open: true,
                            filePath: contextSnap.pdfState?.filePath,
                          })
                        }
                        className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-violet-600 text-white hover:bg-violet-700 text-[12px] font-medium cursor-pointer"
                      >
                        <Lock className="w-3 h-3" />
                        输入密码
                      </button>
                    )}
                    <button
                      type="button"
                      disabled={pdfPinBusy}
                      onClick={() => void handleUnpinPdf()}
                      className="shrink-0 px-2 py-0.5 rounded border border-violet-300 bg-white hover:bg-violet-100 text-[12px] cursor-pointer disabled:opacity-50"
                    >
                      取消固定
                    </button>
                  </span>
                </>
              ) : pwMatchesActive ? (
                <>
                  <span className="inline-flex items-center gap-1 min-w-0 truncate font-medium text-violet-950">
                    <Lock className="w-3.5 h-3.5 text-violet-600 shrink-0" />
                    <span className="truncate">
                      {activeFp.split(/[/\\]/).pop() || '当前 PDF'} 已加密
                    </span>
                  </span>
                  <button
                    type="button"
                    onClick={() =>
                      setPdfPasswordTarget({
                        open: true,
                        filePath: activeFp || needsPasswordPath || undefined,
                      })
                    }
                    className="shrink-0 inline-flex items-center gap-1 px-2 py-0.5 rounded bg-violet-600 text-white hover:bg-violet-700 text-[12px] font-medium cursor-pointer"
                  >
                    <Lock className="w-3 h-3" />
                    输入密码
                  </button>
                </>
              ) : (
                <>
                  <span className="truncate text-slate-700">未检测到 Acrobat 活动文档</span>
                  <button
                    type="button"
                    disabled={pdfPinBusy}
                    onClick={() => void handlePickAndPinPdf()}
                    className="shrink-0 inline-flex items-center gap-1 px-2.5 py-0.5 rounded bg-violet-600 text-white hover:bg-violet-700 text-[12px] font-medium cursor-pointer disabled:opacity-50"
                  >
                    <FolderOpen className="w-3.5 h-3.5" />
                    选择 PDF 文件…
                  </button>
                </>
              )}
            </div>
          );
        })()}

      {/* Auto-dismissing Status Toast */}
      {statusToast && (
        <div
          className={`shrink-0 px-3 py-1.5 border-b flex items-center justify-between gap-2 text-[12.5px] ${
            statusToast.tone === 'error'
              ? 'bg-rose-50 border-rose-200 text-rose-900'
              : 'bg-emerald-50 border-emerald-200 text-emerald-900'
          }`}
        >
          <span className="truncate">{statusToast.message}</span>
          <button
            type="button"
            onClick={() => setStatusToast(null)}
            title="关闭提示"
            className="p-0.5 rounded hover:bg-black/5 cursor-pointer shrink-0"
          >
            <X className="w-3.5 h-3.5" />
          </button>
        </div>
      )}

      {/* In-flight write stopping status bar */}
      {stoppingInFlightCount > 0 && (
        <div className="shrink-0 px-3 py-1.5 border-b bg-amber-50 border-amber-200 text-amber-900 flex items-center gap-2 text-[12.5px]">
          <Loader2 className="w-3.5 h-3.5 animate-spin shrink-0" />
          <span className="truncate">正在结束，等待确认已发出写入的执行结果…</span>
        </div>
      )}

      {/* Conditional Undo Bar */}
      {(undoState.canUndo ||
        Boolean(undoState.blockedReason) ||
        (latestTurnCheckpoint && latestTurnCheckpoint.remaining > 0)) && (
        <div className="shrink-0 bg-white border-b border-slate-200 pl-3 pr-6 py-1.5 flex items-center justify-end gap-1.5">
          {latestTurnCheckpoint &&
            latestTurnCheckpoint.remaining >= 2 &&
            (adapter.undoSinceSequence || adapter.undoToDepth) && (
              <button
                type="button"
                disabled={undoBusy}
                onClick={() =>
                  void handleRollbackTurn(
                    latestTurnCheckpoint.startDepth,
                    latestTurnCheckpoint.startSeq,
                    latestTurnCheckpoint.filePath,
                  )
                }
                title={
                  latestTurnCheckpoint.nonRestorableLabels.length > 0
                    ? `回滚本轮可恢复修改（含 ${latestTurnCheckpoint.nonRestorableLabels.length} 项不可自动恢复操作）`
                    : `一次回滚本轮全部 ${latestTurnCheckpoint.remaining} 步可恢复修改`
                }
                className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-rose-50 border border-rose-300 text-rose-900 hover:bg-rose-100 text-[12.5px] font-medium cursor-pointer disabled:opacity-50 disabled:cursor-not-allowed"
              >
                <RotateCcw className="w-3 h-3" />
                回滚本轮 ({latestTurnCheckpoint.remaining})
              </button>
            )}
          {undoState.canUndo ? (
            <button
              type="button"
              disabled={undoBusy}
              onClick={() => void handleUndoMutation()}
              title={
                adapter.host === 'word'
                  ? `${undoState.label || '回退上一次插件修改'}（Word 正文修改请使用原生修订接受/拒绝）`
                  : undoState.label || '回退上一次 AI 修改'
              }
              className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-amber-50 border border-amber-300 text-black hover:bg-amber-100 text-[12.5px] font-medium cursor-pointer disabled:opacity-50 disabled:cursor-not-allowed"
            >
              <RotateCcw className="w-3 h-3" />
              撤销
            </button>
          ) : undoState.blockedReason ? (
            <span
              title={undoState.label || undoState.blockedReason}
              className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-slate-100 border border-slate-200 text-slate-600 text-[12px]"
            >
              栈顶不可自动撤销（请用原生 Ctrl+Z）
            </span>
          ) : null}
        </div>
      )}

      {/* Missing API Key Banner */}
      {config && activeProvider && !activeProvider.hasApiKey && (
        <div className="shrink-0 mx-3 mt-2.5 px-3 py-2 rounded-lg bg-amber-50 border border-amber-300 flex items-center justify-between gap-2 text-[13.5px]">
          <span className="text-black">尚未填写 {activeProvider.name} 的 API Key</span>
          <button
            type="button"
            onClick={() => setShowSettings(true)}
            className="shrink-0 px-2.5 py-1 rounded bg-amber-600 text-white text-[13px] font-medium hover:bg-amber-700 cursor-pointer"
          >
            立即配置
          </button>
        </div>
      )}

      {/* Main Message Feed */}
      <main
        ref={messageFeedRef}
        onMouseDown={() => {
          isDraggingInFeedRef.current = true;
          setChatSelectionBubble(null);
        }}
        onKeyUp={updateChatSelectionBubble}
        onScroll={() => setChatSelectionBubble(null)}
        className="flex-1 overflow-y-auto px-3 py-3 space-y-3"
      >
        {messages.map((msg, msgIdx) => {
            if (msg.role === 'user') {
              const userCopyText = getMessageCopyText(msg);
              return (
                <div key={msg.id} className="flex flex-col items-end gap-1">
                  <div className="max-w-[92%] rounded-2xl rounded-tr-sm bg-blue-600 text-white px-3.5 py-2.5 text-[14.5px] shadow-2xs space-y-1.5">
                    {msg.comments && msg.comments.length > 0 && (
                      <div className="space-y-1.5">
                        <div className="flex items-center gap-1 text-[12px] font-semibold opacity-95">
                          <MessageSquareText className="w-3.5 h-3.5 shrink-0" />
                          <span>汇总评论（{msg.comments.length} 条）</span>
                        </div>
                        <div className="space-y-1.5">
                          {msg.comments.map((c, idx) => (
                            <div
                              key={c.id}
                              className="rounded-lg bg-white/15 border-l-2 border-white/85 px-2.5 py-1.5 text-[12.5px] space-y-1"
                            >
                              <div className="flex items-center gap-1.5 text-[11.5px] font-medium opacity-90">
                                <span className="px-1 rounded bg-white/20 text-[11px] font-semibold">
                                  #{idx + 1}
                                </span>
                              </div>
                              {c.quotedText && (
                                <div className="text-[11.5px] opacity-80 border-l border-white/50 pl-1.5 line-clamp-2 whitespace-pre-wrap break-words">
                                  {c.quotedText}
                                </div>
                              )}
                              <div className="whitespace-pre-wrap break-words font-medium">
                                {c.comment}
                              </div>
                            </div>
                          ))}
                        </div>
                      </div>
                    )}
                    {(() => {
                      const hasInlineSegments = Boolean(
                        msg.segments?.some((s) => s.type === 'quote'),
                      );
                      const inlineIds = new Set(
                        (msg.segments || [])
                          .filter((s): s is { type: 'quote'; quoteId: string } => s.type === 'quote')
                          .map((s) => s.quoteId),
                      );
                      const separateQuotes = (msg.quotes || []).filter(
                        (q) => !inlineIds.has(q.id),
                      );
                      return (
                        <>
                          {separateQuotes.length > 0 && (
                            <MessageQuotesBlock
                              quotes={separateQuotes}
                              onLocateQuote={(item) => void handleLocateQuote(item)}
                            />
                          )}
                          {msg.attachments && msg.attachments.length > 0 && (
                            <div className="flex flex-wrap gap-1.5">
                              {msg.attachments.map((att) => {
                                const isImg = att.mimeType.startsWith('image/') && Boolean(att.dataBase64);
                                const imgSrc = isImg ? `data:${att.mimeType};base64,${att.dataBase64}` : '';
                                return (
                                  <span
                                    key={att.id}
                                    onDoubleClick={
                                      isImg ? () => openImagePreview(imgSrc, att.name) : undefined
                                    }
                                    title={isImg ? '双击放大预览' : undefined}
                                    className={`inline-flex items-center gap-1.5 px-2 py-0.5 rounded bg-white/20 text-[12.5px] ${
                                      isImg ? 'cursor-zoom-in select-none hover:bg-white/30 transition-colors' : ''
                                    }`}
                                  >
                                    {isImg ? (
                                      <img
                                        src={imgSrc}
                                        alt={att.name}
                                        className="w-5 h-5 rounded object-cover shrink-0 border border-white/30"
                                      />
                                    ) : (
                                      <Paperclip className="w-3 h-3 shrink-0" />
                                    )}
                                    <span className="truncate max-w-[160px]">{att.name}</span>
                                  </span>
                                );
                              })}
                            </div>
                          )}
                          {hasInlineSegments && msg.segments && msg.quotes ? (
                            <MessageInlineSegments
                              segments={msg.segments}
                              quotes={msg.quotes}
                            />
                          ) : (
                            msg.text && (
                              <div className="whitespace-pre-wrap break-words">{msg.text}</div>
                            )
                          )}
                        </>
                      );
                    })()}
                  </div>
                  <div className="flex items-center gap-0.5 pr-0.5">
                    <button
                      type="button"
                      onClick={() => void handleCopy(msg)}
                      disabled={!userCopyText}
                      title={copiedId === msg.id ? '已复制' : '复制'}
                      aria-label={copiedId === msg.id ? '已复制' : '复制'}
                      className="p-1 rounded-md text-slate-500 hover:text-slate-800 hover:bg-slate-100 disabled:opacity-40 disabled:cursor-not-allowed cursor-pointer transition-colors"
                    >
                      {copiedId === msg.id ? (
                        <Check className="w-3.5 h-3.5 text-emerald-600" />
                      ) : (
                        <Copy className="w-3.5 h-3.5" />
                      )}
                    </button>
                    <button
                      type="button"
                      onClick={() => void handleResend(msg)}
                      disabled={isStreaming}
                      title="重新发送"
                      aria-label="重新发送"
                      className="p-1 rounded-md text-slate-500 hover:text-slate-800 hover:bg-slate-100 disabled:opacity-40 disabled:cursor-not-allowed cursor-pointer transition-colors"
                    >
                      <RotateCw className="w-3.5 h-3.5" />
                    </button>
                  </div>
                </div>
              );
            }

            const isLastAssistant =
              isStreaming && msg.id === messages[messages.length - 1]?.id;
            const hasPrecedingUser = messages.slice(0, msgIdx).some((m) => m.role === 'user');
            const assistantCopyText = getMessageCopyText(msg);

            return (
              <div
                key={msg.id}
                className="rounded-xl bg-white border border-slate-200 p-3 shadow-2xs space-y-2.5"
              >
                {/* Unified collapsible Thinking + Tool Execution Trace */}
                <ExecutionTracePanel
                  thinking={msg.thinking}
                  toolCalls={msg.toolCalls}
                  isStreaming={isLastAssistant}
                  hasFinalAnswerText={Boolean(msg.text.trim() || msg.generatedImages?.length)}
                  onDecide={handleDecision}
                  onPreviewImage={openImagePreview}
                />

                {/* Model-generated images (e.g. Nano Banana 3 inlineData outputs) */}
                {msg.generatedImages && msg.generatedImages.length > 0 && (
                  <div className="space-y-2">
                    {msg.generatedImages.map((img) => {
                      const dataUrl = `data:${img.mimeType};base64,${img.dataBase64}`;
                      const ext = img.mimeType.includes('jpeg')
                        ? 'jpg'
                        : img.mimeType.includes('webp')
                          ? 'webp'
                          : 'png';
                      const imageLabel = img.prompt || 'AI 生成图片';
                      const status = imageInsertStatus[img.id];
                      const isInserting = insertingImageId === img.id;
                      return (
                        <div
                          key={img.id}
                          className="rounded-lg border border-slate-200 overflow-hidden bg-white"
                        >
                          <div
                            onDoubleClick={() => openImagePreview(dataUrl, imageLabel)}
                            title="双击放大预览"
                            className="flex items-center justify-center p-2 cursor-zoom-in select-none"
                            style={{
                              backgroundImage:
                                'linear-gradient(45deg, #f1f5f9 25%, transparent 25%), linear-gradient(-45deg, #f1f5f9 25%, transparent 25%), linear-gradient(45deg, transparent 75%, #f1f5f9 75%), linear-gradient(-45deg, transparent 75%, #f1f5f9 75%)',
                              backgroundSize: '14px 14px',
                              backgroundPosition: '0 0, 0 7px, 7px -7px, -7px 0px',
                            }}
                          >
                            <img
                              src={dataUrl}
                              alt={imageLabel}
                              className="max-w-full max-h-72 object-contain rounded"
                            />
                          </div>
                          <div className="px-2.5 py-1.5 bg-slate-50 border-t border-slate-200 flex flex-wrap items-center justify-between gap-2 text-[12px]">
                            <div className="flex items-center gap-1.5">
                              {adapter.insertGeneratedImage && (
                                <button
                                  type="button"
                                  disabled={isInserting}
                                  onClick={() => void handleInsertGeneratedImage(img)}
                                  className="inline-flex items-center gap-1 px-2 py-1 rounded-md bg-blue-600 hover:bg-blue-700 disabled:opacity-60 text-white font-medium cursor-pointer"
                                >
                                  {isInserting ? (
                                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                                  ) : (
                                    <ImagePlus className="w-3.5 h-3.5" />
                                  )}
                                  <span>{isInserting ? '插入中...' : '插入到当前页'}</span>
                                </button>
                              )}
                              <a
                                href={dataUrl}
                                download={`${img.id}.${ext}`}
                                className="inline-flex items-center gap-1 px-2 py-1 rounded-md bg-white border border-slate-300 hover:bg-slate-100 text-black font-medium"
                              >
                                <Download className="w-3.5 h-3.5" />
                                <span>下载</span>
                              </a>
                            </div>
                            {status && (
                              <span
                                className={`text-[11.5px] ${
                                  status.ok ? 'text-emerald-700' : 'text-rose-700'
                                }`}
                              >
                                {status.message}
                              </span>
                            )}
                          </div>
                        </div>
                      );
                    })}
                  </div>
                )}

                {/* Streaming / Final Markdown */}
                {msg.text ? (
                  <MarkdownWithCitations
                    text={msg.text}
                    onCitationClick={(t) => void handleCitationClick(t)}
                  />
                ) : !msg.error &&
                  isLastAssistant &&
                  !msg.thinking &&
                  !(msg.toolCalls?.length) &&
                  !(msg.generatedImages?.length) ? (
                  <div className="flex items-center gap-2 text-[13.5px] text-black py-1">
                    <Loader2 className="w-4 h-4 animate-spin text-blue-600" />
                    <span>正在分析文档并规划操作...</span>
                  </div>
                ) : null}

                {/* Grounding Web Sources */}
                {msg.groundingSources && msg.groundingSources.length > 0 && (
                  <div className="pt-1.5 border-t border-slate-200 flex flex-wrap gap-1.5">
                    {msg.groundingSources.map((src) => (
                      <a
                        key={src.uri}
                        href={src.uri}
                        target="_blank"
                        rel="noopener noreferrer"
                        className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-slate-100 hover:bg-blue-50 text-[12.5px] text-black max-w-full truncate"
                      >
                        <Globe className="w-3 h-3 shrink-0" />
                        <span className="truncate max-w-[200px]">{src.title}</span>
                      </a>
                    ))}
                  </div>
                )}

                {msg.error && (
                  <div className="p-2.5 rounded-lg bg-rose-50 border border-rose-300 text-[13.5px] text-black">
                    {msg.error}
                  </div>
                )}

                {(!isLastAssistant &&
                  (assistantCopyText || msg.generatedImages?.length || hasPrecedingUser)) ||
                (isLastAssistant && (msg.text || msg.generatedImages?.length)) ? (
                  <div className="flex items-center justify-between pt-1 text-[12.5px] text-black">
                    <span className="text-slate-500 text-[11.5px]">
                      {msg.usage &&
                      (msg.usage.inputTokens !== undefined || msg.usage.outputTokens !== undefined)
                        ? (() => {
                            const base = `Tokens: ${msg.usage.inputTokens ?? '-'} in / ${msg.usage.outputTokens ?? '-'} out`;
                            const extras: string[] = [];
                            if (msg.usage.requestCount && msg.usage.requestCount > 1) {
                              extras.push(
                                msg.usage.partial
                                  ? `${msg.usage.reportedRequestCount ?? 0}/${msg.usage.requestCount} 次请求已统计`
                                  : `${msg.usage.requestCount} 次请求累计`,
                              );
                            } else if (msg.usage.partial) {
                              extras.push('部分统计');
                            }
                            if (msg.usage.internalInputTokens || msg.usage.internalOutputTokens) {
                              extras.push(
                                `内部工具 ${msg.usage.internalInputTokens ?? 0}/${msg.usage.internalOutputTokens ?? 0}`,
                              );
                            }
                            return extras.length > 0 ? `${base}（${extras.join(' · ')}）` : base;
                          })()
                        : ''}
                    </span>
                    <span className="flex items-center gap-0.5">
                      {latestTurnCheckpoint?.msgId === msg.id &&
                        (adapter.undoSinceSequence || adapter.undoToDepth) && (
                          <button
                            type="button"
                            disabled={undoBusy}
                            onClick={() =>
                              void handleRollbackTurn(
                                latestTurnCheckpoint.startDepth,
                                latestTurnCheckpoint.startSeq,
                              )
                            }
                            className="inline-flex items-center gap-1 mr-1.5 text-rose-800 hover:underline cursor-pointer disabled:opacity-50 disabled:cursor-not-allowed"
                          >
                            <RotateCcw className="w-3.5 h-3.5" />
                            <span>回滚本轮({latestTurnCheckpoint.remaining})</span>
                          </button>
                        )}
                      {assistantCopyText && (
                        <button
                          type="button"
                          onClick={() => void handleCopy(msg)}
                          title={copiedId === msg.id ? '已复制' : '复制'}
                          aria-label={copiedId === msg.id ? '已复制' : '复制'}
                          className="p-1 rounded-md text-slate-500 hover:text-slate-800 hover:bg-slate-100 cursor-pointer transition-colors"
                        >
                          {copiedId === msg.id ? (
                            <Check className="w-3.5 h-3.5 text-emerald-600" />
                          ) : (
                            <Copy className="w-3.5 h-3.5" />
                          )}
                        </button>
                      )}
                      {hasPrecedingUser && (
                        <button
                          type="button"
                          onClick={() => void handleResend(msg)}
                          disabled={isStreaming}
                          title="重新发送"
                          aria-label="重新发送"
                          className="p-1 rounded-md text-slate-500 hover:text-slate-800 hover:bg-slate-100 disabled:opacity-40 disabled:cursor-not-allowed cursor-pointer transition-colors"
                        >
                          <RotateCw className="w-3.5 h-3.5" />
                        </button>
                      )}
                    </span>
                  </div>
                ) : null}
              </div>
            );
          })}
        <div ref={scrollEndRef} />
      </main>

      {/* Composer Footer */}
      <footer className="shrink-0 bg-white border-t border-slate-200 p-2.5 space-y-2 relative">
        {/* Quick Skills Popover */}
        {showSkillsMenu && (
          <div
            ref={skillsMenuRef}
            className="absolute bottom-full left-2.5 right-2.5 mb-2 bg-white rounded-xl border border-slate-300 shadow-xl z-20 flex flex-col max-h-[min(480px,calc(100vh-140px))] overflow-hidden"
          >
            <div className="shrink-0 flex items-center justify-between px-3 py-2 border-b border-slate-100 bg-slate-50/80 text-[13px] font-semibold text-black">
              <span>
                办公技能预设
                <span className="ml-1 text-[11.5px] font-normal text-slate-500">
                  ({hostSkills.length})
                </span>
              </span>
              <button
                type="button"
                onClick={() => setShowSkillsMenu(false)}
                title="关闭"
                aria-label="关闭"
                className="text-black hover:bg-slate-200 p-0.5 rounded cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="overflow-y-auto p-1.5 space-y-0.5">
              {hostSkills.map((s) => (
                <button
                  key={s.id}
                  type="button"
                  onClick={() => handleRunSkill(s)}
                  className="w-full text-left px-2.5 py-1.5 rounded-lg hover:bg-blue-50 text-[13px] cursor-pointer transition-colors"
                >
                  <div className="font-semibold text-black leading-snug">{s.name}</div>
                  <div className="text-[12px] text-slate-600 truncate mt-0.5">{s.description}</div>
                </button>
              ))}
            </div>
          </div>
        )}

        {/* AGY-style Pending Comments Tray (multi-spot review comments collected from floating bubble) */}
        <PendingCommentsTray
          comments={pendingComments}
          expanded={commentsTrayExpanded}
          onToggleExpanded={() => setCommentsTrayExpanded((v) => !v)}
          onUpdateComment={(id, nextComment) => {
            setPendingComments((prev) =>
              prev.map((c) =>
                c.id === id ? { ...c, comment: nextComment, updatedAt: Date.now() } : c,
              ),
            );
          }}
          onDeleteComment={(id) => {
            setPendingComments((prev) => prev.filter((c) => c.id !== id));
          }}
          onClearAll={() => {
            setPendingComments([]);
          }}
          onLocateComment={(item) => void handleLocateComment(item)}
          flushEditRef={flushCommentEditRef}
        />

        {/* Floating quote button when user selects text in chat history */}
        {chatSelectionBubble && (
          <button
            type="button"
            style={{ top: chatSelectionBubble.top, left: chatSelectionBubble.left }}
            onMouseDown={(e) => e.preventDefault()}
            onClick={handleAddChatQuote}
            title="将选中文字加入当前会话引用"
            className="fixed z-40 inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-white border border-slate-300 shadow-lg hover:bg-slate-50 text-[12px] font-medium text-slate-800 cursor-pointer whitespace-nowrap"
          >
            <Quote className="w-3.5 h-3.5 text-slate-600 shrink-0" />
            <span>引用</span>
          </button>
        )}

        {/* AGY-style Multi-Quote Tray for document quotes (defaults to collapsed when >= 2 quotes) */}
        <PendingQuotesTray
          quotes={docQuotes}
          expanded={quotesTrayExpanded}
          onToggleExpanded={() => setQuotesTrayExpanded((v) => !v)}
          onDeleteQuote={handleDeleteQuote}
          onClearAll={handleClearDocQuotes}
          onLocateQuote={(item) => void handleLocateQuote(item)}
        />

        {/* Cross-request attachment transparency bar (shows provider, total size, and allows removing old attachments) */}
        {(historyAttachments.length > 0 || attachments.length > 0) && (() => {
          const allBytes =
            historyAttachments.reduce((sum, a) => sum + (a.sizeBytes || 0), 0) +
            attachments.reduce((sum, a) => sum + (a.sizeBytes || 0), 0);
          const totalCount = historyAttachments.length + attachments.length;
          const hasBinaryPdfOnOpenAI =
            activeProvider?.kind === 'openai-compatible' &&
            [...historyAttachments, ...attachments].some((a) => a.mimeType === 'application/pdf');
          return (
            <div className="rounded-lg border border-slate-200 bg-slate-50/90 px-2.5 py-1.5 text-[11.5px] text-slate-700 space-y-1">
              <div className="flex items-center justify-between gap-2">
                <span className="truncate">
                  将随请求发送至 <strong>{activeProvider?.name || '当前服务商'}</strong>：{totalCount} 个附件（共 {formatByteSize(allBytes)}）
                </span>
                {historyAttachments.length > 0 && (
                  <button
                    type="button"
                    onClick={handleClearAllHistoryAttachments}
                    className="shrink-0 text-rose-700 hover:underline cursor-pointer font-medium"
                  >
                    移除全部旧附件 ({historyAttachments.length})
                  </button>
                )}
              </div>
              {hasBinaryPdfOnOpenAI && (
                <div className="text-[11px] text-amber-800">
                  提示：当前 OpenAI 兼容接口不原生读取 PDF 二进制文件，建议移除旧 PDF 或切换至 Gemini / Anthropic。
                </div>
              )}
              {historyAttachments.length > 0 && (
                <div className="flex flex-wrap gap-1">
                  {historyAttachments.map((att) => (
                    <span
                      key={`${att.msgId}:${att.attId}`}
                      className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-white border border-slate-300 text-[11px] text-slate-700"
                    >
                      <Paperclip className="w-3 h-3 shrink-0 text-slate-500" />
                      <span className="truncate max-w-[120px]">旧：{att.name}</span>
                      <span className="text-slate-400">({formatByteSize(att.sizeBytes)})</span>
                      <button
                        type="button"
                        title="从历史上下文移除此旧附件"
                        onClick={() => handleRemoveHistoryAttachment(att.msgId, att.attId)}
                        className="hover:text-rose-700 cursor-pointer"
                      >
                        <X className="w-3 h-3" />
                      </button>
                    </span>
                  ))}
                </div>
              )}
            </div>
          );
        })()}

        {/* Attachment preview chips */}
        {attachments.length > 0 && (
          <div className="flex flex-wrap gap-1.5">
            {attachments.map((att) => {
              const isImg = att.mimeType.startsWith('image/') && Boolean(att.dataBase64);
              const imgSrc = isImg ? `data:${att.mimeType};base64,${att.dataBase64}` : '';
              return (
                <span
                  key={att.id}
                  onDoubleClick={
                    isImg ? () => openImagePreview(imgSrc, att.name) : undefined
                  }
                  title={isImg ? '双击放大预览' : undefined}
                  className={`inline-flex items-center gap-1.5 px-2 py-0.5 rounded-md bg-blue-50 border border-blue-300 text-[12.5px] text-black ${
                    isImg ? 'cursor-zoom-in select-none hover:bg-blue-100/80 transition-colors' : ''
                  }`}
                >
                  {isImg ? (
                    <img
                      src={imgSrc}
                      alt={att.name}
                      className="w-5 h-5 rounded object-cover shrink-0 border border-blue-200"
                    />
                  ) : (
                    <Paperclip className="w-3.5 h-3.5 shrink-0" />
                  )}
                  <span className="truncate max-w-[160px]">{att.name}</span>
                  <button
                    type="button"
                    onDoubleClick={(e) => e.stopPropagation()}
                    onClick={() =>
                      setAttachments((prev) => prev.filter((item) => item.id !== att.id))
                    }
                    className="hover:text-rose-700 cursor-pointer"
                  >
                    <X className="w-3.5 h-3.5" />
                  </button>
                </span>
              );
            })}
          </div>
        )}

        {/* Slash (/) Skills & At (@) Workspace Autocomplete */}
        {triggerState.trigger && autocompleteItems.length > 0 && (
          <div className="absolute bottom-full left-2.5 right-2.5 mb-2 bg-white rounded-xl border border-slate-300 shadow-xl p-1.5 max-h-[min(360px,calc(100vh-140px))] overflow-y-auto z-30 space-y-0.5">
            <div className="px-2 py-1 text-[11.5px] font-semibold text-slate-500">
              {triggerState.trigger === '/' ? '技能命令（/）' : '共享工作区素材（@）'}
            </div>
            {autocompleteItems.map((item, idx) => (
              <button
                key={item.id}
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => handleSelectAutocomplete(item)}
                className={`w-full text-left px-2.5 py-1.5 rounded-lg text-[12.5px] cursor-pointer ${
                  idx === autocompleteIdx ? 'bg-blue-50 text-black' : 'hover:bg-slate-50 text-black'
                }`}
              >
                <div className="flex items-center justify-between gap-2">
                  <span className="font-medium truncate">{item.title}</span>
                  {item.badge && (
                    <span className="px-1 py-px rounded bg-slate-100 text-[10.5px] text-slate-600 shrink-0">
                      {item.badge}
                    </span>
                  )}
                </div>
                <div className="text-[11.5px] text-slate-500 truncate">{item.subtitle}</div>
              </button>
            ))}
          </div>
        )}

        <div
          className={`rounded-xl border bg-white transition-all ${
            composerHighlight
              ? 'border-blue-500 ring-2 ring-blue-200'
              : 'border-slate-300 focus-within:border-blue-500 focus-within:ring-2 focus-within:ring-blue-100'
          }`}
        >
          <RichComposerInput
            ref={composerRef}
            quotes={chatQuotes}
            onSubmit={() => void handleSend()}
            onChange={handleComposerChange}
            onRemoveQuote={handleDeleteQuote}
            onPasteFiles={(files) => void handleFilesSelected(files)}
            onTriggerChange={setTriggerState}
            onAutocompleteKey={handleAutocompleteKey}
            placeholder={
              pendingComments.length > 0
                ? `补充说明，Enter 提交 ${pendingComments.length} 条评论，Shift+Enter 换行`
                : pendingQuotes.length > 0
                  ? `已引用 ${pendingQuotes.length} 处，Enter 发送，Shift+Enter 换行`
                  : '输入指令，/ 技能，@ 素材，Enter 发送'
            }
          />
          <div className="px-2.5 pt-1 pb-2 flex items-center justify-between gap-2">
            <div className="flex items-center gap-2 min-w-0 flex-1">
              <input
                ref={fileInputRef}
                type="file"
                multiple
                accept="image/*,.pdf,.csv,.txt,.md,.json"
                className="hidden"
                onChange={(e) => {
                  void handleFilesSelected(e.target.files);
                  e.target.value = '';
                }}
              />
              <button
                type="button"
                onClick={() => fileInputRef.current?.click()}
                title="添加图片 / PDF / CSV / 文本附件"
                className="p-1 rounded-md text-black hover:bg-slate-100 cursor-pointer shrink-0"
              >
                <Paperclip className="w-4 h-4" />
              </button>

              <button
                ref={skillsTriggerRef}
                type="button"
                onClick={() => setShowSkillsMenu((v) => !v)}
                title="快捷技能模板"
                className={`p-1 rounded-md cursor-pointer shrink-0 ${
                  showSkillsMenu
                    ? 'bg-blue-100 text-black'
                    : 'text-black hover:bg-slate-100'
                }`}
              >
                <Wand2 className="w-4 h-4" />
              </button>

              <button
                type="button"
                onClick={() => void handleToggleWebSearch()}
                title="切换 Google 联网检索"
                className={`h-[26px] inline-flex items-center gap-1 px-2 rounded-md text-[12px] font-medium cursor-pointer shrink-0 border transition-colors ${
                  config?.enableWebSearch
                    ? 'bg-blue-100 border-blue-400 text-black'
                    : 'bg-white border-slate-300 text-black hover:bg-slate-100'
                }`}
              >
                <Globe className="w-3.5 h-3.5" />
                <span>联网</span>
              </button>

              <div ref={permissionMenuRef} className="relative shrink-0">
                <button
                  type="button"
                  onClick={() => setShowPermissionMenu((v) => !v)}
                  aria-haspopup="listbox"
                  aria-expanded={showPermissionMenu}
                  title={`权限模式：${activePermissionOption.label}（${activePermissionOption.desc}）`}
                  className={`h-[26px] inline-flex items-center gap-1 px-1.5 rounded-md border text-black text-[12px] font-medium cursor-pointer transition-colors whitespace-nowrap ${
                    permissionMode === 'auto'
                      ? 'border-amber-300 bg-amber-50 hover:bg-amber-100'
                      : 'border-slate-300 bg-white hover:bg-slate-100'
                  }`}
                >
                  <activePermissionOption.Icon className="w-3.5 h-3.5 shrink-0" />
                  <span>{activePermissionOption.label}</span>
                  <ChevronDown
                    className={`w-3.5 h-3.5 text-black shrink-0 transition-transform ${
                      showPermissionMenu ? 'rotate-180' : ''
                    }`}
                  />
                </button>

                {showPermissionMenu && (
                  <div
                    role="listbox"
                    aria-label="权限模式"
                    className="absolute left-0 bottom-full mb-1.5 min-w-[168px] bg-white rounded-lg border border-slate-300 shadow-xl z-40 py-1 text-black"
                  >
                    {PERMISSION_MODE_OPTIONS.map((opt) => {
                      const selected = permissionMode === opt.id;
                      const OptionIcon = opt.Icon;
                      return (
                        <button
                          key={opt.id}
                          type="button"
                          role="option"
                          aria-selected={selected}
                          onClick={() => {
                            setPermissionMode(opt.id);
                            setShowPermissionMenu(false);
                          }}
                          className={`w-full px-2.5 py-1.5 text-left flex items-center justify-between gap-2 cursor-pointer transition-colors ${
                            opt.id === 'auto'
                              ? selected
                                ? 'bg-amber-50'
                                : 'hover:bg-amber-50/70'
                              : selected
                                ? 'bg-slate-100'
                                : 'hover:bg-slate-50'
                          }`}
                        >
                          <div className="flex items-center gap-2.5 min-w-0">
                            <OptionIcon className="w-4 h-4 text-slate-700 shrink-0" />
                            <div className="min-w-0">
                              <div className="text-[12.5px] font-medium text-black leading-tight">
                                {opt.label}
                              </div>
                              <div className="text-[11px] text-slate-500 leading-tight mt-0.5">
                                {opt.desc}
                              </div>
                            </div>
                          </div>
                          {selected && <Check className="w-3.5 h-3.5 text-black shrink-0" />}
                        </button>
                      );
                    })}
                  </div>
                )}
              </div>
            </div>

            {isStreaming ? (
              <button
                type="button"
                onClick={handleStop}
                className="h-[26px] inline-flex items-center gap-1 px-2.5 rounded-md border border-transparent bg-rose-600 hover:bg-rose-700 text-white text-[12px] font-medium cursor-pointer shrink-0"
              >
                <Square className="w-3.5 h-3.5 fill-current" />
                <span>停止</span>
              </button>
            ) : (
              <button
                type="button"
                onClick={() => void handleSend()}
                disabled={
                  !inputText.trim() &&
                  chatQuotes.length === 0 &&
                  attachments.length === 0 &&
                  pendingComments.length === 0
                }
                className="h-[26px] inline-flex items-center gap-1 px-2.5 rounded-md border border-transparent bg-blue-600 hover:bg-blue-700 disabled:bg-slate-300 disabled:text-black text-white text-[12px] font-medium cursor-pointer shrink-0 transition-colors"
              >
                <Send className="w-3.5 h-3.5" />
                <span>
                  {pendingComments.length > 0 ? `发送 (${pendingComments.length})` : '发送'}
                </span>
              </button>
            )}
          </div>
        </div>
      </footer>

      {/* Help / Intro Modal triggered by '?' button in top bar */}
      {showHelp && (
        <div
          className="fixed inset-0 z-50 bg-slate-900/40 backdrop-blur-[1px] flex items-center justify-center p-3"
          onClick={() => setShowHelp(false)}
        >
          <div
            className="bg-white rounded-xl shadow-xl border border-slate-300 w-full max-w-[380px] overflow-hidden text-black"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="px-4 py-3 border-b border-slate-200 bg-slate-50 flex items-center justify-between">
              <div className="flex items-center gap-1.5 font-bold text-[15.5px] text-black">
                <Sparkles className="w-4 h-4 text-blue-600" />
                <span>Gemini Office 智能代理</span>
              </div>
              <button
                type="button"
                onClick={() => setShowHelp(false)}
                className="p-1 rounded hover:bg-slate-200 text-black cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="p-4 space-y-3 text-[14px] text-black leading-relaxed">
              <p>
                原生理解当前文档结构，通过工具调用闭环精准编辑、校验公式、保留修订痕迹，并支持拖入 PDF/截图 与四端跨应用协同。
              </p>
              <ul className="list-disc pl-5 space-y-1.5 text-[13.5px]">
                <li>
                  <strong>Word</strong>：默认开启原生红线修订（Tracked Changes）与批注，支持点击引用芯片直达段落。
                </li>
                <li>
                  <strong>Excel</strong>：优先写入动态公式并自动重算审计错误，支持原生图表、透视表与一键撤销。
                </li>
                <li>
                  <strong>PowerPoint</strong>：自动提取母版主题色与字体，支持就地改字及原生可编辑图表页合成。
                </li>
                <li>
                  <strong>PDF（Acrobat）</strong>：支持批注/替换建议、原位正文编辑与修改前预览、长文档 BM25 检索与分段总结、本地 Windows OCR、表格提取、表单读写、真脱敏、版本对比、双语翻译、页眉页脚/水印、历史快照抽屉、固定本地 PDF 与加密解锁。
                </li>
                <li>
                  <strong>跨应用协同</strong>：点击顶部工作区图标，可在 Word / Excel / PPT / PDF 间无缝传递表格与摘要。
                </li>
              </ul>
            </div>
          </div>
        </div>
      )}

      {/* Resend duplicate-write confirmation modal */}
      {pendingResendConfirm && (
        <div
          className="fixed inset-0 z-50 bg-slate-900/40 backdrop-blur-[1px] flex items-center justify-center p-3"
          onClick={() => setPendingResendConfirm(null)}
        >
          <div
            className="bg-white rounded-xl shadow-xl border border-slate-300 w-full max-w-[390px] overflow-hidden text-black"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="px-4 py-3 border-b border-slate-200 bg-amber-50 flex items-center justify-between">
              <div className="flex items-center gap-1.5 font-semibold text-[14px] text-amber-950">
                <ShieldAlert className="w-4 h-4 text-amber-600 shrink-0" />
                <span>上一轮已执行写入操作</span>
              </div>
              <button
                type="button"
                onClick={() => setPendingResendConfirm(null)}
                className="p-1 rounded hover:bg-amber-100 text-black cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="p-4 space-y-3 text-[13px]">
              <div className="text-slate-700">
                当前目标：<strong>{contextSnap.badge}</strong>。上一轮已执行以下 {pendingResendConfirm.priorWriteSummaries.length} 项写入（将保留历史记录以便追溯）：
              </div>
              <ul className="list-disc pl-5 space-y-1 text-[12px] text-slate-800 max-h-28 overflow-y-auto bg-slate-50 rounded-md p-2 border border-slate-200">
                {pendingResendConfirm.priorWriteSummaries.slice(0, 8).map((item, i) => (
                  <li key={i} className="break-words">{item}</li>
                ))}
              </ul>
              <div className="flex flex-col gap-2 pt-1">
                <button
                  type="button"
                  onClick={() => {
                    const idx = pendingResendConfirm.userIndex;
                    setPendingResendConfirm(null);
                    void runResendConfirmed(idx, 'answer_only');
                  }}
                  className="w-full px-3 py-1.5 rounded-md bg-blue-600 hover:bg-blue-700 text-white font-medium text-[12.5px] cursor-pointer"
                >
                  仅重新回答（只读模式，不重复写入）
                </button>
                <button
                  type="button"
                  onClick={() => {
                    const idx = pendingResendConfirm.userIndex;
                    setPendingResendConfirm(null);
                    void runResendConfirmed(idx, 'reexecute_preserve_history');
                  }}
                  className="w-full px-3 py-1.5 rounded-md bg-amber-50 hover:bg-amber-100 border border-amber-300 text-amber-950 font-medium text-[12.5px] cursor-pointer"
                >
                  再次执行（保留历史记录，写入前逐项确认）
                </button>
                <button
                  type="button"
                  onClick={() => setPendingResendConfirm(null)}
                  className="w-full px-3 py-1.5 rounded-md bg-white hover:bg-slate-100 border border-slate-300 text-slate-700 text-[12.5px] cursor-pointer"
                >
                  取消
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      <Suspense fallback={null}>
        {previewImage && (
          <ImagePreviewModal
            src={previewImage.src}
            name={previewImage.name}
            onClose={() => setPreviewImage(null)}
          />
        )}

        {showSettings && config && (
          <SettingsModal
            config={config}
            onClose={() => setShowSettings(false)}
            onSaved={(next) => {
              setConfig(next);
              void refreshHistory();
            }}
          />
        )}

        {showHistory && (
          <HistoryDrawer
            host={adapter.host}
            items={historyItems}
            storageDir={historyDir}
            activeConversationId={activeConversationId}
            loading={loadingHistory}
            error={historyError}
            onRefresh={refreshHistory}
            onSelect={async (id) => {
              const reqId = ++historySelectReqIdRef.current;
              try {
                const rec = await getConversation(id);
                if (reqId !== historySelectReqIdRef.current) return;
                if (isStreamingRef.current) handleStop();
                pdfSessionManagerRef.current.pruneDeletedConversations([rec.id]);
                pdfSessionManagerRef.current.resetCurrentSession();
                turnManagerRef.current.replaceConversationMessages(
                  rec.id,
                  rec.messages,
                  rec.version,
                );
                resetConversationUiState(rec.id, rec.messages);
                setShowHistory(false);
              } catch (err) {
                if (reqId !== historySelectReqIdRef.current) return;
                setHistoryError(err instanceof Error ? err.message : String(err));
              }
            }}
            onDelete={async (id) => {
              try {
                await deleteConversation(id);
                pdfSessionManagerRef.current.pruneDeletedConversations([id]);
                if (activeConversationIdRef.current === id) {
                  activeConversationIdRef.current = null;
                  messagesRef.current = [];
                  setActiveConversationId(null);
                  setMessages([]);
                }
                await refreshHistory();
              } catch (err) {
                setHistoryError(err instanceof Error ? err.message : String(err));
              }
            }}
            onDeleteMany={async (ids) => {
              if (ids.length === 0) return;
              try {
                const result = await deleteConversations(ids);
                pdfSessionManagerRef.current.pruneDeletedConversations(result.deletedIds);
                if (
                  activeConversationIdRef.current &&
                  result.deletedIds.includes(activeConversationIdRef.current)
                ) {
                  activeConversationIdRef.current = null;
                  messagesRef.current = [];
                  setActiveConversationId(null);
                  setMessages([]);
                }
                await refreshHistory();
                if (result.failedIds.length > 0) {
                  setHistoryError(`部分对话删除失败（${result.failedIds.length} 条），请重试`);
                } else if (result.invalidIds.length > 0) {
                  setHistoryError(`有 ${result.invalidIds.length} 条记录 ID 无效，未能删除`);
                }
              } catch (err) {
                setHistoryError(err instanceof Error ? err.message : String(err));
              }
            }}
            onOpenSettings={() => setShowSettings(true)}
            onClose={() => setShowHistory(false)}
          />
        )}

        {showWorkspace && (
          <WorkspaceDrawer
            host={adapter.host}
            artifacts={workspaceArtifacts}
            selectionText={contextSnap.selectionText}
            onRefresh={refreshWorkspace}
            onCitationClick={(target) => void handleCitationClick(target)}
            onInsertReference={(artifact) => {
              composerRef.current?.appendText(
                `请参考共享工作区素材 @「${artifact.title}」(id:${artifact.id}) `,
              );
            }}
            onClose={() => setShowWorkspace(false)}
          />
        )}

        {adapter.host === 'pdf' && showPdfSnapshots && (
          <PdfSnapshotsDrawer
            filePath={contextSnap.pdfState?.filePath}
            hasDoc={contextSnap.pdfState?.hasDoc}
            onRestored={async (info) => {
              if (info?.backupSnapshotId) {
                adapter.recordExternalSnapshot?.(
                  info.backupSnapshotId,
                  '恢复历史快照前版本',
                  info.filePath,
                );
              }
              setUndoVersion((v) => v + 1);
              await refreshContext();
            }}
            onClose={() => setShowPdfSnapshots(false)}
            onAutoClose={(msg) => {
              setShowPdfSnapshots(false);
              showToast('info', msg);
            }}
          />
        )}

        {adapter.host === 'pdf' && pdfPasswordTarget.open && (
          <PdfPasswordModal
            filePath={pdfPasswordTarget.filePath || contextSnap.pdfState?.filePath}
            onUnlocked={() => {
              setNeedsPasswordPath(null);
              void refreshContext();
            }}
            onClose={() => setPdfPasswordTarget({ open: false })}
          />
        )}
      </Suspense>
    </div>
  );
};
