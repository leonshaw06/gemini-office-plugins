import type {
  AttachmentItem,
  PendingCommentItem,
  PendingQuoteItem,
  UIMessage,
} from '@gemini-office/shared';
import type { HostContextSnapshot } from './hostAdapter';

export interface PdfTurnCheckpoint {
  startDepth: number;
  startSeq?: number;
  count: number;
  filePath?: string;
}

export interface PdfSessionSnapshot {
  activeConversationId: string | null;
  messages: UIMessage[];
  turnCheckpoints: Record<string, PdfTurnCheckpoint>;
  pendingQuotes: PendingQuoteItem[];
  quotesTrayExpanded: boolean;
  pendingComments: PendingCommentItem[];
  commentsTrayExpanded: boolean;
  attachments: AttachmentItem[];
  inputText: string;
}

export type PdfStateInfo = NonNullable<HostContextSnapshot['pdfState']>;

export interface PdfReconcileOptions {
  busy: boolean;
  preserveComposerDraft?: boolean;
}

export type PdfReconcileResult =
  | { switched: false }
  | {
      switched: true;
      mode: 'fresh' | 'restored';
      prevDocKey: string;
      nextDocKey: string;
      displayName: string;
      nextSession: PdfSessionSnapshot;
      hadPreviousContent: boolean;
      restoredHasContent: boolean;
    };

const MAX_STASHED_SESSIONS = 12;
const CHAT_QUOTE_SOURCE = 'chat:quote';

export function normalizePdfFilePath(rawPath: string): string {
  return rawPath.trim().replace(/\//g, '\\').toLowerCase();
}

export function buildPdfDocKey(input: {
  docKey?: string;
  filePath?: string;
  fileName?: string;
  title?: string;
}): string | null {
  if (input.docKey && input.docKey.trim()) {
    return input.docKey.trim();
  }
  if (input.filePath && input.filePath.trim()) {
    return `path:${normalizePdfFilePath(input.filePath)}`;
  }
  if (input.fileName && input.fileName.trim()) {
    return `name:${input.fileName.trim().toLowerCase()}`;
  }
  if (input.title && input.title.trim()) {
    return `title:${input.title.trim().toLowerCase()}`;
  }
  return null;
}

function stripPdfExtension(name: string): string {
  const lower = name.trim().toLowerCase();
  return lower.endsWith('.pdf') ? lower.slice(0, -4) : lower;
}

export function extractBasenameFromDocKey(key: string): string {
  if (key.startsWith('path:')) {
    const rest = key.slice(5);
    const parts = rest.split(/[/\\]/).filter(Boolean);
    return (parts[parts.length - 1] || rest).toLowerCase();
  }
  if (key.startsWith('name:')) {
    return key.slice(5).trim().toLowerCase();
  }
  if (key.startsWith('title:')) {
    return key.slice(6).trim().toLowerCase();
  }
  return key.trim().toLowerCase();
}

export function isSamePdfDocument(keyA: string, keyB: string): boolean {
  if (keyA === keyB) return true;
  // Two explicit filesystem paths must match identically (e.g. v1\paper.pdf != v2\paper.pdf)
  if (keyA.startsWith('path:') && keyB.startsWith('path:')) {
    return false;
  }
  const baseA = stripPdfExtension(extractBasenameFromDocKey(keyA));
  const baseB = stripPdfExtension(extractBasenameFromDocKey(keyB));
  return Boolean(baseA && baseB && baseA === baseB);
}

export function createEmptyPdfSession(initialInputText = ''): PdfSessionSnapshot {
  return {
    activeConversationId: null,
    messages: [],
    turnCheckpoints: {},
    pendingQuotes: [],
    quotesTrayExpanded: false,
    pendingComments: [],
    commentsTrayExpanded: false,
    attachments: [],
    inputText: initialInputText,
  };
}

export function hasMeaningfulPdfSession(session: PdfSessionSnapshot): boolean {
  return (
    session.messages.length > 0 ||
    session.activeConversationId !== null ||
    session.pendingQuotes.length > 0 ||
    session.pendingComments.length > 0 ||
    session.attachments.length > 0 ||
    session.inputText.trim().length > 0
  );
}

function cloneSessionForStash(
  session: PdfSessionSnapshot,
  clearInputText: boolean,
): PdfSessionSnapshot {
  return {
    activeConversationId: session.activeConversationId,
    messages: [...session.messages],
    turnCheckpoints: { ...session.turnCheckpoints },
    // Inline chat quotes rely on live composer DOM chips; stash only document quotes
    pendingQuotes: session.pendingQuotes
      .filter((q) => q.source !== CHAT_QUOTE_SOURCE)
      .map((q) => ({ ...q })),
    quotesTrayExpanded: session.quotesTrayExpanded,
    pendingComments: session.pendingComments.map((c) => ({ ...c })),
    commentsTrayExpanded: session.commentsTrayExpanded,
    attachments: session.attachments.map((a) => ({ ...a })),
    inputText: clearInputText ? '' : session.inputText,
  };
}

interface OpenPdfTracker {
  baseSet: Set<string>;
  pathSet: Set<string> | null;
}

function buildOpenTracker(pdfState: PdfStateInfo): OpenPdfTracker | null {
  if (pdfState.pinned || pdfState.reopening || pdfState.statusOk === false) {
    return null;
  }
  if (
    !Array.isArray(pdfState.openFileNames) ||
    typeof pdfState.openDocCount !== 'number' ||
    pdfState.openDocCount <= 0 ||
    pdfState.openFileNames.length < pdfState.openDocCount
  ) {
    return null;
  }
  const baseSet = new Set<string>();
  for (const raw of pdfState.openFileNames) {
    const trimmed = raw.trim().toLowerCase();
    if (!trimmed) continue;
    baseSet.add(trimmed);
    const stripped = stripPdfExtension(trimmed);
    if (stripped) baseSet.add(stripped);
  }
  if (baseSet.size === 0) return null;

  let pathSet: Set<string> | null = null;
  if (
    Array.isArray(pdfState.openFilePaths) &&
    pdfState.openFilePaths.length >= pdfState.openDocCount
  ) {
    const paths = new Set<string>();
    for (const raw of pdfState.openFilePaths) {
      const norm = normalizePdfFilePath(raw);
      if (norm) paths.add(norm);
    }
    if (paths.size >= pdfState.openDocCount) {
      pathSet = paths;
    }
  }
  return { baseSet, pathSet };
}

function isDocKeyInOpenTracker(docKey: string, tracker: OpenPdfTracker): boolean {
  if (docKey.startsWith('path:') && tracker.pathSet) {
    return tracker.pathSet.has(docKey.slice(5));
  }
  const base = extractBasenameFromDocKey(docKey);
  if (!base) return false;
  return tracker.baseSet.has(base) || tracker.baseSet.has(stripPdfExtension(base));
}

/**
 * Isolates PDF sidebar conversation sessions per open PDF document so opening a new PDF
 * starts on a clean conversation instead of leaking a previous PDF's dialogue, while
 * preserving live sessions when switching tabs between currently open PDFs.
 */
export class PdfDocumentSessionManager {
  private boundDocKey: string | null = null;
  private activeDocClosed = false;
  private stashedSessions = new Map<string, PdfSessionSnapshot>();

  getBoundDocKey(): string | null {
    return this.boundDocKey;
  }

  getStashedCount(): number {
    return this.stashedSessions.size;
  }

  private findStashedKey(targetKey: string): string | null {
    if (this.stashedSessions.has(targetKey)) return targetKey;
    for (const k of this.stashedSessions.keys()) {
      if (isSamePdfDocument(k, targetKey)) {
        return k;
      }
    }
    return null;
  }

  private putStash(key: string, session: PdfSessionSnapshot): void {
    const existing = this.findStashedKey(key);
    if (existing) {
      this.stashedSessions.delete(existing);
    }
    this.stashedSessions.set(key, session);
    while (this.stashedSessions.size > MAX_STASHED_SESSIONS) {
      const oldest = this.stashedSessions.keys().next().value;
      if (oldest === undefined) break;
      this.stashedSessions.delete(oldest);
    }
  }

  resetCurrentSession(): void {
    if (this.boundDocKey) {
      const existing = this.findStashedKey(this.boundDocKey);
      if (existing) {
        this.stashedSessions.delete(existing);
      }
    }
    this.activeDocClosed = false;
  }

  pruneDeletedConversations(deletedIds: Iterable<string>): void {
    const idSet = new Set(deletedIds);
    if (idSet.size === 0) return;
    for (const [k, snap] of this.stashedSessions.entries()) {
      if (snap.activeConversationId && idSet.has(snap.activeConversationId)) {
        this.stashedSessions.delete(k);
      }
    }
  }

  reconcile(
    pdfState: PdfStateInfo | undefined,
    currentSession: PdfSessionSnapshot,
    opts: PdfReconcileOptions,
  ): PdfReconcileResult {
    if (!pdfState || opts.busy || pdfState.reopening || pdfState.statusOk === false) {
      return { switched: false };
    }

    if (!pdfState.hasDoc) {
      if (!pdfState.pinned && pdfState.openDocCount === 0) {
        this.stashedSessions.clear();
        if (this.boundDocKey !== null) {
          this.activeDocClosed = true;
        }
      }
      return { switched: false };
    }

    const nextKey = buildPdfDocKey({
      docKey: pdfState.docKey,
      filePath: pdfState.filePath,
      fileName: pdfState.displayName,
    });
    if (!nextKey) {
      return { switched: false };
    }

    const openTracker = buildOpenTracker(pdfState);
    if (openTracker) {
      for (const k of Array.from(this.stashedSessions.keys())) {
        if (!isDocKeyInOpenTracker(k, openTracker)) {
          this.stashedSessions.delete(k);
        }
      }
    }

    if (this.boundDocKey === null) {
      this.boundDocKey = nextKey;
      this.activeDocClosed = false;
      return { switched: false };
    }

    if (!this.activeDocClosed && isSamePdfDocument(this.boundDocKey, nextKey)) {
      // Upgrade fallback name/title key to canonical filesystem path when resolved
      if (nextKey.startsWith('path:') && !this.boundDocKey.startsWith('path:')) {
        this.boundDocKey = nextKey;
      }
      return { switched: false };
    }

    const prevDocKey = this.boundDocKey;
    const preserveDraft = Boolean(opts.preserveComposerDraft);
    const hadPreviousContent = hasMeaningfulPdfSession(currentSession);
    const prevSessionForStash = cloneSessionForStash(currentSession, preserveDraft);
    const shouldStashPrev =
      !this.activeDocClosed &&
      hasMeaningfulPdfSession(prevSessionForStash) &&
      (!openTracker || isDocKeyInOpenTracker(prevDocKey, openTracker));

    if (shouldStashPrev) {
      this.putStash(prevDocKey, prevSessionForStash);
    }

    const matchedKey = this.activeDocClosed ? null : this.findStashedKey(nextKey);
    const restored = matchedKey ? this.stashedSessions.get(matchedKey) : undefined;
    if (matchedKey) {
      this.stashedSessions.delete(matchedKey);
    }

    this.boundDocKey = nextKey;
    this.activeDocClosed = false;

    const draftText = preserveDraft ? currentSession.inputText : '';
    const nextSession: PdfSessionSnapshot = restored
      ? {
          ...restored,
          inputText: restored.inputText.trim() ? restored.inputText : draftText,
        }
      : createEmptyPdfSession(draftText);

    const displayName =
      pdfState.displayName?.trim() ||
      (pdfState.filePath ? pdfState.filePath.split(/[/\\]/).pop() || '' : '') ||
      extractBasenameFromDocKey(nextKey) ||
      'PDF';

    return {
      switched: true,
      mode: restored ? 'restored' : 'fresh',
      prevDocKey,
      nextDocKey: nextKey,
      displayName,
      nextSession,
      hadPreviousContent,
      restoredHasContent: Boolean(restored && hasMeaningfulPdfSession(restored)),
    };
  }
}
