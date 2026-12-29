import type {
  AttachmentItem,
  CitationTarget,
  GeneratedImageItem,
  OfficeHostType,
  SelectionBoundsPt,
  SelectionKind,
  SelectionSyncReason,
  ToolCallRequest,
  ToolCallResult,
  ToolDefinition,
} from '@gemini-office/shared';

export interface SelectionQuote {
  source: string;
  label: string;
  text: string;
  kind?: SelectionKind;
  boundsPt?: SelectionBoundsPt;
}

/**
 * Extracts the current Office document's file name from Office.context.document.url when available.
 */
export function getOfficeDocumentFileName(): string | undefined {
  try {
    const rawUrl = typeof Office !== 'undefined' ? Office?.context?.document?.url : '';
    if (!rawUrl || typeof rawUrl !== 'string') return undefined;
    const withoutQuery = rawUrl.split('?')[0]?.split('#')[0] || '';
    const segments = withoutQuery.split(/[/\\]/).filter(Boolean);
    const last = segments[segments.length - 1];
    if (!last) return undefined;
    try {
      return decodeURIComponent(last);
    } catch {
      return last;
    }
  } catch {
    return undefined;
  }
}

/**
 * Reads the compressed OOXML package (.docx / .xlsx / .pptx) of the currently open
 * Office document as Base64 via Office.context.document.getFileAsync.
 */
export function readCurrentOfficeFileBase64(): Promise<string> {
  return new Promise((resolve, reject) => {
    if (typeof Office === 'undefined' || !Office?.context?.document?.getFileAsync) {
      reject(new Error('当前宿主不支持 getFileAsync'));
      return;
    }

    Office.context.document.getFileAsync(
      Office.FileType.Compressed,
      { sliceSize: 4 * 1024 * 1024 },
      (asyncResult) => {
        if (asyncResult.status !== Office.AsyncResultStatus.Succeeded) {
          reject(new Error(asyncResult.error?.message || '读取当前文档文件失败'));
          return;
        }

        const file = asyncResult.value;
        const sliceCount = file.sliceCount;
        const slices: Uint8Array[] = [];
        let received = 0;

        const finish = (base64: string) => {
          file.closeAsync(() => resolve(base64));
        };

        const readSlice = (index: number) => {
          file.getSliceAsync(index, (sliceResult) => {
            if (sliceResult.status !== Office.AsyncResultStatus.Succeeded) {
              file.closeAsync(() => {
                reject(new Error(sliceResult.error?.message || `读取文件分片 ${index} 失败`));
              });
              return;
            }
            const raw = sliceResult.value.data;
            const arr =
              raw instanceof Uint8Array
                ? raw
                : Array.isArray(raw)
                  ? new Uint8Array(raw)
                  : new Uint8Array(0);
            slices[index] = arr;
            received++;
            if (received === sliceCount) {
              const totalLen = slices.reduce((sum, s) => sum + s.length, 0);
              const merged = new Uint8Array(totalLen);
              let offset = 0;
              for (const s of slices) {
                merged.set(s, offset);
                offset += s.length;
              }
              const chunkSize = 0x8000;
              const parts: string[] = [];
              for (let i = 0; i < merged.length; i += chunkSize) {
                parts.push(String.fromCharCode(...merged.subarray(i, i + chunkSize)));
              }
              finish(btoa(parts.join('')));
            } else {
              readSlice(index + 1);
            }
          });
        };

        if (sliceCount === 0) {
          finish('');
        } else {
          readSlice(0);
        }
      },
    );
  });
}

export interface HostContextSnapshot {
  badge: string;
  promptContext: string;
  selectionText?: string;
  pdfState?: {
    hasDoc: boolean;
    pinned: boolean;
    filePath?: string;
    docKey?: string;
    displayName?: string;
    needsPassword?: boolean;
    reopening?: boolean;
    openDocCount?: number;
    openFileNames?: string[];
    openFilePaths?: string[];
    statusOk?: boolean;
  };
}

export interface UndoCapability {
  canUndo: boolean;
  label?: string;
  blockedReason?: string;
}

export interface ToolExecutionContext {
  providerId: string;
  model: string;
  turnId?: string;
  targetLock?: HostTargetLock;
  resolveImage: (imageId?: string) => GeneratedImageItem | undefined;
  getUninsertedTurnImage: () => GeneratedImageItem | undefined;
  markImageInserted: (imageId: string) => void;
  registerGeneratedImage: (image: GeneratedImageItem) => void;
}

export interface HostTargetLock {
  targetId: string;
  filePath?: string;
  version?: string;
  label?: string;
  /** Frozen arguments bound at preview/lock time so execution targets the exact approved object */
  frozenArgs?: Record<string, unknown>;
  /** Adapter-specific binding metadata (e.g. sheetId, slideId, revision fingerprints) */
  meta?: Record<string, unknown>;
}

export interface HostTurnUndoSummary {
  count: number;
  restorableCount: number;
  nonRestorableLabels: string[];
}

export interface HostAdapter {
  readonly host: OfficeHostType;
  readonly displayName: string;
  detectCapabilities(): Promise<string[]>;
  getContextSnapshot(): Promise<HostContextSnapshot>;
  getLiveSelection?(options?: { reason?: SelectionSyncReason }): Promise<SelectionQuote | null>;
  captureSelectionImages?(quote: SelectionQuote): Promise<AttachmentItem[]>;
  subscribeSelectionChanged?(onChange: () => void): () => void;
  getSystemPromptAddon(): string;
  getTools(): ToolDefinition[];
  classifyToolCall?(call: ToolCallRequest): 'read' | 'write' | undefined;
  validateToolCall?(
    call: ToolCallRequest,
  ):
    | { ok: true; normalizedCall?: ToolCallRequest; preview?: string }
    | { ok: false; error: string };
  prepareActionPreview?(call: ToolCallRequest, targetLock?: HostTargetLock | null): Promise<string | null>;
  captureTargetLock?(call?: ToolCallRequest): Promise<HostTargetLock | null>;
  verifyTargetLock?(
    lock: HostTargetLock,
    call?: ToolCallRequest,
  ): Promise<{ ok: true } | { ok: false; reason: string }>;
  describeActionPreview(call: ToolCallRequest): string;
  executeTool(call: ToolCallRequest, execContext?: ToolExecutionContext): Promise<ToolCallResult>;
  navigateToCitation(target: CitationTarget): Promise<void>;
  beginTurn?(turnId: string): number;
  bindCallToTurn?(callId: string, turnId: string): void;
  getUndoState?(): UndoCapability;
  getUndoDepth?(): number;
  getMutationSequence?(): number;
  getTurnUndoSummary?(sinceSequence: number, turnId?: string, filePath?: string): HostTurnUndoSummary;
  undoLastMutation?(): Promise<{ ok: boolean; message: string }>;
  undoToDepth?(targetDepth: number): Promise<{
    ok: boolean;
    undoneCount: number;
    message: string;
    restoredItems?: string[];
    unrestoredItems?: string[];
  }>;
  undoSinceSequence?(sinceSequence: number, turnId?: string, filePath?: string): Promise<{
    ok: boolean;
    undoneCount: number;
    message: string;
    restoredItems?: string[];
    unrestoredItems?: string[];
  }>;
  recordExternalSnapshot?(snapshotId: string, label: string, filePath?: string): void;
  insertGeneratedImage?(image: GeneratedImageItem): Promise<{ ok: boolean; message: string }>;
}

/**
 * Subscribes to Office Common API DocumentSelectionChanged across Word, Excel, and PowerPoint.
 * Returns an unsubscribe cleanup function.
 */
export function subscribeOfficeSelectionChanged(onChange: () => void): () => void {
  const doc = typeof Office !== 'undefined' ? Office?.context?.document : undefined;
  const eventType =
    typeof Office !== 'undefined' ? Office?.EventType?.DocumentSelectionChanged : undefined;
  if (!doc?.addHandlerAsync || !eventType) {
    return () => {};
  }

  let disposed = false;
  let registered = false;
  let retryTimer: number | null = null;
  let attempts = 0;

  const handler = () => {
    if (!disposed) {
      onChange();
    }
  };

  const tryRegister = () => {
    if (disposed || registered) return;
    attempts += 1;
    try {
      doc.addHandlerAsync(eventType, handler, (res) => {
        if (res.status === Office.AsyncResultStatus.Succeeded) {
          registered = true;
          if (disposed) {
            try {
              doc.removeHandlerAsync(eventType, { handler });
            } catch {
              // ignore cleanup failures when host is closing
            }
          }
          return;
        }
        // Retry transient host init errors so selection tracking never stays silently dead.
        if (!disposed && attempts < 3) {
          const delayMs = attempts === 1 ? 500 : 1500;
          retryTimer = window.setTimeout(() => {
            retryTimer = null;
            tryRegister();
          }, delayMs);
        }
      });
    } catch {
      if (!disposed && attempts < 3) {
        const delayMs = attempts === 1 ? 500 : 1500;
        retryTimer = window.setTimeout(() => {
          retryTimer = null;
          tryRegister();
        }, delayMs);
      }
    }
  };

  tryRegister();

  return () => {
    disposed = true;
    if (retryTimer !== null) {
      window.clearTimeout(retryTimer);
      retryTimer = null;
    }
    if (registered) {
      try {
        doc.removeHandlerAsync(eventType, { handler });
      } catch {
        // ignore cleanup failures when host is closing
      }
    }
  };
}
