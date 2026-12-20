import type {
  CitationTarget,
  GeneratedImageItem,
  OfficeHostType,
  ToolCallRequest,
  ToolCallResult,
  ToolDefinition,
} from '@gemini-office/shared';

export interface SelectionQuote {
  source: string;
  label: string;
  text: string;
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

export interface HostContextSnapshot {
  badge: string;
  promptContext: string;
  selectionText?: string;
}

export interface UndoCapability {
  canUndo: boolean;
  label?: string;
}

export interface ToolExecutionContext {
  providerId: string;
  model: string;
  resolveImage: (imageId?: string) => GeneratedImageItem | undefined;
  getUninsertedTurnImage: () => GeneratedImageItem | undefined;
  markImageInserted: (imageId: string) => void;
  registerGeneratedImage: (image: GeneratedImageItem) => void;
}

export interface HostAdapter {
  readonly host: OfficeHostType;
  readonly displayName: string;
  detectCapabilities(): Promise<string[]>;
  getContextSnapshot(): Promise<HostContextSnapshot>;
  getLiveSelection?(): Promise<SelectionQuote | null>;
  subscribeSelectionChanged?(onChange: () => void): () => void;
  getSystemPromptAddon(): string;
  getTools(): ToolDefinition[];
  describeActionPreview(call: ToolCallRequest): string;
  executeTool(call: ToolCallRequest, execContext?: ToolExecutionContext): Promise<ToolCallResult>;
  navigateToCitation(target: CitationTarget): Promise<void>;
  getUndoState?(): UndoCapability;
  undoLastMutation?(): Promise<{ ok: boolean; message: string }>;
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
