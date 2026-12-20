import type {
  CitationTarget,
  OfficeHostType,
  ToolCallRequest,
  ToolCallResult,
  ToolDefinition,
} from '@gemini-office/shared';

export interface HostContextSnapshot {
  badge: string;
  promptContext: string;
  selectionText?: string;
}

export interface UndoCapability {
  canUndo: boolean;
  label?: string;
}

export interface HostAdapter {
  readonly host: OfficeHostType;
  readonly displayName: string;
  detectCapabilities(): Promise<string[]>;
  getContextSnapshot(): Promise<HostContextSnapshot>;
  getSystemPromptAddon(): string;
  getTools(): ToolDefinition[];
  describeActionPreview(call: ToolCallRequest): string;
  executeTool(call: ToolCallRequest): Promise<ToolCallResult>;
  navigateToCitation(target: CitationTarget): Promise<void>;
  getUndoState?(): UndoCapability;
  undoLastMutation?(): Promise<{ ok: boolean; message: string }>;
}
