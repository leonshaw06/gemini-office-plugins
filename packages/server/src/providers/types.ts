import type {
  ChatStreamRequest,
  ModelInfo,
  ProviderProfile,
  StreamEvent,
} from '@gemini-office/shared';

export interface LLMProviderAdapter {
  listModels(profile: ProviderProfile): Promise<ModelInfo[]>;
  streamChat(
    profile: ProviderProfile,
    req: ChatStreamRequest,
    emit: (event: StreamEvent) => void,
    signal: AbortSignal,
  ): Promise<void>;
}
