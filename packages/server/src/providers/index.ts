import type { ProviderKind } from '@gemini-office/shared';
import type { LLMProviderAdapter } from './types.js';
import { generateGeminiImage, geminiProvider, runGeminiWebSearch } from './gemini.js';
import { openaiCompatibleProvider } from './openai.js';
import { anthropicCompatibleProvider } from './anthropic.js';

export function getProviderAdapter(kind: ProviderKind): LLMProviderAdapter {
  switch (kind) {
    case 'gemini':
      return geminiProvider;
    case 'openai-compatible':
      return openaiCompatibleProvider;
    case 'anthropic-compatible':
      return anthropicCompatibleProvider;
    default:
      throw new Error(`Unsupported provider kind: ${String(kind)}`);
  }
}

export { generateGeminiImage, runGeminiWebSearch };
