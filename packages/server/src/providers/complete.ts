import type { StreamEvent } from '@gemini-office/shared';
import { loadConfig, resolveProvider } from '../config/store.js';
import { getProviderAdapter } from './index.js';

export interface CompleteTextOptions {
  providerId?: string;
  model?: string;
  systemPrompt: string;
  userText: string;
  signal?: AbortSignal;
}

/**
 * Runs a single non-tool text completion through the configured provider adapter
 * by collecting `text_delta` events from `streamChat`.
 */
export async function completeText(opts: CompleteTextOptions): Promise<string> {
  const config = loadConfig();
  const profile = resolveProvider(opts.providerId);
  const adapter = getProviderAdapter(profile.kind);
  const model = opts.model?.trim() || config.activeModel || profile.defaultModel;
  const controller = new AbortController();
  const signal = opts.signal ?? controller.signal;

  let text = '';
  let streamErr: string | null = null;
  const emit = (ev: StreamEvent) => {
    if (ev.type === 'text_delta') {
      text += ev.text;
    } else if (ev.type === 'error') {
      streamErr = ev.message;
    }
  };

  await adapter.streamChat(
    profile,
    {
      host: 'pdf',
      providerId: profile.id,
      model,
      systemPrompt: opts.systemPrompt,
      messages: [{ role: 'user', text: opts.userText }],
      tools: [],
      enableWebSearch: false,
      thinkingLevel: 'low',
      temperature: 0.2,
    },
    emit,
    signal,
  );

  if (streamErr) {
    throw new Error(streamErr);
  }
  return text.trim();
}

export async function mapWithConcurrency<T, R>(
  items: readonly T[],
  concurrency: number,
  fn: (item: T, index: number) => Promise<R>,
): Promise<R[]> {
  const limit = Math.max(1, Math.floor(concurrency) || 1);
  const results = new Array<R>(items.length);
  let nextIdx = 0;

  const worker = async () => {
    while (true) {
      const idx = nextIdx;
      nextIdx += 1;
      if (idx >= items.length) return;
      results[idx] = await fn(items[idx]!, idx);
    }
  };

  const workers: Promise<void>[] = [];
  for (let i = 0; i < Math.min(limit, items.length); i++) {
    workers.push(worker());
  }
  await Promise.all(workers);
  return results;
}
