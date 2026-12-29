import crypto from 'node:crypto';
import {
  getModelThinkingCapability,
  normalizeThinkingLevelForModel,
  type ChatStreamRequest,
  type ModelInfo,
  type ProviderProfile,
  type StreamEvent,
  type ToolDefinition,
  type WireMessage,
} from '@gemini-office/shared';
import type { LLMProviderAdapter } from './types.js';

function normalizeBaseUrl(baseUrl?: string): string {
  return (baseUrl || 'https://api.anthropic.com').replace(/\/+$/, '');
}

function buildHeaders(profile: ProviderProfile): Record<string, string> {
  if (!profile.apiKey) {
    throw new Error(`Provider「${profile.name}」尚未配置 API Key。`);
  }
  return {
    'Content-Type': 'application/json',
    'x-api-key': profile.apiKey,
    'anthropic-version': '2023-06-01',
    ...profile.customHeaders,
  };
}

const ANTHROPIC_SUPPORTED_IMAGE_MIMES = new Set([
  'image/jpeg',
  'image/png',
  'image/gif',
  'image/webp',
]);

const TEXT_ATTACHMENT_EXT_RE =
  /\.(?:csv|tsv|txt|md|markdown|json|xml|yaml|yml|log|ini|toml|html?|css|js|jsx|ts|tsx|py|sql|sh|ps1|tex)$/i;

export function toAnthropicMessages(messages: WireMessage[]) {
  const out: Array<{ role: 'user' | 'assistant'; content: Array<Record<string, unknown>> }> = [];

  for (const msg of messages) {
    if (msg.role === 'user') {
      const blocks: Array<Record<string, unknown>> = [];
      if (msg.attachments) {
        for (const att of msg.attachments) {
          const mime = (att.mimeType || '').toLowerCase().trim();
          if (ANTHROPIC_SUPPORTED_IMAGE_MIMES.has(mime)) {
            blocks.push({
              type: 'image',
              source: {
                type: 'base64',
                media_type: mime,
                data: att.dataBase64,
              },
            });
          } else if (mime === 'application/pdf') {
            blocks.push({
              type: 'document',
              source: {
                type: 'base64',
                media_type: 'application/pdf',
                data: att.dataBase64,
              },
            });
          } else if (
            mime.startsWith('text/') ||
            mime === 'application/json' ||
            mime === 'application/xml' ||
            mime === 'application/csv' ||
            (mime === 'application/vnd.ms-excel' && /\.csv$/i.test(att.name || '')) ||
            TEXT_ATTACHMENT_EXT_RE.test(att.name || '')
          ) {
            const decoded = Buffer.from(att.dataBase64, 'base64').toString('utf8');
            blocks.push({ type: 'text', text: `[附件 ${att.name}]\n${decoded.slice(0, 60000)}` });
          } else {
            blocks.push({
              type: 'text',
              text: `[不支持的附件类型：${att.name} (${att.mimeType || 'unknown'})，当前 Anthropic 兼容接口无法直接读取该二进制文件]`,
            });
          }
        }
      }
      if (msg.text) {
        blocks.push({ type: 'text', text: msg.text });
      }
      if (blocks.length > 0) {
        out.push({ role: 'user', content: blocks });
      }
      continue;
    }

    if (msg.role === 'assistant') {
      const blocks: Array<Record<string, unknown>> = [];
      if (msg.thinkingBlocks && msg.thinkingBlocks.length > 0) {
        for (const tb of msg.thinkingBlocks) {
          if (tb.type === 'thinking' && tb.signature) {
            blocks.push({
              type: 'thinking',
              thinking: tb.thinking ?? '',
              signature: tb.signature,
            });
          } else if (tb.type === 'redacted_thinking' && tb.data) {
            blocks.push({
              type: 'redacted_thinking',
              data: tb.data,
            });
          }
        }
      }
      if (msg.text) {
        blocks.push({ type: 'text', text: msg.text });
      }
      if (msg.toolCalls) {
        for (const tc of msg.toolCalls) {
          blocks.push({
            type: 'tool_use',
            id: tc.id,
            name: tc.name,
            input: tc.args ?? {},
          });
        }
      }
      if (blocks.length > 0) {
        out.push({ role: 'assistant', content: blocks });
      }
      continue;
    }

    if (msg.role === 'tool' && msg.toolResults) {
      const blocks = msg.toolResults.map((res) => {
        const jsonText = JSON.stringify(
          res.ok ? { ok: true, result: res.output ?? 'ok' } : { ok: false, error: res.error },
        );
        const validImages =
          res.ok && res.images
            ? res.images.filter((img) => img.dataBase64 && img.mimeType)
            : [];
        if (validImages.length > 0) {
          return {
            type: 'tool_result',
            tool_use_id: res.callId,
            is_error: false,
            content: [
              { type: 'text', text: jsonText },
              ...validImages.map((img) => ({
                type: 'image',
                source: {
                  type: 'base64',
                  media_type: img.mimeType,
                  data: img.dataBase64,
                },
              })),
            ],
          };
        }
        return {
          type: 'tool_result',
          tool_use_id: res.callId,
          is_error: !res.ok,
          content: jsonText,
        };
      });
      out.push({ role: 'user', content: blocks });
    }
  }

  return out;
}

function toAnthropicTools(tools: ToolDefinition[]) {
  return tools.map((t) => ({
    name: t.name,
    description: t.description,
    input_schema: t.parameters,
  }));
}

export const anthropicCompatibleProvider: LLMProviderAdapter = {
  async listModels(profile: ProviderProfile): Promise<ModelInfo[]> {
    const baseUrl = normalizeBaseUrl(profile.baseUrl);
    const res = await fetch(`${baseUrl}/v1/models`, {
      method: 'GET',
      headers: buildHeaders(profile),
    });
    if (!res.ok) {
      const body = await res.text().catch(() => '');
      throw new Error(`拉取 Anthropic 模型列表失败 (${res.status}): ${body.slice(0, 300)}`);
    }
    const json = (await res.json()) as {
      data?: Array<{ id: string; display_name?: string }>;
    };
    return (json.data || []).map((item) => ({
      id: item.id,
      displayName: item.display_name || item.id,
      providerKind: 'anthropic-compatible' as const,
    }));
  },

  async streamChat(
    profile: ProviderProfile,
    req: ChatStreamRequest,
    emit: (event: StreamEvent) => void,
    signal: AbortSignal,
  ): Promise<void> {
    const baseUrl = normalizeBaseUrl(profile.baseUrl);
    const model = req.model || profile.defaultModel || 'claude-sonnet-4-20250514';

    let maxTokens = 8192;
    let thinkingBlock: { type: 'enabled'; budget_tokens: number } | undefined;
    if (req.thinkingLevel) {
      const cap = getModelThinkingCapability('anthropic-compatible', model);
      if (cap.supported && cap.mode === 'anthropic-budget') {
        const normalized = normalizeThinkingLevelForModel(
          'anthropic-compatible',
          model,
          req.thinkingLevel,
        );
        if (normalized !== 'off') {
          const budgetMap = { minimal: 1024, low: 2048, medium: 6144, high: 12288, xhigh: 16384 };
          const budget = budgetMap[normalized] || 4096;
          thinkingBlock = { type: 'enabled', budget_tokens: budget };
          maxTokens = Math.max(maxTokens, budget + 4096);
        }
      }
    }

    const payload: Record<string, unknown> = {
      model,
      max_tokens: maxTokens,
      stream: true,
      system: req.systemPrompt,
      messages: toAnthropicMessages(req.messages),
    };
    if (thinkingBlock) {
      payload.thinking = thinkingBlock;
    }
    if (req.tools.length > 0) {
      payload.tools = toAnthropicTools(req.tools);
    }

    const res = await fetch(`${baseUrl}/v1/messages`, {
      method: 'POST',
      headers: buildHeaders(profile),
      body: JSON.stringify(payload),
      signal,
    });

    if (!res.ok || !res.body) {
      const errText = await res.text().catch(() => '');
      throw new Error(`Anthropic 兼容接口请求失败 (${res.status}): ${errText.slice(0, 500)}`);
    }

    const reader = res.body.getReader();
    const decoder = new TextDecoder('utf-8');
    let buffer = '';
    let finishReason: string | undefined;
    let seenMessageStop = false;
    let hasToolParseError = false;
    let streamErrorSeen = false;

    const activeTools = new Map<number, { id: string; name: string; inputJson: string }>();
    const activeThinking = new Map<
      number,
      { type: 'thinking' | 'redacted_thinking'; thinking: string; signature: string; data: string }
    >();
    const finalizedTools: Array<{ id: string; name: string; args: Record<string, unknown> }> = [];

    const handleEvent = (dataStr: string) => {
      let ev: Record<string, unknown>;
      try {
        ev = JSON.parse(dataStr) as Record<string, unknown>;
      } catch {
        return;
      }

      const type = ev.type as string;
      if (type === 'message_start') {
        const msg = ev.message as { usage?: { input_tokens?: number } } | undefined;
        if (typeof msg?.usage?.input_tokens === 'number') {
          emit({ type: 'usage', inputTokens: msg.usage.input_tokens });
        }
      } else if (type === 'content_block_start') {
        const index = Number(ev.index ?? 0);
        const block = ev.content_block as
          | { type?: string; id?: string; name?: string; thinking?: string; signature?: string; data?: string }
          | undefined;
        if (block?.type === 'tool_use' && block.name) {
          activeTools.set(index, {
            id: block.id || `call_${crypto.randomUUID().slice(0, 12)}`,
            name: block.name,
            inputJson: '',
          });
        } else if (block?.type === 'thinking') {
          activeThinking.set(index, {
            type: 'thinking',
            thinking: typeof block.thinking === 'string' ? block.thinking : '',
            signature: typeof block.signature === 'string' ? block.signature : '',
            data: '',
          });
        } else if (block?.type === 'redacted_thinking') {
          activeThinking.set(index, {
            type: 'redacted_thinking',
            thinking: '',
            signature: '',
            data: typeof block.data === 'string' ? block.data : '',
          });
        }
      } else if (type === 'content_block_delta') {
        const index = Number(ev.index ?? 0);
        const delta = ev.delta as {
          type?: string;
          text?: string;
          thinking?: string;
          signature?: string;
          partial_json?: string;
        };
        if (delta?.type === 'text_delta' && delta.text) {
          emit({ type: 'text_delta', text: delta.text });
        } else if (delta?.type === 'thinking_delta' && delta.thinking) {
          const tb = activeThinking.get(index);
          if (tb && tb.type === 'thinking') {
            tb.thinking += delta.thinking;
          }
          emit({ type: 'thinking_delta', text: delta.thinking });
        } else if (delta?.type === 'signature_delta' && typeof delta.signature === 'string') {
          const tb = activeThinking.get(index);
          if (tb && tb.type === 'thinking') {
            tb.signature += delta.signature;
          }
        } else if (delta?.type === 'input_json_delta' && delta.partial_json) {
          const entry = activeTools.get(index);
          if (entry) entry.inputJson += delta.partial_json;
        }
      } else if (type === 'content_block_stop') {
        const index = Number(ev.index ?? 0);
        const tb = activeThinking.get(index);
        if (tb) {
          activeThinking.delete(index);
          if (tb.type === 'thinking' && tb.signature) {
            emit({
              type: 'thinking_block',
              block: { type: 'thinking', thinking: tb.thinking, signature: tb.signature },
            });
          } else if (tb.type === 'redacted_thinking' && tb.data) {
            emit({
              type: 'thinking_block',
              block: { type: 'redacted_thinking', data: tb.data },
            });
          }
        }
        const entry = activeTools.get(index);
        if (entry) {
          activeTools.delete(index);
          let args: Record<string, unknown> = {};
          if (entry.inputJson.trim()) {
            let parsedArgs: unknown;
            try {
              parsedArgs = JSON.parse(entry.inputJson);
            } catch {
              hasToolParseError = true;
              emit({
                type: 'error',
                message: `工具调用「${entry.name}」参数 JSON 截断或解析失败（invalid JSON），已中止执行。`,
              });
              return;
            }
            if (typeof parsedArgs !== 'object' || parsedArgs === null || Array.isArray(parsedArgs)) {
              hasToolParseError = true;
              emit({
                type: 'error',
                message: `工具调用「${entry.name}」参数必须是 JSON 对象，已中止执行。`,
              });
              return;
            }
            args = parsedArgs as Record<string, unknown>;
          }
          finalizedTools.push({ id: entry.id, name: entry.name, args });
        }
      } else if (type === 'message_delta') {
        const delta = ev.delta as { stop_reason?: string } | undefined;
        if (delta?.stop_reason) finishReason = delta.stop_reason;
        const usage = ev.usage as { output_tokens?: number } | undefined;
        if (typeof usage?.output_tokens === 'number') {
          emit({ type: 'usage', outputTokens: usage.output_tokens });
        }
      } else if (type === 'message_stop') {
        seenMessageStop = true;
      } else if (type === 'error') {
        streamErrorSeen = true;
        const err = ev.error as { message?: string } | undefined;
        emit({ type: 'error', message: err?.message || 'Anthropic stream error' });
      }
    };

    while (true) {
      const { value, done } = await reader.read();
      if (done) break;
      buffer += decoder.decode(value, { stream: true });
      const lines = buffer.split(/\r?\n/);
      buffer = lines.pop() || '';
      for (const line of lines) {
        const trimmed = line.trim();
        if (trimmed.startsWith('data:')) {
          handleEvent(trimmed.slice(5).trim());
        }
      }
    }

    if (buffer.trim()) {
      const trimmed = buffer.trim();
      if (trimmed.startsWith('data:')) {
        handleEvent(trimmed.slice(5).trim());
      }
    }

    if (signal.aborted || streamErrorSeen) {
      return;
    }

    if (activeTools.size > 0) {
      emit({
        type: 'error',
        message: 'Anthropic 响应流在工具参数传输中途中断（incomplete tool_use），已中止执行。',
      });
      return;
    }

    if (!finishReason && !seenMessageStop) {
      emit({
        type: 'error',
        message: 'Anthropic 响应流异常中断（缺少 stop_reason 与 message_stop），已中止执行。',
      });
      return;
    }

    if (!hasToolParseError && finalizedTools.length > 0) {
      const normFinish = (finishReason || '').trim().toLowerCase();
      if (normFinish === 'max_tokens' || normFinish === 'refusal') {
        emit({
          type: 'error',
          message: `模型输出达到上限或被截断（stop_reason=${finishReason}），已中止工具执行。`,
        });
        emit({ type: 'done', finishReason });
        return;
      }
      for (const call of finalizedTools) {
        emit({ type: 'tool_call', call });
      }
    }

    emit({ type: 'done', finishReason });
  },
};
