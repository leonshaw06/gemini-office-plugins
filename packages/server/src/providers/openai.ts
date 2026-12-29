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

interface OpenAIMessage {
  role: 'system' | 'user' | 'assistant' | 'tool';
  content: string | Array<Record<string, unknown>> | null;
  tool_calls?: Array<{
    id: string;
    type: 'function';
    function: { name: string; arguments: string };
  }>;
  tool_call_id?: string;
}

function normalizeBaseUrl(baseUrl?: string): string {
  const raw = (baseUrl || 'https://api.openai.com/v1').replace(/\/+$/, '');
  return raw;
}

function toOpenAIMessages(systemPrompt: string, messages: WireMessage[]): OpenAIMessage[] {
  const out: OpenAIMessage[] = [];
  if (systemPrompt.trim()) {
    out.push({ role: 'system', content: systemPrompt });
  }

  for (const msg of messages) {
    if (msg.role === 'user') {
      if (msg.attachments && msg.attachments.length > 0) {
        const parts: Array<Record<string, unknown>> = [];
        for (const att of msg.attachments) {
          if (att.mimeType.startsWith('image/')) {
            parts.push({
              type: 'image_url',
              image_url: {
                url: `data:${att.mimeType};base64,${att.dataBase64}`,
              },
            });
          } else if (
            att.mimeType.startsWith('text/') ||
            att.mimeType === 'application/json' ||
            att.mimeType === 'text/csv'
          ) {
            const decoded = Buffer.from(att.dataBase64, 'base64').toString('utf8');
            parts.push({
              type: 'text',
              text: `[附件 ${att.name}]\n${decoded.slice(0, 60000)}`,
            });
          } else {
            parts.push({
              type: 'text',
              text: `[附件 ${att.name} (${att.mimeType}, ${att.sizeBytes} bytes) - 当前 OpenAI 兼容接口不直接支持此二进制格式，建议改用 Gemini 原生接口读取 PDF/扫描件]`,
            });
          }
        }
        if (msg.text) {
          parts.push({ type: 'text', text: msg.text });
        }
        out.push({ role: 'user', content: parts });
      } else {
        out.push({ role: 'user', content: msg.text || '' });
      }
      continue;
    }

    if (msg.role === 'assistant') {
      const m: OpenAIMessage = {
        role: 'assistant',
        content: msg.text || null,
      };
      if (msg.toolCalls && msg.toolCalls.length > 0) {
        m.tool_calls = msg.toolCalls.map((tc) => ({
          id: tc.id,
          type: 'function',
          function: {
            name: tc.name,
            arguments: JSON.stringify(tc.args ?? {}),
          },
        }));
      }
      out.push(m);
      continue;
    }

    if (msg.role === 'tool' && msg.toolResults) {
      const imageParts: Array<Record<string, unknown>> = [];
      for (const res of msg.toolResults) {
        out.push({
          role: 'tool',
          tool_call_id: res.callId,
          content: JSON.stringify(
            res.ok ? { ok: true, result: res.output ?? 'ok' } : { ok: false, error: res.error },
          ),
        });
        if (res.ok && res.images && res.images.length > 0) {
          for (const img of res.images) {
            if (!img.dataBase64 || !img.mimeType) continue;
            const label = img.label ? `：${img.label}` : '';
            imageParts.push({
              type: 'text',
              text: `[工具 ${res.name} 返回的图片预览${label}]`,
            });
            imageParts.push({
              type: 'image_url',
              image_url: {
                url: `data:${img.mimeType};base64,${img.dataBase64}`,
              },
            });
          }
        }
      }
      // OpenAI Chat Completions expects image_url blocks in a follow-up user turn after tool messages
      if (imageParts.length > 0) {
        out.push({ role: 'user', content: imageParts });
      }
    }
  }

  return out;
}

function toOpenAITools(tools: ToolDefinition[]) {
  return tools.map((t) => ({
    type: 'function' as const,
    function: {
      name: t.name,
      description: t.description,
      parameters: t.parameters,
    },
  }));
}

function buildHeaders(profile: ProviderProfile): Record<string, string> {
  const headers: Record<string, string> = {
    'Content-Type': 'application/json',
    ...profile.customHeaders,
  };
  if (profile.apiKey) {
    headers.Authorization = `Bearer ${profile.apiKey}`;
  }
  return headers;
}

export const openaiCompatibleProvider: LLMProviderAdapter = {
  async listModels(profile: ProviderProfile): Promise<ModelInfo[]> {
    const baseUrl = normalizeBaseUrl(profile.baseUrl);
    const res = await fetch(`${baseUrl}/models`, {
      method: 'GET',
      headers: buildHeaders(profile),
    });
    if (!res.ok) {
      const body = await res.text().catch(() => '');
      throw new Error(`拉取模型列表失败 (${res.status}): ${body.slice(0, 300)}`);
    }
    const json = (await res.json()) as { data?: Array<{ id: string; owned_by?: string }> };
    const list = Array.isArray(json.data) ? json.data : [];
    return list
      .map((item) => ({
        id: item.id,
        displayName: item.id,
        description: item.owned_by ? `Owned by ${item.owned_by}` : undefined,
        providerKind: 'openai-compatible' as const,
      }))
      .sort((a, b) => a.id.localeCompare(b.id));
  },

  async streamChat(
    profile: ProviderProfile,
    req: ChatStreamRequest,
    emit: (event: StreamEvent) => void,
    signal: AbortSignal,
  ): Promise<void> {
    const baseUrl = normalizeBaseUrl(profile.baseUrl);
    const model = req.model || profile.defaultModel;
    if (!model) {
      throw new Error('未指定模型 ID，请在右上角选择或输入模型名称。');
    }

    const payload: Record<string, unknown> = {
      model,
      stream: true,
      messages: toOpenAIMessages(req.systemPrompt, req.messages),
    };
    if (typeof req.temperature === 'number') {
      payload.temperature = req.temperature;
    }
    if (req.thinkingLevel) {
      const cap = getModelThinkingCapability('openai-compatible', model);
      if (cap.supported && cap.mode === 'openai-effort') {
        const normalized = normalizeThinkingLevelForModel(
          'openai-compatible',
          model,
          req.thinkingLevel,
        );
        if (normalized !== 'off') {
          payload.reasoning_effort = normalized;
        }
      }
    }
    if (req.tools.length > 0) {
      payload.tools = toOpenAITools(req.tools);
      payload.tool_choice = 'auto';
    }

    const res = await fetch(`${baseUrl}/chat/completions`, {
      method: 'POST',
      headers: buildHeaders(profile),
      body: JSON.stringify(payload),
      signal,
    });

    if (!res.ok || !res.body) {
      const errText = await res.text().catch(() => '');
      throw new Error(`OpenAI 兼容接口请求失败 (${res.status}): ${errText.slice(0, 500)}`);
    }

    const reader = res.body.getReader();
    const decoder = new TextDecoder('utf-8');
    let buffer = '';
    let finishReason: string | undefined;
    let seenDoneMarker = false;
    let streamErrorMessage: string | null = null;

    const toolBuilders = new Map<number, { id: string; name: string; argsText: string }>();

    const processLine = (line: string) => {
      const trimmed = line.trim();
      if (!trimmed || !trimmed.startsWith('data:')) return;
      const dataStr = trimmed.slice(5).trim();
      if (dataStr === '[DONE]') {
        seenDoneMarker = true;
        return;
      }

      let parsed: Record<string, unknown>;
      try {
        parsed = JSON.parse(dataStr) as Record<string, unknown>;
      } catch {
        return;
      }

      const apiError = parsed.error as { message?: string } | string | undefined;
      if (apiError) {
        const msg =
          typeof apiError === 'string'
            ? apiError
            : apiError.message || 'OpenAI compatible stream error';
        streamErrorMessage = msg;
        emit({ type: 'error', message: msg });
        return;
      }

      const usage = parsed.usage as { prompt_tokens?: number; completion_tokens?: number } | undefined;
      if (usage) {
        emit({
          type: 'usage',
          inputTokens: usage.prompt_tokens,
          outputTokens: usage.completion_tokens,
        });
      }

      const choices = parsed.choices as Array<{
        finish_reason?: string | null;
        delta?: {
          content?: string | null;
          reasoning_content?: string | null;
          reasoning?: string | null;
          tool_calls?: Array<{
            index?: number;
            id?: string;
            function?: { name?: string; arguments?: string };
          }>;
        };
      }>;
      const choice = choices?.[0];
      if (!choice) return;
      if (choice.finish_reason) {
        finishReason = choice.finish_reason;
      }

      const delta = choice.delta;
      if (!delta) return;

      const reasoning = delta.reasoning_content || delta.reasoning;
      if (reasoning) {
        emit({ type: 'thinking_delta', text: reasoning });
      }
      if (delta.content) {
        emit({ type: 'text_delta', text: delta.content });
      }

      if (Array.isArray(delta.tool_calls)) {
        for (const tc of delta.tool_calls) {
          const idx = tc.index ?? 0;
          const existing = toolBuilders.get(idx) || {
            id: tc.id || `call_${crypto.randomUUID().slice(0, 12)}`,
            name: '',
            argsText: '',
          };
          if (tc.id) existing.id = tc.id;
          if (tc.function?.name) existing.name += tc.function.name;
          if (tc.function?.arguments) existing.argsText += tc.function.arguments;
          toolBuilders.set(idx, existing);
        }
      }
    };

    while (true) {
      const { value, done } = await reader.read();
      if (done) break;
      buffer += decoder.decode(value, { stream: true });
      const lines = buffer.split(/\r?\n/);
      buffer = lines.pop() || '';
      for (const line of lines) {
        processLine(line);
      }
    }

    if (buffer.trim()) {
      processLine(buffer);
    }

    if (signal.aborted || streamErrorMessage) {
      return;
    }

    if (!finishReason && !seenDoneMarker) {
      emit({
        type: 'error',
        message: 'OpenAI 兼容接口响应流异常中断（未收到 finish_reason 或 [DONE]），已中止执行。',
      });
      return;
    }

    // Validate and emit finalized tool calls in index order
    const orderedIndices = Array.from(toolBuilders.keys()).sort((a, b) => a - b);
    if (orderedIndices.length > 0) {
      const normFinish = (finishReason || '').trim().toLowerCase();
      if (normFinish === 'length' || normFinish === 'content_filter') {
        emit({
          type: 'error',
          message: `模型输出达到上限或被截断（finish_reason=${finishReason}），工具参数可能不完整，已中止执行。`,
        });
        emit({ type: 'done', finishReason });
        return;
      }

      const validatedCalls: Array<{ id: string; name: string; args: Record<string, unknown> }> = [];
      for (const idx of orderedIndices) {
        const builder = toolBuilders.get(idx);
        if (!builder || !builder.name) {
          emit({
            type: 'error',
            message: '模型返回了缺少工具名称的残缺工具调用（incomplete tool_call），已中止执行。',
          });
          emit({ type: 'done', finishReason });
          return;
        }
        let args: Record<string, unknown> = {};
        if (builder.argsText.trim()) {
          let parsedArgs: unknown;
          try {
            parsedArgs = JSON.parse(builder.argsText);
          } catch {
            emit({
              type: 'error',
              message: `工具调用「${builder.name}」参数 JSON 截断或解析失败（invalid JSON），已中止执行。`,
            });
            emit({ type: 'done', finishReason });
            return;
          }
          if (typeof parsedArgs !== 'object' || parsedArgs === null || Array.isArray(parsedArgs)) {
            emit({
              type: 'error',
              message: `工具调用「${builder.name}」参数必须是 JSON 对象（invalid JSON object），已中止执行。`,
            });
            emit({ type: 'done', finishReason });
            return;
          }
          args = parsedArgs as Record<string, unknown>;
        }
        validatedCalls.push({
          id: builder.id,
          name: builder.name,
          args,
        });
      }

      for (const call of validatedCalls) {
        emit({ type: 'tool_call', call });
      }
    }

    emit({ type: 'done', finishReason });
  },
};
