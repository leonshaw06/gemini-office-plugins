import crypto from 'node:crypto';
import {
  Background,
  GoogleGenAI,
  ThinkingLevel as GeminiThinkingLevel,
  type Content,
  type FunctionDeclaration,
  type GenerateContentConfig,
  type Part,
} from '@google/genai';
import {
  getModelThinkingCapability,
  normalizeThinkingLevelForModel,
  type ChatStreamRequest,
  type GeneratedImageItem,
  type GroundingSource,
  type ModelInfo,
  type ProviderProfile,
  type StreamEvent,
  type ThinkingLevel,
  type ToolDefinition,
  type WireMessage,
} from '@gemini-office/shared';
import type { LLMProviderAdapter } from './types.js';

function createClient(profile: ProviderProfile): GoogleGenAI {
  if (!profile.apiKey) {
    throw new Error(`Provider「${profile.name}」尚未配置 API Key，请在插件右上角设置中填写。`);
  }
  const httpOptions: { baseUrl?: string; headers?: Record<string, string> } = {};
  if (profile.baseUrl) {
    httpOptions.baseUrl = profile.baseUrl.replace(/\/+$/, '');
  }
  if (profile.customHeaders && Object.keys(profile.customHeaders).length > 0) {
    httpOptions.headers = profile.customHeaders;
  }
  return new GoogleGenAI({
    apiKey: profile.apiKey,
    httpOptions: Object.keys(httpOptions).length > 0 ? httpOptions : undefined,
  });
}

function mapThinkingLevel(level?: ThinkingLevel): GeminiThinkingLevel | undefined {
  switch (level) {
    case 'minimal':
      return GeminiThinkingLevel.MINIMAL;
    case 'low':
      return GeminiThinkingLevel.LOW;
    case 'medium':
      return GeminiThinkingLevel.MEDIUM;
    case 'high':
      return GeminiThinkingLevel.HIGH;
    case 'xhigh':
      return GeminiThinkingLevel.XHIGH;
    default:
      return undefined;
  }
}

function mapThinkingBudget(level: ThinkingLevel): number {
  switch (level) {
    case 'off':
      return 0;
    case 'minimal':
      return 1024;
    case 'low':
      return 2048;
    case 'medium':
      return 8192;
    case 'high':
      return 16384;
    case 'xhigh':
      return 24576;
  }
}

function toGeminiContents(messages: WireMessage[]): Content[] {
  const contents: Content[] = [];

  for (const msg of messages) {
    if (msg.role === 'user') {
      const parts: Part[] = [];
      if (msg.attachments && msg.attachments.length > 0) {
        for (const att of msg.attachments) {
          parts.push({
            inlineData: {
              mimeType: att.mimeType,
              data: att.dataBase64,
            },
          });
        }
      }
      if (msg.text) {
        parts.push({ text: msg.text });
      }
      if (parts.length > 0) {
        contents.push({ role: 'user', parts });
      }
      continue;
    }

    if (msg.role === 'assistant') {
      const parts: Part[] = [];
      if (msg.text) {
        parts.push({ text: msg.text });
      }
      if (msg.toolCalls && msg.toolCalls.length > 0) {
        for (const tc of msg.toolCalls) {
          const part: Part = {
            functionCall: {
              id: tc.id,
              name: tc.name,
              args: tc.args,
            },
          };
          if (tc.thoughtSignature) {
            part.thoughtSignature = tc.thoughtSignature;
          }
          parts.push(part);
        }
      }
      if (parts.length > 0) {
        contents.push({ role: 'model', parts });
      }
      continue;
    }

    if (msg.role === 'tool' && msg.toolResults && msg.toolResults.length > 0) {
      const parts: Part[] = msg.toolResults.map((res) => ({
        functionResponse: {
          id: res.callId,
          name: res.name,
          response: res.ok
            ? { ok: true, result: res.output ?? 'ok' }
            : { ok: false, error: res.error || 'Tool execution failed' },
        },
      }));
      // Append visual tool outputs as sibling inlineData parts for broad Gemini model/relay compatibility
      for (const res of msg.toolResults) {
        if (!res.ok || !res.images || res.images.length === 0) continue;
        for (const img of res.images) {
          if (!img.dataBase64 || !img.mimeType) continue;
          const label = img.label ? `：${img.label}` : '';
          parts.push({ text: `[工具 ${res.name} 返回的图片预览${label}]` });
          parts.push({
            inlineData: {
              mimeType: img.mimeType,
              data: img.dataBase64,
            },
          });
        }
      }
      contents.push({ role: 'user', parts });
    }
  }

  return contents;
}

function toFunctionDeclarations(tools: ToolDefinition[]): FunctionDeclaration[] {
  return tools.map((t) => ({
    name: t.name,
    description: t.description,
    parametersJsonSchema: t.parameters,
  }));
}

function extractGroundingSources(chunk: unknown): GroundingSource[] {
  const candidate = (chunk as { candidates?: Array<{ groundingMetadata?: { groundingChunks?: Array<{ web?: { title?: string; uri?: string } }> } }> })
    ?.candidates?.[0];
  const chunks = candidate?.groundingMetadata?.groundingChunks;
  if (!Array.isArray(chunks)) return [];
  const sources: GroundingSource[] = [];
  for (const item of chunks) {
    if (item.web?.uri) {
      sources.push({
        title: item.web.title || item.web.uri,
        uri: item.web.uri,
      });
    }
  }
  return sources;
}

export async function runGeminiWebSearch(
  profile: ProviderProfile,
  query: string,
  model?: string,
): Promise<{ answer: string; sources: GroundingSource[] }> {
  const ai = createClient(profile);
  const targetModel = model || profile.defaultModel || 'gemini-3.5-flash-lite';
  const response = await ai.models.generateContent({
    model: targetModel,
    contents: query,
    config: {
      tools: [{ googleSearch: {} }],
      systemInstruction:
        '请通过联网搜索给出准确、简洁、带事实依据的中文回答，突出关键数据与最新进展。',
    },
  });

  const sources = extractGroundingSources(response);
  return {
    answer: response.text || '未检索到有效信息。',
    sources,
  };
}

function estimateBase64Bytes(dataBase64: string): number {
  const trimmed = dataBase64.replace(/\s+/g, '');
  const padding = trimmed.endsWith('==') ? 2 : trimmed.endsWith('=') ? 1 : 0;
  return Math.max(0, Math.floor((trimmed.length * 3) / 4) - padding);
}

function toGeneratedImageItem(
  inlineData: { mimeType?: string; data?: string },
  prompt?: string,
): GeneratedImageItem | null {
  const mimeType = inlineData.mimeType || '';
  const dataBase64 = inlineData.data || '';
  if (!mimeType.startsWith('image/') || !dataBase64) return null;
  return {
    id: `img_${crypto.randomUUID().slice(0, 10)}`,
    mimeType,
    dataBase64,
    prompt,
    sizeBytes: estimateBase64Bytes(dataBase64),
  };
}

export interface GenerateGeminiImageOptions {
  prompt: string;
  model?: string;
  aspectRatio?: string;
  background?: 'transparent' | 'opaque';
}

export async function generateGeminiImage(
  profile: ProviderProfile,
  options: GenerateGeminiImageOptions,
): Promise<{ model: string; image: GeneratedImageItem }> {
  const ai = createClient(profile);
  const candidateModel =
    options.model && /banana|image/i.test(options.model)
      ? options.model
      : profile.defaultModel && /banana|image/i.test(profile.defaultModel)
        ? profile.defaultModel
        : 'gemini-nano-banana-3';

  const runGenerate = async (includeBackground: boolean, includeImageConfig: boolean) => {
    const config: GenerateContentConfig = {
      responseModalities: ['IMAGE'],
    };
    if (includeImageConfig) {
      const imageConfig: NonNullable<GenerateContentConfig['imageConfig']> = {};
      if (options.aspectRatio?.trim()) {
        imageConfig.aspectRatio = options.aspectRatio.trim();
      }
      if (includeBackground && options.background === 'transparent') {
        imageConfig.background = Background.TRANSPARENT;
      } else if (includeBackground && options.background === 'opaque') {
        imageConfig.background = Background.OPAQUE;
      }
      if (Object.keys(imageConfig).length > 0) {
        config.imageConfig = imageConfig;
      }
    }
    return ai.models.generateContent({
      model: candidateModel,
      contents: options.prompt,
      config,
    });
  };

  let response;
  try {
    response = await runGenerate(true, true);
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    if (options.background && /background|invalid_argument|unsupported/i.test(msg)) {
      try {
        response = await runGenerate(false, true);
      } catch (err2) {
        const msg2 = err2 instanceof Error ? err2.message : String(err2);
        if (/image_?config|aspect_?ratio|invalid_argument|unsupported/i.test(msg2)) {
          response = await runGenerate(false, false);
        } else {
          throw err2;
        }
      }
    } else if (/image_?config|aspect_?ratio|invalid_argument|unsupported/i.test(msg)) {
      response = await runGenerate(false, false);
    } else {
      throw err;
    }
  }

  const parts = response.candidates?.[0]?.content?.parts || [];
  let fallbackImage: GeneratedImageItem | null = null;
  for (const part of parts) {
    if (!part.inlineData) continue;
    const item = toGeneratedImageItem(part.inlineData, options.prompt);
    if (!item) continue;
    if (!part.thought) {
      return { model: candidateModel, image: item };
    }
    fallbackImage = item;
  }

  if (fallbackImage) {
    return { model: candidateModel, image: fallbackImage };
  }
  const textHint = response.text?.trim();
  throw new Error(
    textHint
      ? `模型「${candidateModel}」未返回图片数据：${textHint.slice(0, 200)}`
      : `模型「${candidateModel}」未返回图片数据。`,
  );
}

export const geminiProvider: LLMProviderAdapter = {
  async listModels(profile: ProviderProfile): Promise<ModelInfo[]> {
    const ai = createClient(profile);
    const pager = await ai.models.list();
    const models: ModelInfo[] = [];

    for await (const m of pager) {
      const actions = m.supportedActions || [];
      if (actions.length > 0 && !actions.includes('generateContent')) {
        continue;
      }
      const rawName = m.name || '';
      const id = rawName.startsWith('models/') ? rawName.slice('models/'.length) : rawName;
      if (!id || id.includes('embedding') || id.includes('aqa') || id.includes('imagen')) {
        continue;
      }
      models.push({
        id,
        displayName: m.displayName || id,
        description: m.description,
        providerKind: 'gemini',
      });
    }

    // Prioritize newer Gemini models near the top
    models.sort((a, b) => b.id.localeCompare(a.id));
    return models;
  },

  async streamChat(
    profile: ProviderProfile,
    req: ChatStreamRequest,
    emit: (event: StreamEvent) => void,
    signal: AbortSignal,
  ): Promise<void> {
    const ai = createClient(profile);
    const model = req.model || profile.defaultModel || 'gemini-3.5-flash-lite';
    const contents = toGeminiContents(req.messages);

    const buildConfig = (includeThinking: boolean): GenerateContentConfig => {
      const config: GenerateContentConfig = {
        systemInstruction: req.systemPrompt,
        abortSignal: signal,
      };
      if (typeof req.temperature === 'number') {
        config.temperature = req.temperature;
      }
      if (req.tools.length > 0) {
        config.tools = [{ functionDeclarations: toFunctionDeclarations(req.tools) }];
      } else if (req.enableWebSearch) {
        config.tools = [{ googleSearch: {} }];
      }

      if (includeThinking && req.thinkingLevel) {
        const cap = getModelThinkingCapability('gemini', model);
        if (cap.supported) {
          const normalized = normalizeThinkingLevelForModel('gemini', model, req.thinkingLevel);
          if (cap.mode === 'gemini-budget') {
            const budget = mapThinkingBudget(normalized);
            config.thinkingConfig = {
              includeThoughts: budget > 0,
              thinkingBudget: budget,
            };
          } else if (cap.mode === 'gemini-level' && normalized !== 'off') {
            const mapped = mapThinkingLevel(normalized);
            if (mapped) {
              config.thinkingConfig = {
                includeThoughts: true,
                thinkingLevel: mapped,
              };
            }
          }
        }
      }
      return config;
    };

    let emittedAnyChunk = false;
    const runStream = async (includeThinking: boolean) => {
      const stream = await ai.models.generateContentStream({
        model,
        contents,
        config: buildConfig(includeThinking),
      });

      const seenSources = new Map<string, GroundingSource>();
      let finishReason: string | undefined;

      for await (const chunk of stream) {
        if (signal.aborted) return;

        const candidate = chunk.candidates?.[0];
        if (candidate?.finishReason) {
          finishReason = String(candidate.finishReason);
        }

        const parts = candidate?.content?.parts || [];
        for (const part of parts) {
          if (part.thought && part.text) {
            emittedAnyChunk = true;
            emit({ type: 'thinking_delta', text: part.text });
          } else if (part.text) {
            emittedAnyChunk = true;
            emit({ type: 'text_delta', text: part.text });
          }

          if (!part.thought && part.inlineData) {
            const image = toGeneratedImageItem(part.inlineData);
            if (image) {
              emittedAnyChunk = true;
              emit({ type: 'image', image });
            }
          }

          if (part.functionCall?.name) {
            const rawArgs = part.functionCall.args;
            if (
              rawArgs !== undefined &&
              (typeof rawArgs !== 'object' || rawArgs === null || Array.isArray(rawArgs))
            ) {
              emittedAnyChunk = true;
              emit({
                type: 'error',
                message: `工具调用「${part.functionCall.name}」参数格式无效（非 JSON 对象），已中止执行。`,
              });
              return;
            }
            emittedAnyChunk = true;
            emit({
              type: 'tool_call',
              call: {
                id: part.functionCall.id || `call_${crypto.randomUUID().slice(0, 12)}`,
                name: part.functionCall.name,
                args: (rawArgs as Record<string, unknown>) || {},
                thoughtSignature: part.thoughtSignature,
              },
            });
          }
        }

        for (const src of extractGroundingSources(chunk)) {
          seenSources.set(src.uri, src);
        }

        if (chunk.usageMetadata) {
          emit({
            type: 'usage',
            inputTokens: chunk.usageMetadata.promptTokenCount,
            outputTokens: chunk.usageMetadata.candidatesTokenCount,
          });
        }
      }

      if (signal.aborted) return;

      if (seenSources.size > 0) {
        emit({ type: 'grounding', sources: Array.from(seenSources.values()) });
      }
      if (!finishReason) {
        emit({
          type: 'error',
          message: 'Gemini 响应流异常中断（未收到 finishReason 结束标记），已保留已生成内容并中止本次续调。',
        });
        return;
      }
      emit({ type: 'done', finishReason });
    };

    try {
      await runStream(true);
    } catch (err) {
      if (signal.aborted) return;
      const msg = err instanceof Error ? err.message : String(err);
      // Graceful fallback when a specific Gemini model or proxy rejects thinkingConfig BEFORE streaming started
      if (
        !emittedAnyChunk &&
        req.thinkingLevel &&
        req.thinkingLevel !== 'off' &&
        /thinking|budget|level|unsupported|invalid_argument/i.test(msg)
      ) {
        await runStream(false);
        return;
      }
      throw err;
    }
  },
};
