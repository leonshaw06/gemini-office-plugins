import {
  formatBrandRulesForHost,
  getCitationInstructionForHost,
  type BrandRuleItem,
  type GeneratedImageItem,
  type GroundingSource,
  type PendingQuoteItem,
  type PermissionMode,
  type ThinkingLevel,
  type ToolCallRequest,
  type ToolCallResult,
  type ToolDefinition,
  type ToolStatus,
  type UIMessage,
  type UIMessageToolRecord,
  type WireMessage,
  type WorkspaceArtifact,
} from '@gemini-office/shared';
import { callMcpToolApi, fetchMcpToolsApi, streamChatTurn } from './api';
import { executeCommonTool, getCommonTools, isCommonTool } from './commonTools';
import type { HostAdapter, ToolExecutionContext } from './hostAdapter';

export type { ToolStatus, UIMessage, UIMessageToolRecord };

export type ApprovalDecision = 'approve' | 'approve_all' | 'reject';

export interface AgentRunOptions {
  adapter: HostAdapter;
  providerId: string;
  model: string;
  permissionMode: PermissionMode;
  thinkingLevel: ThinkingLevel;
  enableWebSearch: boolean;
  enablePythonSandbox?: boolean;
  hasMcpServers?: boolean;
  customSystemPrompt?: string;
  brandMemory?: string;
  brandRulesEnabled?: boolean;
  brandRules?: BrandRuleItem[];
  workspaceArtifacts: WorkspaceArtifact[];
  history: UIMessage[];
  signal: AbortSignal;
  onAssistantUpdate: (updater: (prev: UIMessage) => UIMessage) => void;
  requestApproval: (record: UIMessageToolRecord) => Promise<ApprovalDecision>;
  onWorkspaceChanged?: () => void;
  onMutationApplied?: () => void;
}

const MAX_AGENT_TURNS = 14;

function buildSystemPrompt(opts: {
  adapter: HostAdapter;
  permissionMode: PermissionMode;
  contextPrompt: string;
  workspaceArtifacts: WorkspaceArtifact[];
  brandMemory?: string;
  brandRulesEnabled?: boolean;
  brandRules?: BrandRuleItem[];
  customSystemPrompt?: string;
}): string {
  const modeNote =
    opts.permissionMode === 'ask'
      ? '当前处于【只读问答模式 Ask】：你只有读取工具，绝对不要假装已修改文档；如需修改，请清晰列出建议方案。'
      : opts.permissionMode === 'review'
        ? '当前处于【确认修改模式 Review】：读取类工具会自动执行，写入类工具会弹出预览等待用户批准。请尽量合并合理批次，避免碎片化调用。'
        : '当前处于【自动代理模式 Auto】：你可以连续调用读写工具并自行校验结果，但仍应克制、精准、保格式，绝不破坏用户原有排版或公式依赖。';

  const wsSummary =
    opts.workspaceArtifacts.length > 0
      ? `\n## 跨应用共享工作区（当前可用素材）\n${opts.workspaceArtifacts
          .slice(0, 10)
          .map((a) => `- [${a.id}] 「${a.title}」(来自 ${a.sourceHost} / ${a.kind})`)
          .join('\n')}\n当用户提及 @素材名 或需要跨应用引用数据时，请调用 workspace_read_artifact 读取完整内容。`
      : '';

  const citationRule = getCitationInstructionForHost(opts.adapter.host);
  const brandRulesText = formatBrandRulesForHost(
    {
      brandRulesEnabled: opts.brandRulesEnabled,
      brandRules: opts.brandRules,
      brandMemory: opts.brandMemory,
    },
    opts.adapter.host,
  );

  const hostIntro =
    opts.adapter.host === 'pdf'
      ? `你是贴靠在 ${opts.adapter.displayName} 侧边栏中的专业 AI 文档代理（Gemini Office）。`
      : `你是嵌入在 Microsoft ${opts.adapter.displayName} 侧边栏中的专业 AI 办公代理（Gemini Office）。`;

  return [
    hostIntro,
    '## 核心行为准则',
    '1. **先探查后操作**：修改文档前必须先通过读类工具核实当前结构、选区、样式或公式，严禁盲猜位置或凭空编造数据。',
    '2. **精准克制、保格式**：优先做最小必要修改，尊重原有标题样式、编号体系、单元格公式依赖或 PPT 母版主题。',
    '3. **闭环校验**：写入后仔细检查工具返回的校验结果（如 Excel 公式错误扫描、Word 修订结果），如有报错应主动修正后再向用户汇报。',
    '4. **精炼透明**：回答使用清晰中文，重点突出，不输出冗余套话。',
    modeNote,
    citationRule ? `\n## 可点击引用格式规范\n${citationRule}` : '',
    `\n## 当前宿主专有指引\n${opts.adapter.getSystemPromptAddon()}`,
    `\n## 当前打开文档的实时快照\n${opts.contextPrompt}`,
    wsSummary,
    brandRulesText ? `\n## 品牌与文档规范（请严格遵守）\n${brandRulesText}` : '',
    opts.customSystemPrompt?.trim()
      ? `\n## 回答风格\n${opts.customSystemPrompt.trim()}`
      : '',
  ]
    .filter(Boolean)
    .join('\n');
}

const MAX_QUOTE_WIRE_CHARS = 12000;
const MAX_COMMENT_QUOTE_CHARS = 3000;

function formatBlockquote(raw: string, maxChars: number): string {
  const trimmed = raw.trim();
  if (!trimmed) return '';
  const body =
    trimmed.length > maxChars
      ? `${trimmed.slice(0, maxChars)}\n...(已截断，原文共 ${trimmed.length} 字)`
      : trimmed;
  return body
    .split('\n')
    .map((line) => `> ${line}`)
    .join('\n');
}

function formatQuoteLocationForWire(q: PendingQuoteItem): string {
  const label = (q.label || '').trim();
  const source = (q.source || '').trim();
  const hasStructuredSource =
    source &&
    (source.startsWith('word:p:') ||
      source.startsWith('word:inline:') ||
      source.startsWith('word:shape:') ||
      source.startsWith('excel:visual:') ||
      source.startsWith('ppt:slide:') ||
      source.startsWith('pdf:page:')) &&
    !label.includes(source);
  if (label && hasStructuredSource) {
    return `${label} | 定位: ${source}`;
  }
  return label || source || '当前选区';
}

function formatUserMessageForWire(msg: UIMessage): string {
  const sections: string[] = [];

  if (msg.comments && msg.comments.length > 0) {
    const itemsText = msg.comments
      .map((c, idx) => {
        const lines: string[] = [`### 评论 #${idx + 1}（${c.label || c.source}）`];
        const excerpt = formatBlockquote(c.quotedText, MAX_COMMENT_QUOTE_CHARS);
        if (excerpt) {
          lines.push('原文引用：', excerpt);
        }
        lines.push('评论意见：', c.comment.trim());
        return lines.join('\n');
      })
      .join('\n\n');
    sections.push(
      `[用户汇总提交了 ${msg.comments.length} 条文档评论，请逐条结合对应原文定位并回应/修改]\n\n${itemsText}`,
    );
  }

  const inlineQuoteIds = new Set<string>();
  const inlineQuoteOrder: PendingQuoteItem[] = [];
  let inlinePromptText = '';

  if (msg.segments && msg.segments.length > 0 && msg.quotes && msg.quotes.length > 0) {
    const quoteById = new Map(msg.quotes.map((q) => [q.id, q]));
    const indexById = new Map<string, number>();
    const parts: string[] = [];
    for (const seg of msg.segments) {
      if (seg.type === 'text') {
        parts.push(seg.text);
      } else {
        const q = quoteById.get(seg.quoteId);
        if (!q) continue;
        let idx = indexById.get(q.id);
        if (idx === undefined) {
          inlineQuoteOrder.push(q);
          idx = inlineQuoteOrder.length;
          indexById.set(q.id, idx);
          inlineQuoteIds.add(q.id);
        }
        parts.push(`[引用 #${idx}]`);
      }
    }
    if (inlineQuoteIds.size > 0) {
      inlinePromptText = parts.join('').trim();
    }
  }

  const remainingQuotes = (msg.quotes || []).filter((q) => !inlineQuoteIds.has(q.id));

  if (remainingQuotes.length === 1) {
    const q = remainingQuotes[0]!;
    const quotedLines = formatBlockquote(q.text, MAX_QUOTE_WIRE_CHARS);
    if (quotedLines) {
      const header =
        q.source === 'chat:quote'
          ? '[用户引用的对话内容]'
          : `[用户引用的文档选区：${formatQuoteLocationForWire(q)}]`;
      sections.push(`${header}\n${quotedLines}`);
    }
  } else if (remainingQuotes.length > 1) {
    const perQuoteLimit = Math.max(
      2000,
      Math.floor(MAX_QUOTE_WIRE_CHARS / remainingQuotes.length),
    );
    const itemsText = remainingQuotes
      .map((q, idx) => {
        const quotedLines = formatBlockquote(q.text, perQuoteLimit);
        if (!quotedLines) return '';
        const heading =
          q.source === 'chat:quote'
            ? `### 引用 #${idx + 1}（对话引用）`
            : `### 引用 #${idx + 1}（${formatQuoteLocationForWire(q)}）`;
        return `${heading}\n${quotedLines}`;
      })
      .filter(Boolean)
      .join('\n\n');
    if (itemsText) {
      sections.push(
        `[用户引用了 ${remainingQuotes.length} 处内容，请结合各自来源与原文回应]\n\n${itemsText}`,
      );
    }
  }

  const userText = inlinePromptText || msg.text.trim();
  if (userText) {
    if (msg.comments && msg.comments.length > 0) {
      sections.push(`补充总指令：\n${userText}`);
    } else {
      sections.push(userText);
    }
  } else if (msg.comments && msg.comments.length > 0) {
    sections.push('请逐条结合上述文档评论与对应原文进行回应或按要求修改文档。');
  }

  if (inlineQuoteOrder.length > 0) {
    const perQuoteLimit = Math.max(
      2000,
      Math.floor(MAX_QUOTE_WIRE_CHARS / inlineQuoteOrder.length),
    );
    const refBlocks = inlineQuoteOrder
      .map((q, idx) => {
        const quotedLines = formatBlockquote(q.text, perQuoteLimit);
        if (!quotedLines) return '';
        const heading =
          q.source === 'chat:quote'
            ? `### 引用 #${idx + 1}（对话引用）`
            : `### 引用 #${idx + 1}（${formatQuoteLocationForWire(q)}）`;
        return `${heading}\n${quotedLines}`;
      })
      .filter(Boolean)
      .join('\n\n');
    if (refBlocks) {
      sections.push(`[以下为正文中内联引用的原文内容]\n\n${refBlocks}`);
    }
  }

  return sections.join('\n\n');
}

function buildInitialWireMessages(history: UIMessage[]): WireMessage[] {
  const wire: WireMessage[] = [];
  for (const msg of history) {
    if (msg.role === 'user') {
      wire.push({
        role: 'user',
        text: formatUserMessageForWire(msg),
        attachments: msg.attachments,
      });
    } else if (msg.role === 'assistant') {
      // Keep prior conversation text concise for token efficiency; expose image IDs without base64 blobs
      const parts: string[] = [];
      if (msg.text.trim()) {
        parts.push(msg.text);
      }
      if (msg.generatedImages && msg.generatedImages.length > 0) {
        const refs = msg.generatedImages
          .map((img) => `id=${img.id} (${img.mimeType})`)
          .join(', ');
        parts.push(`[本轮已生成图片: ${refs}，如需插入到幻灯片可调用 ppt_insert_image]`);
      }
      if (parts.length > 0) {
        wire.push({ role: 'assistant', text: parts.join('\n') });
      }
    }
  }
  return wire;
}

export async function runAgentConversationTurn(opts: AgentRunOptions): Promise<void> {
  const snapshot = await opts.adapter.getContextSnapshot();
  const systemPrompt = buildSystemPrompt({
    adapter: opts.adapter,
    permissionMode: opts.permissionMode,
    contextPrompt: snapshot.promptContext,
    workspaceArtifacts: opts.workspaceArtifacts,
    brandMemory: opts.brandMemory,
    brandRulesEnabled: opts.brandRulesEnabled,
    brandRules: opts.brandRules,
    customSystemPrompt: opts.customSystemPrompt,
  });

  const allHostTools = opts.adapter.getTools();
  const allCommonTools = getCommonTools(opts.enableWebSearch, Boolean(opts.enablePythonSandbox));
  let mcpToolDefs: ToolDefinition[] = [];
  if (opts.hasMcpServers) {
    try {
      const mcpRes = await fetchMcpToolsApi({
        timeoutMs: 10_000,
        signal: opts.signal,
      });
      mcpToolDefs = (mcpRes.tools || []).map((t) => ({
        name: t.qualifiedName,
        description: t.description,
        category: 'write' as const,
        host: 'common' as const,
        parameters: t.inputSchema,
      }));
    } catch {
      // Keep running even if an external MCP server is slow/unreachable
    }
    if (opts.signal.aborted) return;
  }
  const combinedTools: ToolDefinition[] = [...allHostTools, ...allCommonTools, ...mcpToolDefs];
  const toolMap = new Map<string, ToolDefinition>(combinedTools.map((t) => [t.name, t]));

  const exposedTools =
    opts.permissionMode === 'ask'
      ? combinedTools.filter((t) => t.category === 'read')
      : combinedTools;

  const wireMessages = buildInitialWireMessages(opts.history);
  let approveAllRemaining = opts.permissionMode === 'auto';

  // Track generated and attached images across the conversation without re-sending base64 blobs
  const imageRegistry = new Map<string, GeneratedImageItem>();
  const orderedImageIds: string[] = [];
  const insertedImageIds = new Set<string>();
  const registerImage = (img: GeneratedImageItem) => {
    if (!imageRegistry.has(img.id)) {
      orderedImageIds.push(img.id);
    }
    imageRegistry.set(img.id, img);
  };
  for (const msg of opts.history) {
    if (msg.role === 'assistant' && msg.generatedImages) {
      for (const img of msg.generatedImages) {
        registerImage(img);
      }
    } else if (msg.role === 'user' && msg.attachments) {
      for (const att of msg.attachments) {
        if (att.mimeType.startsWith('image/')) {
          registerImage({
            id: att.id,
            mimeType: att.mimeType,
            dataBase64: att.dataBase64,
            sizeBytes: att.sizeBytes,
          });
        }
      }
    }
  }

  for (let turn = 0; turn < MAX_AGENT_TURNS; turn++) {
    if (opts.signal.aborted) return;

    let turnText = '';
    let turnThinking = '';
    const turnToolCalls: ToolCallRequest[] = [];
    const turnImageIds: string[] = [];
    let streamError: string | null = null;

    await streamChatTurn(
      {
        providerId: opts.providerId,
        model: opts.model,
        host: opts.adapter.host,
        systemPrompt,
        messages: wireMessages,
        tools: exposedTools,
        thinkingLevel: opts.thinkingLevel,
        enableWebSearch: opts.enableWebSearch,
      },
      (ev) => {
        if (ev.type === 'thinking_delta') {
          turnThinking += ev.text;
          opts.onAssistantUpdate((prev) => ({
            ...prev,
            thinking: (prev.thinking || '') + ev.text,
          }));
        } else if (ev.type === 'text_delta') {
          turnText += ev.text;
          opts.onAssistantUpdate((prev) => ({
            ...prev,
            text: prev.text + ev.text,
          }));
        } else if (ev.type === 'image') {
          registerImage(ev.image);
          turnImageIds.push(ev.image.id);
          opts.onAssistantUpdate((prev) => ({
            ...prev,
            generatedImages: [...(prev.generatedImages || []), ev.image],
          }));
        } else if (ev.type === 'tool_call') {
          turnToolCalls.push(ev.call);
        } else if (ev.type === 'grounding') {
          opts.onAssistantUpdate((prev) => {
            const existing = new Map((prev.groundingSources || []).map((s) => [s.uri, s]));
            for (const s of ev.sources) existing.set(s.uri, s);
            return { ...prev, groundingSources: Array.from(existing.values()) };
          });
        } else if (ev.type === 'usage') {
          opts.onAssistantUpdate((prev) => ({
            ...prev,
            usage: {
              inputTokens: ev.inputTokens ?? prev.usage?.inputTokens,
              outputTokens: ev.outputTokens ?? prev.usage?.outputTokens,
            },
          }));
        } else if (ev.type === 'error') {
          streamError = ev.message;
        }
      },
      opts.signal,
    );

    if (streamError) {
      throw new Error(streamError);
    }

    if (opts.signal.aborted) return;

    // No tool calls -> final answer complete
    if (turnToolCalls.length === 0) {
      return;
    }

    // Record assistant tool-call turn in wire history
    wireMessages.push({
      role: 'assistant',
      text: turnText || undefined,
      thinking: turnThinking || undefined,
      toolCalls: turnToolCalls,
    });

    // If model emitted text right before tool calls, insert a clean line break before next turn's text
    if (turnText && !turnText.endsWith('\n')) {
      opts.onAssistantUpdate((prev) => ({ ...prev, text: `${prev.text}\n\n` }));
    }

    const execContext: ToolExecutionContext = {
      providerId: opts.providerId,
      model: opts.model,
      resolveImage: (imageId?: string) => {
        if (imageId) return imageRegistry.get(imageId);
        const latestId = orderedImageIds[orderedImageIds.length - 1];
        return latestId ? imageRegistry.get(latestId) : undefined;
      },
      getUninsertedTurnImage: () => {
        for (let i = turnImageIds.length - 1; i >= 0; i--) {
          const id = turnImageIds[i]!;
          if (!insertedImageIds.has(id)) {
            return imageRegistry.get(id);
          }
        }
        return undefined;
      },
      markImageInserted: (imageId: string) => {
        insertedImageIds.add(imageId);
      },
      registerGeneratedImage: (image: GeneratedImageItem) => {
        registerImage(image);
        turnImageIds.push(image.id);
        opts.onAssistantUpdate((prev) => ({
          ...prev,
          generatedImages: [...(prev.generatedImages || []), image],
        }));
      },
    };

    const toolResults: ToolCallResult[] = [];

    for (const call of turnToolCalls) {
      if (opts.signal.aborted) return;

      const def = toolMap.get(call.name);
      const category = opts.adapter.classifyToolCall?.(call) ?? def?.category ?? 'write';
      const preview = isCommonTool(call.name)
        ? describeCommonTool(call)
        : call.name.startsWith('mcp__')
          ? `调用外部 MCP 工具：${call.name}`
          : opts.adapter.describeActionPreview(call);

      const initialStatus: ToolStatus =
        category === 'write' && !approveAllRemaining ? 'pending_approval' : 'running';

      const record: UIMessageToolRecord = {
        request: call,
        category,
        status: initialStatus,
        preview,
      };

      opts.onAssistantUpdate((prev) => ({
        ...prev,
        toolCalls: [...(prev.toolCalls || []), record],
      }));

      const updateRecord = (patch: Partial<UIMessageToolRecord>) => {
        opts.onAssistantUpdate((prev) => ({
          ...prev,
          toolCalls: (prev.toolCalls || []).map((tc) =>
            tc.request.id === call.id ? { ...tc, ...patch } : tc,
          ),
        }));
      };

      if (initialStatus === 'pending_approval') {
        const decision = await opts.requestApproval(record);
        if (decision === 'reject') {
          const rejectedResult: ToolCallResult = {
            callId: call.id,
            name: call.name,
            ok: false,
            error: '用户拒绝了此写入操作。请尊重用户选择，改用说明或询问其他方案。',
            summary: '已拒绝执行',
          };
          updateRecord({ status: 'rejected', result: rejectedResult });
          toolResults.push(rejectedResult);
          continue;
        }
        if (decision === 'approve_all') {
          approveAllRemaining = true;
        }
        updateRecord({ status: 'running' });
      }

      let result: ToolCallResult;
      if (isCommonTool(call.name)) {
        result = await executeCommonTool(
          call,
          opts.adapter.host,
          opts.providerId,
          opts.onWorkspaceChanged,
        );
      } else if (call.name.startsWith('mcp__')) {
        const mcpRes = await callMcpToolApi({
          qualifiedName: call.name,
          args: call.args || {},
        });
        result = {
          callId: call.id,
          name: call.name,
          ok: mcpRes.ok,
          summary: mcpRes.summary,
          output: mcpRes.output,
          images: mcpRes.images,
          error: mcpRes.error,
        };
      } else {
        result = await opts.adapter.executeTool(call, execContext);
        if (result.ok && category === 'write') {
          opts.onMutationApplied?.();
        }
      }
      // Register any returned PNG charts (e.g. from python_exec / MCP) so PPT/Word can insert them immediately
      if (result.ok && result.images && result.images.length > 0) {
        for (const img of result.images) {
          if (!img.dataBase64 || !img.mimeType.startsWith('image/')) continue;
          execContext.registerGeneratedImage({
            id: `toolimg_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 5)}`,
            mimeType: img.mimeType,
            dataBase64: img.dataBase64,
            prompt: img.label || call.name,
            sizeBytes: Math.floor((img.dataBase64.length * 3) / 4),
          });
        }
      }

      updateRecord({
        status: result.ok ? 'completed' : 'error',
        result,
      });

      toolResults.push(result);
    }

    wireMessages.push({
      role: 'tool',
      toolResults,
    });
  }

  opts.onAssistantUpdate((prev) => ({
    ...prev,
    text: `${prev.text}\n\n> 已达到单轮最大工具调用步数上限（${MAX_AGENT_TURNS} 步），如需继续请回复「继续」。`,
  }));
}

function describeCommonTool(call: ToolCallRequest): string {
  switch (call.name) {
    case 'workspace_list_artifacts':
      return '查看跨应用共享工作区列表';
    case 'workspace_read_artifact':
      return `读取共享工作区素材「${String(call.args.idOrTitle || '')}」`;
    case 'workspace_push_artifact':
      return `推送「${String(call.args.title || '素材')}」到跨应用工作区`;
    case 'web_search':
      return `联网检索：${String(call.args.query || '')}`;
    case 'web_fetch':
      return `抓取网页正文：${String(call.args.url || '')}`;
    case 'python_exec':
      return `执行本地 Python 脚本（${Number(call.args.timeoutSec ?? 20)}s 超时）`;
    default:
      return call.name;
  }
}
