import type {
  OfficeHostType,
  ToolCallRequest,
  ToolCallResult,
  ToolDefinition,
} from '@gemini-office/shared';
import {
  getWorkspaceArtifact,
  listWorkspaceArtifacts,
  pushWorkspaceArtifact,
  runWebFetchTool,
  runWebSearchTool,
} from './api';

export function getCommonTools(enableWebSearch: boolean): ToolDefinition[] {
  const tools: ToolDefinition[] = [
    {
      name: 'workspace_list_artifacts',
      description:
        '列出跨应用共享工作区中的所有素材（来自 Word / Excel / PowerPoint 的表格、摘要、大纲等），用于在应用间协同传递数据。',
      category: 'read',
      host: 'common',
      parameters: {
        type: 'object',
        properties: {},
      },
    },
    {
      name: 'workspace_read_artifact',
      description: '读取跨应用共享工作区中指定素材的完整正文与结构化数据（按 id 或标题模糊匹配）。',
      category: 'read',
      host: 'common',
      parameters: {
        type: 'object',
        properties: {
          idOrTitle: {
            type: 'string',
            description: '素材 ID 或标题关键词',
          },
        },
        required: ['idOrTitle'],
      },
    },
    {
      name: 'workspace_push_artifact',
      description:
        '将当前提炼好的数据表、执行摘要、大纲或 JSON 结构推送到跨应用共享工作区，以便用户在 Word / Excel / PowerPoint 之间无缝复用。此操作不会改动原文档。',
      category: 'read',
      host: 'common',
      parameters: {
        type: 'object',
        properties: {
          title: {
            type: 'string',
            description: '素材标题（简洁明了，如「Q4 财务汇总表」）',
          },
          kind: {
            type: 'string',
            enum: ['table', 'summary', 'outline', 'json', 'text'],
            description: '素材类型',
          },
          content: {
            type: 'string',
            description: 'Markdown 或纯文本格式的完整内容',
          },
          structuredData: {
            type: 'object',
            description: '可选的结构化 JSON 数据（如表格行列、图表数据等）',
          },
        },
        required: ['title', 'kind', 'content'],
      },
    },
  ];

  if (enableWebSearch) {
    tools.push({
      name: 'web_search',
      description: '联网检索最新公开信息、行业数据、法规条文与新闻事实（支持 Gemini / Tavily / Exa / DuckDuckGo 免 Key 兜底）。',
      category: 'read',
      host: 'common',
      parameters: {
        type: 'object',
        properties: {
          query: {
            type: 'string',
            description: '清晰的中文或英文检索查询词',
          },
        },
        required: ['query'],
      },
    });
    tools.push({
      name: 'web_fetch',
      description: '抓取指定公开 http/https 网页的正文并转换为精简可读 Markdown/文本（自动阻断内网地址）。适合在 web_search 找到链接后深入阅读原文。',
      category: 'read',
      host: 'common',
      parameters: {
        type: 'object',
        properties: {
          url: {
            type: 'string',
            description: '要读取的公开网页完整 URL（https://...）',
          },
        },
        required: ['url'],
      },
    });
  }

  return tools;
}

export function isCommonTool(name: string): boolean {
  return (
    name === 'workspace_list_artifacts' ||
    name === 'workspace_read_artifact' ||
    name === 'workspace_push_artifact' ||
    name === 'web_search' ||
    name === 'web_fetch'
  );
}

export async function executeCommonTool(
  call: ToolCallRequest,
  sourceHost: OfficeHostType,
  providerId?: string,
  onWorkspaceChanged?: () => void,
): Promise<ToolCallResult> {
  try {
    if (call.name === 'workspace_list_artifacts') {
      const items = await listWorkspaceArtifacts();
      return {
        callId: call.id,
        name: call.name,
        ok: true,
        summary: `共 ${items.length} 份跨应用素材`,
        output: items.map((a) => ({
          id: a.id,
          title: a.title,
          sourceHost: a.sourceHost,
          kind: a.kind,
          preview: a.content.slice(0, 180),
          updatedAt: new Date(a.updatedAt).toLocaleString(),
        })),
      };
    }

    if (call.name === 'workspace_read_artifact') {
      const idOrTitle = String(call.args.idOrTitle || '').trim();
      if (!idOrTitle) {
        return { callId: call.id, name: call.name, ok: false, error: '缺少 idOrTitle 参数' };
      }
      const artifact = await getWorkspaceArtifact(idOrTitle);
      return {
        callId: call.id,
        name: call.name,
        ok: true,
        summary: `已读取「${artifact.title}」`,
        output: artifact,
      };
    }

    if (call.name === 'workspace_push_artifact') {
      const title = String(call.args.title || '未命名素材').trim();
      const kind = (call.args.kind as 'table' | 'summary' | 'outline' | 'json' | 'text') || 'text';
      const content = String(call.args.content || '');
      const saved = await pushWorkspaceArtifact({
        title,
        kind,
        content,
        sourceHost,
        structuredData: call.args.structuredData,
      });
      onWorkspaceChanged?.();
      return {
        callId: call.id,
        name: call.name,
        ok: true,
        summary: `已推送「${saved.title}」到跨应用工作区`,
        output: { id: saved.id, title: saved.title, kind: saved.kind },
      };
    }

    if (call.name === 'web_search') {
      const query = String(call.args.query || '').trim();
      if (!query) {
        return { callId: call.id, name: call.name, ok: false, error: '缺少 query 参数' };
      }
      const res = await runWebSearchTool(query, providerId);
      return {
        callId: call.id,
        name: call.name,
        ok: true,
        summary: `联网检索完成（${res.sources.length} 条来源${res.backend ? ` · ${res.backend}` : ''}）`,
        output: res,
      };
    }

    if (call.name === 'web_fetch') {
      const url = String(call.args.url || '').trim();
      if (!url) {
        return { callId: call.id, name: call.name, ok: false, error: '缺少 url 参数' };
      }
      const res = await runWebFetchTool(url);
      return {
        callId: call.id,
        name: call.name,
        ok: true,
        summary: `已抓取网页${res.title ? `「${res.title.slice(0, 28)}」` : ''}（${res.content.length} 字）`,
        output: res,
      };
    }

    return { callId: call.id, name: call.name, ok: false, error: `未知通用工具: ${call.name}` };
  } catch (err) {
    return {
      callId: call.id,
      name: call.name,
      ok: false,
      error: err instanceof Error ? err.message : String(err),
    };
  }
}
