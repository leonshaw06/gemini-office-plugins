import type {
  CitationTarget,
  ToolCallRequest,
  ToolCallResult,
  ToolDefinition,
} from '@gemini-office/shared';
import type { HostAdapter, HostContextSnapshot } from '../core/hostAdapter';

export class BrowserPreviewAdapter implements HostAdapter {
  readonly host = 'browser' as const;
  readonly displayName = '浏览器预览模式';

  async detectCapabilities(): Promise<string[]> {
    return ['BrowserPreview', 'SharedWorkspace', 'WebSearch'];
  }

  async getContextSnapshot(): Promise<HostContextSnapshot> {
    return {
      badge: '独立浏览器预览（未在 Office 宿主内）',
      promptContext:
        '当前插件正运行于独立浏览器预览模式（非 Word / Excel / PowerPoint 内嵌环境）。你仍可正常对话、分析上传的 PDF/图片附件、调用联网搜索及读写跨应用共享工作区。',
    };
  }

  getSystemPromptAddon(): string {
    return '当前处于浏览器预览调试环境，无 Office 文档读写工具；如用户询问如何在 Word/Excel/PPT 中使用，可提示其先运行 scripts/setup-windows.ps1 注册插件并在 Office 中点击「Gemini 助手」。';
  }

  getTools(): ToolDefinition[] {
    return [];
  }

  describeActionPreview(call: ToolCallRequest): string {
    return call.name;
  }

  async executeTool(call: ToolCallRequest): Promise<ToolCallResult> {
    return {
      callId: call.id,
      name: call.name,
      ok: false,
      error: '浏览器预览模式下不可执行 Office 文档工具，请在 Word / Excel / PowerPoint 侧边栏中使用。',
    };
  }

  async navigateToCitation(_target: CitationTarget): Promise<void> {
    // No-op in standalone browser
  }
}
