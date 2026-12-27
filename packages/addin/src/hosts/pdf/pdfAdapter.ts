import type {
  CitationTarget,
  GeneratedImageItem,
  ToolCallRequest,
  ToolCallResult,
  ToolDefinition,
  ToolResultImage,
} from '@gemini-office/shared';
import {
  addPdfAnnotationsApi,
  deletePdfAnnotationsApi,
  editPdfBodyTextApi,
  extractPdfTablesApi,
  fetchCurrentSelection,
  generateImageApi,
  getPdfActiveDocApi,
  getPdfOutlineApi,
  getPdfStatusApi,
  insertPdfImageApi,
  managePdfPagesApi,
  navigatePdfPageApi,
  readPdfAnnotationsApi,
  readPdfPagesApi,
  renderPdfPageApi,
  restorePdfSnapshotApi,
  searchPdfTextApi,
  undoPdfAnnotationsApi,
  type PdfAnnotationInput,
  type PdfBodyTextEditInput,
} from '../../core/api';
import { stripDataUrlPrefix } from '../../core/imageTrim';
import type {
  HostAdapter,
  HostContextSnapshot,
  ToolExecutionContext,
  UndoCapability,
} from '../../core/hostAdapter';

interface PdfUndoEntry {
  snapshotId: string;
  label: string;
  filePath?: string;
  annotIds?: string[];
}

const PDF_TOOLS: ToolDefinition[] = [
  // Stage 1: Read & Navigation
  {
    name: 'pdf_get_outline',
    description:
      '获取当前 Adobe Acrobat 打开的 PDF 文档结构概览：绝对路径、总页数、书签目录（TOC）或自动推断标题、批注数量、是否含文字层、前几页尺寸与元数据。修改前建议先调用。',
    category: 'read',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        filePath: {
          type: 'string',
          description: '可选：指定本地 PDF 绝对路径；省略则自动读取当前 Acrobat 活动文档',
        },
      },
    },
  },
  {
    name: 'pdf_read_pages',
    description:
      '按页码范围读取 PDF 正文文本与页面信息（页码从 1 开始，单次最多 15 页）。如需直接修改 PDF 正文，可设 includeBlocks: true 获取各文本块的精确坐标 bbox 与字号字体信息。',
    category: 'read',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        startPage: {
          type: 'integer',
          description: '起始页码（1-based，默认 1）',
        },
        endPage: {
          type: 'integer',
          description: '结束页码（1-based，默认 startPage + 4，单次最多 15 页）',
        },
        includeBlocks: {
          type: 'boolean',
          description: '可选：是否附带文本块 bbox、字号与字体名称（默认 false）',
        },
        filePath: {
          type: 'string',
          description: '可选：指定 PDF 路径；省略则自动使用当前 Acrobat 文档',
        },
      },
    },
  },
  {
    name: 'pdf_search_text',
    description:
      '在当前 PDF 文档中检索关键词或短语（支持跨行、空白与全半角归一化匹配），返回命中页码、上下文片段及精确坐标 rects。',
    category: 'read',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        query: {
          type: 'string',
          description: '要搜索的关键词或原文短语',
        },
        startPage: {
          type: 'integer',
          description: '可选：起始页码（1-based）',
        },
        endPage: {
          type: 'integer',
          description: '可选：结束页码（1-based）',
        },
        maxMatches: {
          type: 'integer',
          description: '可选：最多返回命中条数（默认 30）',
        },
        filePath: {
          type: 'string',
          description: '可选：指定 PDF 路径',
        },
      },
      required: ['query'],
    },
  },

  // Stage 2: Annotations & Suggested Replacements
  {
    name: 'pdf_read_annotations',
    description:
      '读取当前 PDF 中已有的全部批注（高亮、下划线、波浪线、删除线、便签、文本框、替换建议等），并自动提取高亮/删除线下方的原文 highlightedText。',
    category: 'read',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        startPage: { type: 'integer', description: '可选：起始页码（1-based）' },
        endPage: { type: 'integer', description: '可选：结束页码（1-based）' },
        author: { type: 'string', description: '可选：按作者名筛选（如当前用户名）' },
        filePath: { type: 'string', description: '可选：指定 PDF 路径' },
      },
    },
  },
  {
    name: 'pdf_add_annotations',
    description:
      '【批量批注/高亮/替换建议】在当前 PDF 上原子写入多条批注并自动备份快照（支持一键撤销/整轮回滚），写入时优先通过 Acrobat 实时添加且不关闭或重开文档（若不可用则自动重载）。批注者自动使用当前登录用户名。kind 支持：highlight（高亮）、underline（下划线）、squiggly（波浪线）、strikeout（删除线）、note（便签）、freetext（自由文本）、replace（替换建议：自动创建红色删除线 + 配对插入符 Caret 批注）。',
    category: 'write',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        annotations: {
          type: 'array',
          description: '要批量添加的批注列表',
          items: {
            type: 'object',
            properties: {
              kind: {
                type: 'string',
                enum: ['highlight', 'underline', 'squiggly', 'strikeout', 'note', 'replace', 'freetext'],
                description: '批注类型',
              },
              page: { type: 'integer', description: '目标页码（1-based）' },
              searchText: { type: 'string', description: '用于精确定位的原文短语（replace/highlight/strikeout/underline 等必填）' },
              replacementText: { type: 'string', description: 'replace 类型的建议替换文本' },
              comment: { type: 'string', description: '批注说明/评论内容' },
              color: { type: 'string', description: '可选：十六进制颜色，如 #facc15 或 #dc2626' },
              subject: { type: 'string', description: '可选：批注主题' },
              occurrence: { type: 'integer', description: '可选：页内第几次出现（0-based，默认 0）' },
              rect: {
                type: 'array',
                items: { type: 'number' },
                description: '可选：[x0, y0, x1, y1] pt 坐标框',
              },
            },
            required: ['kind', 'page'],
          },
        },
        filePath: { type: 'string', description: '可选：指定 PDF 路径' },
      },
      required: ['annotations'],
    },
  },
  {
    name: 'pdf_delete_annotations',
    description:
      '按批注 ID（级联删除 replace 的配对 Caret）、页码或作者删除 PDF 批注。写入前自动备份快照并支持撤销。',
    category: 'write',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        annotIds: {
          type: 'array',
          items: { type: 'string' },
          description: '要删除的批注 ID 列表（来自 pdf_read_annotations）',
        },
        page: { type: 'integer', description: '可选：限定删除该页码上的批注（1-based）' },
        author: { type: 'string', description: '可选：按作者名筛选删除（如当前用户名）' },
        filePath: { type: 'string', description: '可选：指定 PDF 路径' },
      },
    },
  },

  // Stage 3: Direct Body Text Edit, Visual Inspection, Tables, Images & Page Management
  {
    name: 'pdf_edit_body_text',
    description:
      '【直接修改 PDF 正文文字】原位擦除并重绘指定 PDF 正文（自动保留底图、表格边框与矢量线，自动匹配原字号/颜色/粗斜体/背景色及 Windows 中英文字体；单行优先原基线精准对齐，多行自动换行缩放）。修改前自动备份快照（支持一键撤销），修改后自动返回局部视觉预览 PNG 供立即复核排版！',
    category: 'write',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        edits: {
          type: 'array',
          description: '要执行的正文修改列表',
          items: {
            type: 'object',
            properties: {
              page: { type: 'integer', description: '目标页码（1-based）' },
              operation: {
                type: 'string',
                enum: ['replace', 'delete', 'insert'],
                description: '操作类型（默认 replace）',
              },
              searchText: { type: 'string', description: '要替换/删除的精确原文短语，或 insert 时的锚点文本' },
              newText: { type: 'string', description: 'replace/insert 的新文字内容' },
              occurrence: { type: 'integer', description: '可选：页内第几次出现（0-based，默认 0）' },
              allOccurrences: { type: 'boolean', description: '可选：是否替换/删除本页全部匹配处' },
              rect: {
                type: 'array',
                items: { type: 'number' },
                description: '可选：[x0, y0, x1, y1] pt 精确矩形坐标',
              },
              position: {
                type: 'string',
                enum: ['above', 'below', 'right'],
                description: 'insert 相对锚点文本的位置（默认 below）',
              },
              mode: {
                type: 'string',
                enum: ['auto', 'inline', 'block'],
                description: '排版模式：auto（默认，单行基线对齐、多行自动换行）、inline、block',
              },
              fontSize: { type: 'number', description: '可选：显式指定字号 pt（默认继承原文）' },
              color: { type: 'string', description: '可选：十六进制文字颜色（默认继承原文）' },
              fontFamily: { type: 'string', description: '可选：msyh / simsun / simhei / arial / times / calibri' },
              align: {
                type: 'string',
                enum: ['left', 'center', 'right', 'justify'],
                description: '可选：多行模式对齐方式（默认 left）',
              },
              allowShrinkToFit: {
                type: 'boolean',
                description: '可选：单行略超宽时是否微调字号避免压盖右侧文字（默认 true）',
              },
            },
            required: ['page'],
          },
        },
        filePath: { type: 'string', description: '可选：指定 PDF 路径' },
      },
      required: ['edits'],
    },
  },
  {
    name: 'pdf_render_page',
    description:
      '将指定 PDF 页面或局部区域渲染为高清 PNG 图片并返回给模型进行视觉核查（如检查公式、图表、排版、印章或扫描页内容）。',
    category: 'read',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        page: { type: 'integer', description: '页码（1-based，默认 1）' },
        dpi: { type: 'integer', description: '可选：清晰度 DPI（72–250，默认 150）' },
        rect: {
          type: 'array',
          items: { type: 'number' },
          description: '可选：裁剪区域 [x0, y0, x1, y1]（pt 坐标）',
        },
        cropNormalized: {
          type: 'object',
          properties: {
            x: { type: 'number' },
            y: { type: 'number' },
            w: { type: 'number' },
            h: { type: 'number' },
          },
          description: '可选：归一化裁剪比例 (0~1)',
        },
        filePath: { type: 'string', description: '可选：指定 PDF 路径' },
      },
      required: ['page'],
    },
  },
  {
    name: 'pdf_extract_tables',
    description:
      '使用 PyMuPDF 识别并提取指定页范围内的 PDF 结构化表格（返回二维字符串数组 rows、bbox 与行列数），可进一步调用 workspace_push_artifact 推送给 Excel / Word / PPT。',
    category: 'read',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        startPage: { type: 'integer', description: '起始页码（1-based，默认 1）' },
        endPage: { type: 'integer', description: '结束页码（1-based，默认同 startPage，单次最多 10 页）' },
        filePath: { type: 'string', description: '可选：指定 PDF 路径' },
      },
    },
  },
  {
    name: 'pdf_insert_image',
    description:
      '将本轮已生成的 AI 图片（传入 imageId 或自动复用本轮未插入图）或新生成图片（传入 prompt）按保持原比例插入当前 PDF 指定页或新建图片页，自动备份并支持撤销。',
    category: 'write',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        page: { type: 'integer', description: '目标页码（1-based，默认 1）' },
        newPage: { type: 'boolean', description: '是否在指定页后新建一页单独放图（默认 false）' },
        imageId: { type: 'string', description: '可选：本轮已生成图片的 ID' },
        prompt: { type: 'string', description: '可选：若无现成图片，按此描述现场调用 Gemini 绘图' },
        rect: {
          type: 'array',
          items: { type: 'number' },
          description: '可选：[x0, y0, x1, y1] pt 目标位置框',
        },
        filePath: { type: 'string', description: '可选：指定 PDF 路径' },
      },
    },
  },
  {
    name: 'pdf_manage_pages',
    description:
      '执行 PDF 页面级管理操作：rotate（旋转 90/180/270 度）、delete_pages（删除指定页）、extract_pages（提取指定页另存新 PDF）、save_copy（另存副本）。原地修改自动备份快照并支持撤销。',
    category: 'write',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        action: {
          type: 'string',
          enum: ['rotate', 'delete_pages', 'extract_pages', 'save_copy'],
          description: '操作类型',
        },
        pages: {
          type: 'array',
          items: { type: 'integer' },
          description: '目标页码列表（1-based）',
        },
        angle: { type: 'integer', description: 'rotate 旋转角度（90 / 180 / 270）' },
        outputPath: { type: 'string', description: '可选：extract_pages / save_copy 输出文件绝对路径' },
        filePath: { type: 'string', description: '可选：指定 PDF 路径' },
      },
      required: ['action'],
    },
  },
];

export class PdfHostAdapter implements HostAdapter {
  readonly host = 'pdf' as const;
  readonly displayName = 'Adobe Acrobat PDF';

  private undoStack: PdfUndoEntry[] = [];
  private lastKnownFilePath: string | undefined;

  async detectCapabilities(): Promise<string[]> {
    const caps = ['PdfAnnotations', 'PdfBodyEdit', 'PdfTables', 'PdfRender', 'SharedWorkspace'];
    try {
      const status = await getPdfStatusApi();
      if (status.ok) {
        caps.push(`PyMuPDF/${status.pymupdfVersion || 'ok'}`);
      }
    } catch {
      // ignore probe errors
    }
    return caps;
  }

  // Intentionally do NOT implement getLiveSelection():
  // Acrobat text selection is captured by GeminiOfficeBubble.exe and posted to /api/selection.

  async getContextSnapshot(): Promise<HostContextSnapshot> {
    const [active, selRes, status] = await Promise.all([
      getPdfActiveDocApi().catch(() => ({ ok: false, acrobatRunning: false, hasActiveDoc: false } as const)),
      fetchCurrentSelection().catch(() => null),
      getPdfStatusApi().catch(() => null),
    ]);

    const pdfSelection =
      selRes && selRes.host === 'pdf' && selRes.hasSelection && selRes.text?.trim()
        ? selRes
        : null;

    if (active.ok && active.hasActiveDoc) {
      if (active.filePath) {
        this.lastKnownFilePath = active.filePath;
      }
      const docName = active.fileName || active.title || '当前 PDF';
      const curPage = active.currentPage || 1;
      const total = active.pageCount || '?';
      const badge = `${docName} · 第 ${curPage}/${total} 页`;
      const lines = [
        `当前 Adobe Acrobat 打开文档：${docName}`,
        active.filePath ? `磁盘路径：${active.filePath}` : '磁盘路径：未能解析（请确保文件已保存在本机磁盘）',
        `总页数：${total}，当前所在页：第 ${curPage} 页`,
        active.dirty ? '注意：Acrobat 中有未保存修改（写入工具会先自动保存再安全重载）' : '',
        status?.ok
          ? `PDF 引擎：PyMuPDF ${status.pymupdfVersion || ''} 就绪`
          : `PDF 引擎异常：${status?.error || '未探测到 PyMuPDF'}`,
        pdfSelection
          ? `最近划词选区（${pdfSelection.label || pdfSelection.source || 'PDF'}）：\n"""\n${pdfSelection.text!.slice(0, 600)}\n"""`
          : '',
      ].filter(Boolean);
      return {
        badge,
        promptContext: lines.join('\n'),
        selectionText: pdfSelection?.text,
      };
    }

    const hint = !active.acrobatRunning
      ? 'Adobe Acrobat 当前未运行'
      : 'Adobe Acrobat 当前未打开 PDF 文档';
    return {
      badge: hint,
      promptContext: [
        `${hint}。请提示用户在 Adobe Acrobat 中打开目标 PDF 文档后再执行读取、批注或正文编辑。`,
        pdfSelection?.text ? `最近捕获的 PDF 划词：\n${pdfSelection.text.slice(0, 600)}` : '',
      ]
        .filter(Boolean)
        .join('\n'),
      selectionText: pdfSelection?.text,
    };
  }

  getSystemPromptAddon(): string {
    return [
      '你正在为 Adobe Acrobat 桌面完整版中的 PDF 文档提供侧边栏协作支持。',
      '- 修改前先调用 `pdf_get_outline` / `pdf_read_pages` / `pdf_search_text` 确认准确页码与原文。',
      '- **审阅/建议优先用批注**：使用 `pdf_add_annotations` 批量添加高亮 (`highlight`)、便签 (`note`)、删除线 (`strikeout`) 或红线替换建议 (`replace`)。',
      '- **用户明确要求直接修改正文时**：使用 `pdf_edit_body_text`，保留底图与表格线；**务必仔细查看工具返回的局部视觉预览 PNG**，如发现重叠、截断或字号不协调，及时微调或告知用户可一键撤销。',
      '- 所有写入操作均已自动备份二进制快照，支持单步撤销或整轮回滚；写入期间 Hub 会自动安全重载 Acrobat 并跳回原页码。',
      '- 若需跨应用复用 PDF 表格或摘要，可先用 `pdf_extract_tables` 提取表格，再调用 `workspace_push_artifact` 推送至共享工作区。',
      '- 对于扫描版或含复杂公式/图表的页面，优先调用 `pdf_render_page` 进行视觉识别分析。',
    ].join('\n');
  }

  getTools(): ToolDefinition[] {
    return PDF_TOOLS;
  }

  describeActionPreview(call: ToolCallRequest): string {
    const a = call.args || {};
    switch (call.name) {
      case 'pdf_add_annotations': {
        const list = Array.isArray(a.annotations) ? a.annotations : [];
        return `向 PDF 批量添加 ${list.length} 条批注/替换建议（自动备份可撤销）`;
      }
      case 'pdf_delete_annotations': {
        const ids = Array.isArray(a.annotIds) ? a.annotIds.length : 0;
        if (ids > 0) return `从 PDF 删除 ${ids} 条指定批注（自动备份可撤销）`;
        return `按条件删除 PDF 批注（自动备份可撤销）`;
      }
      case 'pdf_edit_body_text': {
        const edits = Array.isArray(a.edits) ? a.edits : [];
        return `直接修改 PDF 正文（${edits.length} 处，保留底图/表格线，自动备份并回传预览图）`;
      }
      case 'pdf_insert_image':
        return a.newPage
          ? `在 PDF 第 ${Number(a.page ?? 1)} 页后新建图片页`
          : `向 PDF 第 ${Number(a.page ?? 1)} 页插入图片`;
      case 'pdf_manage_pages':
        return `执行 PDF 页面操作：${String(a.action || '')}`;
      default:
        return call.name;
    }
  }

  private pushUndo(
    snapshotId: unknown,
    label: string,
    filePath?: unknown,
    annotIds?: string[],
  ): void {
    if (typeof snapshotId === 'string' && snapshotId.trim()) {
      this.undoStack.push({
        snapshotId: snapshotId.trim(),
        label,
        filePath: typeof filePath === 'string' ? filePath : undefined,
        annotIds: annotIds && annotIds.length > 0 ? annotIds : undefined,
      });
      if (this.undoStack.length > 40) {
        this.undoStack.shift();
      }
    }
  }

  async executeTool(
    call: ToolCallRequest,
    execContext?: ToolExecutionContext,
  ): Promise<ToolCallResult> {
    const a = call.args || {};
    try {
      if (call.name === 'pdf_get_outline') {
        const res = await getPdfOutlineApi(
          typeof a.filePath === 'string' ? a.filePath : undefined,
        );
        if (res.ok && typeof res.filePath === 'string') {
          this.lastKnownFilePath = res.filePath;
        }
        return {
          callId: call.id,
          name: call.name,
          ok: Boolean(res.ok),
          summary: res.ok
            ? `已读取「${String(res.fileName || 'PDF')}」概览（${String(res.pageCount ?? '?')} 页）`
            : undefined,
          error: res.ok ? undefined : String(res.error || '读取 PDF 大纲失败'),
          output: res,
        };
      }

      if (call.name === 'pdf_read_pages') {
        const res = await readPdfPagesApi({
          filePath: typeof a.filePath === 'string' ? a.filePath : undefined,
          startPage: typeof a.startPage === 'number' ? a.startPage : 1,
          endPage: typeof a.endPage === 'number' ? a.endPage : undefined,
          includeBlocks: Boolean(a.includeBlocks),
        });
        return {
          callId: call.id,
          name: call.name,
          ok: Boolean(res.ok),
          summary: res.ok
            ? `已读取第 ${String(res.startPage ?? 1)}–${String(res.endPage ?? 1)} 页`
            : undefined,
          error: res.ok ? undefined : String(res.error || '读取 PDF 页面失败'),
          output: res,
        };
      }

      if (call.name === 'pdf_search_text') {
        const res = await searchPdfTextApi({
          filePath: typeof a.filePath === 'string' ? a.filePath : undefined,
          query: String(a.query || ''),
          startPage: typeof a.startPage === 'number' ? a.startPage : undefined,
          endPage: typeof a.endPage === 'number' ? a.endPage : undefined,
          maxMatches: typeof a.maxMatches === 'number' ? a.maxMatches : 30,
        });
        return {
          callId: call.id,
          name: call.name,
          ok: Boolean(res.ok),
          summary: res.ok
            ? `检索到 ${String(res.totalMatches ?? 0)} 处匹配`
            : undefined,
          error: res.ok ? undefined : String(res.error || '检索 PDF 失败'),
          output: res,
        };
      }

      if (call.name === 'pdf_read_annotations') {
        const res = await readPdfAnnotationsApi({
          filePath: typeof a.filePath === 'string' ? a.filePath : undefined,
          startPage: typeof a.startPage === 'number' ? a.startPage : undefined,
          endPage: typeof a.endPage === 'number' ? a.endPage : undefined,
          author: typeof a.author === 'string' ? a.author : undefined,
        });
        return {
          callId: call.id,
          name: call.name,
          ok: Boolean(res.ok),
          summary: res.ok ? `共读取 ${String(res.total ?? 0)} 条批注` : undefined,
          error: res.ok ? undefined : String(res.error || '读取 PDF 批注失败'),
          output: res,
        };
      }

      if (call.name === 'pdf_add_annotations') {
        const annotations = Array.isArray(a.annotations)
          ? (a.annotations as PdfAnnotationInput[])
          : [];
        const res = await addPdfAnnotationsApi({
          filePath: typeof a.filePath === 'string' ? a.filePath : undefined,
          annotations,
        });
        if (res.ok) {
          const liveAnnotIds =
            res.live === true && Array.isArray(res.addedIds)
              ? (res.addedIds as unknown[])
                  .filter((id): id is string => typeof id === 'string' && id.trim().length > 0)
              : undefined;
          this.pushUndo(
            res.snapshotId,
            `添加 ${String(res.addedCount ?? annotations.length)} 条批注`,
            res.filePath,
            liveAnnotIds && liveAnnotIds.length > 0 ? liveAnnotIds : undefined,
          );
        }
        return {
          callId: call.id,
          name: call.name,
          ok: Boolean(res.ok),
          summary: res.ok
            ? `已写入 ${String(res.addedCount ?? 0)} 条批注${
                res.live
                  ? '（已在 Acrobat 中实时添加）'
                  : res.reloaded
                    ? '（已在 Acrobat 重载）'
                    : ''
              }`
            : undefined,
          error: res.ok ? undefined : String(res.error || '写入 PDF 批注失败'),
          output: res,
        };
      }

      if (call.name === 'pdf_delete_annotations') {
        const res = await deletePdfAnnotationsApi({
          filePath: typeof a.filePath === 'string' ? a.filePath : undefined,
          annotIds: Array.isArray(a.annotIds) ? a.annotIds.map(String) : undefined,
          page: typeof a.page === 'number' ? a.page : undefined,
          author: typeof a.author === 'string' ? a.author : undefined,
        });
        if (res.ok && Number(res.deletedCount || 0) > 0) {
          this.pushUndo(
            res.snapshotId,
            `删除 ${String(res.deletedCount)} 条批注`,
            res.filePath,
          );
        }
        return {
          callId: call.id,
          name: call.name,
          ok: Boolean(res.ok),
          summary: res.ok ? `已删除 ${String(res.deletedCount ?? 0)} 条批注` : undefined,
          error: res.ok ? undefined : String(res.error || '删除 PDF 批注失败'),
          output: res,
        };
      }

      if (call.name === 'pdf_edit_body_text') {
        const edits = Array.isArray(a.edits) ? (a.edits as PdfBodyTextEditInput[]) : [];
        const res = await editPdfBodyTextApi({
          filePath: typeof a.filePath === 'string' ? a.filePath : undefined,
          edits,
        });
        if (res.ok) {
          this.pushUndo(
            res.snapshotId,
            `修改 ${String(res.appliedCount ?? edits.length)} 处正文`,
            res.filePath,
          );
        }
        const rawPreviews = Array.isArray(res.previews)
          ? (res.previews as Array<{
              mimeType?: string;
              dataBase64?: string;
              label?: string;
              widthPx?: number;
              heightPx?: number;
            }>)
          : [];
        const images: ToolResultImage[] = rawPreviews
          .filter((p) => p && p.dataBase64)
          .map((p) => ({
            mimeType: p.mimeType || 'image/png',
            dataBase64: p.dataBase64!,
            label: p.label,
            widthPx: p.widthPx,
            heightPx: p.heightPx,
          }));
        const warnings = Array.isArray(res.warnings) ? res.warnings.map(String) : [];
        const cleanOutput = { ...res, previews: undefined };
        return {
          callId: call.id,
          name: call.name,
          ok: Boolean(res.ok),
          summary: res.ok
            ? `已直接修改 ${String(res.appliedCount ?? 0)} 处正文${warnings.length > 0 ? `（${warnings.length} 条提醒）` : ''}${res.reloaded ? ' · Acrobat 已重载' : ''}`
            : undefined,
          error: res.ok ? undefined : String(res.error || '修改 PDF 正文失败'),
          output: cleanOutput,
          images: images.length > 0 ? images : undefined,
        };
      }

      if (call.name === 'pdf_render_page') {
        const res = await renderPdfPageApi({
          filePath: typeof a.filePath === 'string' ? a.filePath : undefined,
          page: typeof a.page === 'number' ? a.page : 1,
          dpi: typeof a.dpi === 'number' ? a.dpi : 150,
          rect: Array.isArray(a.rect) && a.rect.length === 4 ? (a.rect as [number, number, number, number]) : undefined,
          cropNormalized:
            a.cropNormalized && typeof a.cropNormalized === 'object'
              ? (a.cropNormalized as { x: number; y: number; w: number; h: number })
              : undefined,
        });
        if (!res.ok) {
          return {
            callId: call.id,
            name: call.name,
            ok: false,
            error: String(res.error || '渲染 PDF 页面失败'),
          };
        }
        const img: ToolResultImage = {
          mimeType: String(res.mimeType || 'image/png'),
          dataBase64: String(res.dataBase64 || ''),
          label: `第 ${String(res.page ?? a.page ?? 1)} 页渲染预览`,
          widthPx: typeof res.widthPx === 'number' ? res.widthPx : undefined,
          heightPx: typeof res.heightPx === 'number' ? res.heightPx : undefined,
        };
        return {
          callId: call.id,
          name: call.name,
          ok: true,
          summary: `已渲染第 ${String(res.page ?? 1)} 页（${String(res.widthPx ?? '')}×${String(res.heightPx ?? '')}px）`,
          output: {
            page: res.page,
            pageCount: res.pageCount,
            widthPt: res.widthPt,
            heightPt: res.heightPt,
            clipRect: res.clipRect,
          },
          images: img.dataBase64 ? [img] : undefined,
        };
      }

      if (call.name === 'pdf_extract_tables') {
        const res = await extractPdfTablesApi({
          filePath: typeof a.filePath === 'string' ? a.filePath : undefined,
          startPage: typeof a.startPage === 'number' ? a.startPage : 1,
          endPage: typeof a.endPage === 'number' ? a.endPage : undefined,
        });
        return {
          callId: call.id,
          name: call.name,
          ok: Boolean(res.ok),
          summary: res.ok
            ? `已提取 ${String(res.tableCount ?? 0)} 张表格（第 ${String(res.startPage ?? 1)}–${String(res.endPage ?? 1)} 页）`
            : undefined,
          error: res.ok ? undefined : String(res.error || '提取 PDF 表格失败'),
          output: res,
        };
      }

      if (call.name === 'pdf_insert_image') {
        let image: GeneratedImageItem | undefined;
        const explicitId = typeof a.imageId === 'string' ? a.imageId.trim() : '';
        if (explicitId && execContext) {
          image = execContext.resolveImage(explicitId);
        }
        if (!image && execContext) {
          image = execContext.getUninsertedTurnImage();
        }
        if (!image && typeof a.prompt === 'string' && a.prompt.trim()) {
          const gen = await generateImageApi({
            prompt: a.prompt.trim(),
            providerId: execContext?.providerId,
          });
          image = gen.image;
          execContext?.registerGeneratedImage(gen.image);
        }
        if (!image) {
          return {
            callId: call.id,
            name: call.name,
            ok: false,
            error: '未找到可插入的图片，请提供 prompt 或先生成图片',
          };
        }
        const res = await insertPdfImageApi({
          filePath: typeof a.filePath === 'string' ? a.filePath : undefined,
          page: typeof a.page === 'number' ? a.page : 1,
          newPage: Boolean(a.newPage),
          imageBase64: stripDataUrlPrefix(image.dataBase64),
          mimeType: image.mimeType || 'image/png',
          rect: Array.isArray(a.rect) && a.rect.length === 4 ? (a.rect as [number, number, number, number]) : undefined,
        });
        if (res.ok) {
          execContext?.markImageInserted(image.id);
          this.pushUndo(res.snapshotId, `插入图片到第 ${String(res.page ?? 1)} 页`, res.filePath);
        }
        return {
          callId: call.id,
          name: call.name,
          ok: Boolean(res.ok),
          summary: res.ok
            ? `已将图片插入第 ${String(res.page ?? 1)} 页${res.newPage ? '（新建页）' : ''}`
            : undefined,
          error: res.ok ? undefined : String(res.error || '插入图片到 PDF 失败'),
          output: res,
        };
      }

      if (call.name === 'pdf_manage_pages') {
        const action = String(a.action || '') as
          | 'rotate'
          | 'delete_pages'
          | 'extract_pages'
          | 'save_copy';
        const res = await managePdfPagesApi({
          filePath: typeof a.filePath === 'string' ? a.filePath : undefined,
          action,
          pages: Array.isArray(a.pages) ? a.pages.map(Number) : undefined,
          angle: typeof a.angle === 'number' ? a.angle : undefined,
          outputPath: typeof a.outputPath === 'string' ? a.outputPath : undefined,
        });
        if (res.ok && res.snapshotId) {
          this.pushUndo(res.snapshotId, `页面操作 (${action})`, res.filePath);
        }
        return {
          callId: call.id,
          name: call.name,
          ok: Boolean(res.ok),
          summary: res.ok ? `页面操作 ${action} 已完成` : undefined,
          error: res.ok ? undefined : String(res.error || 'PDF 页面操作失败'),
          output: res,
        };
      }

      return { callId: call.id, name: call.name, ok: false, error: `未知 PDF 工具: ${call.name}` };
    } catch (err) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: err instanceof Error ? err.message : String(err),
      };
    }
  }

  async navigateToCitation(target: CitationTarget): Promise<void> {
    if (target.host !== 'pdf') return;
    await navigatePdfPageApi({
      filePath: this.lastKnownFilePath,
      page: target.page,
      searchText: target.search,
    });
  }

  getUndoState(): UndoCapability {
    const top = this.undoStack[this.undoStack.length - 1];
    return top ? { canUndo: true, label: top.label } : { canUndo: false };
  }

  getUndoDepth(): number {
    return this.undoStack.length;
  }

  async undoLastMutation(): Promise<{ ok: boolean; message: string }> {
    const top = this.undoStack.pop();
    if (!top) {
      return { ok: false, message: '没有可撤销的 PDF 修改快照' };
    }
    const res =
      top.annotIds && top.annotIds.length > 0
        ? await undoPdfAnnotationsApi({ snapshotId: top.snapshotId, annotIds: top.annotIds })
        : await restorePdfSnapshotApi(top.snapshotId);
    if (!res.ok) {
      return { ok: false, message: res.error || '恢复 PDF 快照失败' };
    }
    const suffix =
      'live' in res && res.live
        ? '（已在 Acrobat 中实时撤销）'
        : res.reloaded
          ? '（Acrobat 已自动重载）'
          : '';
    return {
      ok: true,
      message: `已撤销：${top.label}${suffix}`,
    };
  }

  async undoToDepth(
    targetDepth: number,
  ): Promise<{ ok: boolean; undoneCount: number; message: string }> {
    const safeTarget = Math.max(0, Math.min(targetDepth, this.undoStack.length));
    const count = this.undoStack.length - safeTarget;
    if (count <= 0) {
      return { ok: true, undoneCount: 0, message: '没有需要回滚的 PDF 修改' };
    }
    const slice = this.undoStack.slice(safeTarget);
    const earliest = slice[0]!;
    const firstFile = (earliest.filePath || '').toLowerCase();
    const canLiveUndo =
      Boolean(firstFile) &&
      slice.every(
        (entry) =>
          Boolean(entry.annotIds && entry.annotIds.length > 0) &&
          (entry.filePath || '').toLowerCase() === firstFile,
      );

    // Restoring the earliest snapshot in this turn restores the exact pre-turn bytes in one reload!
    const res = canLiveUndo
      ? await undoPdfAnnotationsApi({
          snapshotId: earliest.snapshotId,
          annotIds: slice.flatMap((entry) => entry.annotIds!),
        })
      : await restorePdfSnapshotApi(earliest.snapshotId);
    if (!res.ok) {
      return { ok: false, undoneCount: 0, message: res.error || '回滚 PDF 快照失败' };
    }
    this.undoStack.length = safeTarget;
    const suffix =
      'live' in res && res.live
        ? '（已在 Acrobat 中实时撤销）'
        : res.reloaded
          ? '（Acrobat 已自动重载）'
          : '';
    return {
      ok: true,
      undoneCount: count,
      message: `已原子回滚本轮 ${count} 步 PDF 修改${suffix}`,
    };
  }

  async insertGeneratedImage(image: GeneratedImageItem): Promise<{ ok: boolean; message: string }> {
    const active = await getPdfActiveDocApi();
    if (!active.ok || !active.hasActiveDoc) {
      return { ok: false, message: '请先在 Adobe Acrobat 中打开一个 PDF 文档' };
    }
    const page = active.currentPage || 1;
    const res = await insertPdfImageApi({
      filePath: active.filePath,
      page,
      imageBase64: stripDataUrlPrefix(image.dataBase64),
      mimeType: image.mimeType || 'image/png',
    });
    if (!res.ok) {
      return { ok: false, message: String(res.error || '插入图片失败') };
    }
    this.pushUndo(res.snapshotId, `插入图片到第 ${page} 页`, res.filePath);
    return { ok: true, message: `已将图片插入 PDF 第 ${page} 页` };
  }
}
