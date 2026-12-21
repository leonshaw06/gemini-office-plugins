import type {
  AttachmentItem,
  CitationTarget,
  GeneratedImageItem,
  SelectionSyncReason,
  ToolCallRequest,
  ToolCallResult,
  ToolDefinition,
} from '@gemini-office/shared';
import {
  cropOfficeImageComApi,
  exportWordVisualComApi,
  extractOfficeVisualImageApi,
  generateImageApi,
  inspectOfficeVisualSelectionApi,
  type PptComCropState,
} from '../../core/api';
import {
  cropImageRegionToPng,
  detectBlankBorderTrim,
  estimateBase64Bytes,
  loadHtmlImage,
  normalizeExtractedImageToAttachment,
  sanitizeImageFileName,
  stripDataUrlPrefix,
} from '../../core/imageTrim';
import {
  getOfficeDocumentFileName,
  readCurrentOfficeFileBase64,
  subscribeOfficeSelectionChanged,
  type HostAdapter,
  type HostContextSnapshot,
  type SelectionQuote,
  type ToolExecutionContext,
  type UndoCapability,
} from '../../core/hostAdapter';
import { renderDiagramToPng } from '../../core/diagramRender';

function supportsWordApi(version: string): boolean {
  try {
    return Boolean(Office?.context?.requirements?.isSetSupported('WordApi', version));
  } catch {
    return false;
  }
}

const WORD_TOOLS: ToolDefinition[] = [
  {
    name: 'word_get_outline',
    description:
      '获取当前 Word 文档的全景大纲：所有标题段落（含 0-based 段落索引）、总段落数、表格数、批注与修订数量、当前修订模式状态。适合先快速掌握全文结构。',
    category: 'read',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {},
    },
  },
  {
    name: 'word_read_paragraphs',
    description:
      '按段落索引范围分页读取 Word 正文内容与样式名（索引从 0 开始，与 word_get_outline 及引用 [[word:p:idx]] 严格一致）。',
    category: 'read',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {
        startIndex: {
          type: 'integer',
          description: '起始段落索引（默认 0）',
        },
        count: {
          type: 'integer',
          description: '读取段落数量（默认 40，最多 100）',
        },
      },
    },
  },
  {
    name: 'word_read_selection',
    description: '读取用户在 Word 中当前鼠标选中的文本及其所在段落上下文。',
    category: 'read',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {},
    },
  },
  {
    name: 'word_search_text',
    description: '在整篇 Word 文档中检索关键词或条款短语，返回匹配片段与上下文预览。',
    category: 'read',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {
        query: {
          type: 'string',
          description: '要搜索的文本短语',
        },
        matchCase: {
          type: 'boolean',
          description: '是否区分大小写（默认 false）',
        },
      },
      required: ['query'],
    },
  },
  {
    name: 'word_read_tables',
    description: '读取文档中的原生 Word 表格内容（返回每个表格的行列数与二维文本数组）。',
    category: 'read',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {
        tableIndex: {
          type: 'integer',
          description: '可选，只读取指定 0-based 索引的表格；省略则返回全部表格（最多前 10 张）',
        },
      },
    },
  },
  {
    name: 'word_read_comments_and_revisions',
    description: '读取文档中已有的审阅批注（Comments）与修订记录（Tracked Changes）。',
    category: 'read',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {},
    },
  },
  {
    name: 'word_propose_edit',
    description:
      '以 Word 原生「修订模式（Tracked Changes 红线修改）」精准修改文档（默认开启修订，用户可逐条接受或拒绝）。支持四种操作：replace_text（精准替换子串，推荐用于条款微调）、replace_paragraph（替换整段并保留样式）、insert_after_paragraph（在指定段落后插入新段落）、replace_selection（替换当前选区）。',
    category: 'write',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {
        operation: {
          type: 'string',
          enum: [
            'replace_text',
            'replace_paragraph',
            'insert_after_paragraph',
            'replace_selection',
          ],
          description: '修改类型',
        },
        paragraphIndex: {
          type: 'integer',
          description:
            '目标段落的 0-based 索引（replace_paragraph / insert_after_paragraph 必填；replace_text 可选以缩小匹配范围）',
        },
        searchText: {
          type: 'string',
          description: '当 operation 为 replace_text 时必填：要被替换的原文精确子串',
        },
        occurrenceIndex: {
          type: 'integer',
          description: '当 replace_text 存在多处匹配时，指定第几处（0-based，默认 0）',
        },
        newText: {
          type: 'string',
          description: '替换后的新文本或插入的文本内容（多段可用换行符分隔）',
        },
        style: {
          type: 'string',
          description: '可选：插入新段落时应用的 Word 样式名，如 Heading 2、Normal',
        },
        trackChanges: {
          type: 'boolean',
          description: '是否启用 Word 原生修订模式记录红线变更（强烈建议保持默认 true）',
        },
      },
      required: ['operation', 'newText'],
    },
  },
  {
    name: 'word_add_comment',
    description: '在指定段落、关键词短语或当前选区上添加 Word 原生审阅批注（适合合同风险提示与论文审稿意见）。',
    category: 'write',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {
        commentText: {
          type: 'string',
          description: '批注正文内容',
        },
        paragraphIndex: {
          type: 'integer',
          description: '可选：锚定到指定 0-based 段落索引',
        },
        searchText: {
          type: 'string',
          description: '可选：锚定到精确匹配的短语（优先于整段，定位更精细）',
        },
        useSelection: {
          type: 'boolean',
          description: '可选：若为 true 则锚定到用户当前选区',
        },
      },
      required: ['commentText'],
    },
  },
  {
    name: 'word_insert_table',
    description: '在文档末尾或指定段落后插入一张原生 Word 表格，并自动设置首行标题加粗。',
    category: 'write',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {
        headers: {
          type: 'array',
          items: { type: 'string' },
          description: '表头列名数组',
        },
        rows: {
          type: 'array',
          items: {
            type: 'array',
            items: { type: 'string' },
          },
          description: '数据行二维字符串数组',
        },
        afterParagraphIndex: {
          type: 'integer',
          description: '可选：插入到指定 0-based 段落之后；省略则插入文档末尾',
        },
      },
      required: ['headers', 'rows'],
    },
  },
  {
    name: 'word_insert_formatted_html',
    description:
      '插入带富文本排版的 HTML 内容（如标题 <h2>、加粗 <strong>、项目符号 <ul><li>），适用于起草完整新章节并保留排版层次。',
    category: 'write',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {
        html: {
          type: 'string',
          description: '干净的语义化 HTML 片段',
        },
        location: {
          type: 'string',
          enum: ['end', 'selection', 'after_paragraph'],
          description: '插入位置（默认 end）',
        },
        paragraphIndex: {
          type: 'integer',
          description: '当 location 为 after_paragraph 时必填（0-based）',
        },
        trackChanges: {
          type: 'boolean',
          description: '是否开启原生修订模式记录插入（默认 true）',
        },
      },
      required: ['html'],
    },
  },
  {
    name: 'word_resolve_tracked_changes',
    description: '按用户明确要求批量接受（accept）或拒绝（reject）文档中的修订记录（需要 WordApi 1.7+）。',
    category: 'write',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {
        action: {
          type: 'string',
          enum: ['accept', 'reject'],
          description: '执行接受还是拒绝',
        },
        containsText: {
          type: 'string',
          description: '可选：仅处理包含该关键词的修订；留空则处理全部修订',
        },
      },
      required: ['action'],
    },
  },
  {
    name: 'word_crop_image',
    description:
      '裁剪 Word 文档中的现有图片（Windows 桌面版通过 Word COM PictureFormat.Crop 原生无损裁剪，支持嵌入式图片与浮动图片，保留画质、布局与「取消裁剪」能力）。支持自动去除四周透明/纯白/纯色空白边框（可调留白 paddingPt 与容差 tolerance），也支持手动指定四边裁剪比例。',
    category: 'write',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {
        inlineIndex: {
          type: 'integer',
          description: '可选：1-based 嵌入式图片序号（省略则优先使用当前选中的图片）',
        },
        shapeId: {
          type: 'string',
          description: '可选：浮动图片的 shapeId',
        },
        shapeName: {
          type: 'string',
          description: '可选：浮动图片名称',
        },
        mode: {
          type: 'string',
          enum: ['auto', 'manual'],
          description: '裁剪模式：auto 自动去白边/透明边（默认）；manual 手动按比例裁剪',
        },
        paddingPt: {
          type: 'number',
          description: '可选：auto 模式下保留的安全留白 (pt)，默认 6',
        },
        tolerance: {
          type: 'number',
          description: '可选：auto 模式背景色/透明度容差 (0-80)，默认 18',
        },
        bgColor: {
          type: 'string',
          description: '可选：auto 模式指定背景色（如 "#FFFFFF"），省略则自动从四角采样',
        },
        cropLeft: { type: 'number', description: '可选：manual 模式左侧裁剪比例 (0-0.49)' },
        cropTop: { type: 'number', description: '可选：manual 模式顶部裁剪比例 (0-0.49)' },
        cropRight: { type: 'number', description: '可选：manual 模式右侧裁剪比例 (0-0.49)' },
        cropBottom: { type: 'number', description: '可选：manual 模式底部裁剪比例 (0-0.49)' },
      },
    },
  },
  {
    name: 'word_edit_table',
    description:
      '编辑文档中已有的原生 Word 表格（需要 WordApi 1.3+）：支持批量修改单元格文本（set_cells，默认启用修订模式）、在开头或末尾增行/增列（add_rows / add_columns）以及删除指定行/列（delete_rows / delete_columns）。建议先调用 word_read_tables 确认 tableIndex 和行列索引。',
    category: 'write',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {
        tableIndex: {
          type: 'integer',
          description: '目标表格的 0-based 索引（与 word_read_tables 返回一致）',
        },
        action: {
          type: 'string',
          enum: ['set_cells', 'add_rows', 'add_columns', 'delete_rows', 'delete_columns'],
          description: '表格操作类型',
        },
        cells: {
          type: 'array',
          description: 'set_cells 必填：要修改的单元格列表（行列均为 0-based）',
          items: {
            type: 'object',
            properties: {
              row: { type: 'integer', description: '0-based 行索引' },
              col: { type: 'integer', description: '0-based 列索引' },
              text: { type: 'string', description: '写入的新文本' },
            },
            required: ['row', 'col', 'text'],
          },
        },
        location: {
          type: 'string',
          enum: ['start', 'end'],
          description: 'add_rows / add_columns 的插入位置（默认 end）',
        },
        count: {
          type: 'integer',
          description: '增删行数或列数（默认 1，上限 50）',
        },
        values: {
          type: 'array',
          description: '可选：add_rows / add_columns 时同时填入的二维字符串数组',
          items: {
            type: 'array',
            items: { type: 'string' },
          },
        },
        startIndex: {
          type: 'integer',
          description: 'delete_rows / delete_columns 必填：起始 0-based 行/列索引',
        },
        trackChanges: {
          type: 'boolean',
          description: 'set_cells 时是否开启原生修订模式（默认 true）',
        },
      },
      required: ['tableIndex', 'action'],
    },
  },
  {
    name: 'word_insert_image',
    description:
      '向 Word 文档插入图片（支持本轮/本对话刚生成的图片、用户上传的图片，或直接按 prompt 调用 AI 绘图后插入）。自动保持原图比例、WebP 自动转 PNG，支持插入到文档末尾、当前选区或指定段落后，并可选附带图注。',
    category: 'write',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {
        imageId: {
          type: 'string',
          description: '可选：已生成/已上传图片 ID（省略则优先使用本轮刚生成的图片）',
        },
        prompt: {
          type: 'string',
          description: '可选：若尚无图片，提供绘图提示词（中英文均可），自动生成并插入',
        },
        aspectRatio: {
          type: 'string',
          enum: ['1:1', '4:3', '3:4', '16:9', '9:16', '3:2', '2:3'],
          description: '可选：新生成图片的宽高比',
        },
        background: {
          type: 'string',
          enum: ['transparent', 'opaque'],
          description: '可选：背景模式（默认 opaque）',
        },
        location: {
          type: 'string',
          enum: ['end', 'selection', 'after_paragraph'],
          description: '插入位置（默认 end）',
        },
        paragraphIndex: {
          type: 'integer',
          description: '当 location 为 after_paragraph 时必填（0-based 段落索引）',
        },
        widthPt: {
          type: 'number',
          description: '可选：图片宽度 (pt，默认自适应不超过 420 pt)',
        },
        heightPt: {
          type: 'number',
          description: '可选：图片高度 (pt，仅填一项时自动等比缩放)',
        },
        caption: {
          type: 'string',
          description: '可选：插入在图片正下方的图注文字',
        },
      },
    },
  },
  {
    name: 'word_insert_diagram',
    description:
      '【流程图/架构图/时序图引擎】将 Mermaid 语法代码或纯净 SVG 矢量代码在本地高清渲染为 2× PNG 并插入 Word 文档（末尾、当前选区或指定段落后），可选附带居中图注。离线可用、无水印。',
    category: 'write',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {
        format: {
          type: 'string',
          enum: ['mermaid', 'svg'],
          description: '图表源码类型：mermaid（默认）或 svg',
        },
        code: {
          type: 'string',
          description: 'Mermaid 图表源码或完整 <svg>...</svg>',
        },
        theme: {
          type: 'string',
          enum: ['default', 'neutral', 'forest', 'dark'],
          description: '可选：Mermaid 主题（默认 default）',
        },
        background: {
          type: 'string',
          enum: ['white', 'transparent'],
          description: '可选：背景（默认 white）',
        },
        location: {
          type: 'string',
          enum: ['end', 'selection', 'after_paragraph'],
          description: '插入位置（默认 end）',
        },
        paragraphIndex: {
          type: 'integer',
          description: 'location=after_paragraph 时必填（0-based）',
        },
        widthPt: { type: 'number', description: '可选：宽度 (pt，默认自适应不超过 420 pt)' },
        heightPt: { type: 'number', description: '可选：高度 (pt，仅填一项自动等比)' },
        caption: { type: 'string', description: '可选：插入在图表下方的居中图注' },
      },
      required: ['code'],
    },
  },
];

async function withTrackedChanges<T>(
  context: Word.RequestContext,
  enableTracking: boolean,
  fn: () => Promise<T>,
): Promise<{ value: T; tracked: boolean }> {
  const canTrack = enableTracking && supportsWordApi('1.4');
  if (!canTrack) {
    return { value: await fn(), tracked: false };
  }

  const doc = context.document;
  doc.load('changeTrackingMode');
  await context.sync();
  const prevMode = doc.changeTrackingMode;

  const needSwitch = prevMode === Word.ChangeTrackingMode.off;
  if (needSwitch) {
    doc.changeTrackingMode = Word.ChangeTrackingMode.trackAll;
    await context.sync();
  }

  try {
    const value = await fn();
    return { value, tracked: true };
  } finally {
    if (needSwitch) {
      doc.changeTrackingMode = prevMode;
      await context.sync();
    }
  }
}

interface WordUndoSnapshot {
  kind: 'crop-com';
  inlineIndex?: number;
  shapeId?: string;
  shapeName?: string;
  fileName?: string;
  previousCrop: PptComCropState;
  label: string;
}

export class WordHostAdapter implements HostAdapter {
  readonly host = 'word' as const;
  readonly displayName = 'Word';

  private undoStack: WordUndoSnapshot[] = [];

  getUndoState(): UndoCapability {
    const top = this.undoStack[this.undoStack.length - 1];
    return top ? { canUndo: true, label: `回退 ${top.label}` } : { canUndo: false };
  }

  getUndoDepth(): number {
    return this.undoStack.length;
  }

  async undoToDepth(
    targetDepth: number,
  ): Promise<{ ok: boolean; undoneCount: number; message: string }> {
    const safeTarget = Math.max(0, Math.floor(targetDepth));
    let undoneCount = 0;
    while (this.undoStack.length > safeTarget) {
      const res = await this.undoLastMutation();
      if (!res.ok) {
        return {
          ok: false,
          undoneCount,
          message: `已回退 ${undoneCount} 步，后续回退失败：${res.message}`,
        };
      }
      undoneCount += 1;
    }
    return {
      ok: true,
      undoneCount,
      message: undoneCount > 0 ? `已回滚本轮 ${undoneCount} 步修改` : '无可回滚记录',
    };
  }

  async undoLastMutation(): Promise<{ ok: boolean; message: string }> {
    const snap = this.undoStack.pop();
    if (!snap) return { ok: false, message: '暂无可回退的 Word 图片裁剪记录' };
    const res = await cropOfficeImageComApi({
      host: 'word',
      inlineIndex: snap.inlineIndex,
      shapeId: snap.shapeId,
      shapeName: snap.shapeName,
      fileName: snap.fileName,
      restoreCrop: snap.previousCrop,
    });
    if (!res.ok) {
      return { ok: false, message: `回退裁剪失败：${res.error || 'COM 恢复失败'}` };
    }
    return { ok: true, message: `已回退 ${snap.label}` };
  }

  async detectCapabilities(): Promise<string[]> {
    const caps: string[] = ['WordApi 1.3'];
    for (const v of ['1.4', '1.5', '1.6', '1.7', '1.8']) {
      if (supportsWordApi(v)) caps.push(`WordApi ${v}`);
    }
    return caps;
  }

  async getLiveSelection(options?: { reason?: SelectionSyncReason }): Promise<SelectionQuote | null> {
    const fileName = getOfficeDocumentFileName();
    const buildVisualQuote = (
      visual: NonNullable<Awaited<ReturnType<typeof inspectOfficeVisualSelectionApi>>>,
    ): SelectionQuote => {
      const docLabel = visual.fileName || fileName;
      const pagePart =
        visual.pageNumber && visual.pageNumber > 0 ? `第 ${visual.pageNumber} 页` : '';
      const source =
        visual.shapeKind === 'inline' && visual.inlineIndex && visual.inlineIndex > 0
          ? `word:inline:${visual.inlineIndex}`
          : `word:shape:${visual.shapeId}`;
      const labelParts: string[] = [];
      if (pagePart) labelParts.push(pagePart);
      labelParts.push(visual.typeLabel);
      if (visual.shapeName && visual.shapeName.trim()) labelParts.push(visual.shapeName.trim());
      if (docLabel) labelParts.push(docLabel);

      const wPt = Math.round(visual.widthPt || 0);
      const hPt = Math.round(visual.heightPt || 0);
      const sizePart = wPt > 0 && hPt > 0 ? `（${wPt}×${hPt} pt）` : '';
      const namePart = visual.shapeName?.trim() ? ` · ${visual.shapeName.trim()}` : '';
      const lines = [
        `[Word ${visual.typeLabel}] ${pagePart || '当前页'}${namePart}${sizePart}`,
      ];
      if (visual.altText) lines.push(`替代文本：${visual.altText}`);
      if (visual.shapeKind === 'floating' && visual.shapeId) {
        lines.push(`shapeId: ${visual.shapeId}`);
      }
      return {
        source,
        label: labelParts.join(' · '),
        text: lines.join('\n'),
        kind: 'visual',
      };
    };

    // On active gesture probes (double-click / right-click), check the warm Word COM worker FIRST
    // so we bypass Word.run(), which Microsoft Word freezes during its modal right-click menu loop.
    let comChecked = false;
    if (options?.reason === 'probe') {
      comChecked = true;
      const visual = await inspectOfficeVisualSelectionApi({ host: 'word', fileName });
      if (visual) {
        return buildVisualQuote(visual);
      }
    }

    let inlinePicFallback: {
      widthPt: number;
      heightPt: number;
      altText: string;
    } | null = null;

    try {
      const textQuote = await Word.run(async (context) => {
        const sel = context.document.getSelection();
        sel.load('text');
        const inlinePics = sel.inlinePictures;
        inlinePics.load('items/width,items/height,items/altTextTitle,items/altTextDescription');
        await context.sync();

        const text = sel.text
          .replace(/\r\n/g, '\n')
          .replace(/\r/g, '\n')
          .replace(/[\u0007\u0001]/g, '')
          .trim();

        if (!text) {
          if (inlinePics.items.length > 0) {
            const p = inlinePics.items[0]!;
            const alt = [p.altTextTitle || '', p.altTextDescription || '']
              .map((s) => s.trim())
              .filter(Boolean)
              .join(' — ');
            inlinePicFallback = {
              widthPt: Number(p.width || 0),
              heightPt: Number(p.height || 0),
              altText: alt,
            };
          }
          return null;
        }

        let source = 'word:selection';
        let locationParts: string[] = [];

        try {
          const selParas = sel.paragraphs;
          selParas.load('items/text,items/style');
          const cell = sel.parentTableCellOrNullObject;
          cell.load('isNullObject,rowIndex,cellIndex');
          await context.sync();

          let firstNonEmptyIdx = selParas.items.findIndex((p) => p.text.trim().length > 0);
          if (firstNonEmptyIdx < 0) firstNonEmptyIdx = 0;
          let lastNonEmptyIdx = firstNonEmptyIdx;
          for (let i = selParas.items.length - 1; i >= firstNonEmptyIdx; i--) {
            if (selParas.items[i]!.text.trim().length > 0) {
              lastNonEmptyIdx = i;
              break;
            }
          }
          const effectiveParaCount = Math.max(1, lastNonEmptyIdx - firstNonEmptyIdx + 1);
          const anchorPara = selParas.items[firstNonEmptyIdx];

          let startParaIdx: number | null = null;
          let nearestHeading = '';

          if (anchorPara) {
            try {
              const prefixRange = context.document.body
                .getRange(Word.RangeLocation.start)
                .expandTo(anchorPara.getRange(Word.RangeLocation.content));
              const prefixParas = prefixRange.paragraphs;
              prefixParas.load('items/style,items/text');
              await context.sync();

              if (prefixParas.items.length > 0) {
                startParaIdx = prefixParas.items.length - 1;
                for (let i = startParaIdx - 1; i >= 0; i--) {
                  const p = prefixParas.items[i]!;
                  const pt = p.text.trim();
                  if (pt && /heading|标题|title/i.test(p.style)) {
                    nearestHeading = pt.length > 18 ? `${pt.slice(0, 18)}…` : pt;
                    break;
                  }
                }
              }
            } catch {
              // Selection may live outside main body story (e.g. header, footer, or text box)
            }
          }

          if (startParaIdx !== null) {
            const endParaIdx = startParaIdx + effectiveParaCount - 1;
            source =
              endParaIdx > startParaIdx
                ? `word:p:${startParaIdx}-${endParaIdx}`
                : `word:p:${startParaIdx}`;
            locationParts.push(
              endParaIdx > startParaIdx
                ? `第 ${startParaIdx + 1}-${endParaIdx + 1} 段`
                : `第 ${startParaIdx + 1} 段`,
            );
          }

          if (!cell.isNullObject) {
            locationParts.push(`表格 第${cell.rowIndex + 1}行第${cell.cellIndex + 1}列`);
          }

          if (nearestHeading) {
            locationParts.push(nearestHeading);
          }
        } catch {
          // Fallback cleanly if extended selection metadata cannot be queried
        }

        if (locationParts.length === 0) {
          locationParts = [`Word 选区 · ${text.length} 字`];
        }
        if (fileName) {
          locationParts.push(fileName);
        }

        return {
          source,
          label: locationParts.join(' · '),
          text,
          kind: 'text' as const,
        };
      });

      if (textQuote) return textQuote;
    } catch {
      // Floating shapes / charts may cause Word.run selection text read to fail; fall through to COM visual probe
    }

    // Check Word COM for inline/floating pictures, charts, SmartArt, groups, and non-text shapes
    if (!comChecked && inlinePicFallback !== null) {
      const visual = await inspectOfficeVisualSelectionApi({ host: 'word', fileName });
      if (visual) {
        return buildVisualQuote(visual);
      }
    }

    if (inlinePicFallback) {
      const fb = inlinePicFallback as { widthPt: number; heightPt: number; altText: string };
      const labelParts = ['图片'];
      if (fileName) labelParts.push(fileName);
      const wPt = Math.round(fb.widthPt);
      const hPt = Math.round(fb.heightPt);
      const sizePart = wPt > 0 && hPt > 0 ? `（${wPt}×${hPt} pt）` : '';
      const lines = [`[Word 图片] 当前选区${sizePart}`];
      if (fb.altText) lines.push(`替代文本：${fb.altText}`);
      return {
        source: 'word:inline:0',
        label: labelParts.join(' · '),
        text: lines.join('\n'),
        kind: 'visual',
      };
    }

    return null;
  }

  async captureSelectionImages(quote: SelectionQuote): Promise<AttachmentItem[]> {
    if (quote.kind !== 'visual') return [];

    const inlineMatch = /^word:inline:(\d+)$/.exec(quote.source || '');
    const shapeMatch = /^word:shape:(.+)$/.exec(quote.source || '');
    const inlineIndex = inlineMatch ? Number.parseInt(inlineMatch[1]!, 10) : 0;
    const shapeId = shapeMatch?.[1] || undefined;
    const fileName = getOfficeDocumentFileName();
    const labelNameMatch = /·\s*([^·]+?)(?:\s*·\s*[^·]+\.docx?)?$/i.exec(quote.label || '');
    const shapeName = labelNameMatch?.[1]?.trim() || undefined;

    // Tier 1: Office.js InlinePicture.getBase64ImageSrc() for currently selected inline picture
    if (inlineMatch) {
      try {
        const inlineImg = await Word.run(async (context) => {
          const sel = context.document.getSelection();
          const pics = sel.inlinePictures;
          pics.load('items/width,items/height');
          await context.sync();
          if (pics.items.length === 0) return null;
          const res = pics.items[0]!.getBase64ImageSrc();
          await context.sync();
          return stripDataUrlPrefix(res.value || '');
        });
        if (inlineImg) {
          const att = await normalizeExtractedImageToAttachment(
            { mimeType: 'image/png', dataBase64: inlineImg, fileName: 'word-inline.png' },
            `word-${sanitizeImageFileName(inlineIndex > 0 ? `inline_${inlineIndex}` : 'picture')}`,
            'att_word',
          );
          if (att) return [att];
        }
      } catch {
        // Fall through to Tier 2/3
      }
    }

    // Tier 2: OOXML word/media extraction (handles inline & floating pictures with srcRect crop)
    try {
      const base64File = await readCurrentOfficeFileBase64();
      if (base64File) {
        const extracted = await extractOfficeVisualImageApi({
          host: 'word',
          base64File,
          shapeId,
          shapeName,
          inlineIndex: inlineIndex > 0 ? inlineIndex : undefined,
        });
        if (extracted?.dataBase64) {
          const att = await normalizeExtractedImageToAttachment(
            extracted,
            `word-${sanitizeImageFileName(shapeName || extracted.fileName.replace(/\.[^.]+$/, ''))}`,
            'att_word',
          );
          if (att) return [att];
        }
      }
    } catch {
      // Fall through to Tier 3 COM EMF export
    }

    // Tier 3: Windows Word COM EnhMetaFileBits -> PNG (zero clipboard, supports floating charts/SmartArt/groups)
    const exported = await exportWordVisualComApi({
      fileName,
      shapeId,
      shapeName,
      inlineIndex: inlineIndex > 0 ? inlineIndex : undefined,
    });
    if (exported.ok && exported.dataBase64) {
      return [
        {
          id: `att_word_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`,
          name: `word-${sanitizeImageFileName(shapeName || (inlineIndex > 0 ? `inline_${inlineIndex}` : 'visual'))}.png`,
          mimeType: exported.mimeType || 'image/png',
          dataBase64: stripDataUrlPrefix(exported.dataBase64),
          sizeBytes: estimateBase64Bytes(stripDataUrlPrefix(exported.dataBase64)),
        },
      ];
    }

    console.warn('[word-bubble] 未能导出选区图形', quote.source, exported.error);
    return [];
  }

  subscribeSelectionChanged(onChange: () => void): () => void {
    return subscribeOfficeSelectionChanged(onChange);
  }

  async getContextSnapshot(): Promise<HostContextSnapshot> {
    return Word.run(async (context) => {
      const body = context.document.body;
      const selection = context.document.getSelection();
      const paragraphs = body.paragraphs;
      const tables = body.tables;

      selection.load('text');
      paragraphs.load('items/text,items/style');
      tables.load('items');

      const hasTrackApi = supportsWordApi('1.4');
      if (hasTrackApi) {
        context.document.load('changeTrackingMode');
      }
      await context.sync();

      const selText = selection.text.trim();
      const totalParas = paragraphs.items.length;
      const totalTables = tables.items.length;
      const trackingState = hasTrackApi ? String(context.document.changeTrackingMode) : 'Unknown';

      const headings = paragraphs.items
        .map((p, idx) => ({ idx, text: p.text.trim(), style: p.style }))
        .filter((p) => p.text.length > 0 && /heading|标题|title/i.test(p.style))
        .slice(0, 15);

      const badgeParts: string[] = [];
      if (selText.length > 0) {
        badgeParts.push(`已选中 ${selText.length} 字`);
      }
      badgeParts.push(`共 ${totalParas} 段`);
      if (totalTables > 0) badgeParts.push(`${totalTables} 表`);
      if (hasTrackApi) {
        badgeParts.push(
          trackingState === Word.ChangeTrackingMode.off ? '修订:关' : '修订:开',
        );
      }

      const promptLines = [
        `- 文档统计：共 ${totalParas} 个段落，${totalTables} 张表格，原生修订状态=${trackingState}`,
        selText
          ? `- 当前选中文本（${selText.length} 字）：\n"""\n${selText.slice(0, 3000)}\n"""`
          : '- 当前未选中特定文本（光标处无选区）。',
      ];
      if (headings.length > 0) {
        promptLines.push(
          `- 文档标题大纲预览：\n${headings
            .map((h) => `  [p:${h.idx}] (${h.style}) ${h.text.slice(0, 80)}`)
            .join('\n')}`,
        );
      }

      return {
        badge: badgeParts.join(' · '),
        promptContext: promptLines.join('\n'),
        selectionText: selText || undefined,
      };
    });
  }

  getSystemPromptAddon(): string {
    return [
      '你是 Word 专业文档编辑与合同审阅专家（对标 Claude for Word 体验）：',
      '1. 修改正文时优先调用 `word_propose_edit` 并保持 `trackChanges: true`，以 Word 原生红线修订（Tracked Changes）形式提交建议，让用户可逐条接受或拒绝。',
      '2. 局部改词优先用 `operation: "replace_text"`（配合 `paragraphIndex` 与精确 `searchText`），避免整段重写导致原有加粗/斜体/编号样式丢失。',
      '3. 审阅风险条款或学术批注时，可同时结合 `word_add_comment` 留评与 `word_propose_edit` 给修改案。',
      '4. **图片插图、图表与裁剪**：插入配图或 AI 生成插画时调用 `word_insert_image`；插入流程图/架构图/时序图调用 `word_insert_diagram`（支持 Mermaid / SVG）；要求裁掉 Word 图片空白边框、去白边/透明边或按比例裁剪现有图片时，直接调用 `word_crop_image`（Windows 桌面版通过 Word COM `PictureFormat.Crop` 执行原生无损裁剪，支持撤销）。',
      '5. **表格编辑**：修改文档中现有表格的单元格、增删行列时先调 `word_read_tables` 确认索引，再调用 `word_edit_table`（勿重复插入整张新表替代局部编辑）。',
      '6. 在总结和答复中请务必附带可点击段落引用，例如 `[[word:p:5|第6段]]` 或 `[[word:search:违约责任|违约条款]]`。',
    ].join('\n');
  }

  getTools(): ToolDefinition[] {
    return WORD_TOOLS;
  }

  describeActionPreview(call: ToolCallRequest): string {
    const a = call.args;
    switch (call.name) {
      case 'word_get_outline':
        return '获取 Word 文档大纲与结构统计';
      case 'word_read_paragraphs':
        return `读取段落 #${Number(a.startIndex ?? 0) + 1} 起共 ${Number(a.count ?? 40)} 段`;
      case 'word_read_selection':
        return '读取当前选中文本';
      case 'word_search_text':
        return `搜索文本「${String(a.query || '')}」`;
      case 'word_read_tables':
        return a.tableIndex !== undefined
          ? `读取第 ${Number(a.tableIndex) + 1} 张表格`
          : '读取文档表格';
      case 'word_read_comments_and_revisions':
        return '读取审阅批注与修订记录';
      case 'word_propose_edit': {
        const op = String(a.operation || '');
        const trackLabel = a.trackChanges === false ? '直接修改' : '红线修订';
        if (op === 'replace_text') {
          return `${trackLabel}：替换「${String(a.searchText || '').slice(0, 24)}」`;
        }
        if (op === 'replace_paragraph') {
          return `${trackLabel}：改写第 ${Number(a.paragraphIndex ?? 0) + 1} 段`;
        }
        if (op === 'insert_after_paragraph') {
          return `${trackLabel}：在第 ${Number(a.paragraphIndex ?? 0) + 1} 段后插入内容`;
        }
        return `${trackLabel}：替换当前选区`;
      }
      case 'word_add_comment':
        return `添加批注：${String(a.commentText || '').slice(0, 32)}`;
      case 'word_insert_table':
        return `插入 Word 表格（${Array.isArray(a.rows) ? a.rows.length : 0} 行）`;
      case 'word_insert_formatted_html':
        return '插入格式化章节内容 (HTML)';
      case 'word_resolve_tracked_changes':
        return a.action === 'accept' ? '批量接受修订记录' : '批量拒绝修订记录';
      case 'word_crop_image':
        return a.mode === 'manual' ? '按比例无损裁剪 Word 图片' : '自动裁掉 Word 图片空白边框';
      case 'word_edit_table':
        return `编辑第 ${Number(a.tableIndex ?? 0) + 1} 张 Word 表格 (${String(a.action || '')})`;
      case 'word_insert_image': {
        const target =
          a.location === 'selection'
            ? '当前选区'
            : a.location === 'after_paragraph'
              ? `第 ${Number(a.paragraphIndex ?? 0) + 1} 段后`
              : '文档末尾';
        const verb = typeof a.prompt === 'string' && a.prompt.trim() && !a.imageId ? '生成并插入图片到' : '插入图片到';
        return `${verb}${target}`;
      }
      case 'word_insert_diagram':
        return `渲染并插入 ${a.format === 'svg' ? 'SVG' : 'Mermaid'} 图表到 Word`;
      default:
        return call.name;
    }
  }

  async executeTool(
    call: ToolCallRequest,
    execContext?: ToolExecutionContext,
  ): Promise<ToolCallResult> {
    try {
      switch (call.name) {
        case 'word_get_outline':
          return await this.execGetOutline(call);
        case 'word_read_paragraphs':
          return await this.execReadParagraphs(call);
        case 'word_read_selection':
          return await this.execReadSelection(call);
        case 'word_search_text':
          return await this.execSearchText(call);
        case 'word_read_tables':
          return await this.execReadTables(call);
        case 'word_read_comments_and_revisions':
          return await this.execReadCommentsAndRevisions(call);
        case 'word_propose_edit':
          return await this.execProposeEdit(call);
        case 'word_add_comment':
          return await this.execAddComment(call);
        case 'word_insert_table':
          return await this.execInsertTable(call);
        case 'word_insert_formatted_html':
          return await this.execInsertFormattedHtml(call);
        case 'word_resolve_tracked_changes':
          return await this.execResolveTrackedChanges(call);
        case 'word_crop_image':
          return await this.execCropImage(call);
        case 'word_edit_table':
          return await this.execEditTable(call);
        case 'word_insert_image':
          return await this.execInsertImage(call, execContext);
        case 'word_insert_diagram':
          return await this.execInsertDiagram(call, execContext);
        default:
          return {
            callId: call.id,
            name: call.name,
            ok: false,
            error: `未知 Word 工具: ${call.name}`,
          };
      }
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
    if (target.host !== 'word') return;
    await Word.run(async (context) => {
      if (target.kind === 'paragraph') {
        const paragraphs = context.document.body.paragraphs;
        paragraphs.load('items');
        await context.sync();
        const para = paragraphs.items[target.index];
        if (!para) {
          throw new Error(`未找到段落索引 ${target.index}`);
        }
        para.select(Word.SelectionMode.select);
        await context.sync();
      } else if (target.kind === 'search') {
        const matches = context.document.body.search(target.query, {
          matchCase: false,
          ignorePunct: true,
        });
        matches.load('items');
        await context.sync();
        const first = matches.items[0];
        if (!first) {
          throw new Error(`文档中未找到「${target.query}」`);
        }
        first.select(Word.SelectionMode.select);
        await context.sync();
      }
    });
  }

  private async execGetOutline(call: ToolCallRequest): Promise<ToolCallResult> {
    const data = await Word.run(async (context) => {
      const body = context.document.body;
      const paragraphs = body.paragraphs;
      const tables = body.tables;
      paragraphs.load('items/text,items/style');
      tables.load('items');

      const hasComments = supportsWordApi('1.4');
      const hasTrackRead = supportsWordApi('1.6');
      const comments = hasComments ? body.getComments() : null;
      const tracked = hasTrackRead ? body.getTrackedChanges() : null;
      if (comments) comments.load('items');
      if (tracked) tracked.load('items');
      if (hasComments) context.document.load('changeTrackingMode');

      await context.sync();

      const headings = paragraphs.items
        .map((p, index) => ({ index, style: p.style, text: p.text.trim() }))
        .filter((p) => p.text.length > 0 && /heading|标题|title/i.test(p.style));

      const nonEmptyPreview = paragraphs.items
        .map((p, index) => ({ index, style: p.style, text: p.text.trim() }))
        .filter((p) => p.text.length > 0)
        .slice(0, 12)
        .map((p) => ({ index: p.index, style: p.style, snippet: p.text.slice(0, 100) }));

      return {
        totalParagraphs: paragraphs.items.length,
        totalTables: tables.items.length,
        totalComments: comments ? comments.items.length : null,
        totalTrackedChanges: tracked ? tracked.items.length : null,
        changeTrackingMode: hasComments ? String(context.document.changeTrackingMode) : null,
        headings,
        firstParagraphsPreview: headings.length === 0 ? nonEmptyPreview : undefined,
      };
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `${data.totalParagraphs} 段 · ${data.headings.length} 个标题 · ${data.totalTables} 张表`,
      output: data,
    };
  }

  private async execReadParagraphs(call: ToolCallRequest): Promise<ToolCallResult> {
    const startIndex = Math.max(0, Number(call.args.startIndex ?? 0));
    const count = Math.min(100, Math.max(1, Number(call.args.count ?? 40)));

    const data = await Word.run(async (context) => {
      const paragraphs = context.document.body.paragraphs;
      paragraphs.load('items/text,items/style,items/isListItem');
      await context.sync();

      const total = paragraphs.items.length;
      const slice = paragraphs.items.slice(startIndex, startIndex + count).map((p, offset) => ({
        index: startIndex + offset,
        style: p.style,
        isListItem: p.isListItem,
        text: p.text,
      }));

      return {
        totalParagraphs: total,
        startIndex,
        returnedCount: slice.length,
        hasMore: startIndex + slice.length < total,
        paragraphs: slice,
      };
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已读 ${data.returnedCount} 段（共 ${data.totalParagraphs} 段）`,
      output: data,
    };
  }

  private async execReadSelection(call: ToolCallRequest): Promise<ToolCallResult> {
    const data = await Word.run(async (context) => {
      const sel = context.document.getSelection();
      const selParas = sel.paragraphs;
      sel.load('text');
      selParas.load('items/text,items/style');
      await context.sync();

      return {
        selectedText: sel.text,
        paragraphCount: selParas.items.length,
        paragraphs: selParas.items.map((p) => ({ style: p.style, text: p.text })),
      };
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: data.selectedText
        ? `已读选区（${data.selectedText.length} 字）`
        : '当前无选中内容',
      output: data,
    };
  }

  private async execSearchText(call: ToolCallRequest): Promise<ToolCallResult> {
    const query = String(call.args.query || '').trim();
    if (!query) {
      return { callId: call.id, name: call.name, ok: false, error: 'query 不能为空' };
    }
    const matchCase = Boolean(call.args.matchCase);

    const data = await Word.run(async (context) => {
      const body = context.document.body;
      const allParas = body.paragraphs;
      allParas.load('items/text');
      await context.sync();

      const needle = matchCase ? query : query.toLowerCase();
      const hits: Array<{ paragraphIndex: number; snippet: string }> = [];
      allParas.items.forEach((p, idx) => {
        const hay = matchCase ? p.text : p.text.toLowerCase();
        if (hay.includes(needle)) {
          hits.push({ paragraphIndex: idx, snippet: p.text.slice(0, 260) });
        }
      });

      return {
        query,
        matchCount: hits.length,
        matches: hits.slice(0, 30),
      };
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `命中 ${data.matchCount} 个段落`,
      output: data,
    };
  }

  private async execReadTables(call: ToolCallRequest): Promise<ToolCallResult> {
    const tableIndex =
      call.args.tableIndex !== undefined ? Number(call.args.tableIndex) : undefined;

    const data = await Word.run(async (context) => {
      const tables = context.document.body.tables;
      tables.load('items/rowCount,items/values');
      await context.sync();

      const total = tables.items.length;
      const selected =
        tableIndex !== undefined
          ? tables.items[tableIndex]
            ? [{ index: tableIndex, table: tables.items[tableIndex]! }]
            : []
          : tables.items.slice(0, 10).map((table, index) => ({ index, table }));

      return {
        totalTables: total,
        tables: selected.map(({ index, table }) => ({
          index,
          rowCount: table.rowCount,
          values: table.values,
        })),
      };
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已读取 ${data.tables.length}/${data.totalTables} 张表格`,
      output: data,
    };
  }

  private async execReadCommentsAndRevisions(call: ToolCallRequest): Promise<ToolCallResult> {
    const data = await Word.run(async (context) => {
      const body = context.document.body;
      const commentList: Array<{
        author: string;
        content: string;
        resolved: boolean;
        anchoredText: string;
      }> = [];
      const revisionList: Array<{
        author: string;
        type: string;
        text: string;
        date: string;
      }> = [];

      if (supportsWordApi('1.4')) {
        const comments = body.getComments();
        comments.load('items/authorName,items/content,items/resolved');
        await context.sync();
        const ranges = comments.items.slice(0, 30).map((c) => c.getRange());
        ranges.forEach((r) => r.load('text'));
        await context.sync();
        comments.items.slice(0, 30).forEach((c, i) => {
          commentList.push({
            author: c.authorName,
            content: c.content,
            resolved: c.resolved,
            anchoredText: ranges[i]?.text || '',
          });
        });
      }

      if (supportsWordApi('1.6')) {
        const changes = body.getTrackedChanges();
        changes.load('items/author,items/type,items/text,items/date');
        await context.sync();
        changes.items.slice(0, 50).forEach((tc) => {
          revisionList.push({
            author: tc.author,
            type: String(tc.type),
            text: tc.text,
            date: tc.date ? new Date(tc.date).toISOString() : '',
          });
        });
      }

      return {
        comments: commentList,
        trackedChanges: revisionList,
      };
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `${data.comments.length} 条批注 · ${data.trackedChanges.length} 条修订`,
      output: data,
    };
  }

  private async execProposeEdit(call: ToolCallRequest): Promise<ToolCallResult> {
    const operation = String(call.args.operation || '');
    const newText = String(call.args.newText ?? '');
    const paragraphIndex =
      call.args.paragraphIndex !== undefined ? Number(call.args.paragraphIndex) : undefined;
    const searchText = call.args.searchText !== undefined ? String(call.args.searchText) : '';
    const occurrenceIndex = Math.max(0, Number(call.args.occurrenceIndex ?? 0));
    const style = call.args.style !== undefined ? String(call.args.style) : undefined;
    const trackChanges = call.args.trackChanges !== false;

    const result = await Word.run(async (context) => {
      return withTrackedChanges(context, trackChanges, async () => {
        const body = context.document.body;

        if (operation === 'replace_selection') {
          const sel = context.document.getSelection();
          sel.insertText(newText, Word.InsertLocation.replace);
          await context.sync();
          return { operation, detail: '已替换当前选区内容' };
        }

        if (operation === 'replace_text') {
          if (!searchText) {
            throw new Error('replace_text 必须提供 searchText 参数');
          }
          let scope: Word.Body | Word.Paragraph = body;
          if (paragraphIndex !== undefined) {
            const paragraphs = body.paragraphs;
            paragraphs.load('items');
            await context.sync();
            const targetPara = paragraphs.items[paragraphIndex];
            if (!targetPara) {
              throw new Error(`段落索引 ${paragraphIndex} 越界`);
            }
            scope = targetPara;
          }

          const matches = scope.search(searchText, { matchCase: false });
          matches.load('items');
          await context.sync();

          const hit = matches.items[occurrenceIndex];
          if (!hit) {
            throw new Error(`未找到精确匹配文本「${searchText}」`);
          }
          hit.insertText(newText, Word.InsertLocation.replace);
          await context.sync();
          return {
            operation,
            paragraphIndex,
            replacedText: searchText,
            newText,
          };
        }

        if (operation === 'replace_paragraph' || operation === 'insert_after_paragraph') {
          if (paragraphIndex === undefined) {
            throw new Error(`${operation} 必须提供 paragraphIndex 参数`);
          }
          const paragraphs = body.paragraphs;
          paragraphs.load('items/style');
          await context.sync();

          const targetPara = paragraphs.items[paragraphIndex];
          if (!targetPara) {
            throw new Error(`段落索引 ${paragraphIndex} 越界（共 ${paragraphs.items.length} 段）`);
          }

          if (operation === 'replace_paragraph') {
            const origStyle = targetPara.style;
            targetPara.insertText(newText, Word.InsertLocation.replace);
            if (style || origStyle) {
              targetPara.style = style || origStyle;
            }
            await context.sync();
            return { operation, paragraphIndex, style: style || origStyle };
          } else {
            const lines = newText.split(/\r?\n/).filter((l) => l.length > 0);
            let anchor: Word.Paragraph = targetPara;
            for (const line of lines) {
              anchor = anchor.insertParagraph(line, Word.InsertLocation.after);
              if (style) {
                anchor.style = style;
              }
            }
            await context.sync();
            return { operation, afterParagraphIndex: paragraphIndex, insertedParagraphs: lines.length };
          }
        }

        throw new Error(`不支持的 operation: ${operation}`);
      });
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: result.tracked ? '已以 Word 原生修订（红线）写入' : '已直接写入文档',
      output: { ...result.value, trackedChangesApplied: result.tracked },
    };
  }

  private async execAddComment(call: ToolCallRequest): Promise<ToolCallResult> {
    if (!supportsWordApi('1.4')) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: '当前 Word 版本不支持 WordApi 1.4 批注接口。',
      };
    }

    const commentText = String(call.args.commentText || '').trim();
    if (!commentText) {
      return { callId: call.id, name: call.name, ok: false, error: 'commentText 不能为空' };
    }
    const paragraphIndex =
      call.args.paragraphIndex !== undefined ? Number(call.args.paragraphIndex) : undefined;
    const searchText = call.args.searchText ? String(call.args.searchText) : '';
    const useSelection = Boolean(call.args.useSelection);

    const out = await Word.run(async (context) => {
      const body = context.document.body;
      let targetRange: Word.Range;

      if (useSelection) {
        targetRange = context.document.getSelection();
      } else if (searchText) {
        let scope: Word.Body | Word.Paragraph = body;
        if (paragraphIndex !== undefined) {
          const paras = body.paragraphs;
          paras.load('items');
          await context.sync();
          if (paras.items[paragraphIndex]) scope = paras.items[paragraphIndex]!;
        }
        const matches = scope.search(searchText, { matchCase: false });
        matches.load('items');
        await context.sync();
        if (!matches.items[0]) {
          throw new Error(`未找到批注锚点文本「${searchText}」`);
        }
        targetRange = matches.items[0];
      } else if (paragraphIndex !== undefined) {
        const paras = body.paragraphs;
        paras.load('items');
        await context.sync();
        const para = paras.items[paragraphIndex];
        if (!para) throw new Error(`段落索引 ${paragraphIndex} 越界`);
        targetRange = para.getRange();
      } else {
        targetRange = context.document.getSelection();
      }

      targetRange.insertComment(commentText);
      await context.sync();
      return { commentText, paragraphIndex, searchText: searchText || undefined };
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: '已添加 Word 原生批注',
      output: out,
    };
  }

  private async execInsertTable(call: ToolCallRequest): Promise<ToolCallResult> {
    const headers = Array.isArray(call.args.headers)
      ? call.args.headers.map((v) => String(v))
      : [];
    const rows = Array.isArray(call.args.rows)
      ? call.args.rows.map((r) => (Array.isArray(r) ? r.map((v) => String(v)) : [String(r)]))
      : [];

    if (headers.length === 0) {
      return { callId: call.id, name: call.name, ok: false, error: 'headers 不能为空' };
    }

    const colCount = headers.length;
    const normalizedRows = rows.map((r) => {
      const padded = [...r];
      while (padded.length < colCount) padded.push('');
      return padded.slice(0, colCount);
    });
    const values = [headers, ...normalizedRows];
    const afterParagraphIndex =
      call.args.afterParagraphIndex !== undefined
        ? Number(call.args.afterParagraphIndex)
        : undefined;

    await Word.run(async (context) => {
      let table: Word.Table;
      if (afterParagraphIndex !== undefined) {
        const paras = context.document.body.paragraphs;
        paras.load('items');
        await context.sync();
        const anchor = paras.items[afterParagraphIndex];
        if (!anchor) throw new Error(`段落索引 ${afterParagraphIndex} 越界`);
        table = anchor.insertTable(values.length, colCount, Word.InsertLocation.after, values);
      } else {
        table = context.document.body.insertTable(
          values.length,
          colCount,
          Word.InsertLocation.end,
          values,
        );
      }
      table.headerRowCount = 1;
      table.styleBuiltIn = Word.BuiltInStyleName.gridTable4_Accent1;
      await context.sync();
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已插入 ${values.length}×${colCount} 原生表格`,
      output: { rows: values.length, columns: colCount },
    };
  }

  private async execInsertFormattedHtml(call: ToolCallRequest): Promise<ToolCallResult> {
    const html = String(call.args.html || '');
    if (!html.trim()) {
      return { callId: call.id, name: call.name, ok: false, error: 'html 不能为空' };
    }
    const location = String(call.args.location || 'end');
    const paragraphIndex =
      call.args.paragraphIndex !== undefined ? Number(call.args.paragraphIndex) : undefined;
    const trackChanges = call.args.trackChanges !== false;

    const res = await Word.run(async (context) => {
      return withTrackedChanges(context, trackChanges, async () => {
        if (location === 'selection') {
          context.document.getSelection().insertHtml(html, Word.InsertLocation.replace);
        } else if (location === 'after_paragraph' && paragraphIndex !== undefined) {
          const paras = context.document.body.paragraphs;
          paras.load('items');
          await context.sync();
          const anchor = paras.items[paragraphIndex];
          if (!anchor) throw new Error(`段落索引 ${paragraphIndex} 越界`);
          anchor.getRange().insertHtml(html, Word.InsertLocation.after);
        } else {
          context.document.body.insertHtml(html, Word.InsertLocation.end);
        }
        await context.sync();
        return { location, paragraphIndex };
      });
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: res.tracked ? '已插入格式化内容（修订模式）' : '已插入格式化内容',
      output: { ...res.value, trackedChangesApplied: res.tracked },
    };
  }

  private async execResolveTrackedChanges(call: ToolCallRequest): Promise<ToolCallResult> {
    if (!supportsWordApi('1.7')) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: '当前 Word 版本不支持 WordApi 1.7 自动接受/拒绝修订接口，请在 Word「审阅」选项卡中操作。',
      };
    }

    const action = call.args.action === 'reject' ? 'reject' : 'accept';
    const containsText = call.args.containsText ? String(call.args.containsText) : '';

    const count = await Word.run(async (context) => {
      const changes = context.document.body.getTrackedChanges();
      changes.load('items/text');
      await context.sync();

      let handled = 0;
      for (const tc of changes.items) {
        if (containsText && !tc.text.includes(containsText)) continue;
        if (action === 'accept') {
          tc.accept();
        } else {
          tc.reject();
        }
        handled++;
      }
      await context.sync();
      return handled;
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已${action === 'accept' ? '接受' : '拒绝'} ${count} 条修订`,
      output: { action, handledCount: count },
    };
  }

  private async execEditTable(call: ToolCallRequest): Promise<ToolCallResult> {
    if (!supportsWordApi('1.3')) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: '当前 Word 版本不支持 WordApi 1.3 表格编辑接口。',
      };
    }

    const tableIndex = Math.floor(Number(call.args.tableIndex));
    if (!Number.isFinite(tableIndex) || tableIndex < 0) {
      return { callId: call.id, name: call.name, ok: false, error: 'tableIndex 必须是 >= 0 的整数' };
    }
    const action = String(call.args.action || '');
    const trackChanges = call.args.trackChanges !== false;

    const result = await Word.run(async (context) => {
      const tables = context.document.body.tables;
      tables.load('items/rowCount');
      await context.sync();
      const table = tables.items[tableIndex];
      if (!table) {
        throw new Error(`表格索引 ${tableIndex} 越界（共 ${tables.items.length} 张表格）`);
      }

      if (action === 'set_cells') {
        const rawCells = Array.isArray(call.args.cells) ? call.args.cells : [];
        if (rawCells.length === 0) {
          throw new Error('set_cells 必须提供非空 cells 数组');
        }
        table.load('values,rowCount');
        await context.sync();
        const existingValues = table.values || [];
        const trackedRes = await withTrackedChanges(context, trackChanges, async () => {
          let updated = 0;
          for (const item of rawCells) {
            const c = item as { row?: number; col?: number; text?: unknown };
            const r = Math.floor(Number(c.row));
            const col = Math.floor(Number(c.col));
            if (!Number.isFinite(r) || !Number.isFinite(col) || r < 0 || col < 0) {
              throw new Error(`单元格索引无效：row=${c.row}, col=${c.col}`);
            }
            if (r >= table.rowCount) {
              throw new Error(`行索引 ${r} 越界（共 ${table.rowCount} 行）`);
            }
            const colCount = existingValues[r]?.length ?? 0;
            if (colCount > 0 && col >= colCount) {
              throw new Error(`第 ${r} 行列索引 ${col} 越界（共 ${colCount} 列）`);
            }
            const cell = table.getCell(r, col);
            cell.body.insertText(String(c.text ?? ''), Word.InsertLocation.replace);
            updated += 1;
          }
          await context.sync();
          return updated;
        });
        return {
          summary: `已更新第 ${tableIndex + 1} 张表格的 ${trackedRes.value} 个单元格${trackedRes.tracked ? '（修订模式）' : ''}`,
          output: { tableIndex, action, updatedCells: trackedRes.value, trackedChangesApplied: trackedRes.tracked },
        };
      }

      if (action === 'add_rows' || action === 'add_columns') {
        const loc = call.args.location === 'start' ? Word.InsertLocation.start : Word.InsertLocation.end;
        const count = Math.max(1, Math.min(50, Math.floor(Number(call.args.count ?? 1))));
        const rawVals = Array.isArray(call.args.values)
          ? (call.args.values as unknown[][]).map((row) =>
              Array.isArray(row) ? row.map((v) => String(v ?? '')) : [String(row ?? '')],
            )
          : undefined;
        table.load('values,rowCount');
        await context.sync();
        const existingCols = table.values?.[0]?.length ?? 0;

        if (action === 'add_rows') {
          const normalized =
            rawVals && rawVals.length > 0
              ? rawVals.slice(0, count).map((r) => {
                  const padded = [...r];
                  if (existingCols > 0) {
                    while (padded.length < existingCols) padded.push('');
                    return padded.slice(0, existingCols);
                  }
                  return padded;
                })
              : undefined;
          table.addRows(loc, count, normalized);
          await context.sync();
          return {
            summary: `已在第 ${tableIndex + 1} 张表格${loc === Word.InsertLocation.start ? '开头' : '末尾'}新增 ${count} 行`,
            output: { tableIndex, action, location: loc, count },
          };
        } else {
          const normalized =
            rawVals && rawVals.length > 0
              ? rawVals.slice(0, table.rowCount).map((r) => {
                  const padded = [...r];
                  while (padded.length < count) padded.push('');
                  return padded.slice(0, count);
                })
              : undefined;
          table.addColumns(loc, count, normalized);
          await context.sync();
          return {
            summary: `已在第 ${tableIndex + 1} 张表格${loc === Word.InsertLocation.start ? '开头' : '末尾'}新增 ${count} 列`,
            output: { tableIndex, action, location: loc, count },
          };
        }
      }

      if (action === 'delete_rows' || action === 'delete_columns') {
        const startIndex = Math.floor(Number(call.args.startIndex));
        if (!Number.isFinite(startIndex) || startIndex < 0) {
          throw new Error(`${action} 必须提供 >= 0 的 startIndex`);
        }
        const count = Math.max(1, Math.min(50, Math.floor(Number(call.args.count ?? 1))));
        table.load('values,rowCount');
        await context.sync();

        if (action === 'delete_rows') {
          if (startIndex >= table.rowCount) {
            throw new Error(`startIndex ${startIndex} 越界（共 ${table.rowCount} 行）`);
          }
          table.deleteRows(startIndex, count);
          await context.sync();
          return {
            summary: `已删除第 ${tableIndex + 1} 张表格自第 ${startIndex + 1} 行起的 ${count} 行`,
            output: { tableIndex, action, startIndex, count },
          };
        } else {
          const colCount = table.values?.[0]?.length ?? 0;
          if (colCount > 0 && startIndex >= colCount) {
            throw new Error(`startIndex ${startIndex} 越界（共 ${colCount} 列）`);
          }
          table.deleteColumns(startIndex, count);
          await context.sync();
          return {
            summary: `已删除第 ${tableIndex + 1} 张表格自第 ${startIndex + 1} 列起的 ${count} 列`,
            output: { tableIndex, action, startIndex, count },
          };
        }
      }

      throw new Error(`不支持的表格操作: ${action}`);
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: result.summary,
      output: result.output,
    };
  }

  private async execInsertImage(
    call: ToolCallRequest,
    execContext?: ToolExecutionContext,
  ): Promise<ToolCallResult> {
    const requestedImageId =
      typeof call.args.imageId === 'string' && call.args.imageId.trim()
        ? call.args.imageId.trim()
        : undefined;
    const prompt =
      typeof call.args.prompt === 'string' && call.args.prompt.trim()
        ? call.args.prompt.trim()
        : undefined;
    const aspectRatio =
      typeof call.args.aspectRatio === 'string' && call.args.aspectRatio.trim()
        ? call.args.aspectRatio.trim()
        : undefined;
    const background =
      call.args.background === 'transparent' || call.args.background === 'opaque'
        ? call.args.background
        : undefined;

    let image: GeneratedImageItem | undefined;
    let generatedNow = false;
    if (requestedImageId) {
      image = execContext?.resolveImage(requestedImageId);
      if (!image) {
        return {
          callId: call.id,
          name: call.name,
          ok: false,
          error: `未找到 imageId「${requestedImageId}」对应的图片。`,
        };
      }
    } else {
      image = execContext?.getUninsertedTurnImage();
      if (!image && prompt) {
        const res = await generateImageApi({
          prompt,
          providerId: execContext?.providerId,
          model: execContext?.model,
          aspectRatio,
          background,
        });
        image = res.image;
        generatedNow = true;
        execContext?.registerGeneratedImage(image);
      } else if (!image) {
        image = execContext?.resolveImage(undefined);
      }
    }

    if (!image) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: '没有可插入的图片。请先生成/上传图片，或在调用 word_insert_image 时提供 prompt 参数。',
      };
    }

    let base64 = stripDataUrlPrefix(image.dataBase64);
    let mimeType = (image.mimeType || 'image/png').toLowerCase();
    let naturalWidth = 1024;
    let naturalHeight = 1024;

    const loaded = await loadHtmlImage(`data:${mimeType};base64,${base64}`);
    if (loaded && loaded.naturalWidth > 0 && loaded.naturalHeight > 0) {
      naturalWidth = loaded.naturalWidth;
      naturalHeight = loaded.naturalHeight;
    }

    // Word insertInlinePictureFromBase64 supports PNG/JPEG reliably; convert WebP/others to PNG
    if (mimeType !== 'image/png' && mimeType !== 'image/jpeg' && mimeType !== 'image/jpg') {
      const converted = await cropImageRegionToPng(
        base64,
        mimeType,
        { left: 0, top: 0, right: 0, bottom: 0 },
        0,
        1920,
      );
      if (converted) {
        base64 = converted.dataBase64;
        mimeType = converted.mimeType;
      }
    }

    const reqW =
      typeof call.args.widthPt === 'number' && Number.isFinite(call.args.widthPt) && call.args.widthPt > 0
        ? call.args.widthPt
        : undefined;
    const reqH =
      typeof call.args.heightPt === 'number' && Number.isFinite(call.args.heightPt) && call.args.heightPt > 0
        ? call.args.heightPt
        : undefined;
    const ratio = naturalHeight > 0 ? naturalWidth / naturalHeight : 1;
    let targetW: number;
    let targetH: number;
    if (reqW !== undefined && reqH !== undefined) {
      targetW = reqW;
      targetH = reqH;
    } else if (reqW !== undefined) {
      targetW = reqW;
      targetH = Math.round((reqW / ratio) * 10) / 10;
    } else if (reqH !== undefined) {
      targetH = reqH;
      targetW = Math.round(reqH * ratio * 10) / 10;
    } else {
      targetW = Math.min(420, Math.max(120, Math.round(naturalWidth * 0.75)));
      targetH = Math.round((targetW / ratio) * 10) / 10;
    }

    const location = String(call.args.location || 'end');
    const paragraphIndex =
      call.args.paragraphIndex !== undefined ? Math.floor(Number(call.args.paragraphIndex)) : undefined;
    const caption = typeof call.args.caption === 'string' ? call.args.caption.trim() : '';

    await Word.run(async (context) => {
      let pic: Word.InlinePicture;
      let anchorPara: Word.Paragraph | null = null;

      if (location === 'selection') {
        pic = context.document.getSelection().insertInlinePictureFromBase64(base64, Word.InsertLocation.replace);
      } else if (location === 'after_paragraph' && paragraphIndex !== undefined) {
        const paras = context.document.body.paragraphs;
        paras.load('items');
        await context.sync();
        const targetPara = paras.items[paragraphIndex];
        if (!targetPara) throw new Error(`段落索引 ${paragraphIndex} 越界（共 ${paras.items.length} 段）`);
        anchorPara = targetPara.insertParagraph('', Word.InsertLocation.after);
        pic = anchorPara.insertInlinePictureFromBase64(base64, Word.InsertLocation.start);
      } else {
        anchorPara = context.document.body.insertParagraph('', Word.InsertLocation.end);
        pic = anchorPara.insertInlinePictureFromBase64(base64, Word.InsertLocation.start);
      }

      pic.width = targetW;
      pic.height = targetH;
      if (anchorPara && caption) {
        anchorPara.alignment = Word.Alignment.centered;
        const capPara = anchorPara.insertParagraph(caption, Word.InsertLocation.after);
        capPara.alignment = Word.Alignment.centered;
        capPara.font.size = 10;
        capPara.font.italic = true;
      }
      await context.sync();
    });

    execContext?.markImageInserted(image.id);
    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已${generatedNow ? '生成并' : ''}插入图片到 Word（${Math.round(targetW)}×${Math.round(targetH)} pt）`,
      output: {
        imageId: image.id,
        mimeType,
        generatedNow,
        location,
        paragraphIndex,
        widthPt: targetW,
        heightPt: targetH,
        caption: caption || undefined,
      },
    };
  }

  private async execInsertDiagram(
    call: ToolCallRequest,
    execContext?: ToolExecutionContext,
  ): Promise<ToolCallResult> {
    const code = String(call.args.code || '').trim();
    if (!code) {
      return { callId: call.id, name: call.name, ok: false, error: '图表 code 不能为空' };
    }
    const format: 'mermaid' | 'svg' = call.args.format === 'svg' ? 'svg' : 'mermaid';
    const theme =
      call.args.theme === 'neutral' || call.args.theme === 'forest' || call.args.theme === 'dark'
        ? call.args.theme
        : 'default';
    const background: 'white' | 'transparent' =
      call.args.background === 'transparent' ? 'transparent' : 'white';

    const rendered = await renderDiagramToPng({ format, code, theme, background, scale: 2 });
    const imageItem: GeneratedImageItem = {
      id: `diag_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`,
      mimeType: rendered.mimeType,
      dataBase64: rendered.dataBase64,
      prompt: `${format.toUpperCase()} 图表`,
      sizeBytes: estimateBase64Bytes(rendered.dataBase64),
    };
    execContext?.registerGeneratedImage(imageItem);

    const reqW =
      typeof call.args.widthPt === 'number' && Number.isFinite(call.args.widthPt) && call.args.widthPt > 0
        ? call.args.widthPt
        : undefined;
    const reqH =
      typeof call.args.heightPt === 'number' && Number.isFinite(call.args.heightPt) && call.args.heightPt > 0
        ? call.args.heightPt
        : undefined;
    const ratio = rendered.heightPx > 0 ? rendered.widthPx / rendered.heightPx : 1;
    let targetW: number;
    let targetH: number;
    if (reqW !== undefined && reqH !== undefined) {
      targetW = reqW;
      targetH = reqH;
    } else if (reqW !== undefined) {
      targetW = reqW;
      targetH = Math.round((reqW / ratio) * 10) / 10;
    } else if (reqH !== undefined) {
      targetH = reqH;
      targetW = Math.round(reqH * ratio * 10) / 10;
    } else {
      targetW = Math.min(420, Math.max(180, Math.round(rendered.widthPx * 0.45)));
      targetH = Math.round((targetW / ratio) * 10) / 10;
    }

    const location = String(call.args.location || 'end');
    const paragraphIndex =
      call.args.paragraphIndex !== undefined ? Math.floor(Number(call.args.paragraphIndex)) : undefined;
    const caption = typeof call.args.caption === 'string' ? call.args.caption.trim() : '';

    await Word.run(async (context) => {
      let pic: Word.InlinePicture;
      let anchorPara: Word.Paragraph | null = null;
      if (location === 'selection') {
        pic = context.document.getSelection().insertInlinePictureFromBase64(rendered.dataBase64, Word.InsertLocation.replace);
      } else if (location === 'after_paragraph' && paragraphIndex !== undefined) {
        const paras = context.document.body.paragraphs;
        paras.load('items');
        await context.sync();
        const targetPara = paras.items[paragraphIndex];
        if (!targetPara) throw new Error(`段落索引 ${paragraphIndex} 越界（共 ${paras.items.length} 段）`);
        anchorPara = targetPara.insertParagraph('', Word.InsertLocation.after);
        pic = anchorPara.insertInlinePictureFromBase64(rendered.dataBase64, Word.InsertLocation.start);
      } else {
        anchorPara = context.document.body.insertParagraph('', Word.InsertLocation.end);
        pic = anchorPara.insertInlinePictureFromBase64(rendered.dataBase64, Word.InsertLocation.start);
      }

      pic.width = targetW;
      pic.height = targetH;
      if (anchorPara && caption) {
        anchorPara.alignment = Word.Alignment.centered;
        const capPara = anchorPara.insertParagraph(caption, Word.InsertLocation.after);
        capPara.alignment = Word.Alignment.centered;
        capPara.font.size = 10;
        capPara.font.italic = true;
      }
      await context.sync();
    });

    execContext?.markImageInserted(imageItem.id);
    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已渲染 ${format.toUpperCase()} 图表并插入 Word（${Math.round(targetW)}×${Math.round(targetH)} pt）`,
      output: {
        imageId: imageItem.id,
        format,
        widthPx: rendered.widthPx,
        heightPx: rendered.heightPx,
        widthPt: targetW,
        heightPt: targetH,
        location,
        caption: caption || undefined,
      },
    };
  }

  private async execCropImage(call: ToolCallRequest): Promise<ToolCallResult> {
    const fileName = getOfficeDocumentFileName();
    let inlineIndex =
      typeof call.args.inlineIndex === 'number' && Number.isFinite(call.args.inlineIndex)
        ? Math.floor(call.args.inlineIndex)
        : undefined;
    let shapeId =
      typeof call.args.shapeId === 'string' && call.args.shapeId.trim()
        ? call.args.shapeId.trim()
        : undefined;
    let shapeName =
      typeof call.args.shapeName === 'string' && call.args.shapeName.trim()
        ? call.args.shapeName.trim()
        : undefined;
    const mode = call.args.mode === 'manual' ? 'manual' : 'auto';
    const paddingPt =
      typeof call.args.paddingPt === 'number' && Number.isFinite(call.args.paddingPt)
        ? call.args.paddingPt
        : 6;
    const tolerance =
      typeof call.args.tolerance === 'number' && Number.isFinite(call.args.tolerance)
        ? call.args.tolerance
        : 18;
    const bgColor =
      typeof call.args.bgColor === 'string' && call.args.bgColor.trim()
        ? call.args.bgColor.trim()
        : undefined;

    let widthPt = 0;
    let heightPt = 0;
    if (!inlineIndex && !shapeId && !shapeName) {
      const visual = await inspectOfficeVisualSelectionApi({ host: 'word', fileName });
      if (!visual) {
        return {
          callId: call.id,
          name: call.name,
          ok: false,
          error: '未检测到选中的 Word 图片，请先选中图片或传入 inlineIndex / shapeId / shapeName。',
        };
      }
      if (visual.shapeKind === 'inline' && visual.inlineIndex && visual.inlineIndex > 0) {
        inlineIndex = visual.inlineIndex;
      } else {
        shapeId = visual.shapeId;
        shapeName = visual.shapeName;
      }
      widthPt = visual.widthPt || 0;
      heightPt = visual.heightPt || 0;
    }

    let crop: { left: number; top: number; right: number; bottom: number };
    let detectedBg: string | undefined;

    if (mode === 'manual') {
      const clamp = (v: unknown) => {
        const n = Number(v ?? 0);
        return Number.isFinite(n) ? Math.max(0, Math.min(0.49, n)) : 0;
      };
      crop = {
        left: clamp(call.args.cropLeft),
        top: clamp(call.args.cropTop),
        right: clamp(call.args.cropRight),
        bottom: clamp(call.args.cropBottom),
      };
      if (crop.left + crop.right >= 0.95 || crop.top + crop.bottom >= 0.95) {
        return { callId: call.id, name: call.name, ok: false, error: '相对两边裁剪之和须小于 0.95。' };
      }
    } else {
      let scanImg: { mimeType: string; dataBase64: string } | null = null;
      try {
        const base64File = await readCurrentOfficeFileBase64();
        if (base64File) {
          const extracted = await extractOfficeVisualImageApi({
            host: 'word',
            base64File,
            shapeId,
            shapeName,
            inlineIndex,
          });
          if (extracted?.dataBase64) {
            if (extracted.crop) {
              scanImg = await cropImageRegionToPng(
                stripDataUrlPrefix(extracted.dataBase64),
                extracted.mimeType,
                extracted.crop,
                0,
                1600,
              );
            } else {
              scanImg = {
                mimeType: extracted.mimeType,
                dataBase64: stripDataUrlPrefix(extracted.dataBase64),
              };
            }
          }
        }
      } catch {
        scanImg = null;
      }

      if (!scanImg) {
        const sourceKey = inlineIndex ? `word:inline:${inlineIndex}` : `word:shape:${shapeId || ''}`;
        const captured = await this.captureSelectionImages({
          source: sourceKey,
          label: shapeName || '图片',
          text: shapeName || '图片',
          kind: 'visual',
        });
        if (captured[0]?.dataBase64) {
          scanImg = { mimeType: captured[0].mimeType, dataBase64: captured[0].dataBase64 };
        }
      }

      if (!scanImg) {
        return {
          callId: call.id,
          name: call.name,
          ok: false,
          error: '未能读取目标 Word 图片像素，请改用 mode: "manual" 指定四边比例。',
        };
      }

      const detected = await detectBlankBorderTrim(scanImg.dataBase64, scanImg.mimeType, {
        shapeWidthPt: widthPt,
        shapeHeightPt: heightPt,
        paddingPt,
        tolerance,
        bgColor,
      });
      if (!detected.ok) {
        return { callId: call.id, name: call.name, ok: false, error: detected.reason };
      }
      crop = detected.crop;
      detectedBg = detected.detectedBg;
      if (crop.left < 0.005 && crop.top < 0.005 && crop.right < 0.005 && crop.bottom < 0.005) {
        return {
          callId: call.id,
          name: call.name,
          ok: true,
          summary: `目标图片四周无明显空白边框（检测背景：${detectedBg}），未做裁剪。`,
          output: { crop, detectedBg, unchanged: true },
        };
      }
    }

    const res = await cropOfficeImageComApi({
      host: 'word',
      fileName,
      inlineIndex,
      shapeId,
      shapeName,
      crop,
    });
    if (!res.ok || !res.previousCrop) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: `Word 无损 COM 裁剪失败：${res.error || '未知错误'}`,
      };
    }

    const label = `裁剪 Word 图片 (${res.shapeName || shapeName || shapeId || `inline_${inlineIndex}`})`;
    this.undoStack.push({
      kind: 'crop-com',
      inlineIndex: res.isInline ? inlineIndex : undefined,
      shapeId: res.isInline ? undefined : res.shapeId || shapeId,
      shapeName: res.isInline ? undefined : res.shapeName || shapeName,
      fileName,
      previousCrop: res.previousCrop,
      label,
    });

    const pct = (v: number) => `${(v * 100).toFixed(1)}%`;
    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已无损裁剪 Word 图片（左 ${pct(crop.left)}、上 ${pct(crop.top)}、右 ${pct(crop.right)}、下 ${pct(crop.bottom)}${detectedBg ? `，背景 ${detectedBg}` : ''}）`,
      output: {
        method: 'com-lossless',
        isInline: res.isInline,
        shapeId: res.shapeId,
        shapeName: res.shapeName,
        crop,
        detectedBg,
        previousCrop: res.previousCrop,
        appliedCrop: res.appliedCrop,
      },
    };
  }
}
