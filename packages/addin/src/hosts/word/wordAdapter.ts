import {
  buildUniqueSearchAnchor,
  computeFineGrainedDiff,
  containsUnsafeWordFindChar,
  escapeWordFindLiteral,
  type AttachmentItem,
  type CitationTarget,
  type GeneratedImageItem,
  type SelectionSyncReason,
  type TextDiffHunk,
  type ToolCallRequest,
  type ToolCallResult,
  type ToolDefinition,
} from '@gemini-office/shared';
import {
  cropOfficeImageComApi,
  exportWordVisualComApi,
  extractOfficeVisualImageApi,
  formatWordTableComApi,
  generateImageApi,
  inspectOfficeVisualSelectionApi,
  inspectWordTablesComApi,
  type PptComCropState,
  type WordTableAutoFitMode,
  type WordTableFormatComApiRequest,
  type WordTableLayoutSnapshot,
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

function supportsWordApiDesktop(version: string): boolean {
  try {
    return Boolean(Office?.context?.requirements?.isSetSupported('WordApiDesktop', version));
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
    description:
      '读取文档中的原生 Word 表格内容与排版几何信息（返回每个表格的行列数、二维文本数组，以及列宽、表宽、页面可用宽度、单元格边距、是否含合并单元格、原生数学公式 OMML 数量、单元格缩进与当前换行单元格诊断）。',
    category: 'read',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {
        tableIndex: {
          type: 'integer',
          description: '可选，只读取指定 0-based 索引的表格；省略则返回全部表格（最多前 10 张）',
        },
        includeLayout: {
          type: 'boolean',
          description: '可选：是否附带列宽、边距、页面可用宽度与换行单元格等排版诊断（默认 true）',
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
      '以 Word 原生「修订模式（Tracked Changes 红线修改）」精准修改文档（默认开启修订，用户可逐条接受或拒绝）。仅修改句中个别字词时，强烈优先使用 replace_text 并仅传入需要修改的最小精确词组（如有歧义只附带前后 2–4 字上下文），不要为改几个字重写整段或传整句。即使传入较长句子、段落或选区，工具也会自动计算字/词级最小 Diff，仅对差异字词生成红线修订并完整保留其余文字与格式。',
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
          description:
            '当 operation 为 replace_text 时必填：要被替换的原文精确子串。请尽量只截取需要修改的最小字词（或带 2–4 字消歧上下文），避免传入整句。',
        },
        occurrenceIndex: {
          type: 'integer',
          description: '当 replace_text 存在多处匹配时，指定第几处（0-based，默认 0）',
        },
        newText: {
          type: 'string',
          description: '替换后的新文本或插入的文本内容（与 searchText 范围严格对应；多段可用换行符分隔）',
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
    name: 'word_format_table',
    description:
      '原位调整文档中现有原生 Word 表格的排版与几何布局：支持调整列宽（pt 或百分比/部分列）、单元格边距（上下左右 padding，调紧可缩小列间距释放横向空间）、单元格间距、智能单行自适应（autoFit="fit_single_line"，按 Word 原生排版引擎自动按含公式的真实内容宽度分配列宽并尽量让每行内容在一行内显示）、内容/窗口自适应、固定列宽、平均分布列宽、表格总宽、对齐方式、行高、清除单元格段落缩进以及可选统一字号。全程只修改排版属性，绝不覆盖单元格正文，100% 保留 Word 原生数学公式（OMML）、合并单元格、上下标、加粗斜体与批注，并支持一键撤销。',
    category: 'write',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {
        tableIndex: {
          type: 'integer',
          description: '目标表格的 0-based 索引（与 word_read_tables 返回一致；省略则自动定位当前光标所在表格或唯一表格）',
        },
        autoFit: {
          type: 'string',
          enum: ['fit_single_line', 'content', 'window', 'fixed', 'distribute'],
          description:
            '自动调整策略：fit_single_line（推荐用于「调列间距/尽量每行都在一行上」，自动按含公式的实际内容自适应并适当收紧左右边距、铺满版心）；content（根据内容调整）；window（根据窗口调整）；fixed（锁定固定列宽）；distribute（平均分布各列）',
        },
        fillPageWidth: {
          type: 'boolean',
          description: '可选：autoFit="fit_single_line" 且所有行已不换行时，是否把剩余版心宽度优雅分配给各列（默认 true）',
        },
        columnWidthsPt: {
          type: 'array',
          items: { type: 'number' },
          description: '可选：按列显式指定精确列宽数组（单位 pt，从第 0 列起；会锁定固定列宽并兼容合并单元格）',
        },
        columnWidthPercents: {
          type: 'array',
          items: { type: 'number' },
          description: '可选：按比例/百分比指定各列宽度（如 [28, 14, 14, 14, 15, 15]，自动按目标表宽或页面可用宽度换算）',
        },
        columns: {
          type: 'array',
          description: '可选：仅微调指定列的宽度或水平对齐（0-based index）',
          items: {
            type: 'object',
            properties: {
              index: { type: 'integer', description: '0-based 列索引' },
              widthPt: { type: 'number', description: '该列目标宽度 (pt)' },
              widthPercent: { type: 'number', description: '该列目标宽度占比 (%)' },
              horizontalAlignment: {
                type: 'string',
                enum: ['Left', 'Centered', 'Right', 'Justified'],
                description: '可选：该列单元格文字水平对齐',
              },
            },
            required: ['index'],
          },
        },
        tableWidthPt: {
          type: 'number',
          description: '可选：表格目标总宽 (pt)',
        },
        tableWidthPercent: {
          type: 'number',
          description: '可选：表格目标总宽占页面可用宽度的百分比（如 100）',
        },
        cellPadding: {
          type: 'object',
          description: '可选：单元格内边距 (pt，Word 默认左右为 5.4pt，设为 1.5–2.5pt 可显著缩小列间距并减少换行)',
          properties: {
            top: { type: 'number', description: '上边距 (pt)' },
            bottom: { type: 'number', description: '下边距 (pt)' },
            left: { type: 'number', description: '左边距 (pt)' },
            right: { type: 'number', description: '右边距 (pt)' },
          },
        },
        cellSpacingPt: {
          type: 'number',
          description: '可选：单元格之间的额外间隙 (pt，通常为 0)',
        },
        alignment: {
          type: 'string',
          enum: ['Left', 'Centered', 'Right'],
          description: '可选：整张表格在页面中的水平对齐方式',
        },
        horizontalAlignment: {
          type: 'string',
          enum: ['Left', 'Centered', 'Right', 'Justified'],
          description: '可选：表格所有单元格内容的水平对齐方式',
        },
        verticalAlignment: {
          type: 'string',
          enum: ['Top', 'Center', 'Bottom'],
          description: '可选：表格所有单元格内容的垂直对齐方式',
        },
        rowHeightPt: {
          type: 'number',
          description: '可选：统一设置行高 (pt)',
        },
        rowHeightRule: {
          type: 'string',
          enum: ['Auto', 'AtLeast', 'Exactly'],
          description: '可选：行高规则（配合 rowHeightPt，默认 AtLeast）',
        },
        fontSizePt: {
          type: 'number',
          description: '可选：仅在确实需要压缩字号以装入单行或用户明确要求时指定统一字号 (pt，兼容 Word 原生公式缩放)',
        },
        clearCellIndents: {
          type: 'boolean',
          description: '可选：清除单元格内段落继承的首行缩进/左右缩进（中文文档常因正文首行缩进 2 字符导致表格莫名换行）',
        },
        headerRowRepeat: {
          type: 'boolean',
          description: '可选：跨页时是否在每页顶端重复标题行',
        },
        allowBreakAcrossPages: {
          type: 'boolean',
          description: '可选：是否允许单行跨页断行',
        },
      },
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

const MAX_INLINE_DIFF_HUNKS = 24;
const MAX_SAFE_WORD_SEARCH_LEN = 220;

interface AppliedDiffResult {
  applied: boolean;
  unchanged: boolean;
  fineGrained: boolean;
  method: 'noop' | 'diff-offsets' | 'diff-search' | 'trimmed-span' | 'whole-replace';
  editCount: number;
  edits: Array<{ kind: 'insert' | 'delete' | 'replace'; old?: string; new?: string }>;
}

function summarizeHunks(
  hunks: TextDiffHunk[],
): Array<{ kind: 'insert' | 'delete' | 'replace'; old?: string; new?: string }> {
  return hunks.slice(0, 20).map((h) => ({
    kind: h.kind,
    ...(h.oldText ? { old: h.oldText } : {}),
    ...(h.newText ? { new: h.newText } : {}),
  }));
}

function stepLeftUtf16(text: string, index: number): number {
  if (index <= 0) return 0;
  const prev = index - 1;
  const c = text.charCodeAt(prev);
  if (prev > 0 && c >= 0xdc00 && c <= 0xdfff) {
    const lead = text.charCodeAt(prev - 1);
    if (lead >= 0xd800 && lead <= 0xdbff) return prev - 1;
  }
  return prev;
}

function stepRightUtf16(text: string, index: number): number {
  if (index >= text.length) return text.length;
  const c = text.charCodeAt(index);
  if (c >= 0xd800 && c <= 0xdbff && index + 1 < text.length) {
    const trail = text.charCodeAt(index + 1);
    if (trail >= 0xdc00 && trail <= 0xdfff) return index + 2;
  }
  return index + 1;
}

function findNonOverlappingIndexInText(
  haystack: string,
  needle: string,
  occurrenceIndex: number,
  matchCase: boolean,
): number {
  const hay = matchCase ? haystack : haystack.toLowerCase();
  const sub = matchCase ? needle : needle.toLowerCase();
  if (!sub) return -1;
  let pos = 0;
  let foundCount = 0;
  while (pos <= hay.length - sub.length) {
    const idx = hay.indexOf(sub, pos);
    if (idx < 0) return -1;
    if (foundCount === occurrenceIndex) return idx;
    pos = idx + sub.length;
    foundCount += 1;
  }
  return -1;
}

async function applyFineGrainedTextEdit(
  context: Word.RequestContext,
  targetRange: Word.Range,
  newTextRaw: string,
): Promise<AppliedDiffResult> {
  const hasDesktop14 = supportsWordApiDesktop('1.4');
  targetRange.load(hasDesktop14 ? 'text,start,end' : 'text');
  await context.sync();

  const rawOldText = targetRange.text;
  const normalizedNew = newTextRaw.replace(/\r\n/g, '\n');
  const trimmedTrailingCr =
    rawOldText.endsWith('\r') && !normalizedNew.endsWith('\r') && !normalizedNew.endsWith('\n');
  const oldText = trimmedTrailingCr ? rawOldText.slice(0, -1) : rawOldText;

  const diff = computeFineGrainedDiff(oldText, normalizedNew);
  if (diff.unchanged) {
    return {
      applied: false,
      unchanged: true,
      fineGrained: false,
      method: 'noop',
      editCount: 0,
      edits: [],
    };
  }

  // If line breaks differ structurally (multi-paragraph edit inside a single range), replace directly.
  const hasLineBreakChange =
    /[\r\n]/.test(oldText) || /[\r\n]/.test(normalizedNew);

  const wholeReplaceFallback = async (): Promise<AppliedDiffResult> => {
    if (trimmedTrailingCr && hasDesktop14) {
      const inner = targetRange.getRange(Word.RangeLocation.whole);
      inner.start = targetRange.start;
      inner.end = targetRange.end - 1;
      inner.load('text');
      await context.sync();
      if (inner.text === oldText) {
        inner.insertText(normalizedNew, Word.InsertLocation.replace);
        await context.sync();
        return {
          applied: true,
          unchanged: false,
          fineGrained: false,
          method: 'whole-replace',
          editCount: 1,
          edits: [{ kind: 'replace', old: oldText, new: normalizedNew }],
        };
      }
    }
    targetRange.insertText(trimmedTrailingCr ? `${normalizedNew}\r` : normalizedNew, Word.InsertLocation.replace);
    await context.sync();
    return {
      applied: true,
      unchanged: false,
      fineGrained: false,
      method: 'whole-replace',
      editCount: 1,
      edits: [{ kind: 'replace', old: oldText, new: normalizedNew }],
    };
  };

  if (diff.shouldUseWholeReplace || hasLineBreakChange) {
    return wholeReplaceFallback();
  }

  let isTrimmedSpan = false;
  let hunksToApply = diff.hunks;
  if (hunksToApply.length > MAX_INLINE_DIFF_HUNKS) {
    const first = hunksToApply[0]!;
    const last = hunksToApply[hunksToApply.length - 1]!;
    const oldSpan = oldText.slice(first.start, last.end);
    const newSpan = normalizedNew.slice(
      first.start,
      normalizedNew.length - (oldText.length - last.end),
    );
    hunksToApply = [
      {
        kind: oldSpan && newSpan ? 'replace' : oldSpan ? 'delete' : 'insert',
        start: first.start,
        end: last.end,
        oldText: oldSpan,
        newText: newSpan,
      },
    ];
    isTrimmedSpan = true;
  }

  const baseStart = hasDesktop14 ? targetRange.start : -1;
  const spanMatchesPlainText =
    hasDesktop14 &&
    typeof targetRange.start === 'number' &&
    typeof targetRange.end === 'number' &&
    targetRange.end - targetRange.start === rawOldText.length;

  // Path A: WordApiDesktop 1.4 exact story offsets (O(1), handles repeated chars & overlaps,
  // verified character-for-character before mutating anything).
  if (spanMatchesPlainText) {
    const plans = hunksToApply.map((h) => {
      if (h.kind === 'insert') {
        if (h.start > 0) {
          const anchorStart = stepLeftUtf16(oldText, h.start);
          const expected = oldText.slice(anchorStart, h.start);
          return {
            hunk: h,
            subStart: baseStart + anchorStart,
            subEnd: baseStart + h.start,
            expected,
            mode: 'after' as const,
            range: targetRange.getRange(Word.RangeLocation.whole),
          };
        }
        const anchorEnd = stepRightUtf16(oldText, 0);
        const expected = oldText.slice(0, anchorEnd);
        return {
          hunk: h,
          subStart: baseStart,
          subEnd: baseStart + anchorEnd,
          expected,
          mode: 'before' as const,
          range: targetRange.getRange(Word.RangeLocation.whole),
        };
      }
      return {
        hunk: h,
        subStart: baseStart + h.start,
        subEnd: baseStart + h.end,
        expected: h.oldText,
        mode: h.kind === 'delete' ? ('delete' as const) : ('replace' as const),
        range: targetRange.getRange(Word.RangeLocation.whole),
      };
    });

    const safeForOffsets = plans.every((p) => p.expected.length > 0 && !containsUnsafeWordFindChar(p.expected));
    if (safeForOffsets) {
      for (const p of plans) {
        p.range.start = p.subStart;
        p.range.end = p.subEnd;
        p.range.load('text');
      }
      await context.sync();

      const allVerified = plans.every((p) => p.range.text === p.expected);
      if (allVerified) {
        // Mutate strictly right-to-left so earlier ranges remain completely undisturbed.
        for (let i = plans.length - 1; i >= 0; i--) {
          const p = plans[i]!;
          if (p.mode === 'delete') {
            p.range.delete();
          } else if (p.mode === 'replace') {
            p.range.insertText(p.hunk.newText, Word.InsertLocation.replace);
          } else if (p.mode === 'after') {
            p.range.insertText(p.hunk.newText, Word.InsertLocation.after);
          } else {
            p.range.insertText(p.hunk.newText, Word.InsertLocation.before);
          }
        }
        await context.sync();
        return {
          applied: true,
          unchanged: false,
          fineGrained: !isTrimmedSpan,
          method: isTrimmedSpan ? 'trimmed-span' : 'diff-offsets',
          editCount: hunksToApply.length,
          edits: summarizeHunks(hunksToApply),
        };
      }
    }
  }

  // Path B: Cross-platform unique-context anchored search (Mac/Web/older Desktop, or when
  // pre-existing tracked deletions/fields shift story character offsets).
  const anchors = hunksToApply.map((h) => buildUniqueSearchAnchor(oldText, h.start, h.end));
  if (anchors.every((a) => a !== null)) {
    const validAnchors = anchors as Array<NonNullable<(typeof anchors)[number]>>;
    const anchorCollections = validAnchors.map((a) => {
      const col = targetRange.search(escapeWordFindLiteral(a.anchorText), {
        matchCase: true,
        matchWildcards: false,
      });
      col.load('items/text');
      return col;
    });
    await context.sync();

    const anchorRanges: Word.Range[] = [];
    let anchorsOk = true;
    for (let i = 0; i < validAnchors.length; i++) {
      const a = validAnchors[i]!;
      const hit = anchorCollections[i]!.items[a.anchorOccurrenceIndex];
      if (!hit || hit.text !== a.anchorText) {
        anchorsOk = false;
        break;
      }
      anchorRanges.push(hit);
    }

    if (anchorsOk) {
      const subSearchCollections = validAnchors.map((a, i) => {
        if (!a.subSearchText) return null;
        const col = anchorRanges[i]!.search(escapeWordFindLiteral(a.subSearchText), {
          matchCase: true,
          matchWildcards: false,
        });
        col.load('items/text');
        return col;
      });
      if (subSearchCollections.some((c) => c !== null)) {
        await context.sync();
      }

      const finalPlans: Array<{
        hunk: TextDiffHunk;
        range: Word.Range;
        mode: 'delete' | 'replace' | 'after' | 'before';
      }> = [];
      let subOk = true;

      for (let i = 0; i < validAnchors.length; i++) {
        const h = hunksToApply[i]!;
        const a = validAnchors[i]!;
        let editRange = anchorRanges[i]!;
        if (a.subSearchText) {
          const subHit = subSearchCollections[i]?.items[a.subOccurrenceIndex ?? 0];
          if (!subHit || subHit.text !== a.subSearchText) {
            subOk = false;
            break;
          }
          editRange = subHit;
        }
        if (h.kind === 'insert') {
          finalPlans.push({
            hunk: h,
            range: editRange,
            mode: a.insertSide === 'before' ? 'before' : 'after',
          });
        } else {
          if (editRange.text !== h.oldText) {
            subOk = false;
            break;
          }
          finalPlans.push({
            hunk: h,
            range: editRange,
            mode: h.kind === 'delete' ? 'delete' : 'replace',
          });
        }
      }

      if (subOk) {
        // All ranges verified against untouched text; apply right-to-left in one batch.
        for (let i = finalPlans.length - 1; i >= 0; i--) {
          const p = finalPlans[i]!;
          if (p.mode === 'delete') {
            p.range.delete();
          } else if (p.mode === 'replace') {
            p.range.insertText(p.hunk.newText, Word.InsertLocation.replace);
          } else if (p.mode === 'after') {
            p.range.insertText(p.hunk.newText, Word.InsertLocation.after);
          } else {
            p.range.insertText(p.hunk.newText, Word.InsertLocation.before);
          }
        }
        await context.sync();
        return {
          applied: true,
          unchanged: false,
          fineGrained: !isTrimmedSpan,
          method: isTrimmedSpan ? 'trimmed-span' : 'diff-search',
          editCount: hunksToApply.length,
          edits: summarizeHunks(hunksToApply),
        };
      }
    }
  }

  return wholeReplaceFallback();
}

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

interface WordTableJsUndoState {
  tableIndex: number;
  widthPt: number;
  alignment: Word.Alignment | 'Mixed' | 'Unknown' | 'Left' | 'Centered' | 'Right' | 'Justified';
  paddingPt: { top: number; bottom: number; left: number; right: number };
  columnWidthsPt: number[];
  isUniform: boolean;
}

type WordUndoSnapshot =
  | {
      kind: 'crop-com';
      inlineIndex?: number;
      shapeId?: string;
      shapeName?: string;
      fileName?: string;
      previousCrop: PptComCropState;
      label: string;
    }
  | {
      kind: 'table-layout-com';
      fileName?: string;
      tableIndex: number;
      previousLayout: WordTableLayoutSnapshot;
      label: string;
    }
  | {
      kind: 'table-layout-js';
      previousState: WordTableJsUndoState;
      label: string;
    };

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
    if (!snap) return { ok: false, message: '暂无可回退的 Word 操作记录' };

    if (snap.kind === 'crop-com') {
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

    if (snap.kind === 'table-layout-com') {
      const res = await formatWordTableComApi({
        fileName: snap.fileName,
        tableIndex: snap.tableIndex,
        restoreLayout: snap.previousLayout,
      });
      if (!res.ok) {
        return { ok: false, message: `回退表格排版失败：${res.error || 'COM 恢复失败'}` };
      }
      return { ok: true, message: `已回退 ${snap.label}` };
    }

    try {
      const prev = snap.previousState;
      await Word.run(async (context) => {
        const tables = context.document.body.tables;
        tables.load('items');
        await context.sync();
        const tbl = tables.items[prev.tableIndex];
        if (!tbl) throw new Error(`未找到表格 #${prev.tableIndex + 1}`);
        tbl.setCellPadding('Top', prev.paddingPt.top);
        tbl.setCellPadding('Bottom', prev.paddingPt.bottom);
        tbl.setCellPadding('Left', prev.paddingPt.left);
        tbl.setCellPadding('Right', prev.paddingPt.right);
        if (prev.alignment === 'Left' || prev.alignment === 'Centered' || prev.alignment === 'Right') {
          tbl.alignment = prev.alignment;
        }
        if (prev.isUniform && prev.columnWidthsPt.length > 0) {
          for (let i = 0; i < prev.columnWidthsPt.length; i++) {
            const w = prev.columnWidthsPt[i]!;
            if (w >= 12) {
              tbl.getCell(0, i).columnWidth = w;
            }
          }
        }
        if (prev.widthPt >= 20) {
          tbl.width = prev.widthPt;
        }
        await context.sync();
      });
      return { ok: true, message: `已回退 ${snap.label}` };
    } catch (err) {
      return {
        ok: false,
        message: `回退表格排版失败：${err instanceof Error ? err.message : String(err)}`,
      };
    }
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
      } else if (visual.shapeKind === 'inline' && visual.inlineIndex && visual.inlineIndex > 0) {
        lines.push(`inlineIndex: ${visual.inlineIndex}`);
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

    // Check Word COM for inline/floating pictures, charts, SmartArt, groups, and non-text shapes.
    // Skip COM on passive taskpane focus syncs so Word never pulls focus back to a selected picture.
    if (!comChecked && inlinePicFallback !== null && options?.reason !== 'focus') {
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
      '2. 局部改词优先用 `operation: "replace_text"`（配合 `paragraphIndex` 与需要修改的最小精确 `searchText` 词组，避免为改几个字传入整句或使用 `replace_paragraph` 重写整段）。即使传入较长句子或选区，工具也会自动执行字/词级最小 Diff，仅对变化字词生成红线修订，保留其余文字与格式。',
      '3. 审阅风险条款或学术批注时，可同时结合 `word_add_comment` 留评与 `word_propose_edit` 给修改案。',
      '4. **图片插图、图表与裁剪**：插入配图或 AI 生成插画时调用 `word_insert_image`；插入流程图/架构图/时序图调用 `word_insert_diagram`（支持 Mermaid / SVG）；要求裁掉 Word 图片空白边框、去白边/透明边或按比例裁剪现有图片时，直接调用 `word_crop_image`（Windows 桌面版通过 Word COM `PictureFormat.Crop` 执行原生无损裁剪，支持撤销）。',
      '5. **表格编辑与原位排版**：修改表格单元格文本或增删行列时，先调 `word_read_tables` 确认索引，再调用 `word_edit_table`；**调整现有表格的列宽、列间距/单元格边距、尽量让每行不换行、表格对齐或行高时，直接调用 `word_format_table`**（如 `autoFit: "fit_single_line"` 或指定 `columnWidthsPt` / `cellPadding`）。`word_format_table` 仅修改布局属性，**100% 原位保留 Word 原生数学公式（OMML）、合并单元格与富文本格式**；严禁用 `word_insert_formatted_html` 重建并覆盖原有表格。',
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
      case 'word_format_table': {
        const tblLabel =
          a.tableIndex !== undefined ? `第 ${Number(a.tableIndex) + 1} 张 Word 表格` : '当前 Word 表格';
        const parts: string[] = [];
        if (typeof a.autoFit === 'string') {
          const afLabel: Record<string, string> = {
            fit_single_line: '智能单行自适应列宽',
            content: '根据内容自适应列宽',
            window: '根据窗口自适应',
            fixed: '锁定固定列宽',
            distribute: '平均分布列宽',
          };
          parts.push(afLabel[a.autoFit] || a.autoFit);
        }
        if (Array.isArray(a.columnWidthsPt) && a.columnWidthsPt.length > 0) {
          parts.push(`调整 ${a.columnWidthsPt.length} 列宽度`);
        } else if (Array.isArray(a.columnWidthPercents) && a.columnWidthPercents.length > 0) {
          parts.push(`按比例调整 ${a.columnWidthPercents.length} 列宽度`);
        } else if (Array.isArray(a.columns) && a.columns.length > 0) {
          parts.push(`微调 ${a.columns.length} 列`);
        }
        if (a.cellPadding && typeof a.cellPadding === 'object') {
          parts.push('调整单元格边距');
        }
        if (a.clearCellIndents) {
          parts.push('清除单元格缩进');
        }
        if (typeof a.fontSizePt === 'number') {
          parts.push(`字号 ${a.fontSizePt}pt`);
        }
        return `原位排版 ${tblLabel}${parts.length > 0 ? `（${parts.join(' · ')}）` : ''}`;
      }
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
        case 'word_format_table':
          return await this.execFormatTable(call);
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
    const includeLayout = call.args.includeLayout !== false;
    const fileName = getOfficeDocumentFileName();

    const data = await Word.run(async (context) => {
      const tables = context.document.body.tables;
      tables.load('items/rowCount,items/values,items/isUniform,items/width,items/alignment');
      await context.sync();

      const total = tables.items.length;
      const selected =
        tableIndex !== undefined
          ? tables.items[tableIndex]
            ? [{ index: tableIndex, table: tables.items[tableIndex]! }]
            : []
          : tables.items.slice(0, 10).map((table, index) => ({ index, table }));

      const jsLayouts = new Map<
        number,
        {
          isUniform: boolean;
          tableWidthPt: number;
          alignment: string;
          paddingPt: { top: number; bottom: number; left: number; right: number };
          columnWidthsPt: number[];
        }
      >();

      if (includeLayout && selected.length > 0) {
        try {
          const metaRefs = selected.map(({ index, table }) => {
            const top = table.getCellPadding('Top');
            const bottom = table.getCellPadding('Bottom');
            const left = table.getCellPadding('Left');
            const right = table.getCellPadding('Right');
            const rows = table.rows;
            rows.load('items');
            return { index, table, top, bottom, left, right, rows };
          });
          await context.sync();

          const firstRowCellsRefs = metaRefs.map((ref) => {
            const firstRow = ref.rows.items[0];
            if (firstRow) {
              firstRow.cells.load('items/width');
            }
            return { ref, firstRow };
          });
          await context.sync();

          for (const { ref, firstRow } of firstRowCellsRefs) {
            const colWidths = firstRow
              ? firstRow.cells.items.map((c) => Math.round(Number(c.width || 0) * 10) / 10)
              : [];
            jsLayouts.set(ref.index, {
              isUniform: Boolean(ref.table.isUniform),
              tableWidthPt: Math.round(Number(ref.table.width || 0) * 10) / 10,
              alignment: String(ref.table.alignment || 'Left'),
              paddingPt: {
                top: Math.round(Number(ref.top.value || 0) * 100) / 100,
                bottom: Math.round(Number(ref.bottom.value || 0) * 100) / 100,
                left: Math.round(Number(ref.left.value || 0) * 100) / 100,
                right: Math.round(Number(ref.right.value || 0) * 100) / 100,
              },
              columnWidthsPt: colWidths,
            });
          }
        } catch {
          // Layout probing via Word.js is best-effort; never fail text reading
        }
      }

      return {
        totalTables: total,
        tables: selected.map(({ index, table }) => ({
          index,
          rowCount: table.rowCount,
          values: table.values,
          layout: jsLayouts.get(index),
        })),
      };
    });

    let selectedTableIndex: number | null | undefined;
    let comEnriched = false;
    if (includeLayout && data.tables.length > 0) {
      const comRes = await inspectWordTablesComApi({
        fileName,
        tableIndex,
        maxTables: 10,
      });
      if (comRes.ok && Array.isArray(comRes.tables)) {
        comEnriched = true;
        selectedTableIndex = comRes.selectedTableIndex;
        const byIdx = new Map(comRes.tables.map((t) => [t.index, t]));
        for (const item of data.tables) {
          const comLayout = byIdx.get(item.index);
          if (comLayout) {
            (item as Record<string, unknown>).layout = {
              columnCount: comLayout.columnCount,
              isUniform: comLayout.isUniform,
              mergedRows: comLayout.mergedRows,
              tableWidthPt: comLayout.tableWidthPt,
              pageUsableWidthPt: comLayout.pageUsableWidthPt,
              columnWidthsPt: comLayout.columnWidthsPt,
              paddingPt: comLayout.paddingPt,
              cellSpacingPt: comLayout.cellSpacingPt,
              alignment: comLayout.alignment,
              allowAutoFit: comLayout.allowAutoFit,
              ommlCount: comLayout.ommlCount,
              hasCellParagraphIndents: comLayout.hasCellParagraphIndents,
              wrappedCellCount: comLayout.wrappedCellCount,
              wrappedCells: comLayout.wrappedCells,
            };
          }
        }
      }
    }

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已读取 ${data.tables.length}/${data.totalTables} 张表格${comEnriched ? '（含列宽、公式与换行诊断）' : includeLayout ? '（含基础布局）' : ''}`,
      output: {
        totalTables: data.totalTables,
        ...(selectedTableIndex !== undefined ? { selectedTableIndex } : {}),
        tables: data.tables,
      },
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
          sel.load('text');
          const selParas = sel.paragraphs;
          selParas.load('items/text');
          await context.sync();

          const selTextClean = sel.text.replace(/\r$/, '');
          const newNorm = newText.replace(/\r\n/g, '\n');

          if (selParas.items.length === 1 && !/[\r\n]/.test(newNorm)) {
            const paraText = selParas.items[0]!.text;
            if (selTextClean === paraText) {
              const applied = await applyFineGrainedTextEdit(
                context,
                selParas.items[0]!.getRange(Word.RangeLocation.content),
                newNorm,
              );
              return {
                operation,
                detail: applied.unchanged ? '选区文本无变化，未产生修订' : '已精准修订当前选区内容',
                ...applied,
              };
            }
          }

          if (selParas.items.length > 1) {
            const oldLines = selTextClean.split('\r');
            const newLines = newNorm.split('\n');
            const coversFullParas =
              oldLines.length === selParas.items.length &&
              oldLines.length === newLines.length &&
              selParas.items.every((p, i) => p.text === oldLines[i]);
            if (coversFullParas) {
              let totalEdits = 0;
              let anyFine = false;
              let anyApplied = false;
              const combinedEdits: Array<{ kind: 'insert' | 'delete' | 'replace'; old?: string; new?: string }> = [];
              for (let i = selParas.items.length - 1; i >= 0; i--) {
                const res = await applyFineGrainedTextEdit(
                  context,
                  selParas.items[i]!.getRange(Word.RangeLocation.content),
                  newLines[i]!,
                );
                if (res.applied) {
                  anyApplied = true;
                  totalEdits += res.editCount;
                  if (res.fineGrained) anyFine = true;
                  if (combinedEdits.length < 20) {
                    combinedEdits.push(...res.edits.slice(0, 20 - combinedEdits.length));
                  }
                }
              }
              return {
                operation,
                detail: anyApplied ? `已精准修订所选 ${selParas.items.length} 段内容` : '选区文本无变化，未产生修订',
                applied: anyApplied,
                unchanged: !anyApplied,
                fineGrained: anyFine,
                method: anyFine ? 'diff-search' : anyApplied ? 'whole-replace' : 'noop',
                editCount: totalEdits,
                edits: combinedEdits,
              };
            }
          }

          const applied = await applyFineGrainedTextEdit(context, sel, newText);
          return {
            operation,
            detail: applied.unchanged ? '选区文本无变化，未产生修订' : '已替换当前选区内容',
            ...applied,
          };
        }

        if (operation === 'replace_text') {
          if (!searchText) {
            throw new Error('replace_text 必须提供 searchText 参数');
          }
          const searchNorm = searchText.replace(/\r\n/g, '\n');

          // Word's Range.search() fails when the search string exceeds 255 characters or contains
          // certain control chars. Fall back to JS substring matching inside paragraph.text and
          // apply the fine-grained diff strictly to the matched slice.
          if (searchNorm.length > MAX_SAFE_WORD_SEARCH_LEN || containsUnsafeWordFindChar(searchNorm)) {
            const paragraphs = body.paragraphs;
            paragraphs.load('items/text');
            await context.sync();

            let targetPara: Word.Paragraph | undefined;
            let matchOffset = -1;

            if (paragraphIndex !== undefined) {
              targetPara = paragraphs.items[paragraphIndex];
              if (!targetPara) {
                throw new Error(`段落索引 ${paragraphIndex} 越界`);
              }
              matchOffset = findNonOverlappingIndexInText(
                targetPara.text,
                searchNorm,
                occurrenceIndex,
                false,
              );
            } else {
              let remaining = occurrenceIndex;
              for (const p of paragraphs.items) {
                const idx = findNonOverlappingIndexInText(p.text, searchNorm, remaining, false);
                if (idx >= 0) {
                  targetPara = p;
                  matchOffset = idx;
                  break;
                }
                const hay = p.text.toLowerCase();
                const needle = searchNorm.toLowerCase();
                let pos = 0;
                while (needle && pos <= hay.length - needle.length) {
                  const found = hay.indexOf(needle, pos);
                  if (found < 0) break;
                  remaining -= 1;
                  pos = found + needle.length;
                }
              }
            }

            if (!targetPara || matchOffset < 0) {
              throw new Error(`未找到精确匹配文本「${searchText.slice(0, 60)}」`);
            }

            const paraText = targetPara.text;
            const updatedParaText =
              paraText.slice(0, matchOffset) +
              newText.replace(/\r\n/g, '\n') +
              paraText.slice(matchOffset + searchNorm.length);
            const applied = await applyFineGrainedTextEdit(
              context,
              targetPara.getRange(Word.RangeLocation.content),
              updatedParaText,
            );
            return {
              operation,
              paragraphIndex,
              replacedText: searchText,
              newText,
              ...applied,
            };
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

          const matches = scope.search(escapeWordFindLiteral(searchNorm), {
            matchCase: false,
            matchWildcards: false,
          });
          matches.load('items');
          await context.sync();

          const hit = matches.items[occurrenceIndex];
          if (!hit) {
            throw new Error(`未找到精确匹配文本「${searchText}」`);
          }
          const applied = await applyFineGrainedTextEdit(context, hit, newText);
          return {
            operation,
            paragraphIndex,
            replacedText: searchText,
            newText,
            ...applied,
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
            const applied = await applyFineGrainedTextEdit(
              context,
              targetPara.getRange(Word.RangeLocation.content),
              newText,
            );
            if (style && style !== origStyle) {
              targetPara.style = style;
              await context.sync();
            } else if (!applied.fineGrained && origStyle && applied.applied) {
              targetPara.style = origStyle;
              await context.sync();
            }
            return { operation, paragraphIndex, style: style || origStyle, ...applied };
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
            return {
              operation,
              afterParagraphIndex: paragraphIndex,
              insertedParagraphs: lines.length,
              applied: lines.length > 0,
              unchanged: lines.length === 0,
              fineGrained: false,
              editCount: lines.length,
            };
          }
        }

        throw new Error(`不支持的 operation: ${operation}`);
      });
    });

    const editVal = result.value as {
      unchanged?: boolean;
      fineGrained?: boolean;
      editCount?: number;
      method?: string;
    };
    let summary: string;
    if (editVal.unchanged) {
      summary = '文本无变化，未产生修订';
    } else if (result.tracked) {
      summary =
        editVal.fineGrained && (editVal.editCount ?? 0) > 0
          ? `已以 Word 原生修订（红线）精准修改 ${editVal.editCount} 处字词`
          : editVal.method === 'trimmed-span'
            ? '已以 Word 原生修订（红线）仅替换差异片段'
            : '已以 Word 原生修订（红线）写入';
    } else {
      summary =
        editVal.fineGrained && (editVal.editCount ?? 0) > 0
          ? `已精准修改 ${editVal.editCount} 处字词`
          : '已直接写入文档';
    }

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary,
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
            const nextCellText = String(c.text ?? '');
            const cellParas = cell.body.paragraphs;
            cellParas.load('items');
            await context.sync();
            if (cellParas.items.length === 1 && !/[\r\n]/.test(nextCellText)) {
              await applyFineGrainedTextEdit(
                context,
                cellParas.items[0]!.getRange(Word.RangeLocation.content),
                nextCellText,
              );
            } else {
              cell.body.insertText(nextCellText, Word.InsertLocation.replace);
              await context.sync();
            }
            updated += 1;
          }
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

  private async execFormatTable(call: ToolCallRequest): Promise<ToolCallResult> {
    const fileName = getOfficeDocumentFileName();
    const rawArgs = call.args || {};

    let tableIndex: number | undefined;
    if (rawArgs.tableIndex !== undefined && rawArgs.tableIndex !== null) {
      const n = Math.floor(Number(rawArgs.tableIndex));
      if (!Number.isFinite(n) || n < 0) {
        return { callId: call.id, name: call.name, ok: false, error: 'tableIndex 必须是 >= 0 的整数' };
      }
      tableIndex = n;
    }

    const allowedAutoFit = new Set<WordTableAutoFitMode>([
      'fit_single_line',
      'content',
      'window',
      'fixed',
      'distribute',
    ]);
    const autoFit =
      typeof rawArgs.autoFit === 'string' && allowedAutoFit.has(rawArgs.autoFit as WordTableAutoFitMode)
        ? (rawArgs.autoFit as WordTableAutoFitMode)
        : undefined;
    if (rawArgs.autoFit !== undefined && !autoFit) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: 'autoFit 仅支持 fit_single_line / content / window / fixed / distribute',
      };
    }

    const columnWidthsPt = Array.isArray(rawArgs.columnWidthsPt)
      ? rawArgs.columnWidthsPt.map((v) => Number(v)).filter((n) => Number.isFinite(n) && n > 0)
      : undefined;
    const columnWidthPercents = Array.isArray(rawArgs.columnWidthPercents)
      ? rawArgs.columnWidthPercents.map((v) => Number(v)).filter((n) => Number.isFinite(n) && n > 0)
      : undefined;

    const columns = Array.isArray(rawArgs.columns)
      ? (rawArgs.columns as Array<Record<string, unknown>>)
          .filter((c) => c && typeof c === 'object' && Number.isInteger(Number(c.index)) && Number(c.index) >= 0)
          .map((c) => ({
            index: Number(c.index),
            widthPt:
              typeof c.widthPt === 'number' && Number.isFinite(c.widthPt) && c.widthPt > 0
                ? c.widthPt
                : undefined,
            widthPercent:
              typeof c.widthPercent === 'number' && Number.isFinite(c.widthPercent) && c.widthPercent > 0
                ? c.widthPercent
                : undefined,
            horizontalAlignment: (c.horizontalAlignment === 'Left' ||
            c.horizontalAlignment === 'Centered' ||
            c.horizontalAlignment === 'Right' ||
            c.horizontalAlignment === 'Justified'
              ? c.horizontalAlignment
              : undefined) as 'Left' | 'Centered' | 'Right' | 'Justified' | undefined,
          }))
      : undefined;

    const tableWidthPt =
      typeof rawArgs.tableWidthPt === 'number' && Number.isFinite(rawArgs.tableWidthPt) && rawArgs.tableWidthPt > 0
        ? rawArgs.tableWidthPt
        : undefined;
    const tableWidthPercent =
      typeof rawArgs.tableWidthPercent === 'number' &&
      Number.isFinite(rawArgs.tableWidthPercent) &&
      rawArgs.tableWidthPercent > 0
        ? rawArgs.tableWidthPercent
        : undefined;

    let cellPadding: { top?: number; bottom?: number; left?: number; right?: number } | undefined;
    if (rawArgs.cellPadding && typeof rawArgs.cellPadding === 'object') {
      const p = rawArgs.cellPadding as Record<string, unknown>;
      const parsed: { top?: number; bottom?: number; left?: number; right?: number } = {};
      for (const side of ['top', 'bottom', 'left', 'right'] as const) {
        if (typeof p[side] === 'number' && Number.isFinite(p[side]) && (p[side] as number) >= 0) {
          parsed[side] = p[side] as number;
        }
      }
      if (Object.keys(parsed).length > 0) cellPadding = parsed;
    }

    const cellSpacingPt =
      typeof rawArgs.cellSpacingPt === 'number' &&
      Number.isFinite(rawArgs.cellSpacingPt) &&
      rawArgs.cellSpacingPt >= 0
        ? rawArgs.cellSpacingPt
        : undefined;
    const alignment =
      rawArgs.alignment === 'Left' || rawArgs.alignment === 'Centered' || rawArgs.alignment === 'Right'
        ? rawArgs.alignment
        : undefined;
    const horizontalAlignment =
      rawArgs.horizontalAlignment === 'Left' ||
      rawArgs.horizontalAlignment === 'Centered' ||
      rawArgs.horizontalAlignment === 'Right' ||
      rawArgs.horizontalAlignment === 'Justified'
        ? rawArgs.horizontalAlignment
        : undefined;
    const verticalAlignment =
      rawArgs.verticalAlignment === 'Top' ||
      rawArgs.verticalAlignment === 'Center' ||
      rawArgs.verticalAlignment === 'Bottom'
        ? rawArgs.verticalAlignment
        : undefined;
    const rowHeightPt =
      typeof rawArgs.rowHeightPt === 'number' && Number.isFinite(rawArgs.rowHeightPt) && rawArgs.rowHeightPt > 0
        ? rawArgs.rowHeightPt
        : undefined;
    const rowHeightRule =
      rawArgs.rowHeightRule === 'Auto' ||
      rawArgs.rowHeightRule === 'AtLeast' ||
      rawArgs.rowHeightRule === 'Exactly'
        ? rawArgs.rowHeightRule
        : undefined;
    const fontSizePt =
      typeof rawArgs.fontSizePt === 'number' && Number.isFinite(rawArgs.fontSizePt) && rawArgs.fontSizePt >= 4
        ? rawArgs.fontSizePt
        : undefined;
    const clearCellIndents =
      typeof rawArgs.clearCellIndents === 'boolean' ? rawArgs.clearCellIndents : undefined;
    const fillPageWidth = typeof rawArgs.fillPageWidth === 'boolean' ? rawArgs.fillPageWidth : undefined;
    const headerRowRepeat =
      typeof rawArgs.headerRowRepeat === 'boolean' ? rawArgs.headerRowRepeat : undefined;
    const allowBreakAcrossPages =
      typeof rawArgs.allowBreakAcrossPages === 'boolean' ? rawArgs.allowBreakAcrossPages : undefined;

    const reqPayload: WordTableFormatComApiRequest = {
      fileName,
      tableIndex,
      autoFit,
      fillPageWidth,
      columnWidthsPt: columnWidthsPt && columnWidthsPt.length > 0 ? columnWidthsPt : undefined,
      columnWidthPercents:
        columnWidthPercents && columnWidthPercents.length > 0 ? columnWidthPercents : undefined,
      columns: columns && columns.length > 0 ? columns : undefined,
      tableWidthPt,
      tableWidthPercent,
      cellPadding,
      cellSpacingPt,
      alignment,
      horizontalAlignment,
      verticalAlignment,
      rowHeightPt,
      rowHeightRule,
      fontSizePt,
      clearCellIndents,
      headerRowRepeat,
      allowBreakAcrossPages,
    };

    const hasAnyMutation = Boolean(
      reqPayload.autoFit ||
        reqPayload.columnWidthsPt ||
        reqPayload.columnWidthPercents ||
        reqPayload.columns ||
        reqPayload.tableWidthPt !== undefined ||
        reqPayload.tableWidthPercent !== undefined ||
        reqPayload.cellPadding ||
        reqPayload.cellSpacingPt !== undefined ||
        reqPayload.alignment ||
        reqPayload.horizontalAlignment ||
        reqPayload.verticalAlignment ||
        reqPayload.rowHeightPt !== undefined ||
        reqPayload.fontSizePt !== undefined ||
        reqPayload.clearCellIndents ||
        reqPayload.headerRowRepeat !== undefined ||
        reqPayload.allowBreakAcrossPages !== undefined,
    );
    if (!hasAnyMutation) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: '请至少指定一项表格排版调整参数（如 autoFit、columnWidthsPt、cellPadding、alignment 等）。',
      };
    }

    // Tier 1: Windows Desktop Word COM (native layout engine, supports merged cells, OMML-aware AutoFit, wrapped-cell verification & exact undo)
    const comRes = await formatWordTableComApi(reqPayload);
    if (comRes.ok && comRes.after) {
      const resolvedIdx = comRes.tableIndex ?? tableIndex ?? 0;
      if (comRes.previousLayout) {
        this.undoStack.push({
          kind: 'table-layout-com',
          fileName,
          tableIndex: resolvedIdx,
          previousLayout: comRes.previousLayout,
          label: `调整表 ${resolvedIdx + 1} 排版`,
        });
      }
      const beforeWrap = comRes.before?.wrappedCellCount ?? 0;
      const afterWrap = comRes.after.wrappedCellCount;
      const widthsStr = comRes.after.columnWidthsPt.map((w) => Math.round(w)).join('/');
      const padLR = `${comRes.after.paddingPt.left}/${comRes.after.paddingPt.right}pt`;
      const formulaNote =
        comRes.after.ommlCount > 0 ? `，已完整保留 ${comRes.after.ommlCount} 处原生公式` : '';
      return {
        callId: call.id,
        name: call.name,
        ok: true,
        summary: `已原位调整表 ${resolvedIdx + 1} 排版（列宽 [${widthsStr}] pt，左右边距 ${padLR}，换行单元格 ${beforeWrap} → ${afterWrap}${formulaNote}）`,
        output: {
          method: 'com',
          tableIndex: resolvedIdx,
          ommlPreserved: true,
          appliedActions: comRes.appliedActions || [],
          before: comRes.before,
          after: comRes.after,
        },
      };
    }

    // Surface deterministic domain validation errors from COM directly rather than silently masking them
    const comErr = comRes.error || '';
    if (
      !comRes.unsupported &&
      (comErr.includes('越界') || comErr.includes('没有表格') || comErr.includes('未指定 tableIndex'))
    ) {
      return { callId: call.id, name: call.name, ok: false, error: comErr };
    }

    // Tier 2: Cross-platform Word.js fallback (WordApi 1.3 + WordApiDesktop 1.3/1.4 when available)
    if (!supportsWordApi('1.3')) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: `当前环境无法连接 Word COM（${comErr || '不可用'}），且不支持 WordApi 1.3 表格排版接口。`,
      };
    }

    const jsResult = await Word.run(async (context) => {
      const tables = context.document.body.tables;
      tables.load('items/rowCount,items/isUniform,items/width,items/alignment');
      await context.sync();

      if (tables.items.length === 0) {
        throw new Error('当前 Word 文档中没有表格。');
      }

      let resolvedIdx = tableIndex;
      if (resolvedIdx === undefined) {
        try {
          const selTable = context.document.getSelection().parentTableOrNullObject;
          selTable.load('isNullObject');
          await context.sync();
          if (!selTable.isNullObject) {
            const selRange = selTable.getRange();
            const cmpResults = tables.items.map((t) => selRange.compareLocationWith(t.getRange()));
            await context.sync();
            const matchIdx = cmpResults.findIndex((r) => r.value === Word.LocationRelation.equal);
            if (matchIdx >= 0) resolvedIdx = matchIdx;
          }
        } catch {
          // ignore selection probe errors
        }
        if (resolvedIdx === undefined && tables.items.length === 1) {
          resolvedIdx = 0;
        }
      }

      if (resolvedIdx === undefined) {
        throw new Error(
          `未指定 tableIndex，且当前光标不在表格内（文档共有 ${tables.items.length} 张表格）。请先指定 tableIndex。`,
        );
      }
      const tbl = tables.items[resolvedIdx];
      if (!tbl) {
        throw new Error(`表格索引 ${resolvedIdx} 越界（共 ${tables.items.length} 张表格）。`);
      }

      const prevTop = tbl.getCellPadding('Top');
      const prevBottom = tbl.getCellPadding('Bottom');
      const prevLeft = tbl.getCellPadding('Left');
      const prevRight = tbl.getCellPadding('Right');
      const rows = tbl.rows;
      rows.load('items');
      await context.sync();

      const firstRow = rows.items[0];
      if (firstRow) firstRow.cells.load('items/width');
      await context.sync();

      const prevColWidths = firstRow
        ? firstRow.cells.items.map((c) => Math.round(Number(c.width || 0) * 10) / 10)
        : [];
      const prevState: WordTableJsUndoState = {
        tableIndex: resolvedIdx,
        widthPt: Math.round(Number(tbl.width || 0) * 10) / 10,
        alignment: tbl.alignment,
        paddingPt: {
          top: Math.round(Number(prevTop.value || 0) * 100) / 100,
          bottom: Math.round(Number(prevBottom.value || 0) * 100) / 100,
          left: Math.round(Number(prevLeft.value || 0) * 100) / 100,
          right: Math.round(Number(prevRight.value || 0) * 100) / 100,
        },
        columnWidthsPt: prevColWidths,
        isUniform: Boolean(tbl.isUniform),
      };

      const appliedActions: string[] = [];
      const warnings: string[] = [];

      if (reqPayload.clearCellIndents) {
        const cellParas = tbl.getRange().paragraphs;
        cellParas.load('items');
        await context.sync();
        for (const p of cellParas.items) {
          p.firstLineIndent = 0;
          p.leftIndent = 0;
          p.rightIndent = 0;
        }
        appliedActions.push('clearCellIndents');
      }

      if (reqPayload.fontSizePt !== undefined) {
        tbl.font.size = reqPayload.fontSizePt;
        appliedActions.push(`fontSize=${reqPayload.fontSizePt}pt`);
      }

      if (reqPayload.cellPadding) {
        if (reqPayload.cellPadding.top !== undefined) tbl.setCellPadding('Top', reqPayload.cellPadding.top);
        if (reqPayload.cellPadding.bottom !== undefined) tbl.setCellPadding('Bottom', reqPayload.cellPadding.bottom);
        if (reqPayload.cellPadding.left !== undefined) tbl.setCellPadding('Left', reqPayload.cellPadding.left);
        if (reqPayload.cellPadding.right !== undefined) tbl.setCellPadding('Right', reqPayload.cellPadding.right);
        appliedActions.push('cellPadding');
      }

      if (reqPayload.alignment) {
        tbl.alignment = reqPayload.alignment;
        appliedActions.push(`alignment=${reqPayload.alignment}`);
      }
      if (reqPayload.horizontalAlignment) {
        tbl.horizontalAlignment = reqPayload.horizontalAlignment;
        appliedActions.push(`horizontalAlignment=${reqPayload.horizontalAlignment}`);
      }
      if (reqPayload.verticalAlignment) {
        tbl.verticalAlignment = reqPayload.verticalAlignment;
        appliedActions.push(`verticalAlignment=${reqPayload.verticalAlignment}`);
      }
      if (reqPayload.headerRowRepeat !== undefined) {
        tbl.headerRowCount = reqPayload.headerRowRepeat ? 1 : 0;
        appliedActions.push('headerRowRepeat');
      }
      if (reqPayload.rowHeightPt !== undefined) {
        const hasDesktop14 = supportsWordApiDesktop('1.4');
        const rule = reqPayload.rowHeightRule || 'AtLeast';
        for (const r of rows.items) {
          if (hasDesktop14) {
            r.setHeight(reqPayload.rowHeightPt, rule);
          } else {
            r.preferredHeight = reqPayload.rowHeightPt;
          }
        }
        appliedActions.push(`rowHeight=${reqPayload.rowHeightPt}pt`);
      }

      const colCount = prevColWidths.length;
      const curSum = prevColWidths.reduce((acc, w) => acc + (w > 0 ? w : 0), 0);
      const refTotal =
        reqPayload.tableWidthPt ??
        (reqPayload.tableWidthPercent ? (415.3 * reqPayload.tableWidthPercent) / 100 : curSum || 415.3);

      let targetWidths: number[] | null = null;
      if (reqPayload.columnWidthsPt && colCount > 0) {
        targetWidths = prevColWidths.map((cur, idx) =>
          Math.max(12, reqPayload.columnWidthsPt![idx] ?? cur ?? refTotal / colCount),
        );
      } else if (reqPayload.columnWidthPercents && colCount > 0) {
        const pcts = prevColWidths.map((cur, idx) => {
          const p = reqPayload.columnWidthPercents![idx];
          if (p !== undefined && p > 0) return p;
          return curSum > 0 ? (cur / curSum) * 100 : 100 / colCount;
        });
        const pctSum = pcts.reduce((a, b) => a + b, 0) || 100;
        targetWidths = pcts.map((p) => Math.max(12, (refTotal * p) / pctSum));
      } else if (reqPayload.columns && colCount > 0) {
        const hasColW = reqPayload.columns.some(
          (c) => c.widthPt !== undefined || c.widthPercent !== undefined,
        );
        if (hasColW) {
          targetWidths = [...prevColWidths];
          for (const spec of reqPayload.columns) {
            if (spec.index < 0 || spec.index >= colCount) continue;
            if (spec.widthPt !== undefined) targetWidths[spec.index] = Math.max(12, spec.widthPt);
            else if (spec.widthPercent !== undefined) {
              targetWidths[spec.index] = Math.max(12, (refTotal * spec.widthPercent) / 100);
            }
          }
        }
        for (const spec of reqPayload.columns) {
          if (!spec.horizontalAlignment || spec.index < 0 || spec.index >= colCount) continue;
          if (tbl.isUniform) {
            for (let ri = 0; ri < rows.items.length; ri++) {
              tbl.getCell(ri, spec.index).horizontalAlignment = spec.horizontalAlignment;
            }
          }
        }
      }

      const hasDesktop14 = supportsWordApiDesktop('1.4');
      if (targetWidths && targetWidths.length > 0) {
        const sumW = targetWidths.reduce((a, b) => a + b, 0);
        if (tbl.isUniform) {
          if (hasDesktop14) {
            const cols = tbl.columns;
            cols.load('items');
            await context.sync();
            for (let i = 0; i < Math.min(cols.items.length, targetWidths.length); i++) {
              cols.items[i]!.preferredWidthType = 'Points';
              cols.items[i]!.preferredWidth = targetWidths[i]!;
              cols.items[i]!.setWidth(targetWidths[i]!, 'None');
            }
          } else {
            for (let i = 0; i < targetWidths.length; i++) {
              tbl.getCell(0, i).columnWidth = targetWidths[i]!;
            }
          }
          tbl.width = sumW;
          appliedActions.push('columnWidths');
        } else {
          tbl.width = sumW;
          warnings.push('当前表格含合并单元格且未启用 Windows COM，Word.js 仅调整了表格总宽。');
        }
      } else if (reqPayload.autoFit) {
        if (reqPayload.autoFit === 'fit_single_line') {
          const userLockedLR =
            reqPayload.cellPadding?.left !== undefined || reqPayload.cellPadding?.right !== undefined;
          if (!userLockedLR) {
            if (prevState.paddingPt.left > 2.2) tbl.setCellPadding('Left', 2.2);
            if (prevState.paddingPt.right > 2.2) tbl.setCellPadding('Right', 2.2);
          }
          if (hasDesktop14) {
            tbl.autoFitBehavior('Content');
          } else {
            tbl.autoFitWindow();
          }
          appliedActions.push('autoFit=fit_single_line');
        } else if (reqPayload.autoFit === 'content') {
          if (hasDesktop14) tbl.autoFitBehavior('Content');
          else tbl.autoFitWindow();
          appliedActions.push('autoFit=content');
        } else if (reqPayload.autoFit === 'window') {
          tbl.autoFitWindow();
          appliedActions.push('autoFit=window');
        } else if (reqPayload.autoFit === 'fixed') {
          if (hasDesktop14) tbl.autoFitBehavior('FixedSize');
          appliedActions.push('autoFit=fixed');
        } else if (reqPayload.autoFit === 'distribute') {
          if (tbl.isUniform) {
            tbl.distributeColumns();
            appliedActions.push('autoFit=distribute');
          } else {
            warnings.push('含合并单元格的表格在 Word.js 回退模式下不支持 distributeColumns。');
          }
        }
      } else if (reqPayload.tableWidthPt !== undefined || reqPayload.tableWidthPercent !== undefined) {
        tbl.width = refTotal;
        appliedActions.push(`tableWidth=${Math.round(refTotal)}pt`);
      }

      await context.sync();

      // Re-read post-adjustment metrics
      tbl.load('width,alignment');
      const nextTop = tbl.getCellPadding('Top');
      const nextBottom = tbl.getCellPadding('Bottom');
      const nextLeft = tbl.getCellPadding('Left');
      const nextRight = tbl.getCellPadding('Right');
      if (firstRow) firstRow.cells.load('items/width');
      await context.sync();

      const nextColWidths = firstRow
        ? firstRow.cells.items.map((c) => Math.round(Number(c.width || 0) * 10) / 10)
        : [];

      return {
        resolvedIdx,
        prevState,
        appliedActions,
        warnings,
        after: {
          tableWidthPt: Math.round(Number(tbl.width || 0) * 10) / 10,
          alignment: String(tbl.alignment || 'Left'),
          columnWidthsPt: nextColWidths,
          paddingPt: {
            top: Math.round(Number(nextTop.value || 0) * 100) / 100,
            bottom: Math.round(Number(nextBottom.value || 0) * 100) / 100,
            left: Math.round(Number(nextLeft.value || 0) * 100) / 100,
            right: Math.round(Number(nextRight.value || 0) * 100) / 100,
          },
          isUniform: prevState.isUniform,
        },
      };
    });

    this.undoStack.push({
      kind: 'table-layout-js',
      previousState: jsResult.prevState,
      label: `调整表 ${jsResult.resolvedIdx + 1} 排版`,
    });

    const widthsStr = jsResult.after.columnWidthsPt.map((w) => Math.round(w)).join('/');
    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已原位调整表 ${jsResult.resolvedIdx + 1} 排版（Word.js：列宽 [${widthsStr}] pt，左右边距 ${jsResult.after.paddingPt.left}/${jsResult.after.paddingPt.right}pt）`,
      output: {
        method: 'word-js',
        tableIndex: jsResult.resolvedIdx,
        ommlPreserved: true,
        appliedActions: jsResult.appliedActions,
        warnings: jsResult.warnings.length > 0 ? jsResult.warnings : undefined,
        before: jsResult.prevState,
        after: jsResult.after,
      },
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
