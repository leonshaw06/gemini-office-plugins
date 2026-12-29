import {
  buildUniqueSearchAnchor,
  computeFineGrainedDiff,
  containsUnsafeWordFindChar,
  escapeWordFindLiteral,
  parseWordRangeOoxml,
  parseWordSingleParagraphOoxml,
  type AttachmentItem,
  type CitationTarget,
  type GeneratedImageItem,
  type ParsedWordMathObject,
  type ParsedWordParagraphRevision,
  type SelectionSyncReason,
  type TextDiffHunk,
  type ToolCallRequest,
  type ToolCallResult,
  type ToolDefinition,
  type WordRevisionStatus,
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
  type HostTargetLock,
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
      '获取当前 Word 文档的全景大纲：所有有效标题段落（已排除修订模式中标记删除的标题，含 0-based 段落索引）、总段落数、表格数、批注与修订数量、当前修订模式状态。适合先快速掌握全文结构。',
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
      '按段落索引范围分页读取 Word 正文内容与样式名（索引从 0 开始，与 word_get_outline 及引用 [[word:p:idx]] 严格一致）。会自动识别修订模式（Tracked Changes）：text 始终返回当前生效正文（已排除修订删除文本，不再将删除与新增拼接）；若整段已被修订删除则返回 text="" 与 revisionStatus="deleted" 及 deletedText；若段内有局部修订则额外返回 revisionStatus="modified" 与 annotatedText（[-已删-]{+新增+}）。',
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
    description:
      '读取用户在 Word 中当前鼠标选中的文本及其所在段落上下文（自动区分修订模式中的有效正文、已删除内容与局部修订标记）。',
    category: 'read',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {},
    },
  },
  {
    name: 'word_search_text',
    description:
      '在整篇 Word 文档中检索关键词或条款短语，返回有效正文中的匹配片段与上下文预览；若关键词仅存在于修订模式已删除内容中，会单独归入 deletedMatches 以便区分。',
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
      '读取文档中的原生 Word 表格内容与排版几何信息（自动排除单元格中修订模式已删除文本并返回修订明细，同时提供列宽、表宽、页面可用宽度、单元格边距、是否含合并单元格、原生数学公式 OMML 数量、单元格缩进与当前换行单元格诊断）。',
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
    description:
      '读取文档中已有的审阅批注（Comments）与修订记录（Tracked Changes）。支持 offset/limit 分页读取全部修订，也支持指定 paragraphIndex 定向查看某一段的批注与修订。',
    category: 'read',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {
        paragraphIndex: {
          type: 'integer',
          description: '可选：仅读取指定 0-based 段落内的批注与修订记录',
        },
        offset: {
          type: 'integer',
          description: '可选：修订记录分页起始偏移（默认 0）',
        },
        limit: {
          type: 'integer',
          description: '可选：单次最多返回的修订条数（默认 100，最大 200）',
        },
      },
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
    description:
      '按用户明确要求批量接受（accept）或拒绝（reject）文档中的修订记录（需要 WordApi 1.6+），可选按 paragraphIndex 或 containsText 精确筛选；若未传筛选条件而要处理全文全部修订，必须显式设置 scope: "all"。',
    category: 'write',
    host: 'word',
    parameters: {
      type: 'object',
      properties: {
        action: {
          type: 'string',
          enum: ['accept', 'reject'],
          description: '执行接受（accept）还是拒绝（reject），必填且不可省略',
        },
        scope: {
          type: 'string',
          enum: ['all', 'filtered'],
          description: '可选：未指定 paragraphIndex 与 containsText 时，必须显式设为 "all" 才会处理正文全部修订',
        },
        paragraphIndex: {
          type: 'integer',
          description: '可选：仅处理指定 0-based 段落内的修订记录',
        },
        containsText: {
          type: 'string',
          description: '可选：仅处理包含该关键词的修订',
        },
      },
      required: ['action'],
      additionalProperties: false,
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
const OOXML_REVISION_BATCH_SIZE = 15;

interface ParagraphRevisionView {
  currentText: string;
  rawText: string;
  revisionStatus: WordRevisionStatus;
  deletedText?: string;
  deletedSegments?: string[];
  insertedSegments?: string[];
  annotatedText?: string;
  paragraphMarkDeleted?: boolean;
  paragraphMarkInserted?: boolean;
  hasMath?: boolean;
  mathObjects?: ParsedWordMathObject[];
}

function queueHasTrackedChangesProbe(
  scope: Word.Body | Word.Range | Word.Paragraph,
): Word.TrackedChange | null {
  if (!supportsWordApi('1.6')) return null;
  try {
    const first = scope.getTrackedChanges().getFirstOrNullObject();
    first.load('isNullObject');
    return first;
  } catch {
    return null;
  }
}

function readHasTrackedChangesProbe(probe: Word.TrackedChange | null): boolean | null {
  if (!probe) return null;
  try {
    return !probe.isNullObject;
  } catch {
    return null;
  }
}

function buildRevisionViewFromParsed(
  rawText: string,
  parsed: ParsedWordParagraphRevision,
): ParagraphRevisionView {
  const mathFields =
    parsed.hasMath && parsed.mathObjects && parsed.mathObjects.length > 0
      ? { hasMath: true as const, mathObjects: parsed.mathObjects }
      : {};

  if (parsed.revisionStatus === 'deleted') {
    return {
      currentText: '',
      rawText,
      revisionStatus: 'deleted',
      deletedText: parsed.deletedText || rawText,
      ...(parsed.paragraphMarkDeleted ? { paragraphMarkDeleted: true } : {}),
      ...mathFields,
    };
  }

  if (parsed.revisionStatus === 'inserted') {
    return {
      currentText: parsed.currentText || rawText,
      rawText,
      revisionStatus: 'inserted',
      ...(parsed.paragraphMarkInserted ? { paragraphMarkInserted: true } : {}),
      ...mathFields,
    };
  }

  if (parsed.revisionStatus === 'modified') {
    return {
      currentText: parsed.currentText,
      rawText,
      revisionStatus: 'modified',
      ...(parsed.deletedText ? { deletedText: parsed.deletedText } : {}),
      ...(parsed.deletedSegments.length > 0 ? { deletedSegments: parsed.deletedSegments } : {}),
      ...(parsed.insertedSegments.length > 0 ? { insertedSegments: parsed.insertedSegments } : {}),
      ...(parsed.annotatedText ? { annotatedText: parsed.annotatedText } : {}),
      ...(parsed.paragraphMarkDeleted ? { paragraphMarkDeleted: true } : {}),
      ...(parsed.paragraphMarkInserted ? { paragraphMarkInserted: true } : {}),
      ...mathFields,
    };
  }

  return {
    currentText: parsed.hasMath ? parsed.currentText || rawText : rawText,
    rawText,
    revisionStatus: 'none',
    ...mathFields,
  };
}

interface ParagraphRevisionFields {
  revisionStatus?: WordRevisionStatus;
  deletedText?: string;
  annotatedText?: string;
  deletedSegments?: string[];
  insertedSegments?: string[];
  paragraphMarkDeleted?: boolean;
  paragraphMarkInserted?: boolean;
  hasMath?: boolean;
  mathObjects?: ParsedWordMathObject[];
}

function formatParagraphRevisionFields(view: ParagraphRevisionView): ParagraphRevisionFields {
  const fields: ParagraphRevisionFields = {};
  if (view.revisionStatus !== 'none') {
    fields.revisionStatus = view.revisionStatus;
  }
  if (view.revisionStatus === 'deleted') {
    if (view.deletedText) fields.deletedText = view.deletedText;
  } else if (view.revisionStatus === 'modified') {
    if (view.annotatedText) fields.annotatedText = view.annotatedText;
    if (view.deletedSegments && view.deletedSegments.length > 0) {
      fields.deletedSegments = view.deletedSegments;
    }
    if (view.insertedSegments && view.insertedSegments.length > 0) {
      fields.insertedSegments = view.insertedSegments;
    }
  }
  if (view.paragraphMarkDeleted) fields.paragraphMarkDeleted = true;
  if (view.paragraphMarkInserted) fields.paragraphMarkInserted = true;
  if (view.hasMath && view.mathObjects && view.mathObjects.length > 0) {
    fields.hasMath = true;
    fields.mathObjects = view.mathObjects;
  }
  return fields;
}

/**
 * Inspects a list of Word paragraphs for Track Changes (deletions, insertions, moves)
 * and native OMML math formulas (<m:oMath>), computing each paragraph's effective current
 * text and structured revision/formula annotations while avoiding unnecessary image IPC.
 */
async function inspectParagraphsRevisions(
  context: Word.RequestContext,
  paragraphs: Word.Paragraph[],
  rawTexts: string[],
  options?: { bodyHasTrackedChanges?: boolean | null; includeMathOoxml?: boolean },
): Promise<ParagraphRevisionView[]> {
  const views: ParagraphRevisionView[] = rawTexts.map((rawText) => ({
    currentText: rawText,
    rawText,
    revisionStatus: 'none',
  }));

  if (paragraphs.length === 0) {
    return views;
  }

  const includeMathOoxml = options?.includeMathOoxml !== false;
  const skipTrackedScan = options?.bodyHasTrackedChanges === false;

  const hasApi16 = !skipTrackedScan && supportsWordApi('1.6');
  const hasApi17 = !skipTrackedScan && supportsWordApi('1.7');
  const hasApi14 = !skipTrackedScan && supportsWordApi('1.4');

  let tcCols: Array<Word.TrackedChangeCollection | null> = paragraphs.map(() => null);
  let textCurrentRes: Array<OfficeExtension.ClientResult<string> | null> = paragraphs.map(() => null);
  let textWithDelRes: Array<OfficeExtension.ClientResult<string> | null> = paragraphs.map(() => null);
  let detectedApi16Ok = false;
  let detectedApi17Ok = false;

  if (!skipTrackedScan && (hasApi16 || hasApi17)) {
    try {
      if (hasApi16) {
        tcCols = paragraphs.map((p) => {
          const tc = p.getTrackedChanges();
          tc.load('items/type,items/text');
          return tc;
        });
      }
      if (hasApi17) {
        textCurrentRes = paragraphs.map((p) => p.getText({ includeTextMarkedAsDeleted: false }));
        textWithDelRes = paragraphs.map((p) => p.getText({ includeTextMarkedAsDeleted: true }));
      }
      await context.sync();
      detectedApi16Ok = hasApi16;
      detectedApi17Ok = hasApi17;
    } catch {
      // Retry individually by capability if combined sync fails on a specific Word build
      tcCols = paragraphs.map(() => null);
      textCurrentRes = paragraphs.map(() => null);
      textWithDelRes = paragraphs.map(() => null);
      if (hasApi16) {
        try {
          tcCols = paragraphs.map((p) => {
            const tc = p.getTrackedChanges();
            tc.load('items/type,items/text');
            return tc;
          });
          await context.sync();
          detectedApi16Ok = true;
        } catch {
          tcCols = paragraphs.map(() => null);
        }
      }
      if (hasApi17) {
        try {
          textCurrentRes = paragraphs.map((p) => p.getText({ includeTextMarkedAsDeleted: false }));
          textWithDelRes = paragraphs.map((p) => p.getText({ includeTextMarkedAsDeleted: true }));
          await context.sync();
          detectedApi17Ok = true;
        } catch {
          textCurrentRes = paragraphs.map(() => null);
          textWithDelRes = paragraphs.map(() => null);
        }
      }
    }
  }

  const flaggedSet = new Set<number>();
  const flaggedIndices: number[] = [];
  if (!skipTrackedScan) {
    for (let i = 0; i < paragraphs.length; i++) {
      const tcItems = detectedApi16Ok ? tcCols[i]?.items || [] : [];
      const hasNonFormatTc = tcItems.some((tc) => {
        const t = String(tc.type);
        return t !== 'Formatted' && t !== 'None';
      });
      const hasDeletedViaGetText =
        detectedApi17Ok &&
        textCurrentRes[i] !== null &&
        textWithDelRes[i] !== null &&
        textCurrentRes[i]!.value !== textWithDelRes[i]!.value;

      if (detectedApi16Ok) {
        if (hasNonFormatTc || hasDeletedViaGetText) {
          flaggedSet.add(i);
          flaggedIndices.push(i);
        }
      } else if (detectedApi17Ok) {
        if (hasDeletedViaGetText) {
          flaggedSet.add(i);
          flaggedIndices.push(i);
        }
      } else if (rawTexts[i]!.trim().length > 0 && flaggedIndices.length < 100) {
        // Older WordApi < 1.6 fallback: inspect non-empty paragraphs
        flaggedSet.add(i);
        flaggedIndices.push(i);
      }
    }
  }

  // Also inspect non-flagged non-empty paragraphs (up to 120) via OOXML so native OMML formulas
  // (<m:oMath>) are linearized even in normal documents without pending Tracked Changes.
  const mathOnlyIndices: number[] = [];
  if (includeMathOoxml) {
    const MAX_MATH_OOXML_SCAN = 120;
    for (let i = 0; i < paragraphs.length && mathOnlyIndices.length < MAX_MATH_OOXML_SCAN; i++) {
      if (flaggedSet.has(i)) continue;
      if (rawTexts[i]!.trim().length === 0) continue;
      if (typeof paragraphs[i]?.getOoxml === 'function') {
        mathOnlyIndices.push(i);
      }
    }
  }

  const allCandidateIndices = [...flaggedIndices, ...mathOnlyIndices];
  if (allCandidateIndices.length === 0) {
    return views;
  }

  // Guard against serializing large embedded images inside paragraph.getOoxml()
  const ooxmlIndices: number[] = [];
  const fallbackIndices: number[] = [];
  try {
    const picProbes = allCandidateIndices.map((idx) => {
      const firstPic = paragraphs[idx]!.inlinePictures.getFirstOrNullObject();
      firstPic.load('isNullObject');
      return { idx, firstPic };
    });
    await context.sync();
    for (const { idx, firstPic } of picProbes) {
      if (firstPic.isNullObject) {
        ooxmlIndices.push(idx);
      } else if (flaggedSet.has(idx)) {
        fallbackIndices.push(idx);
      }
    }
  } catch {
    for (const idx of allCandidateIndices) {
      if (/[\u0001\ufffc]/.test(rawTexts[idx]!)) {
        if (flaggedSet.has(idx)) fallbackIndices.push(idx);
      } else {
        ooxmlIndices.push(idx);
      }
    }
  }

  const applyParsedOrFallback = (idx: number, ooxml: string | null) => {
    const isTrackedCandidate = flaggedSet.has(idx);
    if (!ooxml) {
      if (isTrackedCandidate) fallbackIndices.push(idx);
      return;
    }
    if (!isTrackedCandidate && !ooxml.includes('oMath')) {
      return;
    }
    const parsed = parseWordSingleParagraphOoxml(ooxml);
    // If OOXML parsed to nothing despite non-empty host text (e.g. unexpected wrapper/namespace),
    // fall back to host text reading instead of returning a silent empty string.
    if (
      !parsed ||
      (rawTexts[idx]!.trim().length > 0 &&
        parsed.currentText.trim().length === 0 &&
        !parsed.hasTextRevisions)
    ) {
      if (isTrackedCandidate) fallbackIndices.push(idx);
      return;
    }
    if (!isTrackedCandidate && !parsed.hasMath) {
      return;
    }
    views[idx] = buildRevisionViewFromParsed(rawTexts[idx]!, parsed);
  };

  for (let start = 0; start < ooxmlIndices.length; start += OOXML_REVISION_BATCH_SIZE) {
    const chunk = ooxmlIndices.slice(start, start + OOXML_REVISION_BATCH_SIZE);
    try {
      const results = chunk.map((idx) => ({ idx, res: paragraphs[idx]!.getOoxml() }));
      await context.sync();
      for (const { idx, res } of results) {
        applyParsedOrFallback(idx, res.value || null);
      }
    } catch {
      // Retry individually so one malformed paragraph (e.g. Word Web ooxmlIsMalformated) doesn't spoil the chunk
      for (const idx of chunk) {
        try {
          const single = paragraphs[idx]!.getOoxml();
          await context.sync();
          applyParsedOrFallback(idx, single.value || null);
        } catch {
          if (flaggedSet.has(idx)) fallbackIndices.push(idx);
        }
      }
    }
  }

  // Fallback path for image-bearing paragraphs or platforms where getOoxml() threw
  for (const idx of fallbackIndices) {
    const rawText = rawTexts[idx]!;
    const tcItems = detectedApi16Ok ? tcCols[idx]?.items || [] : [];
    const deletedTcTexts = tcItems
      .filter((tc) => String(tc.type) === 'Deleted' && tc.text)
      .map((tc) => tc.text);
    const addedTcTexts = tcItems
      .filter((tc) => String(tc.type) === 'Added' && tc.text)
      .map((tc) => tc.text);
    const hasDeletedTc = tcItems.some((tc) => String(tc.type) === 'Deleted');
    const hasAddedTc = tcItems.some((tc) => String(tc.type) === 'Added');

    if (detectedApi17Ok && textCurrentRes[idx] && textWithDelRes[idx]) {
      const cur = textCurrentRes[idx]!.value;
      const withDel = textWithDelRes[idx]!.value;
      if (cur.trim().length === 0 && (withDel.trim().length > 0 || hasDeletedTc)) {
        views[idx] = {
          currentText: '',
          rawText,
          revisionStatus: 'deleted',
          deletedText: withDel || rawText,
        };
        continue;
      }
      if (cur !== withDel) {
        views[idx] = {
          currentText: cur,
          rawText,
          revisionStatus: 'modified',
          ...(deletedTcTexts.length > 0 ? { deletedSegments: deletedTcTexts } : {}),
          ...(addedTcTexts.length > 0 ? { insertedSegments: addedTcTexts } : {}),
        };
        continue;
      }
      if (hasAddedTc) {
        const addedLen = addedTcTexts.reduce((sum, s) => sum + s.length, 0);
        views[idx] = {
          currentText: rawText,
          rawText,
          revisionStatus:
            !hasDeletedTc && addedLen > 0 && addedLen >= cur.trim().length ? 'inserted' : 'modified',
          ...(addedTcTexts.length > 0 ? { insertedSegments: addedTcTexts } : {}),
        };
        continue;
      }
    }

    if (hasApi14) {
      try {
        const reviewed = paragraphs[idx]!.getReviewedText(Word.ChangeTrackingVersion.current);
        await context.sync();
        const cur = reviewed.value;
        if (cur.trim().length === 0 && rawText.trim().length > 0 && (hasDeletedTc || !detectedApi16Ok)) {
          views[idx] = {
            currentText: '',
            rawText,
            revisionStatus: 'deleted',
            deletedText: rawText,
          };
          continue;
        }
        if (cur !== rawText) {
          views[idx] = {
            currentText: cur,
            rawText,
            revisionStatus: 'modified',
            ...(deletedTcTexts.length > 0 ? { deletedSegments: deletedTcTexts } : {}),
            ...(addedTcTexts.length > 0 ? { insertedSegments: addedTcTexts } : {}),
          };
          continue;
        }
      } catch {
        // Keep rawText safely if getReviewedText is unsupported or throws
      }
    }

    if (hasDeletedTc || hasAddedTc) {
      views[idx] = {
        currentText: rawText,
        rawText,
        revisionStatus: 'modified',
        ...(deletedTcTexts.length > 0 ? { deletedSegments: deletedTcTexts } : {}),
        ...(addedTcTexts.length > 0 ? { insertedSegments: addedTcTexts } : {}),
      };
    }
  }

  return views;
}

/**
 * Inspects a Word.Range (selection, search hit, or tracked-change range) for Track Changes
 * and native OMML math formulas.
 */
async function inspectRangeRevision(
  context: Word.RequestContext,
  range: Word.Range,
  rawText: string,
  options?: {
    bodyHasTrackedChanges?: boolean | null;
    skipTrackedCheck?: boolean;
    hasInlinePicture?: boolean;
    includeMathOoxml?: boolean;
  },
): Promise<ParagraphRevisionView> {
  const defaultView: ParagraphRevisionView = {
    currentText: rawText,
    rawText,
    revisionStatus: 'none',
  };

  const includeMathOoxml = options?.includeMathOoxml !== false;
  let rangeHasTracked = options?.bodyHasTrackedChanges !== false;

  if (rangeHasTracked && !options?.skipTrackedCheck && supportsWordApi('1.6')) {
    try {
      const firstTc = range.getTrackedChanges().getFirstOrNullObject();
      firstTc.load('isNullObject');
      await context.sync();
      if (firstTc.isNullObject) {
        rangeHasTracked = false;
      }
    } catch {
      // Continue conservatively
    }
  }

  if (!rangeHasTracked && !includeMathOoxml) {
    return defaultView;
  }

  let hasPic = options?.hasInlinePicture;
  if (hasPic === undefined) {
    try {
      const firstPic = range.inlinePictures.getFirstOrNullObject();
      firstPic.load('isNullObject');
      await context.sync();
      hasPic = !firstPic.isNullObject;
    } catch {
      hasPic = /[\u0001\ufffc]/.test(rawText);
    }
  }

  if (!hasPic && typeof range.getOoxml === 'function') {
    try {
      const ooxmlRes = range.getOoxml();
      await context.sync();
      const rawOoxml = ooxmlRes.value || '';
      if (rangeHasTracked || rawOoxml.includes('oMath')) {
        const parsed = parseWordRangeOoxml(rawOoxml);
        if (parsed && (rangeHasTracked || parsed.hasMath)) {
          return buildRevisionViewFromParsed(rawText, parsed);
        }
      }
    } catch {
      // Fall through to getReviewedText
    }
  }

  if (!rangeHasTracked) {
    return defaultView;
  }

  if (supportsWordApi('1.4')) {
    try {
      const reviewed = range.getReviewedText(Word.ChangeTrackingVersion.current);
      await context.sync();
      const cur = reviewed.value;
      if (cur.trim().length === 0 && rawText.trim().length > 0) {
        return {
          currentText: '',
          rawText,
          revisionStatus: 'deleted',
          deletedText: rawText,
        };
      }
      if (cur !== rawText) {
        return {
          currentText: cur,
          rawText,
          revisionStatus: 'modified',
        };
      }
    } catch {
      // Return rawText safely
    }
  }

  return defaultView;
}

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
  options?: { hasTrackedChanges?: boolean | null },
): Promise<AppliedDiffResult> {
  const hasDesktop14 = supportsWordApiDesktop('1.4');
  targetRange.load(hasDesktop14 ? 'text,start,end' : 'text');
  const rangeTrackedProbe =
    options?.hasTrackedChanges === false ? null : queueHasTrackedChangesProbe(targetRange);
  await context.sync();

  const rawOldText = targetRange.text;
  const normalizedNew = newTextRaw.replace(/\r\n/g, '\n');
  const trimmedTrailingCr =
    rawOldText.endsWith('\r') && !normalizedNew.endsWith('\r') && !normalizedNew.endsWith('\n');
  const rawOldWithoutCr = trimmedTrailingCr ? rawOldText.slice(0, -1) : rawOldText;

  let oldText = rawOldWithoutCr;
  let hasPreExistingDeletions = false;
  let rangeMathObjects: ParsedWordMathObject[] = [];
  const rangeHasTracked = readHasTrackedChangesProbe(rangeTrackedProbe);

function decodeSimpleXmlText(text: string): string {
  return text
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

function extractFlatTextFromOmmlXml(rawOmmlXml: string): string {
  if (!rawOmmlXml) return '';
  const parts: string[] = [];
  const re = /<(?:[a-zA-Z0-9_-]+:)?(?:t|delText)(?:\s[^>]*)?>([\s\S]*?)<\/(?:[a-zA-Z0-9_-]+:)?(?:t|delText)>/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(rawOmmlXml)) !== null) {
    parts.push(decodeSimpleXmlText(m[1] || ''));
  }
  return parts.join('');
}

function locateMathSpansInText(
  oldText: string,
  mathObjects: ParsedWordMathObject[],
): Array<{ start: number; end: number }> {
  const spans: Array<{ start: number; end: number }> = [];
  let cursor = 0;
  for (const mo of mathObjects) {
    const flat = extractFlatTextFromOmmlXml(mo.rawOmmlXml);
    const candidates = Array.from(
      new Set([mo.linearizedText, flat, flat.replace(/\s+/g, '')].filter((s) => s && s.length > 0)),
    );
    let matched = false;
    for (const cand of candidates) {
      const idx = oldText.indexOf(cand, cursor);
      if (idx >= 0) {
        spans.push({ start: idx, end: idx + cand.length });
        cursor = idx + cand.length;
        matched = true;
        break;
      }
    }
    if (!matched) {
      for (const cand of candidates) {
        const idx = oldText.indexOf(cand);
        if (idx >= 0) {
          spans.push({ start: idx, end: idx + cand.length });
          matched = true;
          break;
        }
      }
    }
  }
  return spans;
}

function checkHunksTouchMath(
  hunks: TextDiffHunk[],
  mathObjects: ParsedWordMathObject[],
  mathSpans: Array<{ start: number; end: number }>,
): boolean {
  if (mathObjects.length === 0) return false;
  for (const h of hunks) {
    if (h.oldText && h.oldText.includes('[OMML_FORMULA:')) return true;
    // Exact offset overlap check (catches single-char edits, collapsed spans, AND pure insertions inside formulas)
    for (const sp of mathSpans) {
      if (h.kind === 'insert') {
        if (h.start > sp.start && h.start < sp.end) return true;
      } else {
        if (h.start < sp.end && h.end > sp.start) return true;
      }
    }
    // Fallback text check against both linearized and raw flattened OMML representations
    if (h.oldText) {
      for (const mo of mathObjects) {
        const flat = extractFlatTextFromOmmlXml(mo.rawOmmlXml);
        for (const repr of [mo.linearizedText, flat]) {
          if (!repr) continue;
          if (
            h.oldText.includes(repr) ||
            (h.oldText.length >= 2 && repr.includes(h.oldText)) ||
            (repr.length <= 2 && repr.includes(h.oldText))
          ) {
            return true;
          }
        }
      }
    }
  }
  return false;
}

  if (
    rangeHasTracked === true ||
    (rangeHasTracked === null && options?.hasTrackedChanges !== false)
  ) {
    const revView = await inspectRangeRevision(context, targetRange, rawOldWithoutCr, {
      skipTrackedCheck: rangeHasTracked === true,
    });
    if (revView.hasMath && revView.mathObjects && revView.mathObjects.length > 0) {
      rangeMathObjects = revView.mathObjects;
    }
    if (revView.revisionStatus === 'deleted' && normalizedNew.trim().length === 0) {
      return {
        applied: false,
        unchanged: true,
        fineGrained: false,
        method: 'noop',
        editCount: 0,
        edits: [],
      };
    }
    if (revView.deletedText && revView.deletedText.length > 0) {
      hasPreExistingDeletions = true;
      oldText = revView.currentText;
    }
  }

  // Always check targetRange OOXML directly if mathObjects wasn't already populated
  // (covers normal non-tracked ranges AND tracked ranges containing inline pictures).
  if (rangeMathObjects.length === 0 && typeof targetRange.getOoxml === 'function') {
    try {
      const ooxmlRes = targetRange.getOoxml();
      await context.sync();
      const rawOoxml = ooxmlRes.value || '';
      if (rawOoxml && rawOoxml.includes('oMath')) {
        const parsedMath = parseWordRangeOoxml(rawOoxml);
        if (parsedMath?.hasMath && parsedMath.mathObjects && parsedMath.mathObjects.length > 0) {
          rangeMathObjects = parsedMath.mathObjects;
        }
      }
    } catch {
      // ignore on mocks/hosts without range.getOoxml()
    }
  }

  const rangeHasMath = rangeMathObjects.length > 0;
  const mathSpans = rangeHasMath ? locateMathSpansInText(oldText, rangeMathObjects) : [];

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

  if (rangeHasMath && checkHunksTouchMath(diff.hunks, rangeMathObjects, mathSpans)) {
    throw new Error(
      '目标段落包含原生 Word 公式对象（OMML），已阻止纯文本修改覆盖公式以防结构失真；请仅对公式旁的正文执行局部替换。',
    );
  }

  // If line breaks differ structurally (multi-paragraph edit inside a single range), replace directly.
  const hasLineBreakChange =
    /[\r\n]/.test(oldText) || /[\r\n]/.test(normalizedNew);

  const wholeReplaceFallback = async (): Promise<AppliedDiffResult> => {
    if (rangeHasMath) {
      throw new Error(
        '目标段落包含原生 Word 公式对象（OMML），已阻止纯文本整段替换以保护公式 XML、超链接与修订边界；请仅对公式旁的正文执行局部替换。',
      );
    }
    if (trimmedTrailingCr && hasDesktop14) {
      const inner = targetRange.getRange(Word.RangeLocation.whole);
      inner.start = targetRange.start;
      inner.end = targetRange.end - 1;
      inner.load('text');
      await context.sync();
      if (inner.text === rawOldWithoutCr) {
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
    // Re-check OMML protection after collapsing scattered edits into a single span
    if (rangeHasMath && checkHunksTouchMath(hunksToApply, rangeMathObjects, mathSpans)) {
      throw new Error(
        '目标段落包含原生 Word 公式对象（OMML），合并后的大范围局部修改会跨越并覆盖原生公式；请拆分为公式前后各自的局部替换。',
      );
    }
  }

  const baseStart = hasDesktop14 ? targetRange.start : -1;
  const spanMatchesPlainText =
    !hasPreExistingDeletions &&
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

type WordUndoSnapshot = (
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
    }
) & { seq: number; docId?: string };

export type ParsedResolveTrackedChanges =
  | {
      ok: true;
      action: 'accept' | 'reject';
      containsText: string;
      paragraphIndex?: number;
      scope: 'filtered' | 'all';
    }
  | {
      ok: false;
      error: string;
    };

export function parseResolveTrackedChangesArgs(
  rawArgs: Record<string, unknown> | undefined,
): ParsedResolveTrackedChanges {
  if (!rawArgs || typeof rawArgs !== 'object' || Array.isArray(rawArgs) || '_raw' in rawArgs) {
    return { ok: false, error: 'word_resolve_tracked_changes 参数对象无效或已截断' };
  }
  const rawAction = rawArgs.action;
  if (rawAction !== 'accept' && rawAction !== 'reject') {
    return {
      ok: false,
      error: `word_resolve_tracked_changes 缺少有效的 action 参数（必须为 "accept" 或 "reject"，收到 ${JSON.stringify(rawAction)}）`,
    };
  }
  let paragraphIndex: number | undefined;
  if (rawArgs.paragraphIndex !== undefined && rawArgs.paragraphIndex !== null) {
    if (
      typeof rawArgs.paragraphIndex !== 'number' ||
      !Number.isInteger(rawArgs.paragraphIndex) ||
      rawArgs.paragraphIndex < 0
    ) {
      return { ok: false, error: 'paragraphIndex 必须是 >= 0 的整数' };
    }
    paragraphIndex = rawArgs.paragraphIndex;
  }
  let containsText = '';
  if (rawArgs.containsText !== undefined && rawArgs.containsText !== null) {
    if (typeof rawArgs.containsText !== 'string') {
      return { ok: false, error: 'containsText 必须为字符串' };
    }
    containsText = rawArgs.containsText;
  }
  const rawScope = rawArgs.scope;
  if (rawScope !== undefined && rawScope !== null && rawScope !== 'all' && rawScope !== 'filtered') {
    return {
      ok: false,
      error: `word_resolve_tracked_changes 的 scope 无效（仅支持 "all" 或 "filtered"，收到 ${JSON.stringify(rawScope)}）`,
    };
  }
  const hasFilter = paragraphIndex !== undefined || containsText.trim().length > 0;
  if (rawScope === 'all' && hasFilter) {
    return {
      ok: false,
      error: '参数 scope="all" 与筛选条件（paragraphIndex / containsText）冲突，请只选择其一。',
    };
  }
  if (rawScope === 'filtered' && !hasFilter) {
    return {
      ok: false,
      error: '参数 scope="filtered" 必须同时指定 paragraphIndex 或 containsText 筛选条件，已阻止扩大到全文。',
    };
  }
  if (!hasFilter) {
    const explicitAll = rawScope === 'all';
    if (!explicitAll) {
      return {
        ok: false,
        error:
          '未指定 paragraphIndex 或 containsText 筛选范围；如需批量处理正文全部修订，必须显式传入 scope: "all"',
      };
    }
    return {
      ok: true,
      action: rawAction,
      containsText: '',
      scope: 'all',
    };
  }
  return {
    ok: true,
    action: rawAction,
    containsText,
    ...(paragraphIndex !== undefined ? { paragraphIndex } : {}),
    scope: 'filtered',
  };
}

function formatResolveTrackedChangesPreview(
  parsed: Extract<ParsedResolveTrackedChanges, { ok: true }>,
): string {
  const verb = parsed.action === 'accept' ? '接受' : '拒绝';
  if (parsed.scope === 'all') {
    return `批量${verb}正文全部修订记录（全篇范围）`;
  }
  const parts: string[] = [];
  if (parsed.paragraphIndex !== undefined) {
    parts.push(`第 ${parsed.paragraphIndex + 1} 段`);
  }
  if (parsed.containsText) {
    parts.push(`包含「${parsed.containsText.slice(0, 24)}」`);
  }
  return `${verb}${parts.join('且')}的修订记录`;
}

export class WordHostAdapter implements HostAdapter {
  readonly host = 'word' as const;
  readonly displayName = 'Word';

  private undoStack: WordUndoSnapshot[] = [];
  private nextMutationSeq = 0;
  private structureCache: {
    docKey: string;
    totalParas: number;
    totalTables: number;
    totalTrackedChanges: number | null;
    rawHeadingSignature: string;
    headings: Array<{
      idx: number;
      text: string;
      style: string;
      revisionStatus?: WordRevisionStatus;
    }>;
    capturedAt: number;
  } | null = null;

  invalidateStructureCache(): void {
    this.structureCache = null;
  }

  private pushUndo(
    entry:
      | Omit<Extract<WordUndoSnapshot, { kind: 'crop-com' }>, 'seq' | 'docId'>
      | Omit<Extract<WordUndoSnapshot, { kind: 'table-layout-com' }>, 'seq' | 'docId'>
      | Omit<Extract<WordUndoSnapshot, { kind: 'table-layout-js' }>, 'seq' | 'docId'>,
  ): number {
    const seq = ++this.nextMutationSeq;
    this.undoStack.push({
      ...entry,
      seq,
      docId: getOfficeDocumentFileName(),
    } as WordUndoSnapshot);
    if (this.undoStack.length > 20) this.undoStack.shift();
    return seq;
  }

  getUndoState(): UndoCapability {
    const top = this.undoStack[this.undoStack.length - 1];
    return top ? { canUndo: true, label: `回退 ${top.label}` } : { canUndo: false };
  }

  getUndoDepth(): number {
    return this.undoStack.length;
  }

  getMutationSequence(): number {
    return this.nextMutationSeq;
  }

  getTurnUndoSummary(sinceSequence: number): {
    count: number;
    restorableCount: number;
    nonRestorableLabels: string[];
  } {
    const matching = this.undoStack.filter((item) => item.seq > sinceSequence);
    return {
      count: matching.length,
      restorableCount: matching.length,
      nonRestorableLabels: [],
    };
  }

  async undoSinceSequence(sinceSequence: number): Promise<{
    ok: boolean;
    undoneCount: number;
    message: string;
    restoredItems?: string[];
    unrestoredItems?: string[];
  }> {
    let targetDepth = this.undoStack.length;
    while (targetDepth > 0 && this.undoStack[targetDepth - 1]!.seq > sinceSequence) {
      targetDepth -= 1;
    }
    return this.undoToDepth(targetDepth);
  }

  async undoToDepth(
    targetDepth: number,
  ): Promise<{
    ok: boolean;
    undoneCount: number;
    message: string;
    restoredItems?: string[];
    unrestoredItems?: string[];
  }> {
    const safeTarget = Math.max(0, Math.floor(targetDepth));
    let undoneCount = 0;
    const restoredItems: string[] = [];
    while (this.undoStack.length > safeTarget) {
      const topLabel = this.undoStack[this.undoStack.length - 1]?.label || '修改';
      const res = await this.undoLastMutation();
      if (!res.ok) {
        return {
          ok: false,
          undoneCount,
          restoredItems,
          unrestoredItems: [topLabel],
          message: `已回退 ${undoneCount} 步，后续回退失败（原快照已保留，可重试）：${res.message}`,
        };
      }
      restoredItems.push(topLabel);
      undoneCount += 1;
    }
    return {
      ok: true,
      undoneCount,
      restoredItems,
      unrestoredItems: [],
      message: undoneCount > 0 ? `已回滚本轮 ${undoneCount} 步修改` : '无可回滚记录',
    };
  }

  async undoLastMutation(): Promise<{ ok: boolean; message: string }> {
    // Peek first; pop ONLY after restore & sync succeed so failures retain the snapshot for retry
    const snap = this.undoStack[this.undoStack.length - 1];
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
      this.undoStack.pop();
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
      this.undoStack.pop();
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
      this.undoStack.pop();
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
        const selTrackedProbe = queueHasTrackedChangesProbe(sel);
        await context.sync();

        const rawSelectedText = sel.text
          .replace(/\r\n/g, '\n')
          .replace(/\r/g, '\n')
          .replace(/[\u0007\u0001]/g, '')
          .trim();

        if (!rawSelectedText) {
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

        let text = rawSelectedText;
        let selectionRevisionLabel = '';
        if (readHasTrackedChangesProbe(selTrackedProbe) === true && inlinePics.items.length === 0) {
          const rev = await inspectRangeRevision(context, sel, rawSelectedText, {
            skipTrackedCheck: true,
            hasInlinePicture: false,
          });
          if (rev.revisionStatus === 'deleted') {
            text = `[修订模式已删除内容] ${rev.deletedText || rawSelectedText}`;
            selectionRevisionLabel = '已修订删除';
          } else if (rev.revisionStatus === 'modified' && rev.currentText.trim().length > 0) {
            text = rev.currentText.trim();
            selectionRevisionLabel = '含待审修订';
          }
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

          if (selectionRevisionLabel) {
            locationParts.push(selectionRevisionLabel);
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

      // Load ONLY lightweight style names across paragraphs (never full-document items/text)
      selection.load('text');
      paragraphs.load('items/style');
      tables.load('items');

      const hasTrackApi = supportsWordApi('1.4');
      const hasTrackRead = supportsWordApi('1.6');
      const tracked = hasTrackRead ? body.getTrackedChanges() : null;
      if (tracked) tracked.load('items/type');
      if (hasTrackApi) {
        context.document.load('changeTrackingMode');
      }
      await context.sync();

      const rawSelText = selection.text.trim();
      const totalParas = paragraphs.items.length;
      const totalTables = tables.items.length;
      const trackingState = hasTrackApi ? String(context.document.changeTrackingMode) : 'Unknown';
      const totalTrackedChanges = tracked ? tracked.items.length : null;
      const bodyHasTrackedChanges =
        totalTrackedChanges !== null ? totalTrackedChanges > 0 : null;

      let selView: ParagraphRevisionView | null = null;
      if (rawSelText.length > 0) {
        selView = await inspectRangeRevision(context, selection, rawSelText, {
          bodyHasTrackedChanges,
        });
      }
      const selText = selView ? selView.currentText.trim() : rawSelText;

      const docKey = getOfficeDocumentFileName() || '';
      const now = Date.now();
      const cache = this.structureCache;

      // Always verify candidate heading paragraphs' text (<= 25 headings only, NEVER full-body items/text)
      // so manual edits to headings are reflected immediately without stale 15s cache.
      const headingProxies: Array<{ idx: number; para: Word.Paragraph; style: string }> = [];
      for (let idx = 0; idx < paragraphs.items.length && headingProxies.length < 25; idx++) {
        const p = paragraphs.items[idx]!;
        if (/heading|标题|title/i.test(p.style || '')) {
          headingProxies.push({ idx, para: p, style: p.style });
        }
      }

      if (headingProxies.length > 0) {
        for (const h of headingProxies) {
          h.para.load('text');
        }
        await context.sync();
      }

      const rawHeadingCandidates = headingProxies
        .map((h) => ({ idx: h.idx, para: h.para, text: (h.para.text || '').trim(), style: h.style }))
        .filter((h) => h.text.length > 0);

      const rawHeadingSignature = rawHeadingCandidates
        .map((h) => `${h.idx}|${h.style}|${h.text}`)
        .join('\u001e');

      const canReuseOoxmlCache = Boolean(
        cache &&
          cache.docKey === docKey &&
          cache.totalParas === totalParas &&
          cache.totalTables === totalTables &&
          cache.totalTrackedChanges === totalTrackedChanges &&
          cache.rawHeadingSignature === rawHeadingSignature &&
          now - cache.capturedAt < 15_000,
      );

      let headings: Array<{
        idx: number;
        text: string;
        style: string;
        revisionStatus?: WordRevisionStatus;
      }>;

      if (canReuseOoxmlCache && cache) {
        headings = cache.headings;
      } else {
        if (rawHeadingCandidates.length > 0 && bodyHasTrackedChanges !== false) {
          const headingViews = await inspectParagraphsRevisions(
            context,
            rawHeadingCandidates.map((h) => h.para),
            rawHeadingCandidates.map((h) => h.text),
            { bodyHasTrackedChanges },
          );
          headings = rawHeadingCandidates
            .map((h, i) => ({
              idx: h.idx,
              text: headingViews[i]!.currentText.trim(),
              style: h.style,
              revisionStatus: headingViews[i]!.revisionStatus,
            }))
            .filter((h) => h.revisionStatus !== 'deleted' && h.text.length > 0)
            .slice(0, 15);
        } else {
          headings = rawHeadingCandidates.slice(0, 15).map((h) => ({
            idx: h.idx,
            text: h.text,
            style: h.style,
          }));
        }

        this.structureCache = {
          docKey,
          totalParas,
          totalTables,
          totalTrackedChanges,
          rawHeadingSignature,
          headings,
          capturedAt: now,
        };
      }

      const badgeParts: string[] = [];
      if (rawSelText.length > 0) {
        if (selView?.revisionStatus === 'deleted') {
          badgeParts.push('已选中已删修订');
        } else {
          badgeParts.push(`已选中 ${selText.length} 字`);
        }
      }
      badgeParts.push(`共 ${totalParas} 段`);
      if (totalTables > 0) badgeParts.push(`${totalTables} 表`);
      if (hasTrackApi) {
        badgeParts.push(
          trackingState === Word.ChangeTrackingMode.off ? '修订:关' : '修订:开',
        );
      }
      if (totalTrackedChanges && totalTrackedChanges > 0) {
        badgeParts.push(`${totalTrackedChanges} 待审修订`);
      }

      const trackedStatText =
        totalTrackedChanges !== null
          ? `，待审修订=${totalTrackedChanges} 条`
          : '';
      const promptLines = [
        `- 文档统计：共 ${totalParas} 个段落，${totalTables} 张表格，原生修订状态=${trackingState}${trackedStatText}`,
      ];

      if (rawSelText) {
        if (selView?.revisionStatus === 'deleted') {
          promptLines.push(
            `- 当前选中内容为【修订模式中已标记删除的内容】（当前生效正文为空，已划删除线）：\n"""\n${(selView.deletedText || rawSelText).slice(0, 3000)}\n"""`,
          );
        } else if (selView?.revisionStatus === 'modified' && selView.annotatedText) {
          promptLines.push(
            `- 当前选中文本（含待审修订，当前生效正文 ${selText.length} 字）：\n"""\n${selText.slice(0, 2000)}\n"""\n  修订对照（[-已删-]{+新增+}）：\n"""\n${selView.annotatedText.slice(0, 2000)}\n"""`,
          );
        } else {
          promptLines.push(
            `- 当前选中文本（${selText.length} 字${selView?.revisionStatus === 'inserted' ? '，修订模式新增' : ''}）：\n"""\n${selText.slice(0, 3000)}\n"""`,
          );
        }
      } else {
        promptLines.push('- 当前未选中特定文本（光标处无选区）。');
      }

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
        selectionText: selText || rawSelText || undefined,
      };
    });
  }

  getSystemPromptAddon(): string {
    return [
      '你是 Word 专业文档编辑与合同审阅专家（对标 Claude for Word 体验）：',
      '1. 修改正文时优先调用 `word_propose_edit` 并保持 `trackChanges: true`，以 Word 原生红线修订（Tracked Changes）形式提交建议，让用户可逐条接受或拒绝。',
      '2. **正确识别已有修订（Tracked Changes）**：`word_read_paragraphs` / `word_read_selection` / `word_search_text` / `word_get_outline` / `word_read_tables` 中的 `text`（或 `values`）均为**当前生效正文（已自动排除修订删除的文字）**。若某段返回 `revisionStatus: "deleted"`，说明**整段已在修订模式中被标记为删除（待接受）**，**绝不要将其当成仍存在的正文或重复段落，也不要再提议删除它**；若返回 `revisionStatus: "inserted"`，说明该段是修订模式新增的待审段落；若返回 `revisionStatus: "modified"`，可参考 `annotatedText`（`[-已删-]{+新增+}`）与 `deletedSegments` 准确区分哪些字词已被删、哪些仍有效。需要查看全文全部修订时可分页调用 `word_read_comments_and_revisions`（支持 `offset`/`limit` 或 `paragraphIndex`）。',
      '3. 局部改词优先用 `operation: "replace_text"`（配合 `paragraphIndex` 与需要修改的最小精确 `searchText` 词组，避免为改几个字传入整句或使用 `replace_paragraph` 重写整段）。即使传入较长句子或选区，工具也会自动执行字/词级最小 Diff，仅对变化字词生成红线修订，保留其余文字与格式。',
      '4. 审阅风险条款或学术批注时，可同时结合 `word_add_comment` 留评与 `word_propose_edit` 给修改案。',
      '5. **图片插图、图表与裁剪**：插入配图或 AI 生成插画时调用 `word_insert_image`；插入流程图/架构图/时序图调用 `word_insert_diagram`（支持 Mermaid / SVG）；要求裁掉 Word 图片空白边框、去白边/透明边或按比例裁剪现有图片时，直接调用 `word_crop_image`（Windows 桌面版通过 Word COM `PictureFormat.Crop` 执行原生无损裁剪，支持撤销）。',
      '6. **表格编辑与原位排版**：修改表格单元格文本或增删行列时，先调 `word_read_tables` 确认索引，再调用 `word_edit_table`；**调整现有表格的列宽、列间距/单元格边距、尽量让每行不换行、表格对齐或行高时，直接调用 `word_format_table`**（如 `autoFit: "fit_single_line"` 或指定 `columnWidthsPt` / `cellPadding`）。`word_format_table` 仅修改布局属性，**100% 原位保留 Word 原生数学公式（OMML）、合并单元格与富文本格式**；严禁用 `word_insert_formatted_html` 重建并覆盖原有表格。',
      '7. 在总结和答复中请务必附带可点击段落引用，例如 `[[word:p:5|第6段]]` 或 `[[word:search:违约责任|违约条款]]`。',
    ].join('\n');
  }

  getTools(): ToolDefinition[] {
    return WORD_TOOLS;
  }

  validateToolCall(
    call: ToolCallRequest,
  ):
    | { ok: true; normalizedCall?: ToolCallRequest; preview?: string }
    | { ok: false; error: string } {
    if (call.name === 'word_resolve_tracked_changes') {
      const parsed = parseResolveTrackedChangesArgs(call.args);
      if (!parsed.ok) {
        return { ok: false, error: parsed.error };
      }
      const normalizedArgs: Record<string, unknown> = {
        action: parsed.action,
        scope: parsed.scope,
      };
      if (parsed.paragraphIndex !== undefined) {
        normalizedArgs.paragraphIndex = parsed.paragraphIndex;
      }
      if (parsed.containsText) {
        normalizedArgs.containsText = parsed.containsText;
      }
      const normalizedCall: ToolCallRequest = { ...call, args: normalizedArgs };
      return {
        ok: true,
        normalizedCall,
        preview: formatResolveTrackedChangesPreview(parsed),
      };
    }
    return { ok: true };
  }

  private async collectMatchingTrackedChanges(
    context: Word.RequestContext,
    parsed: Extract<ParsedResolveTrackedChanges, { ok: true }>,
  ): Promise<{
    totalInScope: number;
    matched: Array<{
      index: number;
      tc: Word.TrackedChange;
      type: string;
      author: string;
      text: string;
      fingerprint: string;
    }>;
  }> {
    const body = context.document.body;
    let scope: Word.Body | Word.Paragraph = body;
    if (parsed.paragraphIndex !== undefined) {
      if (!Number.isFinite(parsed.paragraphIndex) || parsed.paragraphIndex < 0) {
        throw new Error('paragraphIndex 必须是 >= 0 的整数');
      }
      const paras = body.paragraphs;
      paras.load('items');
      await context.sync();
      const targetPara = paras.items[parsed.paragraphIndex];
      if (!targetPara) {
        throw new Error(`段落索引 ${parsed.paragraphIndex} 越界（共 ${paras.items.length} 段）`);
      }
      scope = targetPara;
    }

    const changes = scope.getTrackedChanges();
    changes.load('items/text,items/type,items/author');
    await context.sync();

    // Always recover empty Deleted TrackedChange.text via OOXML (#5188) so preview, lock fingerprint,
    // and execution share the EXACT same matched revision set.
    const resolvedTexts = new Map<number, string>();
    const emptyDelIndices: number[] = [];
    changes.items.forEach((tc, idx) => {
      if (!tc.text && String(tc.type) === 'Deleted') {
        emptyDelIndices.push(idx);
      }
    });
    for (let s = 0; s < emptyDelIndices.length; s += OOXML_REVISION_BATCH_SIZE) {
      const chunk = emptyDelIndices.slice(s, s + OOXML_REVISION_BATCH_SIZE);
      try {
        const batch = chunk.map((idx) => ({
          idx,
          res: changes.items[idx]!.getRange().getOoxml(),
        }));
        await context.sync();
        for (const { idx, res } of batch) {
          const parsedXml = parseWordRangeOoxml(res.value || '');
          if (parsedXml) {
            resolvedTexts.set(
              idx,
              parsedXml.deletedText || parsedXml.originalText || parsedXml.currentText,
            );
          }
        }
      } catch {
        // Best-effort OOXML recovery
      }
    }

    const matched: Array<{
      index: number;
      tc: Word.TrackedChange;
      type: string;
      author: string;
      text: string;
      fingerprint: string;
    }> = [];
    changes.items.forEach((tc, idx) => {
      const effectiveText = tc.text || resolvedTexts.get(idx) || '';
      if (parsed.containsText && !effectiveText.includes(parsed.containsText)) return;
      const typeStr = String(tc.type || '');
      const authorStr = String((tc as { author?: unknown }).author || '');
      matched.push({
        index: idx,
        tc,
        type: typeStr,
        author: authorStr,
        text: effectiveText,
        fingerprint: `${idx}|${typeStr}|${authorStr}|${effectiveText}`,
      });
    });

    return {
      totalInScope: changes.items.length,
      matched,
    };
  }

  async captureTargetLock(call?: ToolCallRequest): Promise<HostTargetLock | null> {
    const docKey = getOfficeDocumentFileName() || 'document';
    if (call?.name === 'word_resolve_tracked_changes') {
      const parsed = parseResolveTrackedChangesArgs(call.args);
      if (!parsed.ok) return null;
      if (!supportsWordApi('1.6') || typeof Word === 'undefined' || !Word?.run) {
        return {
          targetId: `${docKey}::tracked_changes`,
          label: docKey,
          meta: { kind: 'doc_only', docKey },
        };
      }
      const snapshot = await Word.run((context) =>
        this.collectMatchingTrackedChanges(context, parsed),
      );
      const fingerprints = snapshot.matched.map((m) => m.fingerprint);
      return {
        targetId: `${docKey}::tracked_changes`,
        version: `${snapshot.totalInScope}::${fingerprints.join('\u001e')}`,
        label: `${docKey}（${snapshot.matched.length} 条修订）`,
        meta: {
          kind: 'tracked_changes',
          docKey,
          matchedCount: snapshot.matched.length,
          totalInScope: snapshot.totalInScope,
          fingerprints,
        },
      };
    }

    return {
      targetId: docKey,
      label: docKey,
      meta: { kind: 'doc_only', docKey },
    };
  }

  async verifyTargetLock(
    lock: HostTargetLock,
    call?: ToolCallRequest,
  ): Promise<{ ok: true } | { ok: false; reason: string }> {
    const meta = lock.meta || {};
    const expectedDocKey = typeof meta.docKey === 'string' ? meta.docKey : '';
    const currentDocKey = getOfficeDocumentFileName() || 'document';
    if (expectedDocKey && currentDocKey !== expectedDocKey) {
      return {
        ok: false,
        reason: `审批期间目标 Word 文档已从「${expectedDocKey}」切换为「${currentDocKey}」`,
      };
    }
    if (meta.kind === 'tracked_changes' && call?.name === 'word_resolve_tracked_changes') {
      const parsed = parseResolveTrackedChangesArgs(call.args);
      if (!parsed.ok) {
        return { ok: false, reason: parsed.error };
      }
      if (!supportsWordApi('1.6') || typeof Word === 'undefined' || !Word?.run) {
        return { ok: false, reason: 'Word 修订接口当前不可用' };
      }
      const current = await Word.run((context) =>
        this.collectMatchingTrackedChanges(context, parsed),
      );
      const expectedFingerprints = Array.isArray(meta.fingerprints)
        ? (meta.fingerprints as string[])
        : [];
      const currentFingerprints = current.matched.map((m) => m.fingerprint);
      if (
        expectedFingerprints.length !== currentFingerprints.length ||
        expectedFingerprints.some((fp, idx) => fp !== currentFingerprints[idx])
      ) {
        return {
          ok: false,
          reason:
            '审批期间待处理的修订记录内容或集合已发生变化（即使数量相同，内容也已不同），已暂停执行以防误操作',
        };
      }
    }
    return { ok: true };
  }

  async prepareActionPreview(
    call: ToolCallRequest,
    targetLock?: HostTargetLock | null,
  ): Promise<string | null> {
    if (call.name !== 'word_resolve_tracked_changes') return null;
    const parsed = parseResolveTrackedChangesArgs(call.args);
    if (!parsed.ok) return `参数无效（已阻止）：${parsed.error}`;
    const base = formatResolveTrackedChangesPreview(parsed);
    if (
      targetLock?.meta?.kind === 'tracked_changes' &&
      typeof targetLock.meta.matchedCount === 'number'
    ) {
      return `${base}（预计影响 ${targetLock.meta.matchedCount} 条修订）`;
    }
    if (!supportsWordApi('1.6') || typeof Word === 'undefined' || !Word?.run) {
      return base;
    }
    try {
      const snapshot = await Word.run((context) =>
        this.collectMatchingTrackedChanges(context, parsed),
      );
      return `${base}（预计影响 ${snapshot.matched.length} 条修订）`;
    } catch {
      // Fall back to base preview if Word is transiently busy or mocked minimally
    }
    return base;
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
        return a.paragraphIndex !== undefined
          ? `读取第 ${Number(a.paragraphIndex) + 1} 段的批注与修订记录`
          : '读取审阅批注与修订记录';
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
      case 'word_insert_formatted_html': {
        const loc =
          a.location === 'selection'
            ? '当前选区'
            : a.location === 'after_paragraph'
              ? typeof a.paragraphIndex === 'number' && Number.isSafeInteger(a.paragraphIndex) && a.paragraphIndex >= 0
                ? `第 ${a.paragraphIndex + 1} 段后`
                : '（缺少 paragraphIndex）'
              : '文档末尾';
        return `插入格式化章节内容到${loc} (HTML)`;
      }
      case 'word_resolve_tracked_changes': {
        const parsed = parseResolveTrackedChangesArgs(a);
        if (!parsed.ok) {
          return `参数无效（已阻止）：${parsed.error}`;
        }
        return formatResolveTrackedChangesPreview(parsed);
      }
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
              ? typeof a.paragraphIndex === 'number' && Number.isSafeInteger(a.paragraphIndex) && a.paragraphIndex >= 0
                ? `第 ${a.paragraphIndex + 1} 段后`
                : '（缺少 paragraphIndex）'
              : '文档末尾';
        const verb = typeof a.prompt === 'string' && a.prompt.trim() && !a.imageId ? '生成并插入图片到' : '插入图片到';
        return `${verb}${target}`;
      }
      case 'word_insert_diagram': {
        const target =
          a.location === 'selection'
            ? '当前选区'
            : a.location === 'after_paragraph'
              ? typeof a.paragraphIndex === 'number' && Number.isSafeInteger(a.paragraphIndex) && a.paragraphIndex >= 0
                ? `第 ${a.paragraphIndex + 1} 段后`
                : '（缺少 paragraphIndex）'
              : '文档末尾';
        return `渲染并插入 ${a.format === 'svg' ? 'SVG' : 'Mermaid'} 图表到${target}`;
      }
      default:
        return call.name;
    }
  }

  async executeTool(
    call: ToolCallRequest,
    execContext?: ToolExecutionContext,
  ): Promise<ToolCallResult> {
    const finishWrite = (res: ToolCallResult): ToolCallResult => {
      if (res.ok) this.invalidateStructureCache();
      return res;
    };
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
          return finishWrite(await this.execProposeEdit(call));
        case 'word_add_comment':
          return finishWrite(await this.execAddComment(call));
        case 'word_insert_table':
          return finishWrite(await this.execInsertTable(call));
        case 'word_insert_formatted_html':
          return finishWrite(await this.execInsertFormattedHtml(call));
        case 'word_resolve_tracked_changes':
          return finishWrite(await this.execResolveTrackedChanges(call));
        case 'word_crop_image':
          return finishWrite(await this.execCropImage(call));
        case 'word_edit_table':
          return finishWrite(await this.execEditTable(call));
        case 'word_format_table':
          return finishWrite(await this.execFormatTable(call));
        case 'word_insert_image':
          return finishWrite(await this.execInsertImage(call, execContext));
        case 'word_insert_diagram':
          return finishWrite(await this.execInsertDiagram(call, execContext));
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
        const matches = context.document.body.search(escapeWordFindLiteral(target.query), {
          matchCase: false,
          matchWildcards: false,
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
      if (tracked) tracked.load('items/type');
      if (hasComments) context.document.load('changeTrackingMode');

      await context.sync();

      const totalTrackedChanges = tracked ? tracked.items.length : null;
      const bodyHasTrackedChanges =
        totalTrackedChanges !== null ? totalTrackedChanges > 0 : null;

      const rawHeadingItems = paragraphs.items
        .map((p, index) => ({ index, para: p, style: p.style, text: p.text.trim() }))
        .filter((p) => p.text.length > 0 && /heading|标题|title/i.test(p.style));

      let headings: Array<Record<string, unknown>> = [];
      let deletedHeadings: Array<{ index: number; style: string; deletedText: string }> = [];

      if (rawHeadingItems.length > 0) {
        const headingViews = await inspectParagraphsRevisions(
          context,
          rawHeadingItems.map((h) => h.para),
          rawHeadingItems.map((h) => h.text),
          { bodyHasTrackedChanges },
        );
        for (let i = 0; i < rawHeadingItems.length; i++) {
          const item = rawHeadingItems[i]!;
          const view = headingViews[i]!;
          if (view.revisionStatus === 'deleted') {
            deletedHeadings.push({
              index: item.index,
              style: item.style,
              deletedText: view.deletedText || item.text,
            });
          } else if (view.currentText.trim().length > 0) {
            headings.push({
              index: item.index,
              style: item.style,
              text: view.currentText.trim(),
              ...(view.revisionStatus !== 'none' ? { revisionStatus: view.revisionStatus } : {}),
            });
          }
        }
      }

      let nonEmptyPreview: Array<Record<string, unknown>> | undefined;
      if (headings.length === 0) {
        const previewCandidates = paragraphs.items
          .map((p, index) => ({ index, para: p, style: p.style, text: p.text.trim() }))
          .filter((p) => p.text.length > 0)
          .slice(0, 18);
        if (previewCandidates.length > 0) {
          const previewViews = await inspectParagraphsRevisions(
            context,
            previewCandidates.map((p) => p.para),
            previewCandidates.map((p) => p.text),
            { bodyHasTrackedChanges },
          );
          nonEmptyPreview = previewCandidates
            .map((p, i) => ({ item: p, view: previewViews[i]! }))
            .filter(({ view }) => view.revisionStatus !== 'deleted' && view.currentText.trim().length > 0)
            .slice(0, 12)
            .map(({ item, view }) => ({
              index: item.index,
              style: item.style,
              snippet: view.currentText.trim().slice(0, 100),
              ...(view.revisionStatus !== 'none' ? { revisionStatus: view.revisionStatus } : {}),
            }));
        } else {
          nonEmptyPreview = previewCandidates.slice(0, 12).map((p) => ({
            index: p.index,
            style: p.style,
            snippet: p.text.slice(0, 100),
          }));
        }
      }

      let trackedChangeBreakdown: { added: number; deleted: number; formatted: number } | undefined;
      if (tracked && tracked.items.length > 0) {
        let added = 0;
        let deleted = 0;
        let formatted = 0;
        for (const tc of tracked.items) {
          const t = String(tc.type);
          if (t === 'Added') added += 1;
          else if (t === 'Deleted') deleted += 1;
          else if (t === 'Formatted') formatted += 1;
        }
        trackedChangeBreakdown = { added, deleted, formatted };
      }

      return {
        totalParagraphs: paragraphs.items.length,
        totalTables: tables.items.length,
        totalComments: comments ? comments.items.length : null,
        totalTrackedChanges,
        ...(trackedChangeBreakdown ? { trackedChangeBreakdown } : {}),
        changeTrackingMode: hasComments ? String(context.document.changeTrackingMode) : null,
        headings,
        ...(deletedHeadings.length > 0 ? { deletedHeadings } : {}),
        firstParagraphsPreview: headings.length === 0 ? nonEmptyPreview : undefined,
      };
    });

    const revSuffix =
      data.totalTrackedChanges && data.totalTrackedChanges > 0
        ? ` · ${data.totalTrackedChanges} 条待审修订`
        : '';

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `${data.totalParagraphs} 段 · ${data.headings.length} 个标题 · ${data.totalTables} 张表${revSuffix}`,
      output: data,
    };
  }

  private async execReadParagraphs(call: ToolCallRequest): Promise<ToolCallResult> {
    const startIndex = Math.max(0, Number(call.args.startIndex ?? 0));
    const count = Math.min(100, Math.max(1, Number(call.args.count ?? 40)));

    const data = await Word.run(async (context) => {
      const body = context.document.body;
      const paragraphs = body.paragraphs;
      paragraphs.load('items/text,items/style,items/isListItem');
      const trackedProbe = queueHasTrackedChangesProbe(body);
      await context.sync();

      const bodyHasTrackedChanges = readHasTrackedChangesProbe(trackedProbe);
      const total = paragraphs.items.length;
      const sliceItems = paragraphs.items.slice(startIndex, startIndex + count);
      const rawTexts = sliceItems.map((p) => p.text);

      const views = await inspectParagraphsRevisions(context, sliceItems, rawTexts, {
        bodyHasTrackedChanges,
      });

      let deletedCount = 0;
      let insertedCount = 0;
      let modifiedCount = 0;

      const slice = sliceItems.map((p, offset) => {
        const view = views[offset]!;
        if (view.revisionStatus === 'deleted') deletedCount += 1;
        else if (view.revisionStatus === 'inserted') insertedCount += 1;
        else if (view.revisionStatus === 'modified') modifiedCount += 1;
        return {
          index: startIndex + offset,
          style: p.style,
          isListItem: p.isListItem,
          text: view.currentText,
          ...formatParagraphRevisionFields(view),
        };
      });

      const hasSliceRevisions = deletedCount + insertedCount + modifiedCount > 0;

      return {
        totalParagraphs: total,
        startIndex,
        returnedCount: slice.length,
        hasMore: startIndex + slice.length < total,
        hasTrackedChanges: bodyHasTrackedChanges === true || hasSliceRevisions,
        ...(hasSliceRevisions
          ? {
              revisionSummary: {
                deletedParagraphs: deletedCount,
                insertedParagraphs: insertedCount,
                modifiedParagraphs: modifiedCount,
              },
              revisionNote:
                'text 字段均为当前生效正文（已排除修订删除文本）；revisionStatus="deleted" 表示整段已在修订模式中删除（无需重复删除）；modified 段落的 annotatedText 以 [-已删-]{+新增+} 标注待审修订。',
            }
          : {}),
        paragraphs: slice,
      };
    });

    const revSummary = data.revisionSummary;
    const revParts: string[] = [];
    if (revSummary) {
      if (revSummary.deletedParagraphs > 0) revParts.push(`${revSummary.deletedParagraphs} 段已删`);
      if (revSummary.insertedParagraphs > 0) revParts.push(`${revSummary.insertedParagraphs} 段新增`);
      if (revSummary.modifiedParagraphs > 0) revParts.push(`${revSummary.modifiedParagraphs} 段局部修订`);
    }

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已读 ${data.returnedCount} 段（共 ${data.totalParagraphs} 段${revParts.length > 0 ? ` · 含修订：${revParts.join('/')}` : ''}）`,
      output: data,
    };
  }

  private async execReadSelection(call: ToolCallRequest): Promise<ToolCallResult> {
    const data = await Word.run(async (context) => {
      const body = context.document.body;
      const sel = context.document.getSelection();
      const selParas = sel.paragraphs;
      sel.load('text');
      selParas.load('items/text,items/style');
      const trackedProbe = queueHasTrackedChangesProbe(body);
      await context.sync();

      const bodyHasTrackedChanges = readHasTrackedChangesProbe(trackedProbe);
      const rawSelText = sel.text;
      const selView =
        rawSelText.length > 0
          ? await inspectRangeRevision(context, sel, rawSelText, { bodyHasTrackedChanges })
          : ({ currentText: rawSelText, rawText: rawSelText, revisionStatus: 'none' } as ParagraphRevisionView);

      const paraViews = await inspectParagraphsRevisions(
        context,
        selParas.items,
        selParas.items.map((p) => p.text),
        { bodyHasTrackedChanges },
      );

      return {
        selectedText: selView.currentText,
        ...formatParagraphRevisionFields(selView),
        paragraphCount: selParas.items.length,
        paragraphs: selParas.items.map((p, i) => ({
          style: p.style,
          text: paraViews[i]!.currentText,
          ...formatParagraphRevisionFields(paraViews[i]!),
        })),
      };
    });

    const summary =
      data.revisionStatus === 'deleted'
        ? '当前选区为修订模式已删除内容'
        : data.selectedText
          ? `已读选区（${data.selectedText.length} 字${data.revisionStatus && data.revisionStatus !== 'none' ? ' · 含待审修订' : ''}）`
          : '当前无选中内容';

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary,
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
      const trackedProbe = queueHasTrackedChangesProbe(body);
      await context.sync();

      const bodyHasTrackedChanges = readHasTrackedChangesProbe(trackedProbe);
      const needle = matchCase ? query : query.toLowerCase();

      if (bodyHasTrackedChanges === false) {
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
      }

      // Collect candidate paragraphs:
      // 1) Any paragraph whose raw text contains the query (catches normal, inserted, modified, and deleted-only hits)
      // 2) When tracked changes exist, also catch active phrases that span across an inline deletion
      //    (e.g. searching "连续10轮" when raw text is "连续1043轮" because "43" was deleted).
      const candidateIndexSet = new Set<number>();
      allParas.items.forEach((p, idx) => {
        const hay = matchCase ? p.text : p.text.toLowerCase();
        if (hay.includes(needle)) {
          candidateIndexSet.add(idx);
        }
      });

      if (allParas.items.length <= 600) {
        if (supportsWordApi('1.7')) {
          try {
            const cleanRes = allParas.items.map((p) =>
              p.getText({ includeTextMarkedAsDeleted: false }),
            );
            await context.sync();
            cleanRes.forEach((res, idx) => {
              const hay = matchCase ? res.value : res.value.toLowerCase();
              if (hay.includes(needle)) {
                candidateIndexSet.add(idx);
              }
            });
          } catch {
            // Ignore and proceed with raw candidates
          }
        } else if (supportsWordApi('1.6')) {
          try {
            const probes = allParas.items.map((p) => {
              const first = p.getTrackedChanges().getFirstOrNullObject();
              first.load('isNullObject');
              return first;
            });
            await context.sync();
            let extra = 0;
            for (let idx = 0; idx < probes.length && extra < 80; idx++) {
              if (!probes[idx]!.isNullObject && !candidateIndexSet.has(idx)) {
                candidateIndexSet.add(idx);
                extra += 1;
              }
            }
          } catch {
            // Ignore and proceed with raw candidates
          }
        }
      }

      const candidateIndices = Array.from(candidateIndexSet)
        .sort((a, b) => a - b)
        .slice(0, 80);
      const candidateParas = candidateIndices.map((idx) => allParas.items[idx]!);
      const candidateRawTexts = candidateParas.map((p) => p.text);
      const candidateViews = await inspectParagraphsRevisions(
        context,
        candidateParas,
        candidateRawTexts,
        { bodyHasTrackedChanges },
      );

      const activeMatches: Array<Record<string, unknown>> = [];
      const deletedMatches: Array<Record<string, unknown>> = [];

      for (let i = 0; i < candidateIndices.length; i++) {
        const paragraphIndex = candidateIndices[i]!;
        const view = candidateViews[i]!;
        const curHay = matchCase ? view.currentText : view.currentText.toLowerCase();
        const delHay = matchCase ? (view.deletedText || '') : (view.deletedText || '').toLowerCase();

        if (curHay.includes(needle)) {
          activeMatches.push({
            paragraphIndex,
            snippet: view.currentText.slice(0, 260),
            ...(view.revisionStatus !== 'none' ? { revisionStatus: view.revisionStatus } : {}),
            ...(view.revisionStatus === 'modified' && view.annotatedText
              ? { annotatedSnippet: view.annotatedText.slice(0, 320) }
              : {}),
          });
        } else if (
          delHay.includes(needle) ||
          (view.revisionStatus === 'deleted' &&
            (matchCase ? view.rawText : view.rawText.toLowerCase()).includes(needle))
        ) {
          deletedMatches.push({
            paragraphIndex,
            revisionStatus: view.revisionStatus,
            matchLocation: 'deleted_revision_only',
            deletedSnippet: (view.deletedText || view.rawText).slice(0, 260),
            ...(view.currentText ? { currentSnippet: view.currentText.slice(0, 200) } : {}),
          });
        }
      }

      return {
        query,
        matchCount: activeMatches.length,
        matches: activeMatches.slice(0, 30),
        ...(deletedMatches.length > 0
          ? {
              deletedMatchCount: deletedMatches.length,
              deletedMatches: deletedMatches.slice(0, 20),
              note: 'matches 仅包含当前生效正文中的命中；deletedMatches 仅存在于修订模式已删除内容中。',
            }
          : {}),
      };
    });

    const delCount =
      'deletedMatchCount' in data && typeof data.deletedMatchCount === 'number'
        ? data.deletedMatchCount
        : 0;

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary:
        delCount > 0
          ? `命中 ${data.matchCount} 个有效段落（另有 ${delCount} 处仅在修订已删除内容中）`
          : `命中 ${data.matchCount} 个段落`,
      output: data,
    };
  }

  private async execReadTables(call: ToolCallRequest): Promise<ToolCallResult> {
    const tableIndex =
      call.args.tableIndex !== undefined ? Number(call.args.tableIndex) : undefined;
    const includeLayout = call.args.includeLayout !== false;
    const fileName = getOfficeDocumentFileName();

    const data = await Word.run(async (context) => {
      const body = context.document.body;
      const tables = body.tables;
      tables.load('items/rowCount,items/values,items/isUniform,items/width,items/alignment');
      const trackedProbe = queueHasTrackedChangesProbe(body);
      await context.sync();

      const bodyHasTrackedChanges = readHasTrackedChangesProbe(trackedProbe);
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

      const tableRowsMap = new Map<number, Word.TableRowCollection>();
      const tableTrackedProbes = new Map<number, Word.TrackedChange | null>();

      if (selected.length > 0) {
        try {
          const metaRefs = selected.map(({ index, table }) => {
            const top = includeLayout ? table.getCellPadding('Top') : null;
            const bottom = includeLayout ? table.getCellPadding('Bottom') : null;
            const left = includeLayout ? table.getCellPadding('Left') : null;
            const right = includeLayout ? table.getCellPadding('Right') : null;
            const rows = table.rows;
            rows.load('items');
            tableRowsMap.set(index, rows);
            if (bodyHasTrackedChanges !== false) {
              tableTrackedProbes.set(index, queueHasTrackedChangesProbe(table.getRange()));
            }
            return { index, table, top, bottom, left, right, rows };
          });
          await context.sync();

          if (includeLayout) {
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
                  top: Math.round(Number(ref.top?.value || 0) * 100) / 100,
                  bottom: Math.round(Number(ref.bottom?.value || 0) * 100) / 100,
                  left: Math.round(Number(ref.left?.value || 0) * 100) / 100,
                  right: Math.round(Number(ref.right?.value || 0) * 100) / 100,
                },
                columnWidthsPt: colWidths,
              });
            }
          }
        } catch {
          // Layout probing via Word.js is best-effort; never fail text reading
        }
      }

      // Inspect table cells ONLY for tables that actually contain Track Changes
      const cleanedValuesMap = new Map<number, string[][]>();
      const tableCellRevisionsMap = new Map<number, Array<Record<string, unknown>>>();

      for (const { index, table } of selected) {
        const tblHasTc =
          bodyHasTrackedChanges === false
            ? false
            : readHasTrackedChangesProbe(tableTrackedProbes.get(index) ?? null);
        let tblHasMath = false;
        if (tblHasTc === false && typeof table.getRange === 'function') {
          try {
            const tr = table.getRange();
            if (typeof tr.getOoxml === 'function') {
              const ooxmlRes = tr.getOoxml();
              await context.sync();
              tblHasMath = Boolean(ooxmlRes.value && ooxmlRes.value.includes('oMath'));
            }
          } catch {
            tblHasMath = false;
          }
        }
        if (tblHasTc === false && !tblHasMath) continue;

        try {
          const rowsCol = tableRowsMap.get(index);
          if (!rowsCol) continue;
          const rowItems = rowsCol.items;
          const cellCols = rowItems.map((r) => {
            const cells = r.cells;
            cells.load('items');
            return cells;
          });
          await context.sync();

          // Probe each cell for tracked changes in one batch
          const cellRefs: Array<{
            row: number;
            col: number;
            cell: Word.TableCell;
            probe: Word.TrackedChange | null;
          }> = [];
          for (let r = 0; r < cellCols.length; r++) {
            const cItems = cellCols[r]!.items;
            for (let c = 0; c < cItems.length; c++) {
              cellRefs.push({
                row: r,
                col: c,
                cell: cItems[c]!,
                probe: tblHasTc === false ? null : queueHasTrackedChangesProbe(cItems[c]!.body),
              });
            }
          }
          if (cellRefs.some((cr) => cr.probe !== null)) {
            await context.sync();
          }

          const dirtyCells = tblHasMath
            ? cellRefs.slice(0, 120)
            : cellRefs.filter((cr) => {
                const hasTc = readHasTrackedChangesProbe(cr.probe);
                return hasTc !== false;
              });
          if (dirtyCells.length === 0) continue;

          // Load paragraphs only for dirty/math-bearing cells
          const cellParaCols = dirtyCells.map((dc) => {
            const paras = dc.cell.body.paragraphs;
            paras.load('items/text');
            return { dc, paras };
          });
          await context.sync();

          const flatParas: Word.Paragraph[] = [];
          const flatRawTexts: string[] = [];
          const cellRanges: Array<{ row: number; col: number; start: number; count: number }> = [];
          for (const { dc, paras } of cellParaCols) {
            cellRanges.push({
              row: dc.row,
              col: dc.col,
              start: flatParas.length,
              count: paras.items.length,
            });
            for (const p of paras.items) {
              flatParas.push(p);
              flatRawTexts.push(p.text);
            }
          }

          const views = await inspectParagraphsRevisions(context, flatParas, flatRawTexts, {
            bodyHasTrackedChanges: tblHasTc === false ? false : true,
          });

          const clonedValues = (table.values || []).map((row) => [...row]);
          const cellRevs: Array<Record<string, unknown>> = [];
          let anyCellUpdated = false;

          for (const cr of cellRanges) {
            const sliceViews = views.slice(cr.start, cr.start + cr.count);
            const anyRev = sliceViews.some((v) => v.revisionStatus !== 'none');
            const anyMath = sliceViews.some((v) => v.hasMath);
            if (!anyRev && !anyMath) continue;

            const activeText = sliceViews
              .filter((v) => v.revisionStatus !== 'deleted')
              .map((v) => v.currentText)
              .join('\n');
            if (clonedValues[cr.row] && cr.col < clonedValues[cr.row]!.length) {
              clonedValues[cr.row]![cr.col] = activeText;
              anyCellUpdated = true;
            }
            if (!anyRev) continue;

            const deletedText = sliceViews
              .map((v) => v.deletedText || '')
              .filter(Boolean)
              .join('\n');
            const annotatedText = sliceViews
              .map((v) =>
                v.revisionStatus === 'deleted'
                  ? `[-${v.deletedText || v.rawText}-]`
                  : v.revisionStatus === 'inserted'
                    ? `{+${v.currentText}+}`
                    : v.revisionStatus === 'modified' && v.annotatedText
                      ? v.annotatedText
                      : v.currentText,
              )
              .join('\n');
              const allDeleted =
                sliceViews.every((v) => v.revisionStatus === 'deleted' || !v.currentText.trim()) &&
                sliceViews.some((v) => v.revisionStatus === 'deleted');
              const allInserted =
                sliceViews.every((v) => v.revisionStatus === 'inserted' || !v.currentText.trim()) &&
                sliceViews.some((v) => v.revisionStatus === 'inserted');

              cellRevs.push({
                row: cr.row,
                col: cr.col,
                revisionStatus: allDeleted ? 'deleted' : allInserted ? 'inserted' : 'modified',
                currentText: activeText,
                ...(deletedText ? { deletedText } : {}),
                ...(annotatedText ? { annotatedText } : {}),
              });
            }

            if (anyCellUpdated || cellRevs.length > 0) {
              cleanedValuesMap.set(index, clonedValues);
            }
            if (cellRevs.length > 0) {
              tableCellRevisionsMap.set(index, cellRevs);
            }
          } catch {
            // Best-effort cell revision / OMML cleanup; never fail table reading
          }
        }

      return {
        totalTables: total,
        tables: selected.map(({ index, table }) => ({
          index,
          rowCount: table.rowCount,
          values: cleanedValuesMap.get(index) ?? table.values,
          ...(tableCellRevisionsMap.has(index)
            ? { cellRevisions: tableCellRevisionsMap.get(index) }
            : {}),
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
    const paragraphIndex =
      call.args.paragraphIndex !== undefined && call.args.paragraphIndex !== null
        ? Math.floor(Number(call.args.paragraphIndex))
        : undefined;
    const offset = Math.max(0, Math.floor(Number(call.args.offset ?? 0)));
    const limit = Math.min(200, Math.max(1, Math.floor(Number(call.args.limit ?? 100))));

    const data = await Word.run(async (context) => {
      const body = context.document.body;
      let targetPara: Word.Paragraph | null = null;
      if (paragraphIndex !== undefined) {
        if (!Number.isFinite(paragraphIndex) || paragraphIndex < 0) {
          throw new Error('paragraphIndex 必须是 >= 0 的整数');
        }
        const paras = body.paragraphs;
        paras.load('items');
        await context.sync();
        targetPara = paras.items[paragraphIndex] ?? null;
        if (!targetPara) {
          throw new Error(`段落索引 ${paragraphIndex} 越界（共 ${paras.items.length} 段）`);
        }
      }

      const commentList: Array<{
        author: string;
        content: string;
        resolved: boolean;
        anchoredText: string;
      }> = [];
      let totalComments = 0;

      const revisionList: Array<{
        index: number;
        author: string;
        type: string;
        text: string;
        date: string;
      }> = [];
      let totalTrackedChanges = 0;

      if (supportsWordApi('1.4')) {
        const comments = targetPara ? targetPara.getRange().getComments() : body.getComments();
        comments.load('items/authorName,items/content,items/resolved');
        await context.sync();
        totalComments = comments.items.length;
        const commentSlice = comments.items.slice(0, 50);
        const ranges = commentSlice.map((c) => c.getRange());
        ranges.forEach((r) => r.load('text'));
        await context.sync();
        commentSlice.forEach((c, i) => {
          commentList.push({
            author: c.authorName,
            content: c.content,
            resolved: c.resolved,
            anchoredText: ranges[i]?.text || '',
          });
        });
      }

      if (supportsWordApi('1.6')) {
        const changes = targetPara ? targetPara.getTrackedChanges() : body.getTrackedChanges();
        changes.load('items/author,items/type,items/text,items/date');
        await context.sync();
        totalTrackedChanges = changes.items.length;
        const slice = changes.items.slice(offset, offset + limit);

        // Work around OfficeDev/office-js #5188 where TrackedChange.text can be empty on Deleted items
        const emptyDeletedIndices: number[] = [];
        slice.forEach((tc, i) => {
          if (!tc.text && String(tc.type) === 'Deleted') {
            emptyDeletedIndices.push(i);
          }
        });

        const recoveredTexts = new Map<number, string>();
        for (let s = 0; s < emptyDeletedIndices.length; s += OOXML_REVISION_BATCH_SIZE) {
          const chunk = emptyDeletedIndices.slice(s, s + OOXML_REVISION_BATCH_SIZE);
          try {
            const ooxmlBatch = chunk.map((idx) => ({
              idx,
              res: slice[idx]!.getRange().getOoxml(),
            }));
            await context.sync();
            for (const { idx, res } of ooxmlBatch) {
              const parsed = parseWordRangeOoxml(res.value || '');
              if (parsed) {
                recoveredTexts.set(idx, parsed.deletedText || parsed.originalText || parsed.currentText);
              }
            }
          } catch {
            // Best-effort recovery
          }
        }

        slice.forEach((tc, i) => {
          revisionList.push({
            index: offset + i,
            author: tc.author,
            type: String(tc.type),
            text: tc.text || recoveredTexts.get(i) || '',
            date: tc.date ? new Date(tc.date).toISOString() : '',
          });
        });
      }

      return {
        ...(paragraphIndex !== undefined ? { paragraphIndex } : {}),
        totalComments,
        comments: commentList,
        totalTrackedChanges,
        offset,
        returnedTrackedChanges: revisionList.length,
        hasMoreTrackedChanges: offset + revisionList.length < totalTrackedChanges,
        trackedChanges: revisionList,
      };
    });

    const scopeLabel = paragraphIndex !== undefined ? `第 ${paragraphIndex + 1} 段：` : '';
    const pagingNote = data.hasMoreTrackedChanges
      ? `（本次返回 ${data.offset + 1}-${data.offset + data.returnedTrackedChanges} / 共 ${data.totalTrackedChanges} 条，可传 offset 继续翻页）`
      : '';

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `${scopeLabel}${data.totalComments} 条批注 · ${data.returnedTrackedChanges}/${data.totalTrackedChanges} 条修订${pagingNote}`,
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
          const trackedProbe = queueHasTrackedChangesProbe(body);
          await context.sync();

          const bodyHasTrackedChanges = readHasTrackedChangesProbe(trackedProbe);
          const selTextClean = sel.text.replace(/\r$/, '');
          const newNorm = newText.replace(/\r\n/g, '\n');

          if (selParas.items.length === 1 && !/[\r\n]/.test(newNorm)) {
            const paraText = selParas.items[0]!.text;
            if (selTextClean === paraText) {
              const applied = await applyFineGrainedTextEdit(
                context,
                selParas.items[0]!.getRange(Word.RangeLocation.content),
                newNorm,
                { hasTrackedChanges: bodyHasTrackedChanges },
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
                  { hasTrackedChanges: bodyHasTrackedChanges },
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

          const applied = await applyFineGrainedTextEdit(context, sel, newText, {
            hasTrackedChanges: bodyHasTrackedChanges,
          });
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

          const replaceViaEffectiveParagraphs = async () => {
            const paragraphs = body.paragraphs;
            paragraphs.load('items/text');
            const trackedProbe = queueHasTrackedChangesProbe(body);
            await context.sync();

            const bodyHasTrackedChanges = readHasTrackedChangesProbe(trackedProbe);
            let targetPara: Word.Paragraph | undefined;
            let targetEffectiveText = '';
            let matchOffset = -1;

            if (paragraphIndex !== undefined) {
              targetPara = paragraphs.items[paragraphIndex];
              if (!targetPara) {
                throw new Error(`段落索引 ${paragraphIndex} 越界`);
              }
              const [paraView] = await inspectParagraphsRevisions(
                context,
                [targetPara],
                [targetPara.text],
                { bodyHasTrackedChanges },
              );
              if (paraView!.revisionStatus === 'deleted') {
                if (newText.trim().length === 0) {
                  return {
                    operation,
                    paragraphIndex,
                    replacedText: searchText,
                    newText,
                    applied: false,
                    unchanged: true,
                    alreadyDeletedInTrackChanges: true,
                    fineGrained: false,
                    method: 'noop' as const,
                    editCount: 0,
                    edits: [],
                    detail: `第 ${paragraphIndex + 1} 段已在修订模式中被标记为删除，无需重复删除`,
                  };
                }
                throw new Error(`第 ${paragraphIndex + 1} 段已在修订模式中被整体删除，无法对其执行局部替换`);
              }
              targetEffectiveText = paraView!.currentText;
              matchOffset = findNonOverlappingIndexInText(
                targetEffectiveText,
                searchNorm,
                occurrenceIndex,
                false,
              );
              if (
                matchOffset < 0 &&
                paraView!.deletedText &&
                paraView!.deletedText.toLowerCase().includes(searchNorm.toLowerCase())
              ) {
                if (newText.trim().length === 0) {
                  return {
                    operation,
                    paragraphIndex,
                    replacedText: searchText,
                    newText,
                    applied: false,
                    unchanged: true,
                    alreadyDeletedInTrackChanges: true,
                    fineGrained: false,
                    method: 'noop' as const,
                    editCount: 0,
                    edits: [],
                    detail: `目标文本「${searchText.slice(0, 60)}」已在修订模式中被标记为删除，无需重复删除`,
                  };
                }
                throw new Error(
                  `目标文本「${searchText.slice(0, 60)}」已在修订模式中被标记为删除，当前正文中已不存在该片段`,
                );
              }
            } else {
              const needleLower = searchNorm.toLowerCase();
              const effectiveTextByIdx = new Map<number, string>();

              if (bodyHasTrackedChanges !== false) {
                const candidateSet = new Set<number>();
                paragraphs.items.forEach((p, idx) => {
                  if (p.text.toLowerCase().includes(needleLower)) {
                    candidateSet.add(idx);
                  }
                });
                if (supportsWordApi('1.7') && paragraphs.items.length <= 600) {
                  try {
                    const cleanRes = paragraphs.items.map((p) =>
                      p.getText({ includeTextMarkedAsDeleted: false }),
                    );
                    await context.sync();
                    cleanRes.forEach((res, idx) => {
                      if (res.value.toLowerCase().includes(needleLower)) {
                        candidateSet.add(idx);
                      }
                    });
                  } catch {
                    // Continue with raw candidates
                  }
                } else if (supportsWordApi('1.6') && paragraphs.items.length <= 600) {
                  try {
                    const probes = paragraphs.items.map((p) => queueHasTrackedChangesProbe(p));
                    await context.sync();
                    probes.forEach((probe, idx) => {
                      if (readHasTrackedChangesProbe(probe) === true) {
                        candidateSet.add(idx);
                      }
                    });
                  } catch {
                    // Continue with raw candidates
                  }
                }

                const candidateIndices = Array.from(candidateSet).sort((a, b) => a - b);
                if (candidateIndices.length > 0) {
                  const candidateParas = candidateIndices.map((idx) => paragraphs.items[idx]!);
                  const candidateViews = await inspectParagraphsRevisions(
                    context,
                    candidateParas,
                    candidateParas.map((p) => p.text),
                    { bodyHasTrackedChanges },
                  );
                  candidateIndices.forEach((idx, i) => {
                    const view = candidateViews[i]!;
                    effectiveTextByIdx.set(
                      idx,
                      view.revisionStatus === 'deleted' ? '' : view.currentText,
                    );
                  });
                }
              }

              let remaining = occurrenceIndex;
              for (let pIdx = 0; pIdx < paragraphs.items.length; pIdx++) {
                const p = paragraphs.items[pIdx]!;
                const effectiveText =
                  bodyHasTrackedChanges === false
                    ? p.text
                    : effectiveTextByIdx.has(pIdx)
                      ? effectiveTextByIdx.get(pIdx)!
                      : p.text;
                if (!effectiveText) continue;
                const idx = findNonOverlappingIndexInText(
                  effectiveText,
                  searchNorm,
                  remaining,
                  false,
                );
                if (idx >= 0) {
                  targetPara = p;
                  targetEffectiveText = effectiveText;
                  matchOffset = idx;
                  break;
                }
                const hay = effectiveText.toLowerCase();
                let pos = 0;
                while (needleLower && pos <= hay.length - needleLower.length) {
                  const found = hay.indexOf(needleLower, pos);
                  if (found < 0) break;
                  remaining -= 1;
                  pos = found + needleLower.length;
                }
              }
            }

            if (!targetPara || matchOffset < 0) {
              throw new Error(`未找到精确匹配文本「${searchText.slice(0, 60)}」`);
            }

            const updatedParaText =
              targetEffectiveText.slice(0, matchOffset) +
              newText.replace(/\r\n/g, '\n') +
              targetEffectiveText.slice(matchOffset + searchNorm.length);
            const applied = await applyFineGrainedTextEdit(
              context,
              targetPara.getRange(Word.RangeLocation.content),
              updatedParaText,
              { hasTrackedChanges: bodyHasTrackedChanges },
            );
            return {
              operation,
              paragraphIndex,
              replacedText: searchText,
              newText,
              ...applied,
            };
          };

          // Word's Range.search() fails when the search string exceeds 255 characters or contains
          // certain control chars. Fall back to JS substring matching inside the paragraph's effective
          // current text and apply the fine-grained diff strictly to the matched slice.
          if (searchNorm.length > MAX_SAFE_WORD_SEARCH_LEN || containsUnsafeWordFindChar(searchNorm)) {
            return await replaceViaEffectiveParagraphs();
          }

          let scope: Word.Body | Word.Paragraph = body;
          let bodyHasTrackedChanges: boolean | null = null;
          let targetParaView: ParagraphRevisionView | null = null;

          if (paragraphIndex !== undefined) {
            const paragraphs = body.paragraphs;
            paragraphs.load('items/text');
            const trackedProbe = queueHasTrackedChangesProbe(body);
            await context.sync();
            bodyHasTrackedChanges = readHasTrackedChangesProbe(trackedProbe);

            const targetPara = paragraphs.items[paragraphIndex];
            if (!targetPara) {
              throw new Error(`段落索引 ${paragraphIndex} 越界`);
            }
            if (bodyHasTrackedChanges !== false) {
              const [pv] = await inspectParagraphsRevisions(
                context,
                [targetPara],
                [targetPara.text],
                { bodyHasTrackedChanges },
              );
              targetParaView = pv!;
              if (targetParaView.revisionStatus === 'deleted') {
                if (newText.trim().length === 0) {
                  return {
                    operation,
                    paragraphIndex,
                    replacedText: searchText,
                    newText,
                    applied: false,
                    unchanged: true,
                    alreadyDeletedInTrackChanges: true,
                    fineGrained: false,
                    method: 'noop' as const,
                    editCount: 0,
                    edits: [],
                    detail: `第 ${paragraphIndex + 1} 段已在修订模式中被标记为删除，无需重复删除`,
                  };
                }
                throw new Error(`第 ${paragraphIndex + 1} 段已在修订模式中被整体删除，无法对其执行局部替换`);
              }
            }
            scope = targetPara;
          } else {
            const trackedProbe = queueHasTrackedChangesProbe(body);
            if (trackedProbe) {
              await context.sync();
              bodyHasTrackedChanges = readHasTrackedChangesProbe(trackedProbe);
            }
          }

          const matches = scope.search(escapeWordFindLiteral(searchNorm), {
            matchCase: false,
            matchWildcards: false,
          });
          matches.load('items/text');
          await context.sync();

          let hit: Word.Range | undefined = matches.items[occurrenceIndex];
          let deletedHitCount = 0;

          if (bodyHasTrackedChanges !== false && matches.items.length > 0) {
            // Skip search hits that live exclusively inside already-deleted Track Changes runs
            const inspectLimit = Math.min(matches.items.length, occurrenceIndex + 20);
            const candidates = matches.items.slice(0, inspectLimit);
            const hitProbes = candidates.map((m) => queueHasTrackedChangesProbe(m));
            if (hitProbes.some((p) => p !== null)) {
              await context.sync();
            }

            const activeHits: Word.Range[] = [];
            for (let i = 0; i < candidates.length; i++) {
              const cand = candidates[i]!;
              const hasTc = readHasTrackedChangesProbe(hitProbes[i] ?? null);
              if (hasTc === false) {
                activeHits.push(cand);
                if (activeHits.length > occurrenceIndex) break;
                continue;
              }
              const candRev = await inspectRangeRevision(context, cand, cand.text, {
                skipTrackedCheck: hasTc === true,
              });
              if (candRev.revisionStatus === 'deleted') {
                deletedHitCount += 1;
                continue;
              }
              activeHits.push(cand);
              if (activeHits.length > occurrenceIndex) break;
            }
            hit = activeHits[occurrenceIndex];
          }

          if (!hit) {
            if (bodyHasTrackedChanges !== false) {
              // Short phrases (<=220 chars) spanning across an inline <w:del> revision won't be matched
              // by Word's Range.search(); fall back to matching against effective currentText before failing.
              try {
                return await replaceViaEffectiveParagraphs();
              } catch (effErr) {
                const effMsg = effErr instanceof Error ? effErr.message : String(effErr);
                if (!effMsg.includes('未找到精确匹配文本')) {
                  throw effErr;
                }
              }
            }
            const existedInDeleted =
              deletedHitCount > 0 ||
              Boolean(
                targetParaView?.deletedText &&
                  targetParaView.deletedText.toLowerCase().includes(searchNorm.toLowerCase()),
              );
            if (existedInDeleted) {
              if (newText.trim().length === 0) {
                return {
                  operation,
                  paragraphIndex,
                  replacedText: searchText,
                  newText,
                  applied: false,
                  unchanged: true,
                  alreadyDeletedInTrackChanges: true,
                  fineGrained: false,
                  method: 'noop' as const,
                  editCount: 0,
                  edits: [],
                  detail: `目标文本「${searchText}」已在修订模式中被标记为删除，无需重复删除`,
                };
              }
              throw new Error(
                `目标文本「${searchText}」仅存在于修订模式已删除内容中，当前生效正文中无此文本`,
              );
            }
            throw new Error(`未找到精确匹配文本「${searchText}」`);
          }

          const applied = await applyFineGrainedTextEdit(context, hit, newText, {
            hasTrackedChanges: bodyHasTrackedChanges,
          });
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
          paragraphs.load('items/style,items/text');
          const trackedProbe = queueHasTrackedChangesProbe(body);
          await context.sync();

          const bodyHasTrackedChanges = readHasTrackedChangesProbe(trackedProbe);
          const targetPara = paragraphs.items[paragraphIndex];
          if (!targetPara) {
            throw new Error(`段落索引 ${paragraphIndex} 越界（共 ${paragraphs.items.length} 段）`);
          }

          if (operation === 'replace_paragraph') {
            if (bodyHasTrackedChanges !== false) {
              const [paraView] = await inspectParagraphsRevisions(
                context,
                [targetPara],
                [targetPara.text],
                { bodyHasTrackedChanges },
              );
              if (paraView!.revisionStatus === 'deleted') {
                if (newText.trim().length === 0) {
                  return {
                    operation,
                    paragraphIndex,
                    style: targetPara.style,
                    applied: false,
                    unchanged: true,
                    alreadyDeletedInTrackChanges: true,
                    fineGrained: false,
                    method: 'noop' as const,
                    editCount: 0,
                    edits: [],
                    detail: `第 ${paragraphIndex + 1} 段已在修订模式中被标记为删除，无需重复删除`,
                  };
                }
                throw new Error(
                  `第 ${paragraphIndex + 1} 段已在修订模式中被标记为删除（尚未接受），无法直接改写；如需新增内容请在相邻有效段落后使用 insert_after_paragraph，或先处理已有修订`,
                );
              }
            }

            const origStyle = targetPara.style;
            const applied = await applyFineGrainedTextEdit(
              context,
              targetPara.getRange(Word.RangeLocation.content),
              newText,
              { hasTrackedChanges: bodyHasTrackedChanges },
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
      alreadyDeletedInTrackChanges?: boolean;
      detail?: string;
      fineGrained?: boolean;
      editCount?: number;
      method?: string;
    };
    let summary: string;
    if (editVal.alreadyDeletedInTrackChanges) {
      summary = editVal.detail || '目标内容已在修订模式中被标记为删除，无需重复删除';
    } else if (editVal.unchanged) {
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
        const matches = scope.search(escapeWordFindLiteral(searchText), {
          matchCase: false,
          matchWildcards: false,
        });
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
    const rawParaIdx = call.args.paragraphIndex;
    const paragraphIndex =
      typeof rawParaIdx === 'number' && Number.isSafeInteger(rawParaIdx) && rawParaIdx >= 0
        ? rawParaIdx
        : undefined;
    if (location === 'after_paragraph' && paragraphIndex === undefined) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: 'location 为 "after_paragraph" 时必须提供有效的非负整数 paragraphIndex',
      };
    }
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
    if (!supportsWordApi('1.6')) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: '当前 Word 版本不支持 WordApi 1.6 自动接受/拒绝修订接口，请在 Word「审阅」选项卡中操作。',
      };
    }

    const parsed = parseResolveTrackedChangesArgs(call.args);
    if (!parsed.ok) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: parsed.error,
      };
    }
    const { action, paragraphIndex } = parsed;

    const count = await Word.run(async (context) => {
      const { matched } = await this.collectMatchingTrackedChanges(context, parsed);
      for (const item of matched) {
        if (action === 'accept') {
          item.tc.accept();
        } else {
          item.tc.reject();
        }
      }
      await context.sync();
      return matched.length;
    });

    const scopeLabel = paragraphIndex !== undefined ? `第 ${paragraphIndex + 1} 段内 ` : '';
    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已${action === 'accept' ? '接受' : '拒绝'} ${scopeLabel}${count} 条修订`,
      output: { action, ...(paragraphIndex !== undefined ? { paragraphIndex } : {}), handledCount: count },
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
              if (typeof cell.body.getOoxml === 'function') {
                try {
                  const cellOoxmlRes = cell.body.getOoxml();
                  await context.sync();
                  const cellOoxml = cellOoxmlRes.value || '';
                  if (cellOoxml.includes('oMath')) {
                    const parsedCell = parseWordRangeOoxml(cellOoxml);
                    if (parsedCell?.hasMath) {
                      throw new Error(
                        `第 ${r + 1} 行第 ${col + 1} 列单元格包含原生 Word 公式对象（OMML），已阻止整格替换以防覆盖公式结构。`,
                      );
                    }
                  }
                } catch (err) {
                  if (err instanceof Error && err.message.includes('OMML')) {
                    throw err;
                  }
                }
              }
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

    let columnWidthsPt: number[] | undefined;
    if (rawArgs.columnWidthsPt !== undefined && rawArgs.columnWidthsPt !== null) {
      if (!Array.isArray(rawArgs.columnWidthsPt) || rawArgs.columnWidthsPt.length === 0) {
        return { callId: call.id, name: call.name, ok: false, error: 'columnWidthsPt 必须是非空正数数组' };
      }
      const parsed = rawArgs.columnWidthsPt.map((v) => Number(v));
      if (parsed.some((n) => !Number.isFinite(n) || n < 12 || n > 2000)) {
        return {
          callId: call.id,
          name: call.name,
          ok: false,
          error: 'columnWidthsPt 每列宽度必须在 12–2000 pt 之间（不得包含 0、负数或非数字）',
        };
      }
      columnWidthsPt = parsed;
    }

    let columnWidthPercents: number[] | undefined;
    if (rawArgs.columnWidthPercents !== undefined && rawArgs.columnWidthPercents !== null) {
      if (!Array.isArray(rawArgs.columnWidthPercents) || rawArgs.columnWidthPercents.length === 0) {
        return { callId: call.id, name: call.name, ok: false, error: 'columnWidthPercents 必须是非空正数数组' };
      }
      const parsed = rawArgs.columnWidthPercents.map((v) => Number(v));
      if (parsed.some((n) => !Number.isFinite(n) || n <= 0 || n > 100)) {
        return {
          callId: call.id,
          name: call.name,
          ok: false,
          error: 'columnWidthPercents 每列比例必须在 (0, 100] 之间',
        };
      }
      columnWidthPercents = parsed;
    }

    let columns: WordTableFormatComApiRequest['columns'];
    if (rawArgs.columns !== undefined && rawArgs.columns !== null) {
      if (!Array.isArray(rawArgs.columns) || rawArgs.columns.length === 0) {
        return { callId: call.id, name: call.name, ok: false, error: 'columns 必须是非空数组' };
      }
      const parsedCols: NonNullable<WordTableFormatComApiRequest['columns']> = [];
      for (const item of rawArgs.columns) {
        if (!item || typeof item !== 'object' || Array.isArray(item)) {
          return { callId: call.id, name: call.name, ok: false, error: 'columns 元素必须是对象' };
        }
        const c = item as Record<string, unknown>;
        const idx = Number(c.index);
        if (!Number.isInteger(idx) || idx < 0) {
          return { callId: call.id, name: call.name, ok: false, error: 'columns[].index 必须是 >= 0 的整数' };
        }
        const spec: NonNullable<WordTableFormatComApiRequest['columns']>[number] = { index: idx };
        if (c.widthPt !== undefined && c.widthPt !== null) {
          const w = Number(c.widthPt);
          if (!Number.isFinite(w) || w < 12 || w > 2000) {
            return { callId: call.id, name: call.name, ok: false, error: 'columns[].widthPt 必须在 12–2000 pt 之间' };
          }
          spec.widthPt = w;
        }
        if (c.widthPercent !== undefined && c.widthPercent !== null) {
          const p = Number(c.widthPercent);
          if (!Number.isFinite(p) || p <= 0 || p > 100) {
            return { callId: call.id, name: call.name, ok: false, error: 'columns[].widthPercent 必须在 (0, 100] 之间' };
          }
          spec.widthPercent = p;
        }
        if (c.horizontalAlignment !== undefined && c.horizontalAlignment !== null) {
          if (
            c.horizontalAlignment !== 'Left' &&
            c.horizontalAlignment !== 'Centered' &&
            c.horizontalAlignment !== 'Right' &&
            c.horizontalAlignment !== 'Justified'
          ) {
            return { callId: call.id, name: call.name, ok: false, error: 'columns[].horizontalAlignment 仅支持 Left / Centered / Right / Justified' };
          }
          spec.horizontalAlignment = c.horizontalAlignment;
        }
        parsedCols.push(spec);
      }
      columns = parsedCols;
    }

    let tableWidthPt: number | undefined;
    if (rawArgs.tableWidthPt !== undefined && rawArgs.tableWidthPt !== null) {
      const w = Number(rawArgs.tableWidthPt);
      if (!Number.isFinite(w) || w < 20 || w > 3000) {
        return { callId: call.id, name: call.name, ok: false, error: 'tableWidthPt 必须在 20–3000 pt 之间' };
      }
      tableWidthPt = w;
    }

    let tableWidthPercent: number | undefined;
    if (rawArgs.tableWidthPercent !== undefined && rawArgs.tableWidthPercent !== null) {
      const p = Number(rawArgs.tableWidthPercent);
      if (!Number.isFinite(p) || p < 5 || p > 150) {
        return { callId: call.id, name: call.name, ok: false, error: 'tableWidthPercent 必须在 5–150 之间' };
      }
      tableWidthPercent = p;
    }

    let cellPadding: { top?: number; bottom?: number; left?: number; right?: number } | undefined;
    if (rawArgs.cellPadding !== undefined && rawArgs.cellPadding !== null) {
      if (typeof rawArgs.cellPadding !== 'object' || Array.isArray(rawArgs.cellPadding)) {
        return { callId: call.id, name: call.name, ok: false, error: 'cellPadding 必须是对象' };
      }
      const p = rawArgs.cellPadding as Record<string, unknown>;
      const parsed: { top?: number; bottom?: number; left?: number; right?: number } = {};
      for (const side of ['top', 'bottom', 'left', 'right'] as const) {
        if (p[side] !== undefined && p[side] !== null) {
          const val = Number(p[side]);
          if (!Number.isFinite(val) || val < 0 || val > 144) {
            return { callId: call.id, name: call.name, ok: false, error: `cellPadding.${side} 必须在 0–144 pt 之间` };
          }
          parsed[side] = val;
        }
      }
      if (Object.keys(parsed).length > 0) cellPadding = parsed;
    }

    let cellSpacingPt: number | undefined;
    if (rawArgs.cellSpacingPt !== undefined && rawArgs.cellSpacingPt !== null) {
      const s = Number(rawArgs.cellSpacingPt);
      if (!Number.isFinite(s) || s < 0 || s > 72) {
        return { callId: call.id, name: call.name, ok: false, error: 'cellSpacingPt 必须在 0–72 pt 之间' };
      }
      cellSpacingPt = s;
    }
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
    let rowHeightPt: number | undefined;
    if (rawArgs.rowHeightPt !== undefined && rawArgs.rowHeightPt !== null) {
      const h = Number(rawArgs.rowHeightPt);
      if (!Number.isFinite(h) || h <= 0 || h > 1000) {
        return { callId: call.id, name: call.name, ok: false, error: 'rowHeightPt 必须在 (0, 1000] pt 之间' };
      }
      rowHeightPt = h;
    }
    const rowHeightRule =
      rawArgs.rowHeightRule === 'Auto' ||
      rawArgs.rowHeightRule === 'AtLeast' ||
      rawArgs.rowHeightRule === 'Exactly'
        ? rawArgs.rowHeightRule
        : undefined;
    let fontSizePt: number | undefined;
    if (rawArgs.fontSizePt !== undefined && rawArgs.fontSizePt !== null) {
      const fs = Number(rawArgs.fontSizePt);
      if (!Number.isFinite(fs) || fs < 4 || fs > 72) {
        return { callId: call.id, name: call.name, ok: false, error: 'fontSizePt 必须在 4–72 pt 之间' };
      }
      fontSizePt = fs;
    }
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
        this.pushUndo({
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
      const warnings = Array.isArray(comRes.warnings) ? comRes.warnings.filter(Boolean) : [];
      const warnNote = warnings.length > 0 ? `（${warnings.length} 条提醒）` : '';
      return {
        callId: call.id,
        name: call.name,
        ok: true,
        summary: `已原位调整表 ${resolvedIdx + 1} 排版（列宽 [${widthsStr}] pt，左右边距 ${padLR}，换行单元格 ${beforeWrap} → ${afterWrap}${formulaNote}）${warnNote}`,
        output: {
          method: 'com',
          tableIndex: resolvedIdx,
          ommlPreserved: true,
          appliedActions: comRes.appliedActions || [],
          ...(warnings.length > 0 ? { warnings } : {}),
          before: comRes.before,
          after: comRes.after,
        },
      };
    }

    // Surface deterministic validation / domain errors from COM directly rather than silently masking them
    const comErr = comRes.error || '';
    if (
      comRes.validationError ||
      (!comRes.unsupported &&
        (comErr.includes('越界') || comErr.includes('没有表格') || comErr.includes('未指定 tableIndex')))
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

    this.pushUndo({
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
    const rawImgParaIdx = call.args.paragraphIndex;
    const paragraphIndex =
      typeof rawImgParaIdx === 'number' && Number.isSafeInteger(rawImgParaIdx) && rawImgParaIdx >= 0
        ? rawImgParaIdx
        : undefined;
    if (location === 'after_paragraph' && paragraphIndex === undefined) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: 'location 为 "after_paragraph" 时必须提供有效的非负整数 paragraphIndex',
      };
    }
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
    const rawDiagParaIdx = call.args.paragraphIndex;
    const paragraphIndex =
      typeof rawDiagParaIdx === 'number' && Number.isSafeInteger(rawDiagParaIdx) && rawDiagParaIdx >= 0
        ? rawDiagParaIdx
        : undefined;
    if (location === 'after_paragraph' && paragraphIndex === undefined) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: 'location 为 "after_paragraph" 时必须提供有效的非负整数 paragraphIndex',
      };
    }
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
    this.pushUndo({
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
