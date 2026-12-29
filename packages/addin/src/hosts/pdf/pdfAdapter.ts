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
  listPdfSnapshotsApi,
  managePdfPagesApi,
  navigatePdfPageApi,
  readPdfAnnotationsApi,
  readPdfPagesApi,
  renderPdfPageApi,
  restorePdfSnapshotApi,
  runPdfOpApi,
  searchPdfTextApi,
  undoPdfAnnotationsApi,
  type PdfAnnotationInput,
  type PdfBodyTextEditInput,
  type PdfManagePagesAction,
} from '../../core/api';
import { stripDataUrlPrefix } from '../../core/imageTrim';
import { buildPdfDocKey } from '../../core/pdfSessionManager';
import type {
  HostAdapter,
  HostContextSnapshot,
  HostTargetLock,
  ToolExecutionContext,
  UndoCapability,
} from '../../core/hostAdapter';

interface PdfUndoEntry {
  snapshotId: string;
  label: string;
  filePath?: string;
  annotIds?: string[];
  postWriteVersion?: string;
  turnId?: string;
  turnOrder?: number;
  seq?: number;
}

const MAX_PDF_SNAPSHOTS_PER_FILE = 30;
const MAX_PDF_UNDO_TOTAL = 300;

function normalizePdfPath(p: string): string {
  return p.trim().replace(/\//g, '\\').toLowerCase();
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
      '读取当前 PDF 中已有的全部批注（高亮、下划线、波浪线、删除线、便签、文本框、替换建议等），并自动提取高亮/删除线下方的原文 highlightedText。支持 offset/limit 翻页。',
    category: 'read',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        startPage: { type: 'integer', description: '可选：起始页码（1-based）' },
        endPage: { type: 'integer', description: '可选：结束页码（1-based）' },
        author: { type: 'string', description: '可选：按作者名筛选（如当前用户名）' },
        offset: { type: 'integer', description: '可选：分页偏移量（0-based，默认 0）' },
        limit: { type: 'integer', description: '可选：单次最多返回条数（1–500，默认 300）' },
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
              anchorRect: {
                type: 'array',
                items: { type: 'number' },
                description: '可选：划词锚点 [x0, y0, x1, y1]，用于在同页多处重复文本中精确选中目标',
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
      '按批注 ID（级联删除 replace 的配对 Caret）、作者或显式整页范围（scope="page"）删除 PDF 批注。写入前自动备份快照并支持撤销。',
    category: 'write',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        annotIds: {
          type: 'array',
          items: { type: 'string' },
          description: '要删除的非空批注 ID 列表（来自 pdf_read_annotations）',
        },
        page: { type: 'integer', description: '可选：限定页码（1-based）；若不传 annotIds/author 而要删整页，必须同时传 scope="page"' },
        author: { type: 'string', description: '可选：按作者名筛选删除（如当前用户名）' },
        scope: {
          type: 'string',
          enum: ['ids', 'author', 'page'],
          description: '可选：删除范围；按整页清空全部批注时必须显式传 "page"',
        },
        deleteAllOnPage: {
          type: 'boolean',
          description: '可选：显式授权删除指定页全部批注（等价于 scope="page"）',
        },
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
              anchorRect: {
                type: 'array',
                items: { type: 'number' },
                description: '可选：划词锚点 [x0, y0, x1, y1]，用于在同页多处重复文本中精确选中目标',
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
      '执行 PDF 页面级管理操作：rotate（旋转 90/180/270 度）、delete_pages（删除指定页）、extract_pages（提取指定页另存新 PDF）、save_copy（另存副本）、insert_blank（插入空白页）、reorder（按排列重排页序）、merge（合并另一 PDF）、split（按页码区间拆分到目录）、crop（裁边）、set_page_labels（设置页码标签）。原地修改自动备份快照并支持撤销。',
    category: 'write',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        action: {
          type: 'string',
          enum: [
            'rotate',
            'delete_pages',
            'extract_pages',
            'save_copy',
            'insert_blank',
            'reorder',
            'merge',
            'split',
            'crop',
            'set_page_labels',
          ],
          description: '操作类型',
        },
        pages: {
          type: 'array',
          items: { type: 'integer' },
          description: '目标页码列表（1-based）',
        },
        angle: { type: 'integer', description: 'rotate 旋转角度（90 / 180 / 270）' },
        outputPath: { type: 'string', description: '可选：extract_pages / save_copy 输出文件绝对路径' },
        afterPage: { type: 'integer', description: 'insert_blank / merge 插入位置（0 表示开头）' },
        count: { type: 'integer', description: 'insert_blank 插入空白页数量（默认 1）' },
        newOrder: { type: 'array', items: { type: 'integer' }, description: 'reorder 完整页码排列（1-based）' },
        sourcePath: { type: 'string', description: 'merge 待合并的外部 PDF 绝对路径' },
        sourcePages: { type: 'array', items: { type: 'integer' }, description: 'merge 可选：仅合并源文件的指定页码' },
        ranges: {
          type: 'array',
          items: { type: 'array', items: { type: 'integer' } },
          description: 'split 页码区间列表，如 [[1,3],[4,6]]',
        },
        outputDir: { type: 'string', description: 'split 已存在的输出目录绝对路径' },
        margins: {
          type: 'object',
          properties: {
            top: { type: 'number' },
            right: { type: 'number' },
            bottom: { type: 'number' },
            left: { type: 'number' },
          },
          description: 'crop 四边裁剪值（pt）',
        },
        labels: {
          type: 'array',
          items: {
            type: 'object',
            properties: {
              startpage: { type: 'integer' },
              prefix: { type: 'string' },
              style: { type: 'string' },
              firstpagenum: { type: 'integer' },
            },
          },
          description: 'set_page_labels 页码标签配置列表',
        },
        filePath: { type: 'string', description: '可选：指定 PDF 路径' },
      },
      required: ['action'],
    },
  },
  // Stage 3–5 Advanced PDF Tools
  {
    name: 'pdf_query_doc',
    description:
      '【长文档检索】基于 BM25 分块索引快速检索整份 PDF（首次自动构建并缓存索引），返回相关度最高的片段与页码。长文档请优先使用本工具，不要逐页盲读。',
    category: 'read',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        query: { type: 'string', description: '检索关键词或问题短语（支持中英文）' },
        topK: { type: 'integer', description: '返回片段数（默认 8，上限 20）' },
        startPage: { type: 'integer', description: '可选：起始页码（1-based）' },
        endPage: { type: 'integer', description: '可选：结束页码（1-based）' },
        filePath: { type: 'string', description: '可选：指定 PDF 路径' },
      },
      required: ['query'],
    },
  },
  {
    name: 'pdf_summarize_doc',
    description:
      '【长文档分段总结】并发总结整份 PDF 或指定页范围并汇总成结构化摘要（保留 [[pdf:page:N]] 引用），自动缓存结果。',
    category: 'read',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        focus: { type: 'string', description: '可选：关注重点（如风险、财务数据、实验结论）' },
        detail: {
          type: 'string',
          enum: ['brief', 'standard', 'detailed'],
          description: '详略度（默认 standard）',
        },
        startPage: { type: 'integer', description: '可选：起始页码（1-based）' },
        endPage: { type: 'integer', description: '可选：结束页码（1-based）' },
        force: { type: 'boolean', description: '是否忽略缓存重新生成' },
        filePath: { type: 'string', description: '可选：指定 PDF 路径' },
      },
    },
  },
  {
    name: 'pdf_ocr_pages',
    description:
      '【扫描件 OCR】使用本机 Windows.Media.Ocr 识别无文字层的扫描页（单次最多 20 页，无需安装 Tesseract）。可选 writeTextLayer: true 写入不可见可搜索文字层（自动备份可撤销）。',
    category: 'write',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        pages: { type: 'array', items: { type: 'integer' }, description: '可选：指定页码列表（1-based）；省略则自动识别前 20 个空白文字页' },
        dpi: { type: 'integer', description: '可选：渲染清晰度 DPI（默认 220）' },
        language: { type: 'string', description: '可选：auto（默认）/ zh-Hans-CN / en-US' },
        writeTextLayer: { type: 'boolean', description: '是否将识别结果写入不可见文字层以支持检索与批注（默认 false）' },
        force: { type: 'boolean', description: '是否强制识别已有文字层的页面' },
        filePath: { type: 'string', description: '可选：指定 PDF 路径' },
      },
    },
  },
  {
    name: 'pdf_preview_body_edit',
    description:
      '【修改前预览】在不改动原 PDF 文件的前提下，模拟执行 pdf_edit_body_text 并返回修改前/后局部对比 PNG 预览图。正式修改正文前建议先调用。',
    category: 'read',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        edits: {
          type: 'array',
          description: '与 pdf_edit_body_text 相同的修改列表',
          items: { type: 'object' },
        },
        filePath: { type: 'string', description: '可选：指定 PDF 路径' },
      },
      required: ['edits'],
    },
  },
  {
    name: 'pdf_form_read',
    description: '读取当前 PDF 中全部可填写表单字段（名称、类型、当前值、可选项、页码、坐标与是否只读）。',
    category: 'read',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        filePath: { type: 'string', description: '可选：指定 PDF 路径' },
      },
    },
  },
  {
    name: 'pdf_form_fill',
    description: '批量填写 PDF 表单字段（文本、复选框、单选框、下拉/列表框），自动备份快照并支持撤销。',
    category: 'write',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        values: { type: 'object', description: '字段名到值的映射对象，如 {"FullName": "张三", "Agree": true}' },
        filePath: { type: 'string', description: '可选：指定 PDF 路径' },
      },
      required: ['values'],
    },
  },
  {
    name: 'pdf_redact',
    description:
      '【真实隐私脱敏】按关键词、预置规则（phone_cn / id_cn / email / bank_card）、正则或矩形坐标彻底移除底层文本/像素（不只是遮挡）。默认 dryRun: true 仅预览掩码命中，默认 inPlace: false 另存脱敏副本。',
    category: 'write',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        targets: {
          type: 'array',
          description: '脱敏目标列表',
          items: {
            type: 'object',
            properties: {
              page: { type: 'integer', description: '可选：限定页码（1-based）' },
              searchText: { type: 'string', description: '精确关键词' },
              preset: { type: 'string', enum: ['phone_cn', 'id_cn', 'email', 'bank_card'], description: '预置敏感信息正则' },
              regex: { type: 'string', description: '自定义正则' },
              rect: { type: 'array', items: { type: 'number' }, description: '精确矩形坐标 [x0,y0,x1,y1]' },
            },
          },
        },
        dryRun: { type: 'boolean', description: '默认 true：仅预览掩码命中不写入文件' },
        inPlace: { type: 'boolean', description: '默认 false：另存为 _脱敏.pdf；true 则原地脱敏（自动备份）' },
        allowPartial: { type: 'boolean', description: '默认 false：当部分目标 0 命中时中止；显式传 true 才允许仅脱敏已命中目标' },
        outputPath: { type: 'string', description: '可选：另存输出路径' },
        scrubMetadata: { type: 'boolean', description: '可选：是否同时清理元数据与隐藏文本' },
        filePath: { type: 'string', description: '可选：指定 PDF 路径' },
      },
      required: ['targets'],
    },
  },
  {
    name: 'pdf_compare',
    description:
      '对比当前 PDF（新版）与指定旧版 PDF 的文本差异（修改/新增/删除）。可选 annotate: true 将差异高亮与删除便签写入当前文档。',
    category: 'write',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        otherFilePath: { type: 'string', description: '旧版 PDF 文件绝对路径' },
        startPage: { type: 'integer', description: '可选：起始页码（1-based）' },
        endPage: { type: 'integer', description: '可选：结束页码（1-based）' },
        annotate: { type: 'boolean', description: '可选：是否自动将差异写入当前 PDF 批注（默认 false）' },
        maxChanges: { type: 'integer', description: '可选：最多返回变更数（默认 200）' },
        filePath: { type: 'string', description: '可选：指定新版 PDF 路径' },
      },
      required: ['otherFilePath'],
    },
  },
  {
    name: 'pdf_translate',
    description:
      '【PDF 翻译】提取指定页水平正文块（自动跳过旋转斜向水印与竖排边栏文字）并并发翻译，另存为覆盖译文版（overlay，_译文.pdf）或双语对照版（bilingual，_双语.pdf），绝不修改原文件。单次最多 30 页；如需同时翻译并加盖新水印，建议先翻译再对输出文件加盖水印。',
    category: 'write',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        targetLang: { type: 'string', description: '目标语言（默认 zh-CN）' },
        mode: { type: 'string', enum: ['overlay', 'bilingual'], description: '输出模式（默认 overlay）' },
        startPage: { type: 'integer', description: '起始页码（1-based，默认 1）' },
        endPage: { type: 'integer', description: '结束页码（1-based，单次最多 30 页）' },
        glossary: { type: 'string', description: '可选：术语表约束' },
        outputPath: { type: 'string', description: '可选：输出 PDF 绝对路径' },
        filePath: { type: 'string', description: '可选：指定源 PDF 路径' },
      },
    },
  },
  {
    name: 'pdf_stamp',
    description:
      '向 PDF 页面加盖页眉（header）、页脚（footer）、页码（page_number）、水印（watermark）或 Bates 编号（bates），模板支持 {page}/{total}/{bates}。自动备份可撤销。',
    category: 'write',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        kind: { type: 'string', enum: ['header', 'footer', 'page_number', 'watermark', 'bates'] },
        text: { type: 'string', description: '文字模板，支持 {page} / {total} / {bates}' },
        pages: { type: 'array', items: { type: 'integer' }, description: '可选：限定页码列表' },
        position: { type: 'string', description: '可选：left / center / right' },
        fontSize: { type: 'number' },
        color: { type: 'string', description: '十六进制颜色' },
        opacity: { type: 'number', description: '透明度 (0.05–1.0)' },
        rotate: { type: 'number', description: '旋转角度（水印默认 -35）' },
        margin: { type: 'number', description: '页边距 pt（默认 24）' },
        batesPrefix: { type: 'string' },
        batesStart: { type: 'integer' },
        batesDigits: { type: 'integer' },
        filePath: { type: 'string', description: '可选：指定 PDF 路径' },
      },
      required: ['kind'],
    },
  },
  {
    name: 'pdf_structure',
    description:
      '管理 PDF 结构：set_toc（写入书签目录）、read_links（读取超链接）、add_link（添加外部 URL 或内部跳转链接）、set_metadata（合并更新标题/作者/关键词等元数据）。',
    category: 'write',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        action: { type: 'string', enum: ['set_toc', 'read_links', 'add_link', 'set_metadata'] },
        toc: { type: 'array', description: 'set_toc: [[level, title, page], ...]' },
        startPage: { type: 'integer' },
        endPage: { type: 'integer' },
        page: { type: 'integer' },
        rect: { type: 'array', items: { type: 'number' } },
        searchText: { type: 'string' },
        uri: { type: 'string' },
        targetPage: { type: 'integer' },
        metadata: { type: 'object', description: 'set_metadata: {title, author, subject, keywords, creator, producer}' },
        filePath: { type: 'string', description: '可选：指定 PDF 路径' },
      },
      required: ['action'],
    },
  },
  {
    name: 'pdf_export',
    description:
      'PDF 导出与优化（另存新文件）：extract_images（提取内嵌图片为 PNG）、to_markdown（转为 Markdown）、to_docx（需本机安装 pdf2docx）、compress（压缩优化体积）。',
    category: 'write',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        action: { type: 'string', enum: ['extract_images', 'to_markdown', 'to_docx', 'compress'] },
        pages: { type: 'array', items: { type: 'integer' } },
        minSize: { type: 'integer', description: 'extract_images 最小宽高像素（默认 64）' },
        outputDir: { type: 'string', description: 'extract_images 输出目录' },
        outputPath: { type: 'string', description: 'to_markdown / to_docx / compress 输出路径' },
        imageDpi: { type: 'integer', description: 'compress 图片目标 DPI（默认 150）' },
        jpegQuality: { type: 'integer', description: 'compress JPEG 质量（默认 75）' },
        filePath: { type: 'string', description: '可选：指定 PDF 路径' },
      },
      required: ['action'],
    },
  },
  {
    name: 'pdf_review_annotations',
    description:
      '审阅流管理：summary（汇总全部批注、回复及状态为平面表格，可分页并继续推送工作区）、reply（回复指定批注）、set_status（设置 Accepted/Rejected/Cancelled/Completed/None 状态）。',
    category: 'write',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        action: { type: 'string', enum: ['summary', 'reply', 'set_status'] },
        annotId: { type: 'string', description: 'reply / set_status 目标批注 ID（支持精确 xref:页码:对象号）' },
        page: { type: 'integer', description: '可选：限定目标批注所在页码（1-based）' },
        offset: { type: 'integer', description: '可选：summary 分页偏移量（默认 0）' },
        limit: { type: 'integer', description: '可选：summary 单次返回条数（1–500，默认 300）' },
        text: { type: 'string', description: 'reply 回复内容' },
        status: { type: 'string', enum: ['Accepted', 'Rejected', 'Cancelled', 'Completed', 'None'] },
        filePath: { type: 'string', description: '可选：指定 PDF 路径' },
      },
      required: ['action'],
    },
  },
  {
    name: 'pdf_list_snapshots',
    description: '列出当前 PDF 的本机历史备份快照列表（snapshotId、描述、时间、大小）。',
    category: 'read',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        filePath: { type: 'string', description: '可选：指定 PDF 路径' },
      },
    },
  },
  {
    name: 'pdf_restore_snapshot',
    description: '将当前 PDF 恢复到指定历史快照（恢复前会自动备份当前版本并支持撤销）。',
    category: 'write',
    host: 'pdf',
    parameters: {
      type: 'object',
      properties: {
        snapshotId: { type: 'string', description: '要恢复的快照 ID' },
        filePath: { type: 'string', description: '可选：目标 PDF 路径（用于核验快照归属）' },
      },
      required: ['snapshotId'],
    },
  },
];

const UNDO_STORAGE_KEY = 'gemini-office.pdf.undoStack.v1';

const ADVANCED_TOOL_OPS: Record<string, { op: string; undoLabel: (args: Record<string, unknown>) => string }> = {
  pdf_query_doc: { op: 'query', undoLabel: () => '检索 PDF 文档' },
  pdf_summarize_doc: { op: 'summarize', undoLabel: () => '总结 PDF 文档' },
  pdf_ocr_pages: { op: 'ocr', undoLabel: () => 'OCR 写入文字层' },
  pdf_preview_body_edit: { op: 'preview_edit', undoLabel: () => '预览正文修改' },
  pdf_form_read: { op: 'form_read', undoLabel: () => '读取表单' },
  pdf_form_fill: { op: 'form_fill', undoLabel: () => '填写 PDF 表单' },
  pdf_redact: { op: 'redact', undoLabel: () => '隐私脱敏' },
  pdf_compare: { op: 'compare', undoLabel: () => '写入版本对比批注' },
  pdf_translate: { op: 'translate', undoLabel: () => '翻译 PDF' },
  pdf_stamp: { op: 'stamp', undoLabel: (a) => `加盖内容 (${String(a.kind || 'stamp')})` },
  pdf_structure: { op: 'structure', undoLabel: (a) => `结构修改 (${String(a.action || '')})` },
  pdf_export: { op: 'export', undoLabel: (a) => `导出 (${String(a.action || '')})` },
  pdf_review_annotations: { op: 'review', undoLabel: (a) => `审阅批注 (${String(a.action || '')})` },
};

export class PdfHostAdapter implements HostAdapter {
  readonly host = 'pdf' as const;
  readonly displayName = 'Adobe Acrobat PDF';

  private undoStack: PdfUndoEntry[] = [];
  private evictedEntries: Array<{ seq: number; filePath?: string; label: string; turnId?: string }> = [];
  private lastKnownFilePath: string | undefined;
  private nextMutationSeq = 0;
  private turnSeqCounter = 0;
  private turnOrderMap = new Map<string, number>();
  private turnCheckpointMap = new Map<number, string>();
  private callTurnMap = new Map<string, string>();

  constructor() {
    this.loadUndoStack();
  }

  private loadUndoStack(): void {
    try {
      const raw = window.localStorage.getItem(UNDO_STORAGE_KEY);
      if (!raw) return;
      const parsed = JSON.parse(raw) as unknown;
      if (Array.isArray(parsed)) {
        this.undoStack = parsed
          .filter(
            (item): item is PdfUndoEntry =>
              Boolean(item && typeof item === 'object' && typeof (item as PdfUndoEntry).snapshotId === 'string'),
          )
          .slice(-MAX_PDF_UNDO_TOTAL);
        for (const item of this.undoStack) {
          if (typeof item.seq === 'number' && item.seq > this.nextMutationSeq) {
            this.nextMutationSeq = item.seq;
          }
        }
      }
    } catch {
      // ignore storage errors
    }
  }

  private saveUndoStack(): void {
    try {
      window.localStorage.setItem(
        UNDO_STORAGE_KEY,
        JSON.stringify(this.undoStack.slice(-MAX_PDF_UNDO_TOTAL)),
      );
    } catch {
      // ignore storage errors
    }
  }

  private matchesActiveFile(entryFilePath?: string, explicitTargetPath?: string): boolean {
    const activeTarget = explicitTargetPath ?? this.lastKnownFilePath;
    if (!activeTarget || !entryFilePath) return false;
    return normalizePdfPath(entryFilePath) === normalizePdfPath(activeTarget);
  }

  private syncSnapshotsWithDisk(filePath: string | undefined, validSnapshotIds: Set<string>): void {
    if (!filePath) return;
    const targetNorm = normalizePdfPath(filePath);
    const beforeLen = this.undoStack.length;
    this.undoStack = this.undoStack.filter((entry) => {
      if (!entry.filePath) return true;
      if (normalizePdfPath(entry.filePath) !== targetNorm) return true;
      return validSnapshotIds.has(entry.snapshotId);
    });
    if (this.undoStack.length !== beforeLen) {
      this.saveUndoStack();
    }
  }

  private checkPasswordRequired(
    res: Record<string, unknown>,
    call: ToolCallRequest,
  ): ToolCallResult | null {
    if (res.needsPassword === true) {
      const fp =
        typeof res.filePath === 'string' && res.filePath.trim()
          ? res.filePath
          : this.lastKnownFilePath;
      try {
        window.dispatchEvent(
          new CustomEvent('gemini-office:pdf-password-required', {
            detail: { filePath: fp },
          }),
        );
      } catch {
        // ignore outside browser
      }
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error:
          '该 PDF 需要打开密码，已在侧边栏弹出密码输入框。请提示用户输入后重试，切勿在对话中索要或复述密码。',
      };
    }
    return null;
  }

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

    const activeFilePath = active.ok && active.hasActiveDoc ? active.filePath : undefined;
    const activeNorm = activeFilePath ? normalizePdfPath(activeFilePath) : '';
    const activeNameLower = (
      active.ok && active.hasActiveDoc
        ? active.fileName || (activeFilePath ? activeFilePath.split(/[/\\]/).pop() || '' : '')
        : ''
    )
      .trim()
      .toLowerCase();
    const docSwitched = Boolean(
      activeNorm &&
        this.lastKnownFilePath &&
        normalizePdfPath(this.lastKnownFilePath) !== activeNorm,
    );

    const selectionMatchesActivePdf = (() => {
      if (!selRes || selRes.host !== 'pdf' || !selRes.hasSelection || !selRes.text?.trim()) {
        return false;
      }
      if (!active.ok || !active.hasActiveDoc) {
        return false;
      }
      if (selRes.pdfAnchor?.filePath) {
        if (!activeNorm || normalizePdfPath(selRes.pdfAnchor.filePath) !== activeNorm) {
          return false;
        }
      }
      if (selRes.docId && selRes.docId.trim()) {
        const normDoc = normalizePdfPath(selRes.docId);
        if (normDoc.includes('\\')) {
          if (!activeNorm || normDoc !== activeNorm) return false;
        } else if (activeNameLower && normDoc !== activeNameLower) {
          return false;
        }
      } else if (!selRes.pdfAnchor?.filePath && docSwitched) {
        // Unattributed selection from before document switch must not leak into the new document
        return false;
      }
      return true;
    })();

    const pdfSelection = selectionMatchesActivePdf ? selRes : null;

    if (active.ok && active.hasActiveDoc) {
      if (active.filePath) {
        this.lastKnownFilePath = active.filePath;
      }
      const docName = active.fileName || active.title || '当前 PDF';
      const curPage = active.currentPage || 1;
      const total = active.pageCount || '?';
      const badge = `${docName} · 第 ${curPage}/${total} 页${active.needsPassword ? ' · 🔒需密码' : ''}`;
      const lines = [
        `当前 Adobe Acrobat 打开文档：${docName}${active.pinned ? '（手动固定文件模式）' : ''}`,
        active.filePath ? `磁盘路径：${active.filePath}` : '磁盘路径：未能解析（请确保文件已保存在本机磁盘）',
        `总页数：${total}，当前所在页：第 ${curPage} 页`,
        active.needsPassword
          ? '注意：该 PDF 已加密且尚未解锁，请先点击侧边栏「输入密码」解锁后再执行读取或编辑。'
          : '',
        active.pinned
          ? '注意：当前为手动固定文件模式（不依赖 Acrobat），写入会直接修改磁盘文件；若文件正被其他阅读器占用，写入可能失败。'
          : active.dirty
            ? '注意：Acrobat 中有未保存修改（写入工具会先自动保存再安全重载）'
            : '',
        status?.ok
          ? `PDF 引擎：PyMuPDF ${status.pymupdfVersion || ''} 就绪`
          : `PDF 引擎异常：${status?.error || '未探测到 PyMuPDF'}`,
        pdfSelection
          ? `最近划词选区（${pdfSelection.label || pdfSelection.source || 'PDF'}）：\n"""\n${pdfSelection.text!.slice(0, 600)}\n"""`
          : '',
        pdfSelection?.pdfAnchor
          ? `划词位置：第 ${pdfSelection.pdfAnchor.page} 页${
              pdfSelection.pdfAnchor.rect
                ? `，anchorRect=[${pdfSelection.pdfAnchor.rect.join(', ')}]（调用 pdf_add_annotations / pdf_edit_body_text 时传 page + searchText + anchorRect 可精确命中同页重复文字）`
                : ''
            }`
          : '',
      ].filter(Boolean);
      return {
        badge: active.pinned
          ? `📌 ${docName}${active.needsPassword ? ' · 🔒需密码' : ''}`
          : badge,
        promptContext: lines.join('\n'),
        selectionText: pdfSelection?.text,
        pdfState: {
          hasDoc: true,
          pinned: Boolean(active.pinned),
          filePath: active.filePath,
          docKey:
            buildPdfDocKey({
              filePath: active.filePath,
              fileName: active.fileName,
              title: active.title,
            }) || undefined,
          displayName: docName,
          needsPassword: Boolean(active.needsPassword),
          reopening: Boolean(active.reopening),
          openDocCount: active.openDocCount,
          openFileNames: active.openFileNames,
          openFilePaths: active.openFilePaths,
          statusOk: true,
        },
      };
    }

    if (active.ok && !active.reopening) {
      this.lastKnownFilePath = undefined;
    }

    const hint = !active.acrobatRunning
      ? 'Adobe Acrobat 当前未运行'
      : 'Adobe Acrobat 当前未打开 PDF 文档';
    return {
      badge: hint,
      promptContext: [
        `${hint}。请提示用户在 Adobe Acrobat 中打开目标 PDF 文档，或在侧边栏点击「选择 PDF 文件…」进入固定文件模式后再执行操作。`,
        pdfSelection?.text ? `最近捕获的 PDF 划词：\n${pdfSelection.text.slice(0, 600)}` : '',
      ]
        .filter(Boolean)
        .join('\n'),
      selectionText: pdfSelection?.text,
      pdfState: {
        hasDoc: false,
        pinned: false,
        openDocCount: active.ok ? (active.openDocCount ?? 0) : undefined,
        openFileNames: active.ok ? (active.openFileNames ?? []) : undefined,
        openFilePaths: active.ok ? (active.openFilePaths ?? []) : undefined,
        statusOk: Boolean(active.ok),
      },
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
      '- 长文档请优先使用 `pdf_query_doc`（BM25 检索）和 `pdf_summarize_doc`（分段并发总结），避免逐页读取塞满上下文。',
      '- 若检测到无文字层的扫描页，主动提议使用 `pdf_ocr_pages`；需要后续检索或批注时建议开启 `writeTextLayer: true`。',
      '- 正式修改正文前可先调用 `pdf_preview_body_edit` 查看修改前/后对比预览图。',
      '- 隐私脱敏（`pdf_redact`）默认先 `dryRun: true` 预览掩码清单，正式执行默认 `inPlace: false` 另存脱敏副本并提醒原文件与快照仍含敏感内容。',
      '- `pdf_translate` 会自动跳过旋转水印并保留原文件；若用户同时需要翻译和添加新水印/页眉页脚，请先执行 `pdf_translate`，再对输出文件调用 `pdf_stamp`。',
      '- 引用原文时优先使用 `[[pdf:page:N:原文精确短语|标签]]`，短语从原文逐字摘取 6–30 字，且不要跨行。',
      '- 若上下文提供了 `anchorRect`，调用 `pdf_add_annotations` / `pdf_edit_body_text` 时一并传入以精确定位同页重复文字。',
    ].join('\n');
  }

  getTools(): ToolDefinition[] {
    return PDF_TOOLS;
  }

  classifyToolCall(call: ToolCallRequest): 'read' | 'write' | undefined {
    const a = call.args || {};
    if (call.name === 'pdf_redact') {
      return a.dryRun !== false ? 'read' : 'write';
    }
    if (call.name === 'pdf_compare') {
      return a.annotate !== true ? 'read' : 'write';
    }
    if (call.name === 'pdf_review_annotations') {
      return !a.action || a.action === 'summary' ? 'read' : 'write';
    }
    if (call.name === 'pdf_structure') {
      return a.action === 'read_links' ? 'read' : 'write';
    }
    if (call.name === 'pdf_ocr_pages') {
      return a.writeTextLayer !== true ? 'read' : 'write';
    }
    const def = PDF_TOOLS.find((t) => t.name === call.name);
    return def?.category;
  }

  validateToolCall(
    call: ToolCallRequest,
  ):
    | { ok: true; normalizedCall?: ToolCallRequest; preview?: string }
    | { ok: false; error: string } {
    const a = call.args || {};
    const checkPageArr = (raw: unknown, field: string): string | null => {
      if (!Array.isArray(raw) || raw.length === 0) {
        return `参数 ${field} 必须为非空正整数页码数组`;
      }
      const invalid = raw.filter(
        (p) => typeof p !== 'number' || !Number.isSafeInteger(p) || p < 1,
      );
      if (invalid.length > 0) {
        return `参数 ${field} 包含无效页码（${invalid.join(', ')}），已阻止操作`;
      }
      return null;
    };
    const checkRect = (raw: unknown, field: string): string | null => {
      if (
        !Array.isArray(raw) ||
        raw.length !== 4 ||
        raw.some((v) => typeof v !== 'number' || !Number.isFinite(v))
      ) {
        return `参数 ${field} 必须是 4 元有限数字数组 [x0, y0, x1, y1]`;
      }
      const [x0, y0, x1, y1] = raw as [number, number, number, number];
      if (x1 <= x0 || y1 <= y0) {
        return `参数 ${field} 方向无效或面积为 0（须满足 x1 > x0 且 y1 > y0）`;
      }
      return null;
    };

    if (call.name === 'pdf_manage_pages') {
      const action = String(a.action || '').trim();
      if (action === 'rotate' || action === 'delete_pages' || action === 'extract_pages') {
        const err = checkPageArr(a.pages, 'pages');
        if (err) return { ok: false, error: err };
      }
      if (action === 'crop' && a.pages !== undefined) {
        const err = checkPageArr(a.pages, 'pages');
        if (err) return { ok: false, error: `${err}，不会自动扩展到全文` };
      }
      if (action === 'rotate' && a.angle !== undefined) {
        const ang = a.angle;
        if (
          typeof ang !== 'number' ||
          !Number.isSafeInteger(ang) ||
          ![90, 180, 270, -90, -180, -270].includes(ang)
        ) {
          return {
            ok: false,
            error: `无效的旋转角度 angle=${String(ang)}，必须为 ±90 / ±180 / ±270（不能为 0）`,
          };
        }
      }
      if (action === 'insert_blank') {
        if (a.count !== undefined) {
          if (typeof a.count !== 'number' || !Number.isSafeInteger(a.count) || a.count < 1 || a.count > 50) {
            return { ok: false, error: `插页数量 count=${String(a.count)} 无效，必须为 1 到 50 的整数` };
          }
        }
        if (a.afterPage !== undefined) {
          if (typeof a.afterPage !== 'number' || !Number.isSafeInteger(a.afterPage) || a.afterPage < 0) {
            return { ok: false, error: `插入位置 afterPage=${String(a.afterPage)} 必须为 >= 0 的整数` };
          }
        }
      }
      if (action === 'merge') {
        if (a.sourcePages !== undefined) {
          const err = checkPageArr(a.sourcePages, 'sourcePages');
          if (err) return { ok: false, error: err };
        }
        if (a.afterPage !== undefined) {
          if (typeof a.afterPage !== 'number' || !Number.isSafeInteger(a.afterPage) || a.afterPage < 0) {
            return { ok: false, error: `插入位置 afterPage=${String(a.afterPage)} 必须为 >= 0 的整数` };
          }
        }
      }
      if (action === 'reorder') {
        const err = checkPageArr(a.newOrder, 'newOrder');
        if (err) return { ok: false, error: err };
      }
    }

    if (call.name === 'pdf_delete_annotations') {
      if (a.annotIds !== undefined) {
        if (!Array.isArray(a.annotIds) || a.annotIds.length === 0) {
          return { ok: false, error: 'annotIds 必须为非空字符串数组（不可为空数组），已阻止删除' };
        }
        if (a.annotIds.some((id) => typeof id !== 'string' || !id.trim())) {
          return { ok: false, error: 'annotIds 包含空白或非法批注 ID，已整批拒绝且未删除任何批注' };
        }
      }
      if (a.page !== undefined) {
        if (typeof a.page !== 'number' || !Number.isSafeInteger(a.page) || a.page < 1) {
          return { ok: false, error: `无效的页码 page=${String(a.page)}` };
        }
      }
      if (a.deleteAllOnPage !== undefined && typeof a.deleteAllOnPage !== 'boolean') {
        return { ok: false, error: 'deleteAllOnPage 必须为布尔值' };
      }
      if (a.scope !== undefined && (typeof a.scope !== 'string' || !['ids', 'author', 'page'].includes(a.scope))) {
        return { ok: false, error: `不支持的删除范围 scope=${String(a.scope)}` };
      }
      const hasIds = Array.isArray(a.annotIds) && a.annotIds.length > 0;
      const hasAuthor = typeof a.author === 'string' && a.author.trim().length > 0;
      if (!hasIds && !hasAuthor) {
        if (a.page === undefined) {
          return { ok: false, error: '请至少指定 annotIds、author 或显式整页删除条件（page + scope="page"）' };
        }
        if (a.scope !== 'page' && a.deleteAllOnPage !== true) {
          return {
            ok: false,
            error: '按整页批量删除全部批注必须显式传入 scope="page"（或 deleteAllOnPage: true），已阻止执行',
          };
        }
      }
    }

    if (call.name === 'pdf_edit_body_text' || call.name === 'pdf_preview_body_edit') {
      if (!Array.isArray(a.edits) || a.edits.length === 0) {
        return { ok: false, error: 'edits 必须是非空数组' };
      }
      const validOps = new Set(['replace', 'delete', 'insert']);
      for (let i = 0; i < a.edits.length; i += 1) {
        const ed = a.edits[i] as Record<string, unknown> | null;
        if (!ed || typeof ed !== 'object' || Array.isArray(ed)) {
          return { ok: false, error: `edits[${i}] 必须是对象` };
        }
        if (typeof ed.page !== 'number' || !Number.isSafeInteger(ed.page) || ed.page < 1) {
          return { ok: false, error: `edits[${i}].page=${String(ed.page)} 必须为 >= 1 的整数` };
        }
        const op = ed.operation === undefined ? 'replace' : ed.operation;
        if (typeof op !== 'string' || !validOps.has(op.trim().toLowerCase())) {
          return { ok: false, error: `edits[${i}].operation=${String(op)} 无效，仅支持 replace / delete / insert` };
        }
        const normOp = op.trim().toLowerCase();
        if (normOp === 'replace' || normOp === 'insert') {
          if (typeof ed.newText !== 'string' || !ed.newText.trim()) {
            return {
              ok: false,
              error: `edits[${i}] (${normOp}) 必须提供非空的 newText 字符串（若需删除原文请显式使用 operation="delete"）`,
            };
          }
        }
        if (ed.occurrence !== undefined) {
          if (typeof ed.occurrence !== 'number' || !Number.isSafeInteger(ed.occurrence) || ed.occurrence < 0) {
            return { ok: false, error: `edits[${i}].occurrence=${String(ed.occurrence)} 必须为 >= 0 的整数` };
          }
        }
        if (ed.allOccurrences !== undefined && typeof ed.allOccurrences !== 'boolean') {
          return { ok: false, error: `edits[${i}].allOccurrences 必须为布尔值 true/false` };
        }
        if (ed.rect !== undefined) {
          const rErr = checkRect(ed.rect, `edits[${i}].rect`);
          if (rErr) return { ok: false, error: rErr };
        }
        if (ed.rect === undefined && (typeof ed.searchText !== 'string' || !ed.searchText.trim())) {
          return { ok: false, error: `edits[${i}] (${normOp}) 需要提供 searchText 或有效的 rect` };
        }
      }
    }

    if (call.name === 'pdf_add_annotations') {
      if (!Array.isArray(a.annotations) || a.annotations.length === 0) {
        return { ok: false, error: 'annotations 必须是非空数组' };
      }
      const validKinds = new Set(['highlight', 'underline', 'squiggly', 'strikeout', 'note', 'replace', 'freetext']);
      for (let i = 0; i < a.annotations.length; i += 1) {
        const item = a.annotations[i] as Record<string, unknown> | null;
        if (!item || typeof item !== 'object' || Array.isArray(item)) {
          return { ok: false, error: `annotations[${i}] 必须是对象` };
        }
        if (typeof item.kind !== 'string' || !validKinds.has(item.kind.trim().toLowerCase())) {
          return { ok: false, error: `annotations[${i}].kind=${String(item.kind)} 无效` };
        }
        if (typeof item.page !== 'number' || !Number.isSafeInteger(item.page) || item.page < 1) {
          return { ok: false, error: `annotations[${i}].page=${String(item.page)} 必须为 >= 1 的整数` };
        }
        if (item.occurrence !== undefined) {
          if (typeof item.occurrence !== 'number' || !Number.isSafeInteger(item.occurrence) || item.occurrence < 0) {
            return { ok: false, error: `annotations[${i}].occurrence=${String(item.occurrence)} 必须为 >= 0 的整数` };
          }
        }
        if (item.rect !== undefined) {
          const rErr = checkRect(item.rect, `annotations[${i}].rect`);
          if (rErr) return { ok: false, error: rErr };
        }
      }
    }

    if (call.name === 'pdf_stamp') {
      const validKinds = new Set(['header', 'footer', 'page_number', 'watermark', 'bates']);
      if (typeof a.kind !== 'string' || !validKinds.has(a.kind.trim().toLowerCase())) {
        return { ok: false, error: `不支持的加盖类型 kind=${String(a.kind)}` };
      }
      if (a.pages !== undefined) {
        const err = checkPageArr(a.pages, 'pages');
        if (err) return { ok: false, error: `${err}，不会自动扩展到全文` };
      }
      if ((a.kind === 'header' || a.kind === 'footer') && (typeof a.text !== 'string' || !a.text.trim())) {
        return { ok: false, error: `${a.kind} 必须提供非空 text 内容` };
      }
    }

    if (call.name === 'pdf_redact') {
      if (!Array.isArray(a.targets) || a.targets.length === 0) {
        return { ok: false, error: 'targets 必须是非空数组' };
      }
      for (const bk of ['dryRun', 'inPlace', 'scrubMetadata', 'allowPartial'] as const) {
        if (a[bk] !== undefined && typeof a[bk] !== 'boolean') {
          return { ok: false, error: `参数 ${bk} 必须为布尔值` };
        }
      }
      for (let i = 0; i < a.targets.length; i += 1) {
        const t = a.targets[i] as Record<string, unknown> | null;
        if (!t || typeof t !== 'object' || Array.isArray(t)) {
          return { ok: false, error: `targets[${i}] 必须是对象` };
        }
        if (t.page !== undefined) {
          if (typeof t.page !== 'number' || !Number.isSafeInteger(t.page) || t.page < 1) {
            return { ok: false, error: `targets[${i}].page=${String(t.page)} 必须为 >= 1 的整数` };
          }
        }
        if (t.rect !== undefined) {
          const rErr = checkRect(t.rect, `targets[${i}].rect`);
          if (rErr) return { ok: false, error: rErr };
        }
      }
    }

    if (
      call.name === 'pdf_read_pages' ||
      call.name === 'pdf_read_annotations' ||
      call.name === 'pdf_search_text' ||
      call.name === 'pdf_extract_tables' ||
      call.name === 'pdf_translate' ||
      call.name === 'pdf_compare'
    ) {
      if (a.startPage !== undefined && (typeof a.startPage !== 'number' || !Number.isSafeInteger(a.startPage) || a.startPage < 1)) {
        return { ok: false, error: `无效的 startPage=${String(a.startPage)}` };
      }
      if (a.endPage !== undefined && (typeof a.endPage !== 'number' || !Number.isSafeInteger(a.endPage) || a.endPage < 1)) {
        return { ok: false, error: `无效的 endPage=${String(a.endPage)}` };
      }
      if (typeof a.startPage === 'number' && typeof a.endPage === 'number' && a.endPage < a.startPage) {
        return { ok: false, error: `endPage (${a.endPage}) 不能小于 startPage (${a.startPage})` };
      }
      if (call.name === 'pdf_read_pages' && a.includeBlocks !== undefined && typeof a.includeBlocks !== 'boolean') {
        return { ok: false, error: 'includeBlocks 必须为布尔值' };
      }
      if (call.name === 'pdf_search_text' && a.maxMatches !== undefined && (typeof a.maxMatches !== 'number' || !Number.isSafeInteger(a.maxMatches) || a.maxMatches < 1)) {
        return { ok: false, error: `无效的 maxMatches=${String(a.maxMatches)}` };
      }
    }

    if (call.name === 'pdf_render_page') {
      if (a.page !== undefined && (typeof a.page !== 'number' || !Number.isSafeInteger(a.page) || a.page < 1)) {
        return { ok: false, error: `无效的 page=${String(a.page)}` };
      }
      if (a.dpi !== undefined && (typeof a.dpi !== 'number' || !Number.isFinite(a.dpi) || a.dpi < 36 || a.dpi > 600)) {
        return { ok: false, error: `无效的 dpi=${String(a.dpi)}（必须在 36–600 之间）` };
      }
      if (a.rect !== undefined) {
        const rErr = checkRect(a.rect, 'rect');
        if (rErr) return { ok: false, error: rErr };
      }
    }

    if (call.name === 'pdf_insert_image') {
      if (a.page !== undefined && (typeof a.page !== 'number' || !Number.isSafeInteger(a.page) || a.page < 1)) {
        return { ok: false, error: `无效的 page=${String(a.page)}` };
      }
      if (a.newPage !== undefined && typeof a.newPage !== 'boolean') {
        return { ok: false, error: 'newPage 必须为布尔值' };
      }
      if (a.rect !== undefined) {
        const rErr = checkRect(a.rect, 'rect');
        if (rErr) return { ok: false, error: rErr };
      }
    }

    return { ok: true };
  }

  async prepareActionPreview(
    call: ToolCallRequest,
    targetLock?: HostTargetLock | null,
  ): Promise<string | null> {
    const base = this.describeActionPreview(call);
    const a = call.args || {};
    let filePath =
      (targetLock?.filePath && targetLock.filePath.trim()) ||
      (typeof a.filePath === 'string' && a.filePath.trim() ? a.filePath.trim() : '');
    let docName =
      targetLock?.label || (filePath ? filePath.split(/[/\\]/).pop() || filePath : '');
    if (!docName) {
      try {
        const active = await getPdfActiveDocApi();
        if (active.ok && active.hasActiveDoc) {
          filePath = active.filePath || '';
          docName = active.fileName || active.title || (filePath ? filePath.split(/[/\\]/).pop() || '' : '');
          if (filePath) this.lastKnownFilePath = filePath;
        }
      } catch {
        // ignore preview fetch error
      }
    }
    if (!docName && this.lastKnownFilePath) {
      docName = this.lastKnownFilePath.split(/[/\\]/).pop() || '';
    }
    const pagesHint = this.extractPagesSummaryForPreview(call);
    const targetPrefix = docName
      ? `[${docName}${pagesHint ? ` · ${pagesHint}` : ''}] `
      : pagesHint
        ? `[${pagesHint}] `
        : '';
    return `${targetPrefix}${base}`;
  }

  private extractPagesSummaryForPreview(call: ToolCallRequest): string {
    const a = call.args || {};
    if (typeof a.page === 'number') return `第 ${a.page} 页`;
    if (Array.isArray(a.pages) && a.pages.length > 0) {
      const list = a.pages.slice(0, 6).map(String).join(',');
      return `第 ${list}${a.pages.length > 6 ? '…' : ''} 页`;
    }
    if (typeof a.startPage === 'number' || typeof a.endPage === 'number') {
      return `第 ${Number(a.startPage ?? 1)}–${a.endPage !== undefined ? String(a.endPage) : '末'} 页`;
    }
    if (Array.isArray(a.edits) && a.edits.length > 0) {
      const ps = Array.from(
        new Set(
          (a.edits as Array<{ page?: unknown }>)
            .map((e) => Number(e?.page))
            .filter((n) => Number.isFinite(n) && n >= 1),
        ),
      ).sort((x, y) => x - y);
      if (ps.length > 0) return `第 ${ps.slice(0, 6).join(',')}${ps.length > 6 ? '…' : ''} 页`;
    }
    if (Array.isArray(a.annotations) && a.annotations.length > 0) {
      const ps = Array.from(
        new Set(
          (a.annotations as Array<{ page?: unknown }>)
            .map((e) => Number(e?.page))
            .filter((n) => Number.isFinite(n) && n >= 1),
        ),
      ).sort((x, y) => x - y);
      if (ps.length > 0) return `第 ${ps.slice(0, 6).join(',')}${ps.length > 6 ? '…' : ''} 页`;
    }
    return '';
  }

  async captureTargetLock(call?: ToolCallRequest): Promise<HostTargetLock | null> {
    const explicit =
      typeof call?.args?.filePath === 'string' && call.args.filePath.trim()
        ? call.args.filePath.trim()
        : undefined;
    try {
      const active = await getPdfActiveDocApi();
      if (explicit) {
        const sameAsActive =
          active.ok &&
          active.filePath &&
          normalizePdfPath(active.filePath) === normalizePdfPath(explicit);
        const version = sameAsActive && !active.dirty ? active.docVersion : undefined;
        return {
          targetId: normalizePdfPath(explicit),
          filePath: explicit,
          version,
          label: explicit.split(/[/\\]/).pop() || explicit,
          frozenArgs: { filePath: explicit },
          meta: { explicit: true },
        };
      }
      if (active.ok && active.hasActiveDoc && active.filePath) {
        this.lastKnownFilePath = active.filePath;
        return {
          targetId: normalizePdfPath(active.filePath),
          filePath: active.filePath,
          version: !active.dirty ? active.docVersion : undefined,
          label: active.fileName || active.filePath.split(/[/\\]/).pop() || active.filePath,
          frozenArgs: { filePath: active.filePath },
          meta: { explicit: false },
        };
      }
    } catch {
      // return null so agentRunner halts rather than writing blindly
    }
    return null;
  }

  async verifyTargetLock(
    lock: HostTargetLock,
    call?: ToolCallRequest,
  ): Promise<{ ok: true } | { ok: false; reason: string }> {
    const isExplicit = Boolean(lock.meta?.explicit);
    const active = await getPdfActiveDocApi();
    if (!isExplicit) {
      if (!active.ok || !active.hasActiveDoc || !active.filePath) {
        return { ok: false, reason: `审批期间目标 PDF「${lock.label || lock.targetId}」已关闭或不可用` };
      }
      const curId = normalizePdfPath(active.filePath);
      if (curId !== lock.targetId) {
        const curName = active.fileName || active.filePath.split(/[/\\]/).pop() || active.filePath;
        return {
          ok: false,
          reason: `目标 PDF 已从「${lock.label || lock.targetId}」切换为「${curName}」`,
        };
      }
      if (lock.version && active.docVersion && active.docVersion !== lock.version) {
        return {
          ok: false,
          reason: `目标 PDF「${lock.label || lock.targetId}」在审批期间已被外部修改（版本已变化）`,
        };
      }
      return { ok: true };
    }
    const callPath =
      typeof call?.args?.filePath === 'string' && call.args.filePath.trim()
        ? call.args.filePath.trim()
        : lock.filePath;
    if (!callPath || normalizePdfPath(callPath) !== lock.targetId) {
      return { ok: false, reason: '执行路径与审批目标不一致' };
    }
    if (
      lock.version &&
      active.ok &&
      active.filePath &&
      normalizePdfPath(active.filePath) === lock.targetId &&
      active.docVersion &&
      active.docVersion !== lock.version
    ) {
      return {
        ok: false,
        reason: `目标 PDF「${lock.label || lock.targetId}」在审批期间已被外部修改（版本已变化）`,
      };
    }
    return { ok: true };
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
        if (a.scope === 'page' || a.deleteAllOnPage === true) {
          return `整页删除第 ${String(a.page ?? '?')} 页上的全部 PDF 批注（自动备份可撤销）`;
        }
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
      case 'pdf_ocr_pages':
        return a.writeTextLayer === true
          ? '对扫描页执行 OCR 并写入可搜索隐藏文字层（自动备份可撤销）'
          : '对扫描页执行 OCR 识别（仅缓存文本）';
      case 'pdf_form_fill':
        return '批量填写 PDF 表单字段（自动备份可撤销）';
      case 'pdf_redact':
        return a.dryRun === false
          ? a.inPlace === true
            ? '对当前 PDF 执行原地真脱敏（高危，自动备份）'
            : '对 PDF 执行真脱敏并另存副本'
          : '扫描并预览 PDF 敏感信息脱敏清单（dryRun）';
      case 'pdf_compare':
        return a.annotate === true
          ? '对比新旧 PDF 差异并写入批注（自动备份可撤销）'
          : '对比新旧两版 PDF 文本差异';
      case 'pdf_translate':
        return `将 PDF 翻译并另存为${a.mode === 'bilingual' ? '双语对照' : '译文'}副本`;
      case 'pdf_stamp': {
        const scopeDesc = Array.isArray(a.pages) && a.pages.length > 0
          ? `指定 ${a.pages.length} 页`
          : '全文全部页面';
        return `向 PDF ${scopeDesc}加盖内容：${String(a.kind || 'stamp')}（自动备份可撤销）`;
      }
      case 'pdf_structure':
        return `执行 PDF 结构操作：${String(a.action || '')}`;
      case 'pdf_export':
        return `执行 PDF 导出/压缩：${String(a.action || '')}`;
      case 'pdf_review_annotations':
        return `执行 PDF 批注审阅操作：${String(a.action || 'summary')}`;
      case 'pdf_restore_snapshot':
        return `将 PDF 恢复至快照 ${String(a.snapshotId || '')}（恢复前自动备份当前版本）`;
      default:
        return call.name;
    }
  }

  beginTurn(turnId: string): number {
    const startSeq = ++this.nextMutationSeq;
    const order = ++this.turnSeqCounter;
    this.turnOrderMap.set(turnId, order);
    this.turnCheckpointMap.set(startSeq, turnId);
    return startSeq;
  }

  bindCallToTurn(callId: string, turnId: string): void {
    if (!callId || !turnId) return;
    this.callTurnMap.set(callId, turnId);
    if (this.callTurnMap.size > 200) {
      const oldest = this.callTurnMap.keys().next().value;
      if (oldest !== undefined) this.callTurnMap.delete(oldest);
    }
  }

  private resolveCallTurnId(callId: string, execContext?: ToolExecutionContext): string | undefined {
    const mapped = this.callTurnMap.get(callId);
    if (mapped) this.callTurnMap.delete(callId);
    return execContext?.turnId ?? mapped;
  }

  private pushUndo(
    snapshotId: unknown,
    label: string,
    filePath?: unknown,
    annotIds?: string[],
    meta?: { postWriteVersion?: string; turnId?: string },
  ): void {
    if (typeof snapshotId === 'string' && snapshotId.trim()) {
      const seq = ++this.nextMutationSeq;
      const fp = typeof filePath === 'string' && filePath.trim() ? filePath.trim() : undefined;
      if (fp && !this.lastKnownFilePath) {
        this.lastKnownFilePath = fp;
      }
      const turnId = meta?.turnId;
      const turnOrder = turnId ? this.turnOrderMap.get(turnId) : undefined;
      this.undoStack.push({
        snapshotId: snapshotId.trim(),
        label,
        filePath: fp,
        annotIds: annotIds && annotIds.length > 0 ? annotIds : undefined,
        postWriteVersion: meta?.postWriteVersion,
        turnId,
        turnOrder,
        seq,
      });

      // Match server disk retention quota (MAX_PDF_SNAPSHOTS_PER_FILE = 30 per file)
      if (fp) {
        const targetNorm = normalizePdfPath(fp);
        const matchingIndices: number[] = [];
        for (let i = 0; i < this.undoStack.length; i += 1) {
          const item = this.undoStack[i];
          if (item?.filePath && normalizePdfPath(item.filePath) === targetNorm) {
            matchingIndices.push(i);
          }
        }
        while (matchingIndices.length > MAX_PDF_SNAPSHOTS_PER_FILE) {
          const oldestIdx = matchingIndices.shift()!;
          const [evicted] = this.undoStack.splice(oldestIdx, 1);
          if (evicted && typeof evicted.seq === 'number') {
            this.evictedEntries.push({
              seq: evicted.seq,
              filePath: evicted.filePath,
              label: evicted.label,
              turnId: evicted.turnId,
            });
            if (this.evictedEntries.length > 200) this.evictedEntries.shift();
          }
          // Adjust remaining indices after splice
          for (let j = 0; j < matchingIndices.length; j += 1) {
            matchingIndices[j]! -= 1;
          }
        }
      }

      if (this.undoStack.length > MAX_PDF_UNDO_TOTAL) {
        const evicted = this.undoStack.shift();
        if (evicted && typeof evicted.seq === 'number') {
          this.evictedEntries.push({
            seq: evicted.seq,
            filePath: evicted.filePath,
            label: evicted.label,
            turnId: evicted.turnId,
          });
        }
      }
      this.saveUndoStack();
    }
  }

  recordExternalSnapshot(snapshotId: string, label: string, filePath?: string): void {
    this.pushUndo(snapshotId, label, filePath);
  }

  async executeTool(
    call: ToolCallRequest,
    execContext?: ToolExecutionContext,
  ): Promise<ToolCallResult> {
    const validation = this.validateToolCall(call);
    if (!validation.ok) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: validation.error,
      };
    }
    const a = call.args || {};
    const resolvedTurnId = this.resolveCallTurnId(call.id, execContext);
    try {
      if (call.name === 'pdf_get_outline') {
        const res = await getPdfOutlineApi(
          typeof a.filePath === 'string' ? a.filePath : undefined,
        );
        const pwErr = this.checkPasswordRequired(res as Record<string, unknown>, call);
        if (pwErr) return pwErr;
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
          includeBlocks: a.includeBlocks === true,
        });
        const pwErr = this.checkPasswordRequired(res as Record<string, unknown>, call);
        if (pwErr) return pwErr;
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
        const pwErr = this.checkPasswordRequired(res as Record<string, unknown>, call);
        if (pwErr) return pwErr;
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
          offset: typeof a.offset === 'number' ? a.offset : undefined,
          limit: typeof a.limit === 'number' ? a.limit : undefined,
        });
        const pwErr = this.checkPasswordRequired(res as Record<string, unknown>, call);
        if (pwErr) return pwErr;
        const returnedCnt = Number(res.returned ?? (Array.isArray(res.annotations) ? res.annotations.length : 0));
        const totalCnt = Number(res.total ?? returnedCnt);
        return {
          callId: call.id,
          name: call.name,
          ok: Boolean(res.ok),
          summary: res.ok
            ? res.hasMore
              ? `已读取 ${returnedCnt}/${totalCnt} 条批注（还有更多，可用 offset=${String(res.nextOffset ?? returnedCnt)} 翻页）`
              : `共读取 ${totalCnt} 条批注`
            : undefined,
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
          expectedDocVersion: execContext?.targetLock?.version,
        });
        const pwErr = this.checkPasswordRequired(res as Record<string, unknown>, call);
        if (pwErr) return pwErr;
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
            {
              postWriteVersion: typeof res.docVersion === 'string' ? res.docVersion : undefined,
              turnId: resolvedTurnId,
            },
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
          annotIds: Array.isArray(a.annotIds) ? (a.annotIds as string[]) : undefined,
          page: typeof a.page === 'number' ? a.page : undefined,
          author: typeof a.author === 'string' ? a.author : undefined,
          scope: typeof a.scope === 'string' ? (a.scope as 'ids' | 'author' | 'page') : undefined,
          deleteAllOnPage: typeof a.deleteAllOnPage === 'boolean' ? a.deleteAllOnPage : undefined,
          expectedDocVersion: execContext?.targetLock?.version,
        });
        const pwErr = this.checkPasswordRequired(res as Record<string, unknown>, call);
        if (pwErr) return pwErr;
        if (res.ok && Number(res.deletedCount || 0) > 0) {
          this.pushUndo(
            res.snapshotId,
            `删除 ${String(res.deletedCount)} 条批注`,
            res.filePath,
            undefined,
            {
              postWriteVersion: typeof res.docVersion === 'string' ? res.docVersion : undefined,
              turnId: resolvedTurnId,
            },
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
          expectedDocVersion: execContext?.targetLock?.version,
        });
        const pwErr = this.checkPasswordRequired(res as Record<string, unknown>, call);
        if (pwErr) return pwErr;
        if (res.ok) {
          this.pushUndo(
            res.snapshotId,
            `修改 ${String(res.appliedCount ?? edits.length)} 处正文`,
            res.filePath,
            undefined,
            {
              postWriteVersion: typeof res.docVersion === 'string' ? res.docVersion : undefined,
              turnId: resolvedTurnId,
            },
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
        const pwErr = this.checkPasswordRequired(res as Record<string, unknown>, call);
        if (pwErr) return pwErr;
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
        const pwErr = this.checkPasswordRequired(res as Record<string, unknown>, call);
        if (pwErr) return pwErr;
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
          newPage: a.newPage === true,
          imageBase64: stripDataUrlPrefix(image.dataBase64),
          mimeType: image.mimeType || 'image/png',
          rect: Array.isArray(a.rect) && a.rect.length === 4 ? (a.rect as [number, number, number, number]) : undefined,
          expectedDocVersion: execContext?.targetLock?.version,
        });
        const pwErr = this.checkPasswordRequired(res as Record<string, unknown>, call);
        if (pwErr) return pwErr;
        if (res.ok) {
          execContext?.markImageInserted(image.id);
          this.pushUndo(
            res.snapshotId,
            `插入图片到第 ${String(res.page ?? 1)} 页`,
            res.filePath,
            undefined,
            {
              postWriteVersion: typeof res.docVersion === 'string' ? res.docVersion : undefined,
              turnId: resolvedTurnId,
            },
          );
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
        const action = String(a.action || '') as PdfManagePagesAction;
        const res = await managePdfPagesApi({
          filePath: typeof a.filePath === 'string' ? a.filePath : undefined,
          action,
          pages: Array.isArray(a.pages) ? a.pages.map(Number) : undefined,
          angle: typeof a.angle === 'number' ? a.angle : undefined,
          outputPath: typeof a.outputPath === 'string' ? a.outputPath : undefined,
          afterPage: typeof a.afterPage === 'number' ? a.afterPage : undefined,
          count: typeof a.count === 'number' ? a.count : undefined,
          newOrder: Array.isArray(a.newOrder) ? a.newOrder.map(Number) : undefined,
          sourcePath: typeof a.sourcePath === 'string' ? a.sourcePath : undefined,
          sourcePages: Array.isArray(a.sourcePages) ? a.sourcePages.map(Number) : undefined,
          ranges: Array.isArray(a.ranges) ? (a.ranges as Array<[number, number]>) : undefined,
          outputDir: typeof a.outputDir === 'string' ? a.outputDir : undefined,
          margins:
            a.margins && typeof a.margins === 'object'
              ? (a.margins as { top?: number; right?: number; bottom?: number; left?: number })
              : undefined,
          labels: Array.isArray(a.labels)
            ? (a.labels as Array<{ startpage: number; prefix?: string; style?: string; firstpagenum?: number }>)
            : undefined,
          expectedDocVersion: execContext?.targetLock?.version,
        });
        const pwErr = this.checkPasswordRequired(res, call);
        if (pwErr) return pwErr;
        if (res.ok && res.snapshotId) {
          this.pushUndo(
            res.snapshotId,
            `页面操作 (${action})`,
            res.filePath,
            undefined,
            {
              postWriteVersion: typeof res.docVersion === 'string' ? res.docVersion : undefined,
              turnId: resolvedTurnId,
            },
          );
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

      if (call.name === 'pdf_list_snapshots') {
        const res = await listPdfSnapshotsApi(
          typeof a.filePath === 'string' ? a.filePath : undefined,
        );
        if (res.ok && res.filePath && Array.isArray(res.snapshots)) {
          this.syncSnapshotsWithDisk(
            res.filePath,
            new Set(res.snapshots.map((s) => s.snapshotId)),
          );
        }
        return {
          callId: call.id,
          name: call.name,
          ok: Boolean(res.ok),
          summary: res.ok ? `共 ${String(res.snapshots?.length ?? 0)} 份历史快照` : undefined,
          error: res.ok ? undefined : String(res.error || '读取快照列表失败'),
          output: res,
        };
      }

      if (call.name === 'pdf_restore_snapshot') {
        const snapshotId = String(a.snapshotId || '').trim();
        const expectedFilePath =
          (typeof a.filePath === 'string' && a.filePath.trim() ? a.filePath.trim() : undefined) ||
          execContext?.targetLock?.filePath;
        const res = await restorePdfSnapshotApi(snapshotId, true, expectedFilePath);
        if (res.ok && res.backupSnapshotId) {
          this.pushUndo(res.backupSnapshotId, '恢复历史快照前版本', res.filePath, undefined, {
            turnId: resolvedTurnId,
          });
        }
        return {
          callId: call.id,
          name: call.name,
          ok: Boolean(res.ok),
          summary: res.ok ? `已恢复快照 ${snapshotId}` : undefined,
          error: res.ok ? undefined : String(res.error || '恢复快照失败'),
          output: res,
        };
      }

      const advSpec = ADVANCED_TOOL_OPS[call.name];
      if (advSpec) {
        const res = await runPdfOpApi(advSpec.op, a, {
          providerId: execContext?.providerId,
          model: execContext?.model,
          expectedDocVersion: execContext?.targetLock?.version,
        });
        const pwErr = this.checkPasswordRequired(res, call);
        if (pwErr) return pwErr;
        if (res.ok && res.snapshotId) {
          this.pushUndo(res.snapshotId, advSpec.undoLabel(a), res.filePath, undefined, {
            postWriteVersion: typeof res.docVersion === 'string' ? res.docVersion : undefined,
            turnId: resolvedTurnId,
          });
        }
        const rawImgs = Array.isArray(res.images)
          ? res.images
          : Array.isArray(res.previews)
            ? res.previews
            : [];
        const images: ToolResultImage[] = (
          rawImgs as Array<{
            mimeType?: string;
            dataBase64?: string;
            label?: string;
            widthPx?: number;
            heightPx?: number;
          }>
        )
          .filter((p) => p && typeof p.dataBase64 === 'string' && p.dataBase64.length > 0)
          .slice(0, 4)
          .map((p) => ({
            mimeType: p.mimeType || 'image/png',
            dataBase64: p.dataBase64!,
            label: p.label,
            widthPx: p.widthPx,
            heightPx: p.heightPx,
          }));
        const cleanOutput = { ...res, images: undefined, previews: undefined };
        const toolUsage =
          res.usage && typeof res.usage === 'object'
            ? (res.usage as ToolCallResult['usage'])
            : undefined;
        let summaryText = res.ok ? `${advSpec.undoLabel(a)}完成` : undefined;
        if (res.ok && call.name === 'pdf_translate') {
          const trCnt = Number(res.translatedCount ?? 0);
          const apCnt = Number(res.appliedCount ?? 0);
          const totCnt = Number(res.totalBlocks ?? trCnt);
          const failPages = Array.isArray(res.failedPages) ? res.failedPages : [];
          summaryText =
            failPages.length > 0
              ? `部分翻译完成：译文 ${trCnt}/${totCnt} 块 · 排版写入 ${apCnt} 块（未完整页：${failPages.join(', ')}）`
              : `翻译完成：译文 ${trCnt}/${totCnt} 块 · 排版写入 ${apCnt} 块`;
        }
        return {
          callId: call.id,
          name: call.name,
          ok: Boolean(res.ok),
          summary: summaryText,
          error: res.ok ? undefined : String(res.error || `PDF 工具 ${call.name} 执行失败`),
          output: cleanOutput,
          images: images.length > 0 ? images : undefined,
          ...(toolUsage ? { usage: toolUsage } : {}),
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
    const res = await navigatePdfPageApi({
      filePath: undefined,
      page: target.page,
      searchText: target.search,
    });
    if (!res.ok) {
      throw new Error(res.error || 'PDF 定位失败');
    }
  }

  getUndoState(): UndoCapability {
    for (let i = this.undoStack.length - 1; i >= 0; i -= 1) {
      const entry = this.undoStack[i];
      if (entry && this.matchesActiveFile(entry.filePath)) {
        return { canUndo: true, label: entry.label };
      }
    }
    return { canUndo: false };
  }

  getUndoDepth(): number {
    let count = 0;
    for (const entry of this.undoStack) {
      if (entry && this.matchesActiveFile(entry.filePath)) {
        count += 1;
      }
    }
    return count;
  }

  getMutationSequence(): number {
    return this.nextMutationSeq;
  }

  getTurnUndoSummary(
    sinceSequence: number,
    turnId?: string,
    filePath?: string,
  ): {
    count: number;
    restorableCount: number;
    nonRestorableLabels: string[];
  } {
    const resolvedTurnId = turnId || this.turnCheckpointMap.get(sinceSequence);
    const ownerOrder = resolvedTurnId ? this.turnOrderMap.get(resolvedTurnId) : undefined;
    const matchesEntry = (entry: { seq?: number; filePath?: string; turnId?: string; turnOrder?: number }) => {
      if (!this.matchesActiveFile(entry.filePath, filePath)) return false;
      if (typeof entry.seq !== 'number' || entry.seq <= sinceSequence) return false;
      if (resolvedTurnId && ownerOrder !== undefined && entry.turnOrder !== undefined) {
        return entry.turnOrder >= ownerOrder;
      }
      if (resolvedTurnId && entry.turnId) {
        return entry.turnId === resolvedTurnId;
      }
      return true;
    };

    let restorableCount = 0;
    for (const entry of this.undoStack) {
      if (entry && matchesEntry(entry)) {
        restorableCount += 1;
      }
    }
    const evictedLabels = this.evictedEntries
      .filter((e) => matchesEntry(e))
      .map((e) => `${e.label}（快照超出每文件 ${MAX_PDF_SNAPSHOTS_PER_FILE} 份上限已淘汰）`);
    return {
      count: restorableCount + evictedLabels.length,
      restorableCount,
      nonRestorableLabels: evictedLabels,
    };
  }

  async undoSinceSequence(
    sinceSequence: number,
    turnId?: string,
    filePath?: string,
  ): Promise<{
    ok: boolean;
    undoneCount: number;
    message: string;
    restoredItems?: string[];
    unrestoredItems?: string[];
  }> {
    const resolvedTurnId = turnId || this.turnCheckpointMap.get(sinceSequence);
    const ownerOrder = resolvedTurnId ? this.turnOrderMap.get(resolvedTurnId) : undefined;
    const indicesToUndo: number[] = [];
    for (let i = 0; i < this.undoStack.length; i += 1) {
      const e = this.undoStack[i];
      if (!e || !this.matchesActiveFile(e.filePath, filePath)) continue;
      if (typeof e.seq !== 'number' || e.seq <= sinceSequence) continue;
      if (resolvedTurnId && ownerOrder !== undefined && e.turnOrder !== undefined && e.turnOrder < ownerOrder) {
        continue;
      }
      indicesToUndo.push(i);
    }
    if (indicesToUndo.length === 0) {
      return { ok: true, undoneCount: 0, message: '没有需要回滚的 PDF 修改' };
    }
    const slice = indicesToUndo.map((i) => this.undoStack[i]!);
    const earliest = slice[0]!;
    const firstFile = (earliest.filePath || '').toLowerCase();
    const canLiveUndo =
      Boolean(firstFile) &&
      slice.every(
        (entry) =>
          Boolean(entry.annotIds && entry.annotIds.length > 0) &&
          (entry.filePath || '').toLowerCase() === firstFile,
      );

    const res = canLiveUndo
      ? await undoPdfAnnotationsApi({
          snapshotId: earliest.snapshotId,
          annotIds: slice.flatMap((entry) => entry.annotIds!),
          filePath: earliest.filePath,
        })
      : await restorePdfSnapshotApi(earliest.snapshotId, true, earliest.filePath);
    if (!res.ok) {
      return { ok: false, undoneCount: 0, message: res.error || '回滚 PDF 快照失败' };
    }
    const removeSet = new Set(indicesToUndo);
    this.undoStack = this.undoStack.filter((_, i) => !removeSet.has(i));
    this.saveUndoStack();
    const backupNote = res.backupSnapshotId
      ? `（撤销前版本已自动备份为 ${res.backupSnapshotId}，如需找回后续手工编辑可恢复该快照）`
      : '';
    const suffix =
      'live' in res && res.live
        ? '（已在 Acrobat 中实时撤销）'
        : res.reloaded
          ? '（Acrobat 已自动重载）'
          : '';
    return {
      ok: true,
      undoneCount: slice.length,
      message: `已原子回滚本轮 ${slice.length} 步 PDF 修改${suffix}${backupNote}`,
    };
  }

  async undoLastMutation(): Promise<{ ok: boolean; message: string }> {
    let idx = -1;
    for (let i = this.undoStack.length - 1; i >= 0; i -= 1) {
      if (this.matchesActiveFile(this.undoStack[i]?.filePath)) {
        idx = i;
        break;
      }
    }
    if (idx < 0) {
      return { ok: false, message: '当前 PDF 没有可撤销的修改快照' };
    }
    const top = this.undoStack[idx];
    if (!top) {
      return { ok: false, message: '当前 PDF 没有可撤销的修改快照' };
    }
    // Always back up the current PDF before restoring so any manual edits made after AI's write are preserved!
    const res =
      top.annotIds && top.annotIds.length > 0
        ? await undoPdfAnnotationsApi({
            snapshotId: top.snapshotId,
            annotIds: top.annotIds,
            filePath: top.filePath,
          })
        : await restorePdfSnapshotApi(top.snapshotId, true, top.filePath);
    if (!res.ok) {
      const errMsg = res.error || '恢复 PDF 快照失败';
      if (errMsg.includes('未找到快照') || errMsg.includes('已过期')) {
        this.undoStack.splice(idx, 1);
        this.saveUndoStack();
      }
      return { ok: false, message: errMsg };
    }
    this.undoStack.splice(idx, 1);
    this.saveUndoStack();
    const backupNote = res.backupSnapshotId
      ? `（撤销前版本已自动备份为 ${res.backupSnapshotId}，随时可找回后续手工编辑）`
      : '';
    const suffix =
      'live' in res && res.live
        ? '（已在 Acrobat 中实时撤销）'
        : res.reloaded
          ? '（Acrobat 已自动重载）'
          : '';
    return {
      ok: true,
      message: `已撤销：${top.label}${suffix}${backupNote}`,
    };
  }

  async undoToDepth(
    targetDepth: number,
  ): Promise<{ ok: boolean; undoneCount: number; message: string }> {
    const matchingIndices: number[] = [];
    for (let i = 0; i < this.undoStack.length; i += 1) {
      if (this.matchesActiveFile(this.undoStack[i]?.filePath)) {
        matchingIndices.push(i);
      }
    }
    const safeTarget = Math.max(0, Math.min(targetDepth, matchingIndices.length));
    const indicesToUndo = matchingIndices.slice(safeTarget);
    const count = indicesToUndo.length;
    if (count <= 0) {
      return { ok: true, undoneCount: 0, message: '没有需要回滚的 PDF 修改' };
    }
    const slice = indicesToUndo.map((i) => this.undoStack[i]!);
    const earliest = slice[0]!;
    const firstFile = (earliest.filePath || '').toLowerCase();
    const canLiveUndo =
      Boolean(firstFile) &&
      slice.every(
        (entry) =>
          Boolean(entry.annotIds && entry.annotIds.length > 0) &&
          (entry.filePath || '').toLowerCase() === firstFile,
      );

    // Restoring the earliest snapshot in this turn restores the exact pre-turn bytes in one reload,
    // while always auto-backing up the current state first so post-write manual edits are never lost.
    const res = canLiveUndo
      ? await undoPdfAnnotationsApi({
          snapshotId: earliest.snapshotId,
          annotIds: slice.flatMap((entry) => entry.annotIds!),
          filePath: earliest.filePath,
        })
      : await restorePdfSnapshotApi(earliest.snapshotId, true, earliest.filePath);
    if (!res.ok) {
      return { ok: false, undoneCount: 0, message: res.error || '回滚 PDF 快照失败' };
    }
    const removeSet = new Set(indicesToUndo);
    this.undoStack = this.undoStack.filter((_, i) => !removeSet.has(i));
    this.saveUndoStack();
    const backupNote = res.backupSnapshotId
      ? `（撤销前版本已自动备份为 ${res.backupSnapshotId}）`
      : '';
    const suffix =
      'live' in res && res.live
        ? '（已在 Acrobat 中实时撤销）'
        : res.reloaded
          ? '（Acrobat 已自动重载）'
          : '';
    return {
      ok: true,
      undoneCount: count,
      message: `已原子回滚本轮 ${count} 步 PDF 修改${suffix}${backupNote}`,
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
