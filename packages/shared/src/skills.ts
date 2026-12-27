import type { PromptSkill } from './types.js';

export const BUILTIN_SKILLS: PromptSkill[] = [
  // Word skills
  {
    id: 'word-contract-redline',
    host: 'word',
    name: '合同红线审查',
    description: '逐条排查法律/商业风险，并用原生修订模式提出红线修改与批注',
    recommendedMode: 'review',
    prompt:
      '请先阅读整篇文档的大纲与关键条款，从风险控制、权责对等、违约与保密条款等角度进行全面审查。对于高风险条款：1）使用 word_add_comment 添加风险说明批注；2）使用 word_propose_edit（自动开启修订模式）给出精确的红线修改建议；最后输出带段落引用的审查摘要。',
  },
  {
    id: 'word-polish-redline',
    host: 'word',
    name: '修订模式精修润色',
    description: '保留原意与排版，用 Word 原生红线修订提升专业表达',
    recommendedMode: 'review',
    prompt:
      '请读取当前选区（如未选中则读取全文前部段落），在不改变核心事实与原有标题样式的前提下，提升逻辑清晰度与书面专业度。务必通过 word_propose_edit 以原生修订（Tracked Changes）形式提交修改：局部改词优先用 replace_text 仅提供需修改的最小精确词组（避免整句或整段重写），方便我逐条接受或拒绝。',
  },
  {
    id: 'word-exec-summary',
    host: 'word',
    name: '提炼执行摘要 + 推送工作区',
    description: '总结全文要点并存入共享工作区，方便一键生成 PPT',
    recommendedMode: 'auto',
    prompt:
      '请通读文档大纲和核心章节，提炼一份结构化的管理层执行摘要（核心结论、关键数据、风险与下一步行动），带可点击段落引用，并调用 workspace_push_artifact 存入跨应用共享工作区，便于后续在 PowerPoint 中直接生成汇报页。',
  },

  // Excel skills
  {
    id: 'excel-audit-errors',
    host: 'excel',
    name: '公式审计与错误排查',
    description: '扫描全工作簿 #REF!/#DIV/0!/#NAME? 与硬编码隐患并修复',
    recommendedMode: 'review',
    prompt:
      '请先获取工作簿总览，检索所有包含公式错误（#REF!、#DIV/0!、#VALUE!、#NAME?、#N/A）的单元格以及关键汇总行的公式逻辑。定位根因、引用具体单元格坐标，并提出安全的公式修复方案。',
  },
  {
    id: 'excel-financial-summary',
    host: 'excel',
    name: '自动汇总建模 + 图表',
    description: '使用动态公式构建汇总表、专业数字格式与原生图表',
    recommendedMode: 'review',
    prompt:
      '请先探查当前工作表结构与表头，使用动态 Excel 公式（严禁硬编码计算结果）补充汇总指标（如合计、同比/环比、占比），应用清晰的财务数字格式与表头样式，并基于汇总结果生成一个原生图表，最后将关键汇总表推送到共享工作区。',
  },
  {
    id: 'excel-clean-data',
    host: 'excel',
    name: '数据清洗与异常诊断',
    description: '识别缺失值、重复项与离群点，按需规范化整理',
    recommendedMode: 'ask',
    prompt:
      '请分析当前激活工作表的数据质量：检查缺失值、数据类型不一致、潜在重复行和明显异常值，用可点击单元格引用列出具体位置，并给出清洗建议。',
  },

  // PowerPoint skills
  {
    id: 'ppt-polish-slide',
    host: 'powerpoint',
    name: '当前页提炼与排版优化',
    description: '就地精简当前页文案为金字塔要点，保持母版风格不变',
    recommendedMode: 'review',
    prompt:
      '请读取当前选中的幻灯片（及其形状文本），采用麦肯锡金字塔原则提炼标题（Action Title）与要点（每条不超过20字、动词开头），使用就地编辑工具直接更新文本框，绝不破坏原有母版与配色。',
  },
  {
    id: 'ppt-build-from-workspace',
    host: 'powerpoint',
    name: '从共享工作区生成原生汇报页',
    description: '读取 Excel/Word 推送的数据，按当前母版配色生成原生图表与卡片页',
    recommendedMode: 'review',
    prompt:
      '请先查看 workspace_list_artifacts 中的最新跨应用内容，同时读取当前演示文稿的母版主题配色与字体，然后调用 ppt_generate_native_slides 生成 2~3 页结构清晰、包含原生图表或关键指标卡片的汇报幻灯片并无缝插入当前演示文稿。',
  },
  {
    id: 'ppt-speaker-notes',
    host: 'powerpoint',
    name: '生成全套演讲逐字稿',
    description: '梳理整份 PPT 故事线，为每一页撰写自然流畅的演讲备注',
    recommendedMode: 'review',
    prompt:
      '请先读取整份演示文稿的大纲与关键页面内容，梳理整体叙事逻辑，指出过渡生硬之处，并可按我的要求为各页生成自然口语化的演讲备注与时间分配建议。',
  },

  // PDF skills
  {
    id: 'pdf-review-annotate',
    host: 'pdf',
    name: '全文审阅 + 批注/替换建议',
    description: '通读 PDF 条款与重点段落，添加高亮、批注便签及红线替换建议',
    recommendedMode: 'review',
    prompt:
      '请先调用 pdf_get_outline 和 pdf_read_pages 阅读当前 PDF 的结构与核心内容，识别关键风险、错误表述或可优化处。使用 pdf_add_annotations 批量添加批注（重点用 highlight，解释用 note，明确修改建议用 replace 并提供准确的 searchText 和 replacementText）；最后输出带页码引用 [[pdf:page:N|第N页]] 的审查摘要。',
  },
  {
    id: 'pdf-edit-body',
    host: 'pdf',
    name: '精准直接修改 PDF 正文',
    description: '原位擦除并重绘指定文字（保留底图与表格线），自动回传预览图复核',
    recommendedMode: 'review',
    prompt:
      '请先用 pdf_search_text 或 pdf_read_pages（includeBlocks: true）精准核实目标文字、所在页码与上下文；再调用 pdf_edit_body_text 执行最小必要修改（保留原有字号、颜色与表格线）。修改完成后务必检查工具返回的局部视觉预览图，确认无重叠、乱码或截断后再向我汇报。',
  },
  {
    id: 'pdf-summarize-workspace',
    host: 'pdf',
    name: '提炼摘要 + 推送共享工作区',
    description: '总结 PDF 核心要点并存入跨应用工作区，方便在 Word/PPT 复用',
    recommendedMode: 'auto',
    prompt:
      '请先调用 pdf_get_outline 并分页阅读核心章节，提炼结构化执行摘要（核心结论、关键数据、风险与行动项），附带可点击页码引用 [[pdf:page:N|第N页]]，然后调用 workspace_push_artifact 存入跨应用共享工作区，便于在 Word / Excel / PowerPoint 中继续使用。',
  },
  {
    id: 'pdf-extract-tables',
    host: 'pdf',
    name: '提取 PDF 表格到工作区',
    description: '结构化识别 PDF 表格并推送到共享工作区，供 Excel/PPT 引用',
    recommendedMode: 'ask',
    prompt:
      '请调用 pdf_extract_tables 提取指定页（默认当前页或前几页）中的结构化表格，以清晰 Markdown 表格展示并说明页码来源；如需进一步在 Excel 分析或生成 PPT 图表，可调用 workspace_push_artifact 将表格推送至跨应用共享工作区。',
  },
  {
    id: 'pdf-quick-summary',
    host: 'pdf',
    name: '总结全文',
    description: '分段并发总结整份长 PDF 并汇总核心结论与页码引用',
    recommendedMode: 'auto',
    prompt:
      '请调用 pdf_summarize_doc 对当前 PDF 进行分段摘要与汇总（默认 standard 详略度），保留并输出可点击原文引用 [[pdf:page:N:原文精确短语|第N页]]；若发现扫描页无文本，请提示我调用 pdf_ocr_pages。',
  },
  {
    id: 'pdf-translate',
    host: 'pdf',
    name: '翻译 / 双语对照',
    description: '自动跳过旋转水印，将 PDF 指定页翻译并另存为译文版或双语对照版',
    recommendedMode: 'review',
    prompt:
      '请先用 pdf_get_outline 确认页数与语言，再调用 pdf_translate（默认 mode: "bilingual" 双语对照，targetLang: "zh-CN"；会自动跳过旋转斜向水印）生成新 PDF 文件，不要覆盖原文件；若我还要求加盖新水印，请在翻译完成后再对输出文件调用 pdf_stamp。完成后报告输出文件路径与页数。',
  },
  {
    id: 'pdf-contract-review',
    host: 'pdf',
    name: '合同审阅',
    description: '定位付款、违约责任、保密、争议解决等关键条款并批量批注',
    recommendedMode: 'review',
    prompt:
      '请先调用 pdf_get_outline 和 pdf_query_doc 重点检索付款、交付、违约金、保密、知识产权、解除与争议解决等条款，并用 pdf_read_pages 精读关键页。使用 pdf_add_annotations 批量添加高亮、风险说明便签和 redline 替换建议（replace），最后给出带 [[pdf:page:N:原文精确短语|标签]] 引用的风险清单。',
  },
  {
    id: 'pdf-paper-reading',
    host: 'pdf',
    name: '论文精读',
    description: '梳理研究问题、方法、实验结果、局限性与关键图表',
    recommendedMode: 'auto',
    prompt:
      '请调用 pdf_get_outline 与 pdf_summarize_doc 掌握全文结构，并用 pdf_query_doc / pdf_render_page 查看关键公式与实验图表。按「核心贡献 / 方法架构 / 实验设置与结论 / 局限性 / 可复用启发」输出精读笔记，每条要点附带 [[pdf:page:N:原文精确短语|标签]]。',
  },
  {
    id: 'pdf-ocr-scan',
    host: 'pdf',
    name: '扫描件识别',
    description: '调用本地 Windows OCR 识别扫描页并可选写入可搜索文字层',
    recommendedMode: 'review',
    prompt:
      '请先用 pdf_get_outline 检查哪些页面缺少文字层，再调用 pdf_ocr_pages 识别目标扫描页；如我希望后续能直接检索和批注，请设置 writeTextLayer: true（写入前会自动备份快照）。完成后汇报识别摘要与跳过/警告信息。',
  },
  {
    id: 'pdf-redact',
    host: 'pdf',
    name: '隐私脱敏',
    description: '先预览手机号/身份证/邮箱/银行卡等敏感信息，再另存真脱敏副本',
    recommendedMode: 'review',
    prompt:
      '请先调用 pdf_redact（dryRun: true）扫描当前 PDF 中的敏感信息（phone_cn / id_cn / email / bank_card 或我指定的关键词），展示脱敏前掩码清单供我确认；经我确认后再以 dryRun: false、inPlace: false 另存脱敏副本并提醒原文件与快照仍含敏感内容。',
  },
  {
    id: 'pdf-compare',
    host: 'pdf',
    name: '版本对比',
    description: '对比新旧两版 PDF 文本差异，并可选将差异写入批注',
    recommendedMode: 'review',
    prompt:
      '请向我确认旧版 PDF 文件路径后，调用 pdf_compare 对比当前文档与旧版差异；按修改/新增/删除整理清单并标注页码。若我同意写入批注，可设 annotate: true 将差异高亮和删除便签自动写入当前文档。',
  },
  {
    id: 'pdf-form-fill',
    host: 'pdf',
    name: '表单填写',
    description: '读取 PDF 可填表单字段并按提供信息批量填写',
    recommendedMode: 'review',
    prompt:
      '请先调用 pdf_form_read 读取当前 PDF 的全部可填表单字段（名称、类型、当前值、可选项与是否只读），向我展示需要填写的字段；确认数值后再调用 pdf_form_fill 批量填写并核查写入结果。',
  },

  // Common skill
  {
    id: 'common-workspace-sync',
    host: 'common',
    name: '查看跨应用工作区素材',
    description: '列出 Word / Excel / PowerPoint 之间已共享的表格、摘要与大纲',
    recommendedMode: 'ask',
    prompt: '请调用 workspace_list_artifacts 查看当前跨应用共享工作区中的所有素材，并简要说明每份素材的内容与可用场景。',
  },
];
