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
