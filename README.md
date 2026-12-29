# Gemini Office Plugins (`Word / Excel / PowerPoint / PDF`)

一套对标 **Claude for Microsoft 365** 体验、基于 **Office.js + 本地同源 HTTPS Hub** 架构的自托管 AI 办公代理插件，同时覆盖 **Microsoft Word、Excel、PowerPoint** 桌面版与 **Adobe Acrobat PDF** 桌面完整版。

原生支持 **Google Gemini API (`@google/genai`)**，同时全面兼容 **OpenAI 兼容接口（OpenRouter / DeepSeek / OneAPI / NewAPI / Ollama 等）** 与 **Anthropic 兼容接口**。

---

## 核心能力亮点

- **Word 代理（对标 Claude for Word）**：
  - 全文档大纲、段落分页、表格、批注与修订读取（`word_read_comments_and_revisions` 支持 `offset` / `limit` 分页及 `paragraphIndex` 定向查询，并经 OOXML 还原 `Deleted` 修订空文本）
  - **原生修订模式（Tracked Changes 红线修改与 OOXML 语义级解析）**：默认自动开启 Word 修订，内置细粒度词级 Diff 引擎（`textDiff`）将局部改写自动拆分为最小原子增删/替换 hunk 精准落地（避免整段红线覆盖），用户可逐条接受/拒绝；新增轻量级 Word OOXML 修订解析器（`wordOoxml`），`word_get_outline` / `word_read_paragraphs` / `word_read_selection` / `word_search_text` / `word_read_tables` 及上下文/选区引用均自动分离 `<w:del>` / `<w:moveFrom>` / `<w:delText>` / 删除段尾标记与 `<w:ins>` / `<w:moveTo>`（兼容嵌套修订、任意合法 OOXML 命名空间前缀别名与表格单元格尾随空 `<w:p/>`，**无论文档是否包含待审修订**均对 OMML 分式/上下标/根式/嵌套公式与复合底数执行结构化线性化并保留原始 XML 与不可线性化占位提示，完整阻止单字替换、公式内插入、折叠区间与表格多段替换覆盖原生公式；含图片段落自动回退 `WordApi 1.7` / `1.4`）：`text` / `values` 始终返回当前生效正文（不再拼接已删与新增文字），整段删除标注 `revisionStatus: "deleted"` 与 `deletedText`（大纲自动剔除），局部修订提供 `annotatedText`（`[-已删-]{+新增+}`），检索仅命中已删文字时单独归入 `deletedMatches`，`replace_text` 亦兼容 ≤220 字跨内联删除片段并针对生效正文计算 Diff，批注与引用搜索自动转义 Word 查找控制符 `^`
  - 原生审阅批注（Comments）、原生表格插入与编辑（`word_edit_table`：支持带修订改写单元格及增删行列）、**原生表格原位排版（`word_format_table` + 增强版 `word_read_tables`）**：支持直接调整现有 Word 表格的列宽（pt/百分比/局部列，严格校验非法列宽不静默过滤移位）、单元格边距与列间距、智能单行自适应（`autoFit: "fit_single_line"`，调用 Word 原生排版引擎结合含公式的实际宽度分配列宽、收紧左右边距并铺满版心）、内容/窗口自适应、对齐方式、行高（纵合并表受限时显式返回提醒）、清除单元格段落缩进与可选字号；COM 脚本采用 UTF-8 BOM 临时 `.ps1` + JSON 文件传参突破 Windows 32KB 命令行限制，跳过嵌套内表（`NestingLevel`）并精确计算合并列宽；全程仅改布局属性，**100% 保留 Word 原生数学公式（OMML）与合并单元格**，支持一键撤销；格式化 HTML 章节起草、修订批量审批（`word_resolve_tracked_changes`，门槛下调至 `WordApi 1.6+`，严格校验 `action` 为 `accept` / `reject`，未指定 `paragraphIndex` 或 `containsText` 时须显式传入 `scope: "all"` 并在审批预览与实际执行中共用同一修订匹配逻辑与目标锁校验，防止审批期间修订变动导致误审批，同时还原空删除文本）
  - **长文档上下文轻量刷新**：`WordHostAdapter.getContextSnapshot()` 仅按需加载段落样式与最多 25 条标题正文，内置 15s 标题缓存（写入及检测到手动标题变动时自动失效刷新），显著降低长文档对话切换与轮次刷新开销
  - **图片与流程图插入（`word_insert_image` / `word_insert_diagram`）**：支持复用本轮已生成/上传图或按需 AI 绘图插入（含段落锚点与居中图注）；内置 Mermaid 13 与安全清洗 SVG 渲染管线，自动转为高清 PNG 插入文档
  - **视觉对象选中与原生图片无损裁剪 (`word_crop_image`)**：支持选中嵌入式/浮动图片、图表与形状并自动提取图像作为多模态附件；Windows 桌面版通过 Word COM `PictureFormat.Crop` 原生无损裁剪（保留画质、布局与「取消裁剪」能力），支持自动去除四周透明/纯白/纯色空白边框（可调 `paddingPt` 与 `tolerance`）及手动指定四边比例
  - **可点击段落引用**：回复中的 `段落芯片` 点击直达并选中原文
- **Excel 代理（对标 Claude for Excel）**：
  - 多工作表目录懒加载，支持超大表格按需读取
  - **全簿检索与表格结构操作**：新增 `excel_find_cells`（跨表检索数值与公式，支持行内配额断点续检 `nextRowOffset`/`nextColOffset` 并显式区分截断分页与全量无结果）、`excel_modify_rows_cols`（批量插删与隐藏/显示行列，大表删行列支持分块审计；隐藏类操作在单次批量 `sync()` 中逐行/逐列采集原始隐藏状态，兼容桌面 Excel 混合隐藏区返回值并分段精确还原）与 `excel_sort_filter`（多字段排序、可选中文拼音/笔画排序、自动筛选、Top-N 与清除筛选，严格校验表名冲突与工作表目标锁）；跨表读取严格校对真实表名并完整返回 `numberFormats` 矩阵
  - **公式优先 + 写入后自动错误审计 + 严格边界校验与防覆盖回滚**：自动校验特殊字符表名（含空格、`!` 与含 `|` 表名引用精准拆分）、范围冲突、起点单元格非法尾部字符、参差二维数组与合法坐标边界（`1..1048576` 行、`A..XFD` 列）；写入动态公式并重算扫描 `#REF!` / `#DIV/0!` / `#VALUE!` / `#NAME?` / `#N/A` / `#SPILL!` 错误触发自修复闭环（严格区分纯文本错误字样与真实公式错误，依赖接口异常显式报错而非误判零依赖；写后审计失败与已提交写入解耦，返回 `mutationCommitted: true` / `verificationStatus: "pending_verification"` 避免假失败）；`excel_write_range` 先应用 `numberFormat` 再写入单元格，自动保留文本格式（`@`）、前导零编号（如 `00123`）与超过 15 位长整数的原样字符串；写入快照绑定稳定工作表 `id`（重命名工作表及含 `!` 表名后仍精准回滚，表被删则拒绝误写）并按实际改动字段同步记录原 `numberFormat`、列宽与写入后值（撤销前核验值与数字格式均未被人工手改），对格式化/条件格式/图表/透视表/排序筛选显式记录不可自动恢复条目，撤销采用 `peek-before-pop` 与单调递增序号边界（超过 20 步上限时仍准确界定单轮回滚范围）
  - 公式前后继依赖追踪、财务数字格式、条件格式（色阶/数据条/阈值，严格校验有限数值阈值）、原生图表与数据透视表创建
  - **视觉对象选中与原生图片无损裁剪 (`excel_crop_image`)**：支持选中工作表图片、图表（含独立图表工作表 `ChartSheet`）与形状并自动提取图像作为多模态附件（OOXML 提图兼容 `openpyxl` / LibreOffice 等无前缀默认命名空间 Drawing XML 及 `mc:AlternateContent`，指定不存在的工作表时显式报错拒绝回退他表）；Windows 桌面版通过 Excel COM `PictureFormat.Crop` 原生无损裁剪（禁止跨工作簿/跨工作表静默回退），支持自动去白边与手动比例裁剪并保留层级与「取消裁剪」能力
  - **单元格点击跳转 + 一键回滚 AI 写入快照**
- **PowerPoint 代理（对标 Claude for PowerPoint）**：
  - 整套演示文稿大纲与形状坐标精确读取、就地改写文本框（严格校验非空 `text`，撤销前核验文本、字体格式与替换形状均未被后续人工手改以防覆盖）、移动/缩放/调整叠放层级（`ppt_move_resize_shape`，含 Windows COM ZOrder 回退）与添加原生形状/表格（`ppt_add_shape` 撤销支持按新增形状 ID 调用 `shape.delete()` 原生清理，宿主不支持时显式降级提示）
  - **视觉回检与演讲者备注（Windows COM）**：新增 `ppt_render_slide` 将指定幻灯片导出为图像回传模型进行排版自检；新增 `ppt_read_notes` / `ppt_set_notes` 读写演讲者备注（覆盖或追加，无默认备注占位符时自动创建并稳定复用命名文本框，自动记录按 `slideId` 与 `docId` 校验的回滚快照）
  - **AI 绘图、图片与流程图插入（支持 Nano Banana 3）**：完整接收 Gemini 原生图片模型流式返回的 `inlineData` 图片并提供 `POST /api/images/generate`；新增 `ppt_insert_image` 工具（自动复用本轮已生成图、保持原图比例、WebP 自动转 PNG、防覆盖占位符并智能选位，支持 `insertAsNewSlide: true` 新建 `layout: 'image'` 图片页）与 `ppt_insert_diagram`（Mermaid 13 / 安全清洗 SVG 转 PNG 插入当前页或新建页）；消息区支持透明网格底预览、一键「插入到当前页」与下载
  - **原生图片无损裁剪 (`ppt_crop_image`)与视觉提取**：Windows 桌面版默认通过 COM `PictureFormat.Crop` 原生无损裁剪现有图片（保留原图画质、动画、层级与「取消裁剪」能力；非 Windows 环境自动兜底像素裁切原位替换），支持自动去白边（`paddingPt` / `tolerance`）与手动四边比例裁剪；旧版 PowerPoint 自动通过 `POST /api/ppt/extract-shape-image` 从 OOXML `.pptx` 包提取 `<a:blip>` 媒体并按裁剪框还原（`shapeId` 失效时绝不静默回退按名称取图，未传 `shapeId` 且同页重名时报错防误取）
  - **批量字体样式调整 (`ppt_apply_font`)**：支持对指定页或整套演示文稿批量修改字体名称、字号、加粗、斜体与颜色，覆盖文本框、几何形状、组合形状（`PowerPointApi 1.8+`）与表格单元格（`PowerPointApi 1.9+`），自动跳过无文本形状并按实际修改项记录精确撤销快照
  - **母版主题解析 + 原生幻灯片/图表合成引擎与目标锁/混合回滚保护**：通过 `getFileAsync` 解析当前 PPT 的 `theme1.xml` 配色方案、字体与页面比例，内置基于 WCAG 相对亮度与对比度的深色/反转主题自适配调色板（确保深色母版下的表格、卡片与正文均清晰可读），使用 `PptxGenJS` 生成 100% 原生可编辑的柱状/折线/饼图、KPI 卡片、表格（兼容数字单元格与不齐行自动补齐）、图片页（保持原图比例）与演讲备注，经 `insertSlidesFromBase64` 无缝插入当前演示文稿；所有写操作在审批前捕获目标幻灯片/形状锁（`captureTargetLock` / `verifyTargetLock`，冻结缺省 `slideIndex` 并校验 `docId`），审批期间切换、重排或删除目标页立即拦截写入；删除幻灯片/形状（`ppt_delete_slide` / `ppt_delete_shape`）及不可自动恢复操作在审批预览中显式提示并写入不可恢复记录，整轮回滚会尽力还原其余可恢复步骤并返回已还原/未还原清单
- **Adobe Acrobat PDF 代理（四阶段全能力落地）**：
  - **独立贴靠侧边栏伴侣与按文档自动会话隔离（`native/windows-pdf-sidebar/` + `pdfSessionManager`）**：零额外运行时依赖（Windows 内置 `.NET Framework` + WPF 编译，复用本机 Microsoft Edge / Chrome `--app` 独立窗口承载界面，按专用窗口标识精确匹配不误劫持普通浏览器窗口），提供居中停靠 Acrobat 右侧工具栏的 **32×32 DIP 紧凑图标把手**（星芒 / 收起面板矢量图标）与全局快捷键 **`Ctrl+Alt+G`** 展开/收起，支持无 Acrobat 时的独立/Pin 模式持久停靠；支持 `SendInput Ctrl+Shift+R` 强制刷新（搭配本地 Hub HTML `no-store, no-cache, must-revalidate` 响应头即时加载更新）；自动监听 Acrobat 打开、关闭与标签页切换并经 `POST /api/pdf/context-hint` 向 PDF 客户端推送 `pdf_context_changed` SSE，前端 `PdfDocumentSessionManager` 按当前文档完整路径（`openFilePaths` 路径级裁剪）隔离聊天记录、轮次检查点、待引用/评论托盘、附件与草稿（打开新 PDF 自动开启新会话，切回原 PDF 自动恢复，收起重开侧边栏与内部重载保持当前会话，关闭全部 PDF 后重开同一文档则开启新对话，发送前强制校验活动文档防止切签竞态，流式生成中延迟切换避免中断）；展开时先同步显示侧边栏再在其后方将 `AcrobatSDIWindow` 取消最大化/变窄实现 **DWM 零缝并排停靠**（消除桌面闪露），支持拖拽助手（或 Acrobat 分界边）通过 `SWP_ASYNCWINDOWPOS` 实时双向联动调宽并持久化宽度偏好；`FindActiveAcrobatWindow` 优先绑定当前已跟踪的 `_acroHwnd` 降低多窗误选；侧栏已连接但折叠隐藏时，点击气泡「提问 / 引用」仍经 `focus_taskpane` SSE 展开并聚焦，「评论」以 `expandOnly: true` 仅在折叠时展开；内置 **`AcrobatZoomHelper`** 在展开停靠、拖拽调宽与切换 PDF 标签页时自动执行 `FitWidth` 适应宽度并预锁定当前缩放比（带单调代次防乱序，同宽同文档快路径 0ms 跳过重排，拖拽期间实时 `AVZoomFitWidth`、松手后立即执行非节流预锁定，拖拽最大化窗后自动清除旧缩放记忆）；收起/关闭助手时在常态下跳过同步 COM 锁定（0ms 等待），先将 PDF 窗口同步铺回工作区（`curWork`）或停靠前矩形（停靠前为最大化状态时补调 `SW_MAXIMIZE`），再临时禁用侧栏 DWM 过渡动画（`DWMWA_TRANSITIONS_FORCEDISABLED`）并静默隐藏侧边栏（重启接管已左贴满高、右侧预留宽与侧栏相近的窗口时亦自动按最大化状态识别以便收起时完整恢复；支持跨屏、最小化联动与非置顶配对 Z-order）；构建脚本先编译至临时 exe 再停止旧进程并原子替换，避免与守护进程重启抢锁；复用全部聊天、模型切换、托盘、历史、共享工作区与 Diff 预览 UI（`?host=pdf` 直连入口，PDF 引用芯片与徽章统一采用柔和紫 `violet` 配色）
  - **划词悬浮气泡与无损共存避让**：扩展 `GeminiOfficeBubble.exe` 识别 Acrobat 文档画布（仅在侧边栏已展开且点击位于 `AVPageView` 画布内时触发，并串行化捕获队列防止手势竞态）；优先通过只读 Acrobat `AVPageView` 视口坐标变换（`DeviceToPage` / `PageToDevice`）换算至 FitZ 页面坐标，并调用由本地 Hub 管理的常驻 `--daemon` PyMuPDF Worker（`POST /api/pdf/extract-selection`，空闲 45s 自动退出、单次 4s 超时）执行 **进程外字符级选区提取**：支持 **拖拽划选、`Shift+Click` 扩展选区、双击按中英文词选中、三击按行选中**，内置多栏阅读顺序聚类与 **空白页边距 / 栏间槽拖拽误触发过滤**；全程绝不调用 `CreateTextSelect` 破坏 Acrobat 蓝色高亮，也不再向 Acrobat 发送 `Ctrl+C`（完整保留 Acrobat 内置黑色悬浮快捷工具栏；无 COM 阅读器回退只读 UIA）；定位采用 **`pdf-coexist` 共存避让模式**，依据精确选区屏幕矩形估算 Acrobat 黑色工具栏位置（上方/下方/侧边自适应停靠），双方互不遮挡；构建脚本同步改为先编译至 `GeminiOfficeBubble.tmp.exe` 再停止旧进程原子替换；支持 **引用 / 评论 / 提问**
  - **阶段一（读取与页面跳转）**：通过 `AcroExch.App` COM + `CallByName` 探测当前活动 PDF 文档路径、总页数与当前页（自动按数字顺序 `c1, c2, ...` 回退 MRU 注册表与命令行；`GetActiveDoc()` 为空时通过 `Resolve-ActiveOrVisibleAvDoc` 按可见窗口标题匹配；PowerShell 调用改为临时 JSON + UTF-8 BOM `.ps1` 文件执行以防超长参数与中文编码异常；每次 COM 探测前强制校验可见窗口 `MainWindowHandle` 并在 `finally` 中显式执行 `FinalReleaseComObject`，杜绝无头僵尸 `Acrobat.exe` 锁死 PDF 打开；`navigateAcrobatPage` 在目标 PDF 未打开时显式报错拒绝误跳其他标签页）；搭配内置 **PyMuPDF Worker**（`packages/server/scripts/pdf_worker.py`）实现 `pdf_get_outline`（目录、标题推断与加密标志 `isEncrypted`）、`pdf_read_pages`（分页读取与文本块坐标 `bbox`）与 `pdf_search_text`（跨行/全半角归一化检索，基于 `rawdict` 单字符 bbox 中心点过滤避免相邻行下延字形污染）；回复中的 **`[[pdf:page:N|第N页]]`** 芯片点击直达对应页码（自动剥离模型偶发包裹在引用令牌外层的反引号）
  - **阶段二（实时批注 / 高亮 / 替换建议 + 实时无感撤销与原子回滚）**：`pdf_read_annotations` 自动提取高亮/删除线下方原文、为同名批注返回唯一 `xref:<page>:<xref>` ID 并对越界页码与分页截断给出明确提示；`pdf_add_annotations` 批量写入高亮、下划线、波浪线、删除线、便签、自由文本与 **替换建议（`replace`：红色删除线 + 配对插入符 Caret 批注）**，严格校验 1-based 页码、`occurrence` 序号与页内矩形坐标（拒绝页码 0、越界序号或页外矩形，不再静默钳制），采用字形级 Quad 精准匹配重复中文词并统一兼容 90°/180°/270° 旋转页，写入真实 `/NM` 唯一标识并默认使用当前系统登录用户名；写入前先通过 PyMuPDF `planOnly` 生成精确 `Rect` / `QuadPoints` 规格（未命中不产生孤儿快照），优先激活目标标签页并经 `AFormAut.App`（`ExecuteThisJavascript`）释放 `$aform` 引用后调用 `pd.Save(1, ...)`（失败自动销毁未保存内存批注并回退 `pd.Save(0, ...)` 与 PyMuPDF 原子落盘兜底）**在已打开的 Acrobat 中原地实时添加且不关闭/重开文档**（文档未打开时直写磁盘，实时通道不可用时自动经 `withAcrobatFileMutex` / `withAcrobatReloadUnlocked` 配合 `PDDoc.GetFlags()` 脏检查、增量保存回退、带重试的 rename 往返可写探针与原子替换重试安全保存/关闭/重开并恢复原页码与缩放比例 `savedZoomType` / `savedZoom`；若脏文档保存失败严禁强制关闭，立即中止并保留原文档）；`pdf_delete_annotations` 拒绝空白或非法 `annotIds`（清空整页须显式传 `scope: "page"` / `deleteAllOnPage: true`）、拒绝存在歧义的同名模糊 ID（0 删除不产生孤儿快照），并按精确 `xref` 级联删除 `replace` 配对 Caret；所有磁盘写入与快照恢复均在 Acrobat 锁内校验 `expectedDocVersion` 并在落盘用户未保存编辑**之后**创建二进制快照至 `~/.gemini-office/pdf-backups/`（恢复时强制校验 `expectedFilePath` 防跨文件误恢复，若撤销/回滚前检测到文档已被人工手改则先自动备份当前版本再恢复，恢复前备份失败则中止，写入失败/0 删除自动清理未用快照 `deletePdfBackupSnapshot`），单步撤销与整轮回滚（均为同文件实时批注时）通过 `POST /api/pdf/annotations/undo` 在 Acrobat 内实时移除并保存（`undoBusy` 防止重复点击并发触发），否则自动回退快照恢复并走 `immediateReopen: true` 跳过延迟重载
  - **阶段三（直接修改 PDF 正文 + 视觉自检 + 表格/插图/页面管理）**：`pdf_edit_body_text` 原位擦除并重绘指定文字（`replace` / `delete` / `insert`），按 `operation` 严格校验非空 `newText`、合法 1-based 页码、`occurrence` 序号、页内矩形与同位置重复替换冲突（禁止缺失替换文本误删原文或双替换叠加），兼容旋转页与同 span 右边界检测并收紧可见性回读校验，严格保留底图与表格矢量线（`PDF_REDACT_IMAGE_NONE` + `PDF_REDACT_LINE_ART_NONE`），自动采集原字号/颜色/粗斜体/基线与采样背景色并匹配本机中英文字体（`msyh.ttc` / `simsun.ttc` / `simhei.ttf` / `arial.ttf` / `times.ttf`），单行原基线对齐、多行 `insert_htmlbox` 自动换行缩放，**修改后自动返回局部高清预览 PNG 供模型与用户立即复核**；另提供 `pdf_render_page`（整页/局部裁剪渲染）、`pdf_extract_tables`（增强版学术三线表几何检测 `_extract_booktabs_tables`，兼容复合路径与细实心矩形框线、多层表头精准分列并与 `find_tables()` 协同去重，对矢量转曲表格与扫描图像页输出结构化 `visualHints` 引导视觉识表，可推送至共享工作区）、`pdf_insert_image` 与 `pdf_manage_pages`（旋转/删页（正确重映射书签层级）/提取（保留原书签目录与加密）/另存副本（保留加密）/插入空白页/重排（同步重映射书签）/合并/拆分（保留加密）/旋转感知裁边/页码标签，前置拦截越界页码、0° 旋转、0 空白页与无效裁边/合并区间）
  - **阶段四（长文档索引、Windows OCR、原文级跳转、密码解锁、高级办公流与快照抽屉）**：
    - **长文档检索与总结**：`pdf_query_doc`（按分栏阅读顺序分块构建 BM25 索引，联动 OCR 缓存状态自动刷新，缓存于 `~/.gemini-office/pdf-index` 并自动清理同文件旧索引/旧摘要）与 `pdf_summarize_doc`（并发分段总结并汇总保留 `[[pdf:page:N]]` 引用）
    - **内置 Windows OCR（无需安装 Tesseract）**：`pdf_ocr_pages` 直接调用本机 `Windows.Media.Ocr` 识别扫描页（单次最多 20 页），可选 `writeTextLayer: true` 写入不可见可搜索文字层（自动跳过旋转页并给出提示，未写入或失败时自动清理未用快照）
    - **原文级引用跳转与划词锚点**：回复中 `[[pdf:page:N:原文精确短语|标签]]` 经 `locate_quote` + Acrobat JS `scroll` 精准跳页滚动到位并高亮首行；服务端自动将最近 15s 划词坐标作为 `pdfAnchor` 传递给模型，`anchorRect` 可精确命中同页重复文字；`MarkdownWithCitations` 自动解包反引号包裹的引用标记
    - **加密 PDF 与无 Acrobat 固定文件模式**：打开带密码 PDF（含固定与非固定模式）时顶栏提示并弹窗解锁（`PdfPasswordModal`，密码仅缓存在本机进程内存，写入、`save_copy`、`extract_pages`、`split`、`translate_apply` 与另存脱敏副本均保留加密并自动缓存输出文件密码）；未打开 Acrobat 或点击顶栏 **固定本地 PDF（Pin）** 图标即可选择并固定本地 PDF 直接读写
    - **表单 / 真脱敏 / 版本对比 / 翻译 / 加盖内容 / 结构 / 导出 / 审阅 / 修改前预览**：新增 `pdf_form_read`（导出复选/单选 `onState`） / `pdf_form_fill`（支持同组单选互斥与选项校验）、`pdf_redact`（预置 `phone_cn` / `id_cn` / `email` / `bank_card`，支持字形级重复中文词精确定位与加密另存副本自动带密复核，收紧 `id_cn` / `bank_card` 词界避免 `X` 尾身份证误报、按优先级跨目标去重计数并对越界目标显式报错，默认 `dryRun: true` 并另存脱敏副本）、`pdf_compare`（可选 `annotate: true` 自动写入差异高亮与删除便签并透传 `expectedDocVersion` 版本锁）、`pdf_translate`（`overlay` / `bilingual` 另存新文件并保留源文档加密；默认窗口自动适配 1–4 页短文档、显式越界页码严格报错；自动跳过斜向水印与竖排边栏文字、同列合并被 ORCID 等内联图标或原位改字切碎的单行块、按 `lineRects` 逐行擦除并收紧右边界防跨栏；双语模式在缺失译文页时保持页码严格对齐、完整保留原文页并生成待翻译占位提示；严格按块 ID 校验翻译结果，批次全失败或空翻译时显式报错中止而不写出伪翻译 PDF，明确区分 `translatedCount` / `appliedCount` 并返回失败块/页与重试建议；如需保留斜向水印建议先翻译后加盖）、`pdf_stamp`（页眉/页脚/页码/水印/Bates 编号，中文自动匹配微软雅黑等本机系统字体，显式拒绝空页集以防误盖全文）、`pdf_structure`（书签目录/超链接/元数据，严格校验 `startPage`/`endPage` 越界）、`pdf_export`（提取图片 / Markdown / Word 均支持 `pages` 过滤与加密打开 / 压缩）、`pdf_review_annotations`（`summary` 支持按 `page` 过滤，回复与状态变更按精确 `xref` / 页码定位避免同名便签错页）与 `pdf_preview_body_edit`（无写入返回修改前/后对比 PNG）
    - **目标固定锁、双模读写审批、按文件隔离撤销栈、快照抽屉与延迟重载**：统一目标解析优先级（显式路径 > 固定文件 > 活动 Acrobat 文档）并记录 `docVersion`，审批通过前与服务端落盘锁内双重校验目标文件与版本未漂移防止写错 PDF；`classifyToolCall` 精细区分双模只读操作（如 `pdf_redact` `dryRun`、`pdf_compare` 非批注、`pdf_review_annotations` `summary`、`pdf_structure` `read_links`、`pdf_ocr_pages` 非写入文字层，且不影响 `workspace_list_artifacts` 等跨宿主只读工具），审查模式自动放行只读调用，`ToolDiffPreview` 补全全部高级 PDF 工具审批预览并展示目标文件名与页码；前端撤销栈与 `turnCheckpoints` 按当前活动文件严格隔离并持久化至 `localStorage`（上限 40 条，撤销采用 peek-before-pop 与单调序号边界，失败不误弹栈）；顶栏提供 `PdfSnapshotsDrawer`（支持遮罩点击 / `Esc` 关闭、恢复前自动备份并显示绿色确认提示、打开前先刷新当前文件避免竞态、打开期间每 2s 轮询活动文档并在切换/关闭 PDF 时自动关闭弹出轻提示；快照保留策略为单文件最多 30 份且磁盘与前端声明一致、支持最旧快照恢复保护、全局上限 2GB / 30 天）；连续写入通过 `pdfReopenLingerMs`（默认 `900`ms，设为 `0` 关闭延迟）合并 Acrobat 重载次数；内置 **12 个 PDF 专用快捷技能**（含原有 4 项及总结全文 / 翻译对照 / 合同审阅 / 论文精读 / 扫描件识别 / 隐私脱敏 / 版本对比 / 表单填写，弹层含通用工作区技能共 13 项）
- **原生 Windows 悬浮气泡伴侣（引用 / 评论 / 提问）**：
  - 在 **Word / Excel / PowerPoint / Adobe Acrobat** 中选中文本、单元格、图片、图表或形状后自动弹出轻量悬浮条（`native/windows-bubble/`，基于 Windows 内置 `.NET Framework` + WPF 编译，零额外运行时依赖）
  - **视觉对象双击 / 右键触发与智能避让**：针对图片、图表与图形支持左键双击或右键弹出悬浮条（右键仅对视觉对象触发，避免干扰普通文本原生菜单），COM 坐标解析移至后台 STA 线程异步执行（避免在 `WH_MOUSE_LL` 钩子线程同步 RPC 阻塞鼠标），基于 Office.js `boundsPt` 与 COM 坐标解析图形屏幕包围盒（含 Excel DPI/缩放修正与 PowerPoint 组合形状回退），严格约束在 Office 文档可视区内停靠（自动排除功能区 Ribbon、标尺、侧边栏与状态栏，对超高/裁切图形优先就近停靠）并避让原生右键菜单与迷你工具栏（Mini Toolbar）；右键视觉对象点击「提问 / 评论」自动关闭 Office 原生右键菜单，气泡完整透传 `clientId` 与 `docId`（含 Acrobat 完整路径）防多窗口错路由
  - **引用（多处累积）**：将多处选区连同位置锚点（Word 段落 / 内联与浮动图形索引 / Excel 单元格与视觉对象 / PPT 页码与形状）暂存到侧边栏待引用托盘，支持点击直达原文（对 Word 内联/形状图形与 Excel 视觉对象自动隐藏不适用的文本定位按钮）、单独移除或清空，随对话一次性发送（单条直接展示，多条默认折叠）；点击「引用」后统一通过 `/api/bubble/focus-taskpane` 精准聚焦输入框（右键自动关闭 Office 原生菜单），Windows 端改为通过 UIA 定位可聚焦的输入框 `Edit` 元素（`AutomationId="gemini-office-composer"`，辅以名称/位置兜底）并在必要时回退至 Win32 `AttachThreadInput + SetFocus`，同时借由 `GetGUIThreadInfo` 在焦点已位于窗格内时跳过重复抢焦，避免图片保持选中时焦点回跳文档导致无法输入
  - **评论（批注式汇总）**：悬浮框内录入评论或修改意见（`Enter` 添加、`Shift+Enter` 换行），暂存至侧边栏待发送评论托盘；支持展开编辑、点击定位、逐条删除或清空，可搭配补充总指令汇总提交 AI 逐条处理
  - **提问（快捷追问）**：打开内联提问框（与评论框统一简洁提示头，去除冗余选区预览条），内置 **解释 / 润色 / 总结 / 翻译** 一键指令芯片，携带当前选区（含自动提取的视觉对象图片附件）直接发起对话
  - 侧边栏与本地 Hub 通过实时选区桥接（`/api/selection`、`/api/bubble/events` SSE + `selection_probe` + `/api/bubble/focus-taskpane`）协同，选区快照携带 `docId`，服务端按 `clientId` 定向投递气泡事件（不盲目广播至其他文档窗口），前端按事件 ID 去重并校验目标窗口（跨文档事件仅留作草稿不自动发送）；任务窗格 `focus` 不再被动调用 Office.js/COM 避免宿主回抢焦点；未发送的引用与评论草稿按宿主保存于 `sessionStorage`
- **跨应用共享工作区（Cross-App Shared Workspace）**：
  - 在 Excel 或 PDF 中分析汇总、提取表格后推送到共享工作区，切到 PowerPoint、Word、Excel 或 PDF 中直接 `@引用` 自动生成原生图表汇报页或配套报告；工作区抽屉支持 Markdown/KaTeX 公式预览与 `Esc` 关闭，底层存储采用原子写入
- **可插拔联网检索与网页抓取（`web_search` / `web_fetch`）**：
  - 支持 `auto / gemini / tavily / exa / duckduckgo`（免 Key 兜底）多种检索引擎，可在「设置 → 网络」切换并配置对应 API Key
  - 新增 `web_fetch` 将公开 `http/https` 网页正文转为精简 Markdown/文本，内置 128 位 IPv6 映射/NAT64/6to4 与固定解析 IP 请求防 DNS Rebinding 拦截（防 SSRF）
- **本机 Python 执行（`python_exec`）**：
  - 默认关闭，可在「设置 → 扩展能力」手动开启并指定 Python 解释器路径（白名单校验 `python`/`python3`/`py`，禁用 `GET /api/tools/python/status` 传入任意可执行路径）；自动探测运行环境及常用包（`numpy` / `pandas` / `matplotlib` / `openpyxl` / `scipy` / `PIL`）
  - 在独立临时工作目录中通过精简环境变量（剥离父进程 API Key 等敏感变量）执行本机 Python 进程（支持传入输入文件、Windows 超时 `taskkill /T /F` 整树清理、输出采集 `lstatSync` 拒绝符号链接与容错目录清理），生成的 `.png/.jpg` 图表自动回传展示并可直接插入文档；**不提供操作系统级沙盒隔离**，确认模式下不参与「本轮全部批准」批量放行，建议仅在信任脚本内容时启用
- **外部 MCP 客户端（stdio / HTTP）**：
  - 支持在「设置 → 扩展能力」添加、编辑、启停多台外部 MCP 服务（支持 `stdio`（最小白名单环境变量隔离）与 `http` 传输、自定义超时、环境变量与请求头密钥脱敏存储及显式清空）
  - 支持保存前/后测试连接与工具发现，自动注入 `mcp__<server>__<tool>`（冲突名称自动消歧，确认模式下不参与「本轮全部批准」批量放行）并在配置变更或传输异常后自动重置会话；多台服务工具发现并行执行，单台发现超时封顶 8s（不受工具调用 `timeoutSeconds` 放大影响）并贯穿 `initialize` 与 `tools/list` 剩余时间预算，健康结果按配置指纹缓存 5 分钟、失败结果冷却 30 秒并合并并发请求；设置面板支持 `?refresh=1` 强制刷新，对话请求侧附加 10s 超时与中止信号，避免异常 MCP 拖慢首响应
- **分宿主结构化品牌与文档规范 & 自定义技能**：
  - 品牌与文档规范升级为按宿主分类的结构化条目（`通用 / Word / Excel / PPT / PDF`），支持总开关、单条启停、分类筛选并自动兼容旧版 `brandMemory` 字段
  - 内置 Word / Excel / PowerPoint / PDF 专属斜杠技能（含 PDF 全文审阅批注、精准改正文、摘要同步与表格提取），并支持在「设置 → 自定义技能（/ 快捷命令）」新增自定义斜杠指令，按宿主过滤并持久化至本机配置
- **本机历史对话持久化（支持自定义存储目录与 `.media` 附件外置）**：
  - 每轮对话结束（含手动停止或出错）自动按独立 JSON 文件（`<id>.json`，原子写入）保存至本机，默认路径 `~/.gemini-office/conversations`；图片/PDF 等大附件按内容哈希外置存放于 `.media/` 目录，并发写入、删除与 `POST /api/conversations/compact-media` 压缩迁移均受引用扫描与目录写锁保护，避免竞态误删仍被引用的媒体文件
  - 可在「设置 → 会话存储」手动输入或通过原生文件夹选择按钮自定义目录（支持 `~` 开头，切换目录不会删除原目录中的历史文件）
  - 顶部 **「历史对话」** 抽屉支持按标题/模型搜索、`当前应用 / 全部` 筛选（浏览器独立预览默认展示「全部」）、一键回看并续聊、单条删除以及多选/全选批量删除（二次确认，调用 `POST /api/conversations/batch-delete`），底部展示当前生效的存储路径
- **可控安全、多模态与交互细节**：
  - 顶部栏左侧精简为「新建对话 / 历史对话 / 共享工作区（PDF 宿主追加固定本地 PDF 与历史快照图标） | 设置 / 帮助」，去除冗余上下文状态文字，右侧模型选择器拥有更充足宽度
  - **思考深度选择器与模型模糊搜索**：顶部模型选择器内置模糊搜索框（打开自动聚焦、`Escape` 依次退出挡位视图 / 清空搜索 / 关闭弹窗），与设置面板共享模糊匹配排序逻辑；宽窗格下鼠标悬停支持思考深度的模型时，右侧自适应弹出「思考深度」竖排菜单；窄侧边栏（`< 336px`，如 Office 默认 320px 任务窗格）下改为右侧独立挡位按钮（如 `[High ›]`），点击进入独立的「思考深度」二级视图（避免悬停内联展开遮挡下方模型，返回时保留搜索词），强化当前选中模型与挡位的蓝色高亮状态，默认以 `Gemini` / `OpenAI` / `Anthropic` 分组标签清晰展示
  - **三档权限、工具调用强校验与多轮并发隔离**：
    - 输入框底栏「联网」旁提供 `只读`（锁）/ `确认`（盾牌）/ `自动`（警示盾牌 + 淡琥珀底色风险提醒）三档权限，统一 `h-[26px]` 与 `8px` 等距布局；输入框默认 `min-h-[42px]`（`Enter 发送，Shift+Enter 换行`），随输入自动增高至 `180px`；`workspace_push_artifact` 明确归类为写入操作并在只读模式拦截
    - OpenAI / Anthropic / Gemini 流式响应严格校验结束标记与 `finish_reason`，Anthropic 完整回传 `thinking` + `signature` 与 `redacted_thinking` 并兼容 Windows `.csv` 附件与不可读二进制显式提示；遇到流截断或畸形 JSON 参数立即报错中止并保留已输出正文（绝不透传 `{ _raw }`）；`agentRunner` 强制校验非空且唯一的 `tool_call.id`、已暴露工具白名单、递归 JSON Schema（`toolValidation`，含嵌套数字单元格、可选 `null` 清理与非法 `rows: [null]` 拦截）、宿主适配器校验以及写前目标锁（`captureTargetLock` / `verifyTargetLock`），确保审批预览与实际执行使用同一份规范化参数且执行前目标未漂移；单轮 Token 用量按请求最终值跨轮次累加，并单独汇总 PDF 翻译/总结等内部子调用 Token
    - 通过 `TurnLifecycleManager` 以独立 `turnId` 严格隔离每轮 `AbortController` 与审批解析器，停止旧轮次后立即发起新对话互不干扰、审批态清理无串台，在途写入停止时显示明确等待确认横幅；默认官方 Gemini 模型更新为 `gemini-3.5-flash-lite`，任务窗格按宿主适配器动态加载并懒加载 6 个弹窗/抽屉以显著压缩主包体积
  - **输入联想、内联引用、变更预览与整轮回滚**：
    - 输入框支持 **`/` 技能命令**（最多显示 15 项，弹层自适应增高）与 **`@` 共享工作区素材** 实时补全联想；「办公技能预设」弹层固定表头并显示计数（`max-h-[min(480px,calc(100vh-140px))]`），支持点击外部与 `Esc` 收起
    - 在聊天消息区划选文字并松开鼠标后弹出「引用」按钮，点击即可把原子引用芯片插入输入框当前光标处（支持在每个引用前、中、后自由输入文字，兼容中文输入法 `composition`）；点击芯片可展开/收起全文预览，支持 `Backspace` 或 `×` 移除，发送后在用户气泡和模型上下文中统一按 `#1, #2, #3...` 顺序编排文档引用与内联引用，清晰分隔原文、评论与指令
    - 工具调用卡片内置执行参数/细粒度词级红绿高亮变更差异预览（`ToolDiffPreview`，展示切片前真实总数与长代码截断提醒；无自定义预览的待审批写工具默认展开原始 JSON 参数），提供一键复制与 **整轮回滚（回滚本轮）** 检查点按钮
    - **消息底部复制与重新发送图标按钮（含重复写入防护）**：每条用户消息气泡正下方与助手消息卡片底部（含 `fetch failed` 等无正文报错卡片与已停止的空回复）统一配备常驻「复制 / 重新发送」图标按钮；复制时保留用户消息的内联引用（`「...」`）、独立文档引用及汇总评论（报错卡片复制错误信息，支持 `execCommand('copy')` 回退且仅在成功时提示对勾）；重新发送完整保留原文、引用、评论与附件且不清空草稿，若原轮次包含已完成的文档写入将弹窗确认「仅重新回答（只读，保留历史）」或「再次执行（保留历史，写入前逐项确认）」，最后一条无写入轮次原位替换重试并清理检查点，历史中间轮次追加至对话末尾以防误删后续记录
  - **分级设置面板**：分为「模型接口 / 网络 / 回答风格 / 品牌与文档规范 / 自定义技能（/ 快捷命令） / 扩展能力（本机 Python 执行 & MCP 服务） / 会话存储」七组，冗长说明收敛到图标悬停提示；支持绿色对勾标识已配置接口、API Key 眼睛显隐切换（`GET /api/config/key`，仅限本机同源访问）、已配置 Key 后自动加载模型列表并支持模糊搜索（与顶栏共享缓存）、原生选文件夹按钮（`POST /api/system/pick-folder`，仅限本机同源访问）、无未保存更改时自动禁用保存按钮与自动增高输入框
  - **Markdown 数学公式与窄侧边栏排版（KaTeX + CJK 友好渲染）**：`MarkdownWithCitations`（搭配 `markdownMath`）接入 `remark-math`、`rehype-katex` 与本地打包 KaTeX 字体（服务端静态资源同步支持 `.woff2` / `.woff` / `.ttf` MIME），全面渲染 `$...$`、`$$...$$`、`\(...\)`、`\[...\]` 行内与居中块级公式（宽公式自动横向滚动），内置货币 `$` 防误判、GFM 表格公式内竖线保护、代码块隔离与流式未闭合公式容错；集成 `remark-cjk-friendly` 修复中文括号紧邻 `**加粗**` 失效问题，提供零 XSS 风险的安全 `<br>` 换行插件（解决表格单元格内 `<br>` 原样显示）与 `.md-table-wrap` 宽表格横向滚动容器，并对引用短语中的括号进行 URL 编码防止链接截断
  - **本地 Hub 连接稳定性与安全边界**：延长 HTTP/1.1 keep-alive 超时至 65s 并在 Windows 下自动镜像监听 `::1` 与 `127.0.0.1` 双回环地址，`/api/chat/stream` 防客户端断连触发拒绝链并即时中止上游请求；`saveConfig` 遇到瞬断时自动重试一次，配置与工作区采用原子写入，任务窗格避免重复 `createRoot` 挂载；移除通配符 `*` CORS，对**全部 `/api/*` 路由**强制校验本机固定端口可信 `Origin` 与 `Host`（`3443` / 开发 `3444`）并拦截 `Sec-Fetch-Site: cross-site` 跨站请求；静态托管启用 `realpathSync` 路径越界拦截、`X-Content-Type-Options: nosniff` 与安全 `CSP` 响应头；公开配置接口自动脱敏 `apiKey`、`provider.customHeaders` 与 `proxyUrl` 内嵌凭据并在保存时保留原密钥；`PUT /api/config` 与敏感配置、扩展能力、PDF 引擎及本机 COM 操作接口（`/api/config/key`、`/api/system/pick-folder`、`/api/conversations/compact-media`、`/api/mcp/*`、`/api/tools/python/*`、`/api/pdf/*`、`/api/ppt/crop-image-com`、`/api/ppt/render-slide-com`、`/api/ppt/read-notes-com`、`/api/ppt/set-notes-com`、`/api/ppt/zorder-com`、`/api/office/visual-selection`、`/api/office/crop-image-com`、`/api/office/export-visual-com`、`/api/word/inspect-tables-com`、`/api/word/format-table-com`）均严格限定本机同源访问；服务端测试通过 `GEMINI_OFFICE_DATA_DIR` 隔离至临时目录，运行 `npm test` 绝不污染本机 `~/.gemini-office`
  - 拖入或 `Ctrl+V` 粘贴图片 / 截图 / PDF / CSV / TXT 多模态附件提问（兼容剪贴板文件项、`data:image/*` 内联图与 Word `\uFFFC` 占位符，自动过滤 Office 复制文本/单元格时附带的合成位图预览图；超限 `>12 MiB` 或读取失败文件给出明确错误提示，发送前附件栏透明显示目标提供商、附件数、总大小、OpenAI PDF 兼容提醒并支持逐项或一键移除随历史携带的附件；输入框附件栏、已发送用户消息气泡、AI 生成图与工具返回预览图均支持缩略图及双击放大预览，`ImagePreviewModal` 支持滚轮定点缩放、拖拽平移、适应窗口 / 原尺寸切换与 `Esc` 关闭）、深度思考折叠展示、联网检索开关；所有配置与 API Key 仅保存于本机 `~/.gemini-office/config.json`，支持 HTTP/HTTPS 网络代理

---

## 目录结构

```text
gemini-office-plugins/
├── packages/
│   ├── shared/              # 共享类型定义、工具参数严格校验（toolValidation）、Word OOXML 修订解析（wordOoxml）、细粒度文本 Diff（textDiff）、分宿主品牌规范（brandRules）、内置技能、Citation 协议、选区类型（text/visual）、模型模糊搜索与工具契约
│   ├── server/              # 本地 HTTPS Hub、多模型网关、联网检索/抓取（webTools）、本机 Python 执行、MCP 客户端、`.media` 附件外置会话存储、原生目录选择、SSE 定向选区与聚焦桥接、Word 表格原位排版 COM（wordTableCom）、Office 媒体提取/COM 无损裁剪与 PPT 合成引擎、Acrobat COM / 实时批注 JS / 延迟重载、Windows OCR（windowsOcr.ts）、高级 PDF 操作编排（pdfAdvanced.ts）、PyMuPDF Worker（scripts/pdf_worker.py、pdf_common.py、pdf_index.py、pdf_ops.py）与 PDF 快照回滚引擎
│   └── addin/               # Office.js 与 PDF 任务窗格（React + Vite，按宿主代码分割与弹窗懒加载、Word/Excel/PPT/PDF 适配器、PDF 按文档会话隔离 pdfSessionManager、多轮生命周期隔离 turnManager、KaTeX 公式与中文 Markdown 渲染 markdownMath、剪贴板图片粘贴与交互式缩放预览、Mermaid/SVG 图表渲染、图像白边检测与裁剪、`/` & `@` 自动补全、内联引用输入框、工具差异预览、历史抽屉与托盘组件）
├── native/
│   ├── windows-bubble/      # 原生 Windows 悬浮气泡伴侣源码（C# / WPF，覆盖 Word/Excel/PPT/Acrobat）与构建脚本
│   └── windows-pdf-sidebar/ # Adobe Acrobat PDF 贴靠侧边栏伴侣源码（C# / WPF，Ctrl+Alt+G 与右侧悬浮把手）与构建脚本
├── manifests/               # 生成的三端 Manifest 与 catalog/ 受信任目录副本
└── scripts/                 # 一键部署、守护自启、受信任目录安装与开发脚本
```

---

## 快速上手（Windows Microsoft 365 桌面版 & Adobe Acrobat PDF）

### 1. 首次一键安装与注册（仅需执行一次）

在 PowerShell 中进入项目目录并运行：

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\setup-windows.ps1
```

该脚本会自动完成：
1. 安装本机受信任 HTTPS 开发证书（首次会弹出 Windows 证书信任提示，点「是」即可）
2. 生成高清 PNG 图标与三端合一 XML Manifest（`manifests/manifest.all.xml`，同步输出至 `manifests/catalog/manifest.all.xml`）
3. 编译 `shared` / `server` / `addin`、原生悬浮气泡伴侣（`GeminiOfficeBubble.exe`）与 Adobe Acrobat PDF 贴靠侧边栏伴侣（`GeminiPdfSidebar.exe`）
4. 将插件注册到本机 Microsoft 365 桌面版加载项目录

### 2. 开启无黑框开机自启动后台服务（推荐，配置一次永久免手动启动）

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\autostart-windows.ps1 -Action Install
```

执行后守护进程会在后台静默拉起本地 Hub、原生悬浮气泡伴侣与 Adobe PDF 侧边栏伴侣（无命令行黑框，自动崩溃重启）：
- Hub 日志：`%USERPROFILE%\.gemini-office\logs\hub.log`
- 悬浮气泡日志：`%USERPROFILE%\.gemini-office\logs\bubble.log`
- PDF 侧边栏日志：`%USERPROFILE%\.gemini-office\logs\pdf-sidebar.log`

以后每次开机打开 Word / Excel / PowerPoint / Adobe Acrobat 即可直接使用！

常用管理命令：
```powershell
# 查看后台服务、自启动与悬浮气泡状态
powershell -ExecutionPolicy Bypass -File .\scripts\autostart-windows.ps1 -Action Status

# 重启服务（更新代码或重新构建后）
powershell -ExecutionPolicy Bypass -File .\scripts\autostart-windows.ps1 -Action Restart

# 停止 / 取消开机自启动
powershell -ExecutionPolicy Bypass -File .\scripts\autostart-windows.ps1 -Action Stop
powershell -ExecutionPolicy Bypass -File .\scripts\autostart-windows.ps1 -Action Uninstall
```

> 如仅需临时在前台窗口启动调试，仍可运行 `.\scripts\start-office-hub.ps1`。

### 3. 在 Word / Excel / PowerPoint 中打开

1. 打开 **Word / Excel / PowerPoint** 任意文档
2. 在顶部 **「开始 (Home)」** 选项卡最右侧找到 **「Gemini 助手」** 按钮并点击
3. 首次使用点击侧边栏顶部齿轮图标 **「设置」**：
   - 选择 **Google Gemini API** 或 **OpenAI 兼容接口 / Anthropic 兼容接口**（也可点击「+ 新增」）
   - 填写 API Key（以及可选的自定义 Base URL 和本地代理地址，如 `http://127.0.0.1:7890`）；点击眼睛图标可查看或隐藏 Key
   - 点击 **「刷新列表」** 拉取模型（已配置 Key 后打开设置会自动加载，支持模糊搜索选择），保存后可在顶栏右侧模型选择器中快速切换模型与思考深度（宽窗格悬停右侧弹出，窄侧边栏点击挡位按钮进入二级视图）
   - 按需在「网络」切换联网搜索引擎（`auto / gemini / tavily / exa / duckduckgo`），在「品牌与文档规范」配置分宿主规则，在「自定义技能」添加 `/` 快捷命令，或在「扩展能力」启用本机 Python 执行与接入外部 MCP 服务
   - 如需更改历史对话保存位置，可在「会话存储 → 存储目录」点击右侧文件夹图标选择本机目录

### 4. 在 Adobe Acrobat PDF 中使用

1. **准备依赖**：安装 Windows 桌面完整版 **Adobe Acrobat**（无 Acrobat 也可在侧边栏使用「选择 PDF 文件…」固定本地文件模式）与 **Microsoft Edge**（或 Chrome），并在本机 Python 环境中安装 **PyMuPDF**（可选安装 Pillow 以增强图片检测、`pymupdf4llm` 增强 Markdown 导出、`pdf2docx` 支持 Word 导出）：
   ```powershell
   pip install pymupdf
   # 可选增强依赖（Windows 内置 OCR 无需额外安装）
   pip install pymupdf4llm pdf2docx
   ```
   （如使用虚拟环境或自定义 Python 路径，可在「设置 → 扩展能力 → Python 解释器路径」中指定；在 `~/.gemini-office/config.json` 中可通过 `pdfReopenLingerMs` 调整 Acrobat 连续写入延迟重载毫秒数，默认 `900`，设为 `0` 可禁用；测试/自定义存储可设置环境变量 `GEMINI_OFFICE_PDF_BACKUP_DIR` 与 `GEMINI_OFFICE_PDF_INDEX_DIR`）
2. **启动伴侣**：若已按上文配置开机自启后台服务，`GeminiPdfSidebar.exe` 会自动常驻后台；如需手动启动，可运行：
   ```powershell
   npm run start:pdf
   ```
3. **展开侧边栏与划词交互**：在 Adobe Acrobat 中打开任意本地 PDF 文档后，点击窗口右侧悬浮 **AI 图标按钮** 或按全局快捷键 **`Ctrl+Alt+G`** 展开/收起并排停靠侧边栏；侧边栏展开后，在文档画布内左键划选文字（支持拖拽、`Shift+Click`、双击选词、三击选行）即可弹出与 Acrobat 内置工具栏共存避让的悬浮气泡，支持 **引用 / 评论 / 提问**，并与 Word / Excel / PowerPoint 共享历史、模型配置与跨应用工作区。

---

## 常用开发与排错命令

```powershell
# 热更新开发模式（Vite HTTPS 3443 + Node API 3444）
npm run dev

# 仅针对单个 Office 应用启动侧载调试
npm run sideload:word
npm run sideload:excel
npm run sideload:ppt

# 重新生成并校验全部 Manifest（自动同步 manifests/catalog/manifest.all.xml）
npm run manifests:generate
npm run manifests:validate

# 单独编译原生 Windows 悬浮气泡伴侣 / Adobe PDF 侧边栏伴侣
npm run build:bubble
npm run build:pdf-sidebar

# 一键启动 Adobe Acrobat PDF 贴靠侧边栏（自动确保后台 Hub 运行）
npm run start:pdf

# 全仓类型检查、构建与单元测试
npm run typecheck
npm run build
npm test

# 注销已注册的本地开发人员加载项
powershell -ExecutionPolicy Bypass -File .\scripts\setup-windows.ps1 -Unregister
```

### 浏览器独立预览（无需打开 Office）

启动服务后，可直接在 Chrome / Edge 访问 `https://localhost:3443/taskpane.html`（或访问 `https://localhost:3443/taskpane.html?host=pdf` 预览 PDF 宿主模式）调试设置、模型拉取与聊天界面。

### 若顶部「开始」选项卡未显示按钮（受信任共享文件夹目录）

可使用内置脚本一键将 `manifests/catalog/manifest.all.xml` 注册为 Office 官方「受信任的加载项目录」（会自动创建本机只读 SMB 共享 `\\<计算机名>\GeminiOfficeCatalog`、写入注册表并清理旧的开发人员加载项注册以避免冲突；如需保留旧注册可加 `-KeepDeveloperRegistration`）：

```powershell
# 安装受信任共享文件夹目录（首次会弹出 UAC 提权提示）
powershell -ExecutionPolicy Bypass -File .\scripts\install-trusted-catalog.ps1 -Action Install

# 查看状态 / 卸载恢复
powershell -ExecutionPolicy Bypass -File .\scripts\install-trusted-catalog.ps1 -Action Status
powershell -ExecutionPolicy Bypass -File .\scripts\install-trusted-catalog.ps1 -Action Uninstall
```

安装后完全重启 Word / Excel / PowerPoint，在 **「开始」→「加载项」→「更多加载项」→「共享文件夹」** 中选择 **Gemini Office** 点击「添加」即可。

---

## 项目索引（自动维护）

<!-- AUTO:PROJECT_INDEX_START -->
> 本区块由 `scripts/update-readme.mjs` 自动生成（也可通过 GitHub Actions 在推送后自动同步），请勿手动修改此区块内内容。

- **当前版本**：`v0.1.0`

### 工作区子包

| 路径 | 包名 | 版本 | 说明 |
| --- | --- | --- | --- |
| `packages/addin` | `@gemini-office/addin` | `0.1.0` | Office.js 与 PDF 任务窗格（React + Vite，按宿主代码分割与弹窗懒加载、Word/Excel/PPT/PDF 适配器、PDF 按文档会话隔离、多轮并发隔离与安全回滚、KaTeX 公式与中文 Markdown 渲染、图像裁剪与缩放预览、Mermaid/SVG 渲染、内联引用输入框、工具差异预览、历史抽屉与托盘组件） |
| `packages/server` | `@gemini-office/server` | `0.1.0` | 本地 HTTPS Hub、多模型网关、联网检索/抓取、本机 Python 执行、MCP 客户端、会话历史存储、原生目录选择、SSE 定向选区桥接、Office COM/PPT 合成与 Adobe PDF/PyMuPDF 引擎 |
| `packages/shared` | `@gemini-office/shared` | `0.1.0` | 共享类型定义、工具参数严格校验（toolValidation）、Word OOXML 修订解析（wordOoxml）、细粒度文本 Diff（textDiff）、分宿主品牌规范（brandRules）、Citation 协议、模型模糊搜索与工具契约 |

### 可用 npm 脚本

| 命令 | 说明 |
| --- | --- |
| `npm run build` | 按顺序编译 `shared`、`server` 与 `addin` |
| `npm run build:bubble` | 编译原生 Windows 悬浮气泡伴侣 |
| `npm run build:pdf-sidebar` | 编译原生 Windows Adobe Acrobat PDF 贴靠侧边栏伴侣 |
| `npm run start:pdf` | 一键启动 Adobe Acrobat PDF 贴靠侧边栏伴侣（自动确保后台 Hub 运行） |
| `npm run typecheck` | 全仓 TypeScript 类型检查 |
| `npm run test` | 运行 `shared`、`server` 与 `addin` 单元测试 |
| `npm run dev` | 启动热更新开发模式（Vite HTTPS + Node API） |
| `npm run start` | 启动已编译的本地 Hub 服务 |
| `npm run certs:install` | 安装本地 HTTPS 开发证书 |
| `npm run certs:verify` | 校验本地 HTTPS 开发证书 |
| `npm run manifests:generate` | 生成三端 Manifest 与受信任目录副本 |
| `npm run manifests:validate` | 校验全部 XML Manifest 文件 |
| `npm run sideload:word` | 在 Word 桌面版启动侧载调试 |
| `npm run sideload:excel` | 在 Excel 桌面版启动侧载调试 |
| `npm run sideload:ppt` | 在 PowerPoint 桌面版启动侧载调试 |
| `npm run register:all` | 注册三端合一开发人员加载项 |
| `npm run unregister:all` | 注销三端合一开发人员加载项 |
| `npm run readme:update` | 自动同步更新 README 中的项目索引区块 |
| `npm run readme:check` | 检查 README 中的自动区块是否与仓库最新状态一致 |

### `scripts/` 目录清单

| 文件 | 说明 |
| --- | --- |
| `scripts/autostart-windows.ps1` | Windows 无黑框开机自启动后台服务管理 |
| `scripts/daemon-runner.mjs` | 后台守护进程运行器（自动崩溃重启） |
| `scripts/dev.mjs` | 本地开发模式并发启动脚本 |
| `scripts/generate-manifests.mjs` | 生成高清图标与三端 Manifest XML |
| `scripts/install-trusted-catalog.ps1` | 一键安装/卸载 Office 受信任共享文件夹目录 |
| `scripts/launch-hidden.vbs` | Windows 静默无窗口启动辅助脚本 |
| `scripts/setup-windows.ps1` | Windows 首次一键安装、编译与注册脚本 |
| `scripts/start-office-hub.ps1` | 前台调试启动本地 Hub 与悬浮气泡 |
| `scripts/start-pdf-sidebar.ps1` | 一键启动 Adobe Acrobat PDF 贴靠侧边栏伴侣 |
| `scripts/update-readme.mjs` | 自动同步 README 项目索引区块的脚本 |
<!-- AUTO:PROJECT_INDEX_END -->
