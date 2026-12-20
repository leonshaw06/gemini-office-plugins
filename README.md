# Gemini Office Plugins (`Word / Excel / PowerPoint`)

一套对标 **Claude for Microsoft 365** 体验、基于 **Office.js + 本地同源 HTTPS Hub** 架构的自托管 AI 办公代理插件，一套代码同时覆盖 **Microsoft Word、Excel、PowerPoint** 桌面版。

原生支持 **Google Gemini API (`@google/genai`)**，同时全面兼容 **OpenAI 兼容接口（OpenRouter / DeepSeek / OneAPI / NewAPI / Ollama 等）** 与 **Anthropic 兼容接口**。

---

## 核心能力亮点

- **Word 代理（对标 Claude for Word）**：
  - 全文档大纲、段落分页、表格、批注与修订读取
  - **原生修订模式（Tracked Changes 红线修改）**：默认自动开启 Word 修订，精准局部改词或改写段落，用户可逐条接受/拒绝
  - 原生审阅批注（Comments）、原生表格插入、格式化 HTML 章节起草、修订批量审批
  - **可点击段落引用**：回复中的 `段落芯片` 点击直达并选中原文
- **Excel 代理（对标 Claude for Excel）**：
  - 多工作表目录懒加载，支持超大表格按需读取
  - **公式优先 + 写入后自动错误审计**：自动对齐写入维度、写入动态公式并重算扫描 `#REF!` / `#DIV/0!` / `#VALUE!` / `#NAME?` / `#N/A` / `#SPILL!` 错误，触发自修复闭环
  - 公式前后继依赖追踪、财务数字格式、条件格式（色阶/数据条/阈值）、原生图表与数据透视表创建
  - **单元格点击跳转 + 一键回滚 AI 写入快照**
- **PowerPoint 代理（对标 Claude for PowerPoint）**：
  - 整套演示文稿大纲与形状坐标精确读取、就地改写文本框（含回滚快照）与添加原生形状/表格
  - **母版主题解析 + 原生幻灯片/图表合成引擎**：通过 `getFileAsync` 解析当前 PPT 的 `theme1.xml` 配色方案、字体与页面比例，使用 `PptxGenJS` 生成 100% 原生可编辑的柱状/折线/饼图、KPI 卡片、表格与演讲备注，经 `insertSlidesFromBase64` 无缝插入当前演示文稿
- **跨应用共享工作区（Cross-App Shared Workspace）**：
  - 在 Excel 中分析汇总后推送到共享工作区，切到 PowerPoint 或 Word 中直接 `@引用` 自动生成原生图表汇报页或配套报告
- **可控安全与多模态**：
  - 三档权限：`只读 Ask` | `确认 Review`（写入前弹出操作预览卡审批）| `自动 Auto`
  - 拖入图片 / PDF / CSV / TXT 多模态附件提问、动态拉取可用模型列表、深度思考折叠展示、Google Search 联网检索开关
  - 所有配置与 API Key 仅保存于本机 `~/.gemini-office/config.json`，支持 HTTP/HTTPS 网络代理

---

## 快速上手（Windows Microsoft 365 桌面版）

### 1. 首次一键安装与注册（仅需执行一次）

在 PowerShell 中进入项目目录并运行：

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\setup-windows.ps1
```

该脚本会自动完成：
1. 安装本机受信任 HTTPS 开发证书（首次会弹出 Windows 证书信任提示，点「是」即可）
2. 生成高清 PNG 图标与三端合一 XML Manifest（`manifests/manifest.all.xml`）
3. 编译 `shared` / `server` / `addin`
4. 将插件注册到本机 Microsoft 365 桌面版加载项目录

### 2. 开启无黑框开机自启动后台服务（推荐，配置一次永久免手动启动）

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\autostart-windows.ps1 -Action Install
```

执行后服务会在后台静默运行（无命令行黑框，自动崩溃重启，日志位于 `%USERPROFILE%\.gemini-office\logs\hub.log`），以后每次开机打开 Word / Excel / PowerPoint 即可直接使用！

常用管理命令：
```powershell
# 查看后台服务与自启动状态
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
3. 首次使用点击侧边栏右上角齿轮图标 **「设置」**：
   - 选择 **Google Gemini API** 或 **OpenAI 兼容接口 / Anthropic 兼容接口**（也可点击「新增接口」）
   - 填写 API Key（以及可选的自定义 Base URL 和本地代理地址，如 `http://127.0.0.1:7890`）
   - 点击 **「拉取可用模型列表」** 选择模型并保存即可开始使用！

---

## 常用开发与排错命令

```powershell
# 热更新开发模式（Vite HTTPS 3443 + Node API 3444）
npm run dev

# 仅针对单个 Office 应用启动侧载调试
npm run sideload:word
npm run sideload:excel
npm run sideload:ppt

# 重新生成并校验全部 Manifest
npm run manifests:generate
npm run manifests:validate

# 全仓类型检查、构建与单元测试
npm run typecheck
npm run build
npm test

# 注销已注册的本地加载项
powershell -ExecutionPolicy Bypass -File .\scripts\setup-windows.ps1 -Unregister
```

### 浏览器独立预览（无需打开 Office）

启动服务后，可直接在 Chrome / Edge 访问 `https://localhost:3443/taskpane.html` 调试设置、模型拉取与聊天界面。

### 若顶部「开始」选项卡未显示按钮（备选手动加载方式）

若公司电脑策略限制了注册表开发加载项，可使用 Office 官方「受信任加载项目录」方式：
1. 打开 Word/Excel/PowerPoint → **文件 → 选项 → 信任中心 → 信任中心设置 → 受信任的加载项目录**
2. 添加本项目的 `manifests` 文件夹的本地共享路径（如 `\\localhost\...`），勾选「在菜单中显示」并重启 Office
3. 在 **加载项 → 共享文件夹** 中选择 **Gemini Office 助手** 即可。
