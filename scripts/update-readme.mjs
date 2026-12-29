import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, "..");
const readmePath = path.join(rootDir, "README.md");

const START_MARKER = "<!-- AUTO:PROJECT_INDEX_START -->";
const END_MARKER = "<!-- AUTO:PROJECT_INDEX_END -->";

const isCheckMode = process.argv.includes("--check");

const PACKAGE_DESCRIPTIONS = {
  "@gemini-office/shared": "共享类型定义、工具参数严格校验（toolValidation）、Word OOXML 修订解析（wordOoxml）、细粒度文本 Diff（textDiff）、分宿主品牌规范（brandRules）、Citation 协议、模型模糊搜索与工具契约",
  "@gemini-office/server": "本地 HTTPS Hub、多模型网关、联网检索/抓取、本机 Python 执行、MCP 客户端、会话历史存储、原生目录选择、SSE 定向选区桥接、Office COM/PPT 合成与 Adobe PDF/PyMuPDF 引擎",
  "@gemini-office/addin": "Office.js 与 PDF 任务窗格（React + Vite，按宿主代码分割与弹窗懒加载、Word/Excel/PPT/PDF 适配器、PDF 按文档会话隔离、多轮并发隔离与安全回滚、KaTeX 公式与中文 Markdown 渲染、图像裁剪与缩放预览、Mermaid/SVG 渲染、内联引用输入框、工具差异预览、历史抽屉与托盘组件）",
};

const SCRIPT_DESCRIPTIONS = {
  build: "按顺序编译 `shared`、`server` 与 `addin`",
  "build:bubble": "编译原生 Windows 悬浮气泡伴侣",
  "build:pdf-sidebar": "编译原生 Windows Adobe Acrobat PDF 贴靠侧边栏伴侣",
  "start:pdf": "一键启动 Adobe Acrobat PDF 贴靠侧边栏伴侣（自动确保后台 Hub 运行）",
  typecheck: "全仓 TypeScript 类型检查",
  test: "运行 `shared`、`server` 与 `addin` 单元测试",
  dev: "启动热更新开发模式（Vite HTTPS + Node API）",
  start: "启动已编译的本地 Hub 服务",
  "certs:install": "安装本地 HTTPS 开发证书",
  "certs:verify": "校验本地 HTTPS 开发证书",
  "manifests:generate": "生成三端 Manifest 与受信任目录副本",
  "manifests:validate": "校验全部 XML Manifest 文件",
  "sideload:word": "在 Word 桌面版启动侧载调试",
  "sideload:excel": "在 Excel 桌面版启动侧载调试",
  "sideload:ppt": "在 PowerPoint 桌面版启动侧载调试",
  "register:all": "注册三端合一开发人员加载项",
  "unregister:all": "注销三端合一开发人员加载项",
  "readme:update": "自动同步更新 README 中的项目索引区块",
  "readme:check": "检查 README 中的自动区块是否与仓库最新状态一致",
};

const SCRIPT_FILE_DESCRIPTIONS = {
  "autostart-windows.ps1": "Windows 无黑框开机自启动后台服务管理",
  "daemon-runner.mjs": "后台守护进程运行器（自动崩溃重启）",
  "dev.mjs": "本地开发模式并发启动脚本",
  "generate-manifests.mjs": "生成高清图标与三端 Manifest XML",
  "install-trusted-catalog.ps1": "一键安装/卸载 Office 受信任共享文件夹目录",
  "launch-hidden.vbs": "Windows 静默无窗口启动辅助脚本",
  "setup-windows.ps1": "Windows 首次一键安装、编译与注册脚本",
  "start-office-hub.ps1": "前台调试启动本地 Hub 与悬浮气泡",
  "start-pdf-sidebar.ps1": "一键启动 Adobe Acrobat PDF 贴靠侧边栏伴侣",
  "update-readme.mjs": "自动同步 README 项目索引区块的脚本",
};

function readJson(filePath) {
  return JSON.parse(fs.readFileSync(filePath, "utf8"));
}

function escapePipes(value) {
  return String(value).replace(/\|/g, "\\|");
}

function buildAutoSection() {
  const rootPkg = readJson(path.join(rootDir, "package.json"));
  const packagesDir = path.join(rootDir, "packages");
  const scriptsDir = path.join(rootDir, "scripts");

  const workspaceEntries = fs.existsSync(packagesDir)
    ? fs
        .readdirSync(packagesDir, { withFileTypes: true })
        .filter((entry) => entry.isDirectory())
        .map((entry) => entry.name)
        .sort()
    : [];

  const packageRows = workspaceEntries
    .map((dirName) => {
      const pkgPath = path.join(packagesDir, dirName, "package.json");
      if (!fs.existsSync(pkgPath)) return null;
      const pkg = readJson(pkgPath);
      const desc =
        pkg.description || PACKAGE_DESCRIPTIONS[pkg.name] || "—";
      return `| \`packages/${dirName}\` | \`${pkg.name}\` | \`${pkg.version}\` | ${escapePipes(desc)} |`;
    })
    .filter(Boolean);

  const scriptRows = Object.entries(rootPkg.scripts ?? {}).map(([name, cmd]) => {
    const desc = SCRIPT_DESCRIPTIONS[name] || `\`${escapePipes(cmd)}\``;
    return `| \`npm run ${name}\` | ${desc} |`;
  });

  const scriptFiles = fs.existsSync(scriptsDir)
    ? fs
        .readdirSync(scriptsDir, { withFileTypes: true })
        .filter((entry) => entry.isFile())
        .map((entry) => entry.name)
        .sort()
    : [];

  const scriptFileRows = scriptFiles.map((fileName) => {
    const desc = SCRIPT_FILE_DESCRIPTIONS[fileName] || "—";
    return `| \`scripts/${fileName}\` | ${escapePipes(desc)} |`;
  });

  const lines = [
    START_MARKER,
    `> 本区块由 \`scripts/update-readme.mjs\` 自动生成（也可通过 GitHub Actions 在推送后自动同步），请勿手动修改此区块内内容。`,
    "",
    `- **当前版本**：\`v${rootPkg.version}\``,
    "",
    "### 工作区子包",
    "",
    "| 路径 | 包名 | 版本 | 说明 |",
    "| --- | --- | --- | --- |",
    ...packageRows,
    "",
    "### 可用 npm 脚本",
    "",
    "| 命令 | 说明 |",
    "| --- | --- |",
    ...scriptRows,
    "",
    "### `scripts/` 目录清单",
    "",
    "| 文件 | 说明 |",
    "| --- | --- |",
    ...scriptFileRows,
    END_MARKER,
  ];

  return lines.join("\n");
}

function main() {
  if (!fs.existsSync(readmePath)) {
    throw new Error(`README.md not found at ${readmePath}`);
  }

  const original = fs.readFileSync(readmePath, "utf8");
  const eol = original.includes("\r\n") ? "\r\n" : "\n";
  const autoBlock = buildAutoSection().replace(/\n/g, eol);

  const startIdx = original.indexOf(START_MARKER);
  const endIdx = original.indexOf(END_MARKER);

  let updated;
  if (startIdx !== -1 && endIdx !== -1 && endIdx > startIdx) {
    updated =
      original.slice(0, startIdx) +
      autoBlock +
      original.slice(endIdx + END_MARKER.length);
  } else {
    const trimmed = original.trimEnd();
    updated = `${trimmed}${eol}${eol}---${eol}${eol}## 项目索引（自动维护）${eol}${eol}${autoBlock}${eol}`;
  }

  if (updated === original) {
    console.log("README.md is already up to date.");
    return;
  }

  if (isCheckMode) {
    console.error(
      "README.md auto section is out of date. Run `npm run readme:update`."
    );
    process.exitCode = 1;
    return;
  }

  fs.writeFileSync(readmePath, updated, "utf8");
  console.log("README.md updated successfully.");
}

main();
