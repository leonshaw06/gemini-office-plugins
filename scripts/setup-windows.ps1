param(
  [ValidateSet('all', 'word', 'excel', 'ppt')]
  [string]$Target = 'all',
  [switch]$Unregister,
  [switch]$SkipCerts,
  [switch]$SkipBuild
)

$ErrorActionPreference = 'Stop'
$RootDir = Split-Path -Parent $PSScriptRoot
Set-Location $RootDir

Write-Host '=== Gemini Office Plugins - Windows 一键部署脚本 ===' -ForegroundColor Cyan

if ($Unregister) {
  $manifestPath = Join-Path $RootDir "manifests\manifest.$Target.xml"
  Write-Host "[1/1] 正在注销加载项清单: $manifestPath" -ForegroundColor Yellow
  npx office-addin-dev-settings unregister $manifestPath
  Write-Host '注销完成。请重启 Word / Excel / PowerPoint。' -ForegroundColor Green
  exit 0
}

if (-not $SkipCerts) {
  Write-Host '[1/4] 检查并安装本机受信任 HTTPS 证书（首次可能需要点击系统弹窗「是」信任证书）...' -ForegroundColor Yellow
  npx office-addin-dev-certs install --days 365
}

Write-Host '[2/4] 生成三端 Manifest 与高清 PNG 图标...' -ForegroundColor Yellow
node scripts/generate-manifests.mjs

if (-not $SkipBuild) {
  Write-Host '[3/4] 构建 shared / server / addin 与原生悬浮气泡伴侣...' -ForegroundColor Yellow
  npm run build
  $bubbleBuildScript = Join-Path $RootDir 'native\windows-bubble\build-windows.ps1'
  if (Test-Path $bubbleBuildScript) {
    & $bubbleBuildScript
  }
  $pdfSidebarBuildScript = Join-Path $RootDir 'native\windows-pdf-sidebar\build-windows.ps1'
  if (Test-Path $pdfSidebarBuildScript) {
    & $pdfSidebarBuildScript
  }
}

$manifestFile = Join-Path $RootDir "manifests\manifest.$Target.xml"
Write-Host "[4/4] 注册加载项清单到 Microsoft 365 桌面版 ($manifestFile)..." -ForegroundColor Yellow
npx office-addin-dev-settings register $manifestFile

Write-Host ''
Write-Host '部署完成！后续每日使用步骤：' -ForegroundColor Green
Write-Host '  1. 运行 .\scripts\start-office-hub.ps1（或 npm start）启动本地 HTTPS 服务 (https://localhost:3443)' -ForegroundColor White
Write-Host '  2. 打开 Word / Excel / PowerPoint，在「开始」选项卡右侧点击「Gemini 助手」即可使用！' -ForegroundColor White
Write-Host '  3. 如需单独按应用启动调试，可运行: npm run sideload:word / sideload:excel / sideload:ppt' -ForegroundColor Gray
