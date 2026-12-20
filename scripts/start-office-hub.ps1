$ErrorActionPreference = 'Stop'
$RootDir = Split-Path -Parent $PSScriptRoot
Set-Location $RootDir

$ServerEntry = Join-Path $RootDir 'packages\server\dist\index.js'
$AddinDist = Join-Path $RootDir 'packages\addin\dist\taskpane.html'

if (-not (Test-Path $ServerEntry) -or -not (Test-Path $AddinDist)) {
  Write-Host '[Gemini Office] 未检测到构建产物，正在自动构建...' -ForegroundColor Yellow
  npm run build
}

$CertPath = Join-Path $env:USERPROFILE '.office-addin-dev-certs\localhost.crt'
if (-not (Test-Path $CertPath)) {
  Write-Host '[Gemini Office] 未检测到本机 HTTPS 证书，正在安装...' -ForegroundColor Yellow
  npx office-addin-dev-certs install --days 365
}

Write-Host '[Gemini Office] 正在启动本机 HTTPS 服务 (https://localhost:3443)...' -ForegroundColor Cyan
Write-Host '[Gemini Office] 保持此窗口运行即可在 Word / Excel / PowerPoint 中随时呼出「Gemini 助手」。' -ForegroundColor Gray
node packages/server/dist/index.js
