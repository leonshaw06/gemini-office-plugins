param(
  [switch]$NoOpen
)

$ErrorActionPreference = 'Stop'
$RootDir = Split-Path -Parent $PSScriptRoot
Set-Location $RootDir

$HealthUrl = 'https://localhost:3443/api/health'
function Test-HubHealth {
  try {
    $resp = Invoke-RestMethod -Uri $HealthUrl -Method Get -TimeoutSec 2
    return ($resp.ok -eq $true)
  } catch {
    return $false
  }
}

if (-not (Test-HubHealth)) {
  Write-Host '[Gemini PDF] 本地 Hub 未运行，正在通过后台服务启动...' -ForegroundColor Yellow
  powershell -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'autostart-windows.ps1') -Action Start
}

$SidebarExe = Join-Path $RootDir 'native\windows-pdf-sidebar\bin\GeminiPdfSidebar.exe'
$SidebarBuild = Join-Path $RootDir 'native\windows-pdf-sidebar\build-windows.ps1'
if (-not (Test-Path $SidebarExe)) {
  Write-Host '[Gemini PDF] 尚未编译侧边栏伴侣，正在编译...' -ForegroundColor Yellow
  & $SidebarBuild
}

$ArgList = @()
if (-not $NoOpen) { $ArgList += '--open' }

Write-Host '[Gemini PDF] 正在启动 Adobe Acrobat 贴靠侧边栏伴侣...' -ForegroundColor Cyan
Start-Process -FilePath $SidebarExe -ArgumentList $ArgList -WindowStyle Hidden
Write-Host '[Gemini PDF] 已就绪！在 Adobe Acrobat 中打开 PDF 后可点击右侧「AI」把手或按 Ctrl+Alt+G 展开/收起侧边栏。' -ForegroundColor Green
