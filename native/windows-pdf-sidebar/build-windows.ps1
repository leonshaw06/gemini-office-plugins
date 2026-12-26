param(
  [switch]$Quiet
)

$ErrorActionPreference = 'Stop'
$ScriptDir = $PSScriptRoot
$SourcePath = Join-Path $ScriptDir 'GeminiPdfSidebar.cs'
$ManifestPath = Join-Path $ScriptDir 'app.manifest'
$OutDir = Join-Path $ScriptDir 'bin'
$OutExe = Join-Path $OutDir 'GeminiPdfSidebar.exe'
$RootDir = Split-Path -Parent (Split-Path -Parent $ScriptDir)
$SourceIcon = Join-Path $RootDir 'packages\addin\public\assets\pdf-sidebar-icon.ico'
$OutIcon = Join-Path $OutDir 'pdf-sidebar-icon.ico'

$FrameworkDir = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319'
$CscPath = Join-Path $FrameworkDir 'csc.exe'

if (-not (Test-Path $CscPath)) {
  $FrameworkDir = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319'
  $CscPath = Join-Path $FrameworkDir 'csc.exe'
}

if (-not (Test-Path $CscPath)) {
  throw "未找到 Windows 内置 .NET Framework C# 编译器 (csc.exe)。"
}

New-Item -ItemType Directory -Path $OutDir -Force | Out-Null

# Stop running instance before overwriting executable
Get-Process -Name 'GeminiPdfSidebar' -ErrorAction SilentlyContinue | ForEach-Object {
  try {
    if ($_.Path -and ($_.Path -eq $OutExe)) {
      Stop-Process -Id $_.Id -Force -ErrorAction SilentlyContinue
      Start-Sleep -Milliseconds 200
    }
  } catch { }
}

$Refs = @(
  (Join-Path $FrameworkDir 'WPF\PresentationCore.dll'),
  (Join-Path $FrameworkDir 'WPF\PresentationFramework.dll'),
  (Join-Path $FrameworkDir 'WPF\WindowsBase.dll'),
  (Join-Path $FrameworkDir 'System.Xaml.dll'),
  (Join-Path $FrameworkDir 'System.Web.Extensions.dll'),
  (Join-Path $FrameworkDir 'System.Net.Http.dll'),
  (Join-Path $FrameworkDir 'System.Drawing.dll'),
  (Join-Path $FrameworkDir 'System.Windows.Forms.dll')
)

$ArgsList = @(
  '/nologo',
  '/target:winexe',
  '/optimize+',
  '/utf8output',
  "/win32manifest:$ManifestPath",
  "/out:$OutExe"
)

if (Test-Path $SourceIcon) {
  Copy-Item -Path $SourceIcon -Destination $OutIcon -Force
  $ArgsList += "/win32icon:$SourceIcon"
}

foreach ($r in $Refs) {
  $ArgsList += "/r:$r"
}
$ArgsList += $SourcePath

if (-not $Quiet) {
  Write-Host '[Gemini PDF Sidebar] 正在编译 Adobe Acrobat 贴靠侧边栏伴侣...' -ForegroundColor Yellow
}

& $CscPath @ArgsList
if ($LASTEXITCODE -ne 0) {
  throw "编译 GeminiPdfSidebar.exe 失败 (exit=$LASTEXITCODE)"
}

if (-not $Quiet) {
  $sizeKb = [Math]::Round((Get-Item $OutExe).Length / 1KB, 1)
  Write-Host "[Gemini PDF Sidebar] 编译完成: $OutExe ($sizeKb KB)" -ForegroundColor Green
}
