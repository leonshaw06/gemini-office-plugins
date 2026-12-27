param(
  [switch]$Quiet
)

$ErrorActionPreference = 'Stop'
$ScriptDir = $PSScriptRoot
$SourcePath = Join-Path $ScriptDir 'GeminiOfficeBubble.cs'
$ManifestPath = Join-Path $ScriptDir 'app.manifest'
$OutDir = Join-Path $ScriptDir 'bin'
$OutExe = Join-Path $OutDir 'GeminiOfficeBubble.exe'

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

$TempExe = Join-Path $OutDir 'GeminiOfficeBubble.tmp.exe'
if (Test-Path $TempExe) { Remove-Item $TempExe -Force -ErrorAction SilentlyContinue }

$Refs = @(
  (Join-Path $FrameworkDir 'WPF\PresentationCore.dll'),
  (Join-Path $FrameworkDir 'WPF\PresentationFramework.dll'),
  (Join-Path $FrameworkDir 'WPF\WindowsBase.dll'),
  (Join-Path $FrameworkDir 'System.Xaml.dll'),
  (Join-Path $FrameworkDir 'WPF\UIAutomationClient.dll'),
  (Join-Path $FrameworkDir 'WPF\UIAutomationTypes.dll'),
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
  "/out:$TempExe"
)

foreach ($r in $Refs) {
  $ArgsList += "/r:$r"
}
$ArgsList += $SourcePath

if (-not $Quiet) {
  Write-Host '[Gemini Office Bubble] 正在编译原生 Windows 悬浮气泡伴侣...' -ForegroundColor Yellow
}

& $CscPath @ArgsList
if ($LASTEXITCODE -ne 0) {
  Remove-Item $TempExe -Force -ErrorAction SilentlyContinue
  throw "编译 GeminiOfficeBubble.exe 失败 (exit=$LASTEXITCODE)"
}

# Stop running instance right before atomic replace so supervisor respawn never races with csc.exe.
Get-Process -Name 'GeminiOfficeBubble' -ErrorAction SilentlyContinue | ForEach-Object {
  try {
    if ($_.Path -and ($_.Path -eq $OutExe)) {
      Stop-Process -Id $_.Id -Force -ErrorAction SilentlyContinue
      Start-Sleep -Milliseconds 150
    }
  } catch {
    # ignore
  }
}
Move-Item -Path $TempExe -Destination $OutExe -Force

if (-not $Quiet) {
  $sizeKb = [Math]::Round((Get-Item $OutExe).Length / 1KB, 1)
  Write-Host "[Gemini Office Bubble] 编译完成: $OutExe ($sizeKb KB)" -ForegroundColor Green
}
