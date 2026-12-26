param(
  [ValidateSet('Install', 'Uninstall', 'Start', 'Stop', 'Restart', 'Status')]
  [string]$Action = 'Install'
)

$ErrorActionPreference = 'Stop'
$RootDir = Split-Path -Parent $PSScriptRoot
$VbsPath = Join-Path $PSScriptRoot 'launch-hidden.vbs'
$StateDir = Join-Path $env:USERPROFILE '.gemini-office'
$PidFile = Join-Path $StateDir 'hub.pid'
$LogFile = Join-Path $StateDir 'logs\hub.log'
$RunKeyPath = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'
$RunValueName = 'GeminiOfficeHub'
$HealthUrl = 'https://localhost:3443/api/health'

function Get-HubNodeProcesses {
  Get-CimInstance Win32_Process -Filter "Name='node.exe'" -ErrorAction SilentlyContinue | Where-Object {
    $_.CommandLine -and (
      $_.CommandLine -like '*gemini-office-plugins*daemon-runner.mjs*' -or
      $_.CommandLine -like '*gemini-office-plugins*packages\server\dist\index.js*' -or
      $_.CommandLine -like '*gemini-office-plugins*packages/server/dist/index.js*'
    )
  }
}

function Stop-HubService {
  $stopped = 0
  if (Test-Path $PidFile) {
    $savedPid = (Get-Content $PidFile -ErrorAction SilentlyContinue | Select-Object -First 1)
    if ($savedPid -match '^\d+$') {
      $proc = Get-Process -Id ([int]$savedPid) -ErrorAction SilentlyContinue
      if ($proc) {
        Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue
        $stopped++
      }
    }
    Remove-Item $PidFile -Force -ErrorAction SilentlyContinue
  }

  foreach ($p in (Get-HubNodeProcesses)) {
    Stop-Process -Id $p.ProcessId -Force -ErrorAction SilentlyContinue
    $stopped++
  }

  Get-Process -Name 'GeminiOfficeBubble','GeminiPdfSidebar' -ErrorAction SilentlyContinue | ForEach-Object {
    Stop-Process -Id $_.Id -Force -ErrorAction SilentlyContinue
    $stopped++
  }

  Start-Sleep -Milliseconds 400
  if ($stopped -gt 0) {
    Write-Host "[Gemini Office] 已停止现有后台/前台服务进程 ($stopped 个)。" -ForegroundColor Yellow
  }
}

function Test-HubHealth {
  try {
    $resp = Invoke-RestMethod -Uri $HealthUrl -Method Get -TimeoutSec 2
    return ($resp.ok -eq $true)
  } catch {
    return $false
  }
}

function Start-HubService {
  Set-Location $RootDir
  $serverEntry = Join-Path $RootDir 'packages\server\dist\index.js'
  $addinHtml = Join-Path $RootDir 'packages\addin\dist\taskpane.html'
  $bubbleExe = Join-Path $RootDir 'native\windows-bubble\bin\GeminiOfficeBubble.exe'
  $bubbleBuildScript = Join-Path $RootDir 'native\windows-bubble\build-windows.ps1'
  $pdfSidebarExe = Join-Path $RootDir 'native\windows-pdf-sidebar\bin\GeminiPdfSidebar.exe'
  $pdfSidebarBuildScript = Join-Path $RootDir 'native\windows-pdf-sidebar\build-windows.ps1'
  if (-not (Test-Path $serverEntry) -or -not (Test-Path $addinHtml)) {
    Write-Host '[Gemini Office] 正在构建服务端与前端...' -ForegroundColor Yellow
    npm run build
  }
  if ((-not (Test-Path $bubbleExe)) -and (Test-Path $bubbleBuildScript)) {
    Write-Host '[Gemini Office] 正在编译原生悬浮气泡伴侣...' -ForegroundColor Yellow
    & $bubbleBuildScript -Quiet
  }
  if ((-not (Test-Path $pdfSidebarExe)) -and (Test-Path $pdfSidebarBuildScript)) {
    Write-Host '[Gemini Office] 正在编译 Adobe PDF 侧边栏伴侣...' -ForegroundColor Yellow
    & $pdfSidebarBuildScript -Quiet
  }

  $certPath = Join-Path $env:USERPROFILE '.office-addin-dev-certs\localhost.crt'
  if (-not (Test-Path $certPath)) {
    Write-Host '[Gemini Office] 正在安装本机受信任 HTTPS 证书...' -ForegroundColor Yellow
    npx office-addin-dev-certs install --days 365
  }

  if (Test-HubHealth) {
    Write-Host '[Gemini Office] 后台服务已在运行 (https://localhost:3443)。' -ForegroundColor Green
    return
  }

  Start-Process -FilePath 'wscript.exe' -ArgumentList "//B `"$VbsPath`"" -WindowStyle Hidden

  $ready = $false
  for ($i = 0; $i -lt 16; $i++) {
    Start-Sleep -Milliseconds 500
    if (Test-HubHealth) {
      $ready = $true
      break
    }
  }

  if ($ready) {
    Write-Host '[Gemini Office] 静默后台服务启动成功！(https://localhost:3443)' -ForegroundColor Green
    Write-Host "[Gemini Office] 日志文件: $LogFile" -ForegroundColor Gray
  } else {
    Write-Host '[Gemini Office] 后台服务未能按预期响应，请检查日志：' -ForegroundColor Red
    if (Test-Path $LogFile) {
      Get-Content $LogFile -Tail 25
    }
    exit 1
  }
}

switch ($Action) {
  'Install' {
    Write-Host '=== 配置 Gemini Office 无黑框开机自启动服务 ===' -ForegroundColor Cyan
    Stop-HubService
    $cmdValue = "wscript.exe //B `"$VbsPath`""
    Set-ItemProperty -Path $RunKeyPath -Name $RunValueName -Value $cmdValue
    Write-Host '[Gemini Office] 已写入当前用户开机自启动项（可在 任务管理器 -> 启动应用 中管理）。' -ForegroundColor Green
    Start-HubService
  }
  'Uninstall' {
    Stop-HubService
    if (Get-ItemProperty -Path $RunKeyPath -Name $RunValueName -ErrorAction SilentlyContinue) {
      Remove-ItemProperty -Path $RunKeyPath -Name $RunValueName -ErrorAction SilentlyContinue
      Write-Host '[Gemini Office] 已移除开机自启动项并停止后台服务。' -ForegroundColor Green
    } else {
      Write-Host '[Gemini Office] 未检测到开机自启动项（后台服务已停止）。' -ForegroundColor Yellow
    }
  }
  'Start' {
    Start-HubService
  }
  'Stop' {
    Stop-HubService
    Write-Host '[Gemini Office] 后台服务已停止。' -ForegroundColor Green
  }
  'Restart' {
    Stop-HubService
    Start-HubService
  }
  'Status' {
    $autoItem = Get-ItemProperty -Path $RunKeyPath -Name $RunValueName -ErrorAction SilentlyContinue
    $healthy = Test-HubHealth
    $procs = @(Get-HubNodeProcesses)
    $bubbleProcs = @(Get-Process -Name 'GeminiOfficeBubble' -ErrorAction SilentlyContinue)
    $pdfSidebarProcs = @(Get-Process -Name 'GeminiPdfSidebar' -ErrorAction SilentlyContinue)
    Write-Host '=== Gemini Office 后台服务状态 ===' -ForegroundColor Cyan
    Write-Host ("  开机自启动: " + ($(if ($autoItem) { '已启用' } else { '未启用' })))
    Write-Host ("  服务健康状态: " + ($(if ($healthy) { '运行中 (https://localhost:3443)' } else { '未运行' })))
    Write-Host ("  后台进程数: " + $procs.Count)
    Write-Host ("  悬浮气泡伴侣: " + ($(if ($bubbleProcs.Count -gt 0) { "运行中 (PID $($bubbleProcs[0].Id))" } else { '未运行' })))
    Write-Host ("  PDF 侧边栏伴侣: " + ($(if ($pdfSidebarProcs.Count -gt 0) { "运行中 (PID $($pdfSidebarProcs[0].Id))" } else { '未运行' })))
    Write-Host ("  日志文件: " + $LogFile)
  }
}
