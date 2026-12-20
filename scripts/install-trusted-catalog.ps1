param(
  [ValidateSet('Install', 'Uninstall', 'Status')]
  [string]$Action = 'Install',
  [switch]$KeepDeveloperRegistration
)

$ErrorActionPreference = 'Stop'
$RootDir = Split-Path -Parent $PSScriptRoot
$CatalogDir = Join-Path $RootDir 'manifests\catalog'
$CatalogManifest = Join-Path $CatalogDir 'manifest.all.xml'
$SourceManifest = Join-Path $RootDir 'manifests\manifest.all.xml'

$ShareName = 'GeminiOfficeCatalog'
$UncUrl = "\\$env:COMPUTERNAME\$ShareName"
$CatalogGuid = '{A7F82B30-4C9D-4E5B-9F11-88A6C0DECA7A}'
$AddinId = 'a7f82b30-4c9d-4e5b-9f11-88a6c0de0001'
$TrustedCatalogsRoot = 'HKCU:\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs'
$CatalogRegPath = Join-Path $TrustedCatalogsRoot $CatalogGuid
$DeveloperRegPath = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'

function Test-IsAdmin {
  $id = [Security.Principal.WindowsIdentity]::GetCurrent()
  $principal = New-Object Security.Principal.WindowsPrincipal($id)
  return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Ensure-CatalogManifest {
  if (-not (Test-Path $SourceManifest)) {
    throw "未找到 $SourceManifest，请先运行 npm run manifests:generate"
  }
  New-Item -ItemType Directory -Path $CatalogDir -Force | Out-Null
  Copy-Item -Path $SourceManifest -Destination $CatalogManifest -Force
}

function Invoke-ElevatedShareCommand {
  param([string]$CmdArgs)
  if (Test-IsAdmin) {
    $proc = Start-Process -FilePath 'net.exe' -ArgumentList $CmdArgs -NoNewWindow -Wait -PassThru
    return $proc.ExitCode
  }
  Write-Host '[Gemini Office] 正在请求管理员权限以配置本机只读共享目录（请在系统 UAC 弹窗点击「是」）...' -ForegroundColor Yellow
  $proc = Start-Process -FilePath 'net.exe' -ArgumentList $CmdArgs -Verb RunAs -WindowStyle Hidden -Wait -PassThru
  return $proc.ExitCode
}

function Test-ShareExists {
  $out = & net.exe share 2>$null
  return ($out -match ("^" + [regex]::Escape($ShareName) + "\s"))
}

switch ($Action) {
  'Status' {
    $shareOk = Test-ShareExists
    $uncReadOk = $shareOk -and (Test-Path (Join-Path $UncUrl 'manifest.all.xml'))
    $regItem = Get-ItemProperty -Path $CatalogRegPath -ErrorAction SilentlyContinue
    $devItem = Get-ItemProperty -Path $DeveloperRegPath -Name $AddinId -ErrorAction SilentlyContinue
    Write-Host '=== Gemini Office 受信任共享文件夹目录状态 ===' -ForegroundColor Cyan
    Write-Host "  本地目录: $CatalogDir"
    Write-Host "  共享路径: $UncUrl"
    Write-Host ("  SMB 共享: " + ($(if ($shareOk) { '已创建' } else { '未创建' })))
    Write-Host ("  UNC 可读: " + ($(if ($uncReadOk) { '正常' } else { '不可访问' })))
    Write-Host ("  受信任目录注册表: " + ($(if ($regItem) { "$($regItem.Url) (Flags=$($regItem.Flags))" } else { '未注册' })))
    Write-Host ("  旧开发人员加载项项: " + ($(if ($devItem) { '仍存在' } else { '已清理' })))
    exit 0
  }

  'Uninstall' {
    if (Test-Path $CatalogRegPath) {
      Remove-Item -Path $CatalogRegPath -Recurse -Force
      Write-Host "[Gemini Office] 已移除受信任目录注册表项: $CatalogRegPath" -ForegroundColor Yellow
    }
    if (Test-ShareExists) {
      $code = Invoke-ElevatedShareCommand "share $ShareName /DELETE /YES"
      if ($code -eq 0) {
        Write-Host "[Gemini Office] 已删除本机共享目录: $UncUrl" -ForegroundColor Green
      } else {
        Write-Host "[Gemini Office] 删除共享目录失败 (exit=$code)，可手动执行: net share $ShareName /DELETE" -ForegroundColor Yellow
      }
    }
    Write-Host '[Gemini Office] 卸载完成。如需恢复开发人员加载项，可运行 npm run register:all。' -ForegroundColor Green
    exit 0
  }

  'Install' {
    Write-Host '=== 配置 Gemini Office 本地受信任共享文件夹目录 (Trusted Catalog) ===' -ForegroundColor Cyan
    Ensure-CatalogManifest

    if (Test-ShareExists) {
      Write-Host "[1/3] 已检测到共享名 $ShareName，先重建以确保指向最新目录..." -ForegroundColor Yellow
      [void](Invoke-ElevatedShareCommand "share $ShareName /DELETE /YES")
    } else {
      Write-Host "[1/3] 创建本机只读共享目录 $UncUrl -> $CatalogDir ..." -ForegroundColor Yellow
    }

    $createArgs = "share $ShareName=`"$CatalogDir`" /GRANT:`"$env:USERNAME`",READ /REMARK:`"Gemini Office Trusted Add-in Catalog`""
    $exitCode = Invoke-ElevatedShareCommand $createArgs
    if ($exitCode -ne 0) {
      throw "创建共享目录失败 (exit=$exitCode)。请以管理员身份运行 PowerShell 后重试。"
    }

    if (-not (Test-Path (Join-Path $UncUrl 'manifest.all.xml'))) {
      throw "共享目录已创建，但无法通过 $UncUrl 访问 manifest.all.xml，请检查 Windows 文件共享设置。"
    }

    Write-Host "[2/3] 写入 Office 受信任的加载项目录注册表 (Show in Menu = 1)..." -ForegroundColor Yellow
    New-Item -Path $CatalogRegPath -Force | Out-Null
    Set-ItemProperty -Path $CatalogRegPath -Name 'Id' -Value $CatalogGuid -Type String
    Set-ItemProperty -Path $CatalogRegPath -Name 'Url' -Value $UncUrl -Type String
    Set-ItemProperty -Path $CatalogRegPath -Name 'Flags' -Value 1 -Type DWord

    if (-not $KeepDeveloperRegistration) {
      Write-Host '[3/3] 清理旧的 WEF\Developer 开发人员加载项注册（避免重复冲突）...' -ForegroundColor Yellow
      if (Get-ItemProperty -Path $DeveloperRegPath -Name $AddinId -ErrorAction SilentlyContinue) {
        Remove-ItemProperty -Path $DeveloperRegPath -Name $AddinId -ErrorAction SilentlyContinue
      }
    }

    Write-Host ''
    Write-Host '配置完成！接下来请按以下 2 步操作一次：' -ForegroundColor Green
    Write-Host '  1. 完全关闭并重新打开 Word（或 Excel / PowerPoint）' -ForegroundColor White
    Write-Host '  2. 点击「开始」->「加载项」->「更多加载项」-> 切到「共享文件夹」-> 选中「Gemini Office」点「添加」' -ForegroundColor White
    Write-Host ''
    Write-Host "  受信任共享目录: $UncUrl" -ForegroundColor Gray
    Write-Host '  如需撤销恢复原状，可运行: .\scripts\install-trusted-catalog.ps1 -Action Uninstall' -ForegroundColor Gray
  }
}
