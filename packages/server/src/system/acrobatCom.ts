import { execFile } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';

export interface AcrobatActiveDocResult {
  ok: boolean;
  unsupported?: boolean;
  acrobatRunning: boolean;
  hasActiveDoc: boolean;
  title?: string;
  fileName?: string;
  filePath?: string;
  pageCount?: number;
  currentPage?: number;
  dirty?: boolean;
  openDocCount?: number;
  error?: string;
}

export interface AcrobatNavigateRequest {
  filePath?: string;
  page: number;
  searchText?: string;
}

export interface AcrobatNavigateResult {
  ok: boolean;
  unsupported?: boolean;
  page?: number;
  foundSearch?: boolean;
  error?: string;
}

export interface AcrobatReloadCloseResult {
  ok: boolean;
  unsupported?: boolean;
  wasOpen: boolean;
  savedPage?: number;
  filePath?: string;
  savedDirty?: boolean;
  error?: string;
}

export interface AcrobatReloadOpenResult {
  ok: boolean;
  unsupported?: boolean;
  page?: number;
  error?: string;
}

/**
 * Converts an Adobe Acrobat device-independent path (DI path) into a Windows filesystem path.
 * Examples:
 * - "/D/OneDrive/doc.pdf" -> "D:\\OneDrive\\doc.pdf"
 * - "/c/Users/foo/a b.pdf" -> "C:\\Users\\foo\\a b.pdf"
 * - "//server/share/dir/a.pdf" -> "\\\\server\\share\\dir\\a.pdf"
 * - "D:\\already\\windows.pdf" -> "D:\\already\\windows.pdf"
 */
export function acrobatDiPathToWindowsPath(diPath: string): string {
  const raw = String(diPath || '').trim();
  if (!raw) return '';

  // Already a Windows drive path
  if (/^[a-zA-Z]:[\\/]/.test(raw)) {
    return path.win32.normalize(raw.replace(/\//g, '\\'));
  }

  // Already a Windows UNC path
  if (raw.startsWith('\\\\')) {
    return path.win32.normalize(raw);
  }

  // Acrobat UNC DI path: //server/share/...
  if (raw.startsWith('//')) {
    const cleaned = raw.slice(2).replace(/\//g, '\\');
    return `\\\\${cleaned}`;
  }

  // Acrobat drive DI path: /C/Users/... or /D/OneDrive/...
  const driveMatch = /^\/([a-zA-Z])(?:\/(.*))?$/.exec(raw);
  if (driveMatch) {
    const drive = driveMatch[1]!.toUpperCase();
    const rest = (driveMatch[2] || '').replace(/\//g, '\\');
    return rest ? `${drive}:\\${rest}` : `${drive}:\\`;
  }

  return raw;
}

/**
 * Converts a Windows filesystem path into an Adobe Acrobat device-independent path (DI path).
 * Examples:
 * - "D:\\OneDrive\\doc.pdf" -> "/D/OneDrive/doc.pdf"
 * - "\\\\server\\share\\dir\\a.pdf" -> "//server/share/dir/a.pdf"
 */
export function windowsPathToAcrobatDiPath(winPath: string): string {
  const raw = String(winPath || '').trim();
  if (!raw) return '';

  if (/^\/[a-zA-Z](\/|$)/.test(raw) || raw.startsWith('//')) {
    return raw.replace(/\\/g, '/');
  }

  if (raw.startsWith('\\\\')) {
    return `//${raw.slice(2).replace(/\\/g, '/')}`;
  }

  const driveMatch = /^([a-zA-Z]):[\\/]?(.*)$/.exec(raw);
  if (driveMatch) {
    const drive = driveMatch[1]!.toUpperCase();
    const rest = (driveMatch[2] || '').replace(/\\/g, '/');
    return rest ? `/${drive}/${rest}` : `/${drive}`;
  }

  return raw.replace(/\\/g, '/');
}

function normalizeWinKey(filePath: string): string {
  const resolved = path.resolve(filePath);
  return process.platform === 'win32' ? resolved.toLowerCase() : resolved;
}

function runPowerShellJson<T>(
  script: string,
  payload: unknown,
  timeoutMs = 15_000,
): Promise<{ ok: true; data: T } | { ok: false; error: string }> {
  const encodedPayload = Buffer.from(JSON.stringify(payload ?? {}), 'utf8').toString('base64');
  const fullScript = [
    "$ErrorActionPreference = 'Stop'",
    '[Console]::OutputEncoding = [System.Text.Encoding]::UTF8',
    'try { Add-Type -AssemblyName Microsoft.VisualBasic -ErrorAction SilentlyContinue } catch {}',
    `$reqJson = [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('${encodedPayload}'))`,
    '$req = $reqJson | ConvertFrom-Json',
    script,
  ].join('\n');

  const encodedCmd = Buffer.from(fullScript, 'utf16le').toString('base64');
  return new Promise((resolve) => {
    execFile(
      'powershell.exe',
      ['-NoProfile', '-NonInteractive', '-STA', '-EncodedCommand', encodedCmd],
      {
        encoding: 'utf8',
        windowsHide: true,
        timeout: timeoutMs,
        maxBuffer: 4 * 1024 * 1024,
      },
      (err, stdout, stderr) => {
        const trimmed = (stdout || '').trim();
        const lines = trimmed ? trimmed.split(/\r?\n/) : [];
        const lastLine = lines.length > 0 ? lines[lines.length - 1]!.trim() : '';
        if (lastLine.startsWith('{') && lastLine.endsWith('}')) {
          try {
            const parsed = JSON.parse(lastLine) as T;
            resolve({ ok: true, data: parsed });
            return;
          } catch {
            // fall through to error handling
          }
        }
        if (err) {
          resolve({
            ok: false,
            error: (stderr || trimmed || err.message || 'PowerShell Acrobat COM 调用失败').trim(),
          });
          return;
        }
        resolve({
          ok: false,
          error: (trimmed || stderr || 'Acrobat COM 返回了空结果').trim(),
        });
      },
    );
  });
}

const PS_COMMON_HELPERS = `
function Convert-AcroDiToWin([string]$p) {
  if ([string]::IsNullOrWhiteSpace($p)) { return '' }
  $t = $p.Trim()
  if ($t -match '^[a-zA-Z]:[\\\\/]') { return $t.Replace('/', '\\') }
  if ($t.StartsWith('\\\\')) { return $t }
  if ($t.StartsWith('//')) { return '\\\\' + $t.Substring(2).Replace('/', '\\') }
  if ($t -match '^/([a-zA-Z])(?:/(.*))?$') {
    $drv = $Matches[1].ToUpperInvariant()
    $rest = if ($Matches[2]) { $Matches[2].Replace('/', '\\') } else { '' }
    if ($rest) { return $drv + ':\\' + $rest }
    return $drv + ':\\'
  }
  return $t
}

function Get-AcroJsProp($js, [string]$name) {
  if ($null -eq $js) { return $null }
  try {
    return [Microsoft.VisualBasic.Interaction]::CallByName($js, $name, [Microsoft.VisualBasic.CallType]::Get, $null)
  } catch {
    return $null
  }
}

function Resolve-PathFallback([string]$fileName) {
  if ([string]::IsNullOrWhiteSpace($fileName)) { return '' }
  $targetLeaf = $fileName.Trim()
  # 1. Inspect Acrobat command lines
  try {
    $procs = Get-CimInstance Win32_Process -Filter "Name='Acrobat.exe' OR Name='AcroRd32.exe'" -ErrorAction SilentlyContinue
    foreach ($proc in $procs) {
      $cmd = [string]$proc.CommandLine
      if (-not $cmd) { continue }
      $matches = [regex]::Matches($cmd, '"([^"]+\\.pdf)"', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
      foreach ($m in $matches) {
        $cand = $m.Groups[1].Value
        if ($cand -and (Test-Path -LiteralPath $cand)) {
          $leaf = [System.IO.Path]::GetFileName($cand)
          if ($leaf.Equals($targetLeaf, [System.StringComparison]::OrdinalIgnoreCase)) {
            return $cand
          }
        }
      }
    }
  } catch {}

  # 2. Inspect Acrobat DC recent files MRU in registry
  try {
    $mruKey = 'HKCU:\\Software\\Adobe\\Adobe Acrobat\\DC\\AVGeneral\\cRecentFiles'
    if (Test-Path $mruKey) {
      foreach ($sub in (Get-ChildItem $mruKey -ErrorAction SilentlyContinue)) {
        try {
          $di = [string](Get-ItemProperty $sub.PSPath -ErrorAction SilentlyContinue).tDIText
          $win = Convert-AcroDiToWin $di
          if ($win -and (Test-Path -LiteralPath $win)) {
            $leaf = [System.IO.Path]::GetFileName($win)
            if ($leaf.Equals($targetLeaf, [System.StringComparison]::OrdinalIgnoreCase)) {
              return $win
            }
          }
        } catch {}
      }
    }
  } catch {}
  return ''
}

function Normalize-PathCmp([string]$p) {
  if ([string]::IsNullOrWhiteSpace($p)) { return '' }
  try {
    return [System.IO.Path]::GetFullPath($p).TrimEnd('\\').ToLowerInvariant()
  } catch {
    return $p.Trim().Replace('/', '\\').TrimEnd('\\').ToLowerInvariant()
  }
}

function Release-ComObj($obj) {
  if ($null -ne $obj) {
    try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) } catch {}
  }
}

function Test-AcrobatHasVisibleWindow {
  $procs = @(Get-Process -Name 'Acrobat','AcroRd32' -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne [IntPtr]::Zero })
  return ($procs.Count -gt 0)
}

function Find-AcroAvDocByPath($acroApp, [string]$targetWinPath) {
  $targetNorm = Normalize-PathCmp $targetWinPath
  $targetLeaf = try { [System.IO.Path]::GetFileName($targetWinPath) } catch { '' }
  $count = 0
  try { $count = [int]$acroApp.GetNumAVDocs() } catch { $count = 0 }
  $leafFallback = $null
  for ($i = 0; $i -lt $count; $i++) {
    $av = $null
    try { $av = $acroApp.GetAVDoc($i) } catch { $av = $null }
    if ($null -eq $av) { continue }
    $pd = $null
    try { $pd = $av.GetPDDoc() } catch { $pd = $null }
    if ($null -eq $pd) {
      Release-ComObj $av
      continue
    }
    $js = $null
    try { $js = $pd.GetJSObject() } catch { $js = $null }
    $diPath = [string](Get-AcroJsProp $js 'path')
    $winPath = Convert-AcroDiToWin $diPath
    $fn = ''
    try { $fn = [string]$pd.GetFileName() } catch { $fn = '' }
    if (-not $winPath -and $fn) { $winPath = Resolve-PathFallback $fn }
    if ($targetNorm -and $winPath -and ((Normalize-PathCmp $winPath) -eq $targetNorm)) {
      if ($null -ne $leafFallback) {
        Release-ComObj $leafFallback.js
        Release-ComObj $leafFallback.pd
        Release-ComObj $leafFallback.av
      }
      return @{ av = $av; pd = $pd; js = $js; winPath = $winPath }
    }
    if (-not $leafFallback -and $targetLeaf -and $fn -and $fn.Equals($targetLeaf, [System.StringComparison]::OrdinalIgnoreCase)) {
      $leafFallback = @{ av = $av; pd = $pd; js = $js; winPath = $winPath }
    } else {
      Release-ComObj $js
      Release-ComObj $pd
      Release-ComObj $av
    }
  }
  return $leafFallback
}
`;

export async function getActiveAcrobatDoc(): Promise<AcrobatActiveDocResult> {
  if (process.platform !== 'win32') {
    return {
      ok: true,
      unsupported: true,
      acrobatRunning: false,
      hasActiveDoc: false,
    };
  }

  const script = `${PS_COMMON_HELPERS}
if (-not (Test-AcrobatHasVisibleWindow)) {
  Write-Output (@{ ok = $true; acrobatRunning = $false; hasActiveDoc = $false } | ConvertTo-Json -Compress)
  exit 0
}
$acroApp = $null
$av = $null
$pd = $null
$pv = $null
$js = $null
try {
  $acroApp = New-Object -ComObject AcroExch.App
  $openCount = 0
  try { $openCount = [int]$acroApp.GetNumAVDocs() } catch { $openCount = 0 }
  $av = $acroApp.GetActiveDoc()
  if ($null -eq $av) {
    Write-Output (@{ ok = $true; acrobatRunning = $true; hasActiveDoc = $false; openDocCount = $openCount } | ConvertTo-Json -Compress)
    exit 0
  }
  $pd = $av.GetPDDoc()
  try { $pv = $av.GetAVPageView() } catch { $pv = $null }
  if ($null -ne $pd) {
    try { $js = $pd.GetJSObject() } catch { $js = $null }
  }
  $title = ''
  try { $title = [string]$av.GetTitle() } catch {}
  $fileName = ''
  if ($null -ne $pd) {
    try { $fileName = [string]$pd.GetFileName() } catch {}
  }
  $jsFileName = [string](Get-AcroJsProp $js 'documentFileName')
  if (-not $fileName -and $jsFileName) { $fileName = $jsFileName }
  $diPath = [string](Get-AcroJsProp $js 'path')
  $winPath = Convert-AcroDiToWin $diPath
  if (-not $winPath -and $fileName) {
    $winPath = Resolve-PathFallback $fileName
  }
  $pageCount = 0
  if ($null -ne $pd) {
    try { $pageCount = [int]$pd.GetNumPages() } catch {}
  }
  $jsNumPages = Get-AcroJsProp $js 'numPages'
  if ($pageCount -le 0 -and $null -ne $jsNumPages) {
    try { $pageCount = [int]$jsNumPages } catch {}
  }
  $currentPage0 = 0
  $jsPage = Get-AcroJsProp $js 'pageNum'
  if ($null -ne $jsPage) {
    try { $currentPage0 = [int]$jsPage } catch {}
  } elseif ($null -ne $pv) {
    try { $currentPage0 = [int]$pv.GetPageNum() } catch {}
  }
  $dirty = $false
  $jsDirty = Get-AcroJsProp $js 'dirty'
  if ($null -ne $jsDirty) {
    try { $dirty = [bool]$jsDirty } catch {}
  }
  Write-Output (@{
    ok = $true
    acrobatRunning = $true
    hasActiveDoc = $true
    title = $title
    fileName = $fileName
    filePath = $winPath
    pageCount = $pageCount
    currentPage = ($currentPage0 + 1)
    dirty = $dirty
    openDocCount = $openCount
  } | ConvertTo-Json -Compress)
} catch {
  Write-Output (@{
    ok = $false
    acrobatRunning = $true
    hasActiveDoc = $false
    error = $_.Exception.Message
  } | ConvertTo-Json -Compress)
} finally {
  Release-ComObj $pv
  Release-ComObj $js
  Release-ComObj $pd
  Release-ComObj $av
  Release-ComObj $acroApp
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}`;

  const res = await runPowerShellJson<AcrobatActiveDocResult>(script, {}, 10_000);
  if (!res.ok) {
    return {
      ok: false,
      acrobatRunning: false,
      hasActiveDoc: false,
      error: res.error,
    };
  }
  const data = res.data;
  if (data.filePath) {
    data.filePath = acrobatDiPathToWindowsPath(data.filePath);
  }
  return data;
}

export async function navigateAcrobatPage(
  req: AcrobatNavigateRequest,
): Promise<AcrobatNavigateResult> {
  if (process.platform !== 'win32') {
    return {
      ok: false,
      unsupported: true,
      error: 'Acrobat COM 页面跳转仅支持 Windows 桌面版',
    };
  }

  const targetPage = Math.max(1, Math.floor(Number(req.page) || 1));
  const script = `${PS_COMMON_HELPERS}
if (-not (Test-AcrobatHasVisibleWindow)) {
  Write-Output (@{ ok = $false; error = 'Adobe Acrobat 当前未运行' } | ConvertTo-Json -Compress)
  exit 0
}
$acroApp = $null
$av = $null
$pd = $null
$pv = $null
$js = $null
try {
  $acroApp = New-Object -ComObject AcroExch.App
  $targetPath = [string]$req.filePath
  if ($targetPath) {
    $found = Find-AcroAvDocByPath $acroApp $targetPath
    if ($null -ne $found) {
      $av = $found.av
      $pd = $found.pd
      $js = $found.js
    }
  }
  if ($null -eq $av) {
    $av = $acroApp.GetActiveDoc()
    if ($null -ne $av) { $pd = $av.GetPDDoc() }
  }
  if ($null -eq $av) {
    Write-Output (@{ ok = $false; error = 'Adobe Acrobat 当前没有打开的 PDF 文档' } | ConvertTo-Json -Compress)
    exit 0
  }
  $maxPages = 1
  if ($null -ne $pd) {
    try { $maxPages = [Math]::Max(1, [int]$pd.GetNumPages()) } catch {}
  }
  $page0 = [Math]::Min($maxPages - 1, [Math]::Max(0, ([int]$req.page) - 1))
  try { $av.BringToFront() | Out-Null } catch {}
  $pv = $av.GetAVPageView()
  if ($null -ne $pv) {
    $pv.GoTo($page0) | Out-Null
  }
  $foundSearch = $false
  $search = [string]$req.searchText
  if (-not [string]::IsNullOrWhiteSpace($search) -and $search.Trim().Length -ge 2) {
    $q = $search.Trim()
    if ($q.Length -gt 80) { $q = $q.Substring(0, 80) }
    try {
      $hit = $av.FindText($q, $false, $false, $true)
      if ($hit) {
        $foundSearch = $true
        $afterPage = if ($null -ne $pv) { [int]$pv.GetPageNum() } else { $page0 }
        if ($afterPage -ne $page0 -and $null -ne $pv) {
          # Guard against FindText drifting to a different page
          $pv.GoTo($page0) | Out-Null
          $foundSearch = $false
        }
      } else {
        if ($null -ne $pv) { $pv.GoTo($page0) | Out-Null }
      }
    } catch {
      if ($null -ne $pv) { $pv.GoTo($page0) | Out-Null }
    }
  }
  Write-Output (@{
    ok = $true
    page = ($page0 + 1)
    foundSearch = $foundSearch
  } | ConvertTo-Json -Compress)
} catch {
  Write-Output (@{ ok = $false; error = $_.Exception.Message } | ConvertTo-Json -Compress)
} finally {
  Release-ComObj $pv
  Release-ComObj $js
  Release-ComObj $pd
  Release-ComObj $av
  Release-ComObj $acroApp
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}`;

  const res = await runPowerShellJson<AcrobatNavigateResult>(
    script,
    {
      filePath: req.filePath || '',
      page: targetPage,
      searchText: req.searchText || '',
    },
    10_000,
  );
  if (!res.ok) {
    return { ok: false, error: res.error };
  }
  return res.data;
}

async function saveAndCloseAcrobatDoc(filePath: string): Promise<AcrobatReloadCloseResult> {
  if (process.platform !== 'win32') {
    return { ok: true, unsupported: true, wasOpen: false };
  }
  const script = `${PS_COMMON_HELPERS}
if (-not (Test-AcrobatHasVisibleWindow)) {
  Write-Output (@{ ok = $true; wasOpen = $false } | ConvertTo-Json -Compress)
  exit 0
}
$acroApp = $null
$av = $null
$pd = $null
$pv = $null
$js = $null
try {
  $acroApp = New-Object -ComObject AcroExch.App
  $targetPath = [string]$req.filePath
  $found = Find-AcroAvDocByPath $acroApp $targetPath
  if ($null -eq $found) {
    Write-Output (@{ ok = $true; wasOpen = $false } | ConvertTo-Json -Compress)
    exit 0
  }
  $av = $found.av
  $pd = $found.pd
  $js = $found.js
  $resolvedPath = if ($found.winPath) { $found.winPath } else { $targetPath }
  $savedPage = 0
  $jsPage = Get-AcroJsProp $js 'pageNum'
  if ($null -ne $jsPage) {
    try { $savedPage = [int]$jsPage } catch {}
  } else {
    try {
      $pv = $av.GetAVPageView()
      if ($null -ne $pv) { $savedPage = [int]$pv.GetPageNum() }
    } catch {}
  }
  $dirty = $false
  $jsDirty = Get-AcroJsProp $js 'dirty'
  if ($null -ne $jsDirty) {
    try { $dirty = [bool]$jsDirty } catch {}
  }
  $savedDirty = $false
  if ($dirty -and $null -ne $pd -and $resolvedPath) {
    try {
      # PDSaveFull = 1
      $savedDirty = [bool]$pd.Save(1, $resolvedPath)
    } catch {
      $savedDirty = $false
    }
  }
  # Close(1) = close without prompting save dialog
  $av.Close(1) | Out-Null
  Write-Output (@{
    ok = $true
    wasOpen = $true
    savedPage = $savedPage
    filePath = $resolvedPath
    savedDirty = $savedDirty
  } | ConvertTo-Json -Compress)
} catch {
  Write-Output (@{ ok = $false; wasOpen = $false; error = $_.Exception.Message } | ConvertTo-Json -Compress)
} finally {
  Release-ComObj $pv
  Release-ComObj $js
  Release-ComObj $pd
  Release-ComObj $av
  Release-ComObj $acroApp
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}`;

  const res = await runPowerShellJson<AcrobatReloadCloseResult>(script, { filePath }, 12_000);
  if (!res.ok) {
    return { ok: false, wasOpen: false, error: res.error };
  }
  return res.data;
}

async function reopenAcrobatDoc(
  filePath: string,
  page0 = 0,
): Promise<AcrobatReloadOpenResult> {
  if (process.platform !== 'win32') {
    return { ok: true, unsupported: true };
  }
  const script = `${PS_COMMON_HELPERS}
$targetPath = [string]$req.filePath
if (-not (Test-AcrobatHasVisibleWindow)) {
  if ($targetPath -and (Test-Path -LiteralPath $targetPath)) {
    try {
      Start-Process -FilePath $targetPath
      Write-Output (@{ ok = $true; page = ([int]$req.page0 + 1) } | ConvertTo-Json -Compress)
      exit 0
    } catch {}
  }
  Write-Output (@{ ok = $true } | ConvertTo-Json -Compress)
  exit 0
}
$acroApp = $null
$av = $null
$pd = $null
$pv = $null
try {
  $acroApp = New-Object -ComObject AcroExch.App
  $av = New-Object -ComObject AcroExch.AVDoc
  $opened = [bool]$av.Open($targetPath, '')
  if (-not $opened) {
    Write-Output (@{ ok = $false; error = '无法在 Adobe Acrobat 中重新打开该 PDF' } | ConvertTo-Json -Compress)
    exit 0
  }
  $pd = $av.GetPDDoc()
  $maxPages = 1
  if ($null -ne $pd) {
    try { $maxPages = [Math]::Max(1, [int]$pd.GetNumPages()) } catch {}
  }
  $clamped = [Math]::Min($maxPages - 1, [Math]::Max(0, [int]$req.page0))
  try { $acroApp.Show() | Out-Null } catch {}
  try { $av.BringToFront() | Out-Null } catch {}
  $pv = $av.GetAVPageView()
  if ($null -ne $pv) {
    $pv.GoTo($clamped) | Out-Null
  }
  Write-Output (@{ ok = $true; page = ($clamped + 1) } | ConvertTo-Json -Compress)
} catch {
  Write-Output (@{ ok = $false; error = $_.Exception.Message } | ConvertTo-Json -Compress)
} finally {
  Release-ComObj $pv
  Release-ComObj $pd
  Release-ComObj $av
  Release-ComObj $acroApp
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}`;

  const res = await runPowerShellJson<AcrobatReloadOpenResult>(
    script,
    { filePath, page0: Math.max(0, Math.floor(page0)) },
    15_000,
  );
  if (!res.ok) {
    return { ok: false, error: res.error };
  }
  return res.data;
}

function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

async function waitForFileWritable(filePath: string, maxWaitMs = 2500): Promise<boolean> {
  const deadline = Date.now() + maxWaitMs;
  while (Date.now() <= deadline) {
    try {
      const fd = fs.openSync(filePath, 'r+');
      fs.closeSync(fd);
      return true;
    } catch {
      await sleep(100);
    }
  }
  return false;
}

/**
 * Atomically replaces targetPath with tmpPath, retrying transient OneDrive/Windows locks.
 */
export async function replaceFileAtomicWithRetry(
  tmpPath: string,
  targetPath: string,
  maxRetries = 6,
  delayMs = 120,
): Promise<void> {
  let lastErr: unknown;
  for (let attempt = 0; attempt <= maxRetries; attempt++) {
    try {
      fs.renameSync(tmpPath, targetPath);
      return;
    } catch (err) {
      lastErr = err;
      const code = (err as NodeJS.ErrnoException)?.code;
      if (code === 'EXDEV') {
        fs.copyFileSync(tmpPath, targetPath);
        try {
          fs.unlinkSync(tmpPath);
        } catch {
          // ignore
        }
        return;
      }
      if (
        (code === 'EBUSY' || code === 'EACCES' || code === 'EPERM') &&
        attempt < maxRetries
      ) {
        await sleep(delayMs);
        continue;
      }
      if (attempt < maxRetries && code === 'EEXIST') {
        try {
          fs.unlinkSync(targetPath);
        } catch {
          // ignore
        }
        await sleep(delayMs);
        continue;
      }
      throw err;
    }
  }
  throw lastErr;
}

const fileMutexes = new Map<string, Promise<void>>();

/**
 * Serializes mutations per PDF path and safely closes/reopens the file inside Adobe Acrobat
 * so Windows file locks and OneDrive sync races never corrupt the document.
 */
export async function withAcrobatReloadLock<T extends object>(
  filePath: string,
  mutateFn: () => Promise<T>,
): Promise<T & { reloaded: boolean; reopenedPage?: number }> {
  const key = normalizeWinKey(filePath);
  const prev = fileMutexes.get(key) || Promise.resolve();
  let release!: () => void;
  const gate = new Promise<void>((resolve) => {
    release = resolve;
  });
  fileMutexes.set(
    key,
    prev.then(() => gate, () => gate),
  );

  await prev.catch(() => {});
  let closedState: AcrobatReloadCloseResult = { ok: true, wasOpen: false };
  try {
    closedState = await saveAndCloseAcrobatDoc(filePath);
    if (!closedState.ok) {
      throw new Error(closedState.error || '无法安全关闭 Acrobat 中打开的文档');
    }
    if (closedState.wasOpen) {
      await waitForFileWritable(filePath, 2500);
    }

    const result = await mutateFn();
    let reloaded = false;
    let reopenedPage: number | undefined;
    if (closedState.wasOpen) {
      const targetPath = closedState.filePath || filePath;
      const openRes = await reopenAcrobatDoc(targetPath, closedState.savedPage || 0);
      if (openRes.ok) {
        reloaded = true;
        reopenedPage = openRes.page;
      }
    }
    return { ...result, reloaded, reopenedPage };
  } catch (err) {
    if (closedState.wasOpen) {
      try {
        await reopenAcrobatDoc(closedState.filePath || filePath, closedState.savedPage || 0);
      } catch {
        // preserve original mutation error
      }
    }
    throw err;
  } finally {
    release();
    if (fileMutexes.get(key) === gate) {
      fileMutexes.delete(key);
    }
  }
}
