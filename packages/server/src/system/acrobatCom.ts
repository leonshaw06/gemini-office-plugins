import { execFile } from 'node:child_process';
import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { loadConfig } from '../config/store.js';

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
  openFileNames?: string[];
  openFilePaths?: string[];
  error?: string;
}

export interface AcrobatNavigateRequest {
  filePath?: string;
  page: number;
  searchText?: string;
  scrollTo?: { x: number; y: number };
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
  savedZoomType?: number;
  savedZoom?: number;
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

export interface AcrobatAnnotSpec {
  type: string;
  page: number;
  rect: number[];
  quads?: number[][];
  strokeColor?: [string, number, number, number];
  fillColor?: [string, number, number, number];
  textSize?: number;
  noteIcon?: string;
  author?: string;
  subject?: string;
  contents?: string;
  name?: string;
}

export interface AcrobatLiveApplyResult {
  ok: boolean;
  unsupported?: boolean;
  notOpen?: boolean;
  appliedCount?: number;
  names?: string[];
  saved?: boolean;
  error?: string;
}

export interface AcrobatLiveRemoveResult {
  ok: boolean;
  unsupported?: boolean;
  notOpen?: boolean;
  removedCount?: number;
  saved?: boolean;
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

export function runPowerShellJson<T>(
  script: string,
  payload: unknown,
  timeoutMs = 15_000,
): Promise<{ ok: true; data: T } | { ok: false; error: string }> {
  const token = `${Date.now()}_${process.pid}_${crypto.randomBytes(6).toString('hex')}`;
  const tmpDir = os.tmpdir();
  const payloadPath = path.join(tmpDir, `gemini-acro-req-${token}.json`);
  const scriptPath = path.join(tmpDir, `gemini-acro-cmd-${token}.ps1`);
  const cleanup = () => {
    try {
      fs.unlinkSync(payloadPath);
    } catch {
      // ignore
    }
    try {
      fs.unlinkSync(scriptPath);
    } catch {
      // ignore
    }
  };

  try {
    fs.writeFileSync(payloadPath, JSON.stringify(payload ?? {}), 'utf8');
    const escapedPayloadPath = payloadPath.replace(/'/g, "''");
    const fullScript = [
      "$ErrorActionPreference = 'Stop'",
      '[Console]::OutputEncoding = [System.Text.Encoding]::UTF8',
      'try { Add-Type -AssemblyName Microsoft.VisualBasic -ErrorAction SilentlyContinue } catch {}',
      `$reqJson = [System.IO.File]::ReadAllText('${escapedPayloadPath}', [System.Text.Encoding]::UTF8)`,
      '$req = $reqJson | ConvertFrom-Json',
      script,
    ].join('\r\n');
    // UTF-8 BOM ensures Windows PowerShell 5.1 reads non-ASCII literals properly
    fs.writeFileSync(scriptPath, `\uFEFF${fullScript}`, 'utf8');
  } catch (err) {
    cleanup();
    return Promise.resolve({
      ok: false,
      error: err instanceof Error ? err.message : String(err),
    });
  }

  return new Promise((resolve) => {
    try {
      execFile(
        'powershell.exe',
        ['-NoProfile', '-NonInteractive', '-STA', '-ExecutionPolicy', 'Bypass', '-File', scriptPath],
        {
          encoding: 'utf8',
          windowsHide: true,
          timeout: timeoutMs,
          maxBuffer: 4 * 1024 * 1024,
        },
        (err, stdout, stderr) => {
          cleanup();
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
    } catch (err) {
      cleanup();
      resolve({
        ok: false,
        error: err instanceof Error ? err.message : String(err),
      });
    }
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

  # 2. Inspect Acrobat DC recent files MRU in registry (numeric order c1, c2, ... = most recent first)
  try {
    $mruKey = 'HKCU:\\Software\\Adobe\\Adobe Acrobat\\DC\\AVGeneral\\cRecentFiles'
    if (Test-Path $mruKey) {
      $subs = @(Get-ChildItem $mruKey -ErrorAction SilentlyContinue | Sort-Object {
        if ($_.PSChildName -match '^c(\\d+)$') { [int]$Matches[1] } else { 999999 }
      })
      foreach ($sub in $subs) {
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

function Resolve-ActiveOrVisibleAvDoc($acroApp) {
  $av = $null
  try { $av = $acroApp.GetActiveDoc() } catch { $av = $null }
  if ($null -ne $av) { return $av }

  $count = 0
  try { $count = [int]$acroApp.GetNumAVDocs() } catch { $count = 0 }
  if ($count -le 0) { return $null }

  $winTitle = ''
  try {
    $p = Get-Process -Name 'Acrobat','AcroRd32' -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne [IntPtr]::Zero -and $_.MainWindowTitle } | Select-Object -First 1
    if ($p) {
      $wt = [string]$p.MainWindowTitle
      $idx = $wt.IndexOf(' - Adobe Acrobat', [System.StringComparison]::OrdinalIgnoreCase)
      $winTitle = if ($idx -gt 0) { $wt.Substring(0, $idx).Trim() } else { $wt.Trim() }
    }
  } catch {}

  $fallback = $null
  for ($i = 0; $i -lt $count; $i++) {
    $cand = $null
    try { $cand = $acroApp.GetAVDoc($i) } catch { $cand = $null }
    if ($null -eq $cand) { continue }
    $t = ''
    try { $t = ([string]$cand.GetTitle()).Trim() } catch { $t = '' }
    if ($winTitle -and $t -and ($t.Equals($winTitle, [System.StringComparison]::OrdinalIgnoreCase) -or $winTitle.StartsWith($t, [System.StringComparison]::OrdinalIgnoreCase) -or $t.StartsWith($winTitle, [System.StringComparison]::OrdinalIgnoreCase))) {
      Release-ComObj $fallback
      return $cand
    }
    Release-ComObj $fallback
    $fallback = $cand
  }
  return $fallback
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
    if (-not $leafFallback -and (-not $winPath) -and $targetLeaf -and $fn -and $fn.Equals($targetLeaf, [System.StringComparison]::OrdinalIgnoreCase)) {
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
  Write-Output (@{ ok = $true; acrobatRunning = $false; hasActiveDoc = $false; openDocCount = 0; openFileNames = @(); openFilePaths = @() } | ConvertTo-Json -Compress)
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
  $openFileNames = New-Object System.Collections.Generic.List[string]
  $openFilePaths = New-Object System.Collections.Generic.List[string]
  for ($oi = 0; $oi -lt $openCount; $oi++) {
    $oav = $null
    $opd = $null
    $ojs = $null
    try {
      $oav = $acroApp.GetAVDoc($oi)
      if ($null -ne $oav) {
        $ofn = ''
        $owin = ''
        try {
          $opd = $oav.GetPDDoc()
          if ($null -ne $opd) {
            $ofn = ([string]$opd.GetFileName()).Trim()
            try {
              $ojs = $opd.GetJSObject()
              $odi = [string](Get-AcroJsProp $ojs 'path')
              $owin = Convert-AcroDiToWin $odi
            } catch {}
          }
        } catch {}
        if (-not $ofn) {
          try { $ofn = ([string]$oav.GetTitle()).Trim() } catch {}
        }
        if ($ofn) { $openFileNames.Add($ofn) }
        if ($owin) { $openFilePaths.Add($owin) }
      }
    } catch {} finally {
      Release-ComObj $ojs
      Release-ComObj $opd
      Release-ComObj $oav
    }
  }
  $av = Resolve-ActiveOrVisibleAvDoc $acroApp
  if ($null -eq $av) {
    Write-Output (@{ ok = $true; acrobatRunning = $true; hasActiveDoc = $false; openDocCount = $openCount; openFileNames = @($openFileNames.ToArray()); openFilePaths = @($openFilePaths.ToArray()) } | ConvertTo-Json -Compress)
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
    openFileNames = @($openFileNames.ToArray())
    openFilePaths = @($openFilePaths.ToArray())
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
  const rawNames = (data as unknown as { openFileNames?: unknown }).openFileNames;
  if (Array.isArray(rawNames)) {
    data.openFileNames = rawNames
      .filter((item): item is string => typeof item === 'string' && item.trim().length > 0)
      .map((item) => item.trim());
  } else if (typeof rawNames === 'string' && rawNames.trim().length > 0) {
    data.openFileNames = [rawNames.trim()];
  } else if (data.openDocCount === 0) {
    data.openFileNames = [];
  } else {
    delete data.openFileNames;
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
  await flushPendingReopens(req.filePath);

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
    } else {
      Write-Output (@{ ok = $false; error = '目标 PDF 当前未在 Adobe Acrobat 中打开，无法直接跳转定位' } | ConvertTo-Json -Compress)
      exit 0
    }
  } else {
    $av = Resolve-ActiveOrVisibleAvDoc $acroApp
    if ($null -ne $av) { $pd = $av.GetPDDoc() }
  }
  if ($null -eq $js -and $null -ne $pd) {
    try { $js = $pd.GetJSObject() } catch { $js = $null }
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
  if ($null -ne $req.scrollTo -and $null -ne $js) {
    try {
      [Microsoft.VisualBasic.Interaction]::CallByName(
        $js,
        'scroll',
        [Microsoft.VisualBasic.CallType]::Method,
        [double]$req.scrollTo.x,
        [double]$req.scrollTo.y
      ) | Out-Null
    } catch {}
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
      scrollTo: req.scrollTo ?? null,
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
  $savedZoomType = -1
  $savedZoom = -1
  try {
    $pv = $av.GetAVPageView()
    if ($null -ne $pv) {
      try { $savedZoomType = [int]$pv.GetZoomType() } catch {}
      try { $savedZoom = [int]$pv.GetZoom() } catch {}
    }
  } catch {}
  $jsPage = Get-AcroJsProp $js 'pageNum'
  if ($null -ne $jsPage) {
    try { $savedPage = [int]$jsPage } catch {}
  } elseif ($null -ne $pv) {
    try { $savedPage = [int]$pv.GetPageNum() } catch {}
  }
  $dirty = $false
  $jsDirty = Get-AcroJsProp $js 'dirty'
  if ($null -ne $jsDirty) {
    try { $dirty = [bool]$jsDirty } catch {}
  } elseif ($null -ne $pd) {
    try {
      # PDDocNeedsSave = 1 (bit 0 of PDDoc.GetFlags())
      $flags = [int]$pd.GetFlags()
      if (($flags -band 1) -ne 0) { $dirty = $true }
    } catch {}
  }
  $savedDirty = $false
  if ($dirty) {
    if ($null -ne $pd -and $resolvedPath) {
      try {
        # PDSaveFull = 1
        $savedDirty = [bool]$pd.Save(1, $resolvedPath)
      } catch {
        $savedDirty = $false
      }
      if (-not $savedDirty) {
        try {
          # Fallback: PDSaveIncremental = 0
          $savedDirty = [bool]$pd.Save(0, $resolvedPath)
        } catch {
          $savedDirty = $false
        }
      }
    }
    if (-not $savedDirty) {
      # Never call Close(1) when unsaved edits failed to save — keep the document open and abort!
      Write-Output (@{
        ok = $false
        wasOpen = $true
        savedPage = $savedPage
        savedZoomType = $savedZoomType
        savedZoom = $savedZoom
        filePath = $resolvedPath
        savedDirty = $false
        error = 'Adobe Acrobat 中存在未保存的手工修改且自动保存失败（文件可能只读或被占用），已保留打开状态并中止写入。'
      } | ConvertTo-Json -Compress)
      exit 0
    }
  }
  # Close(1) = close without prompting save dialog (only reached after clean state or confirmed save)
  $av.Close(1) | Out-Null
  Write-Output (@{
    ok = $true
    wasOpen = $true
    savedPage = $savedPage
    savedZoomType = $savedZoomType
    savedZoom = $savedZoom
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
  zoomType?: number,
  zoom?: number,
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
  try { $av.BringToFront() | Out-Null } catch {}
  $pv = $av.GetAVPageView()
  if ($null -ne $pv) {
    $pv.GoTo($clamped) | Out-Null
    $zt = [int]$req.zoomType
    $zv = [int]$req.zoom
    if ($zt -ge 0 -and $zv -gt 0) {
      try { $pv.ZoomTo($zt, $zv) | Out-Null } catch {}
    }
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
    {
      filePath,
      page0: Math.max(0, Math.floor(page0)),
      zoomType: typeof zoomType === 'number' ? Math.floor(zoomType) : -1,
      zoom: typeof zoom === 'number' ? Math.floor(zoom) : -1,
    },
    15_000,
  );
  if (!res.ok) {
    return { ok: false, error: res.error };
  }
  return res.data;
}

function jsonEscapeAscii(value: unknown): string {
  return JSON.stringify(value).replace(/[\u007f-\uffff]/g, (ch) =>
    `\\u${ch.charCodeAt(0).toString(16).padStart(4, '0')}`,
  );
}

interface AcrobatLiveJsResult {
  ok: boolean;
  unsupported?: boolean;
  notOpen?: boolean;
  result?: string;
  saved?: boolean;
  error?: string;
}

async function runAcrobatLiveJs(
  filePath: string,
  expectedPath: string,
  code: string,
): Promise<AcrobatLiveJsResult> {
  if (process.platform !== 'win32') {
    return { ok: true, unsupported: true, notOpen: true };
  }

  const script = `${PS_COMMON_HELPERS}
if (-not (Test-AcrobatHasVisibleWindow)) {
  Write-Output (@{ ok = $true; notOpen = $true } | ConvertTo-Json -Compress)
  exit 0
}
$acroApp = $null
$av = $null
$pd = $null
$js = $null
$aform = $null
try {
  $acroApp = New-Object -ComObject AcroExch.App
  $targetPath = [string]$req.filePath
  $found = Find-AcroAvDocByPath $acroApp $targetPath
  if ($null -eq $found) {
    Write-Output (@{ ok = $true; notOpen = $true } | ConvertTo-Json -Compress)
    exit 0
  }
  $av = $found.av
  $pd = $found.pd
  $js = $found.js
  $resolvedPath = if ($found.winPath) { $found.winPath } else { $targetPath }
  $docDiPath = [string](Get-AcroJsProp $js 'path')
  if ($docDiPath -and $req.expectedPath) {
    if ($docDiPath.ToLowerInvariant() -ne ([string]$req.expectedPath).ToLowerInvariant()) {
      Write-Output (@{ ok = $false; error = 'ERR:WRONG_DOC' } | ConvertTo-Json -Compress)
      exit 0
    }
  }

  # Bring target tab to front so AFormAut.App executes JS against the matching document (even when it was a background tab)
  try { [void]$av.BringToFront() } catch {}

  $aform = New-Object -ComObject AFormAut.App
  $res = [string]$aform.Fields.ExecuteThisJavascript([string]$req.code)
  Release-ComObj $aform
  $aform = $null
  if ($res -and $res.StartsWith('OK:')) {
    $rawPayload = $res.Substring(3)
    $saved = $false
    if ($null -ne $pd -and $resolvedPath) {
      try {
        # PDSaveFull = 1
        $saved = [bool]$pd.Save(1, $resolvedPath)
      } catch {
        $saved = $false
      }
      if (-not $saved) {
        try {
          # Fallback: PDSaveIncremental = 0
          $saved = [bool]$pd.Save(0, $resolvedPath)
        } catch {
          $saved = $false
        }
      }
    }
    Write-Output (@{
      ok = $true
      result = $rawPayload
      saved = $saved
    } | ConvertTo-Json -Compress)
  } else {
    Write-Output (@{
      ok = $false
      error = if ($res) { $res } else { 'AFormAut ExecuteThisJavascript returned empty result' }
    } | ConvertTo-Json -Compress)
  }
} catch {
  Write-Output (@{ ok = $false; error = $_.Exception.Message } | ConvertTo-Json -Compress)
} finally {
  Release-ComObj $aform
  Release-ComObj $js
  Release-ComObj $pd
  Release-ComObj $av
  Release-ComObj $acroApp
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}`;

  const res = await runPowerShellJson<AcrobatLiveJsResult>(
    script,
    { filePath, expectedPath, code },
    20_000,
  );
  if (!res.ok) {
    return { ok: false, error: res.error };
  }
  return res.data;
}

export async function applyAnnotationsLiveInAcrobat(
  filePath: string,
  specs: AcrobatAnnotSpec[],
): Promise<AcrobatLiveApplyResult> {
  if (process.platform !== 'win32') {
    return { ok: true, unsupported: true, notOpen: true };
  }
  if (!Array.isArray(specs) || specs.length === 0) {
    return { ok: true, appliedCount: 0, names: [], saved: true };
  }

  const expectedPath = windowsPathToAcrobatDiPath(path.resolve(filePath));
  const code = [
    `var exp=${jsonEscapeAscii(expectedPath)};`,
    'if(exp && String(this.path).toLowerCase()!==String(exp).toLowerCase()){event.value="ERR:WRONG_DOC";}',
    'else{',
    `var s=${jsonEscapeAscii(specs)};`,
    'var c=[];',
    'try{',
    'for(var i=0;i<s.length;i++){var a=this.addAnnot(s[i]);if(!a){throw new Error("addAnnot returned null at index "+i);}c.push(a);}',
    'var names=[];',
    'for(var k=0;k<c.length;k++){names.push(c[k]?String(c[k].name||""):"");}',
    'event.value="OK:"+names.join("|");',
    '}catch(e){',
    'for(var j=0;j<c.length;j++){try{c[j].destroy();}catch(x){}}',
    'event.value="ERR:"+e;',
    '}',
    '}',
  ].join('');

  const jsRes = await runAcrobatLiveJs(filePath, expectedPath, code);
  if (!jsRes.ok) {
    return { ok: false, error: jsRes.error };
  }
  if (jsRes.notOpen) {
    return { ok: true, unsupported: jsRes.unsupported, notOpen: true };
  }
  const rawNames = jsRes.result ?? '';
  const names = rawNames.length > 0 ? rawNames.split('|') : [];
  return {
    ok: true,
    appliedCount: names.length,
    names,
    saved: Boolean(jsRes.saved),
  };
}

export async function removeAnnotationsLiveInAcrobat(
  filePath: string,
  names: string[],
): Promise<AcrobatLiveRemoveResult> {
  if (process.platform !== 'win32') {
    return { ok: true, unsupported: true, notOpen: true };
  }
  const cleanNames = Array.isArray(names)
    ? names.map((n) => String(n || '').trim()).filter(Boolean)
    : [];
  if (cleanNames.length === 0) {
    return { ok: true, removedCount: 0, saved: true };
  }

  const expectedPath = windowsPathToAcrobatDiPath(path.resolve(filePath));
  const code = [
    `var exp=${jsonEscapeAscii(expectedPath)};`,
    'if(exp && String(this.path).toLowerCase()!==String(exp).toLowerCase()){event.value="ERR:WRONG_DOC";}',
    'else{',
    'var want={};',
    `var n=${jsonEscapeAscii(cleanNames)};`,
    'for(var i=0;i<n.length;i++){want[n[i]]=1;}',
    'var all=this.getAnnots();',
    'var cnt=0;',
    'try{',
    'if(all){for(var k=0;k<all.length;k++){if(want[all[k].name]){all[k].destroy();cnt++;}}}',
    'event.value="OK:"+cnt;',
    '}catch(e){',
    'event.value="ERR:"+e;',
    '}',
    '}',
  ].join('');

  const jsRes = await runAcrobatLiveJs(filePath, expectedPath, code);
  if (!jsRes.ok) {
    return { ok: false, error: jsRes.error };
  }
  if (jsRes.notOpen) {
    return { ok: true, unsupported: jsRes.unsupported, notOpen: true };
  }
  const removedCount = Number.parseInt(jsRes.result || '0', 10);
  return {
    ok: true,
    removedCount: Number.isFinite(removedCount) ? removedCount : 0,
    saved: Boolean(jsRes.saved),
  };
}

function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

async function waitForFileWritable(filePath: string, maxWaitMs = 4500): Promise<boolean> {
  const deadline = Date.now() + maxWaitMs;
  const probePath = `${filePath}.__gem_lockprobe_${process.pid}`;
  while (Date.now() <= deadline) {
    let renamed = false;
    try {
      const fd = fs.openSync(filePath, 'r+');
      fs.closeSync(fd);
      fs.renameSync(filePath, probePath);
      renamed = true;
      return true;
    } catch {
      await sleep(120);
    } finally {
      if (renamed) {
        for (let attempt = 0; attempt < 10; attempt++) {
          try {
            fs.renameSync(probePath, filePath);
            break;
          } catch {
            if (attempt < 9) await sleep(80);
          }
        }
      }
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
 * Serializes mutations per PDF path without closing or reopening Adobe Acrobat.
 */
export async function withAcrobatFileMutex<T>(
  filePath: string,
  fn: () => Promise<T>,
): Promise<T> {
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
  try {
    return await fn();
  } finally {
    release();
    if (fileMutexes.get(key) === gate) {
      fileMutexes.delete(key);
    }
  }
}

/**
 * Safely closes/reopens the file inside Adobe Acrobat around mutateFn.
 * Caller must already hold withAcrobatFileMutex(filePath, ...).
 */
const DEFAULT_REOPEN_LINGER_MS = 900;

interface PendingReopenEntry {
  filePath: string;
  closedState: AcrobatReloadCloseResult;
  timer: NodeJS.Timeout;
  registeredAt: number;
}

interface InFlightReloadEntry {
  filePath: string;
  closedState: AcrobatReloadCloseResult;
  registeredAt: number;
}

const pendingReopens = new Map<string, PendingReopenEntry>();
const inFlightReloads = new Map<string, InFlightReloadEntry>();

let customReloadHooksActive = false;

let reloadHooks = {
  saveAndClose: saveAndCloseAcrobatDoc,
  reopen: reopenAcrobatDoc,
};

export function __setAcrobatReloadHooksForTests(
  partial: Partial<typeof reloadHooks> | null,
): void {
  if (!partial) {
    customReloadHooksActive = false;
    reloadHooks = {
      saveAndClose: saveAndCloseAcrobatDoc,
      reopen: reopenAcrobatDoc,
    };
    return;
  }
  customReloadHooksActive = true;
  reloadHooks = {
    ...reloadHooks,
    ...partial,
  };
}

/**
 * Ensures any unsaved dirty edits in an open Acrobat document are flushed to disk
 * WITHOUT closing the window (used before taking pre-live-annotation backup snapshots).
 */
export async function ensureAcrobatDocSaved(
  filePath: string,
): Promise<{ ok: boolean; wasOpen?: boolean; savedDirty?: boolean; error?: string }> {
  if (process.platform !== 'win32' || customReloadHooksActive) {
    return { ok: true, wasOpen: false };
  }
  const script = `${PS_COMMON_HELPERS}
if (-not (Test-AcrobatHasVisibleWindow)) {
  Write-Output (@{ ok = $true; wasOpen = $false } | ConvertTo-Json -Compress)
  exit 0
}
$acroApp = $null
$av = $null
$pd = $null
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
  $dirty = $false
  $jsDirty = Get-AcroJsProp $js 'dirty'
  if ($null -ne $jsDirty) {
    try { $dirty = [bool]$jsDirty } catch {}
  } elseif ($null -ne $pd) {
    try {
      $flags = [int]$pd.GetFlags()
      if (($flags -band 1) -ne 0) { $dirty = $true }
    } catch {}
  }
  if (-not $dirty) {
    Write-Output (@{ ok = $true; wasOpen = $true; savedDirty = $false } | ConvertTo-Json -Compress)
    exit 0
  }
  $savedDirty = $false
  if ($null -ne $pd -and $resolvedPath) {
    try { $savedDirty = [bool]$pd.Save(1, $resolvedPath) } catch { $savedDirty = $false }
    if (-not $savedDirty) {
      try { $savedDirty = [bool]$pd.Save(0, $resolvedPath) } catch { $savedDirty = $false }
    }
  }
  if (-not $savedDirty) {
    Write-Output (@{
      ok = $false
      wasOpen = $true
      savedDirty = $false
      error = 'Adobe Acrobat 中存在未保存的手工修改且自动保存失败（文件可能只读或被占用），已中止操作。'
    } | ConvertTo-Json -Compress)
    exit 0
  }
  Write-Output (@{ ok = $true; wasOpen = $true; savedDirty = $true } | ConvertTo-Json -Compress)
} catch {
  Write-Output (@{ ok = $false; error = $_.Exception.Message } | ConvertTo-Json -Compress)
} finally {
  Release-ComObj $js
  Release-ComObj $pd
  Release-ComObj $av
  Release-ComObj $acroApp
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}`;
  const res = await runPowerShellJson<{
    ok: boolean;
    wasOpen?: boolean;
    savedDirty?: boolean;
    error?: string;
  }>(script, { filePath }, 12_000);
  if (!res.ok) {
    return { ok: false, error: res.error };
  }
  return res.data;
}

function getReopenLingerMs(): number {
  const envRaw = process.env.GEMINI_OFFICE_PDF_REOPEN_LINGER_MS?.trim();
  if (envRaw !== undefined && envRaw !== '') {
    const parsed = Number(envRaw);
    if (Number.isFinite(parsed) && parsed >= 0) {
      return Math.floor(parsed);
    }
  }
  try {
    const cfg = loadConfig();
    if (
      typeof cfg.pdfReopenLingerMs === 'number' &&
      Number.isFinite(cfg.pdfReopenLingerMs) &&
      cfg.pdfReopenLingerMs >= 0
    ) {
      return Math.floor(cfg.pdfReopenLingerMs);
    }
  } catch {
    // ignore early config read failures
  }
  return DEFAULT_REOPEN_LINGER_MS;
}

async function flushOnePendingReopen(key: string): Promise<AcrobatReloadOpenResult | null> {
  const entry = pendingReopens.get(key);
  if (!entry) return null;
  pendingReopens.delete(key);
  clearTimeout(entry.timer);
  const targetPath = entry.closedState.filePath || entry.filePath;
  inFlightReloads.set(key, {
    filePath: targetPath,
    closedState: entry.closedState,
    registeredAt: Date.now(),
  });
  try {
    return await reloadHooks.reopen(
      targetPath,
      entry.closedState.savedPage || 0,
      entry.closedState.savedZoomType,
      entry.closedState.savedZoom,
    );
  } finally {
    inFlightReloads.delete(key);
  }
}

export async function flushPendingReopens(filePath?: string): Promise<void> {
  if (filePath && filePath.trim()) {
    const key = normalizeWinKey(filePath);
    if (!pendingReopens.has(key)) return;
    await withAcrobatFileMutex(filePath, async () => {
      await flushOnePendingReopen(key);
    });
    return;
  }

  const keys = Array.from(pendingReopens.keys());
  for (const key of keys) {
    const entry = pendingReopens.get(key);
    if (!entry) continue;
    await withAcrobatFileMutex(entry.filePath, async () => {
      await flushOnePendingReopen(key);
    });
  }
}

export function getMostRecentPendingReopen(): {
  filePath: string;
  closedState: AcrobatReloadCloseResult;
} | null {
  let latest: { filePath: string; closedState: AcrobatReloadCloseResult; registeredAt: number } | null =
    null;
  for (const entry of pendingReopens.values()) {
    if (!latest || entry.registeredAt > latest.registeredAt) {
      latest = entry;
    }
  }
  for (const entry of inFlightReloads.values()) {
    if (!latest || entry.registeredAt > latest.registeredAt) {
      latest = entry;
    }
  }
  return latest ? { filePath: latest.filePath, closedState: latest.closedState } : null;
}

export function getMostRecentPendingReopenPath(): string | null {
  const latest = getMostRecentPendingReopen();
  return latest ? latest.filePath : null;
}

/**
 * Safely closes/reopens the file inside Adobe Acrobat around mutateFn.
 * Supports coalescing consecutive mutations within `pdfReopenLingerMs` (default 900ms).
 * Caller must already hold withAcrobatFileMutex(filePath, ...).
 */
export async function withAcrobatReloadUnlocked<T extends object>(
  filePath: string,
  mutateFn: () => Promise<T>,
  opts?: { immediateReopen?: boolean },
): Promise<T & { reloaded: boolean; reopenedPage?: number; reopenScheduled?: boolean }> {
  const key = normalizeWinKey(filePath);
  let closedState: AcrobatReloadCloseResult = { ok: true, wasOpen: false };
  let docClosedByUs = false;
  const existingPending = pendingReopens.get(key);

  try {
    if (existingPending) {
      clearTimeout(existingPending.timer);
      pendingReopens.delete(key);
      closedState = { ...existingPending.closedState, ok: true, wasOpen: true };
      docClosedByUs = true;
      inFlightReloads.set(key, {
        filePath: closedState.filePath || filePath,
        closedState,
        registeredAt: Date.now(),
      });
    } else {
      closedState = await reloadHooks.saveAndClose(filePath);
      if (!closedState.ok) {
        throw new Error(closedState.error || '无法安全保存或关闭 Acrobat 中打开的文档');
      }
      if (closedState.wasOpen) {
        docClosedByUs = true;
        inFlightReloads.set(key, {
          filePath: closedState.filePath || filePath,
          closedState,
          registeredAt: Date.now(),
        });
        const writable = await waitForFileWritable(filePath, 4500);
        if (!writable) {
          throw new Error('目标 PDF 文件处于只读或被其他程序占用状态，无法安全写入。');
        }
      }
    }

    const result = await mutateFn();
    let reloaded = false;
    let reopenedPage: number | undefined;
    let reopenScheduled: boolean | undefined;

    if (docClosedByUs) {
      const lingerMs = opts?.immediateReopen ? 0 : getReopenLingerMs();
      if (lingerMs > 0) {
        const timer = setTimeout(() => {
          void withAcrobatFileMutex(filePath, async () => {
            try {
              await flushOnePendingReopen(key);
            } catch {
              // ignore background timer reopen error
            }
          });
        }, lingerMs);
        timer.unref();
        pendingReopens.set(key, {
          filePath,
          closedState,
          timer,
          registeredAt: Date.now(),
        });
        inFlightReloads.delete(key);
        reloaded = true;
        reopenScheduled = true;
      } else {
        const targetPath = closedState.filePath || filePath;
        const openRes = await reloadHooks.reopen(
          targetPath,
          closedState.savedPage || 0,
          closedState.savedZoomType,
          closedState.savedZoom,
        );
        if (openRes.ok) {
          reloaded = true;
          reopenedPage = openRes.page;
        }
      }
    }
    return {
      ...result,
      reloaded,
      reopenedPage,
      ...(reopenScheduled ? { reopenScheduled: true } : {}),
    };
  } catch (err) {
    if (docClosedByUs) {
      try {
        await reloadHooks.reopen(
          closedState.filePath || filePath,
          closedState.savedPage || 0,
          closedState.savedZoomType,
          closedState.savedZoom,
        );
      } catch {
        // preserve original mutation error
      }
    }
    throw err;
  } finally {
    inFlightReloads.delete(key);
  }
}

/**
 * Serializes mutations per PDF path and safely closes/reopens the file inside Adobe Acrobat
 * so Windows file locks and OneDrive sync races never corrupt the document.
 */
export async function withAcrobatReloadLock<T extends object>(
  filePath: string,
  mutateFn: () => Promise<T>,
  opts?: { immediateReopen?: boolean },
): Promise<T & { reloaded: boolean; reopenedPage?: number; reopenScheduled?: boolean }> {
  return withAcrobatFileMutex(filePath, () =>
    withAcrobatReloadUnlocked(filePath, mutateFn, opts),
  );
}
