import { runPowerShellJson } from './acrobatCom.js';

export interface OcrLineBox {
  text: string;
  x: number;
  y: number;
  w: number;
  h: number;
}

export interface OcrPageResult {
  file: string;
  lines: OcrLineBox[];
  error?: string;
  errorCode?: string;
}

export interface WindowsOcrBatchResult {
  ok: boolean;
  language?: string;
  pages?: OcrPageResult[];
  failedCount?: number;
  partialFailure?: boolean;
  warning?: string;
  error?: string;
}

const CJK_SPACE_RE =
  /(?<=[\u4e00-\u9fff\u3400-\u4dbf\u3000-\u303f\uff00-\uffef])\s+(?=[\u4e00-\u9fff\u3400-\u4dbf\u3000-\u303f\uff00-\uffef])/g;

function cleanOcrText(raw: string): string {
  return String(raw || '').replace(CJK_SPACE_RE, '').trim();
}

const WIN_OCR_PROBE_SCRIPT = `
try {
  $null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]
  $langs = @([Windows.Media.Ocr.OcrEngine]::AvailableRecognizerLanguages | ForEach-Object { [string]$_.LanguageTag })
  Write-Output (@{ ok = ($langs.Count -gt 0); languages = $langs } | ConvertTo-Json -Compress -Depth 4)
} catch {
  Write-Output (@{ ok = $false; languages = @(); error = $_.Exception.Message } | ConvertTo-Json -Compress -Depth 4)
}
`;

const WIN_OCR_BATCH_SCRIPT = `
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
$null = [Windows.Storage.Streams.IRandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime]
$null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType = WindowsRuntime]
$null = [Windows.Graphics.Imaging.SoftwareBitmap, Windows.Graphics.Imaging, ContentType = WindowsRuntime]
$null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]
$null = [Windows.Media.Ocr.OcrResult, Windows.Foundation, ContentType = WindowsRuntime]
$null = [Windows.Globalization.Language, Windows.Globalization, ContentType = WindowsRuntime]

$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
  $_.Name -eq 'AsTask' -and
  $_.GetParameters().Count -eq 1 -and
  $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation\`1'
})[0]

if ($null -eq $asTaskGeneric) {
  Write-Output (@{ ok = $false; error = '无法找到 WinRT AsTask 泛型方法' } | ConvertTo-Json -Compress)
  exit 0
}

function Await($WinRtTask, $ResultType) {
  $asTask = $asTaskGeneric.MakeGenericMethod($ResultType)
  $netTask = $asTask.Invoke($null, @($WinRtTask))
  $netTask.Wait(-1) | Out-Null
  $netTask.Result
}

$reqLang = [string]$req.language
$engine = $null
if (-not [string]::IsNullOrWhiteSpace($reqLang) -and $reqLang -ne 'auto') {
  try {
    $langObj = New-Object Windows.Globalization.Language($reqLang)
    if ([Windows.Media.Ocr.OcrEngine]::IsLanguageSupported($langObj)) {
      $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($langObj)
    }
  } catch {}
}

if ($null -eq $engine) {
  $avail = @([Windows.Media.Ocr.OcrEngine]::AvailableRecognizerLanguages)
  $zh = $avail | Where-Object { $_.LanguageTag -like 'zh-Hans*' } | Select-Object -First 1
  if ($null -ne $zh) {
    $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($zh)
  }
}

if ($null -eq $engine) {
  $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
}

if ($null -eq $engine) {
  Write-Output (@{ ok = $false; error = '未找到可用的 Windows OCR 语言包' } | ConvertTo-Json -Compress)
  exit 0
}

$activeLang = [string]$engine.RecognizerLanguage.LanguageTag
$pagesOut = @()

foreach ($filePath in @($req.files)) {
  $fp = [string]$filePath
  $stream = $null
  $bmp = $null
  try {
    $sf = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($fp)) ([Windows.Storage.StorageFile])
    $stream = Await ($sf.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
    $decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
    $bmp = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
    $ocrRes = Await ($engine.RecognizeAsync($bmp)) ([Windows.Media.Ocr.OcrResult])

    $linesOut = @()
    foreach ($ln in @($ocrRes.Lines)) {
      $words = @($ln.Words)
      if ($words.Count -eq 0) { continue }
      $minX = [double]::PositiveInfinity
      $minY = [double]::PositiveInfinity
      $maxX = [double]::NegativeInfinity
      $maxY = [double]::NegativeInfinity
      foreach ($w in $words) {
        $br = $w.BoundingRect
        if ($br.X -lt $minX) { $minX = $br.X }
        if ($br.Y -lt $minY) { $minY = $br.Y }
        if (($br.X + $br.Width) -gt $maxX) { $maxX = ($br.X + $br.Width) }
        if (($br.Y + $br.Height) -gt $maxY) { $maxY = ($br.Y + $br.Height) }
      }
      if ([double]::IsInfinity($minX)) { continue }
      $linesOut += @{
        text = [string]$ln.Text
        x = [Math]::Round($minX, 2)
        y = [Math]::Round($minY, 2)
        w = [Math]::Round([Math]::Max(0, $maxX - $minX), 2)
        h = [Math]::Round([Math]::Max(0, $maxY - $minY), 2)
      }
    }
    $pagesOut += @{ file = $fp; lines = @($linesOut) }
  } catch {
    $hr = ''
    try { $hr = ('0x{0:X8}' -f $_.Exception.HResult) } catch {}
    $pagesOut += @{ file = $fp; lines = @(); error = $_.Exception.Message; errorCode = $hr }
  } finally {
    if ($null -ne $bmp -and ($bmp -is [System.IDisposable])) { try { $bmp.Dispose() } catch {} }
    if ($null -ne $stream -and ($stream -is [System.IDisposable])) { try { $stream.Dispose() } catch {} }
  }
}

Write-Output (@{
  ok = $true
  language = $activeLang
  pages = @($pagesOut)
} | ConvertTo-Json -Compress -Depth 8)
`;

export async function isWindowsOcrAvailable(): Promise<{
  available: boolean;
  languages: string[];
}> {
  if (process.platform !== 'win32') {
    return { available: false, languages: [] };
  }
  const res = await runPowerShellJson<{ ok: boolean; languages?: string[] }>(
    WIN_OCR_PROBE_SCRIPT,
    {},
    10_000,
  );
  if (!res.ok || !res.data.ok) {
    return { available: false, languages: [] };
  }
  return {
    available: true,
    languages: Array.isArray(res.data.languages) ? res.data.languages : [],
  };
}

export async function ocrImagesWindows(
  files: string[],
  language = 'auto',
): Promise<WindowsOcrBatchResult> {
  if (process.platform !== 'win32') {
    return {
      ok: false,
      error: '内置本地 OCR 依赖 Windows.Media.Ocr，仅支持 Windows 环境。',
    };
  }
  if (!Array.isArray(files) || files.length === 0) {
    return { ok: true, language, pages: [] };
  }

  const timeoutMs = Math.max(30_000, files.length * 10_000);
  const res = await runPowerShellJson<WindowsOcrBatchResult>(
    WIN_OCR_BATCH_SCRIPT,
    { files, language: language || 'auto' },
    timeoutMs,
  );
  if (!res.ok) {
    return { ok: false, error: res.error };
  }
  if (!res.data.ok) {
    return { ok: false, error: res.data.error || 'Windows OCR 执行失败' };
  }

  const rawPages = Array.isArray(res.data.pages) ? res.data.pages : [];
  const pages: OcrPageResult[] = rawPages.map((p) => ({
    file: String(p.file || ''),
    error: p.error ? String(p.error) : undefined,
    errorCode: p.errorCode ? String(p.errorCode) : undefined,
    lines: (Array.isArray(p.lines) ? p.lines : []).map((ln) => ({
      text: cleanOcrText(ln.text),
      x: Number(ln.x || 0),
      y: Number(ln.y || 0),
      w: Number(ln.w || 0),
      h: Number(ln.h || 0),
    })).filter((ln) => ln.text.length > 0),
  }));

  const failedPages = pages.filter((p) => Boolean(p.error));
  if (pages.length > 0 && failedPages.length === pages.length) {
    const firstErr = failedPages[0]!;
    const codeHint = firstErr.errorCode ? ` (${firstErr.errorCode})` : '';
    return {
      ok: false,
      language: res.data.language,
      pages,
      failedCount: failedPages.length,
      error: `Windows OCR 全部 ${pages.length} 页读取失败：${firstErr.error}${codeHint}`,
    };
  }

  const partialFailure = failedPages.length > 0;
  return {
    ok: true,
    language: res.data.language,
    pages,
    failedCount: failedPages.length,
    ...(partialFailure
      ? {
          partialFailure: true,
          warning: `Windows OCR 部分页面读取失败（${failedPages.length}/${pages.length} 页）：${failedPages
            .map((p) => `${p.file}: ${p.error}${p.errorCode ? ` (${p.errorCode})` : ''}`)
            .slice(0, 3)
            .join('；')}`,
        }
      : {}),
  };
}
