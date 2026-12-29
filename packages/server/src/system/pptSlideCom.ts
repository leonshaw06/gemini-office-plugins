import { execFile } from 'node:child_process';

export interface PptRenderSlideComRequest {
  slideIndex?: number;
  fileName?: string;
  widthPx?: number;
}

export interface PptRenderSlideComResponse {
  ok: boolean;
  unsupported?: boolean;
  slideIndex?: number;
  slideCount?: number;
  mimeType?: string;
  dataBase64?: string;
  widthPx?: number;
  heightPx?: number;
  error?: string;
}

export interface PptReadNotesComRequest {
  slideIndex?: number;
  fileName?: string;
}

export interface PptReadNotesComResponse {
  ok: boolean;
  unsupported?: boolean;
  slideIndex?: number;
  slideCount?: number;
  notes?: string;
  hasNotes?: boolean;
  error?: string;
}

export interface PptSetNotesComRequest {
  slideIndex?: number;
  fileName?: string;
  notes: string;
  mode?: 'replace' | 'append';
}

export interface PptSetNotesComResponse {
  ok: boolean;
  unsupported?: boolean;
  slideIndex?: number;
  previousNotes?: string;
  notes?: string;
  error?: string;
}

export type PptZOrderCommand = 'BringToFront' | 'BringForward' | 'SendBackward' | 'SendToBack';

export interface PptZOrderComRequest {
  slideIndex?: number;
  fileName?: string;
  shapeId?: string;
  shapeName?: string;
  zOrder?: PptZOrderCommand;
  restoreZOrderPosition?: number;
}

export interface PptZOrderComResponse {
  ok: boolean;
  unsupported?: boolean;
  method?: 'com';
  slideIndex?: number;
  shapeId?: string;
  shapeName?: string;
  previousZOrderPosition?: number;
  currentZOrderPosition?: number;
  zOrder?: PptZOrderCommand;
  error?: string;
}

function runPowerShellPpt<T>(
  script: string,
  payload: unknown,
  fallbackError: string,
  timeoutMs = 15_000,
): Promise<T | { ok: false; unsupported?: boolean; error: string }> {
  if (process.platform !== 'win32') {
    return Promise.resolve({
      ok: false,
      unsupported: true,
      error: '当前操作系统不支持 Windows PowerPoint COM。',
    });
  }

  const payloadB64 = Buffer.from(JSON.stringify(payload), 'utf8').toString('base64');

  return new Promise((resolve) => {
    execFile(
      'powershell.exe',
      ['-NoProfile', '-NonInteractive', '-STA', '-Command', script],
      {
        env: { ...process.env, GEMINI_PPT_SLIDE_PAYLOAD: payloadB64 },
        encoding: 'utf8',
        windowsHide: true,
        timeout: timeoutMs,
        maxBuffer: 16 * 1024 * 1024,
      },
      (err, stdout, stderr) => {
        const rawOut = (stdout || '').trim();
        if (rawOut) {
          try {
            resolve(JSON.parse(rawOut) as T);
            return;
          } catch {
            // fall through to generic error reporting
          }
        }
        resolve({
          ok: false,
          error: (stderr || err?.message || fallbackError).trim(),
        });
      },
    );
  });
}

const PPT_RESOLVE_HELPERS = [
  "$ErrorActionPreference = 'Stop'",
  '[Console]::OutputEncoding = [System.Text.Encoding]::UTF8',
  '$raw = [System.Text.Encoding]::UTF8.GetString([System.Convert]::FromBase64String($env:GEMINI_PPT_SLIDE_PAYLOAD))',
  '$req = $raw | ConvertFrom-Json',
  'function Resolve-Presentation($app, $fileName) {',
  '  $pres = $null',
  '  if ($fileName -and -not [string]::IsNullOrWhiteSpace([string]$fileName)) {',
  '    foreach ($p in $app.Presentations) {',
  '      try {',
  '        if ([string]::Equals([string]$p.Name, [string]$fileName, [System.StringComparison]::OrdinalIgnoreCase)) {',
  '          $pres = $p; break',
  '        }',
  '      } catch {}',
  '    }',
  '    if (-not $pres) { throw "Target PowerPoint presentation \'$fileName\' is not open." }',
  '    return $pres',
  '  }',
  '  $pres = $app.ActivePresentation',
  '  if (-not $pres) { throw "No active presentation found in PowerPoint." }',
  '  return $pres',
  '}',
  'function Resolve-SlideIndex($app, $pres, $requested) {',
  '  $idx = 0',
  '  if ($requested -and [int]$requested -ge 1) {',
  '    $idx = [int]$requested',
  '  } else {',
  '    $win = $null',
  '    try {',
  '      if ($app.ActiveWindow -and [string]::Equals([string]$app.ActiveWindow.Presentation.FullName, [string]$pres.FullName, [System.StringComparison]::OrdinalIgnoreCase)) {',
  '        $win = $app.ActiveWindow',
  '      }',
  '    } catch {}',
  '    if (-not $win) {',
  '      try { if ($pres.Windows.Count -gt 0) { $win = $pres.Windows.Item(1) } } catch {}',
  '    }',
  '    if ($win) {',
  '      try { $idx = [int]$win.View.Slide.SlideIndex } catch {}',
  '      if ($idx -lt 1) {',
  '        try { $idx = [int]$win.Selection.SlideRange.Item(1).SlideIndex } catch {}',
  '      }',
  '    }',
  '    if ($idx -lt 1) { $idx = 1 }',
  '  }',
  '  if ($idx -lt 1 -or $idx -gt $pres.Slides.Count) {',
  '    throw "Slide index $idx out of range (1..$($pres.Slides.Count))."',
  '  }',
  '  return $idx',
  '}',
  'function Find-NotesBodyShape($slide, $createIfMissing) {',
  '  $np = $slide.NotesPage',
  '  foreach ($sh in $np.Shapes) {',
  '    try {',
  '      if ($sh.Type -eq 14 -and $sh.PlaceholderFormat.Type -eq 2) {',
  '        return $sh',
  '      }',
  '    } catch {}',
  '  }',
  '  foreach ($sh in $np.Shapes) {',
  '    try {',
  '      if ($sh.HasTextFrame -ne 0 -and $sh.PlaceholderFormat.Type -eq 2) {',
  '        return $sh',
  '      }',
  '    } catch {}',
  '  }',
  '  foreach ($sh in $np.Shapes) {',
  '    try {',
  '      if ($sh.HasTextFrame -ne 0 -and [string]$sh.Name -eq "GeminiNotesBody") {',
  '        return $sh',
  '      }',
  '    } catch {}',
  '  }',
  '  foreach ($sh in $np.Shapes) {',
  '    try {',
  '      if ($sh.HasTextFrame -ne 0) {',
  '        $isNonBodyPlaceholder = $false',
  '        if ($sh.Type -eq 14) {',
  '          $pht = -1',
  '          try { $pht = [int]$sh.PlaceholderFormat.Type } catch {}',
  '          if ($pht -in @(1, 12, 13, 15, 16)) { $isNonBodyPlaceholder = $true }',
  '        }',
  '        if (-not $isNonBodyPlaceholder) { return $sh }',
  '      }',
  '    } catch {}',
  '  }',
  '  if ($createIfMissing) {',
  '    $tb = $np.Shapes.AddTextbox(1, 36, 420, 468, 250)',
  '    try { $tb.Name = "GeminiNotesBody" } catch {}',
  '    return $tb',
  '  }',
  '  return $null',
  '}',
];

const WIN_PPT_RENDER_SCRIPT = [
  ...PPT_RESOLVE_HELPERS,
  '$app = $null',
  '$tmp = $null',
  'try {',
  "  $app = [System.Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')",
  '  $pres = Resolve-Presentation $app ([string]$req.fileName)',
  '  $slideIdx = Resolve-SlideIndex $app $pres $req.slideIndex',
  '  $slide = $pres.Slides.Item($slideIdx)',
  '  $sw = [double]$pres.PageSetup.SlideWidth',
  '  $sh = [double]$pres.PageSetup.SlideHeight',
  '  if ($sw -le 0 -or $sh -le 0) { $sw = 960.0; $sh = 540.0 }',
  '  $w = if ($req.widthPx) { [int]$req.widthPx } else { 1280 }',
  '  if ($w -lt 320) { $w = 320 }',
  '  if ($w -gt 1920) { $w = 1920 }',
  '  $h = [Math]::Max(180, [int][Math]::Round($w * ($sh / $sw)))',
  '  $tmp = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(), "gemini_ppt_slide_" + [Guid]::NewGuid().ToString("N") + ".png")',
  "  $slide.Export($tmp, 'PNG', $w, $h)",
  '  if (-not (Test-Path -LiteralPath $tmp)) { throw "PowerPoint failed to export slide PNG." }',
  '  $bytes = [System.IO.File]::ReadAllBytes($tmp)',
  '  $b64 = [System.Convert]::ToBase64String($bytes)',
  '  $out = @{',
  '    ok = $true',
  '    slideIndex = $slideIdx',
  '    slideCount = [int]$pres.Slides.Count',
  "    mimeType = 'image/png'",
  '    dataBase64 = $b64',
  '    widthPx = $w',
  '    heightPx = $h',
  '  }',
  '  Write-Output ($out | ConvertTo-Json -Depth 4 -Compress)',
  '} catch {',
  '  $errObj = @{ ok = $false; error = $_.Exception.Message }',
  '  Write-Output ($errObj | ConvertTo-Json -Depth 4 -Compress)',
  '  exit 1',
  '} finally {',
  '  if ($tmp -and (Test-Path -LiteralPath $tmp)) {',
  '    try { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue } catch {}',
  '  }',
  '  if ($app -and [System.Runtime.InteropServices.Marshal]::IsComObject($app)) {',
  '    try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) } catch {}',
  '  }',
  '}',
].join('\n');

const WIN_PPT_READ_NOTES_SCRIPT = [
  ...PPT_RESOLVE_HELPERS,
  '$app = $null',
  'try {',
  "  $app = [System.Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')",
  '  $pres = Resolve-Presentation $app ([string]$req.fileName)',
  '  $slideIdx = Resolve-SlideIndex $app $pres $req.slideIndex',
  '  $slide = $pres.Slides.Item($slideIdx)',
  '  $body = Find-NotesBodyShape $slide $false',
  '  $notes = ""',
  '  if ($body) {',
  '    try {',
  '      $rawText = [string]$body.TextFrame.TextRange.Text',
  "      $notes = $rawText -replace \"`r`n\", \"`n\" -replace \"`r\", \"`n\"",
  '    } catch {}',
  '  }',
  '  $out = @{',
  '    ok = $true',
  '    slideIndex = $slideIdx',
  '    slideCount = [int]$pres.Slides.Count',
  '    notes = $notes',
  '    hasNotes = ($notes.Trim().Length -gt 0)',
  '  }',
  '  Write-Output ($out | ConvertTo-Json -Depth 4 -Compress)',
  '} catch {',
  '  $errObj = @{ ok = $false; error = $_.Exception.Message }',
  '  Write-Output ($errObj | ConvertTo-Json -Depth 4 -Compress)',
  '  exit 1',
  '} finally {',
  '  if ($app -and [System.Runtime.InteropServices.Marshal]::IsComObject($app)) {',
  '    try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) } catch {}',
  '  }',
  '}',
].join('\n');

const WIN_PPT_SET_NOTES_SCRIPT = [
  ...PPT_RESOLVE_HELPERS,
  '$app = $null',
  'try {',
  "  $app = [System.Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')",
  '  $pres = Resolve-Presentation $app ([string]$req.fileName)',
  '  $slideIdx = Resolve-SlideIndex $app $pres $req.slideIndex',
  '  $slide = $pres.Slides.Item($slideIdx)',
  '  $body = Find-NotesBodyShape $slide $true',
  '  if (-not $body) { throw "Notes body placeholder not available on slide $slideIdx." }',
  '  $prevRaw = ""',
  '  try { $prevRaw = [string]$body.TextFrame.TextRange.Text } catch {}',
  "  $prev = $prevRaw -replace \"`r`n\", \"`n\" -replace \"`r\", \"`n\"",
  "  $incoming = ([string]$req.notes) -replace \"`r`n\", \"`n\" -replace \"`r\", \"`n\"",
  "  $mode = if ($req.mode -eq 'append') { 'append' } else { 'replace' }",
  '  $finalNorm = if ($mode -eq "append" -and $prev.Trim().Length -gt 0) {',
  '    if ($incoming.Trim().Length -gt 0) { $prev.TrimEnd() + "`n" + $incoming } else { $prev }',
  '  } else {',
  '    $incoming',
  '  }',
  "  $finalForPpt = $finalNorm -replace \"`n\", \"`r\"",
  '  $body.TextFrame.TextRange.Text = $finalForPpt',
  '  $out = @{',
  '    ok = $true',
  '    slideIndex = $slideIdx',
  '    previousNotes = $prev',
  '    notes = $finalNorm',
  '  }',
  '  Write-Output ($out | ConvertTo-Json -Depth 4 -Compress)',
  '} catch {',
  '  $errObj = @{ ok = $false; error = $_.Exception.Message }',
  '  Write-Output ($errObj | ConvertTo-Json -Depth 4 -Compress)',
  '  exit 1',
  '} finally {',
  '  if ($app -and [System.Runtime.InteropServices.Marshal]::IsComObject($app)) {',
  '    try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) } catch {}',
  '  }',
  '}',
].join('\n');

export function exportPptSlideImageViaCom(
  req: PptRenderSlideComRequest,
): Promise<PptRenderSlideComResponse> {
  return runPowerShellPpt<PptRenderSlideComResponse>(
    WIN_PPT_RENDER_SCRIPT,
    req,
    '导出 PowerPoint 幻灯片预览图失败',
  );
}

export function readPptNotesViaCom(
  req: PptReadNotesComRequest,
): Promise<PptReadNotesComResponse> {
  return runPowerShellPpt<PptReadNotesComResponse>(
    WIN_PPT_READ_NOTES_SCRIPT,
    req,
    '读取 PowerPoint 演讲备注失败',
  );
}

export function setPptNotesViaCom(
  req: PptSetNotesComRequest,
): Promise<PptSetNotesComResponse> {
  return runPowerShellPpt<PptSetNotesComResponse>(
    WIN_PPT_SET_NOTES_SCRIPT,
    req,
    '写入 PowerPoint 演讲备注失败',
  );
}

const WIN_PPT_ZORDER_SCRIPT = [
  ...PPT_RESOLVE_HELPERS,
  'function Find-ShapeByIdRec($shapes, $wantId) {',
  '  foreach ($sh in $shapes) {',
  '    try {',
  '      if ([string]$sh.Id -eq [string]$wantId) { return $sh }',
  '      if ($sh.Type -eq 6) {',
  '        $nested = Find-ShapeByIdRec $sh.GroupItems $wantId',
  '        if ($nested) { return $nested }',
  '      }',
  '    } catch {}',
  '  }',
  '  return $null',
  '}',
  'function Collect-ShapesByNameRec($shapes, $wantName, $bucket) {',
  '  foreach ($sh in $shapes) {',
  '    try {',
  '      if ([string]$sh.Name -eq [string]$wantName) { [void]$bucket.Add($sh) }',
  '      if ($sh.Type -eq 6) {',
  '        Collect-ShapesByNameRec $sh.GroupItems $wantName $bucket',
  '      }',
  '    } catch {}',
  '  }',
  '}',
  'function Find-ShapeRecursive($shapes, $wantId, $wantName) {',
  '  if ($wantId -and -not [string]::IsNullOrWhiteSpace([string]$wantId)) {',
  '    return (Find-ShapeByIdRec $shapes ([string]$wantId))',
  '  }',
  '  if ($wantName -and -not [string]::IsNullOrWhiteSpace([string]$wantName)) {',
  '    $matches = New-Object System.Collections.ArrayList',
  '    Collect-ShapesByNameRec $shapes ([string]$wantName) $matches',
  '    if ($matches.Count -gt 1) {',
  '      throw "Multiple shapes share the name \'$wantName\' ($($matches.Count) matches); please specify shapeId."',
  '    }',
  '    if ($matches.Count -eq 1) { return $matches[0] }',
  '  }',
  '  return $null',
  '}',
  '$app = $null',
  'try {',
  "  $app = [System.Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')",
  '  $pres = Resolve-Presentation $app ([string]$req.fileName)',
  '  $slideIdx = Resolve-SlideIndex $app $pres $req.slideIndex',
  '  $slide = $pres.Slides.Item($slideIdx)',
  '  $sh = Find-ShapeRecursive $slide.Shapes ([string]$req.shapeId) ([string]$req.shapeName)',
  '  if (-not $sh) { throw "Target shape not found on slide $slideIdx." }',
  '  $prevPos = [int]$sh.ZOrderPosition',
  '  if ($req.restoreZOrderPosition -and [int]$req.restoreZOrderPosition -ge 1) {',
  '    $targetPos = [Math]::Max(1, [Math]::Min([int]$slide.Shapes.Count, [int]$req.restoreZOrderPosition))',
  '    $maxSteps = [int]$slide.Shapes.Count + 2',
  '    $step = 0',
  '    while ([int]$sh.ZOrderPosition -lt $targetPos -and $step -lt $maxSteps) {',
  '      $sh.ZOrder(2)',
  '      $step++',
  '    }',
  '    while ([int]$sh.ZOrderPosition -gt $targetPos -and $step -lt $maxSteps) {',
  '      $sh.ZOrder(3)',
  '      $step++',
  '    }',
  '  } else {',
  '    $cmd = switch ([string]$req.zOrder) {',
  "      'BringToFront' { 0 }",
  "      'SendToBack' { 1 }",
  "      'BringForward' { 2 }",
  "      'SendBackward' { 3 }",
  '      default { throw "Unsupported zOrder command." }',
  '    }',
  '    $sh.ZOrder($cmd)',
  '  }',
  '  $curPos = [int]$sh.ZOrderPosition',
  '  $out = @{',
  '    ok = $true',
  "    method = 'com'",
  '    slideIndex = $slideIdx',
  '    shapeId = [string]$sh.Id',
  '    shapeName = [string]$sh.Name',
  '    previousZOrderPosition = $prevPos',
  '    currentZOrderPosition = $curPos',
  '    zOrder = [string]$req.zOrder',
  '  }',
  '  Write-Output ($out | ConvertTo-Json -Depth 4 -Compress)',
  '} catch {',
  '  $errObj = @{ ok = $false; error = $_.Exception.Message }',
  '  Write-Output ($errObj | ConvertTo-Json -Depth 4 -Compress)',
  '  exit 1',
  '} finally {',
  '  if ($app -and [System.Runtime.InteropServices.Marshal]::IsComObject($app)) {',
  '    try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) } catch {}',
  '  }',
  '}',
].join('\n');

export function setPptShapeZOrderViaCom(
  req: PptZOrderComRequest,
): Promise<PptZOrderComResponse> {
  return runPowerShellPpt<PptZOrderComResponse>(
    WIN_PPT_ZORDER_SCRIPT,
    req,
    '调整 PowerPoint 形状图层顺序失败',
  );
}
