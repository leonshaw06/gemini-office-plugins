import { execFile } from 'node:child_process';

export interface PptComCropState {
  shapeLeft: number;
  shapeTop: number;
  shapeWidth: number;
  shapeHeight: number;
  pictureWidth: number;
  pictureHeight: number;
  pictureOffsetX: number;
  pictureOffsetY: number;
  lockAspectRatio: number;
}

export interface PptRelativeTrim {
  left: number;
  top: number;
  right: number;
  bottom: number;
}

export interface PptCropComRequest {
  slideIndex: number;
  shapeId?: string;
  shapeName?: string;
  fileName?: string;
  crop?: PptRelativeTrim;
  restoreCrop?: PptComCropState;
  dryRun?: boolean;
}

export interface PptCropComResponse {
  ok: boolean;
  unsupported?: boolean;
  method?: 'com-lossless';
  shapeId?: string;
  shapeName?: string;
  previousCrop?: PptComCropState;
  nextCrop?: PptComCropState;
  appliedCrop?: PptComCropState;
  error?: string;
}

/**
 * Computes pixel-locked PowerPoint PictureFormat.Crop target geometry from the
 * currently visible shape frame and relative trim fractions [0..0.9).
 * Preserves existing crop, picture scale, and on-slide pixel positions even for
 * asymmetric trims and previously cropped pictures.
 */
export function computeNextCropState(
  prev: PptComCropState,
  trim: PptRelativeTrim,
): PptComCropState {
  const fL = Math.max(0, Math.min(0.9, trim.left));
  const fT = Math.max(0, Math.min(0.9, trim.top));
  const fR = Math.max(0, Math.min(0.9, trim.right));
  const fB = Math.max(0, Math.min(0.9, trim.bottom));
  if (fL + fR >= 0.95 || fT + fB >= 0.95) {
    throw new Error('裁剪比例过大，至少需保留 5% 图像宽高。');
  }

  const shapeLeft = prev.shapeLeft + fL * prev.shapeWidth;
  const shapeTop = prev.shapeTop + fT * prev.shapeHeight;
  const shapeWidth = prev.shapeWidth * (1 - fL - fR);
  const shapeHeight = prev.shapeHeight * (1 - fT - fB);
  const pictureOffsetX = prev.pictureOffsetX + ((fR - fL) * prev.shapeWidth) / 2;
  const pictureOffsetY = prev.pictureOffsetY + ((fB - fT) * prev.shapeHeight) / 2;

  return {
    shapeLeft: Number(shapeLeft.toFixed(3)),
    shapeTop: Number(shapeTop.toFixed(3)),
    shapeWidth: Number(shapeWidth.toFixed(3)),
    shapeHeight: Number(shapeHeight.toFixed(3)),
    pictureWidth: Number(prev.pictureWidth.toFixed(3)),
    pictureHeight: Number(prev.pictureHeight.toFixed(3)),
    pictureOffsetX: Number(pictureOffsetX.toFixed(3)),
    pictureOffsetY: Number(pictureOffsetY.toFixed(3)),
    lockAspectRatio: prev.lockAspectRatio,
  };
}

const WIN_PPT_CROP_SCRIPT = [
  "$ErrorActionPreference = 'Stop'",
  '[Console]::OutputEncoding = [System.Text.Encoding]::UTF8',
  '$raw = [System.Text.Encoding]::UTF8.GetString([System.Convert]::FromBase64String($env:GEMINI_PPT_CROP_PAYLOAD))',
  '$req = $raw | ConvertFrom-Json',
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
  'function Read-CropState($sh) {',
  '  $cr = $sh.PictureFormat.Crop',
  '  return @{',
  '    shapeLeft = [double]$cr.ShapeLeft',
  '    shapeTop = [double]$cr.ShapeTop',
  '    shapeWidth = [double]$cr.ShapeWidth',
  '    shapeHeight = [double]$cr.ShapeHeight',
  '    pictureWidth = [double]$cr.PictureWidth',
  '    pictureHeight = [double]$cr.PictureHeight',
  '    pictureOffsetX = [double]$cr.PictureOffsetX',
  '    pictureOffsetY = [double]$cr.PictureOffsetY',
  '    lockAspectRatio = [int]$sh.LockAspectRatio',
  '  }',
  '}',
  '$app = $null',
  'try {',
  "  $app = [System.Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')",
  '  $pres = $null',
  '  if ($req.fileName -and -not [string]::IsNullOrWhiteSpace([string]$req.fileName)) {',
  '    foreach ($p in $app.Presentations) {',
  '      try {',
  '        if ([string]::Equals([string]$p.Name, [string]$req.fileName, [System.StringComparison]::OrdinalIgnoreCase)) {',
  '          $pres = $p; break',
  '        }',
  '      } catch {}',
  '    }',
  '    if (-not $pres) { throw "Target PowerPoint presentation \'$($req.fileName)\' is not open." }',
  '  } else {',
  '    $pres = $app.ActivePresentation',
  '  }',
  '  if (-not $pres) { throw "No active presentation found in PowerPoint." }',
  '  $slideIdx = [int]$req.slideIndex',
  '  if ($slideIdx -lt 1 -or $slideIdx -gt $pres.Slides.Count) { throw "Slide index out of range." }',
  '  $slide = $pres.Slides.Item($slideIdx)',
  '  $sh = Find-ShapeRecursive $slide.Shapes ([string]$req.shapeId) ([string]$req.shapeName)',
  '  if (-not $sh) { throw "Target shape not found on slide." }',
  '  $prev = Read-CropState $sh',
  '  $next = $req.nextCrop',
  '  if ($req.restoreCrop) {',
  '    $target = $req.restoreCrop',
  '  } elseif ($req.crop) {',
  '    $fL = [double]$req.crop.left',
  '    $fT = [double]$req.crop.top',
  '    $fR = [double]$req.crop.right',
  '    $fB = [double]$req.crop.bottom',
  '    $sw = [double]$prev.shapeWidth',
  '    $shg = [double]$prev.shapeHeight',
  '    $target = @{',
  '      shapeLeft = [Math]::Round([double]$prev.shapeLeft + $fL * $sw, 3)',
  '      shapeTop = [Math]::Round([double]$prev.shapeTop + $fT * $shg, 3)',
  '      shapeWidth = [Math]::Round($sw * (1.0 - $fL - $fR), 3)',
  '      shapeHeight = [Math]::Round($shg * (1.0 - $fT - $fB), 3)',
  '      pictureWidth = [Math]::Round([double]$prev.pictureWidth, 3)',
  '      pictureHeight = [Math]::Round([double]$prev.pictureHeight, 3)',
  '      pictureOffsetX = [Math]::Round([double]$prev.pictureOffsetX + (($fR - $fL) * $sw / 2.0), 3)',
  '      pictureOffsetY = [Math]::Round([double]$prev.pictureOffsetY + (($fB - $fT) * $shg / 2.0), 3)',
  '      lockAspectRatio = [int]$prev.lockAspectRatio',
  '    }',
  '  } else {',
  '    $target = $prev',
  '  }',
  '  $applied = $null',
  '  if (-not [bool]$req.dryRun) {',
  '    $oldLock = [int]$sh.LockAspectRatio',
  '    $cr = $sh.PictureFormat.Crop',
  '    try {',
  '      $sh.LockAspectRatio = 0',
  '      $cr.ShapeWidth = [single]$target.shapeWidth',
  '      $cr.ShapeHeight = [single]$target.shapeHeight',
  '      $cr.ShapeLeft = [single]$target.shapeLeft',
  '      $cr.ShapeTop = [single]$target.shapeTop',
  '      $cr.PictureWidth = [single]$target.pictureWidth',
  '      $cr.PictureHeight = [single]$target.pictureHeight',
  '      $cr.PictureOffsetX = [single]$target.pictureOffsetX',
  '      $cr.PictureOffsetY = [single]$target.pictureOffsetY',
  '    } finally {',
  '      try { $sh.LockAspectRatio = $oldLock } catch {}',
  '    }',
  '    $applied = Read-CropState $sh',
  '  }',
  '  $out = @{',
  '    ok = $true',
  "    method = 'com-lossless'",
  '    shapeId = [string]$sh.Id',
  '    shapeName = [string]$sh.Name',
  '    previousCrop = $prev',
  '    nextCrop = $target',
  '    appliedCrop = $applied',
  '  }',
  '  Write-Output ($out | ConvertTo-Json -Depth 6 -Compress)',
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

export function applyPptCropViaCom(req: PptCropComRequest): Promise<PptCropComResponse> {
  if (process.platform !== 'win32') {
    return Promise.resolve({
      ok: false,
      unsupported: true,
      error: '当前操作系统不支持 Windows PowerPoint COM 原生无损裁剪。',
    });
  }

  const payloadB64 = Buffer.from(JSON.stringify(req), 'utf8').toString('base64');

  return new Promise((resolve) => {
    execFile(
      'powershell.exe',
      ['-NoProfile', '-NonInteractive', '-STA', '-Command', WIN_PPT_CROP_SCRIPT],
      {
        env: { ...process.env, GEMINI_PPT_CROP_PAYLOAD: payloadB64 },
        encoding: 'utf8',
        windowsHide: true,
        timeout: 12_000,
      },
      (err, stdout, stderr) => {
        const rawOut = (stdout || '').trim();
        if (rawOut) {
          try {
            const parsed = JSON.parse(rawOut) as PptCropComResponse;
            resolve(parsed);
            return;
          } catch {
            // fall through to generic error reporting
          }
        }
        resolve({
          ok: false,
          error: (stderr || err?.message || '调用 PowerPoint COM 裁剪失败').trim(),
        });
      },
    );
  });
}
