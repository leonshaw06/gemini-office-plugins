import { execFile, spawn, type ChildProcessWithoutNullStreams } from 'node:child_process';
import readline from 'node:readline';
import type { PptComCropState, PptRelativeTrim } from './pptCropCom.js';

export type ComVisualHost = 'word' | 'excel';

export interface OfficeVisualSelectionInfo {
  host: ComVisualHost;
  shapeKind: 'inline' | 'floating' | 'chart' | 'shape';
  shapeId: string;
  shapeName: string;
  shapeType: string;
  typeLabel: string;
  widthPt: number;
  heightPt: number;
  leftPt?: number;
  topPt?: number;
  altText?: string;
  sheetName?: string;
  pageNumber?: number;
  inlineIndex?: number;
  fileName?: string;
  count: number;
  summaryText?: string;
}

export interface OfficeVisualSelectionResponse {
  ok: boolean;
  unsupported?: boolean;
  visual?: OfficeVisualSelectionInfo | null;
  error?: string;
}

export interface OfficeCropComRequest {
  host: ComVisualHost;
  fileName?: string;
  sheetName?: string;
  shapeId?: string;
  shapeName?: string;
  inlineIndex?: number;
  crop?: PptRelativeTrim;
  restoreCrop?: PptComCropState;
  dryRun?: boolean;
}

export interface OfficeCropComResponse {
  ok: boolean;
  unsupported?: boolean;
  method?: 'com-lossless';
  shapeId?: string;
  shapeName?: string;
  isInline?: boolean;
  previousCrop?: PptComCropState;
  nextCrop?: PptComCropState;
  appliedCrop?: PptComCropState;
  error?: string;
}

export interface OfficeExportVisualResponse {
  ok: boolean;
  unsupported?: boolean;
  mimeType?: string;
  dataBase64?: string;
  error?: string;
}

function runPowerShellJson<T>(
  script: string,
  payload: unknown,
  timeoutMs = 12_000,
): Promise<T | { ok: false; unsupported?: boolean; error: string }> {
  if (process.platform !== 'win32') {
    return Promise.resolve({
      ok: false,
      unsupported: true,
      error: '当前操作系统不支持 Windows Office COM。',
    });
  }
  const payloadB64 = Buffer.from(JSON.stringify(payload), 'utf8').toString('base64');
  return new Promise((resolve) => {
    execFile(
      'powershell.exe',
      ['-NoProfile', '-NonInteractive', '-STA', '-Command', script],
      {
        env: { ...process.env, GEMINI_OFFICE_COM_PAYLOAD: payloadB64 },
        encoding: 'utf8',
        windowsHide: true,
        timeout: timeoutMs,
      },
      (err, stdout, stderr) => {
        const rawOut = (stdout || '').trim();
        if (rawOut) {
          try {
            resolve(JSON.parse(rawOut) as T);
            return;
          } catch {
            // fall through
          }
        }
        resolve({
          ok: false,
          error: (stderr || err?.message || '调用 Office COM 失败').trim(),
        });
      },
    );
  });
}

const INSPECT_WORKER_SCRIPT = [
  "$ErrorActionPreference = 'Stop'",
  '[Console]::InputEncoding = New-Object System.Text.UTF8Encoding($false)',
  '[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)',
  'Add-Type -AssemblyName Microsoft.VisualBasic',
  'function Get-ShapeTypeLabel($t, $isInlineWord) {',
  '  if ($isInlineWord) {',
  '    switch ([int]$t) {',
  "      3 { return '图片' }",
  "      4 { return '链接图片' }",
  "      12 { return '图表' }",
  "      15 { return 'SmartArt' }",
  "      1 { return '嵌入对象' }",
  "      2 { return '链接对象' }",
  "      5 { return '分隔线' }",
  "      default { return '图形对象' }",
  '    }',
  '  }',
  '  switch ([int]$t) {',
  "    13 { return '图片' }",
  "    11 { return '链接图片' }",
  "    3 { return '图表' }",
  "    6 { return '组合图' }",
  "    24 { return 'SmartArt' }",
  "    21 { return '图示' }",
  "    28 { return '矢量图' }",
  "    30 { return '3D 模型' }",
  "    5 { return '自由图形' }",
  "    9 { return '线条' }",
  "    7 { return '嵌入对象' }",
  "    10 { return '链接对象' }",
  "    16 { return '媒体' }",
  "    22 { return '墨迹' }",
  "    23 { return '墨迹' }",
  "    1 { return '图形' }",
  "    2 { return '标注' }",
  "    14 { return '占位对象' }",
  "    default { return '图形对象' }",
  '  }',
  '}',
  'function Handle-InspectVisual($req) {',
  '  $app = $null',
  '  try {',
  "    if ($req.host -eq 'word') {",
  "      $app = [System.Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')",
  '      $sel = $app.ActiveWindow.Selection',
  '      if (-not $sel) { return @{ ok = $true; visual = $null } }',
  '      $doc = $app.ActiveDocument',
  '      $docName = if ($doc) { [string]$doc.Name } else { "" }',
  '      if ($req.fileName -and -not [string]::IsNullOrWhiteSpace([string]$req.fileName)) {',
  '        if (-not [string]::Equals($docName, [string]$req.fileName, [System.StringComparison]::OrdinalIgnoreCase)) {',
  '          return @{ ok = $true; visual = $null }',
  '        }',
  '      }',
  '      $sr = $null',
  '      try { $sr = $sel.ShapeRange } catch {}',
  '      if ($sr -and $sr.Count -gt 0) {',
  '        $sh = $sr.Item(1)',
  '        $shType = [int]$sh.Type',
  '        if ($sr.Count -eq 1 -and $shType -eq 17) {',
  '          try { if ($sh.TextFrame.HasText -ne 0 -and ([string]$sh.TextFrame.TextRange.Text).Trim().Length -gt 0) { return @{ ok = $true; visual = $null } } } catch {}',
  '        }',
  '        $pureVisual = @(13,11,3,6,24,21,28,30,5,9,7,10,16,22,23)',
  '        if ($sr.Count -eq 1 -and ($pureVisual -notcontains $shType)) {',
  '          try { if ($sh.TextFrame.HasText -ne 0 -and ([string]$sh.TextFrame.TextRange.Text).Trim().Length -gt 0) { return @{ ok = $true; visual = $null } } } catch {}',
  '        }',
  '        $alt = ""',
  '        try { $t1 = [string]$sh.Title; $t2 = [string]$sh.AlternativeText; $alt = ((@($t1, $t2) | Where-Object { $_ -and $_.Trim() }) -join " — ") } catch {}',
  '        $pageNum = 0',
  '        try { $pageNum = [int]$sel.Information(3) } catch {}',
  '        return @{',
  '          ok = $true',
  '          visual = @{',
  "            host = 'word'",
  "            shapeKind = 'floating'",
  '            shapeId = [string]$sh.ID',
  '            shapeName = [string]$sh.Name',
  '            shapeType = [string]$shType',
  '            typeLabel = (Get-ShapeTypeLabel $shType $false)',
  '            widthPt = [double]$sh.Width',
  '            heightPt = [double]$sh.Height',
  '            altText = $alt',
  '            pageNumber = $pageNum',
  '            fileName = $docName',
  '            count = [int]$sr.Count',
  '          }',
  '        }',
  '      }',
  '      $ils = $null',
  '      try { $ils = $sel.InlineShapes } catch {}',
  '      if ($ils -and $ils.Count -gt 0) {',
  '        $il = $ils.Item(1)',
  '        $ilType = [int]$il.Type',
  '        $alt = ""',
  '        try { $t1 = [string]$il.Title; $t2 = [string]$il.AlternativeText; $alt = ((@($t1, $t2) | Where-Object { $_ -and $_.Trim() }) -join " — ") } catch {}',
  '        $pageNum = 0',
  '        try { $pageNum = [int]$il.Range.Information(3) } catch {}',
  '        $rStart = [int]$il.Range.Start',
  '        $ilIdx = 0',
  '        try {',
  '          for ($i = 1; $i -le $doc.InlineShapes.Count; $i++) {',
  '            if ([int]$doc.InlineShapes.Item($i).Range.Start -eq $rStart) { $ilIdx = $i; break }',
  '          }',
  '        } catch {}',
  '        return @{',
  '          ok = $true',
  '          visual = @{',
  "            host = 'word'",
  "            shapeKind = 'inline'",
  '            shapeId = "inline_" + $ilIdx',
  '            shapeName = (Get-ShapeTypeLabel $ilType $true) + $(if ($ilIdx -gt 0) { " " + $ilIdx } else { "" })',
  '            shapeType = [string]$ilType',
  '            typeLabel = (Get-ShapeTypeLabel $ilType $true)',
  '            widthPt = [double]$il.Width',
  '            heightPt = [double]$il.Height',
  '            altText = $alt',
  '            pageNumber = $pageNum',
  '            inlineIndex = $ilIdx',
  '            fileName = $docName',
  '            count = [int]$ils.Count',
  '          }',
  '        }',
  '      }',
  '      return @{ ok = $true; visual = $null }',
  '    }',
  "    if ($req.host -eq 'excel') {",
  "      $app = [System.Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')",
  '      $sel = $app.Selection',
  '      if (-not $sel) { return @{ ok = $true; visual = $null } }',
  '      $tn = [Microsoft.VisualBasic.Information]::TypeName($sel)',
  "      if ($tn -eq 'Range') { return @{ ok = $true; visual = $null } }",
  '      $wb = $app.ActiveWorkbook',
  '      $wbName = if ($wb) { [string]$wb.Name } else { "" }',
  '      if ($req.fileName -and -not [string]::IsNullOrWhiteSpace([string]$req.fileName)) {',
  '        if (-not [string]::Equals($wbName, [string]$req.fileName, [System.StringComparison]::OrdinalIgnoreCase)) {',
  '          return @{ ok = $true; visual = $null }',
  '        }',
  '      }',
  '      $wsName = if ($app.ActiveSheet) { [string]$app.ActiveSheet.Name } else { "" }',
      '      $activeChart = $null',
      '      try { $activeChart = $app.ActiveChart } catch {}',
      '      if ($activeChart -and ($tn -match "Chart")) {',
      '        $co = $null',
      '        try { $co = $activeChart.Parent } catch {}',
      '        $coType = if ($co) { try { [Microsoft.VisualBasic.Information]::TypeName($co) } catch { "" } } else { "" }',
      '        if ($co -and $coType -eq "ChartObject") {',
      '          $chartSheetName = $wsName',
      '          try { $chartSheetName = [string]$co.Parent.Name } catch {}',
      '          $chartShapeId = ""',
      '          try { $chartShapeId = [string]$co.ShapeRange.Item(1).ID } catch { $chartShapeId = [string]$co.Name }',
      '          return @{',
      '            ok = $true',
      '            visual = @{',
      "              host = 'excel'",
      "              shapeKind = 'chart'",
      '              shapeId = $chartShapeId',
      '              shapeName = [string]$co.Name',
      "              shapeType = 'Chart'",
      "              typeLabel = '图表'",
      '              leftPt = [double]$co.Left',
      '              topPt = [double]$co.Top',
      '              widthPt = [double]$co.Width',
      '              heightPt = [double]$co.Height',
      '              sheetName = $chartSheetName',
      '              fileName = $wbName',
      '              count = 1',
      '            }',
      '          }',
      '        }',
      '        $csName = try { [string]$activeChart.Name } catch { $wsName }',
      '        $cw = 600.0; $ch = 400.0',
      '        try { $cw = [double]$activeChart.ChartArea.Width; $ch = [double]$activeChart.ChartArea.Height } catch {}',
      '        return @{',
      '          ok = $true',
      '          visual = @{',
      "            host = 'excel'",
      "            shapeKind = 'chart'",
      '            shapeId = "chartsheet:" + $csName',
      '            shapeName = $csName',
      "            shapeType = 'ChartSheet'",
      "            typeLabel = '图表工作表'",
      '            leftPt = 0.0',
      '            topPt = 0.0',
      '            widthPt = $cw',
      '            heightPt = $ch',
      '            sheetName = $csName',
      '            fileName = $wbName',
      '            count = 1',
      '          }',
      '        }',
      '      }',
  '      $sr = $null',
  '      try { $sr = $sel.ShapeRange } catch {}',
  '      if (-not $sr) {',
  '        try { $nm = [string]$sel.Name; if ($nm) { $sr = $app.ActiveSheet.Shapes.Range(@($nm)) } } catch {}',
  '      }',
  '      if (-not $sr -or $sr.Count -lt 1) { return @{ ok = $true; visual = $null } }',
  '      $pureVisual = @(13,11,3,6,24,21,28,30,5,9,7,10,16,22,23)',
  '      $nonTextShapes = @()',
  '      for ($i = 1; $i -le $sr.Count; $i++) {',
  '        $item = $sr.Item($i)',
  '        $it = [int]$item.Type',
  '        if ($pureVisual -contains $it) {',
  '          $nonTextShapes += $item',
  '        } else {',
  '          $hasTxt = $false',
  '          try { if ($item.TextFrame2.HasText -ne 0 -and ([string]$item.TextFrame2.TextRange.Text).Trim().Length -gt 0) { $hasTxt = $true } } catch {}',
  '          if (-not $hasTxt -and $it -ne 17) { $nonTextShapes += $item }',
  '        }',
  '      }',
  '      if ($nonTextShapes.Count -eq 0) { return @{ ok = $true; visual = $null } }',
  '      $primary = $nonTextShapes[0]',
  '      $pType = [int]$primary.Type',
  '      $minL = [double]::PositiveInfinity; $minT = [double]::PositiveInfinity',
  '      $maxR = [double]::NegativeInfinity; $maxB = [double]::NegativeInfinity',
  '      foreach ($ns in $nonTextShapes) {',
  '        $l = [double]$ns.Left; $t = [double]$ns.Top; $w = [double]$ns.Width; $h = [double]$ns.Height',
  '        if ($l -lt $minL) { $minL = $l }; if ($t -lt $minT) { $minT = $t }',
  '        if (($l + $w) -gt $maxR) { $maxR = $l + $w }; if (($t + $h) -gt $maxB) { $maxB = $t + $h }',
  '      }',
  '      $alt = ""',
  '      try { $t1 = [string]$primary.Title; $t2 = [string]$primary.AlternativeText; $alt = ((@($t1, $t2) | Where-Object { $_ -and $_.Trim() }) -join " — ") } catch {}',
  '      $shapeKindVal = if ($pType -eq 3) { "chart" } else { "shape" }',
  '      return @{',
  '        ok = $true',
  '        visual = @{',
  "          host = 'excel'",
  '          shapeKind = $shapeKindVal',
  '          shapeId = [string]$primary.ID',
  '          shapeName = [string]$primary.Name',
  '          shapeType = [string]$pType',
  '          typeLabel = (Get-ShapeTypeLabel $pType $false)',
  '          leftPt = $minL',
  '          topPt = $minT',
  '          widthPt = ($maxR - $minL)',
  '          heightPt = ($maxB - $minT)',
  '          altText = $alt',
  '          sheetName = $wsName',
  '          fileName = $wbName',
  '          count = $nonTextShapes.Count',
  '        }',
  '      }',
  '    }',
  '    return @{ ok = $false; error = "Unsupported host" }',
  '  } catch {',
  '    return @{ ok = $false; error = $_.Exception.Message }',
  '  } finally {',
  '    if ($app -and [System.Runtime.InteropServices.Marshal]::IsComObject($app)) {',
  '      try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) } catch {}',
  '    }',
  '  }',
  '}',
  'while ($true) {',
  '  $line = [Console]::In.ReadLine()',
  '  if ($null -eq $line) { break }',
  '  if (-not $line) { continue }',
  '  $sep = $line.IndexOf("`t")',
  '  if ($sep -le 0) { continue }',
  '  $reqId = $line.Substring(0, $sep)',
  '  $b64 = $line.Substring($sep + 1)',
  '  try {',
  '    $raw = [System.Text.Encoding]::UTF8.GetString([System.Convert]::FromBase64String($b64))',
  '    $req = $raw | ConvertFrom-Json',
  '    $res = Handle-InspectVisual $req',
  '  } catch {',
  '    $res = @{ ok = $false; error = $_.Exception.Message }',
  '  }',
  '  $json = ($res | ConvertTo-Json -Depth 5 -Compress)',
  '  [Console]::Out.WriteLine($reqId + "`t" + $json)',
  '  [Console]::Out.Flush()',
  '}',
].join('\n');

class PersistentInspectComWorker {
  private child: ChildProcessWithoutNullStreams | null = null;
  private rl: readline.Interface | null = null;
  private nextId = 1;
  private pending = new Map<
    string,
    {
      resolve: (val: OfficeVisualSelectionResponse) => void;
      timer: NodeJS.Timeout;
    }
  >();
  private queue: Promise<void> = Promise.resolve();
  private exitHookRegistered = false;

  private ensureStarted(): ChildProcessWithoutNullStreams {
    if (this.child && !this.child.killed && this.child.exitCode === null) {
      return this.child;
    }
    this.cleanup('Office COM 检测进程重启');
    const child = spawn(
      'powershell.exe',
      ['-NoProfile', '-NonInteractive', '-STA', '-Command', INSPECT_WORKER_SCRIPT],
      {
        stdio: ['pipe', 'pipe', 'pipe'],
        windowsHide: true,
      },
    );
    this.child = child;
    const rl = readline.createInterface({ input: child.stdout, crlfDelay: Infinity });
    this.rl = rl;
    rl.on('line', (line) => {
      const sep = line.indexOf('\t');
      if (sep <= 0) return;
      const id = line.slice(0, sep);
      const rawJson = line.slice(sep + 1).trim();
      const entry = this.pending.get(id);
      if (!entry) return;
      this.pending.delete(id);
      clearTimeout(entry.timer);
      try {
        entry.resolve(JSON.parse(rawJson) as OfficeVisualSelectionResponse);
      } catch {
        entry.resolve({ ok: false, error: '解析 Office COM 返回 JSON 失败' });
      }
    });
    child.stderr.on('data', () => {
      // Drain stderr so PowerShell never blocks on a full pipe
    });
    child.on('exit', () => {
      if (this.child === child) {
        this.cleanup('Office COM 检测进程已退出');
      }
    });
    child.on('error', (err) => {
      if (this.child === child) {
        this.cleanup(err.message || 'Office COM 检测进程启动失败');
      }
    });
    if (!this.exitHookRegistered) {
      this.exitHookRegistered = true;
      process.once('exit', () => {
        this.dispose();
      });
    }
    return child;
  }

  private cleanup(reason: string): void {
    const oldChild = this.child;
    const oldRl = this.rl;
    this.child = null;
    this.rl = null;
    try {
      oldRl?.close();
    } catch {
      // ignore
    }
    if (oldChild && oldChild.exitCode === null && !oldChild.killed) {
      try {
        oldChild.kill();
      } catch {
        // ignore
      }
    }
    for (const [id, entry] of this.pending.entries()) {
      this.pending.delete(id);
      clearTimeout(entry.timer);
      entry.resolve({ ok: false, error: reason });
    }
  }

  dispose(): void {
    this.cleanup('Office COM 检测进程已关闭');
  }

  request(
    payload: { host: ComVisualHost; fileName?: string },
    timeoutMs = 3500,
  ): Promise<OfficeVisualSelectionResponse> {
    if (process.platform !== 'win32') {
      return Promise.resolve({
        ok: false,
        unsupported: true,
        error: '当前操作系统不支持 Windows Office COM。',
      });
    }
    const run = () =>
      new Promise<OfficeVisualSelectionResponse>((resolve) => {
        let child: ChildProcessWithoutNullStreams;
        try {
          child = this.ensureStarted();
        } catch (err) {
          resolve({
            ok: false,
            error: err instanceof Error ? err.message : '启动 Office COM 检测进程失败',
          });
          return;
        }
        const id = String(this.nextId++);
        const b64 = Buffer.from(JSON.stringify(payload), 'utf8').toString('base64');
        const timer = setTimeout(() => {
          const entry = this.pending.get(id);
          if (!entry) return;
          this.pending.delete(id);
          this.cleanup('Office COM 检测超时');
          entry.resolve({ ok: false, error: 'Office COM 检测超时' });
        }, timeoutMs);
        this.pending.set(id, { resolve, timer });
        try {
          child.stdin.write(`${id}\t${b64}\n`, 'utf8');
        } catch (err) {
          const entry = this.pending.get(id);
          if (entry) {
            this.pending.delete(id);
            clearTimeout(entry.timer);
            entry.resolve({
              ok: false,
              error: err instanceof Error ? err.message : '写入 Office COM 进程失败',
            });
          }
          this.cleanup('写入 Office COM 进程失败');
        }
      });

    const next = this.queue.then(run, run);
    this.queue = next.then(
      () => undefined,
      () => undefined,
    );
    return next;
  }
}

const inspectWorker = new PersistentInspectComWorker();

const OFFICE_CROP_SCRIPT = [
  "$ErrorActionPreference = 'Stop'",
  '[Console]::OutputEncoding = [System.Text.Encoding]::UTF8',
  '$raw = [System.Text.Encoding]::UTF8.GetString([System.Convert]::FromBase64String($env:GEMINI_OFFICE_COM_PAYLOAD))',
  '$req = $raw | ConvertFrom-Json',
  'function Find-ShapeByIdRec($shapes, $wantId) {',
  '  foreach ($sh in $shapes) {',
  '    try {',
  '      if ([string]$sh.ID -eq [string]$wantId) { return $sh }',
  '      if ([int]$sh.Type -eq 6) {',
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
  '      if ([int]$sh.Type -eq 6) {',
  '        Collect-ShapesByNameRec $sh.GroupItems $wantName $bucket',
  '      }',
  '    } catch {}',
  '  }',
  '}',
  'function Find-ShapeRec($shapes, $wantId, $wantName) {',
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
  'function Read-Crop($sh, $isInline) {',
  '  $cr = $sh.PictureFormat.Crop',
  '  $sl = 0.0; $st = 0.0',
  '  if (-not $isInline) {',
  '    try { $sl = [double]$cr.ShapeLeft; $st = [double]$cr.ShapeTop } catch {}',
  '  }',
  '  return @{',
  '    shapeLeft = $sl',
  '    shapeTop = $st',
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
  '  $sh = $null',
  '  $isInline = $false',
  "  if ($req.host -eq 'word') {",
  "    $app = [System.Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')",
  '    $doc = $null',
  '    if ($req.fileName -and -not [string]::IsNullOrWhiteSpace([string]$req.fileName)) {',
  '      foreach ($d in $app.Documents) {',
  '        try { if ([string]::Equals([string]$d.Name, [string]$req.fileName, [System.StringComparison]::OrdinalIgnoreCase)) { $doc = $d; break } } catch {}',
  '      }',
  '      if (-not $doc) { throw "Target Word document \'$($req.fileName)\' is not open." }',
  '    } else {',
  '      $doc = $app.ActiveDocument',
  '    }',
  '    if (-not $doc) { throw "No active Word document found." }',
  '    $hasExplicitLocator = [bool](($req.inlineIndex -and [int]$req.inlineIndex -ge 1) -or $req.shapeId -or $req.shapeName)',
  '    if ($req.inlineIndex -and [int]$req.inlineIndex -ge 1) {',
  '      if ([int]$req.inlineIndex -gt $doc.InlineShapes.Count) { throw "InlineShape index $($req.inlineIndex) out of range (1..$($doc.InlineShapes.Count))." }',
  '      $sh = $doc.InlineShapes.Item([int]$req.inlineIndex)',
  '      $isInline = $true',
  '    } elseif ($req.shapeId -or $req.shapeName) {',
  '      $sh = Find-ShapeRec $doc.Shapes ([string]$req.shapeId) ([string]$req.shapeName)',
  '    }',
  '    if (-not $sh -and -not $hasExplicitLocator) {',
  '      $activeWin = $app.ActiveWindow',
  '      if ($activeWin -and [string]::Equals([string]$activeWin.Document.FullName, [string]$doc.FullName, [System.StringComparison]::OrdinalIgnoreCase)) {',
  '        $sel = $activeWin.Selection',
  '        if ($sel.ShapeRange -and $sel.ShapeRange.Count -gt 0) { $sh = $sel.ShapeRange.Item(1) }',
  '        elseif ($sel.InlineShapes -and $sel.InlineShapes.Count -gt 0) { $sh = $sel.InlineShapes.Item(1); $isInline = $true }',
  '      }',
  '    }',
  "  } elseif ($req.host -eq 'excel') {",
  "    $app = [System.Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')",
  '    $wb = $null',
  '    if ($req.fileName -and -not [string]::IsNullOrWhiteSpace([string]$req.fileName)) {',
  '      foreach ($w in $app.Workbooks) {',
  '        try { if ([string]::Equals([string]$w.Name, [string]$req.fileName, [System.StringComparison]::OrdinalIgnoreCase)) { $wb = $w; break } } catch {}',
  '      }',
  '      if (-not $wb) { throw "Target Excel workbook \'$($req.fileName)\' is not open." }',
  '    } else {',
  '      $wb = $app.ActiveWorkbook',
  '    }',
  '    if (-not $wb) { throw "No active Excel workbook found." }',
  '    $ws = $null',
  '    if ($req.sheetName -and -not [string]::IsNullOrWhiteSpace([string]$req.sheetName)) {',
  '      try { $ws = $wb.Worksheets.Item([string]$req.sheetName) } catch {}',
  '      if (-not $ws) { throw "Target worksheet \'$($req.sheetName)\' not found in workbook \'$($wb.Name)\'." }',
  '    } else {',
  '      $ws = $wb.ActiveSheet',
  '    }',
  '    $hasExplicitLocator = [bool]($req.shapeId -or $req.shapeName)',
  '    if ($hasExplicitLocator) {',
  '      $sh = Find-ShapeRec $ws.Shapes ([string]$req.shapeId) ([string]$req.shapeName)',
  '    }',
  '    if (-not $sh -and -not $hasExplicitLocator) {',
  '      try {',
  '        if ([string]::Equals([string]$app.ActiveWorkbook.FullName, [string]$wb.FullName, [System.StringComparison]::OrdinalIgnoreCase) -and [string]::Equals([string]$app.ActiveSheet.Name, [string]$ws.Name, [System.StringComparison]::OrdinalIgnoreCase)) {',
  '          if ($app.Selection.ShapeRange.Count -gt 0) { $sh = $app.Selection.ShapeRange.Item(1) }',
  '        }',
  '      } catch {}',
  '    }',
  '  } else { throw "Unsupported host." }',
  '  if (-not $sh) { throw "Target picture not found." }',
  '  $prev = Read-Crop $sh $isInline',
  '  if ($req.restoreCrop) {',
  '    $target = $req.restoreCrop',
  '  } elseif ($req.crop) {',
  '    $fL = [double]$req.crop.left; $fT = [double]$req.crop.top; $fR = [double]$req.crop.right; $fB = [double]$req.crop.bottom',
  '    $sw = [double]$prev.shapeWidth; $shg = [double]$prev.shapeHeight',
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
  '  } else { $target = $prev }',
  '  $applied = $null',
  '  if (-not [bool]$req.dryRun) {',
  '    $oldLock = [int]$sh.LockAspectRatio',
  '    $cr = $sh.PictureFormat.Crop',
  '    try {',
  '      $sh.LockAspectRatio = 0',
  '      $cr.ShapeWidth = [single]$target.shapeWidth',
  '      $cr.ShapeHeight = [single]$target.shapeHeight',
  '      if (-not $isInline) {',
  '        $cr.ShapeLeft = [single]$target.shapeLeft',
  '        $cr.ShapeTop = [single]$target.shapeTop',
  '      }',
  '      $cr.PictureWidth = [single]$target.pictureWidth',
  '      $cr.PictureHeight = [single]$target.pictureHeight',
  '      $cr.PictureOffsetX = [single]$target.pictureOffsetX',
  '      $cr.PictureOffsetY = [single]$target.pictureOffsetY',
  '    } finally {',
  '      try { $sh.LockAspectRatio = $oldLock } catch {}',
  '    }',
  '    $applied = Read-Crop $sh $isInline',
  '  }',
  '  $shId = ""; $shName = ""',
  '  if ($isInline) { $shId = "inline_" + [string]$req.inlineIndex; $shName = "InlinePicture " + [string]$req.inlineIndex }',
  '  else { try { $shId = [string]$sh.ID } catch {}; try { $shName = [string]$sh.Name } catch {} }',
  '  $out = @{',
  '    ok = $true',
  "    method = 'com-lossless'",
  '    isInline = $isInline',
  '    shapeId = $shId',
  '    shapeName = $shName',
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

const EXPORT_WORD_VISUAL_SCRIPT = [
  "$ErrorActionPreference = 'Stop'",
  '[Console]::OutputEncoding = [System.Text.Encoding]::UTF8',
  'Add-Type -AssemblyName System.Drawing',
  '$raw = [System.Text.Encoding]::UTF8.GetString([System.Convert]::FromBase64String($env:GEMINI_OFFICE_COM_PAYLOAD))',
  '$req = $raw | ConvertFrom-Json',
  'function Find-ShapeByIdRec($shapes, $wantId) {',
  '  foreach ($sh in $shapes) {',
  '    try {',
  '      if ([string]$sh.ID -eq [string]$wantId) { return $sh }',
  '      if ([int]$sh.Type -eq 6) {',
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
  '      if ([int]$sh.Type -eq 6) {',
  '        Collect-ShapesByNameRec $sh.GroupItems $wantName $bucket',
  '      }',
  '    } catch {}',
  '  }',
  '}',
  'function Find-ShapeRec($shapes, $wantId, $wantName) {',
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
  "  $app = [System.Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')",
  '  $doc = $null',
  '  if ($req.fileName -and -not [string]::IsNullOrWhiteSpace([string]$req.fileName)) {',
  '    foreach ($d in $app.Documents) {',
  '      try { if ([string]::Equals([string]$d.Name, [string]$req.fileName, [System.StringComparison]::OrdinalIgnoreCase)) { $doc = $d; break } } catch {}',
  '    }',
  '    if (-not $doc) { throw "Target Word document \'$($req.fileName)\' is not open." }',
  '  } else {',
  '    $doc = $app.ActiveDocument',
  '  }',
  '  if (-not $doc) { throw "No active Word document found." }',
  '  $rng = $null',
  '  $hasExplicitLocator = [bool](($req.inlineIndex -and [int]$req.inlineIndex -ge 1) -or $req.shapeId -or $req.shapeName)',
  '  if ($req.inlineIndex -and [int]$req.inlineIndex -ge 1) {',
  '    if ([int]$req.inlineIndex -gt $doc.InlineShapes.Count) { throw "InlineShape index $($req.inlineIndex) out of range (1..$($doc.InlineShapes.Count))." }',
  '    $rng = $doc.InlineShapes.Item([int]$req.inlineIndex).Range',
  '  } elseif ($req.shapeId -or $req.shapeName) {',
  '    $sh = Find-ShapeRec $doc.Shapes ([string]$req.shapeId) ([string]$req.shapeName)',
  '    if ($sh) { try { $rng = $sh.Range } catch {} }',
  '  }',
  '  if (-not $rng -and -not $hasExplicitLocator) {',
  '    $activeWin = $app.ActiveWindow',
  '    if ($activeWin -and [string]::Equals([string]$activeWin.Document.FullName, [string]$doc.FullName, [System.StringComparison]::OrdinalIgnoreCase)) {',
  '      $sel = $activeWin.Selection',
  '      if ($sel.InlineShapes -and $sel.InlineShapes.Count -gt 0) { $rng = $sel.InlineShapes.Item(1).Range }',
  '      elseif ($sel.ShapeRange -and $sel.ShapeRange.Count -gt 0) { $rng = $sel.ShapeRange.Item(1).Range }',
  '    }',
  '  }',
  '  if (-not $rng) { throw "Target Word visual range not found." }',
  '  [byte[]]$emfBytes = $rng.EnhMetaFileBits',
  '  if (-not $emfBytes -or $emfBytes.Length -eq 0) { throw "EnhMetaFileBits returned empty data." }',
  '  $ms = New-Object System.IO.MemoryStream(,$emfBytes)',
  '  $mf = New-Object System.Drawing.Imaging.Metafile($ms)',
  '  try {',
  '    $mw = [Math]::Max(1, $mf.Width); $mh = [Math]::Max(1, $mf.Height)',
  '    $scale = if ([Math]::Max($mw, $mh) -gt 1024) { 1024.0 / [Math]::Max($mw, $mh) } else { 1.0 }',
  '    $dw = [Math]::Max(1, [int][Math]::Round($mw * $scale))',
  '    $dh = [Math]::Max(1, [int][Math]::Round($mh * $scale))',
  '    $bmp = New-Object System.Drawing.Bitmap($dw, $dh)',
  '    $g = [System.Drawing.Graphics]::FromImage($bmp)',
  '    try {',
  '      $g.Clear([System.Drawing.Color]::White)',
  '      $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic',
  '      $g.DrawImage($mf, 0, 0, $dw, $dh)',
  '      $outMs = New-Object System.IO.MemoryStream',
  '      $bmp.Save($outMs, [System.Drawing.Imaging.ImageFormat]::Png)',
  '      $b64 = [Convert]::ToBase64String($outMs.ToArray())',
  '      $outMs.Dispose()',
  '      Write-Output ((@{ ok = $true; mimeType = "image/png"; dataBase64 = $b64 }) | ConvertTo-Json -Compress)',
  '    } finally { $g.Dispose(); $bmp.Dispose() }',
  '  } finally { $mf.Dispose(); $ms.Dispose() }',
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

export function inspectOfficeVisualSelection(req: {
  host: ComVisualHost;
  fileName?: string;
}): Promise<OfficeVisualSelectionResponse> {
  return inspectWorker.request(req, 3500);
}

export function applyOfficeCropViaCom(
  req: OfficeCropComRequest,
): Promise<OfficeCropComResponse> {
  return runPowerShellJson<OfficeCropComResponse>(OFFICE_CROP_SCRIPT, req, 12_000);
}

export function exportWordVisualViaCom(req: {
  fileName?: string;
  shapeId?: string;
  shapeName?: string;
  inlineIndex?: number;
}): Promise<OfficeExportVisualResponse> {
  return runPowerShellJson<OfficeExportVisualResponse>(EXPORT_WORD_VISUAL_SCRIPT, req, 10_000);
}
