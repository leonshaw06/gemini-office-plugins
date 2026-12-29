import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { execFile } from 'node:child_process';

export type WordTableAutoFitMode =
  | 'fit_single_line'
  | 'content'
  | 'window'
  | 'fixed'
  | 'distribute';

export type WordTableAlignment = 'Left' | 'Centered' | 'Right';
export type WordCellHorizontalAlignment = 'Left' | 'Centered' | 'Right' | 'Justified';
export type WordCellVerticalAlignment = 'Top' | 'Center' | 'Bottom';
export type WordRowHeightRule = 'Auto' | 'AtLeast' | 'Exactly';

export interface WordTablePaddingPt {
  top?: number;
  bottom?: number;
  left?: number;
  right?: number;
}

export interface WordTableColumnSpec {
  index: number;
  widthPt?: number;
  widthPercent?: number;
  horizontalAlignment?: WordCellHorizontalAlignment;
}

export interface WordWrappedCellInfo {
  row: number;
  col: number;
  lines: number;
  cellWidthPt: number;
  textPreview: string;
}

export interface WordTableLayoutInfo {
  index: number;
  rowCount: number;
  columnCount: number;
  isUniform: boolean;
  mergedRows: number[];
  tableWidthPt: number;
  pageUsableWidthPt: number;
  columnWidthsPt: number[];
  paddingPt: {
    top: number;
    bottom: number;
    left: number;
    right: number;
  };
  cellSpacingPt: number;
  alignment: WordTableAlignment;
  allowAutoFit: boolean;
  ommlCount: number;
  hasCellParagraphIndents: boolean;
  wrappedCellCount: number;
  wrappedCells: WordWrappedCellInfo[];
}

export interface WordTableCellSnapshot {
  rowIndex: number;
  columnIndex: number;
  widthPt: number;
  preferredWidth: number;
  preferredWidthType: number;
  leftPadding?: number;
  rightPadding?: number;
  topPadding?: number;
  bottomPadding?: number;
  verticalAlignment?: number;
  horizontalAlignment?: number;
  fontSizePt?: number;
  firstLineIndent?: number;
  leftIndent?: number;
  rightIndent?: number;
}

export interface WordTableLayoutSnapshot {
  tableIndex: number;
  isUniform: boolean;
  allowAutoFit: boolean;
  preferredWidth: number;
  preferredWidthType: number;
  alignment: number;
  topPadding: number;
  bottomPadding: number;
  leftPadding: number;
  rightPadding: number;
  cellSpacingPt: number;
  columnWidthsPt: number[];
  cells: WordTableCellSnapshot[];
  capturedIndents?: boolean;
  capturedFontSize?: boolean;
  capturedHorizontalAlignment?: boolean;
  capturedVerticalAlignment?: boolean;
  headerRowRepeat?: boolean | null;
  allowBreakAcrossPages?: boolean | null;
  rowHeights?: Array<{ rowIndex: number; height: number; heightRule: number }>;
}

export interface WordTableInspectComRequest {
  fileName?: string;
  tableIndex?: number;
  maxTables?: number;
}

export interface WordTableInspectComResponse {
  ok: boolean;
  unsupported?: boolean;
  totalTables?: number;
  selectedTableIndex?: number | null;
  tables?: WordTableLayoutInfo[];
  error?: string;
}

export interface WordTableFormatComRequest {
  fileName?: string;
  tableIndex?: number;
  autoFit?: WordTableAutoFitMode;
  fillPageWidth?: boolean;
  columnWidthsPt?: number[];
  columnWidthPercents?: number[];
  columns?: WordTableColumnSpec[];
  tableWidthPt?: number;
  tableWidthPercent?: number;
  cellPadding?: WordTablePaddingPt;
  cellSpacingPt?: number;
  alignment?: WordTableAlignment;
  horizontalAlignment?: WordCellHorizontalAlignment;
  verticalAlignment?: WordCellVerticalAlignment;
  rowHeightPt?: number;
  rowHeightRule?: WordRowHeightRule;
  fontSizePt?: number;
  clearCellIndents?: boolean;
  headerRowRepeat?: boolean;
  allowBreakAcrossPages?: boolean;
  restoreLayout?: WordTableLayoutSnapshot;
}

export interface WordTableFormatComResponse {
  ok: boolean;
  unsupported?: boolean;
  method?: 'com';
  tableIndex?: number;
  restored?: boolean;
  before?: WordTableLayoutInfo;
  after?: WordTableLayoutInfo;
  previousLayout?: WordTableLayoutSnapshot;
  appliedActions?: string[];
  warnings?: string[];
  error?: string;
}

const MIN_COL_WIDTH_PT = 12;

/**
 * Pure helper: resolve target per-column widths (in points) given explicit widths,
 * percentages, partial column updates, or total table width scaling.
 */
export function resolveTargetColumnWidthsPt(input: {
  currentWidthsPt: number[];
  pageUsableWidthPt: number;
  columnWidthsPt?: number[];
  columnWidthPercents?: number[];
  columns?: WordTableColumnSpec[];
  tableWidthPt?: number;
  tableWidthPercent?: number;
}): number[] | null {
  const colCount = input.currentWidthsPt.length;
  if (colCount <= 0) return null;

  const safeUsable = input.pageUsableWidthPt > 40 ? input.pageUsableWidthPt : 415;
  const currentSum = input.currentWidthsPt.reduce((acc, w) => acc + (w > 0 ? w : 0), 0);
  const referenceTotal =
    typeof input.tableWidthPt === 'number' && input.tableWidthPt > 0
      ? input.tableWidthPt
      : typeof input.tableWidthPercent === 'number' && input.tableWidthPercent > 0
        ? (safeUsable * input.tableWidthPercent) / 100
        : currentSum > 0
          ? currentSum
          : safeUsable;

  let next: number[] | null = null;

  if (Array.isArray(input.columnWidthsPt) && input.columnWidthsPt.length > 0) {
    next = input.currentWidthsPt.map((cur, idx) => {
      const v = input.columnWidthsPt![idx];
      return typeof v === 'number' && Number.isFinite(v) && v > 0
        ? Math.max(MIN_COL_WIDTH_PT, v)
        : Math.max(MIN_COL_WIDTH_PT, cur > 0 ? cur : referenceTotal / colCount);
    });
  } else if (Array.isArray(input.columnWidthPercents) && input.columnWidthPercents.length > 0) {
    const rawPercents = input.currentWidthsPt.map((cur, idx) => {
      const p = input.columnWidthPercents![idx];
      if (typeof p === 'number' && Number.isFinite(p) && p > 0) return p;
      return currentSum > 0 && cur > 0 ? (cur / currentSum) * 100 : 100 / colCount;
    });
    const pctSum = rawPercents.reduce((a, b) => a + b, 0);
    const scaleTotal =
      typeof input.tableWidthPt === 'number' && input.tableWidthPt > 0
        ? input.tableWidthPt
        : typeof input.tableWidthPercent === 'number' && input.tableWidthPercent > 0
          ? (safeUsable * input.tableWidthPercent) / 100
          : safeUsable;
    next = rawPercents.map((p) =>
      Math.max(MIN_COL_WIDTH_PT, (scaleTotal * p) / (pctSum > 0 ? pctSum : 100)),
    );
  } else if (Array.isArray(input.columns) && input.columns.some((c) => c.widthPt !== undefined || c.widthPercent !== undefined)) {
    next = input.currentWidthsPt.map((cur) =>
      Math.max(MIN_COL_WIDTH_PT, cur > 0 ? cur : referenceTotal / colCount),
    );
    const pctBase =
      typeof input.tableWidthPt === 'number' && input.tableWidthPt > 0
        ? input.tableWidthPt
        : typeof input.tableWidthPercent === 'number' && input.tableWidthPercent > 0
          ? (safeUsable * input.tableWidthPercent) / 100
          : safeUsable;
    for (const spec of input.columns) {
      if (spec.index < 0 || spec.index >= colCount) continue;
      if (typeof spec.widthPt === 'number' && Number.isFinite(spec.widthPt) && spec.widthPt > 0) {
        next[spec.index] = Math.max(MIN_COL_WIDTH_PT, spec.widthPt);
      } else if (
        typeof spec.widthPercent === 'number' &&
        Number.isFinite(spec.widthPercent) &&
        spec.widthPercent > 0
      ) {
        next[spec.index] = Math.max(MIN_COL_WIDTH_PT, (pctBase * spec.widthPercent) / 100);
      }
    }
  } else if (
    (typeof input.tableWidthPt === 'number' && input.tableWidthPt > 0) ||
    (typeof input.tableWidthPercent === 'number' && input.tableWidthPercent > 0)
  ) {
    const targetTotal =
      typeof input.tableWidthPt === 'number' && input.tableWidthPt > 0
        ? input.tableWidthPt
        : (safeUsable * (input.tableWidthPercent as number)) / 100;
    const base = currentSum > 0 ? currentSum : colCount * 60;
    next = input.currentWidthsPt.map((cur) => {
      const ratio = (cur > 0 ? cur : base / colCount) / base;
      return Math.max(MIN_COL_WIDTH_PT, targetTotal * ratio);
    });
  }

  return next ? next.map((w) => Math.round(w * 10) / 10) : null;
}

/**
 * Pure helper: distribute spare page width cleanly across columns that already fit
 * on a single line (50% equal share + 50% proportional share), guaranteeing every
 * column stays strictly >= its single-line width so no line breaks are introduced.
 */
export function distributeSlackAcrossColumns(
  contentWidthsPt: number[],
  targetTotalPt: number,
): number[] {
  const n = contentWidthsPt.length;
  if (n === 0) return [];
  const safeWidths = contentWidthsPt.map((w) => Math.max(MIN_COL_WIDTH_PT, w));
  const sum = safeWidths.reduce((a, b) => a + b, 0);
  const extra = targetTotalPt - sum;
  if (extra <= 1) {
    return safeWidths.map((w) => Math.round(w * 10) / 10);
  }
  const equalPool = extra * 0.5;
  const propPool = extra * 0.5;
  return safeWidths.map((w) => {
    const add = equalPool / n + (sum > 0 ? (propPool * w) / sum : propPool / n);
    return Math.round((w + add) * 10) / 10;
  });
}

/**
 * Pure helper: map a merged cell spanning [cellLeft, cellRight] against reference grid
 * column intervals and compute its new combined width from targetGridWidths.
 */
export function computeMergedCellWidth(
  cellLeft: number,
  cellWidth: number,
  origGridWidths: number[],
  targetGridWidths: number[],
): number {
  const n = Math.min(origGridWidths.length, targetGridWidths.length);
  if (n === 0) return Math.max(MIN_COL_WIDTH_PT, cellWidth);
  const cellRight = cellLeft + cellWidth;
  let cursor = 0;
  let matchedSum = 0;
  let matchedCount = 0;
  for (let i = 0; i < n; i++) {
    const w = Math.max(1, origGridWidths[i]!);
    const mid = cursor + w / 2;
    if (mid >= cellLeft - 1 && mid <= cellRight + 1) {
      matchedSum += Math.max(MIN_COL_WIDTH_PT, targetGridWidths[i]!);
      matchedCount += 1;
    }
    cursor += w;
  }
  if (matchedCount > 0) {
    return Math.round(matchedSum * 10) / 10;
  }
  // Fallback: scale proportionally by total width ratio
  const origTotal = origGridWidths.reduce((a, b) => a + b, 0);
  const nextTotal = targetGridWidths.reduce((a, b) => a + b, 0);
  const ratio = origTotal > 0 ? nextTotal / origTotal : 1;
  return Math.round(Math.max(MIN_COL_WIDTH_PT, cellWidth * ratio) * 10) / 10;
}

function runPowerShellWordTable<T>(
  script: string,
  payload: unknown,
  fallbackError: string,
  timeoutMs = 20_000,
): Promise<T | { ok: false; unsupported?: boolean; error: string }> {
  if (process.platform !== 'win32') {
    return Promise.resolve({
      ok: false,
      unsupported: true,
      error: '当前操作系统不支持 Windows Word COM 表格排版。',
    });
  }

  const stamp = `${process.pid}_${Date.now()}_${crypto.randomBytes(4).toString('hex')}`;
  const scriptPath = path.join(os.tmpdir(), `gemini-word-table-${stamp}.ps1`);
  const payloadPath = path.join(os.tmpdir(), `gemini-word-table-${stamp}.json`);
  try {
    fs.writeFileSync(scriptPath, `\uFEFF${script}`, 'utf8');
    fs.writeFileSync(payloadPath, JSON.stringify(payload), 'utf8');
  } catch (writeErr) {
    try { fs.unlinkSync(scriptPath); } catch {}
    try { fs.unlinkSync(payloadPath); } catch {}
    return Promise.resolve({
      ok: false,
      error: writeErr instanceof Error ? writeErr.message : fallbackError,
    });
  }

  return new Promise((resolve) => {
    execFile(
      'powershell.exe',
      ['-NoProfile', '-NonInteractive', '-STA', '-ExecutionPolicy', 'Bypass', '-File', scriptPath],
      {
        env: { ...process.env, GEMINI_WORD_TABLE_PAYLOAD_FILE: payloadPath },
        encoding: 'utf8',
        windowsHide: true,
        timeout: timeoutMs,
        maxBuffer: 16 * 1024 * 1024,
      },
      (err, stdout, stderr) => {
        try { fs.unlinkSync(scriptPath); } catch {}
        try { fs.unlinkSync(payloadPath); } catch {}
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

const WORD_TABLE_PS_HELPERS = [
  "$ErrorActionPreference = 'Stop'",
  '[Console]::OutputEncoding = [System.Text.Encoding]::UTF8',
  'if ($env:GEMINI_WORD_TABLE_PAYLOAD_FILE -and (Test-Path -LiteralPath $env:GEMINI_WORD_TABLE_PAYLOAD_FILE)) {',
  '  $raw = [System.IO.File]::ReadAllText($env:GEMINI_WORD_TABLE_PAYLOAD_FILE, [System.Text.Encoding]::UTF8)',
  '} else {',
  '  $raw = [System.Text.Encoding]::UTF8.GetString([System.Convert]::FromBase64String($env:GEMINI_WORD_TABLE_PAYLOAD))',
  '}',
  '$req = $raw | ConvertFrom-Json',
  '$WD_UNDEFINED = 9999999',
  'function Resolve-WordDocument($app, $fileName) {',
  '  $doc = $null',
  '  if ($fileName -and -not [string]::IsNullOrWhiteSpace([string]$fileName)) {',
  '    foreach ($d in $app.Documents) {',
  '      try {',
  '        if ([string]::Equals([string]$d.Name, [string]$fileName, [System.StringComparison]::OrdinalIgnoreCase)) {',
  '          $doc = $d; break',
  '        }',
  '      } catch {}',
  '    }',
  '    if (-not $doc) { throw "Target Word document \'$fileName\' is not open." }',
  '    return $doc',
  '  }',
  '  $doc = $app.ActiveDocument',
  '  if (-not $doc) { throw "No active Word document found." }',
  '  return $doc',
  '}',
  'function Find-SelectedTableIndex($app, $doc) {',
  '  try {',
  '    $activeWin = $app.ActiveWindow',
  '    if (-not $activeWin) { return $null }',
  '    try {',
  '      if (-not [string]::Equals([string]$activeWin.Document.FullName, [string]$doc.FullName, [System.StringComparison]::OrdinalIgnoreCase)) {',
  '        return $null',
  '      }',
  '    } catch { return $null }',
  '    $sel = $activeWin.Selection',
  '    if (-not $sel) { return $null }',
  '    if (-not [bool]$sel.Information(12)) { return $null }',
  '    if ($sel.Tables.Count -lt 1) { return $null }',
  '    $selStart = [int]$sel.Tables.Item(1).Range.Start',
  '    for ($i = 1; $i -le $doc.Tables.Count; $i++) {',
  '      if ([int]$doc.Tables.Item($i).Range.Start -eq $selStart) { return ($i - 1) }',
  '    }',
  '  } catch {}',
  '  return $null',
  '}',
  'function Get-PageUsableWidthPt($tbl) {',
  '  try {',
  '    $sec = $tbl.Range.Sections.Item(1)',
  '    $ps = $sec.PageSetup',
  '    try {',
  '      if ($ps.TextColumns.Count -gt 1) {',
  '        $colW = [double]$ps.TextColumns.Item(1).Width',
  '        if ($colW -gt 40 -and $colW -lt 2000) { return [Math]::Round($colW, 1) }',
  '      }',
  '    } catch {}',
  '    $w = [double]$ps.PageWidth - [double]$ps.LeftMargin - [double]$ps.RightMargin - [double]$ps.Gutter',
  '    if ($w -gt 40 -and $w -lt 3000) { return [Math]::Round($w, 1) }',
  '  } catch {}',
  '  return 415.3',
  '}',
  'function Map-AlignmentToName($val) {',
  '  switch ([int]$val) {',
  "    1 { return 'Centered' }",
  "    2 { return 'Right' }",
  "    default { return 'Left' }",
  '  }',
  '}',
  'function Map-NameToRowAlignment($name) {',
  '  switch ([string]$name) {',
  "    'Centered' { return 1 }",
  "    'Right' { return 2 }",
  "    default { return 0 }",
  '  }',
  '}',
  'function Map-NameToParaAlignment($name) {',
  '  switch ([string]$name) {',
  "    'Centered' { return 1 }",
  "    'Right' { return 2 }",
  "    'Justified' { return 3 }",
  "    default { return 0 }",
  '  }',
  '}',
  'function Map-NameToVerticalAlignment($name) {',
  '  switch ([string]$name) {',
  "    'Center' { return 1 }",
  "    'Bottom' { return 3 }",
  "    default { return 0 }",
  '  }',
  '}',
  'function Map-NameToHeightRule($name) {',
  '  switch ([string]$name) {',
  "    'AtLeast' { return 1 }",
  "    'Exactly' { return 2 }",
  "    default { return 0 }",
  '  }',
  '}',
  'function Get-TableRowsAndCells($tbl) {',
  '  $outerNest = 1',
  '  try { $outerNest = [int]$tbl.NestingLevel } catch {}',
  '  $byRow = @{}',
  '  $allCells = @()',
  '  foreach ($cell in $tbl.Range.Cells) {',
  '    $cNest = $outerNest',
  '    try { $cNest = [int]$cell.NestingLevel } catch {}',
  '    if ($cNest -ne $outerNest) { continue }',
  '    $rIdx = [int]$cell.RowIndex',
  '    $cIdx = [int]$cell.ColumnIndex',
  '    $w = 0.0',
  '    try { $w = [double]$cell.Width; if ($w -ge 999999 -or $w -lt 0) { $w = 0.0 } } catch {}',
  '    $item = [PSCustomObject]@{ Cell = $cell; RowIndex = $rIdx; ColumnIndex = $cIdx; WidthPt = $w }',
  '    if (-not $byRow.ContainsKey($rIdx)) { $byRow[$rIdx] = New-Object System.Collections.ArrayList }',
  '    [void]$byRow[$rIdx].Add($item)',
  '    $allCells += $item',
  '  }',
  '  $sortedRowKeys = @($byRow.Keys | Sort-Object)',
  '  $gridColCount = 0',
  '  $refRowKey = $null',
  '  foreach ($rk in $sortedRowKeys) {',
  '    $rowArr = @($byRow[$rk] | Sort-Object ColumnIndex)',
  '    $byRow[$rk] = $rowArr',
  '    if ($rowArr.Count -gt $gridColCount) {',
  '      $gridColCount = $rowArr.Count',
  '      $refRowKey = $rk',
  '    }',
  '  }',
  '  $gridWidths = @()',
  '  if ($null -ne $refRowKey) {',
  '    $refRow = $byRow[$refRowKey]',
  '    foreach ($ci in $refRow) { $gridWidths += [Math]::Round([double]$ci.WidthPt, 1) }',
  '  }',
  '  return @{ ByRow = $byRow; SortedRowKeys = $sortedRowKeys; AllCells = $allCells; GridColCount = $gridColCount; GridWidths = $gridWidths }',
  '}',
  'function Measure-CellLines($doc, $cell) {',
  '  try {',
  '    $rng = $cell.Range',
  '    $s = [int]$rng.Start',
  '    $e = [int]$rng.End - 2',
  '    if ($e -le $s) { return 1 }',
  '    $paraCount = 1',
  '    try { $paraCount = [int]$rng.Paragraphs.Count } catch {}',
  '    $hasMath = $false',
  '    try { $hasMath = ([int]$rng.OMaths.Count -gt 0) } catch {}',
  '    $rFirst = $doc.Range($s, $s)',
  '    $rLast = $doc.Range([Math]::Max($s, $e - 1), $e)',
  '    $p1 = -1; $p2 = -1; $l1 = -1; $l2 = -1; $y1 = -1.0; $y2 = -1.0',
  '    try { $p1 = [int]$rFirst.Information(3); $p2 = [int]$rLast.Information(3) } catch {}',
  '    try { $l1 = [int]$rFirst.Information(10); $l2 = [int]$rLast.Information(10) } catch {}',
  '    try { $y1 = [double]$rFirst.Information(6); $y2 = [double]$rLast.Information(6) } catch {}',
  '    if ($p1 -gt 0 -and $p2 -gt 0 -and $p2 -gt $p1) { return [Math]::Max(2, $paraCount) }',
  '    if ($l1 -gt 0 -and $l2 -gt 0 -and $l2 -ge $l1) {',
  '      $byLine = $l2 - $l1 + 1',
  '      if ($byLine -gt 1) { return [Math]::Max($paraCount, $byLine) }',
  '      if (-not $hasMath -and $y1 -ge 0 -and $y2 -ge 0 -and ($y2 - $y1) -ge 8.5) {',
  '        return [Math]::Max($paraCount, [Math]::Max(2, [int][Math]::Round(($y2 - $y1) / 12.0) + 1))',
  '      }',
  '      return $paraCount',
  '    }',
  '    $byY = 1',
  '    $yThresh = if ($hasMath) { 15.0 } else { 8.5 }',
  '    if ($y1 -ge 0 -and $y2 -ge 0 -and ($y2 - $y1) -ge $yThresh) {',
  '      $byY = [Math]::Max(2, [int][Math]::Round(($y2 - $y1) / 12.0) + 1)',
  '    }',
  '    return [Math]::Max($paraCount, $byY)',
  '  } catch {',
  '    return 1',
  '  }',
  '}',
  'function Inspect-SingleTable($doc, $tbl, $tableIdx0) {',
  '  $isUniform = $false',
  '  try { $isUniform = [bool]$tbl.Uniform } catch {}',
  '  $struct = Get-TableRowsAndCells $tbl',
  '  $gridColCount = [int]$struct.GridColCount',
  '  $gridWidths = @($struct.GridWidths)',
  '  if ($isUniform -and $gridColCount -gt 0) {',
  '    $colWs = @()',
  '    $allValid = $true',
  '    try {',
  '      for ($c = 1; $c -le $tbl.Columns.Count; $c++) {',
  '        $cw = [double]$tbl.Columns.Item($c).Width',
  '        if ($cw -ge 999999 -or $cw -le 0) { $allValid = $false; break }',
  '        $colWs += [Math]::Round($cw, 1)',
  '      }',
  '      if ($allValid -and $colWs.Count -gt 0) { $gridWidths = $colWs; $gridColCount = $colWs.Count }',
  '    } catch {}',
  '  }',
  '  $mergedRows = @()',
  '  foreach ($rk in $struct.SortedRowKeys) {',
  '    if ($struct.ByRow[$rk].Count -ne $gridColCount) { $mergedRows += ([int]$rk - 1) }',
  '  }',
  '  $tableWidthPt = 0.0',
  '  foreach ($gw in $gridWidths) { $tableWidthPt += [double]$gw }',
  '  $tableWidthPt = [Math]::Round($tableWidthPt, 1)',
  '  $usableW = Get-PageUsableWidthPt $tbl',
  '  $topP = 0.0; $botP = 0.0; $leftP = 5.4; $rightP = 5.4; $spacing = 0.0',
  '  try { $v = [double]$tbl.TopPadding; if ($v -lt 999999) { $topP = [Math]::Round($v, 2) } } catch {}',
  '  try { $v = [double]$tbl.BottomPadding; if ($v -lt 999999) { $botP = [Math]::Round($v, 2) } } catch {}',
  '  try { $v = [double]$tbl.LeftPadding; if ($v -lt 999999) { $leftP = [Math]::Round($v, 2) } } catch {}',
  '  try { $v = [double]$tbl.RightPadding; if ($v -lt 999999) { $rightP = [Math]::Round($v, 2) } } catch {}',
  '  try { $v = [double]$tbl.Spacing; if ($v -lt 999999 -and $v -ge 0) { $spacing = [Math]::Round($v, 2) } } catch {}',
  '  $alignVal = 0',
  '  try { $alignVal = [int]$tbl.Rows.Alignment } catch {}',
  '  $allowAF = $true',
  '  try { $allowAF = [bool]$tbl.AllowAutoFit } catch {}',
  '  $ommlCount = 0',
  '  try { $ommlCount = [int]$tbl.Range.OMaths.Count } catch {}',
  '  $hasIndents = $false',
  '  $wrapped = New-Object System.Collections.ArrayList',
  '  $wrappedCount = 0',
  '  foreach ($ci in $struct.AllCells) {',
  '    $cell = $ci.Cell',
  '    if (-not $hasIndents) {',
  '      try {',
  '        $pf = $cell.Range.ParagraphFormat',
  '        $fi = [double]$pf.FirstLineIndent; $li = [double]$pf.LeftIndent; $ri = [double]$pf.RightIndent',
  '        if (($fi -lt 999999 -and [Math]::Abs($fi) -gt 0.5) -or ($li -lt 999999 -and [Math]::Abs($li) -gt 0.5) -or ($ri -lt 999999 -and [Math]::Abs($ri) -gt 0.5)) {',
  '          $hasIndents = $true',
  '        }',
  '      } catch {}',
  '    }',
  '    $lines = Measure-CellLines $doc $cell',
  '    if ($lines -gt 1) {',
  '      $wrappedCount += 1',
  '      if ($wrapped.Count -lt 30) {',
  '        $txt = ""',
  '        try {',
  '          $txt = ([string]$cell.Range.Text) -replace "[`r`a`n]+", " "',
  '          $txt = $txt.Trim()',
  '          if ($txt.Length -gt 48) { $txt = $txt.Substring(0, 48) + "..." }',
  '        } catch {}',
  '        [void]$wrapped.Add(@{',
  '          row = ($ci.RowIndex - 1)',
  '          col = ($ci.ColumnIndex - 1)',
  '          lines = $lines',
  '          cellWidthPt = [Math]::Round([double]$ci.WidthPt, 1)',
  '          textPreview = $txt',
  '        })',
  '      }',
  '    }',
  '  }',
  '  $rowCount = 0',
  '  try { $rowCount = [int]$tbl.Rows.Count } catch { $rowCount = $struct.SortedRowKeys.Count }',
  '  return @{',
  '    index = $tableIdx0',
  '    rowCount = $rowCount',
  '    columnCount = $gridColCount',
  '    isUniform = $isUniform',
  '    mergedRows = @($mergedRows)',
  '    tableWidthPt = $tableWidthPt',
  '    pageUsableWidthPt = $usableW',
  '    columnWidthsPt = @($gridWidths)',
  '    paddingPt = @{ top = $topP; bottom = $botP; left = $leftP; right = $rightP }',
  '    cellSpacingPt = $spacing',
  '    alignment = (Map-AlignmentToName $alignVal)',
  '    allowAutoFit = $allowAF',
  '    ommlCount = $ommlCount',
  '    hasCellParagraphIndents = $hasIndents',
  '    wrappedCellCount = $wrappedCount',
  '    wrappedCells = @($wrapped)',
  '  }',
  '}',
];

const WIN_WORD_INSPECT_TABLES_SCRIPT = [
  ...WORD_TABLE_PS_HELPERS,
  '$app = $null',
  'try {',
  "  $app = [System.Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')",
  '  $doc = Resolve-WordDocument $app ([string]$req.fileName)',
  '  $total = [int]$doc.Tables.Count',
  '  $selIdx = Find-SelectedTableIndex $app $doc',
  '  $maxTables = if ($req.maxTables) { [Math]::Min(10, [Math]::Max(1, [int]$req.maxTables)) } else { 10 }',
  '  $indices = @()',
  '  if ($null -ne $req.tableIndex) {',
  '    $ti = [int]$req.tableIndex',
  '    if ($ti -ge 0 -and $ti -lt $total) { $indices = @($ti) }',
  '  } else {',
  '    $limit = [Math]::Min($total, $maxTables)',
  '    for ($i = 0; $i -lt $limit; $i++) { $indices += $i }',
  '  }',
  '  $results = @()',
  '  foreach ($idx0 in $indices) {',
  '    $tbl = $doc.Tables.Item($idx0 + 1)',
  '    $results += (Inspect-SingleTable $doc $tbl $idx0)',
  '  }',
  '  $out = @{',
  '    ok = $true',
  '    totalTables = $total',
  '    selectedTableIndex = $selIdx',
  '    tables = @($results)',
  '  }',
  '  Write-Output ($out | ConvertTo-Json -Depth 7 -Compress)',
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

const WIN_WORD_FORMAT_TABLE_SCRIPT = [
  ...WORD_TABLE_PS_HELPERS,
  'function Capture-TableSnapshot($tbl, $tableIdx0, $opts) {',
  '  $isUniform = $false',
  '  try { $isUniform = [bool]$tbl.Uniform } catch {}',
  '  $struct = Get-TableRowsAndCells $tbl',
  '  $snapCells = New-Object System.Collections.ArrayList',
  '  foreach ($ci in $struct.AllCells) {',
  '    $c = $ci.Cell',
  '    $pw = 0.0; $pwt = 1',
  '    try { $pwt = [int]$c.PreferredWidthType } catch {}',
  '    try { $v = [double]$c.PreferredWidth; if ($v -lt 999999) { $pw = [Math]::Round($v, 2) } } catch {}',
  '    $entry = @{',
  '      rowIndex = $ci.RowIndex',
  '      columnIndex = $ci.ColumnIndex',
  '      widthPt = [Math]::Round([double]$ci.WidthPt, 2)',
  '      preferredWidth = $pw',
  '      preferredWidthType = $pwt',
  '    }',
  '    try { $lp = [double]$c.LeftPadding; if ($lp -lt 999999) { $entry.leftPadding = [Math]::Round($lp, 2) } } catch {}',
  '    try { $rp = [double]$c.RightPadding; if ($rp -lt 999999) { $entry.rightPadding = [Math]::Round($rp, 2) } } catch {}',
  '    try { $tp = [double]$c.TopPadding; if ($tp -lt 999999) { $entry.topPadding = [Math]::Round($tp, 2) } } catch {}',
  '    try { $bp = [double]$c.BottomPadding; if ($bp -lt 999999) { $entry.bottomPadding = [Math]::Round($bp, 2) } } catch {}',
  '    if ($opts.captureIndents) {',
  '      try { $v = [double]$c.Range.ParagraphFormat.FirstLineIndent; if ($v -lt 999999) { $entry.firstLineIndent = [Math]::Round($v, 2) } } catch {}',
  '      try { $v = [double]$c.Range.ParagraphFormat.LeftIndent; if ($v -lt 999999) { $entry.leftIndent = [Math]::Round($v, 2) } } catch {}',
  '      try { $v = [double]$c.Range.ParagraphFormat.RightIndent; if ($v -lt 999999) { $entry.rightIndent = [Math]::Round($v, 2) } } catch {}',
  '    }',
  '    if ($opts.captureFontSize) {',
  '      try { $fs = [double]$c.Range.Font.Size; if ($fs -lt 999999 -and $fs -gt 0) { $entry.fontSizePt = [Math]::Round($fs, 2) } } catch {}',
  '    }',
  '    if ($opts.captureHAlign) {',
  '      try { $ha = [int]$c.Range.ParagraphFormat.Alignment; if ($ha -lt 999999) { $entry.horizontalAlignment = $ha } } catch {}',
  '    }',
  '    if ($opts.captureVAlign) {',
  '      try { $va = [int]$c.VerticalAlignment; if ($va -lt 999999) { $entry.verticalAlignment = $va } } catch {}',
  '    }',
  '    [void]$snapCells.Add($entry)',
  '  }',
  '  $rowHeights = $null',
  '  if ($opts.captureRowHeight) {',
  '    $rhList = New-Object System.Collections.ArrayList',
  '    try {',
  '      for ($r = 1; $r -le $tbl.Rows.Count; $r++) {',
  '        $rowObj = $tbl.Rows.Item($r)',
  '        [void]$rhList.Add(@{ rowIndex = $r; height = [Math]::Round([double]$rowObj.Height, 2); heightRule = [int]$rowObj.HeightRule })',
  '      }',
  '      $rowHeights = @($rhList)',
  '    } catch {}',
  '  }',
  '  $hdrRepeat = $null',
  '  if ($opts.captureHeaderRepeat) {',
  '    try { $hdrRepeat = ([int]$tbl.Rows.Item(1).HeadingFormat -ne 0) } catch {}',
  '  }',
  '  $breakAcross = $null',
  '  if ($opts.captureBreakAcross) {',
  '    try { $v = [int]$tbl.Rows.AllowBreakAcrossPages; if ($v -ne $WD_UNDEFINED) { $breakAcross = ($v -ne 0) } } catch {}',
  '  }',
  '  $tblPw = 0.0; $tblPwt = 1',
  '  try { $tblPwt = [int]$tbl.PreferredWidthType } catch {}',
  '  try { $v = [double]$tbl.PreferredWidth; if ($v -lt 999999) { $tblPw = [Math]::Round($v, 2) } } catch {}',
  '  $topP = 0.0; $botP = 0.0; $leftP = 5.4; $rightP = 5.4; $sp = 0.0; $align = 0; $af = $true',
  '  try { $v = [double]$tbl.TopPadding; if ($v -lt 999999) { $topP = [Math]::Round($v, 2) } } catch {}',
  '  try { $v = [double]$tbl.BottomPadding; if ($v -lt 999999) { $botP = [Math]::Round($v, 2) } } catch {}',
  '  try { $v = [double]$tbl.LeftPadding; if ($v -lt 999999) { $leftP = [Math]::Round($v, 2) } } catch {}',
  '  try { $v = [double]$tbl.RightPadding; if ($v -lt 999999) { $rightP = [Math]::Round($v, 2) } } catch {}',
  '  try { $v = [double]$tbl.Spacing; if ($v -lt 999999 -and $v -ge 0) { $sp = [Math]::Round($v, 2) } } catch {}',
  '  try { $align = [int]$tbl.Rows.Alignment } catch {}',
  '  try { $af = [bool]$tbl.AllowAutoFit } catch {}',
  '  return @{',
  '    tableIndex = $tableIdx0',
  '    isUniform = $isUniform',
  '    allowAutoFit = $af',
  '    preferredWidth = $tblPw',
  '    preferredWidthType = $tblPwt',
  '    alignment = $align',
  '    topPadding = $topP',
  '    bottomPadding = $botP',
  '    leftPadding = $leftP',
  '    rightPadding = $rightP',
  '    cellSpacingPt = $sp',
  '    columnWidthsPt = @($struct.GridWidths)',
  '    cells = @($snapCells)',
  '    capturedIndents = [bool]$opts.captureIndents',
  '    capturedFontSize = [bool]$opts.captureFontSize',
  '    capturedHorizontalAlignment = [bool]$opts.captureHAlign',
  '    capturedVerticalAlignment = [bool]$opts.captureVAlign',
  '    headerRowRepeat = $hdrRepeat',
  '    allowBreakAcrossPages = $breakAcross',
  '    rowHeights = $rowHeights',
  '  }',
  '}',
  'function Apply-TablePadding($tbl, $padObj) {',
  '  if (-not $padObj) { return }',
  '  $outerNest = 1',
  '  try { $outerNest = [int]$tbl.NestingLevel } catch {}',
  '  if ($null -ne $padObj.top) { $tbl.TopPadding = [single][double]$padObj.top }',
  '  if ($null -ne $padObj.bottom) { $tbl.BottomPadding = [single][double]$padObj.bottom }',
  '  if ($null -ne $padObj.left) { $tbl.LeftPadding = [single][double]$padObj.left }',
  '  if ($null -ne $padObj.right) { $tbl.RightPadding = [single][double]$padObj.right }',
  '  foreach ($cell in $tbl.Range.Cells) {',
  '    try { if ([int]$cell.NestingLevel -ne $outerNest) { continue } } catch {}',
  '    if ($null -ne $padObj.top) { try { if ([double]$cell.TopPadding -lt 999999) { $cell.TopPadding = [single][double]$padObj.top } } catch {} }',
  '    if ($null -ne $padObj.bottom) { try { if ([double]$cell.BottomPadding -lt 999999) { $cell.BottomPadding = [single][double]$padObj.bottom } } catch {} }',
  '    if ($null -ne $padObj.left) { try { if ([double]$cell.LeftPadding -lt 999999) { $cell.LeftPadding = [single][double]$padObj.left } } catch {} }',
  '    if ($null -ne $padObj.right) { try { if ([double]$cell.RightPadding -lt 999999) { $cell.RightPadding = [single][double]$padObj.right } } catch {} }',
  '  }',
  '}',
  'function Compute-MergedWidth($cellLeft, $cellW, $origGrid, $targetGrid) {',
  '  $n = [Math]::Min($origGrid.Count, $targetGrid.Count)',
  '  if ($n -le 0) { return [Math]::Max(12.0, $cellW) }',
  '  $cellRight = $cellLeft + $cellW',
  '  $cur = 0.0; $sum = 0.0; $hits = 0',
  '  for ($i = 0; $i -lt $n; $i++) {',
  '    $ow = [Math]::Max(1.0, [double]$origGrid[$i])',
  '    $mid = $cur + $ow / 2.0',
  '    if ($mid -ge ($cellLeft - 1.5) -and $mid -le ($cellRight + 1.5)) {',
  '      $sum += [Math]::Max(12.0, [double]$targetGrid[$i])',
  '      $hits += 1',
  '    }',
  '    $cur += $ow',
  '  }',
  '  if ($hits -gt 0) { return [Math]::Round($sum, 2) }',
  '  $oTot = 0.0; $nTot = 0.0',
  '  foreach ($v in $origGrid) { $oTot += [double]$v }',
  '  foreach ($v in $targetGrid) { $nTot += [double]$v }',
  '  $r = if ($oTot -gt 0) { $nTot / $oTot } else { 1.0 }',
  '  return [Math]::Round([Math]::Max(12.0, $cellW * $r), 2)',
  '}',
  'function Apply-GridColumnWidths($tbl, $targetWidths) {',
  '  $isUniform = $false',
  '  try { $isUniform = [bool]$tbl.Uniform } catch {}',
  '  $struct = Get-TableRowsAndCells $tbl',
  '  $origGrid = @($struct.GridWidths)',
  '  $gridCount = [int]$struct.GridColCount',
  '  $totalW = 0.0',
  '  foreach ($tw in $targetWidths) { $totalW += [double]$tw }',
  '  $tbl.AllowAutoFit = $false',
  '  if ($isUniform -and $tbl.Columns.Count -eq $targetWidths.Count) {',
  '    for ($c = 1; $c -le $targetWidths.Count; $c++) {',
  '      $w = [single][Math]::Max(12.0, [double]$targetWidths[$c - 1])',
  '      $col = $tbl.Columns.Item($c)',
  '      $col.PreferredWidthType = 3',
  '      $col.PreferredWidth = $w',
  '      try { $col.SetWidth($w, 0) } catch { try { $col.Width = $w } catch {} }',
  '    }',
  '  } else {',
  '    foreach ($rk in $struct.SortedRowKeys) {',
  '      $rowCells = @($struct.ByRow[$rk])',
  '      if ($rowCells.Count -eq $targetWidths.Count) {',
  '        for ($j = 0; $j -lt $rowCells.Count; $j++) {',
  '          $w = [single][Math]::Max(12.0, [double]$targetWidths[$j])',
  '          $cell = $rowCells[$j].Cell',
  '          $cell.PreferredWidthType = 3',
  '          $cell.PreferredWidth = $w',
  '          try { $cell.SetWidth($w, 0) } catch { try { $cell.Width = $w } catch {} }',
  '        }',
  '      } else {',
  '        $cumLeft = 0.0',
  '        foreach ($ci in $rowCells) {',
  '          $gridStartX = 0.0',
  '          $col0 = [int]$ci.ColumnIndex - 1',
  '          for ($g = 0; $g -lt $col0 -and $g -lt $origGrid.Count; $g++) {',
  '            $gridStartX += [double]$origGrid[$g]',
  '          }',
  '          $cellLeft = [Math]::Max($cumLeft, $gridStartX)',
  '          $w = [single](Compute-MergedWidth $cellLeft ([double]$ci.WidthPt) $origGrid $targetWidths)',
  '          $cell = $ci.Cell',
  '          $cell.PreferredWidthType = 3',
  '          $cell.PreferredWidth = $w',
  '          try { $cell.SetWidth($w, 0) } catch { try { $cell.Width = $w } catch {} }',
  '          $cumLeft = $cellLeft + [double]$ci.WidthPt',
  '        }',
  '      }',
  '    }',
  '  }',
  '  try { $tbl.PreferredWidthType = 3; $tbl.PreferredWidth = [single][Math]::Round($totalW, 2) } catch {}',
  '}',
  'function Run-CleanAutoFitContent($tbl) {',
  '  $outerNest = 1',
  '  try { $outerNest = [int]$tbl.NestingLevel } catch {}',
  '  try { $tbl.PreferredWidthType = 1; $tbl.PreferredWidth = 0 } catch {}',
  '  foreach ($cell in $tbl.Range.Cells) {',
  '    try { if ([int]$cell.NestingLevel -ne $outerNest) { continue } } catch {}',
  '    try { $cell.PreferredWidthType = 1; $cell.PreferredWidth = 0 } catch {}',
  '  }',
  '  $tbl.AllowAutoFit = $true',
  '  $tbl.AutoFitBehavior(1)',
  '}',
  'function Restore-TableSnapshot($tbl, $snap) {',
  '  $outerNest = 1',
  '  try { $outerNest = [int]$tbl.NestingLevel } catch {}',
  '  try { $tbl.TopPadding = [single][double]$snap.topPadding } catch {}',
  '  try { $tbl.BottomPadding = [single][double]$snap.bottomPadding } catch {}',
  '  try { $tbl.LeftPadding = [single][double]$snap.leftPadding } catch {}',
  '  try { $tbl.RightPadding = [single][double]$snap.rightPadding } catch {}',
  '  try { $tbl.Spacing = [single][double]$snap.cellSpacingPt } catch {}',
  '  try { $tbl.Rows.Alignment = [int]$snap.alignment } catch {}',
  '  $tbl.AllowAutoFit = $false',
  '  $cellMap = @{}',
  '  foreach ($sc in @($snap.cells)) {',
  '    $key = ([int]$sc.rowIndex).ToString() + ":" + ([int]$sc.columnIndex).ToString()',
  '    $cellMap[$key] = $sc',
  '  }',
  '  foreach ($cell in $tbl.Range.Cells) {',
  '    try { if ([int]$cell.NestingLevel -ne $outerNest) { continue } } catch {}',
  '    $key = ([int]$cell.RowIndex).ToString() + ":" + ([int]$cell.ColumnIndex).ToString()',
  '    if ($cellMap.ContainsKey($key)) {',
  '      $sc = $cellMap[$key]',
  '      try {',
  '        $cell.PreferredWidthType = [int]$sc.preferredWidthType',
  '        if ([int]$sc.preferredWidthType -ne 1) { $cell.PreferredWidth = [single][double]$sc.preferredWidth }',
  '      } catch {}',
  '      if ([double]$sc.widthPt -ge 12) {',
  '        try { $cell.SetWidth([single][double]$sc.widthPt, 0) } catch { try { $cell.Width = [single][double]$sc.widthPt } catch {} }',
  '      }',
  '      if ($null -ne $sc.leftPadding) { try { $cell.LeftPadding = [single][double]$sc.leftPadding } catch {} }',
  '      if ($null -ne $sc.rightPadding) { try { $cell.RightPadding = [single][double]$sc.rightPadding } catch {} }',
  '      if ($null -ne $sc.topPadding) { try { $cell.TopPadding = [single][double]$sc.topPadding } catch {} }',
  '      if ($null -ne $sc.bottomPadding) { try { $cell.BottomPadding = [single][double]$sc.bottomPadding } catch {} }',
  '      if ($snap.capturedIndents) {',
  '        if ($null -ne $sc.firstLineIndent) { try { $cell.Range.ParagraphFormat.FirstLineIndent = [single][double]$sc.firstLineIndent } catch {} }',
  '        if ($null -ne $sc.leftIndent) { try { $cell.Range.ParagraphFormat.LeftIndent = [single][double]$sc.leftIndent } catch {} }',
  '        if ($null -ne $sc.rightIndent) { try { $cell.Range.ParagraphFormat.RightIndent = [single][double]$sc.rightIndent } catch {} }',
  '      }',
  '      if ($snap.capturedFontSize -and $null -ne $sc.fontSizePt) {',
  '        try { $cell.Range.Font.Size = [single][double]$sc.fontSizePt } catch {}',
  '      }',
  '      if ($snap.capturedHorizontalAlignment -and $null -ne $sc.horizontalAlignment) {',
  '        try { $cell.Range.ParagraphFormat.Alignment = [int]$sc.horizontalAlignment } catch {}',
  '      }',
  '      if ($snap.capturedVerticalAlignment -and $null -ne $sc.verticalAlignment) {',
  '        try { $cell.VerticalAlignment = [int]$sc.verticalAlignment } catch {}',
  '      }',
  '    }',
  '  }',
  '  try {',
  '    $tbl.PreferredWidthType = [int]$snap.preferredWidthType',
  '    if ([int]$snap.preferredWidthType -ne 1) { $tbl.PreferredWidth = [single][double]$snap.preferredWidth }',
  '  } catch {}',
  '  if ($null -ne $snap.headerRowRepeat) {',
  '    try { $tbl.Rows.Item(1).HeadingFormat = if ([bool]$snap.headerRowRepeat) { -1 } else { 0 } } catch {}',
  '  }',
  '  if ($null -ne $snap.allowBreakAcrossPages) {',
  '    try { $tbl.Rows.AllowBreakAcrossPages = if ([bool]$snap.allowBreakAcrossPages) { -1 } else { 0 } } catch {}',
  '  }',
  '  if ($snap.rowHeights) {',
  '    foreach ($rh in @($snap.rowHeights)) {',
  '      try {',
  '        $rowObj = $tbl.Rows.Item([int]$rh.rowIndex)',
  '        $rowObj.HeightRule = [int]$rh.heightRule',
  '        if ([int]$rh.heightRule -ne 0) { $rowObj.Height = [single][double]$rh.height }',
  '      } catch {}',
  '    }',
  '  }',
  '  try { $tbl.AllowAutoFit = [bool]$snap.allowAutoFit } catch {}',
  '}',
  '$app = $null',
  'try {',
  "  $app = [System.Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')",
  '  $doc = Resolve-WordDocument $app ([string]$req.fileName)',
  '  $total = [int]$doc.Tables.Count',
  '  if ($total -lt 1) { throw "当前 Word 文档中没有表格。" }',
  '  $tableIdx0 = $null',
  '  if ($req.restoreLayout -and $null -ne $req.restoreLayout.tableIndex) {',
  '    $tableIdx0 = [int]$req.restoreLayout.tableIndex',
  '  } elseif ($null -ne $req.tableIndex) {',
  '    $tableIdx0 = [int]$req.tableIndex',
  '  } else {',
  '    $tableIdx0 = Find-SelectedTableIndex $app $doc',
  '    if ($null -eq $tableIdx0 -and $total -eq 1) { $tableIdx0 = 0 }',
  '  }',
  '  if ($null -eq $tableIdx0) { throw "未指定 tableIndex，且当前光标不在表格内（文档共有 $total 张表格）。请先指定 tableIndex。" }',
  '  if ($tableIdx0 -lt 0 -or $tableIdx0 -ge $total) { throw "表格索引 $tableIdx0 越界（共 $total 张表格）。" }',
  '  $tbl = $doc.Tables.Item($tableIdx0 + 1)',
  '  $before = Inspect-SingleTable $doc $tbl $tableIdx0',
  '  if ($req.restoreLayout) {',
  '    Restore-TableSnapshot $tbl $req.restoreLayout',
  '    try { $app.ScreenRefresh() } catch {}',
  '    $after = Inspect-SingleTable $doc $tbl $tableIdx0',
  '    $out = @{ ok = $true; method = "com"; tableIndex = $tableIdx0; restored = $true; before = $before; after = $after }',
  '    Write-Output ($out | ConvertTo-Json -Depth 7 -Compress)',
  '    exit 0',
  '  }',
  '  $hasColAlign = $false',
  '  if ($req.columns) { foreach ($cs in @($req.columns)) { if ($cs.horizontalAlignment) { $hasColAlign = $true; break } } }',
  '  $snapOpts = @{',
  '    captureIndents = [bool]$req.clearCellIndents',
  '    captureFontSize = ($null -ne $req.fontSizePt)',
  '    captureHAlign = ([bool]$req.horizontalAlignment -or $hasColAlign)',
  '    captureVAlign = [bool]$req.verticalAlignment',
  '    captureRowHeight = ($null -ne $req.rowHeightPt)',
  '    captureHeaderRepeat = ($null -ne $req.headerRowRepeat)',
  '    captureBreakAcross = ($null -ne $req.allowBreakAcrossPages)',
  '  }',
  '  $prevSnap = Capture-TableSnapshot $tbl $tableIdx0 $snapOpts',
  '  $actions = New-Object System.Collections.ArrayList',
  '  $warnings = New-Object System.Collections.ArrayList',
  '  $outerNest = 1',
  '  try { $outerNest = [int]$tbl.NestingLevel } catch {}',
  '  if ([bool]$req.clearCellIndents) {',
  '    foreach ($cell in $tbl.Range.Cells) {',
  '      try { if ([int]$cell.NestingLevel -ne $outerNest) { continue } } catch {}',
  '      try {',
  '        $pf = $cell.Range.ParagraphFormat',
  '        $pf.CharacterUnitFirstLineIndent = 0',
  '        $pf.FirstLineIndent = 0',
  '        $pf.CharacterUnitLeftIndent = 0',
  '        $pf.LeftIndent = 0',
  '        $pf.CharacterUnitRightIndent = 0',
  '        $pf.RightIndent = 0',
  '      } catch {}',
  '    }',
  '    [void]$actions.Add("clearCellIndents")',
  '  }',
  '  if ($null -ne $req.fontSizePt) {',
  '    $tbl.Range.Font.Size = [single][double]$req.fontSizePt',
  '    [void]$actions.Add("fontSize=" + [double]$req.fontSizePt + "pt")',
  '  }',
  '  if ($req.cellPadding) {',
  '    Apply-TablePadding $tbl $req.cellPadding',
  '    [void]$actions.Add("cellPadding")',
  '  }',
  '  if ($null -ne $req.cellSpacingPt) {',
  '    $tbl.Spacing = [single][double]$req.cellSpacingPt',
  '    [void]$actions.Add("cellSpacing=" + [double]$req.cellSpacingPt + "pt")',
  '  }',
  '  if ($req.alignment) {',
  '    try { $tbl.Rows.Alignment = (Map-NameToRowAlignment $req.alignment); [void]$actions.Add("alignment=" + $req.alignment) } catch { [void]$warnings.Add("设置表格对齐失败：" + $_.Exception.Message) }',
  '  }',
  '  if ($req.horizontalAlignment) {',
  '    $pa = Map-NameToParaAlignment $req.horizontalAlignment',
  '    foreach ($cell in $tbl.Range.Cells) {',
  '      try { if ([int]$cell.NestingLevel -ne $outerNest) { continue } } catch {}',
  '      try { $cell.Range.ParagraphFormat.Alignment = $pa } catch {}',
  '    }',
  '    [void]$actions.Add("horizontalAlignment=" + $req.horizontalAlignment)',
  '  }',
  '  if ($req.verticalAlignment) {',
  '    $va = Map-NameToVerticalAlignment $req.verticalAlignment',
  '    foreach ($cell in $tbl.Range.Cells) {',
  '      try { if ([int]$cell.NestingLevel -ne $outerNest) { continue } } catch {}',
  '      try { $cell.VerticalAlignment = $va } catch {}',
  '    }',
  '    [void]$actions.Add("verticalAlignment=" + $req.verticalAlignment)',
  '  }',
  '  if ($hasColAlign) {',
  '    foreach ($cs in @($req.columns)) {',
  '      if (-not $cs.horizontalAlignment) { continue }',
  '      $cTarget = [int]$cs.index + 1',
  '      $pa = Map-NameToParaAlignment $cs.horizontalAlignment',
  '      foreach ($cell in $tbl.Range.Cells) {',
  '        try { if ([int]$cell.NestingLevel -ne $outerNest) { continue } } catch {}',
  '        if ([int]$cell.ColumnIndex -eq $cTarget) { try { $cell.Range.ParagraphFormat.Alignment = $pa } catch {} }',
  '      }',
  '    }',
  '    [void]$actions.Add("columnHorizontalAlignment")',
  '  }',
  '  if ($null -ne $req.rowHeightPt) {',
  '    $rule = if ($req.rowHeightRule) { Map-NameToHeightRule $req.rowHeightRule } else { 1 }',
  '    $rowHeightOk = $false',
  '    try {',
  '      for ($r = 1; $r -le $tbl.Rows.Count; $r++) {',
  '        $rowObj = $tbl.Rows.Item($r)',
  '        $rowObj.HeightRule = $rule',
  '        if ($rule -ne 0) { $rowObj.Height = [single][double]$req.rowHeightPt }',
  '      }',
  '      $rowHeightOk = $true',
  '    } catch {',
  '      try {',
  '        $tbl.Rows.HeightRule = $rule',
  '        if ($rule -ne 0) { $tbl.Rows.Height = [single][double]$req.rowHeightPt }',
  '        $rowHeightOk = $true',
  '      } catch {',
  '        [void]$warnings.Add("该表格包含纵向合并单元格，Word COM 无法逐行设置行高：" + $_.Exception.Message)',
  '      }',
  '    }',
  '    if ($rowHeightOk) { [void]$actions.Add("rowHeight=" + [double]$req.rowHeightPt + "pt") }',
  '  }',
  '  if ($null -ne $req.headerRowRepeat) {',
  '    try { $tbl.Rows.Item(1).HeadingFormat = if ([bool]$req.headerRowRepeat) { -1 } else { 0 }; [void]$actions.Add("headerRowRepeat") } catch { [void]$warnings.Add("设置标题行重复失败（可能包含纵向合并单元格）：" + $_.Exception.Message) }',
  '  }',
  '  if ($null -ne $req.allowBreakAcrossPages) {',
  '    try { $tbl.Rows.AllowBreakAcrossPages = if ([bool]$req.allowBreakAcrossPages) { -1 } else { 0 }; [void]$actions.Add("allowBreakAcrossPages") } catch { [void]$warnings.Add("设置允许跨页断行失败：" + $_.Exception.Message) }',
  '  }',
  '  $reqColWidthsPt = if ($null -ne $req.columnWidthsPt) { @($req.columnWidthsPt) } else { @() }',
  '  $reqColWidthPcts = if ($null -ne $req.columnWidthPercents) { @($req.columnWidthPercents) } else { @() }',
  '  $reqCols = if ($null -ne $req.columns) { @($req.columns) } else { @() }',
  '  $hasExplicitWidths = (($reqColWidthsPt.Count -gt 0) -or ($reqColWidthPcts.Count -gt 0) -or (@($reqCols | Where-Object { $null -ne $_.widthPt -or $null -ne $_.widthPercent }).Count -gt 0))',
  '  $usableW = Get-PageUsableWidthPt $tbl',
  '  $targetTotalW = if ($null -ne $req.tableWidthPt) { [double]$req.tableWidthPt } elseif ($null -ne $req.tableWidthPercent) { $usableW * ([double]$req.tableWidthPercent / 100.0) } else { $usableW }',
  '  if ($hasExplicitWidths) {',
  '    $structNow = Get-TableRowsAndCells $tbl',
  '    $curWidths = @($structNow.GridWidths)',
  '    $nCols = $curWidths.Count',
  '    $curSum = 0.0; foreach ($cw in $curWidths) { $curSum += [double]$cw }',
  '    $nextWidths = @()',
  '    if ($reqColWidthsPt.Count -gt 0) {',
  '      for ($i = 0; $i -lt $nCols; $i++) {',
  '        $v = if ($i -lt $reqColWidthsPt.Count -and $null -ne $reqColWidthsPt[$i]) { [double]$reqColWidthsPt[$i] } else { [double]$curWidths[$i] }',
  '        $nextWidths += [Math]::Max(12.0, $v)',
  '      }',
  '    } elseif ($reqColWidthPcts.Count -gt 0) {',
  '      $pcts = @(); $pSum = 0.0',
  '      for ($i = 0; $i -lt $nCols; $i++) {',
  '        $p = if ($i -lt $reqColWidthPcts.Count -and $null -ne $reqColWidthPcts[$i]) { [double]$reqColWidthPcts[$i] } else { if ($curSum -gt 0) { ([double]$curWidths[$i] / $curSum) * 100.0 } else { 100.0 / $nCols } }',
  '        $pcts += $p; $pSum += $p',
  '      }',
  '      if ($pSum -le 0) { $pSum = 100.0 }',
  '      for ($i = 0; $i -lt $nCols; $i++) {',
  '        $nextWidths += [Math]::Max(12.0, $targetTotalW * ($pcts[$i] / $pSum))',
  '      }',
  '    } else {',
  '      for ($i = 0; $i -lt $nCols; $i++) { $nextWidths += [Math]::Max(12.0, [double]$curWidths[$i]) }',
  '      foreach ($cs in $reqCols) {',
  '        $idx = [int]$cs.index',
  '        if ($idx -lt 0 -or $idx -ge $nCols) { continue }',
  '        if ($null -ne $cs.widthPt) { $nextWidths[$idx] = [Math]::Max(12.0, [double]$cs.widthPt) }',
  '        elseif ($null -ne $cs.widthPercent) { $nextWidths[$idx] = [Math]::Max(12.0, $targetTotalW * ([double]$cs.widthPercent / 100.0)) }',
  '      }',
  '    }',
  '    Apply-GridColumnWidths $tbl $nextWidths',
  '    [void]$actions.Add("columnWidths")',
  '  } elseif ($req.autoFit) {',
  '    $afMode = [string]$req.autoFit',
  '    if ($afMode -eq "content") {',
  '      Run-CleanAutoFitContent $tbl',
  '      [void]$actions.Add("autoFit=content")',
  '    } elseif ($afMode -eq "window") {',
  '      $tbl.AllowAutoFit = $true',
  '      $tbl.AutoFitBehavior(2)',
  '      [void]$actions.Add("autoFit=window")',
  '    } elseif ($afMode -eq "fixed") {',
  '      $tbl.AllowAutoFit = $false',
  '      try { $tbl.AutoFitBehavior(0) } catch {}',
  '      [void]$actions.Add("autoFit=fixed")',
  '    } elseif ($afMode -eq "distribute") {',
  '      $structNow = Get-TableRowsAndCells $tbl',
  '      $nCols = [int]$structNow.GridColCount',
  '      if ($nCols -gt 0) {',
  '        $distTotal = if ($null -ne $req.tableWidthPt -or $null -ne $req.tableWidthPercent) { $targetTotalW } else { $s = 0.0; foreach ($w in $structNow.GridWidths) { $s += [double]$w }; if ($s -gt 40) { $s } else { $usableW } }',
  '        $eqW = [Math]::Max(12.0, $distTotal / $nCols)',
  '        $eqArr = @(); for ($i = 0; $i -lt $nCols; $i++) { $eqArr += $eqW }',
  '        Apply-GridColumnWidths $tbl $eqArr',
  '      }',
  '      [void]$actions.Add("autoFit=distribute")',
  '    } elseif ($afMode -eq "fit_single_line") {',
  '      $userLockedLR = ($req.cellPadding -and ($null -ne $req.cellPadding.left -or $null -ne $req.cellPadding.right))',
  '      if (-not $userLockedLR) {',
  '        $curL = [double]$before.paddingPt.left; $curR = [double]$before.paddingPt.right',
  '        if ($curL -gt 2.2 -or $curR -gt 2.2) {',
  '          Apply-TablePadding $tbl @{ left = [Math]::Min($curL, 2.2); right = [Math]::Min($curR, 2.2) }',
  '          [void]$actions.Add("tightenPadding=2.2pt")',
  '        }',
  '      }',
  '      Run-CleanAutoFitContent $tbl',
  '      try { $app.ScreenRefresh() } catch {}',
  '      $mid = Inspect-SingleTable $doc $tbl $tableIdx0',
  '      if ([int]$mid.wrappedCellCount -gt 0 -and (-not $userLockedLR)) {',
  '        $midL = [double]$mid.paddingPt.left; $midR = [double]$mid.paddingPt.right',
  '        if ($midL -gt 1.2 -or $midR -gt 1.2) {',
  '          Apply-TablePadding $tbl @{ left = [Math]::Min($midL, 1.2); right = [Math]::Min($midR, 1.2) }',
  '          Run-CleanAutoFitContent $tbl',
  '          try { $app.ScreenRefresh() } catch {}',
  '          $mid = Inspect-SingleTable $doc $tbl $tableIdx0',
  '          [void]$actions.Add("tightenPadding=1.2pt")',
  '        }',
  '      }',
  '      $fillPage = if ($null -ne $req.fillPageWidth) { [bool]$req.fillPageWidth } else { $true }',
  '      $midWidths = @($mid.columnWidthsPt)',
  '      $midSum = 0.0; foreach ($mw in $midWidths) { $midSum += [double]$mw }',
  '      if ($midWidths.Count -gt 0) {',
  '        if ([int]$mid.wrappedCellCount -eq 0 -and $fillPage -and $midSum -lt ($targetTotalW - 2.0)) {',
  '          $extra = $targetTotalW - $midSum',
  '          $eqPool = $extra * 0.5; $prPool = $extra * 0.5; $n = $midWidths.Count',
  '          $expWidths = @()',
  '          for ($i = 0; $i -lt $n; $i++) {',
  '            $w = [Math]::Max(12.0, [double]$midWidths[$i])',
  '            $add = ($eqPool / $n) + $(if ($midSum -gt 0) { $prPool * ($w / $midSum) } else { $prPool / $n })',
  '            $expWidths += [Math]::Round($w + $add, 1)',
  '          }',
  '          Apply-GridColumnWidths $tbl $expWidths',
  '          [void]$actions.Add("expandSlackToPageWidth")',
  '        } elseif ([int]$mid.wrappedCellCount -gt 0 -and $midSum -lt ($targetTotalW - 1.5)) {',
  '          $extra = $targetTotalW - $midSum',
  '          $wrapWeights = @(); for ($i = 0; $i -lt $midWidths.Count; $i++) { $wrapWeights += 0.0 }',
  '          $wSum = 0.0',
  '          foreach ($wc in $mid.wrappedCells) {',
  '            $ci = [int]$wc.col',
  '            if ($ci -ge 0 -and $ci -lt $wrapWeights.Count) { $wrapWeights[$ci] += [double]$wc.lines; $wSum += [double]$wc.lines }',
  '          }',
  '          if ($wSum -gt 0) {',
  '            $boosted = @()',
  '            for ($i = 0; $i -lt $midWidths.Count; $i++) {',
  '              $boosted += [Math]::Round([Math]::Max(12.0, [double]$midWidths[$i]) + $extra * ($wrapWeights[$i] / $wSum), 1)',
  '            }',
  '            Apply-GridColumnWidths $tbl $boosted',
  '            [void]$actions.Add("boostWrappedColumns")',
  '          }',
  '        } elseif ($midSum -gt ($targetTotalW + 2.0)) {',
  '          $scale = $targetTotalW / $midSum',
  '          $scaled = @()',
  '          foreach ($mw in $midWidths) { $scaled += [Math]::Round([Math]::Max(12.0, [double]$mw * $scale), 1) }',
  '          Apply-GridColumnWidths $tbl $scaled',
  '          [void]$actions.Add("clampToPageWidth")',
  '        }',
  '      }',
  '      [void]$actions.Add("autoFit=fit_single_line")',
  '    }',
  '  } elseif ($null -ne $req.tableWidthPt -or $null -ne $req.tableWidthPercent) {',
  '    $structNow = Get-TableRowsAndCells $tbl',
  '    $curWidths = @($structNow.GridWidths)',
  '    $curSum = 0.0; foreach ($cw in $curWidths) { $curSum += [double]$cw }',
  '    if ($curWidths.Count -gt 0 -and $curSum -gt 0) {',
  '      $scale = $targetTotalW / $curSum',
  '      $scaled = @()',
  '      foreach ($cw in $curWidths) { $scaled += [Math]::Round([Math]::Max(12.0, [double]$cw * $scale), 1) }',
  '      Apply-GridColumnWidths $tbl $scaled',
  '      [void]$actions.Add("tableWidth=" + [Math]::Round($targetTotalW, 1) + "pt")',
  '    }',
  '  }',
  '  try { $app.ScreenRefresh() } catch {}',
  '  $after = Inspect-SingleTable $doc $tbl $tableIdx0',
  '  $out = @{',
  '    ok = $true',
  "    method = 'com'",
  '    tableIndex = $tableIdx0',
  '    before = $before',
  '    after = $after',
  '    previousLayout = $prevSnap',
  '    appliedActions = @($actions)',
  '    warnings = @($warnings)',
  '  }',
  '  Write-Output ($out | ConvertTo-Json -Depth 7 -Compress)',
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

export function inspectWordTablesViaCom(
  req: WordTableInspectComRequest,
): Promise<WordTableInspectComResponse> {
  return runPowerShellWordTable<WordTableInspectComResponse>(
    WIN_WORD_INSPECT_TABLES_SCRIPT,
    req,
    '通过 Word COM 读取表格布局失败',
    15_000,
  );
}

export function formatWordTableViaCom(
  req: WordTableFormatComRequest,
): Promise<WordTableFormatComResponse> {
  return runPowerShellWordTable<WordTableFormatComResponse>(
    WIN_WORD_FORMAT_TABLE_SCRIPT,
    req,
    '通过 Word COM 调整表格布局失败',
    25_000,
  );
}
