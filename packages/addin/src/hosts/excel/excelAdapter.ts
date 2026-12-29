import type {
  AttachmentItem,
  CitationTarget,
  SelectionSyncReason,
  ToolCallRequest,
  ToolCallResult,
  ToolDefinition,
} from '@gemini-office/shared';
import {
  cropOfficeImageComApi,
  extractOfficeVisualImageApi,
  inspectOfficeVisualSelectionApi,
  type PptComCropState,
} from '../../core/api';
import {
  cropImageRegionToPng,
  detectBlankBorderTrim,
  normalizeExtractedImageToAttachment,
  sanitizeImageFileName,
  stripDataUrlPrefix,
} from '../../core/imageTrim';
import {
  getOfficeDocumentFileName,
  readCurrentOfficeFileBase64,
  subscribeOfficeSelectionChanged,
  type HostAdapter,
  type HostContextSnapshot,
  type HostTargetLock,
  type SelectionQuote,
  type ToolExecutionContext,
  type UndoCapability,
} from '../../core/hostAdapter';

function supportsExcelApi(version: string): boolean {
  try {
    return Boolean(Office?.context?.requirements?.isSetSupported('ExcelApi', version));
  } catch {
    return false;
  }
}

function encodeExcelVisualSource(sheetName: string, shapeIdOrName: string): string {
  return `excel:visual:${encodeURIComponent(sheetName)}:${encodeURIComponent(shapeIdOrName)}`;
}

function decodeExcelVisualSource(source: string): { sheetName: string; shapeId: string } | null {
  const m = /^excel:visual:([^:]+):(.+)$/.exec(source || '');
  if (!m) return null;
  try {
    return {
      sheetName: decodeURIComponent(m[1]!),
      shapeId: decodeURIComponent(m[2]!),
    };
  } catch {
    return null;
  }
}

const EXCEL_ERROR_TOKENS = new Set([
  '#REF!',
  '#DIV/0!',
  '#VALUE!',
  '#NAME?',
  '#N/A',
  '#NUM!',
  '#NULL!',
  '#SPILL!',
  '#CALC!',
]);

function isExcelErrorValue(val: unknown): boolean {
  return typeof val === 'string' && EXCEL_ERROR_TOKENS.has(val.trim().toUpperCase());
}

function isExcelErrorCell(val: unknown, valueType?: unknown, formula?: unknown): boolean {
  if (valueType !== undefined && valueType !== null && String(valueType).trim() !== '') {
    return String(valueType).trim().toLowerCase() === 'error';
  }
  if (!isExcelErrorValue(val)) return false;
  if (typeof formula === 'string') {
    const trimmed = formula.trim();
    if (trimmed.startsWith("'")) return false;
    // Without valueTypes metadata, treat formula-evaluated errors as errors, not literal text strings
    if (trimmed.length > 0 && !trimmed.startsWith('=')) return false;
  }
  return true;
}

async function loadRangeValuesFormulasAndTypes(
  context: Excel.RequestContext,
  range: Excel.Range,
): Promise<unknown[][] | undefined> {
  try {
    range.load('values,formulas,valueTypes');
    await context.sync();
    const vt = (range as unknown as { valueTypes?: unknown[][] }).valueTypes;
    return Array.isArray(vt) ? vt : undefined;
  } catch (err) {
    const obj = err as { code?: unknown; message?: unknown } | null;
    const code = String(obj?.code ?? '');
    const msg = String(obj?.message ?? err ?? '');
    const isUnsupportedProp =
      code === 'InvalidArgument' ||
      code === 'ApiNotFound' ||
      /valueTypes|InvalidArgument|ApiNotFound|not\s+supported/i.test(msg);
    if (!isUnsupportedProp) {
      throw err;
    }
    range.load('values,formulas');
    await context.sync();
    const vt = (range as unknown as { valueTypes?: unknown[][] }).valueTypes;
    return Array.isArray(vt) ? vt : undefined;
  }
}

function isExcelNoDependencyError(err: unknown): boolean {
  if (!err || typeof err !== 'object') {
    const msg = String(err ?? '');
    return /\bItemNotFound\b/i.test(msg);
  }
  const obj = err as { code?: unknown; message?: unknown; debugInfo?: { code?: unknown; message?: unknown } };
  const code = String(obj.code ?? obj.debugInfo?.code ?? '');
  const msg = String(obj.message ?? obj.debugInfo?.message ?? '');
  if (code === 'ItemNotFound') return true;
  if (/\bItemNotFound\b/i.test(msg)) return true;
  if (/no\s+(direct\s+)?(precedents|dependents)/i.test(msg)) return true;
  return false;
}

function colIndexToLetter(colIdxZeroBased: number): string {
  let n = colIdxZeroBased + 1;
  let s = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function formatMatrixAsMarkdown(values: unknown[][], maxRows = 30, maxCols = 15): string {
  const rows = values.slice(0, maxRows).map((r) =>
    r.slice(0, maxCols).map((cell) =>
      String(cell ?? '')
        .replace(/\|/g, '\\|')
        .replace(/\r?\n/g, ' '),
    ),
  );
  if (rows.length === 0) return '';
  const header = rows[0]!;
  const sep = header.map(() => '---');
  const body = rows.slice(1);
  return [
    `| ${header.join(' | ')} |`,
    `| ${sep.join(' | ')} |`,
    ...body.map((r) => `| ${r.join(' | ')} |`),
  ].join('\n');
}

const EXCEL_MAX_ROW = 1_048_576;
const EXCEL_MAX_COL = 16_384; // XFD

function letterToColOneBased(letters: string): number {
  let acc = 0;
  for (const ch of letters.toUpperCase()) {
    acc = acc * 26 + (ch.charCodeAt(0) - 64);
  }
  return acc;
}

function parseA1CellCoords(cellToken: string): { col: number; row: number } | null {
  const m = /^\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)$/.exec(cellToken.trim());
  if (!m) return null;
  const col = letterToColOneBased(m[1]!);
  const row = Number(m[2]!);
  if (!Number.isSafeInteger(col) || col < 1 || col > EXCEL_MAX_COL) return null;
  if (!Number.isSafeInteger(row) || row < 1 || row > EXCEL_MAX_ROW) return null;
  return { col, row };
}

function parseStrictA1Range(
  rangeAddress: string,
): { ok: true; start: { col: number; row: number }; end?: { col: number; row: number } } | { ok: false; error: string } {
  const cleaned = String(rangeAddress || '').trim();
  if (!cleaned) {
    return { ok: false, error: '单元格地址不能为空' };
  }
  const parts = cleaned.split(':');
  if (parts.length > 2) {
    return { ok: false, error: `无效的单元格区域地址「${cleaned}」（包含多余的冒号）` };
  }
  const start = parseA1CellCoords(parts[0]!);
  if (!start) {
    return { ok: false, error: `无效的起始单元格地址「${parts[0]}」` };
  }
  if (parts.length === 1) {
    return { ok: true, start };
  }
  const end = parseA1CellCoords(parts[1]!);
  if (!end) {
    return { ok: false, error: `无效的结束单元格地址「${parts[1]}」（完整地址：${cleaned}）` };
  }
  if (end.row < start.row || end.col < start.col) {
    return { ok: false, error: `单元格区域起止顺序无效「${cleaned}」` };
  }
  return { ok: true, start, end };
}

function buildLocalRangeAddress(
  rowIndex: number,
  columnIndex: number,
  rowCount: number,
  columnCount: number,
): string {
  const startRef = `${colIndexToLetter(columnIndex)}${rowIndex + 1}`;
  if (rowCount <= 1 && columnCount <= 1) return startRef;
  const endRef = `${colIndexToLetter(columnIndex + columnCount - 1)}${rowIndex + rowCount}`;
  return `${startRef}:${endRef}`;
}

function normalizeExcelCellValue(val: unknown): string {
  if (val === null || val === undefined) return '';
  if (typeof val === 'number' || typeof val === 'boolean') return `${typeof val}:${String(val)}`;
  return `string:${String(val)}`;
}

function matricesEqualForUndo(expected: unknown[][], actual: unknown[][]): {
  equal: boolean;
  mismatchDetail?: string;
} {
  if (!Array.isArray(actual) || actual.length !== expected.length) {
    return { equal: false, mismatchDetail: '区域行数发生变化' };
  }
  for (let r = 0; r < expected.length; r += 1) {
    const expRow = expected[r] || [];
    const actRow = actual[r] || [];
    if (!Array.isArray(actRow) || actRow.length !== expRow.length) {
      return { equal: false, mismatchDetail: `第 ${r + 1} 行列数发生变化` };
    }
    for (let c = 0; c < expRow.length; c += 1) {
      if (normalizeExcelCellValue(expRow[c]) !== normalizeExcelCellValue(actRow[c])) {
        return {
          equal: false,
          mismatchDetail: `第 ${r + 1} 行第 ${c + 1} 列期望「${String(expRow[c] ?? '')}」，当前为「${String(actRow[c] ?? '')}」`,
        };
      }
    }
  }
  return { equal: true };
}

function parseSheetAndRange(address: string): { sheetName?: string; rangeAddress: string } {
  const trimmed = String(address || '').trim();
  const bangIdx = trimmed.lastIndexOf('!');
  if (bangIdx < 0) {
    return { rangeAddress: trimmed };
  }
  let sheetPart = trimmed.slice(0, bangIdx).trim();
  if (sheetPart.startsWith("'") && sheetPart.endsWith("'") && sheetPart.length >= 2) {
    sheetPart = sheetPart.slice(1, -1).replace(/''/g, "'");
  }
  return {
    sheetName: sheetPart || undefined,
    rangeAddress: trimmed.slice(bangIdx + 1).trim(),
  };
}

function checkSheetNameConflict(
  explicitSheetName: string | undefined,
  address: string | undefined,
): string | null {
  const sheetArg = explicitSheetName?.trim();
  if (!sheetArg || !address) return null;
  const parsed = parseSheetAndRange(address);
  if (parsed.sheetName && parsed.sheetName !== sheetArg) {
    return `参数 sheetName（${sheetArg}）与地址中指定的工作表（${parsed.sheetName}）冲突，已阻止执行`;
  }
  return null;
}

function getWorksheet(context: Excel.RequestContext, sheetName?: string): Excel.Worksheet {
  return sheetName
    ? context.workbook.worksheets.getItem(sheetName)
    : context.workbook.worksheets.getActiveWorksheet();
}

async function resolveWorksheetForUndo(
  context: Excel.RequestContext,
  sheetId: string | undefined,
  sheetName: string,
): Promise<Excel.Worksheet> {
  if (sheetId) {
    const sheets = context.workbook.worksheets;
    sheets.load('items/id,items/name');
    await context.sync();
    const byId = sheets.items.find((s) => typeof s.id === 'string' && s.id === sheetId);
    if (byId) return byId;
    throw new Error(`原工作表「${sheetName}」（ID: ${sheetId}）已被删除，无法自动回退`);
  }
  return context.workbook.worksheets.getItem(sheetName);
}

interface ExcelVisibilitySegment {
  address: string;
  hidden: boolean;
}

type ExcelUndoSnapshot = (
  | {
      kind?: 'range';
      sheetName: string;
      sheetId?: string;
      address: string;
      rowIndex?: number;
      columnIndex?: number;
      rowCount?: number;
      columnCount?: number;
      previousFormulas: unknown[][];
      writtenFormulas?: unknown[][];
      didModifyNumberFormat?: boolean;
      modifiedNumberFormatMask?: boolean[][];
      previousNumberFormat?: string[][];
      writtenNumberFormat?: string[][];
      didModifyColumnWidths?: boolean;
      previousColumnWidths?: Array<{ colIndex: number; width: number }>;
      writtenColumnWidths?: Array<{ colIndex: number; width: number }>;
      label: string;
    }
  | {
      kind: 'visibility';
      sheetName: string;
      sheetId?: string;
      address: string;
      target: 'row' | 'column';
      previousSegments: ExcelVisibilitySegment[];
      appliedHidden: boolean;
      mixedUnknown?: boolean;
      label: string;
    }
  | {
      kind: 'crop-com';
      sheetName?: string;
      shapeId?: string;
      shapeName?: string;
      fileName?: string;
      previousCrop: PptComCropState;
      label: string;
    }
  | {
      kind: 'non-restorable';
      opName: string;
      label: string;
      reason: string;
    }
) & { seq: number; docId?: string; turnId?: string; turnOrder?: number };

const EXCEL_TOOLS: ToolDefinition[] = [
  {
    name: 'excel_get_workbook_overview',
    description:
      '获取整个 Excel 工作簿的结构目录：所有工作表名称、已用区域（UsedRange）范围与行列数、首行表头预览、已有结构化表/图表/透视表列表。操作复杂工作簿前应优先调用。',
    category: 'read',
    host: 'excel',
    parameters: {
      type: 'object',
      properties: {},
    },
  },
  {
    name: 'excel_read_range',
    description:
      '读取指定工作表和单元格区域的 values（计算后数值）、numberFormat（同尺寸格式矩阵）与公式信息（formulaCount、formulasSample，可选完整 formulas 矩阵）。支持按行列分页读取。',
    category: 'read',
    host: 'excel',
    parameters: {
      type: 'object',
      properties: {
        sheetName: {
          type: 'string',
          description: '可选：工作表名称；省略则读取当前激活工作表',
        },
        address: {
          type: 'string',
          description: '可选：A1 区域地址如 "A1:H40"；省略则读取 UsedRange',
        },
        maxRows: {
          type: 'integer',
          description: '最多返回行数（默认 80，上限 200）',
        },
        maxCols: {
          type: 'integer',
          description: '可选：最多返回列数（默认 30，上限 100）',
        },
        rowOffset: {
          type: 'integer',
          description: '可选：行分页偏移（0-based，默认 0）',
        },
        colOffset: {
          type: 'integer',
          description: '可选：列分页偏移（0-based，默认 0）',
        },
        includeNumberFormat: {
          type: 'boolean',
          description: '可选：是否返回与 values 同尺寸的 numberFormat 矩阵（默认 true）',
        },
        includeFormulas: {
          type: 'boolean',
          description: '可选：是否同时返回完整的 formulas 二维矩阵（默认 false，始终返回 formulaCount 与 formulasSample）',
        },
      },
    },
  },
  {
    name: 'excel_scan_errors',
    description:
      '分块扫描指定工作表或全部工作表中的真实公式错误值（结合 valueTypes 区分真实错误与纯文本 #N/A），返回出错单元格坐标、公式与扫描覆盖范围（支持大表翻页续扫）。',
    category: 'read',
    host: 'excel',
    parameters: {
      type: 'object',
      properties: {
        sheetName: {
          type: 'string',
          description: '可选：只扫描指定工作表；省略则扫描整个工作簿全部工作表',
        },
        startRowOffset: {
          type: 'integer',
          description: '可选：行起始偏移（0-based，用于超大表续扫，默认 0）',
        },
        startColOffset: {
          type: 'integer',
          description: '可选：列起始偏移（0-based，默认 0）',
        },
        maxScanRows: {
          type: 'integer',
          description: '可选：单次每表最多扫描行数（默认 50000）',
        },
        maxScanCols: {
          type: 'integer',
          description: '可选：单次每表最多扫描列数（默认 500）',
        },
        maxErrors: {
          type: 'integer',
          description: '可选：最多展示错误条数（默认 100，上限 500）',
        },
      },
    },
  },
  {
    name: 'excel_trace_dependencies',
    description:
      '追踪指定单元格的公式直接前驱（Precedents，引用了哪些单元格）和直接后继（Dependents，被哪些公式引用），防止误改导致下游模型报错。',
    category: 'read',
    host: 'excel',
    parameters: {
      type: 'object',
      properties: {
        sheetName: {
          type: 'string',
          description: '可选：工作表名称（省略为当前激活工作表）',
        },
        cellAddress: {
          type: 'string',
          description: '目标单元格地址，如 "D12"',
        },
      },
      required: ['cellAddress'],
    },
  },
  {
    name: 'excel_write_range',
    description:
      '向指定起始单元格写入二维数据或动态公式矩阵（以 "=" 开头的字符串自动作为 Excel 公式写入）。自动对齐目标区域大小，自动记录回滚快照，并在写入后自动重算并扫描是否产生 #REF!/#DIV/0!/#NAME? 等错误。',
    category: 'write',
    host: 'excel',
    parameters: {
      type: 'object',
      properties: {
        sheetName: {
          type: 'string',
          description: '可选：目标工作表名称（省略为当前激活工作表）',
        },
        startCell: {
          type: 'string',
          description: '左上角起始单元格，如 "A1" 或 "E2"',
        },
        data: {
          type: 'array',
          items: {
            type: 'array',
            items: { type: 'string' },
          },
          description:
            '二维数组（每行长度应一致）。数值可写数字或数字字符串，动态公式以 "=" 开头（如 "=SUM(B2:B10)"）',
        },
        numberFormat: {
          type: 'string',
          description: '可选：统一应用到该区域的数字格式，如 "#,##0.00"、"0.0%"、"¥#,##0"、"yyyy-mm-dd"',
        },
        autoFitColumns: {
          type: 'boolean',
          description: '写入后是否自动调整列宽（默认 true）',
        },
      },
      required: ['startCell', 'data'],
    },
  },
  {
    name: 'excel_format_range',
    description: '对指定单元格区域应用专业视觉格式（加粗、字号、字体色、填充底色、对齐、数字格式、边框、自动列宽）。',
    category: 'write',
    host: 'excel',
    parameters: {
      type: 'object',
      properties: {
        sheetName: { type: 'string', description: '可选：工作表名' },
        address: { type: 'string', description: '目标区域，如 "A1:F1"' },
        bold: { type: 'boolean' },
        italic: { type: 'boolean' },
        fontSize: { type: 'number' },
        fontColor: { type: 'string', description: '十六进制颜色如 "#FFFFFF"' },
        fillColor: { type: 'string', description: '单元格底色如 "#1E3A8A" 或 "#F1F5F9"' },
        numberFormat: { type: 'string', description: '数字格式如 "#,##0.00" 或 "0.0%"' },
        horizontalAlignment: {
          type: 'string',
          enum: ['Left', 'Center', 'Right'],
        },
        addThinBorders: { type: 'boolean' },
        autoFitColumns: { type: 'boolean' },
      },
      required: ['address'],
    },
  },
  {
    name: 'excel_add_conditional_format',
    description: '为指定数值区域添加原生条件格式（色阶 colorScale、数据条 dataBar 或数值阈值高亮 highlight）。',
    category: 'write',
    host: 'excel',
    parameters: {
      type: 'object',
      properties: {
        sheetName: { type: 'string' },
        address: { type: 'string', description: '目标区域，如 "D2:D20"' },
        kind: {
          type: 'string',
          enum: ['colorScale', 'dataBar', 'greaterThan', 'lessThan'],
        },
        threshold: {
          type: 'number',
          description: '当 kind 为 greaterThan 或 lessThan 时必填的阈值',
        },
        fillColor: {
          type: 'string',
          description: '高亮底色（默认 "#FEE2E2" 或 "#DCFCE7"）',
        },
      },
      required: ['address', 'kind'],
    },
  },
  {
    name: 'excel_manage_sheet',
    description: '新建工作表、重命名工作表、激活工作表，或将指定区域转为结构化 Excel Table（带筛选与专业配色）。',
    category: 'write',
    host: 'excel',
    parameters: {
      type: 'object',
      properties: {
        action: {
          type: 'string',
          enum: ['add_sheet', 'rename_sheet', 'activate_sheet', 'create_table'],
        },
        sheetName: { type: 'string', description: '源/目标工作表名称' },
        newName: { type: 'string', description: 'rename_sheet 或 create_table 的新名称' },
        tableRange: { type: 'string', description: 'create_table 时的区域如 "A1:F20"' },
      },
      required: ['action'],
    },
  },
  {
    name: 'excel_create_chart',
    description: '基于指定数据区域在工作表中创建原生可编辑 Excel 图表（柱状、条形、折线、饼图、环形、面积、散点）。',
    category: 'write',
    host: 'excel',
    parameters: {
      type: 'object',
      properties: {
        sheetName: { type: 'string', description: '可选：数据所在工作表名' },
        sourceAddress: { type: 'string', description: '图表数据源区域（含表头与分类列），如 "A1:D6"' },
        chartType: {
          type: 'string',
          enum: [
            'ColumnClustered',
            'BarClustered',
            'Line',
            'LineMarkers',
            'Pie',
            'Doughnut',
            'Area',
            'XYScatter',
          ],
          description: '图表类型',
        },
        title: { type: 'string', description: '图表标题' },
        positionCell: {
          type: 'string',
          description: '可选：图表左上角放置的锚点单元格，如 "G2"',
        },
      },
      required: ['sourceAddress', 'chartType'],
    },
  },
  {
    name: 'excel_create_pivot_table',
    description: '基于源数据区域创建一个原生 Excel 数据透视表（PivotTable），自动配置行、列与数值汇总字段。',
    category: 'write',
    host: 'excel',
    parameters: {
      type: 'object',
      properties: {
        name: { type: 'string', description: '透视表名称（工作簿内唯一）' },
        sourceSheet: { type: 'string', description: '源数据所在工作表名' },
        sourceAddress: { type: 'string', description: '源数据区域（含表头），如 "A1:G200"' },
        destSheet: { type: 'string', description: '目标工作表名（若不存在将自动新建）' },
        destCell: { type: 'string', description: '目标起始单元格，默认 "A3"' },
        rowFields: {
          type: 'array',
          items: { type: 'string' },
          description: '行维度字段名列表（需与源表头完全一致）',
        },
        columnFields: {
          type: 'array',
          items: { type: 'string' },
          description: '可选：列维度字段名列表',
        },
        dataFields: {
          type: 'array',
          items: { type: 'string' },
          description: '数值汇总字段名列表（默认按 Sum 汇总）',
        },
      },
      required: ['name', 'sourceAddress', 'rowFields', 'dataFields'],
    },
  },
  {
    name: 'excel_crop_image',
    description:
      '裁剪 Excel 工作表中的现有图片（Windows 桌面版通过 Excel COM PictureFormat.Crop 原生无损裁剪，保留画质、层级与「取消裁剪」能力）。支持自动去除四周透明/纯白/纯色空白边框（可调留白 paddingPt 与容差 tolerance），也支持手动指定四边裁剪比例。',
    category: 'write',
    host: 'excel',
    parameters: {
      type: 'object',
      properties: {
        sheetName: {
          type: 'string',
          description: '可选：图片所在工作表名称（省略为当前工作表）',
        },
        shapeId: {
          type: 'string',
          description: '可选：目标图片 shapeId（省略则使用当前选中的图片）',
        },
        shapeName: {
          type: 'string',
          description: '可选：目标图片名称',
        },
        mode: {
          type: 'string',
          enum: ['auto', 'manual'],
          description: '裁剪模式：auto 自动去白边/透明边（默认）；manual 手动按比例裁剪',
        },
        paddingPt: {
          type: 'number',
          description: '可选：auto 模式下保留的安全留白 (pt)，默认 6',
        },
        tolerance: {
          type: 'number',
          description: '可选：auto 模式背景色/透明度容差 (0-80)，默认 18',
        },
        bgColor: {
          type: 'string',
          description: '可选：auto 模式指定背景色（如 "#FFFFFF"），省略则自动从四角采样',
        },
        cropLeft: { type: 'number', description: '可选：manual 模式左侧裁剪比例 (0-0.49)' },
        cropTop: { type: 'number', description: '可选：manual 模式顶部裁剪比例 (0-0.49)' },
        cropRight: { type: 'number', description: '可选：manual 模式右侧裁剪比例 (0-0.49)' },
        cropBottom: { type: 'number', description: '可选：manual 模式底部裁剪比例 (0-0.49)' },
      },
    },
  },
  {
    name: 'excel_find_cells',
    description:
      '在当前工作表或整个工作簿中快速搜索匹配关键词的单元格（支持同时搜索显示值与原始公式），返回匹配单元格坐标、数值与公式，避免为了定位数据而大范围分页读取。',
    category: 'read',
    host: 'excel',
    parameters: {
      type: 'object',
      properties: {
        query: {
          type: 'string',
          description: '要搜索的关键词或公式片段',
        },
        sheetName: {
          type: 'string',
          description: '可选：仅搜索指定工作表；省略则搜索全部工作表',
        },
        searchIn: {
          type: 'string',
          enum: ['both', 'values', 'formulas'],
          description: '搜索范围：both 同时搜数值和公式（默认）、values 仅值、formulas 仅公式',
        },
        matchCase: {
          type: 'boolean',
          description: '是否区分大小写（默认 false）',
        },
        completeMatch: {
          type: 'boolean',
          description: '是否全字精确匹配（默认 false，子串包含匹配）',
        },
        maxResults: {
          type: 'integer',
          description: '最多返回匹配条数（默认 50，上限 150）',
        },
        startRowOffset: {
          type: 'integer',
          description: '可选：行起始偏移（0-based，用于超大表续扫，默认 0）',
        },
        startColOffset: {
          type: 'integer',
          description: '可选：列起始偏移（0-based，默认 0）',
        },
        maxScanRows: {
          type: 'integer',
          description: '可选：单次每表最多扫描行数（默认 50000）',
        },
        maxScanCols: {
          type: 'integer',
          description: '可选：单次每表最多扫描列数（默认 500）',
        },
      },
      required: ['query'],
    },
  },
  {
    name: 'excel_modify_rows_cols',
    description:
      '在指定工作表中插入、删除、隐藏或取消隐藏行或列。删除后会自动扫描当前工作表是否引入新的 #REF! 等公式错误并提示自修复；隐藏/取消隐藏操作支持撤销。',
    category: 'write',
    host: 'excel',
    parameters: {
      type: 'object',
      properties: {
        sheetName: {
          type: 'string',
          description: '可选：目标工作表名称（省略为当前激活工作表）',
        },
        target: {
          type: 'string',
          enum: ['row', 'column'],
          description: '操作对象：row（行）或 column（列）',
        },
        action: {
          type: 'string',
          enum: ['insert', 'delete', 'hide', 'unhide'],
          description: '操作类型',
        },
        start: {
          type: 'string',
          description: '起始位置：行请传 1-based 行号（如 "5"），列请传列字母（如 "C"）或 1-based 列号（如 "3"）',
        },
        count: {
          type: 'integer',
          description: '连续操作的行数或列数（默认 1，上限 100）',
        },
      },
      required: ['target', 'action', 'start'],
    },
  },
  {
    name: 'excel_sort_filter',
    description:
      '对工作表区域执行多列排序（sort）、启用或应用自动筛选（filter，需要 ExcelApi 1.9+），或清除筛选条件（clear_filter）。列定位支持表头名称、列字母（如 "C"）或区域内 0-based 列偏移。',
    category: 'write',
    host: 'excel',
    parameters: {
      type: 'object',
      properties: {
        sheetName: { type: 'string', description: '可选：工作表名称（省略为当前激活工作表）' },
        address: {
          type: 'string',
          description: '可选：目标数据区域如 "A1:F50"（省略则使用当前工作表 UsedRange）',
        },
        mode: {
          type: 'string',
          enum: ['sort', 'filter', 'clear_filter'],
          description: '操作模式：sort 排序、filter 自动筛选、clear_filter 清除筛选',
        },
        sortBy: {
          type: 'array',
          description: 'mode=sort 必填：排序字段列表（按优先级顺序）',
          items: {
            type: 'object',
            properties: {
              column: {
                type: 'string',
                description: '表头名（如 "销售额"）、列字母（如 "D"）或区域内 0-based 列偏移（如 "2"）',
              },
              ascending: { type: 'boolean', description: '是否升序（默认 true）' },
            },
            required: ['column'],
          },
        },
        hasHeaders: { type: 'boolean', description: 'sort 时首行是否为表头（默认 true）' },
        matchCase: { type: 'boolean', description: 'sort 时是否区分大小写（默认 false）' },
        chineseMethod: {
          type: 'string',
          enum: ['PinYin', 'StrokeCount'],
          description: '可选：中文排序方式（拼音 PinYin 或笔画 StrokeCount）',
        },
        column: {
          type: 'string',
          description: 'mode=filter 可选：要筛选的列名/列字母/0-based 列偏移（省略则仅打开筛选下拉按钮）',
        },
        filterValues: {
          type: 'array',
          items: { type: 'string' },
          description: '可选：按枚举值筛选（保留列表中的值）',
        },
        criterion1: {
          type: 'string',
          description: '可选：自定义条件 1（如 ">1000"、"<>0"、"=华东*"）',
        },
        criterion2: { type: 'string', description: '可选：自定义条件 2' },
        operator: {
          type: 'string',
          enum: ['And', 'Or'],
          description: '可选：criterion1 与 criterion2 的组合逻辑（默认 And）',
        },
        topItems: {
          type: 'integer',
          description: '可选：筛选前 N 项（如 10 表示 Top 10）',
        },
      },
      required: ['mode'],
    },
  },
];

function isLeadingZeroIdentifier(trimmed: string): boolean {
  // Multi-digit integer strings starting with 0 (e.g. "00123", "000045", "01") are IDs/codes, not numbers
  return /^[+-]?0\d+$/.test(trimmed);
}

function coerceCellInput(
  raw: unknown,
  opts?: { forceText?: boolean },
): { value: string | number | boolean; preserveText: boolean } {
  if (opts?.forceText) {
    if (raw === null || raw === undefined) return { value: '', preserveText: true };
    return { value: String(raw), preserveText: true };
  }
  if (typeof raw === 'number' || typeof raw === 'boolean') {
    return { value: raw, preserveText: false };
  }
  const s = String(raw ?? '');
  if (s.startsWith('=')) return { value: s, preserveText: false }; // Excel formula
  if (s.startsWith("'")) return { value: s, preserveText: true };
  const trimmed = s.trim();
  if (trimmed !== '' && isLeadingZeroIdentifier(trimmed)) {
    return { value: s, preserveText: true };
  }
  if (trimmed !== '' && /^-?\d+(\.\d+)?$/.test(trimmed)) {
    // Preserve long digit strings (>15 digits like ID numbers / bank cards) as exact text
    const digitsOnly = trimmed.replace(/[^0-9]/g, '');
    if (digitsOnly.length > 15) {
      return { value: s, preserveText: true };
    }
    const num = Number(trimmed);
    if (Number.isSafeInteger(num) || (!Number.isNaN(num) && trimmed.length <= 15)) {
      return { value: num, preserveText: false };
    }
  }
  return { value: s, preserveText: false };
}

export class ExcelHostAdapter implements HostAdapter {
  readonly host = 'excel' as const;
  readonly displayName = 'Excel';

  private undoStack: ExcelUndoSnapshot[] = [];
  private evictedMutations: Array<{
    seq: number;
    label: string;
    turnId?: string;
    turnOrder?: number;
  }> = [];
  private nextMutationSeq = 0;
  private turnSeqCounter = 0;
  private turnOrderMap = new Map<string, number>();
  private turnCheckpointMap = new Map<number, string>();
  private callTurnMap = new Map<string, string>();
  private writeQueue: Promise<unknown> = Promise.resolve();

  private runSerializedWrite<T>(fn: () => Promise<T>): Promise<T> {
    const next = this.writeQueue.then(fn, fn);
    this.writeQueue = next.then(
      () => undefined,
      () => undefined,
    );
    return next;
  }

  beginTurn(turnId: string): number {
    const startSeq = ++this.nextMutationSeq;
    const order = ++this.turnSeqCounter;
    this.turnOrderMap.set(turnId, order);
    this.turnCheckpointMap.set(startSeq, turnId);
    return startSeq;
  }

  bindCallToTurn(callId: string, turnId: string): void {
    if (!callId || !turnId) return;
    this.callTurnMap.set(callId, turnId);
    if (this.callTurnMap.size > 200) {
      const oldest = this.callTurnMap.keys().next().value;
      if (oldest !== undefined) this.callTurnMap.delete(oldest);
    }
  }

  private resolveCallTurnId(callId: string, execContext?: ToolExecutionContext): string | undefined {
    const mapped = this.callTurnMap.get(callId);
    if (mapped) this.callTurnMap.delete(callId);
    return execContext?.turnId ?? mapped;
  }

  private pushUndo(
    entry:
      | Omit<Extract<ExcelUndoSnapshot, { kind?: 'range' }>, 'seq' | 'docId' | 'turnId' | 'turnOrder'>
      | Omit<Extract<ExcelUndoSnapshot, { kind: 'visibility' }>, 'seq' | 'docId' | 'turnId' | 'turnOrder'>
      | Omit<Extract<ExcelUndoSnapshot, { kind: 'crop-com' }>, 'seq' | 'docId' | 'turnId' | 'turnOrder'>
      | Omit<Extract<ExcelUndoSnapshot, { kind: 'non-restorable' }>, 'seq' | 'docId' | 'turnId' | 'turnOrder'>,
    turnId?: string,
  ): number {
    const seq = ++this.nextMutationSeq;
    const turnOrder = turnId ? this.turnOrderMap.get(turnId) : undefined;
    this.undoStack.push({
      ...entry,
      seq,
      docId: getOfficeDocumentFileName(),
      ...(turnId ? { turnId } : {}),
      ...(turnOrder !== undefined ? { turnOrder } : {}),
    } as ExcelUndoSnapshot);
    if (this.undoStack.length > 20) {
      const evicted = this.undoStack.shift();
      if (evicted) {
        this.evictedMutations.push({
          seq: evicted.seq,
          label: evicted.label,
          turnId: evicted.turnId,
          turnOrder: evicted.turnOrder,
        });
        if (this.evictedMutations.length > 200) {
          this.evictedMutations.shift();
        }
      }
    }
    return seq;
  }

  async detectCapabilities(): Promise<string[]> {
    const caps: string[] = ['ExcelApi 1.7'];
    for (const v of ['1.8', '1.9', '1.12', '1.14', '1.16', '1.18']) {
      try {
        if (Office?.context?.requirements?.isSetSupported('ExcelApi', v)) {
          caps.push(`ExcelApi ${v}`);
        }
      } catch {
        // ignore
      }
    }
    return caps;
  }

  getUndoState(): UndoCapability {
    const top = this.undoStack[this.undoStack.length - 1];
    if (!top) return { canUndo: false };
    if (top.kind === 'non-restorable') {
      return {
        canUndo: false,
        blockedReason: top.reason,
        label: `不可自动撤销：${top.label}`,
      };
    }
    return { canUndo: true, label: `回退 ${top.label}` };
  }

  getUndoDepth(): number {
    return this.undoStack.length;
  }

  getMutationSequence(): number {
    return this.nextMutationSeq;
  }

  private matchesTurnRollback(
    item: { seq: number; turnId?: string; turnOrder?: number },
    sinceSequence: number,
    ownerTurnId?: string,
    ownerOrder?: number,
  ): boolean {
    if (item.seq <= sinceSequence) return false;
    if (ownerTurnId && ownerOrder !== undefined && item.turnOrder !== undefined) {
      return item.turnOrder >= ownerOrder;
    }
    if (ownerTurnId && item.turnId) {
      return item.turnId === ownerTurnId;
    }
    return true;
  }

  getTurnUndoSummary(
    sinceSequence: number,
    turnId?: string,
  ): {
    count: number;
    restorableCount: number;
    nonRestorableLabels: string[];
  } {
    const ownerTurnId = turnId || this.turnCheckpointMap.get(sinceSequence);
    const ownerOrder = ownerTurnId ? this.turnOrderMap.get(ownerTurnId) : undefined;
    const matching = this.undoStack.filter((item) =>
      this.matchesTurnRollback(item, sinceSequence, ownerTurnId, ownerOrder),
    );
    const evicted = this.evictedMutations.filter((item) =>
      this.matchesTurnRollback(item, sinceSequence, ownerTurnId, ownerOrder),
    );
    const nonRestorableInStack = matching
      .filter((item) => item.kind === 'non-restorable')
      .map((item) => item.label);
    const evictedLabels = evicted.map((item) => `${item.label}（快照超出上限已淘汰）`);
    return {
      count: matching.length + evicted.length,
      restorableCount: matching.length - nonRestorableInStack.length,
      nonRestorableLabels: [...nonRestorableInStack, ...evictedLabels],
    };
  }

  async undoSinceSequence(
    sinceSequence: number,
    turnId?: string,
  ): Promise<{
    ok: boolean;
    undoneCount: number;
    message: string;
    restoredItems?: string[];
    unrestoredItems?: string[];
  }> {
    const ownerTurnId = turnId || this.turnCheckpointMap.get(sinceSequence);
    const ownerOrder = ownerTurnId ? this.turnOrderMap.get(ownerTurnId) : undefined;

    const targetSeqs = this.undoStack
      .filter((item) => this.matchesTurnRollback(item, sinceSequence, ownerTurnId, ownerOrder))
      .map((item) => item.seq);

    const evictedInTurn = this.evictedMutations.filter((item) =>
      this.matchesTurnRollback(item, sinceSequence, ownerTurnId, ownerOrder),
    );

    let undoneCount = 0;
    const restoredItems: string[] = [];
    const unrestoredItems: string[] = [];

    for (let i = targetSeqs.length - 1; i >= 0; i -= 1) {
      const targetSeq = targetSeqs[i]!;
      const idx = this.undoStack.findIndex((item) => item.seq === targetSeq);
      if (idx < 0) continue;
      const snap = this.undoStack[idx]!;
      if (snap.kind === 'non-restorable') {
        this.undoStack.splice(idx, 1);
        unrestoredItems.push(`${snap.label}（${snap.reason}）`);
        continue;
      }
      const res = await this.undoEntryAtIndex(idx);
      if (!res.ok) {
        unrestoredItems.push(`${snap.label}（${res.message}）`);
        return {
          ok: false,
          undoneCount,
          restoredItems,
          unrestoredItems,
          message: `已回退 ${undoneCount} 步，后续回退失败（原快照已保留，可重试）：${res.message}`,
        };
      }
      restoredItems.push(snap.label);
      undoneCount += 1;
    }

    if (evictedInTurn.length > 0) {
      for (const ev of evictedInTurn) {
        unrestoredItems.push(`${ev.label}（快照超出 20 步上限已淘汰，未能完全恢复至本轮初始值）`);
      }
    }

    if (unrestoredItems.length > 0) {
      const restoredPart =
        restoredItems.length > 0 ? `已回退 ${restoredItems.length} 步` : '已回退 0 步';
      return {
        ok: false,
        undoneCount,
        restoredItems,
        unrestoredItems,
        message: `回滚未完整恢复：${restoredPart}；以下 ${unrestoredItems.length} 项未能自动恢复：${unrestoredItems.slice(0, 5).join('；')}`,
      };
    }

    return {
      ok: true,
      undoneCount,
      restoredItems,
      unrestoredItems: [],
      message: undoneCount > 0 ? `已回滚本轮 ${undoneCount} 步修改` : '无可回滚记录',
    };
  }

  async undoToDepth(
    targetDepth: number,
  ): Promise<{
    ok: boolean;
    undoneCount: number;
    message: string;
    restoredItems?: string[];
    unrestoredItems?: string[];
  }> {
    const safeTarget = Math.max(0, Math.floor(targetDepth));
    let undoneCount = 0;
    const restoredItems: string[] = [];
    const unrestoredItems: string[] = [];
    while (this.undoStack.length > safeTarget) {
      const top = this.undoStack[this.undoStack.length - 1]!;
      if (top.kind === 'non-restorable') {
        this.undoStack.pop();
        unrestoredItems.push(`${top.label}（${top.reason}）`);
        continue;
      }
      const res = await this.undoEntryAtIndex(this.undoStack.length - 1);
      if (!res.ok) {
        unrestoredItems.push(`${top.label}（${res.message}）`);
        return {
          ok: false,
          undoneCount,
          restoredItems,
          unrestoredItems,
          message: `已回退 ${undoneCount} 步，后续回退失败（原快照已保留，可重试）：${res.message}`,
        };
      }
      restoredItems.push(top.label);
      undoneCount += 1;
    }
    if (unrestoredItems.length > 0) {
      return {
        ok: false,
        undoneCount,
        restoredItems,
        unrestoredItems,
        message: `回滚未完整恢复：已回退 ${undoneCount} 步；不可自动恢复：${unrestoredItems.join('；')}`,
      };
    }
    return {
      ok: true,
      undoneCount,
      restoredItems,
      unrestoredItems: [],
      message: undoneCount > 0 ? `已回滚本轮 ${undoneCount} 步修改` : '无可回滚记录',
    };
  }

  async undoLastMutation(): Promise<{ ok: boolean; message: string }> {
    if (this.undoStack.length === 0) {
      return { ok: false, message: '暂无可回退的 AI 写入记录' };
    }
    return this.undoEntryAtIndex(this.undoStack.length - 1);
  }

  private async undoEntryAtIndex(idx: number): Promise<{ ok: boolean; message: string }> {
    // Peek first; only remove after restore and sync succeed so transient host-busy errors can be retried!
    const snap = this.undoStack[idx];
    if (!snap) {
      return { ok: false, message: '暂无可回退的 AI 写入记录' };
    }
    if (snap.kind === 'non-restorable') {
      return {
        ok: false,
        message: `无法自动撤销「${snap.label}」：${snap.reason}`,
      };
    }
    if (snap.kind === 'crop-com') {
      const res = await cropOfficeImageComApi({
        host: 'excel',
        sheetName: snap.sheetName,
        shapeId: snap.shapeId,
        shapeName: snap.shapeName,
        fileName: snap.fileName,
        restoreCrop: snap.previousCrop,
      });
      if (!res.ok) {
        return { ok: false, message: `回退裁剪失败：${res.error || 'COM 恢复失败'}` };
      }
      this.undoStack.splice(idx, 1);
      return { ok: true, message: `已回退 ${snap.label}` };
    }
    if (snap.kind === 'visibility') {
      if (snap.mixedUnknown || snap.previousSegments.length === 0) {
        return {
          ok: false,
          message: `无法自动撤销「${snap.label}」：原始区域包含混合隐藏状态且未能读取逐行原始值，请使用 Excel 原生 Ctrl+Z`,
        };
      }
      try {
        await Excel.run(async (context) => {
          const ws = await resolveWorksheetForUndo(context, snap.sheetId, snap.sheetName);
          for (const seg of snap.previousSegments) {
            const segRange = ws.getRange(seg.address);
            if (snap.target === 'row') {
              segRange.rowHidden = seg.hidden;
            } else {
              segRange.columnHidden = seg.hidden;
            }
          }
          await context.sync();
        });
        this.undoStack.splice(idx, 1);
        return { ok: true, message: `已回退 ${snap.label}` };
      } catch (err) {
        return {
          ok: false,
          message: `回退失败：${err instanceof Error ? err.message : String(err)}`,
        };
      }
    }
    try {
      const outcome = await Excel.run(async (context) => {
        const ws = await resolveWorksheetForUndo(context, snap.sheetId, snap.sheetName);
        ws.load('name');
        const safeLocalAddr =
          typeof snap.rowIndex === 'number' &&
          typeof snap.columnIndex === 'number' &&
          typeof snap.rowCount === 'number' &&
          typeof snap.columnCount === 'number'
            ? buildLocalRangeAddress(
                snap.rowIndex,
                snap.columnIndex,
                snap.rowCount,
                snap.columnCount,
              )
            : parseSheetAndRange(snap.address).rangeAddress;
        const range = ws.getRange(safeLocalAddr);

        const shouldCheckFormat = Boolean(snap.didModifyNumberFormat);
        const shouldCheckFormulas =
          Array.isArray(snap.writtenFormulas) && snap.writtenFormulas.length > 0;

        if (shouldCheckFormulas || shouldCheckFormat) {
          range.load(shouldCheckFormat ? 'formulas,numberFormat' : 'formulas');
          await context.sync();
          if (shouldCheckFormulas && snap.writtenFormulas) {
            const cmp = matricesEqualForUndo(snap.writtenFormulas, range.formulas);
            if (!cmp.equal) {
              return {
                ok: false as const,
                conflict: true,
                message: `检测到撤销冲突：${ws.name}!${safeLocalAddr} 当前内容与 AI 写入结果不一致（${cmp.mismatchDetail || '可能已被手工修改或工作表已变更'}），已保留当前数据未覆盖。`,
              };
            }
          }
          if (
            shouldCheckFormat &&
            Array.isArray(snap.writtenNumberFormat) &&
            Array.isArray(range.numberFormat)
          ) {
            for (let r = 0; r < snap.writtenNumberFormat.length; r += 1) {
              const expRow = snap.writtenNumberFormat[r] || [];
              const actRow = range.numberFormat[r] || [];
              const maskRow = snap.modifiedNumberFormatMask?.[r];
              for (let c = 0; c < expRow.length; c += 1) {
                if (maskRow && !maskRow[c]) continue;
                const expFmt = String(expRow[c] ?? 'General');
                const actFmt = String(actRow[c] ?? 'General');
                if (expFmt !== actFmt) {
                  return {
                    ok: false as const,
                    conflict: true,
                    message: `检测到撤销冲突：${ws.name}!${safeLocalAddr} 第 ${r + 1} 行第 ${c + 1} 列数字格式已被手工修改（AI 写后为「${expFmt}」，当前为「${actFmt}」），已保留当前格式与撤销栈顶未覆盖。`,
                  };
                }
              }
            }
          }
        }

        // Check if AI-modified column widths were subsequently manually adjusted
        if (
          snap.didModifyColumnWidths &&
          Array.isArray(snap.writtenColumnWidths) &&
          snap.writtenColumnWidths.length > 0
        ) {
          try {
            const probes: Array<{ colIndex: number; expected: number; range: Excel.Range }> = [];
            for (const item of snap.writtenColumnWidths) {
              const letter = colIndexToLetter(item.colIndex);
              const cr = ws.getRange(`${letter}:${letter}`);
              if (cr?.format && typeof cr.load === 'function') {
                cr.load('format/columnWidth');
                probes.push({ colIndex: item.colIndex, expected: item.width, range: cr });
              }
            }
            if (probes.length > 0) {
              await context.sync();
              for (const p of probes) {
                const curW = p.range.format?.columnWidth;
                if (
                  typeof curW === 'number' &&
                  Number.isFinite(curW) &&
                  Math.abs(curW - p.expected) > 1.0
                ) {
                  return {
                    ok: false as const,
                    conflict: true,
                    message: `检测到撤销冲突：${ws.name} 第 ${colIndexToLetter(p.colIndex)} 列列宽已被手工调整（AI 写后为 ${p.expected.toFixed(1)}，当前为 ${curW.toFixed(1)}），已保留当前数据与撤销栈顶未覆盖。`,
                  };
                }
              }
            }
          } catch {
            // ignore on hosts/mocks lacking columnWidth readback
          }
        }

        // Restore numberFormat ONLY when AI actually mutated numberFormat (never clobber user's format changes!)
        if (
          snap.didModifyNumberFormat &&
          Array.isArray(snap.previousNumberFormat) &&
          snap.previousNumberFormat.length > 0
        ) {
          if (snap.modifiedNumberFormatMask && Array.isArray(range.numberFormat)) {
            const mergedFormat = snap.previousNumberFormat.map((prevRow, r) =>
              prevRow.map((prevCell, c) =>
                snap.modifiedNumberFormatMask?.[r]?.[c]
                  ? prevCell
                  : String(range.numberFormat[r]?.[c] ?? prevCell),
              ),
            );
            range.numberFormat = mergedFormat;
          } else {
            range.numberFormat = snap.previousNumberFormat;
          }
        }
        range.formulas = snap.previousFormulas;
        if (
          snap.didModifyColumnWidths &&
          Array.isArray(snap.previousColumnWidths) &&
          snap.previousColumnWidths.length > 0
        ) {
          for (const cw of snap.previousColumnWidths) {
            try {
              const colLetter = colIndexToLetter(cw.colIndex);
              const colRange = ws.getRange(`${colLetter}:${colLetter}`);
              if (colRange?.format) {
                colRange.format.columnWidth = cw.width;
              }
            } catch {
              // ignore if host mock/version does not support columnWidth restore
            }
          }
        }
        await context.sync();
        return { ok: true as const, resolvedName: ws.name || snap.sheetName, localAddr: safeLocalAddr };
      });
      if (!outcome.ok) {
        return { ok: false, message: outcome.message };
      }
      this.undoStack.splice(idx, 1);
      return { ok: true, message: `已回退 ${outcome.resolvedName}!${outcome.localAddr} 到修改前状态` };
    } catch (err) {
      return {
        ok: false,
        message: `回退失败：${err instanceof Error ? err.message : String(err)}`,
      };
    }
  }

  async getLiveSelection(options?: { reason?: SelectionSyncReason }): Promise<SelectionQuote | null> {
    const fileName = getOfficeDocumentFileName();

    // On mouse gesture probes (double-click / right-click / drag), check Excel COM first so
    // pictures, charts, icons, SmartArt, groups, and non-text shapes floating over populated cells
    // are accurately recognized instead of the hidden cell range underneath.
    if (options?.reason === 'probe') {
      const visual = await inspectOfficeVisualSelectionApi({ host: 'excel', fileName });
      if (visual) {
        const sheetName = visual.sheetName || '';
        const wbLabel = visual.fileName || fileName;
        const labelParts: string[] = [];
        if (sheetName) labelParts.push(sheetName);
        if (visual.count > 1) {
          labelParts.push(`${visual.count} 个${visual.typeLabel}`);
        } else {
          labelParts.push(visual.typeLabel);
          if (visual.shapeName?.trim()) labelParts.push(visual.shapeName.trim());
        }
        if (wbLabel) labelParts.push(wbLabel);

        const wPt = Math.round(visual.widthPt || 0);
        const hPt = Math.round(visual.heightPt || 0);
        const sizePart = wPt > 0 && hPt > 0 ? `（${wPt}×${hPt} pt）` : '';
        const locPart = sheetName ? `${sheetName}` : '当前工作表';
        const namePart = visual.shapeName?.trim() ? ` · ${visual.shapeName.trim()}` : '';
        const lines = [
          visual.count > 1
            ? `[Excel 选中 ${visual.count} 个图形对象] ${locPart}${namePart}${sizePart}`
            : `[Excel ${visual.typeLabel}] ${locPart}${namePart}${sizePart}`,
        ];
        if (visual.altText) lines.push(`替代文本：${visual.altText}`);
        if (visual.shapeId) lines.push(`shapeId: ${visual.shapeId}`);

        const boundsPt =
          typeof visual.leftPt === 'number' &&
          typeof visual.topPt === 'number' &&
          visual.widthPt > 0 &&
          visual.heightPt > 0
            ? {
                left: visual.leftPt,
                top: visual.topPt,
                width: visual.widthPt,
                height: visual.heightPt,
              }
            : undefined;

        return {
          source: encodeExcelVisualSource(sheetName, visual.shapeId || visual.shapeName || 'chart'),
          label: labelParts.join(' · '),
          text: lines.join('\n'),
          kind: 'visual',
          boundsPt,
        };
      }
    }

    let chartQuote: SelectionQuote | null = null;
    try {
      chartQuote = await Excel.run(async (context) => {
        const activeChart = context.workbook.getActiveChartOrNullObject();
        activeChart.load('isNullObject,name,left,top,width,height');
        await context.sync();
        if (!activeChart.isNullObject && activeChart.name) {
          const activeWs = context.workbook.worksheets.getActiveWorksheet();
          activeWs.load('name');
          await context.sync();
          const sheetName = activeWs.name || '';
          const labelParts = [sheetName, '图表', activeChart.name];
          if (fileName) labelParts.push(fileName);
          const wPt = Math.round(activeChart.width || 0);
          const hPt = Math.round(activeChart.height || 0);
          return {
            source: encodeExcelVisualSource(sheetName, activeChart.name),
            label: labelParts.filter(Boolean).join(' · '),
            text: `[Excel 图表] ${sheetName} · ${activeChart.name}${wPt > 0 && hPt > 0 ? `（${wPt}×${hPt} pt）` : ''}`,
            kind: 'visual' as const,
            boundsPt:
              activeChart.width > 0 && activeChart.height > 0
                ? {
                    left: Number(activeChart.left || 0),
                    top: Number(activeChart.top || 0),
                    width: Number(activeChart.width),
                    height: Number(activeChart.height),
                  }
                : undefined,
          };
        }
        return null;
      });
    } catch {
      chartQuote = null;
    }
    if (chartQuote) return chartQuote;

    return Excel.run(async (context) => {
      let selection: Excel.Range;
      try {
        selection = context.workbook.getSelectedRange();
        selection.load('address,rowCount,columnCount');
        await context.sync();
      } catch {
        // Non-range selections (pictures, shapes, charts, multi-area ranges) throw InvalidSelection
        return null;
      }

      const selAddr = selection.address;
      const rowCount = selection.rowCount;
      const colCount = selection.columnCount;
      if (rowCount <= 0 || colCount <= 0) return null;

      const cellTotal = rowCount * colCount;
      const previewRowCount = Math.min(rowCount, 15);
      const previewColCount = Math.min(colCount, 10);
      const previewRange =
        rowCount > 15 || colCount > 10
          ? selection.getCell(0, 0).getResizedRange(previewRowCount - 1, previewColCount - 1)
          : selection;
      previewRange.load('values');
      await context.sync();

      const previewRows = previewRange.values;

      const hasContent =
        cellTotal > 1
          ? previewRows.some((r) => r.some((cell) => String(cell ?? '').trim() !== ''))
          : String(previewRows[0]?.[0] ?? '').trim() !== '';

      if (!hasContent) return null;

      const body =
        cellTotal === 1
          ? String(previewRows[0]?.[0] ?? '').trim()
          : formatMatrixAsMarkdown(previewRows, 15, 10);

      const truncatedNote =
        rowCount > 15 || colCount > 10
          ? `\n\n（仅预览前 ${Math.min(rowCount, 15)}×${Math.min(colCount, 10)}，共 ${rowCount}×${colCount}）`
          : '';

      const sizeNote = cellTotal > 1 ? ` (${rowCount}×${colCount})` : '';
      const labelParts = [`${selAddr}${sizeNote}`];
      if (fileName) {
        labelParts.push(fileName);
      }

      return {
        source: selAddr,
        label: labelParts.join(' · '),
        text: `${body}${truncatedNote}`,
        kind: 'text' as const,
      };
    });
  }

  async captureSelectionImages(quote: SelectionQuote): Promise<AttachmentItem[]> {
    if (quote.kind !== 'visual') return [];

    const parsed = decodeExcelVisualSource(quote.source);
    const sheetName = parsed?.sheetName || undefined;
    const shapeId = parsed?.shapeId || undefined;
    const labelParts = (quote.label || '').split('·').map((s) => s.trim()).filter(Boolean);
    const shapeName = labelParts.length >= 3 ? labelParts[2] : shapeId;

    // Tier 1: Office.js Chart.getImage() (ExcelApi 1.2+) or Shape.getAsImage('PNG') (ExcelApi 1.9+)
    try {
      const exported = await Excel.run(async (context) => {
        const ws = getWorksheet(context, sheetName);
        ws.load('name');
        const activeChart = context.workbook.getActiveChartOrNullObject();
        activeChart.load('isNullObject,name');
        await context.sync();

        if (!activeChart.isNullObject && (!shapeName || activeChart.name === shapeName)) {
          const chartImg = activeChart.getImage(1024, undefined, Excel.ImageFittingMode.fit);
          await context.sync();
          const b64 = stripDataUrlPrefix(chartImg.value || '');
          if (b64) {
            return { b64, name: activeChart.name || 'chart', sheet: ws.name };
          }
        }

        if (supportsExcelApi('1.9')) {
          let shape: Excel.Shape | null = null;
          if (shapeName) {
            const byName = ws.shapes.getItemOrNullObject(shapeName);
            byName.load('isNullObject,id,name');
            await context.sync();
            if (!byName.isNullObject) shape = byName;
          }
          if (!shape && shapeId) {
            const allShapes = ws.shapes;
            allShapes.load('items/id,items/name');
            await context.sync();
            shape =
              allShapes.items.find(
                (s) => String(s.id) === shapeId || String(s.name) === shapeId,
              ) || null;
          }
          if (shape) {
            const shImg = shape.getAsImage(Excel.PictureFormat.png);
            await context.sync();
            const b64 = stripDataUrlPrefix(shImg.value || '');
            if (b64) {
              return { b64, name: shape.name || 'shape', sheet: ws.name };
            }
          }
        }
        return null;
      });
      if (exported?.b64) {
        const att = await normalizeExtractedImageToAttachment(
          { mimeType: 'image/png', dataBase64: exported.b64, fileName: `${exported.name}.png` },
          `excel-${sanitizeImageFileName(exported.sheet)}-${sanitizeImageFileName(exported.name)}`,
          'att_excel',
        );
        if (att) return [att];
      }
    } catch {
      // Fall through to Tier 2 OOXML xl/media extraction
    }

    // Tier 2: OOXML xl/media extraction (handles Excel < 1.9 pictures with srcRect crop)
    try {
      const base64File = await readCurrentOfficeFileBase64();
      if (base64File) {
        const extracted = await extractOfficeVisualImageApi({
          host: 'excel',
          base64File,
          sheetName,
          shapeId,
          shapeName,
        });
        if (extracted?.dataBase64) {
          const att = await normalizeExtractedImageToAttachment(
            extracted,
            `excel-${sanitizeImageFileName(shapeName || extracted.fileName.replace(/\.[^.]+$/, ''))}`,
            'att_excel',
          );
          if (att) return [att];
        }
      }
    } catch {
      // ignore
    }

    console.warn('[excel-bubble] 未能导出选区图形', quote.source);
    return [];
  }

  subscribeSelectionChanged(onChange: () => void): () => void {
    return subscribeOfficeSelectionChanged(onChange);
  }

  async getContextSnapshot(): Promise<HostContextSnapshot> {
    const base = await Excel.run(async (context) => {
      const sheets = context.workbook.worksheets;
      const activeSheet = sheets.getActiveWorksheet();
      sheets.load('items/name');
      activeSheet.load('name');
      await context.sync();
      return {
        sheetNames: sheets.items.map((s) => s.name),
        activeSheetName: activeSheet.name,
      };
    });

    const promptLines = [
      `- 工作簿包含 ${base.sheetNames.length} 个工作表：${base.sheetNames.join('、')}`,
      `- 当前激活工作表：${base.activeSheetName}`,
    ];

    try {
      const selInfo = await Excel.run(async (context) => {
        const selection = context.workbook.getSelectedRange();
        selection.load('address,rowCount,columnCount');
        await context.sync();
        const previewRowsCount = Math.min(selection.rowCount, 15);
        const previewColsCount = Math.min(selection.columnCount, 10);
        if (previewRowsCount <= 0 || previewColsCount <= 0) {
          return {
            address: selection.address,
            rowCount: selection.rowCount,
            colCount: selection.columnCount,
            previewRows: [] as unknown[][],
          };
        }
        const previewRange =
          selection.rowCount > 15 || selection.columnCount > 10
            ? selection.getCell(0, 0).getResizedRange(previewRowsCount - 1, previewColsCount - 1)
            : selection;
        previewRange.load('values');
        await context.sync();
        return {
          address: selection.address,
          rowCount: selection.rowCount,
          colCount: selection.columnCount,
          previewRows: previewRange.values,
        };
      });

      const cellTotal = selInfo.rowCount * selInfo.colCount;
      const selectionMd =
        selInfo.previewRows.length > 0 &&
        (cellTotal > 1 || String(selInfo.previewRows[0]?.[0] ?? '').trim() !== '')
          ? formatMatrixAsMarkdown(selInfo.previewRows, 15, 10)
          : '';

      promptLines.push(
        `- 当前选中区域：${selInfo.address}（${selInfo.rowCount} 行 × ${selInfo.colCount} 列）`,
      );
      if (selectionMd) {
        promptLines.push(`- 当前选区内容预览：\n${selectionMd}`);
      }

      return {
        badge: `${base.activeSheetName} · 选区 ${parseSheetAndRange(selInfo.address).rangeAddress} (${selInfo.rowCount}×${selInfo.colCount})`,
        promptContext: promptLines.join('\n'),
        selectionText: selectionMd ? `来源: ${selInfo.address}\n\n${selectionMd}` : undefined,
      };
    } catch {
      // Non-range selections (pictures, shapes, charts, multi-area ranges) throw InvalidSelection
      const fileName = getOfficeDocumentFileName();
      const visual = await inspectOfficeVisualSelectionApi({ host: 'excel', fileName }).catch(
        () => null,
      );
      if (visual) {
        const desc = `${visual.typeLabel}${visual.shapeName ? `「${visual.shapeName}」` : ''}`;
        promptLines.push(`- 当前选中对象：${desc}（非单元格选区，可用 excel_crop_image 等视觉工具处理）`);
        return {
          badge: `${base.activeSheetName} · ${desc}`,
          promptContext: promptLines.join('\n'),
        };
      }
      promptLines.push('- 当前选中对象：非单一连续单元格区域（可能为图片/图形/图表或多区域选区）');
      return {
        badge: `${base.activeSheetName} · 非单元格选区`,
        promptContext: promptLines.join('\n'),
      };
    }
  }

  getSystemPromptAddon(): string {
    return [
      '你是 Excel 财务建模、数据分析与公式审计专家（对标 Claude for Excel 体验）：',
      '1. **先读结构再行动**：复杂多 Sheet 工作簿先调 `excel_get_workbook_overview`，再按需用 `excel_read_range` 读取必要区域，绝不凭空编造数据。',
      '2. **公式优先（严禁硬编码计算结果）**：合计、均值、同比/环比、占比、查找匹配一律写入标准英文 Excel 公式（如 `=SUM(...)`、`=SUMIFS(...)`、`=XLOOKUP(...)`、`=IFERROR(...)`），保留动态联动。',
      '3. **报错自修复闭环**：每次调用 `excel_write_range` 或删除行列（`excel_modify_rows_cols`）后检查返回的 `formulaErrors`，只要出现 `#REF!` / `#DIV/0!` / `#NAME?` / `#VALUE!` / `#N/A` 必须立即查明并修复，直到零错误再向用户汇报。',
      '4. **精准定位与结构操作**：大表定位关键字/公式优先用 `excel_find_cells`；插删或隐藏行列用 `excel_modify_rows_cols`；排序与筛选用 `excel_sort_filter`。',
      '5. **图片裁剪**：用户要求裁掉工作表图片空白边框、去白边/透明边或按比例裁剪现有图片时，直接调用 `excel_crop_image`（Windows 桌面版通过 Excel COM `PictureFormat.Crop` 执行原生无损裁剪，支持撤销）。',
      '6. **可点击单元格引用**：引用关键数据或问题单元格时务必使用 `[[excel:SheetName!A1:D10]]` 或 `[[excel:SheetName!B4|标签]]`。',
    ].join('\n');
  }

  getTools(): ToolDefinition[] {
    return EXCEL_TOOLS;
  }

  validateToolCall(
    call: ToolCallRequest,
  ):
    | { ok: true; normalizedCall?: ToolCallRequest; preview?: string }
    | { ok: false; error: string } {
    const a = call.args || {};

    if (call.name === 'excel_write_range') {
      const startCell = String(a.startCell ?? '').trim();
      if (!startCell) {
        return { ok: false, error: 'startCell 不能为空' };
      }
      const conflict = checkSheetNameConflict(
        typeof a.sheetName === 'string' ? a.sheetName : undefined,
        startCell,
      );
      if (conflict) return { ok: false, error: conflict };

      const parsedStart = parseSheetAndRange(startCell);
      const parsedRange = parseStrictA1Range(parsedStart.rangeAddress);
      if (!parsedRange.ok) {
        return { ok: false, error: `无效的起始单元格地址「${startCell}」：${parsedRange.error}` };
      }
      const coords = parsedRange.start;

      const rawData = a.data;
      if (!Array.isArray(rawData) || rawData.length === 0) {
        return { ok: false, error: 'data 必须为非空二维数组' };
      }
      if (!Array.isArray(rawData[0]) || rawData[0].length === 0) {
        return { ok: false, error: 'data 每行必须为非空数组' };
      }
      const expectedCols = rawData[0].length;
      for (let i = 0; i < rawData.length; i += 1) {
        const row = rawData[i];
        if (!Array.isArray(row) || row.length !== expectedCols) {
          return {
            ok: false,
            error: `data 必须为等宽矩形二维数组（第 1 行 ${expectedCols} 列，第 ${i + 1} 行 ${Array.isArray(row) ? row.length : 1} 列）；为防止补空覆盖相邻单元格已阻止写入，稀疏修改请分次指定单元格坐标。`,
          };
        }
      }
      if (parsedRange.end) {
        const declaredRows = parsedRange.end.row - coords.row + 1;
        const declaredCols = parsedRange.end.col - coords.col + 1;
        if (declaredRows !== rawData.length || declaredCols !== expectedCols) {
          return {
            ok: false,
            error: `声明区域「${startCell}」尺寸（${declaredRows}×${declaredCols}）与 data 矩阵尺寸（${rawData.length}×${expectedCols}）不符，已阻止写入`,
          };
        }
      }
      if (coords.row + rawData.length - 1 > EXCEL_MAX_ROW) {
        return { ok: false, error: `写入区域超出 Excel 最大行号限制（${EXCEL_MAX_ROW}）` };
      }
      if (coords.col + expectedCols - 1 > EXCEL_MAX_COL) {
        return { ok: false, error: `写入区域超出 Excel 最大列号限制（XFD / ${EXCEL_MAX_COL}）` };
      }
    }

    if (call.name === 'excel_modify_rows_cols') {
      const target = a.target === 'column' ? 'column' : a.target === 'row' ? 'row' : null;
      if (!target) {
        return { ok: false, error: 'target 必须是 row 或 column' };
      }
      const action = String(a.action || '');
      if (!['insert', 'delete', 'hide', 'unhide'].includes(action)) {
        return { ok: false, error: `不支持的 action: ${action}` };
      }
      const countRaw = a.count === undefined ? 1 : a.count;
      if (typeof countRaw !== 'number' || !Number.isSafeInteger(countRaw) || countRaw < 1 || countRaw > 100) {
        return {
          ok: false,
          error: `无效的行列数量 count=${String(countRaw)}（必须为 1 到 100 的整数，不能为 0 或小数）`,
        };
      }
      const rawStart = String(a.start ?? '').trim();
      if (!rawStart) {
        return { ok: false, error: '缺少必填参数 start' };
      }
      if (target === 'row') {
        if (!/^[1-9][0-9]*$/.test(rawStart)) {
          return {
            ok: false,
            error: `无效的起始行号「${rawStart}」（必须为 >= 1 的正整数，不可为小数或 0）`,
          };
        }
        const startRow = Number(rawStart);
        if (!Number.isSafeInteger(startRow) || startRow + countRaw - 1 > EXCEL_MAX_ROW) {
          return { ok: false, error: `行范围超出 Excel 最大行号限制（${EXCEL_MAX_ROW}）` };
        }
      } else {
        let startCol: number;
        if (/^[A-Za-z]{1,3}$/.test(rawStart)) {
          startCol = letterToColOneBased(rawStart);
        } else if (/^[1-9][0-9]*$/.test(rawStart)) {
          startCol = Number(rawStart);
        } else {
          return {
            ok: false,
            error: `无效的起始列标识「${rawStart}」（请传列字母如 "C" 或 >= 1 的正整数列号）`,
          };
        }
        if (!Number.isSafeInteger(startCol) || startCol < 1 || startCol + countRaw - 1 > EXCEL_MAX_COL) {
          return { ok: false, error: `列范围超出 Excel 最大列号限制（XFD / ${EXCEL_MAX_COL}）` };
        }
      }
    }

    if (
      call.name === 'excel_read_range' ||
      call.name === 'excel_format_range' ||
      call.name === 'excel_add_conditional_format' ||
      call.name === 'excel_sort_filter'
    ) {
      const conflict = checkSheetNameConflict(
        typeof a.sheetName === 'string' ? a.sheetName : undefined,
        typeof a.address === 'string' ? a.address : undefined,
      );
      if (conflict) return { ok: false, error: conflict };
    }
    if (call.name === 'excel_trace_dependencies') {
      const conflict = checkSheetNameConflict(
        typeof a.sheetName === 'string' ? a.sheetName : undefined,
        typeof a.cellAddress === 'string' ? a.cellAddress : undefined,
      );
      if (conflict) return { ok: false, error: conflict };
    }

    return { ok: true };
  }

  async captureTargetLock(call?: ToolCallRequest): Promise<HostTargetLock | null> {
    if (typeof Excel === 'undefined' || !Excel?.run) {
      return null;
    }
    const a = call?.args || {};
    const explicitFromSheetArg =
      typeof a.sheetName === 'string' && a.sheetName.trim()
        ? a.sheetName.trim()
        : typeof a.sourceSheet === 'string' && a.sourceSheet.trim()
          ? a.sourceSheet.trim()
          : undefined;
    const addrStr =
      typeof a.startCell === 'string'
        ? a.startCell
        : typeof a.address === 'string'
          ? a.address
          : typeof a.sourceAddress === 'string'
            ? a.sourceAddress
            : typeof a.tableRange === 'string'
              ? a.tableRange
              : undefined;
    const parsedAddr = addrStr ? parseSheetAndRange(addrStr) : { sheetName: undefined };
    const explicitSheet = explicitFromSheetArg || parsedAddr.sheetName;
    const destSheet =
      typeof a.destSheet === 'string' && a.destSheet.trim() ? a.destSheet.trim() : undefined;
    const docKey = getOfficeDocumentFileName() || 'workbook';

    try {
      const info = await Excel.run(async (context) => {
        if (call?.name === 'excel_manage_sheet' && a.action === 'add_sheet') {
          const active = context.workbook.worksheets.getActiveWorksheet();
          active.load('id,name');
          await context.sync();
          return {
            sheetName: explicitSheet || active.name,
            sheetId: undefined as string | undefined,
            activeName: active.name,
            explicit: Boolean(explicitSheet),
            skipSheetCheck: true,
          };
        }
        const ws = explicitSheet
          ? context.workbook.worksheets.getItem(explicitSheet)
          : context.workbook.worksheets.getActiveWorksheet();
        ws.load('id,name');
        await context.sync();
        return {
          sheetName: ws.name,
          sheetId: typeof ws.id === 'string' && ws.id ? ws.id : undefined,
          activeName: ws.name,
          explicit: Boolean(explicitSheet),
          skipSheetCheck: false,
        };
      });

      const canFreezeSheet =
        !info.explicit &&
        call?.name !== undefined &&
        [
          'excel_write_range',
          'excel_modify_rows_cols',
          'excel_format_range',
          'excel_add_conditional_format',
          'excel_sort_filter',
          'excel_create_chart',
          ...(call.name === 'excel_manage_sheet' && a.action !== 'add_sheet'
            ? ['excel_manage_sheet']
            : []),
        ].includes(call.name);

      const frozenArgs: Record<string, unknown> | undefined = canFreezeSheet
        ? { sheetName: info.sheetName }
        : !info.explicit && call?.name === 'excel_create_pivot_table'
          ? { sourceSheet: info.sheetName }
          : undefined;

      return {
        targetId: `${docKey}::${info.sheetId || info.sheetName}`,
        label: info.sheetName,
        ...(frozenArgs ? { frozenArgs } : {}),
        meta: {
          docKey,
          sheetName: info.sheetName,
          sheetId: info.sheetId,
          destSheet,
          explicit: info.explicit,
          skipSheetCheck: info.skipSheetCheck,
        },
      };
    } catch {
      return null;
    }
  }

  async verifyTargetLock(
    lock: HostTargetLock,
    call?: ToolCallRequest,
  ): Promise<{ ok: true } | { ok: false; reason: string }> {
    const meta = lock.meta || {};
    const expectedDocKey = typeof meta.docKey === 'string' ? meta.docKey : '';
    const currentDocKey = getOfficeDocumentFileName() || 'workbook';
    if (expectedDocKey && currentDocKey !== expectedDocKey) {
      return {
        ok: false,
        reason: `审批期间目标工作簿已从「${expectedDocKey}」切换为「${currentDocKey}」`,
      };
    }
    if (typeof Excel === 'undefined' || !Excel?.run) {
      return { ok: false, reason: 'Excel 宿主不可用' };
    }
    if (Boolean(meta.skipSheetCheck) || (call?.name === 'excel_manage_sheet' && call.args?.action === 'add_sheet')) {
      return { ok: true };
    }
    const isExplicit = Boolean(meta.explicit);
    const expectedSheetName = typeof meta.sheetName === 'string' ? meta.sheetName : lock.label || '';
    const expectedSheetId = typeof meta.sheetId === 'string' ? meta.sheetId : undefined;

    return Excel.run(async (context) => {
      if (!isExplicit) {
        const active = context.workbook.worksheets.getActiveWorksheet();
        active.load('id,name');
        await context.sync();
        const curId = typeof active.id === 'string' && active.id ? active.id : undefined;
        if (expectedSheetId && curId && curId !== expectedSheetId) {
          return {
            ok: false as const,
            reason: `审批期间活动工作表已从「${expectedSheetName}」切换为「${active.name}」`,
          };
        }
        if (expectedSheetName && active.name !== expectedSheetName) {
          return {
            ok: false as const,
            reason: `审批期间活动工作表已从「${expectedSheetName}」切换为「${active.name}」`,
          };
        }
        return { ok: true as const };
      }

      if (expectedSheetName) {
        const ws = context.workbook.worksheets.getItem(expectedSheetName);
        ws.load('id,name');
        await context.sync();
        const curId = typeof ws.id === 'string' && ws.id ? ws.id : undefined;
        if (expectedSheetId && curId && curId !== expectedSheetId) {
          return {
            ok: false as const,
            reason: `目标工作表「${expectedSheetName}」在审批期间已被重命名或替换为其他工作表`,
          };
        }
      }
      return { ok: true as const };
    });
  }

  async prepareActionPreview(
    call: ToolCallRequest,
    targetLock?: HostTargetLock | null,
  ): Promise<string | null> {
    const base = this.describeActionPreview(call);
    const lockedSheet = targetLock?.label;
    if (lockedSheet && !base.includes(lockedSheet)) {
      return `[${lockedSheet}] ${base}`;
    }
    return base;
  }

  describeActionPreview(call: ToolCallRequest): string {
    const a = call.args;
    switch (call.name) {
      case 'excel_get_workbook_overview':
        return '获取全工作簿 Sheet 目录与结构概览';
      case 'excel_read_range':
        return `读取区域 ${a.sheetName ? `${String(a.sheetName)}!` : ''}${String(a.address || '当前选区')}`;
      case 'excel_scan_errors':
        return a.sheetName ? `扫描「${String(a.sheetName)}」公式错误` : '扫描全工作簿公式错误';
      case 'excel_trace_dependencies':
        return `追踪单元格 ${String(a.cellAddress || '')} 公式依赖`;
      case 'excel_write_range': {
        const rows = Array.isArray(a.data) ? a.data.length : 0;
        const firstRow = Array.isArray(a.data) ? a.data[0] : undefined;
        const cols = Array.isArray(firstRow) ? firstRow.length : 0;
        return `写入 ${a.sheetName ? `${String(a.sheetName)}!` : ''}${String(a.startCell || 'A1')}（${rows}×${cols} 矩阵）`;
      }
      case 'excel_format_range':
        return `格式化区域 ${a.sheetName ? `${String(a.sheetName)}!` : ''}${String(a.address || '')}`;
      case 'excel_add_conditional_format':
        return `添加条件格式 (${String(a.kind || '')}) → ${String(a.address || '')}`;
      case 'excel_manage_sheet':
        return `工作表操作 (${String(a.action || '')}) ${String(a.sheetName || a.newName || '')}`;
      case 'excel_create_chart':
        return `创建原生图表 (${String(a.chartType || '')})：${String(a.title || a.sourceAddress || '')}`;
      case 'excel_create_pivot_table':
        return `创建数据透视表「${String(a.name || '')}」`;
      case 'excel_crop_image':
        return a.mode === 'manual' ? '按比例无损裁剪 Excel 图片' : '自动裁掉 Excel 图片空白边框';
      case 'excel_find_cells':
        return `搜索单元格「${String(a.query || '')}」${a.sheetName ? `（${String(a.sheetName)}）` : '（全工作簿）'}`;
      case 'excel_modify_rows_cols': {
        const targetLabel = a.target === 'column' ? '列' : '行';
        const actionLabel =
          a.action === 'delete'
            ? '删除'
            : a.action === 'hide'
              ? '隐藏'
              : a.action === 'unhide'
                ? '取消隐藏'
                : '插入';
        return `${actionLabel}${targetLabel} ${String(a.start || '')}（共 ${Number(a.count ?? 1)} ${targetLabel}）`;
      }
      case 'excel_sort_filter':
        return a.mode === 'clear_filter'
          ? '清除自动筛选'
          : a.mode === 'filter'
            ? `筛选区域 ${String(a.address || 'UsedRange')}`
            : `排序区域 ${String(a.address || 'UsedRange')}`;
      default:
        return call.name;
    }
  }

  async executeTool(
    call: ToolCallRequest,
    execContext?: ToolExecutionContext,
  ): Promise<ToolCallResult> {
    const turnId = this.resolveCallTurnId(call.id, execContext);
    try {
      switch (call.name) {
        case 'excel_get_workbook_overview':
          return await this.execWorkbookOverview(call);
        case 'excel_read_range':
          return await this.execReadRange(call);
        case 'excel_scan_errors':
          return await this.execScanErrors(call);
        case 'excel_trace_dependencies':
          return await this.execTraceDependencies(call);
        case 'excel_write_range':
          return await this.runSerializedWrite(() => this.execWriteRange(call, turnId));
        case 'excel_format_range':
          return await this.runSerializedWrite(() => this.execFormatRange(call, turnId));
        case 'excel_add_conditional_format':
          return await this.runSerializedWrite(() => this.execConditionalFormat(call, turnId));
        case 'excel_manage_sheet':
          return await this.runSerializedWrite(() => this.execManageSheet(call, turnId));
        case 'excel_create_chart':
          return await this.runSerializedWrite(() => this.execCreateChart(call, turnId));
        case 'excel_create_pivot_table':
          return await this.runSerializedWrite(() => this.execCreatePivotTable(call, turnId));
        case 'excel_crop_image':
          return await this.runSerializedWrite(() => this.execCropImage(call, turnId));
        case 'excel_find_cells':
          return await this.execFindCells(call);
        case 'excel_modify_rows_cols':
          return await this.runSerializedWrite(() => this.execModifyRowsCols(call, turnId));
        case 'excel_sort_filter':
          return await this.runSerializedWrite(() => this.execSortFilter(call, turnId));
        default:
          return {
            callId: call.id,
            name: call.name,
            ok: false,
            error: `未知 Excel 工具: ${call.name}`,
          };
      }
    } catch (err) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: err instanceof Error ? err.message : String(err),
      };
    }
  }

  async navigateToCitation(target: CitationTarget): Promise<void> {
    if (target.host !== 'excel') return;
    const { sheetName, rangeAddress } = parseSheetAndRange(target.address);
    await Excel.run(async (context) => {
      const ws = getWorksheet(context, sheetName);
      ws.activate();
      const range = ws.getRange(rangeAddress);
      range.select();
      await context.sync();
    });
  }

  private async execWorkbookOverview(call: ToolCallRequest): Promise<ToolCallResult> {
    const data = await Excel.run(async (context) => {
      const sheets = context.workbook.worksheets;
      const active = sheets.getActiveWorksheet();
      const names = context.workbook.names;
      sheets.load('items/name,items/visibility');
      active.load('name');
      names.load('items/name,items/formula');
      await context.sync();

      const sheetMeta = sheets.items.map((ws) => {
        const used = ws.getUsedRangeOrNullObject(true);
        used.load('isNullObject,address,rowCount,columnCount');
        const tables = ws.tables;
        const charts = ws.charts;
        const pivots = ws.pivotTables;
        tables.load('items/name');
        charts.load('items/name');
        pivots.load('items/name');
        return { ws, used, tables, charts, pivots };
      });
      await context.sync();

      // Load header row (first row of usedRange, max 25 cols) for each non-empty sheet
      const headerRanges = sheetMeta.map((m) => {
        if (m.used.isNullObject || m.used.rowCount === 0 || m.used.columnCount === 0) {
          return null;
        }
        const headerCols = Math.min(25, m.used.columnCount);
        const topRow = m.used.getCell(0, 0).getResizedRange(0, headerCols - 1);
        topRow.load('values');
        return topRow;
      });
      await context.sync();

      return {
        activeSheet: active.name,
        namedItems: names.items.slice(0, 30).map((n) => ({ name: n.name, formula: n.formula })),
        sheets: sheetMeta.map((m, idx) => ({
          name: m.ws.name,
          visibility: m.ws.visibility,
          usedRange: m.used.isNullObject ? null : m.used.address,
          rowCount: m.used.isNullObject ? 0 : m.used.rowCount,
          columnCount: m.used.isNullObject ? 0 : m.used.columnCount,
          headerPreview: headerRanges[idx]?.values?.[0] || [],
          tables: m.tables.items.map((t) => t.name),
          charts: m.charts.items.map((c) => c.name),
          pivotTables: m.pivots.items.map((p) => p.name),
        })),
      };
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `共 ${data.sheets.length} 个工作表（激活: ${data.activeSheet}）`,
      output: data,
    };
  }

  private async execReadRange(call: ToolCallRequest): Promise<ToolCallResult> {
    const sheetName = call.args.sheetName ? String(call.args.sheetName).trim() : undefined;
    const address = call.args.address ? String(call.args.address).trim() : undefined;
    const conflict = checkSheetNameConflict(sheetName, address);
    if (conflict) {
      return { callId: call.id, name: call.name, ok: false, error: conflict };
    }
    const maxRows = Math.min(200, Math.max(1, Math.floor(Number(call.args.maxRows ?? 80))));
    const maxCols = Math.min(100, Math.max(1, Math.floor(Number(call.args.maxCols ?? 30))));
    const rowOffset = Math.max(0, Math.floor(Number(call.args.rowOffset ?? 0)));
    const colOffset = Math.max(0, Math.floor(Number(call.args.colOffset ?? 0)));
    const includeNumberFormat = call.args.includeNumberFormat !== false;
    const includeFormulas = call.args.includeFormulas === true;

    const data = await Excel.run(async (context) => {
      const ws = getWorksheet(context, sheetName);
      let resolvedWs: Excel.Worksheet = ws;

      let target: Excel.Range;
      if (address) {
        const parsed = parseSheetAndRange(address);
        resolvedWs = parsed.sheetName
          ? context.workbook.worksheets.getItem(parsed.sheetName)
          : ws;
        resolvedWs.load('id,name');
        target = resolvedWs.getRange(parsed.rangeAddress);
      } else {
        resolvedWs.load('id,name');
        const used = resolvedWs.getUsedRangeOrNullObject(true);
        used.load('isNullObject,rowCount,columnCount');
        await context.sync();
        if (used.isNullObject) {
          return {
            sheetName: resolvedWs.name,
            ...(typeof resolvedWs.id === 'string' && resolvedWs.id ? { sheetId: resolvedWs.id } : {}),
            address: null,
            rowCount: 0,
            columnCount: 0,
            totalRows: 0,
            totalCols: 0,
            returnedRows: 0,
            returnedCols: 0,
            truncated: false,
            values: [] as unknown[][],
            ...(includeNumberFormat ? { numberFormat: [] as string[][] } : {}),
            ...(includeFormulas ? { formulas: [] as unknown[][] } : {}),
            formulaCount: 0,
            formulasSample: [] as Array<{ cell: string; formula: string; value: unknown }>,
          };
        }
        target = used;
      }

      target.load('address,rowCount,columnCount,rowIndex,columnIndex');
      await context.sync();

      const totalRows = target.rowCount;
      const totalCols = target.columnCount;
      const safeRowOffset = Math.min(rowOffset, totalRows);
      const safeColOffset = Math.min(colOffset, totalCols);
      const readRows = Math.min(Math.max(0, totalRows - safeRowOffset), maxRows);
      const readCols = Math.min(Math.max(0, totalCols - safeColOffset), maxCols);

      if (readRows <= 0 || readCols <= 0) {
        return {
          sheetName: resolvedWs.name,
          ...(typeof resolvedWs.id === 'string' && resolvedWs.id ? { sheetId: resolvedWs.id } : {}),
          address: target.address,
          totalRows,
          totalCols,
          rowOffset: safeRowOffset,
          colOffset: safeColOffset,
          returnedRows: 0,
          returnedCols: 0,
          truncated: false,
          hasMoreRows: false,
          hasMoreCols: false,
          values: [] as unknown[][],
          ...(includeNumberFormat ? { numberFormat: [] as string[][] } : {}),
          ...(includeFormulas ? { formulas: [] as unknown[][] } : {}),
          formulaCount: 0,
          formulasSample: [] as Array<{ cell: string; formula: string; value: unknown }>,
        };
      }

      const clipped =
        safeRowOffset > 0 || safeColOffset > 0 || readRows < totalRows || readCols < totalCols
          ? target.getCell(safeRowOffset, safeColOffset).getResizedRange(readRows - 1, readCols - 1)
          : target;
      clipped.load(includeNumberFormat ? 'address,values,formulas,numberFormat' : 'address,values,formulas');
      await context.sync();

      const valuesMatrix = Array.isArray(clipped.values) ? clipped.values : [];
      const formulasMatrix = Array.isArray(clipped.formulas) ? clipped.formulas : [];
      let numberFormatMatrix: string[][] | undefined;
      if (includeNumberFormat) {
        const rawNf = (clipped as unknown as { numberFormat?: unknown[][] }).numberFormat;
        numberFormatMatrix = valuesMatrix.map((vRow, r) =>
          (Array.isArray(vRow) ? vRow : []).map((_, c) =>
            Array.isArray(rawNf?.[r]) && rawNf![r]![c] !== undefined && rawNf![r]![c] !== null
              ? String(rawNf![r]![c])
              : 'General',
          ),
        );
      }

      const baseRowIdx = target.rowIndex + safeRowOffset;
      const baseColIdx = target.columnIndex + safeColOffset;
      const formulaCells: Array<{ cell: string; formula: string; value: unknown }> = [];
      for (let r = 0; r < formulasMatrix.length; r++) {
        const fRow = formulasMatrix[r] || [];
        const vRow = valuesMatrix[r] || [];
        for (let c = 0; c < fRow.length; c++) {
          const f = fRow[c];
          if (typeof f === 'string' && f.startsWith('=')) {
            const addr = `${colIndexToLetter(baseColIdx + c)}${baseRowIdx + r + 1}`;
            formulaCells.push({ cell: addr, formula: f, value: vRow[c] });
          }
        }
      }

      const hasMoreRows = safeRowOffset + readRows < totalRows;
      const hasMoreCols = safeColOffset + readCols < totalCols;

      return {
        sheetName: resolvedWs.name,
        ...(typeof resolvedWs.id === 'string' && resolvedWs.id ? { sheetId: resolvedWs.id } : {}),
        address: clipped.address,
        totalRows,
        totalCols,
        rowOffset: safeRowOffset,
        colOffset: safeColOffset,
        returnedRows: readRows,
        returnedCols: readCols,
        truncated: hasMoreRows || hasMoreCols,
        hasMoreRows,
        hasMoreCols,
        ...(hasMoreRows ? { nextRowOffset: safeRowOffset + readRows } : {}),
        ...(hasMoreCols ? { nextColOffset: safeColOffset + readCols } : {}),
        values: valuesMatrix,
        ...(includeNumberFormat && numberFormatMatrix ? { numberFormat: numberFormatMatrix } : {}),
        ...(includeFormulas ? { formulas: formulasMatrix } : {}),
        formulaCount: formulaCells.length,
        formulasSample: formulaCells.slice(0, 80),
      };
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: data.address
        ? `已读 ${data.sheetName}!${parseSheetAndRange(data.address).rangeAddress}（${data.returnedRows ?? 0}×${data.returnedCols ?? 0}，含 ${data.formulaCount ?? 0} 个公式）`
        : `${data.sheetName} 为空工作表`,
      output: data,
    };
  }

  private async execScanErrors(call: ToolCallRequest): Promise<ToolCallResult> {
    const targetSheet = call.args.sheetName ? String(call.args.sheetName).trim() : undefined;
    const startRowOffset = Math.max(0, Math.floor(Number(call.args.startRowOffset ?? 0)));
    const startColOffset = Math.max(0, Math.floor(Number(call.args.startColOffset ?? 0)));
    const maxScanRows = Math.max(1, Math.min(200_000, Math.floor(Number(call.args.maxScanRows ?? 50_000))));
    const maxScanCols = Math.max(1, Math.min(EXCEL_MAX_COL, Math.floor(Number(call.args.maxScanCols ?? 500))));
    const maxErrors = Math.max(1, Math.min(500, Math.floor(Number(call.args.maxErrors ?? 100))));
    const ROW_CHUNK = 500;
    const COL_CHUNK = 50;
    const MAX_CELLS_PER_CALL = 250_000;

    const result = await Excel.run(async (context) => {
      const sheets = context.workbook.worksheets;
      sheets.load('items/name');
      await context.sync();

      const targets = targetSheet
        ? sheets.items.filter((s) => s.name === targetSheet)
        : sheets.items;
      if (targetSheet && targets.length === 0) {
        return { missingSheet: targetSheet };
      }

      const found: Array<{
        sheet: string;
        cell: string;
        error: string;
        formula: string;
      }> = [];
      const coverage: Array<{
        sheet: string;
        usedRows: number;
        usedCols: number;
        startRowOffset: number;
        startColOffset: number;
        scannedRows: number;
        scannedCols: number;
        complete: boolean;
        nextRowOffset?: number;
        nextColOffset?: number;
      }> = [];
      let totalFoundInScannedArea = 0;
      let cellsBudgetRemaining = MAX_CELLS_PER_CALL;
      let allComplete = true;

      for (const ws of targets) {
        const used = ws.getUsedRangeOrNullObject(true);
        used.load('isNullObject,rowIndex,columnIndex,rowCount,columnCount');
        await context.sync();
        if (used.isNullObject || used.rowCount <= 0 || used.columnCount <= 0) {
          coverage.push({
            sheet: ws.name,
            usedRows: 0,
            usedCols: 0,
            startRowOffset: 0,
            startColOffset: 0,
            scannedRows: 0,
            scannedCols: 0,
            complete: true,
          });
          continue;
        }

        const rStart = Math.min(startRowOffset, used.rowCount);
        const cStart = Math.min(startColOffset, used.columnCount);
        const rLimit = Math.min(used.rowCount, rStart + maxScanRows);
        const cLimit = Math.min(used.columnCount, cStart + maxScanCols);

        let maxScannedRowEnd = rStart;
        let maxScannedColEnd = cStart;
        let budgetExhausted = false;
        let resumeRowOffset: number | undefined;
        let resumeColOffset: number | undefined;

        for (let rOff = rStart; rOff < rLimit && !budgetExhausted; rOff += ROW_CHUNK) {
          const rChunk = Math.min(ROW_CHUNK, rLimit - rOff);
          for (let cOff = cStart; cOff < cLimit; cOff += COL_CHUNK) {
            const cChunk = Math.min(COL_CHUNK, cLimit - cOff);
            if (cellsBudgetRemaining <= 0) {
              budgetExhausted = true;
              resumeRowOffset = rOff;
              resumeColOffset = cOff;
              break;
            }
            const isFullUsed =
              rOff === 0 && cOff === 0 && rChunk === used.rowCount && cChunk === used.columnCount;
            const scanRange = isFullUsed
              ? used
              : used.getCell(rOff, cOff).getResizedRange(rChunk - 1, cChunk - 1);
            const valueTypes = await loadRangeValuesFormulasAndTypes(context, scanRange);
            cellsBudgetRemaining -= rChunk * cChunk;
            maxScannedRowEnd = Math.max(maxScannedRowEnd, rOff + rChunk);
            maxScannedColEnd = Math.max(maxScannedColEnd, cOff + cChunk);

            const vals = Array.isArray(scanRange.values) ? scanRange.values : [];
            const forms = Array.isArray(scanRange.formulas) ? scanRange.formulas : [];
            for (let r = 0; r < vals.length; r++) {
              const vRow = vals[r] || [];
              const fRow = forms[r] || [];
              const vtRow = valueTypes?.[r];
              for (let c = 0; c < vRow.length; c++) {
                const v = vRow[c];
                const f = fRow[c];
                const vt = vtRow?.[c];
                if (isExcelErrorCell(v, vt, f)) {
                  totalFoundInScannedArea += 1;
                  if (found.length < maxErrors) {
                    const cell = `${colIndexToLetter(used.columnIndex + cOff + c)}${used.rowIndex + rOff + r + 1}`;
                    found.push({
                      sheet: ws.name,
                      cell,
                      error: String(v),
                      formula: String(f ?? ''),
                    });
                  }
                }
              }
            }
          }
        }

        const reachedSheetEnd =
          !budgetExhausted &&
          maxScannedRowEnd >= used.rowCount &&
          maxScannedColEnd >= used.columnCount;
        const sheetComplete = reachedSheetEnd && rStart === 0 && cStart === 0;
        if (!reachedSheetEnd) allComplete = false;
        const nextRowOffset = budgetExhausted
          ? resumeRowOffset
          : maxScannedRowEnd < used.rowCount
            ? maxScannedRowEnd
            : undefined;
        const nextColOffset = budgetExhausted
          ? (resumeColOffset !== undefined && resumeColOffset > cStart ? resumeColOffset : undefined)
          : maxScannedColEnd < used.columnCount
            ? maxScannedColEnd
            : undefined;
        coverage.push({
          sheet: ws.name,
          usedRows: used.rowCount,
          usedCols: used.columnCount,
          startRowOffset: rStart,
          startColOffset: cStart,
          scannedRows: Math.max(0, maxScannedRowEnd - rStart),
          scannedCols: Math.max(0, maxScannedColEnd - cStart),
          complete: sheetComplete,
          ...(nextRowOffset !== undefined ? { nextRowOffset } : {}),
          ...(nextColOffset !== undefined ? { nextColOffset } : {}),
        });
      }

      const resultsTruncated = totalFoundInScannedArea > found.length;
      const hasMorePages = !allComplete;
      const allCoveredFromOrigin = coverage.every((c) => c.complete);
      return {
        missingSheet: undefined,
        errors: found,
        errorCount: totalFoundInScannedArea,
        returnedErrors: found.length,
        scanComplete: allCoveredFromOrigin,
        reachedSheetEnd: allComplete,
        hasMorePages,
        resultsTruncated,
        truncated: hasMorePages || resultsTruncated,
        coverage,
      };
    });

    if (result.missingSheet) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: `未找到工作表「${result.missingSheet}」`,
      };
    }

    const summary = result.hasMorePages
      ? `仅扫描部分区域（未扫完全表）：当前范围发现 ${result.errorCount} 处公式错误，请按 coverage 翻页继续扫描`
      : result.errorCount === 0
        ? (result.scanComplete ? '全表扫描完成，未发现任何公式错误' : '当前分页已扫描至工作表末尾，未发现公式错误')
        : `${result.scanComplete ? '全表扫描完成' : '当前分页已扫描至工作表末尾'}，发现 ${result.errorCount} 处公式错误${result.resultsTruncated ? `（展示前 ${result.returnedErrors} 处）` : ''}`;

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary,
      output: {
        errorCount: result.errorCount,
        returnedErrors: result.returnedErrors,
        scanComplete: result.scanComplete,
        resultsTruncated: result.resultsTruncated,
        truncated: result.truncated,
        coverage: result.coverage,
        errors: result.errors,
      },
    };
  }

  private async execTraceDependencies(call: ToolCallRequest): Promise<ToolCallResult> {
    const sheetName = call.args.sheetName ? String(call.args.sheetName).trim() : undefined;
    const cellAddress = String(call.args.cellAddress || '').trim();
    if (!cellAddress) {
      return { callId: call.id, name: call.name, ok: false, error: 'cellAddress 不能为空' };
    }
    const conflict = checkSheetNameConflict(sheetName, cellAddress);
    if (conflict) {
      return { callId: call.id, name: call.name, ok: false, error: conflict };
    }
    const parsedCell = parseSheetAndRange(cellAddress);

    const data = await Excel.run(async (context) => {
      const ws = getWorksheet(context, parsedCell.sheetName || sheetName);
      ws.load('name');
      const cell = ws.getRange(parsedCell.rangeAddress);
      cell.load('address,values,formulas');
      await context.sync();

      let precedents: string[] | null = [];
      let precedentsStatus: 'ok' | 'none' | 'unavailable' = 'none';
      let precedentsError: string | undefined;

      let dependents: string[] | null = [];
      let dependentsStatus: 'ok' | 'none' | 'unavailable' = 'none';
      let dependentsError: string | undefined;

      try {
        const prec = cell.getDirectPrecedents();
        prec.areas.load('items/address');
        await context.sync();
        precedents = prec.areas.items.map((a) => a.address);
        precedentsStatus = precedents.length > 0 ? 'ok' : 'none';
      } catch (err) {
        if (isExcelNoDependencyError(err)) {
          precedents = [];
          precedentsStatus = 'none';
        } else {
          precedents = null;
          precedentsStatus = 'unavailable';
          precedentsError = err instanceof Error ? err.message : String(err);
        }
      }

      try {
        const dep = cell.getDirectDependents();
        dep.areas.load('items/address');
        await context.sync();
        dependents = dep.areas.items.map((a) => a.address);
        dependentsStatus = dependents.length > 0 ? 'ok' : 'none';
      } catch (err) {
        if (isExcelNoDependencyError(err)) {
          dependents = [];
          dependentsStatus = 'none';
        } else {
          dependents = null;
          dependentsStatus = 'unavailable';
          dependentsError = err instanceof Error ? err.message : String(err);
        }
      }

      const status: 'ok' | 'partial' | 'unavailable' =
        precedentsStatus === 'unavailable' && dependentsStatus === 'unavailable'
          ? 'unavailable'
          : precedentsStatus === 'unavailable' || dependentsStatus === 'unavailable'
            ? 'partial'
            : 'ok';

      return {
        sheetName: ws.name,
        address: cell.address,
        value: cell.values[0]?.[0],
        formula: cell.formulas[0]?.[0],
        status,
        precedentsStatus,
        dependentsStatus,
        ...(precedentsError ? { precedentsError } : {}),
        ...(dependentsError ? { dependentsError } : {}),
        precedents,
        dependents,
      };
    });

    if (data.status === 'unavailable') {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: `依赖追踪接口不可用，无法确认前驱/后继（前驱错误：${data.precedentsError || '未知'}；后继错误：${data.dependentsError || '未知'}）`,
        output: data,
      };
    }

    const summary =
      data.status === 'partial'
        ? `部分依赖不可用：前驱 ${data.precedentsStatus === 'unavailable' ? '不可用' : `${data.precedents?.length ?? 0} 处`} · 后继 ${data.dependentsStatus === 'unavailable' ? '不可用' : `${data.dependents?.length ?? 0} 处`}`
        : `前驱 ${data.precedents?.length ?? 0} 处 · 后继 ${data.dependents?.length ?? 0} 处`;

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary,
      output: data,
    };
  }

  private async execWriteRange(call: ToolCallRequest, turnId?: string): Promise<ToolCallResult> {
    const validation = this.validateToolCall(call);
    if (!validation.ok) {
      return { callId: call.id, name: call.name, ok: false, error: validation.error };
    }
    const sheetName = call.args.sheetName ? String(call.args.sheetName).trim() : undefined;
    const startCell = String(call.args.startCell || '').trim();
    const rawData = call.args.data as unknown[][];
    const numberFormat = call.args.numberFormat ? String(call.args.numberFormat) : undefined;
    const autoFitColumns = call.args.autoFitColumns !== false;

    const rows = rawData;
    const maxCols = rows[0]!.length;

    const isTextFormat = numberFormat?.trim() === '@';
    const textMask: boolean[][] = [];
    const normalizedMatrix = rows.map((r) => {
      const rowValues: Array<string | number | boolean> = [];
      const rowMask: boolean[] = [];
      for (const cell of r) {
        const coerced = coerceCellInput(cell, { forceText: isTextFormat });
        rowValues.push(coerced.value);
        rowMask.push(coerced.preserveText);
      }
      textMask.push(rowMask);
      return rowValues;
    });

    const parsedStart = parseSheetAndRange(startCell);
    const resolvedSheetName = parsedStart.sheetName || sheetName;
    const topLeftCell = parsedStart.rangeAddress.split(':')[0] || 'A1';

    const audit = await Excel.run(async (context) => {
      const ws = getWorksheet(context, resolvedSheetName);
      ws.load('id,name');
      const target = ws
        .getRange(topLeftCell)
        .getResizedRange(normalizedMatrix.length - 1, maxCols - 1);
      target.load('address,rowIndex,columnIndex,formulas,numberFormat');
      await context.sync();

      const sheetId = typeof ws.id === 'string' && ws.id ? ws.id : undefined;

      // Snapshot previous formulas, number formats, and affected column widths before mutating
      const previousFormulas = Array.isArray(target.formulas)
        ? target.formulas.map((row) => [...row])
        : [];
      const previousNumberFormat = Array.isArray(target.numberFormat)
        ? target.numberFormat.map((row) => row.map((cell) => String(cell ?? 'General')))
        : undefined;

      let previousColumnWidths: Array<{ colIndex: number; width: number }> | undefined;
      if (autoFitColumns && typeof target.columnIndex === 'number') {
        try {
          const colRanges: Array<{ colIndex: number; range: Excel.Range }> = [];
          for (let c = 0; c < maxCols; c++) {
            const colIdx = target.columnIndex + c;
            const letter = colIndexToLetter(colIdx);
            const cr = ws.getRange(`${letter}:${letter}`);
            if (cr?.format && typeof cr.load === 'function') {
              cr.load('format/columnWidth');
              colRanges.push({ colIndex: colIdx, range: cr });
            }
          }
          if (colRanges.length > 0) {
            await context.sync();
            const captured: Array<{ colIndex: number; width: number }> = [];
            for (const item of colRanges) {
              const w = item.range.format?.columnWidth;
              if (typeof w === 'number' && Number.isFinite(w) && w > 0) {
                captured.push({ colIndex: item.colIndex, width: w });
              }
            }
            if (captured.length > 0) {
              previousColumnWidths = captured;
            }
          }
        } catch {
          // Best-effort column width capture; ignore on hosts/mocks lacking columnWidth
        }
      }

      const pureAddr =
        typeof target.rowIndex === 'number' && typeof target.columnIndex === 'number'
          ? buildLocalRangeAddress(
              target.rowIndex,
              target.columnIndex,
              normalizedMatrix.length,
              maxCols,
            )
          : parseSheetAndRange(target.address).rangeAddress;

      // Apply numberFormat BEFORE writing values/formulas so Excel keeps leading-zero text verbatim!
      const hasPerCellText = !isTextFormat && textMask.some((r) => r.some(Boolean));
      const didModifyNumberFormat = Boolean(numberFormat || hasPerCellText);
      let appliedFormatMatrix: string[][] | undefined;
      let modifiedNumberFormatMask: boolean[][] | undefined;

      if (numberFormat) {
        appliedFormatMatrix = Array.from({ length: normalizedMatrix.length }, (_, rIdx) =>
          Array.from({ length: maxCols }, (_, cIdx) =>
            textMask[rIdx]?.[cIdx] ? '@' : numberFormat,
          ),
        );
        modifiedNumberFormatMask = Array.from({ length: normalizedMatrix.length }, () =>
          Array.from({ length: maxCols }, () => true),
        );
        target.numberFormat = appliedFormatMatrix;
      } else if (hasPerCellText) {
        appliedFormatMatrix = Array.from({ length: normalizedMatrix.length }, (_, rIdx) =>
          Array.from({ length: maxCols }, (_, cIdx) =>
            textMask[rIdx]?.[cIdx]
              ? '@'
              : (previousNumberFormat?.[rIdx]?.[cIdx] ?? 'General'),
          ),
        );
        modifiedNumberFormatMask = textMask.map((row) => [...row]);
        target.numberFormat = appliedFormatMatrix;
      }

      target.formulas = normalizedMatrix;
      if (autoFitColumns) {
        target.format.autofitColumns();
      }
      context.application.calculate(Excel.CalculationType.recalculate);
      await context.sync();

      // Push undo snapshot right after write commit succeeds, recording ONLY fields AI actually modified!
      const didModifyColumnWidths = Boolean(
        autoFitColumns && previousColumnWidths && previousColumnWidths.length > 0,
      );
      const writtenFormulasSnapshot = normalizedMatrix.map((row) => [...row]);
      const undoSeq = this.pushUndo(
        {
          kind: 'range',
          sheetName: ws.name,
          sheetId,
          address: pureAddr,
          rowIndex: typeof target.rowIndex === 'number' ? target.rowIndex : undefined,
          columnIndex: typeof target.columnIndex === 'number' ? target.columnIndex : undefined,
          rowCount: normalizedMatrix.length,
          columnCount: maxCols,
          previousFormulas,
          writtenFormulas: writtenFormulasSnapshot,
          didModifyNumberFormat,
          ...(didModifyNumberFormat ? { modifiedNumberFormatMask } : {}),
          ...(didModifyNumberFormat && previousNumberFormat ? { previousNumberFormat } : {}),
          ...(didModifyNumberFormat && appliedFormatMatrix
            ? { writtenNumberFormat: appliedFormatMatrix.map((row) => [...row]) }
            : {}),
          didModifyColumnWidths,
          ...(didModifyColumnWidths ? { previousColumnWidths } : {}),
          label: `${ws.name}!${pureAddr}`,
        },
        turnId,
      );

      // Post-write formula error audit is isolated from the committed write so a read timeout
      // NEVER reports a committed write as failed!
      const formulaErrors: Array<{ cell: string; error: string; formula: string }> = [];
      let evaluatedPreview: unknown[][] = [];
      let verificationStatus: 'verified' | 'pending_verification' = 'verified';
      let verificationError: string | undefined;

      try {
        const valueTypes = await loadRangeValuesFormulasAndTypes(context, target);
        if (didModifyNumberFormat) {
          try {
            target.load('numberFormat');
            await context.sync();
          } catch {
            // keep appliedFormatMatrix fallback
          }
        }
        // Refine writtenFormulas & writtenNumberFormat from Excel's actual stored values if readable
        const entry = this.undoStack.find((item) => item.seq === undoSeq);
        if (entry && (!entry.kind || entry.kind === 'range')) {
          if (Array.isArray(target.formulas) && target.formulas.length === normalizedMatrix.length) {
            entry.writtenFormulas = target.formulas.map((row) => [...row]);
          }
          if (
            didModifyNumberFormat &&
            Array.isArray(target.numberFormat) &&
            target.numberFormat.length === normalizedMatrix.length
          ) {
            entry.writtenNumberFormat = target.numberFormat.map((row) =>
              row.map((cell) => String(cell ?? 'General')),
            );
          }
          if (didModifyColumnWidths && previousColumnWidths) {
            try {
              const cwProbes = previousColumnWidths.map((cw) => {
                const letter = colIndexToLetter(cw.colIndex);
                const cr = ws.getRange(`${letter}:${letter}`);
                cr.load('format/columnWidth');
                return { colIndex: cw.colIndex, range: cr };
              });
              await context.sync();
              const writtenWidths: Array<{ colIndex: number; width: number }> = [];
              for (const p of cwProbes) {
                const w = p.range.format?.columnWidth;
                if (typeof w === 'number' && Number.isFinite(w) && w > 0) {
                  writtenWidths.push({ colIndex: p.colIndex, width: w });
                }
              }
              if (writtenWidths.length > 0) {
                entry.writtenColumnWidths = writtenWidths;
              }
            } catch {
              // ignore if columnWidth readback is unsupported
            }
          }
        }
        for (let r = 0; r < target.values.length; r++) {
          const vRow = target.values[r] || [];
          const fRow = target.formulas[r] || [];
          const vtRow = valueTypes?.[r];
          for (let c = 0; c < vRow.length; c++) {
            if (isExcelErrorCell(vRow[c], vtRow?.[c], fRow[c])) {
              const addr = `${colIndexToLetter(target.columnIndex + c)}${target.rowIndex + r + 1}`;
              formulaErrors.push({
                cell: addr,
                error: String(vRow[c]),
                formula: String(fRow[c] ?? ''),
              });
            }
          }
        }
        evaluatedPreview = target.values.slice(0, 10);
      } catch (auditErr) {
        verificationStatus = 'pending_verification';
        verificationError = auditErr instanceof Error ? auditErr.message : String(auditErr);
      }

      return {
        sheetName: ws.name,
        writtenAddress: target.address,
        rows: normalizedMatrix.length,
        cols: maxCols,
        mutationCommitted: true,
        verificationStatus,
        ...(verificationError ? { verificationError } : {}),
        formulaErrors,
        evaluatedPreview,
      };
    });

    const summary =
      audit.verificationStatus === 'pending_verification'
        ? `已写入 ${audit.writtenAddress}（已写入待核验：${audit.verificationError || '后续读取失败'}）`
        : audit.formulaErrors.length > 0
          ? `已写入 ${audit.writtenAddress}，但检测到 ${audit.formulaErrors.length} 处公式错误需修复`
          : `已写入 ${audit.writtenAddress}（公式审计通过，0 错误）`;

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary,
      output: audit,
    };
  }

  private async execFormatRange(call: ToolCallRequest, turnId?: string): Promise<ToolCallResult> {
    const sheetName = call.args.sheetName ? String(call.args.sheetName) : undefined;
    const address = String(call.args.address || '').trim();
    if (!address) {
      return { callId: call.id, name: call.name, ok: false, error: 'address 不能为空' };
    }
    const parsed = parseSheetAndRange(address);
    const conflictErr = checkSheetNameConflict(sheetName, parsed.sheetName);
    if (conflictErr) {
      return { callId: call.id, name: call.name, ok: false, error: conflictErr };
    }

    const resolvedSheet = await Excel.run(async (context) => {
      const ws = getWorksheet(context, parsed.sheetName || sheetName);
      ws.load('name');
      const range = ws.getRange(parsed.rangeAddress);

      if (typeof call.args.bold === 'boolean') range.format.font.bold = call.args.bold;
      if (typeof call.args.italic === 'boolean') range.format.font.italic = call.args.italic;
      if (typeof call.args.fontSize === 'number') range.format.font.size = call.args.fontSize;
      if (typeof call.args.fontColor === 'string') range.format.font.color = call.args.fontColor;
      if (typeof call.args.fillColor === 'string') range.format.fill.color = call.args.fillColor;
      if (typeof call.args.numberFormat === 'string') {
        range.numberFormat = [[call.args.numberFormat]];
      }
      if (
        call.args.horizontalAlignment === 'Left' ||
        call.args.horizontalAlignment === 'Center' ||
        call.args.horizontalAlignment === 'Right'
      ) {
        range.format.horizontalAlignment = call.args.horizontalAlignment;
      }
      if (call.args.addThinBorders) {
        for (const edge of [
          Excel.BorderIndex.edgeTop,
          Excel.BorderIndex.edgeBottom,
          Excel.BorderIndex.edgeLeft,
          Excel.BorderIndex.edgeRight,
          Excel.BorderIndex.insideHorizontal,
          Excel.BorderIndex.insideVertical,
        ]) {
          const b = range.format.borders.getItem(edge);
          b.style = Excel.BorderLineStyle.continuous;
          b.color = '#CBD5E1';
          b.weight = Excel.BorderWeight.thin;
        }
      }
      if (call.args.autoFitColumns) {
        range.format.autofitColumns();
      }
      await context.sync();
      return ws.name;
    });

    this.pushUndo(
      {
        kind: 'non-restorable',
        opName: 'excel_format_range',
        label: `格式化 ${resolvedSheet}!${parsed.rangeAddress}`,
        reason: '样式格式化不可由插件自动撤销，请使用 Excel 原生 Ctrl+Z',
      },
      turnId,
    );

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已完成 ${resolvedSheet}!${parsed.rangeAddress} 样式格式化`,
      output: { sheetName: resolvedSheet, address: parsed.rangeAddress },
    };
  }

  private async execConditionalFormat(
    call: ToolCallRequest,
    turnId?: string,
  ): Promise<ToolCallResult> {
    const sheetName = call.args.sheetName ? String(call.args.sheetName) : undefined;
    const address = String(call.args.address || '').trim();
    const kind = String(call.args.kind || '');
    const parsed = parseSheetAndRange(address);
    const conflictErr = checkSheetNameConflict(sheetName, parsed.sheetName);
    if (conflictErr) {
      return { callId: call.id, name: call.name, ok: false, error: conflictErr };
    }
    if (kind === 'greaterThan' || kind === 'lessThan') {
      const rawThresh = call.args.threshold;
      if (
        rawThresh === undefined ||
        rawThresh === null ||
        (typeof rawThresh === 'string' && !rawThresh.trim()) ||
        !Number.isFinite(Number(rawThresh))
      ) {
        return {
          callId: call.id,
          name: call.name,
          ok: false,
          error: `条件格式 ${kind} 必须提供有效的数值阈值 threshold`,
        };
      }
    }

    const resolvedSheet = await Excel.run(async (context) => {
      const ws = getWorksheet(context, parsed.sheetName || sheetName);
      ws.load('name');
      const range = ws.getRange(parsed.rangeAddress);

      if (kind === 'colorScale') {
        const cf = range.conditionalFormats.add(Excel.ConditionalFormatType.colorScale);
        cf.colorScale.criteria = {
          minimum: { type: Excel.ConditionalFormatColorCriterionType.lowestValue, color: '#FEE2E2' },
          midpoint: { type: Excel.ConditionalFormatColorCriterionType.percentile, formula: '50', color: '#FEF9C3' },
          maximum: { type: Excel.ConditionalFormatColorCriterionType.highestValue, color: '#DCFCE7' },
        };
      } else if (kind === 'dataBar') {
        const cf = range.conditionalFormats.add(Excel.ConditionalFormatType.dataBar);
        cf.dataBar.positiveFormat.fillColor = String(call.args.fillColor || '#3B82F6');
      } else if (kind === 'greaterThan' || kind === 'lessThan') {
        const cf = range.conditionalFormats.add(Excel.ConditionalFormatType.cellValue);
        cf.cellValue.rule = {
          formula1: String(Number(call.args.threshold)),
          operator:
            kind === 'greaterThan'
              ? Excel.ConditionalCellValueOperator.greaterThan
              : Excel.ConditionalCellValueOperator.lessThan,
        };
        cf.cellValue.format.fill.color = String(
          call.args.fillColor || (kind === 'greaterThan' ? '#DCFCE7' : '#FEE2E2'),
        );
      } else {
        throw new Error(`不支持的条件格式类型: ${kind}`);
      }
      await context.sync();
      return ws.name;
    });

    this.pushUndo(
      {
        kind: 'non-restorable',
        opName: 'excel_add_conditional_format',
        label: `添加条件格式 (${kind}) → ${resolvedSheet}!${parsed.rangeAddress}`,
        reason: '条件格式不可由插件自动撤销，请使用 Excel 原生 Ctrl+Z',
      },
      turnId,
    );

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已添加 ${kind} 条件格式`,
      output: { sheetName: resolvedSheet, address: parsed.rangeAddress, kind },
    };
  }

  private async execManageSheet(call: ToolCallRequest, turnId?: string): Promise<ToolCallResult> {
    const action = String(call.args.action || '');
    const sheetName = call.args.sheetName ? String(call.args.sheetName) : undefined;
    const newName = call.args.newName ? String(call.args.newName) : undefined;
    const tableRange = call.args.tableRange ? String(call.args.tableRange) : undefined;

    let parsedTableRange: { sheetName?: string; rangeAddress: string } | null = null;
    if (action === 'create_table') {
      if (!tableRange || !tableRange.trim()) {
        return { callId: call.id, name: call.name, ok: false, error: 'create_table 必须提供 tableRange' };
      }
      parsedTableRange = parseSheetAndRange(tableRange.trim());
      const conflictErr = checkSheetNameConflict(sheetName, parsedTableRange.sheetName);
      if (conflictErr) {
        return { callId: call.id, name: call.name, ok: false, error: conflictErr };
      }
    }

    const out = await Excel.run(async (context) => {
      if (action === 'add_sheet') {
        const added = context.workbook.worksheets.add(newName || sheetName);
        added.activate();
        added.load('name');
        await context.sync();
        return { action, sheetName: added.name };
      }
      if (action === 'rename_sheet') {
        if (!newName) throw new Error('rename_sheet 必须提供 newName');
        const ws = getWorksheet(context, sheetName);
        ws.name = newName;
        await context.sync();
        return { action, newName };
      }
      if (action === 'activate_sheet') {
        const ws = getWorksheet(context, sheetName);
        ws.activate();
        ws.load('name');
        await context.sync();
        return { action, activeSheet: ws.name };
      }
      if (action === 'create_table' && parsedTableRange) {
        const ws = getWorksheet(context, parsedTableRange.sheetName || sheetName);
        ws.load('name');
        const tbl = ws.tables.add(ws.getRange(parsedTableRange.rangeAddress), true);
        if (newName) tbl.name = newName;
        tbl.style = 'TableStyleMedium9';
        tbl.load('name');
        await context.sync();
        return { action, sheetName: ws.name, tableName: tbl.name, tableRange: parsedTableRange.rangeAddress };
      }
      throw new Error(`不支持的 action: ${action}`);
    });

    if (action !== 'activate_sheet') {
      this.pushUndo(
        {
          kind: 'non-restorable',
          opName: 'excel_manage_sheet',
          label: `工作表操作 (${action} ${String(newName || sheetName || '')})`,
          reason: '工作表结构操作不可由插件自动撤销，请使用 Excel 原生 Ctrl+Z',
        },
        turnId,
      );
    }

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已完成工作表操作 (${action})`,
      output: out,
    };
  }

  private async execCreateChart(call: ToolCallRequest, turnId?: string): Promise<ToolCallResult> {
    const sheetName = call.args.sheetName ? String(call.args.sheetName) : undefined;
    const sourceAddress = String(call.args.sourceAddress || '').trim();
    const chartTypeKey = String(call.args.chartType || 'ColumnClustered');
    const title = call.args.title ? String(call.args.title) : '';
    const positionCell = call.args.positionCell ? String(call.args.positionCell) : undefined;

    if (!sourceAddress) {
      return { callId: call.id, name: call.name, ok: false, error: 'sourceAddress 不能为空' };
    }

    const typeMap: Record<string, Excel.ChartType> = {
      ColumnClustered: Excel.ChartType.columnClustered,
      BarClustered: Excel.ChartType.barClustered,
      Line: Excel.ChartType.line,
      LineMarkers: Excel.ChartType.lineMarkers,
      Pie: Excel.ChartType.pie,
      Doughnut: Excel.ChartType.doughnut,
      Area: Excel.ChartType.area,
      XYScatter: Excel.ChartType.xyscatter,
    };
    const chartType = typeMap[chartTypeKey] || Excel.ChartType.columnClustered;
    const parsed = parseSheetAndRange(sourceAddress);
    const conflictErr = checkSheetNameConflict(sheetName, parsed.sheetName);
    if (conflictErr) {
      return { callId: call.id, name: call.name, ok: false, error: conflictErr };
    }

    const out = await Excel.run(async (context) => {
      const ws = getWorksheet(context, parsed.sheetName || sheetName);
      ws.load('name');
      const dataRange = ws.getRange(parsed.rangeAddress);
      const chart = ws.charts.add(chartType, dataRange, Excel.ChartSeriesBy.auto);

      if (title) {
        chart.title.visible = true;
        chart.title.text = title;
      }
      chart.legend.visible = true;
      chart.legend.position = Excel.ChartLegendPosition.bottom;
      chart.width = 460;
      chart.height = 290;

      if (positionCell) {
        chart.setPosition(ws.getRange(positionCell));
      }

      chart.load('name');
      await context.sync();
      return { sheetName: ws.name, chartName: chart.name, chartType: chartTypeKey, sourceAddress };
    });

    this.pushUndo(
      {
        kind: 'non-restorable',
        opName: 'excel_create_chart',
        label: `创建图表「${title || out.chartName}」(${out.sheetName})`,
        reason: '新建原生图表不可由插件自动撤销，请使用 Excel 原生 Ctrl+Z 或手动删除图表',
      },
      turnId,
    );

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已创建原生图表「${title || out.chartName}」`,
      output: out,
    };
  }

  private async execCreatePivotTable(
    call: ToolCallRequest,
    turnId?: string,
  ): Promise<ToolCallResult> {
    const name = String(call.args.name || `Pivot_${Date.now().toString(36)}`);
    const sourceSheet = call.args.sourceSheet ? String(call.args.sourceSheet) : undefined;
    const sourceAddress = String(call.args.sourceAddress || '').trim();
    const destSheetName = call.args.destSheet ? String(call.args.destSheet) : `${name}_Sheet`;
    const destCell = String(call.args.destCell || 'A3');
    const rowFields = Array.isArray(call.args.rowFields) ? call.args.rowFields.map(String) : [];
    const columnFields = Array.isArray(call.args.columnFields)
      ? call.args.columnFields.map(String)
      : [];
    const dataFields = Array.isArray(call.args.dataFields)
      ? call.args.dataFields.map(String)
      : [];

    if (!sourceAddress) {
      return { callId: call.id, name: call.name, ok: false, error: 'sourceAddress 不能为空' };
    }

    const parsed = parseSheetAndRange(sourceAddress);
    const conflictErr = checkSheetNameConflict(sourceSheet, parsed.sheetName);
    if (conflictErr) {
      return { callId: call.id, name: call.name, ok: false, error: conflictErr };
    }

    const out = await Excel.run(async (context) => {
      const srcWs = getWorksheet(context, parsed.sheetName || sourceSheet);
      const srcRange = srcWs.getRange(parsed.rangeAddress);

      let dstWs = context.workbook.worksheets.getItemOrNullObject(destSheetName);
      dstWs.load('isNullObject,name');
      await context.sync();
      if (dstWs.isNullObject) {
        dstWs = context.workbook.worksheets.add(destSheetName);
      }
      dstWs.activate();

      const pivot = context.workbook.pivotTables.add(name, srcRange, dstWs.getRange(destCell));
      for (const rf of rowFields) {
        pivot.rowHierarchies.add(pivot.hierarchies.getItem(rf));
      }
      for (const cf of columnFields) {
        pivot.columnHierarchies.add(pivot.hierarchies.getItem(cf));
      }
      for (const df of dataFields) {
        pivot.dataHierarchies.add(pivot.hierarchies.getItem(df));
      }
      await context.sync();

      return { name, destSheet: destSheetName, destCell, rowFields, columnFields, dataFields };
    });

    this.pushUndo(
      {
        kind: 'non-restorable',
        opName: 'excel_create_pivot_table',
        label: `创建数据透视表「${name}」(${destSheetName}!${destCell})`,
        reason: '新建数据透视表不可由插件自动撤销，请使用 Excel 原生 Ctrl+Z',
      },
      turnId,
    );

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已创建数据透视表「${name}」于 ${destSheetName}!${destCell}`,
      output: out,
    };
  }

  private async execFindCells(call: ToolCallRequest): Promise<ToolCallResult> {
    const queryRaw = String(call.args.query ?? '');
    if (!queryRaw) {
      return { callId: call.id, name: call.name, ok: false, error: 'query 不能为空' };
    }
    const targetSheet = call.args.sheetName ? String(call.args.sheetName).trim() : undefined;
    const searchIn =
      call.args.searchIn === 'values' || call.args.searchIn === 'formulas'
        ? call.args.searchIn
        : 'both';
    const matchCase = Boolean(call.args.matchCase);
    const completeMatch = Boolean(call.args.completeMatch);
    const maxResults = Math.max(1, Math.min(150, Math.floor(Number(call.args.maxResults ?? 50))));
    const startRowOffset = Math.max(0, Math.floor(Number(call.args.startRowOffset ?? 0)));
    const startColOffset = Math.max(0, Math.floor(Number(call.args.startColOffset ?? 0)));
    const maxScanRows = Math.max(1, Math.min(200_000, Math.floor(Number(call.args.maxScanRows ?? 50_000))));
    const maxScanCols = Math.max(1, Math.min(EXCEL_MAX_COL, Math.floor(Number(call.args.maxScanCols ?? 500))));
    const ROW_CHUNK = 500;
    const COL_CHUNK = 60;
    const MAX_CELLS_PER_CALL = 250_000;
    const needle = matchCase ? queryRaw : queryRaw.toLowerCase();

    const isMatch = (candidate: unknown): boolean => {
      if (candidate === null || candidate === undefined || candidate === '') return false;
      const text = matchCase ? String(candidate) : String(candidate).toLowerCase();
      return completeMatch ? text === needle : text.includes(needle);
    };

    const res = await Excel.run(async (context) => {
      const sheets = context.workbook.worksheets;
      sheets.load('items/name');
      await context.sync();

      const targets = targetSheet
        ? sheets.items.filter((s) => s.name === targetSheet)
        : sheets.items;
      if (targetSheet && targets.length === 0) {
        throw new Error(`未找到工作表「${targetSheet}」`);
      }

      const matches: Array<{
        sheet: string;
        cell: string;
        value: unknown;
        formula: string | null;
        matchedIn: 'value' | 'formula' | 'both';
      }> = [];
      const coverage: Array<{
        sheet: string;
        usedRows: number;
        usedCols: number;
        startRowOffset: number;
        startColOffset: number;
        scannedRows: number;
        scannedCols: number;
        complete: boolean;
        nextRowOffset?: number;
        nextColOffset?: number;
      }> = [];
      let totalMatches = 0;
      let resultsTruncated = false;
      let cellsBudgetRemaining = MAX_CELLS_PER_CALL;
      let allComplete = true;

      for (const ws of targets) {
        const used = ws.getUsedRangeOrNullObject(true);
        used.load('isNullObject,rowIndex,columnIndex,rowCount,columnCount');
        await context.sync();
        if (used.isNullObject || used.rowCount <= 0 || used.columnCount <= 0) {
          coverage.push({
            sheet: ws.name,
            usedRows: 0,
            usedCols: 0,
            startRowOffset: 0,
            startColOffset: 0,
            scannedRows: 0,
            scannedCols: 0,
            complete: true,
          });
          continue;
        }

        const rStart = Math.min(startRowOffset, used.rowCount);
        const cStart = Math.min(startColOffset, used.columnCount);
        const rLimit = Math.min(used.rowCount, rStart + maxScanRows);
        const cLimit = Math.min(used.columnCount, cStart + maxScanCols);

        let maxScannedRowEnd = rStart;
        let maxScannedColEnd = cStart;
        let budgetExhausted = false;
        let resumeRowOffset: number | undefined;
        let resumeColOffset: number | undefined;

        for (let rOff = rStart; rOff < rLimit && !budgetExhausted; rOff += ROW_CHUNK) {
          const rChunk = Math.min(ROW_CHUNK, rLimit - rOff);
          for (let cOff = cStart; cOff < cLimit; cOff += COL_CHUNK) {
            const cChunk = Math.min(COL_CHUNK, cLimit - cOff);
            if (cellsBudgetRemaining <= 0) {
              budgetExhausted = true;
              resumeRowOffset = rOff;
              resumeColOffset = cOff;
              break;
            }
            const isFullUsed =
              rOff === 0 && cOff === 0 && rChunk === used.rowCount && cChunk === used.columnCount;
            const scanRange = isFullUsed
              ? used
              : used.getCell(rOff, cOff).getResizedRange(rChunk - 1, cChunk - 1);
            scanRange.load('values,formulas');
            await context.sync();
            cellsBudgetRemaining -= rChunk * cChunk;
            maxScannedRowEnd = Math.max(maxScannedRowEnd, rOff + rChunk);
            maxScannedColEnd = Math.max(maxScannedColEnd, cOff + cChunk);

            const vals = Array.isArray(scanRange.values) ? scanRange.values : [];
            const forms = Array.isArray(scanRange.formulas) ? scanRange.formulas : [];
            for (let r = 0; r < vals.length; r++) {
              const vRow = vals[r] || [];
              const fRow = forms[r] || [];
              for (let c = 0; c < vRow.length; c++) {
                const val = vRow[c];
                const form = fRow[c];
                const valHit = (searchIn === 'both' || searchIn === 'values') && isMatch(val);
                const formHit =
                  (searchIn === 'both' || searchIn === 'formulas') &&
                  typeof form === 'string' &&
                  form.startsWith('=') &&
                  isMatch(form);
                if (!valHit && !formHit) continue;
                totalMatches += 1;
                if (matches.length < maxResults) {
                  matches.push({
                    sheet: ws.name,
                    cell: `${colIndexToLetter(used.columnIndex + cOff + c)}${used.rowIndex + rOff + r + 1}`,
                    value: val,
                    formula: typeof form === 'string' && form.startsWith('=') ? form : null,
                    matchedIn: valHit && formHit ? 'both' : valHit ? 'value' : 'formula',
                  });
                } else {
                  resultsTruncated = true;
                }
              }
            }
          }
        }

        const reachedSheetEnd =
          !budgetExhausted &&
          maxScannedRowEnd >= used.rowCount &&
          maxScannedColEnd >= used.columnCount;
        const sheetComplete = reachedSheetEnd && rStart === 0 && cStart === 0;
        if (!reachedSheetEnd) allComplete = false;
        const nextRowOffset = budgetExhausted
          ? resumeRowOffset
          : maxScannedRowEnd < used.rowCount
            ? maxScannedRowEnd
            : undefined;
        const nextColOffset = budgetExhausted
          ? (resumeColOffset !== undefined && resumeColOffset > cStart ? resumeColOffset : undefined)
          : maxScannedColEnd < used.columnCount
            ? maxScannedColEnd
            : undefined;
        coverage.push({
          sheet: ws.name,
          usedRows: used.rowCount,
          usedCols: used.columnCount,
          startRowOffset: rStart,
          startColOffset: cStart,
          scannedRows: Math.max(0, maxScannedRowEnd - rStart),
          scannedCols: Math.max(0, maxScannedColEnd - cStart),
          complete: sheetComplete,
          ...(nextRowOffset !== undefined ? { nextRowOffset } : {}),
          ...(nextColOffset !== undefined ? { nextColOffset } : {}),
        });
      }

      const hasMorePages = !allComplete;
      const allCoveredFromOrigin = coverage.every((c) => c.complete);
      return {
        totalMatches,
        returnedMatches: matches.length,
        scanComplete: allCoveredFromOrigin,
        reachedSheetEnd: allComplete,
        hasMorePages,
        resultsTruncated,
        truncated: hasMorePages || resultsTruncated,
        coverage,
        matches,
      };
    });

    const summary = res.hasMorePages
      ? `仅扫描部分区域（未扫完全表）：当前范围找到 ${res.totalMatches} 个匹配，请按 coverage 翻页继续检索`
      : res.totalMatches === 0
        ? (res.scanComplete
            ? `全表检索完成，未找到匹配「${queryRaw}」的单元格`
            : `当前分页已检索至工作表末尾，未找到匹配「${queryRaw}」的单元格`)
        : `共找到 ${res.totalMatches} 个匹配单元格${res.resultsTruncated ? `（仅展示前 ${res.matches.length} 个）` : ''}`;

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary,
      output: res,
    };
  }

  private async execModifyRowsCols(call: ToolCallRequest, turnId?: string): Promise<ToolCallResult> {
    const validation = this.validateToolCall(call);
    if (!validation.ok) {
      return { callId: call.id, name: call.name, ok: false, error: validation.error };
    }
    const target = call.args.target === 'column' ? 'column' : 'row';
    const action = String(call.args.action || '');
    const rawStart = String(call.args.start ?? '').trim();
    const count = call.args.count === undefined ? 1 : Number(call.args.count);
    const sheetName = call.args.sheetName ? String(call.args.sheetName).trim() : undefined;

    const parseColZeroBased = (token: string): number => {
      if (/^[A-Za-z]{1,3}$/.test(token)) {
        return letterToColOneBased(token) - 1;
      }
      return Number(token) - 1;
    };

    const result = await Excel.run(async (context) => {
      const ws = getWorksheet(context, sheetName);
      ws.load('id,name');
      let rangeAddress: string;
      let unitAddresses: string[] = [];
      if (target === 'row') {
        const startRow = Number(rawStart);
        rangeAddress = `${startRow}:${startRow + count - 1}`;
        for (let r = startRow; r < startRow + count; r += 1) {
          unitAddresses.push(`${r}:${r}`);
        }
      } else {
        const startCol0 = parseColZeroBased(rawStart);
        rangeAddress = `${colIndexToLetter(startCol0)}:${colIndexToLetter(startCol0 + count - 1)}`;
        for (let c = startCol0; c < startCol0 + count; c += 1) {
          const letter = colIndexToLetter(c);
          unitAddresses.push(`${letter}:${letter}`);
        }
      }
      const range = ws.getRange(rangeAddress);
      await context.sync();

      const sheetId = typeof ws.id === 'string' && ws.id ? ws.id : undefined;
      const formulaErrors: Array<{ cell: string; error: string; formula: string }> = [];
      let verificationStatus: 'verified' | 'pending_verification' = 'verified';
      let verificationError: string | undefined;
      let auditScanComplete = true;

      if (action === 'insert') {
        range.insert(
          target === 'row' ? Excel.InsertShiftDirection.down : Excel.InsertShiftDirection.right,
        );
        await context.sync();
        this.pushUndo(
          {
            kind: 'non-restorable',
            opName: 'excel_modify_rows_cols',
            label: `${ws.name} 插入${target === 'row' ? '行' : '列'} ${rangeAddress}`,
            reason: '插入行列操作不可由插件自动回退，请使用 Excel 原生 Ctrl+Z',
          },
          turnId,
        );
      } else if (action === 'delete') {
        range.delete(
          target === 'row' ? Excel.DeleteShiftDirection.up : Excel.DeleteShiftDirection.left,
        );
        context.workbook.application.calculate(Excel.CalculationType.recalculate);
        await context.sync();
        this.pushUndo(
          {
            kind: 'non-restorable',
            opName: 'excel_modify_rows_cols',
            label: `${ws.name} 删除${target === 'row' ? '行' : '列'} ${rangeAddress}`,
            reason: '删除行列操作不可由插件自动恢复，请使用 Excel 原生 Ctrl+Z',
          },
          turnId,
        );
        // Post-delete formula error audit isolated from committed delete (chunked up to 250k cells)
        try {
          const used = ws.getUsedRangeOrNullObject(true);
          used.load('isNullObject,rowIndex,columnIndex,rowCount,columnCount');
          await context.sync();
          if (!used.isNullObject && used.rowCount > 0 && used.columnCount > 0) {
            const ROW_CHUNK = 500;
            const COL_CHUNK = 50;
            let budget = 250_000;
            let exhausted = false;
            for (let rOff = 0; rOff < used.rowCount && !exhausted; rOff += ROW_CHUNK) {
              const rChunk = Math.min(ROW_CHUNK, used.rowCount - rOff);
              for (let cOff = 0; cOff < used.columnCount; cOff += COL_CHUNK) {
                const cChunk = Math.min(COL_CHUNK, used.columnCount - cOff);
                if (budget <= 0) {
                  exhausted = true;
                  break;
                }
                const scan =
                  rOff === 0 && cOff === 0 && rChunk === used.rowCount && cChunk === used.columnCount
                    ? used
                    : used.getCell(rOff, cOff).getResizedRange(rChunk - 1, cChunk - 1);
                const valueTypes = await loadRangeValuesFormulasAndTypes(context, scan);
                budget -= rChunk * cChunk;
                for (let r = 0; r < scan.values.length; r++) {
                  const vr = scan.values[r] || [];
                  const fr = scan.formulas[r] || [];
                  const vtr = valueTypes?.[r];
                  for (let c = 0; c < vr.length; c++) {
                    if (isExcelErrorCell(vr[c], vtr?.[c], fr[c])) {
                      formulaErrors.push({
                        cell: `${colIndexToLetter(used.columnIndex + cOff + c)}${used.rowIndex + rOff + r + 1}`,
                        error: String(vr[c]),
                        formula: String(fr[c] ?? ''),
                      });
                    }
                  }
                }
              }
            }
            auditScanComplete = !exhausted;
          }
        } catch (auditErr) {
          verificationStatus = 'pending_verification';
          verificationError = auditErr instanceof Error ? auditErr.message : String(auditErr);
        }
      } else {
        const shouldHide = action === 'hide';
        const propName = target === 'row' ? 'rowHidden' : 'columnHidden';
        // Always probe each row/column individually in a single batched sync (count <= 100),
        // because real Excel can return either null OR the first row/column's boolean on a mixed multi-row range!
        const unitRanges = unitAddresses.map((addr) => {
          const ur = ws.getRange(addr);
          ur.load(propName);
          return { addr, ur };
        });
        await context.sync();

        const previousSegments: ExcelVisibilitySegment[] = [];
        let mixedUnknown = false;
        const unitStates: Array<{ addr: string; hidden: boolean }> = [];
        for (const item of unitRanges) {
          const v = target === 'row' ? item.ur.rowHidden : item.ur.columnHidden;
          if (typeof v !== 'boolean') {
            mixedUnknown = true;
            break;
          }
          unitStates.push({ addr: item.addr, hidden: v });
        }

        if (!mixedUnknown && unitStates.length > 0) {
          // Merge adjacent rows/columns sharing the same boolean state into contiguous segments
          let segStart = unitStates[0]!.addr.split(':')[0]!;
          let segEnd = segStart;
          let segHidden = unitStates[0]!.hidden;
          for (let i = 1; i < unitStates.length; i += 1) {
            const cur = unitStates[i]!;
            const token = cur.addr.split(':')[0]!;
            if (cur.hidden === segHidden) {
              segEnd = token;
            } else {
              previousSegments.push({ address: `${segStart}:${segEnd}`, hidden: segHidden });
              segStart = token;
              segEnd = token;
              segHidden = cur.hidden;
            }
          }
          previousSegments.push({ address: `${segStart}:${segEnd}`, hidden: segHidden });
        }

        if (target === 'row') {
          range.rowHidden = shouldHide;
        } else {
          range.columnHidden = shouldHide;
        }
        await context.sync();

        this.pushUndo(
          {
            kind: 'visibility',
            sheetName: ws.name,
            sheetId,
            address: rangeAddress,
            target,
            previousSegments,
            appliedHidden: shouldHide,
            ...(mixedUnknown ? { mixedUnknown: true } : {}),
            label: `${ws.name} 第 ${rangeAddress} ${target === 'row' ? '行' : '列'}显示状态`,
          },
          turnId,
        );
      }

      return {
        sheetName: ws.name,
        rangeAddress,
        formulaErrors: formulaErrors.slice(0, 30),
        auditScanComplete,
        verificationStatus,
        ...(verificationError ? { verificationError } : {}),
      };
    });

    const targetLabel = target === 'row' ? '行' : '列';
    const actionLabel =
      action === 'insert' ? '插入' : action === 'delete' ? '删除' : action === 'hide' ? '隐藏' : '取消隐藏';
    const errHint =
      result.verificationStatus === 'pending_verification'
        ? `（已生效，后续核验读取失败待核验：${result.verificationError}）`
        : result.formulaErrors.length > 0
          ? `（检测到 ${result.formulaErrors.length} 个公式错误${result.auditScanComplete ? '' : '，且工作表超 25 万格仅审计前段'}，请及时修复）`
          : !result.auditScanComplete
            ? '（工作表超 25 万格，建议调用 excel_scan_errors 复核剩余区域）'
            : '';
    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已在「${result.sheetName}」${actionLabel}${targetLabel} ${result.rangeAddress}${errHint}`,
      output: {
        sheetName: result.sheetName,
        target,
        action,
        rangeAddress: result.rangeAddress,
        count,
        mutationCommitted: true,
        auditScanComplete: result.auditScanComplete,
        verificationStatus: result.verificationStatus,
        ...(result.verificationError ? { verificationError: result.verificationError } : {}),
        formulaErrors: result.formulaErrors,
      },
    };
  }

  private async execSortFilter(call: ToolCallRequest, turnId?: string): Promise<ToolCallResult> {
    const mode = String(call.args.mode || '');
    if (!['sort', 'filter', 'clear_filter'].includes(mode)) {
      return { callId: call.id, name: call.name, ok: false, error: `不支持的 mode: ${mode}` };
    }
    const sheetName = call.args.sheetName ? String(call.args.sheetName) : undefined;
    const rawAddress = call.args.address ? String(call.args.address).trim() : '';
    const parsedAddr = rawAddress ? parseSheetAndRange(rawAddress) : null;
    if (parsedAddr) {
      const conflictErr = checkSheetNameConflict(sheetName, parsedAddr.sheetName);
      if (conflictErr) {
        return { callId: call.id, name: call.name, ok: false, error: conflictErr };
      }
    }
    const effectiveSheet = parsedAddr?.sheetName || sheetName;
    const effectiveRangeAddress = parsedAddr ? parsedAddr.rangeAddress : '';

    const resolveColOffset = (
      raw: unknown,
      rangeStartCol: number,
      colCount: number,
      headers: unknown[],
    ): number => {
      const token = String(raw ?? '').trim();
      if (!token) throw new Error('列标识不能为空');
      // 1. Header match first when headers are present
      if (headers.length > 0) {
        const lower = token.toLowerCase();
        const hdrIdx = headers.findIndex((h) => String(h ?? '').trim().toLowerCase() === lower);
        if (hdrIdx >= 0) return hdrIdx;
      }
      // 2. Column letter (e.g. "B", "AA") relative to rangeStartCol
      if (/^[A-Za-z]+$/.test(token)) {
        let acc = 0;
        for (const ch of token.toUpperCase()) {
          acc = acc * 26 + (ch.charCodeAt(0) - 64);
        }
        const offset = acc - 1 - rangeStartCol;
        if (offset < 0 || offset >= colCount) {
          throw new Error(`列「${token}」不在目标区域内`);
        }
        return offset;
      }
      // 3. 0-based numeric offset inside range
      const num = Math.floor(Number(token));
      if (Number.isFinite(num) && num >= 0 && num < colCount) {
        return num;
      }
      throw new Error(`无法解析列「${token}」（请传表头名、列字母或 0~${colCount - 1} 的列偏移）`);
    };

    const out = await Excel.run(async (context) => {
      const ws = getWorksheet(context, effectiveSheet);
      ws.load('name');

      if (mode === 'clear_filter') {
        if (!supportsExcelApi('1.9')) {
          throw new Error('当前 Excel 版本低于 ExcelApi 1.9，不支持 autoFilter 接口。');
        }
        ws.autoFilter.clearCriteria();
        await context.sync();
        return {
          summary: `已清除「${ws.name}」的自动筛选条件`,
          output: { sheetName: ws.name, mode },
        };
      }

      const target = effectiveRangeAddress
        ? ws.getRange(effectiveRangeAddress)
        : ws.getUsedRangeOrNullObject(true);
      target.load('isNullObject,address,columnIndex,rowCount,columnCount');
      await context.sync();
      if (target.isNullObject || target.rowCount === 0 || target.columnCount === 0) {
        throw new Error('目标区域为空，无法执行排序或筛选');
      }

      const headerRange = target.getCell(0, 0).getResizedRange(0, target.columnCount - 1);
      headerRange.load('values');
      await context.sync();
      const headers = headerRange.values[0] || [];

      if (mode === 'sort') {
        const rawSortBy = Array.isArray(call.args.sortBy) ? call.args.sortBy : [];
        if (rawSortBy.length === 0) {
          throw new Error('mode=sort 必须提供非空 sortBy 数组');
        }
        const hasHeaders = call.args.hasHeaders !== false;
        const matchCase = Boolean(call.args.matchCase);
        const method: Excel.SortMethod =
          call.args.chineseMethod === 'StrokeCount'
            ? Excel.SortMethod.strokeCount
            : Excel.SortMethod.pinYin;

        const fields: Excel.SortField[] = rawSortBy.map((item) => {
          const entry = item as { column?: unknown; ascending?: boolean };
          return {
            key: resolveColOffset(
              entry.column,
              target.columnIndex,
              target.columnCount,
              hasHeaders ? headers : [],
            ),
            ascending: entry.ascending !== false,
          };
        });

        target.sort.apply(fields, matchCase, hasHeaders, Excel.SortOrientation.rows, method);
        await context.sync();
        return {
          summary: `已对 ${target.address} 按 ${fields.length} 个字段完成排序`,
          output: { sheetName: ws.name, address: target.address, mode, fields, hasHeaders },
        };
      }

      // mode === 'filter'
      if (!supportsExcelApi('1.9')) {
        throw new Error('当前 Excel 版本低于 ExcelApi 1.9，不支持 autoFilter 接口。');
      }

      const colArg = call.args.column;
      if (colArg === undefined || colArg === null || String(colArg).trim() === '') {
        ws.autoFilter.apply(target);
        await context.sync();
        return {
          summary: `已在 ${target.address} 启用自动筛选下拉按钮`,
          output: { sheetName: ws.name, address: target.address, mode },
        };
      }

      const colOffset = resolveColOffset(colArg, target.columnIndex, target.columnCount, headers);
      let criteria: Excel.FilterCriteria;
      if (Array.isArray(call.args.filterValues) && call.args.filterValues.length > 0) {
        criteria = {
          filterOn: Excel.FilterOn.values,
          values: call.args.filterValues.map((v) => String(v)),
        };
      } else if (typeof call.args.topItems === 'number' && call.args.topItems > 0) {
        criteria = {
          filterOn: Excel.FilterOn.topItems,
          criterion1: String(Math.floor(call.args.topItems)),
        };
      } else if (typeof call.args.criterion1 === 'string' && call.args.criterion1.trim()) {
        const crit1 = call.args.criterion1.trim();
        const crit2 =
          typeof call.args.criterion2 === 'string' && call.args.criterion2.trim()
            ? call.args.criterion2.trim()
            : undefined;
        criteria = {
          filterOn: Excel.FilterOn.custom,
          criterion1: crit1,
          ...(crit2
            ? {
                criterion2: crit2,
                operator:
                  call.args.operator === 'Or'
                    ? Excel.FilterOperator.or
                    : Excel.FilterOperator.and,
              }
            : {}),
        };
      } else {
        throw new Error('指定 column 后，请提供 filterValues、topItems 或 criterion1 中的至少一项');
      }

      ws.autoFilter.apply(target, colOffset, criteria);
      await context.sync();
      return {
        summary: `已在 ${target.address} 对第 ${colOffset + 1} 列应用自动筛选`,
        output: {
          sheetName: ws.name,
          address: target.address,
          mode,
          columnIndex: colOffset,
          criteria,
        },
      };
    });

    this.pushUndo(
      {
        kind: 'non-restorable',
        opName: 'excel_sort_filter',
        label: out.summary,
        reason: '排序与自动筛选操作不可由插件自动撤销，请使用 Excel 原生 Ctrl+Z',
      },
      turnId,
    );

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: out.summary,
      output: out.output,
    };
  }

  private async execCropImage(call: ToolCallRequest, turnId?: string): Promise<ToolCallResult> {
    const fileName = getOfficeDocumentFileName();
    let sheetName =
      typeof call.args.sheetName === 'string' && call.args.sheetName.trim()
        ? call.args.sheetName.trim()
        : undefined;
    let shapeId =
      typeof call.args.shapeId === 'string' && call.args.shapeId.trim()
        ? call.args.shapeId.trim()
        : undefined;
    let shapeName =
      typeof call.args.shapeName === 'string' && call.args.shapeName.trim()
        ? call.args.shapeName.trim()
        : undefined;
    const mode = call.args.mode === 'manual' ? 'manual' : 'auto';
    const paddingPt =
      typeof call.args.paddingPt === 'number' && Number.isFinite(call.args.paddingPt)
        ? call.args.paddingPt
        : 6;
    const tolerance =
      typeof call.args.tolerance === 'number' && Number.isFinite(call.args.tolerance)
        ? call.args.tolerance
        : 18;
    const bgColor =
      typeof call.args.bgColor === 'string' && call.args.bgColor.trim()
        ? call.args.bgColor.trim()
        : undefined;

    let widthPt = 0;
    let heightPt = 0;
    if (!shapeId && !shapeName) {
      const visual = await inspectOfficeVisualSelectionApi({ host: 'excel', fileName });
      if (!visual) {
        return {
          callId: call.id,
          name: call.name,
          ok: false,
          error: '未检测到选中的 Excel 图片，请先选中图片或传入 sheetName + shapeId / shapeName。',
        };
      }
      sheetName = sheetName || visual.sheetName;
      shapeId = visual.shapeId;
      shapeName = visual.shapeName;
      widthPt = visual.widthPt || 0;
      heightPt = visual.heightPt || 0;
    } else {
      if (!sheetName && typeof Excel !== 'undefined' && Excel?.run) {
        try {
          sheetName = await Excel.run(async (context) => {
            const ws = context.workbook.worksheets.getActiveWorksheet();
            ws.load('name');
            await context.sync();
            return ws.name;
          });
        } catch {
          // ignore if active worksheet lookup fails
        }
      }
      if (mode === 'auto') {
        try {
          const probe = await cropOfficeImageComApi({
            host: 'excel',
            fileName,
            sheetName,
            shapeId,
            shapeName,
            dryRun: true,
          });
          if (probe.ok && probe.previousCrop) {
            widthPt = probe.previousCrop.shapeWidth || 0;
            heightPt = probe.previousCrop.shapeHeight || 0;
          }
        } catch {
          // fall back to 0 if dryRun probe unavailable
        }
      }
    }

    let crop: { left: number; top: number; right: number; bottom: number };
    let detectedBg: string | undefined;

    if (mode === 'manual') {
      const clamp = (v: unknown) => {
        const n = Number(v ?? 0);
        return Number.isFinite(n) ? Math.max(0, Math.min(0.49, n)) : 0;
      };
      crop = {
        left: clamp(call.args.cropLeft),
        top: clamp(call.args.cropTop),
        right: clamp(call.args.cropRight),
        bottom: clamp(call.args.cropBottom),
      };
      if (crop.left + crop.right >= 0.95 || crop.top + crop.bottom >= 0.95) {
        return { callId: call.id, name: call.name, ok: false, error: '相对两边裁剪之和须小于 0.95。' };
      }
    } else {
      let scanImg: { mimeType: string; dataBase64: string } | null = null;
      try {
        const base64File = await readCurrentOfficeFileBase64();
        if (base64File) {
          const extracted = await extractOfficeVisualImageApi({
            host: 'excel',
            base64File,
            sheetName,
            shapeId,
            shapeName,
          });
          if (extracted?.dataBase64) {
            if (extracted.crop) {
              scanImg = await cropImageRegionToPng(
                stripDataUrlPrefix(extracted.dataBase64),
                extracted.mimeType,
                extracted.crop,
                0,
                1600,
              );
            } else {
              scanImg = {
                mimeType: extracted.mimeType,
                dataBase64: stripDataUrlPrefix(extracted.dataBase64),
              };
            }
          }
        }
      } catch {
        scanImg = null;
      }

      if (!scanImg) {
        const captured = await this.captureSelectionImages({
          source: encodeExcelVisualSource(sheetName || '', shapeId || shapeName || ''),
          label: [sheetName || '', '图片', shapeName || shapeId || ''].filter(Boolean).join(' · '),
          text: shapeName || '图片',
          kind: 'visual',
        });
        if (captured[0]?.dataBase64) {
          scanImg = { mimeType: captured[0].mimeType, dataBase64: captured[0].dataBase64 };
        }
      }

      if (!scanImg) {
        return {
          callId: call.id,
          name: call.name,
          ok: false,
          error: '未能读取目标 Excel 图片像素，请改用 mode: "manual" 指定四边比例。',
        };
      }

      const detected = await detectBlankBorderTrim(scanImg.dataBase64, scanImg.mimeType, {
        shapeWidthPt: widthPt,
        shapeHeightPt: heightPt,
        paddingPt,
        tolerance,
        bgColor,
      });
      if (!detected.ok) {
        return { callId: call.id, name: call.name, ok: false, error: detected.reason };
      }
      crop = detected.crop;
      detectedBg = detected.detectedBg;
      if (crop.left < 0.005 && crop.top < 0.005 && crop.right < 0.005 && crop.bottom < 0.005) {
        return {
          callId: call.id,
          name: call.name,
          ok: true,
          summary: `目标图片四周无明显空白边框（检测背景：${detectedBg}），未做裁剪。`,
          output: { crop, detectedBg, unchanged: true },
        };
      }
    }

    const res = await cropOfficeImageComApi({
      host: 'excel',
      fileName,
      sheetName,
      shapeId,
      shapeName,
      crop,
    });
    if (!res.ok || !res.previousCrop) {
      return {
        callId: call.id,
        name: call.name,
        ok: false,
        error: `Excel 无损 COM 裁剪失败：${res.error || '未知错误'}`,
      };
    }

    const label = `裁剪 Excel 图片 (${res.shapeName || shapeName || shapeId})`;
    this.pushUndo(
      {
        kind: 'crop-com',
        sheetName,
        shapeId: res.shapeId || shapeId,
        shapeName: res.shapeName || shapeName,
        fileName,
        previousCrop: res.previousCrop,
        label,
      },
      turnId,
    );

    const pct = (v: number) => `${(v * 100).toFixed(1)}%`;
    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已无损裁剪 Excel 图片（左 ${pct(crop.left)}、上 ${pct(crop.top)}、右 ${pct(crop.right)}、下 ${pct(crop.bottom)}${detectedBg ? `，背景 ${detectedBg}` : ''}）`,
      output: {
        method: 'com-lossless',
        sheetName,
        shapeId: res.shapeId,
        shapeName: res.shapeName,
        crop,
        detectedBg,
        previousCrop: res.previousCrop,
        appliedCrop: res.appliedCrop,
      },
    };
  }
}
