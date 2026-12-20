import type {
  CitationTarget,
  ToolCallRequest,
  ToolCallResult,
  ToolDefinition,
} from '@gemini-office/shared';
import {
  getOfficeDocumentFileName,
  subscribeOfficeSelectionChanged,
  type HostAdapter,
  type HostContextSnapshot,
  type SelectionQuote,
  type UndoCapability,
} from '../../core/hostAdapter';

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

function parseSheetAndRange(address: string): { sheetName?: string; rangeAddress: string } {
  const bangIdx = address.lastIndexOf('!');
  if (bangIdx < 0) {
    return { rangeAddress: address.trim() };
  }
  let sheetPart = address.slice(0, bangIdx).trim();
  if (sheetPart.startsWith("'") && sheetPart.endsWith("'")) {
    sheetPart = sheetPart.slice(1, -1).replace(/''/g, "'");
  }
  return {
    sheetName: sheetPart || undefined,
    rangeAddress: address.slice(bangIdx + 1).trim(),
  };
}

function getWorksheet(context: Excel.RequestContext, sheetName?: string): Excel.Worksheet {
  return sheetName
    ? context.workbook.worksheets.getItem(sheetName)
    : context.workbook.worksheets.getActiveWorksheet();
}

interface ExcelUndoSnapshot {
  sheetName: string;
  address: string;
  previousFormulas: unknown[][];
  label: string;
}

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
      '读取指定工作表和单元格区域的 values（计算后数值）、formulas（原始公式）与 numberFormat。支持分页控制最大行数，避免大表爆上下文。',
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
          description: '可选：A1 区域地址如 "A1:H40"；省略则读取当前选区或 UsedRange 前 60 行',
        },
        maxRows: {
          type: 'integer',
          description: '最多返回行数（默认 80，上限 200）',
        },
      },
    },
  },
  {
    name: 'excel_scan_errors',
    description:
      '扫描指定工作表或全部工作表中的公式错误值（#REF!、#DIV/0!、#VALUE!、#NAME?、#N/A、#NUM!、#SPILL!），返回出错单元格坐标与对应公式。',
    category: 'read',
    host: 'excel',
    parameters: {
      type: 'object',
      properties: {
        sheetName: {
          type: 'string',
          description: '可选：只扫描指定工作表；省略则扫描整个工作簿全部工作表',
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
];

function coerceCellInput(raw: unknown): string | number | boolean {
  if (typeof raw === 'number' || typeof raw === 'boolean') return raw;
  const s = String(raw ?? '');
  if (s.startsWith('=')) return s; // Excel formula
  if (s.trim() !== '' && /^-?\d+(\.\d+)?$/.test(s.trim())) {
    const num = Number(s.trim());
    if (Number.isSafeInteger(num) || (!Number.isNaN(num) && s.trim().length <= 15)) {
      return num;
    }
  }
  return s;
}

export class ExcelHostAdapter implements HostAdapter {
  readonly host = 'excel' as const;
  readonly displayName = 'Excel';

  private undoStack: ExcelUndoSnapshot[] = [];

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
    return top ? { canUndo: true, label: `回退 ${top.label}` } : { canUndo: false };
  }

  async undoLastMutation(): Promise<{ ok: boolean; message: string }> {
    const snap = this.undoStack.pop();
    if (!snap) {
      return { ok: false, message: '暂无可回退的 AI 写入记录' };
    }
    try {
      await Excel.run(async (context) => {
        const ws = context.workbook.worksheets.getItem(snap.sheetName);
        const range = ws.getRange(snap.address);
        range.formulas = snap.previousFormulas;
        await context.sync();
      });
      return { ok: true, message: `已回退 ${snap.sheetName}!${snap.address} 到修改前状态` };
    } catch (err) {
      return {
        ok: false,
        message: `回退失败：${err instanceof Error ? err.message : String(err)}`,
      };
    }
  }

  async getLiveSelection(): Promise<SelectionQuote | null> {
    return Excel.run(async (context) => {
      const selection = context.workbook.getSelectedRange();
      selection.load('address,rowCount,columnCount');
      await context.sync();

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

      const fileName = getOfficeDocumentFileName();
      const sizeNote = cellTotal > 1 ? ` (${rowCount}×${colCount})` : '';
      const labelParts = [`${selAddr}${sizeNote}`];
      if (fileName) {
        labelParts.push(fileName);
      }

      return {
        source: selAddr,
        label: labelParts.join(' · '),
        text: `${body}${truncatedNote}`,
      };
    });
  }

  subscribeSelectionChanged(onChange: () => void): () => void {
    return subscribeOfficeSelectionChanged(onChange);
  }

  async getContextSnapshot(): Promise<HostContextSnapshot> {
    return Excel.run(async (context) => {
      const sheets = context.workbook.worksheets;
      const activeSheet = sheets.getActiveWorksheet();
      const selection = context.workbook.getSelectedRange();

      sheets.load('items/name');
      activeSheet.load('name');
      selection.load('address,rowCount,columnCount,values,formulas');
      await context.sync();

      const sheetNames = sheets.items.map((s) => s.name);
      const selAddr = selection.address;
      const rowCount = selection.rowCount;
      const colCount = selection.columnCount;
      const cellTotal = rowCount * colCount;

      const previewRows = selection.values.slice(0, 15).map((r) => r.slice(0, 10));
      const selectionMd =
        cellTotal > 1 || String(previewRows[0]?.[0] ?? '').trim() !== ''
          ? formatMatrixAsMarkdown(previewRows, 15, 10)
          : '';

      const promptLines = [
        `- 工作簿包含 ${sheetNames.length} 个工作表：${sheetNames.join('、')}`,
        `- 当前激活工作表：${activeSheet.name}`,
        `- 当前选中区域：${selAddr}（${rowCount} 行 × ${colCount} 列）`,
      ];

      if (selectionMd) {
        promptLines.push(`- 当前选区内容预览：\n${selectionMd}`);
      }

      return {
        badge: `${activeSheet.name} · 选区 ${selAddr.replace(/^[^!]+!/, '')} (${rowCount}×${colCount})`,
        promptContext: promptLines.join('\n'),
        selectionText: selectionMd ? `来源: ${selAddr}\n\n${selectionMd}` : undefined,
      };
    });
  }

  getSystemPromptAddon(): string {
    return [
      '你是 Excel 财务建模、数据分析与公式审计专家（对标 Claude for Excel 体验）：',
      '1. **先读结构再行动**：复杂多 Sheet 工作簿先调 `excel_get_workbook_overview`，再按需用 `excel_read_range` 读取必要区域，绝不凭空编造数据。',
      '2. **公式优先（严禁硬编码计算结果）**：合计、均值、同比/环比、占比、查找匹配一律写入标准英文 Excel 公式（如 `=SUM(...)`、`=SUMIFS(...)`、`=XLOOKUP(...)`、`=IFERROR(...)`），保留动态联动。',
      '3. **报错自修复闭环**：每次调用 `excel_write_range` 后检查返回的 `formulaErrors`，只要出现 `#REF!` / `#DIV/0!` / `#NAME?` / `#VALUE!` / `#N/A` 必须立即查明并修复，直到零错误再向用户汇报。',
      '4. **可点击单元格引用**：引用关键数据或问题单元格时务必使用 `[[excel:SheetName!A1:D10]]` 或 `[[excel:SheetName!B4|标签]]`。',
    ].join('\n');
  }

  getTools(): ToolDefinition[] {
    return EXCEL_TOOLS;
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
      default:
        return call.name;
    }
  }

  async executeTool(call: ToolCallRequest): Promise<ToolCallResult> {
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
          return await this.execWriteRange(call);
        case 'excel_format_range':
          return await this.execFormatRange(call);
        case 'excel_add_conditional_format':
          return await this.execConditionalFormat(call);
        case 'excel_manage_sheet':
          return await this.execManageSheet(call);
        case 'excel_create_chart':
          return await this.execCreateChart(call);
        case 'excel_create_pivot_table':
          return await this.execCreatePivotTable(call);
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
    const sheetName = call.args.sheetName ? String(call.args.sheetName) : undefined;
    const address = call.args.address ? String(call.args.address).trim() : undefined;
    const maxRows = Math.min(200, Math.max(1, Number(call.args.maxRows ?? 80)));

    const data = await Excel.run(async (context) => {
      const ws = getWorksheet(context, sheetName);
      ws.load('name');

      let target: Excel.Range;
      if (address) {
        const parsed = parseSheetAndRange(address);
        const resolvedWs = parsed.sheetName
          ? context.workbook.worksheets.getItem(parsed.sheetName)
          : ws;
        resolvedWs.load('name');
        target = resolvedWs.getRange(parsed.rangeAddress);
      } else {
        const used = ws.getUsedRangeOrNullObject(true);
        used.load('isNullObject,rowCount,columnCount');
        await context.sync();
        if (used.isNullObject) {
          return {
            sheetName: ws.name,
            address: null,
            rowCount: 0,
            columnCount: 0,
            values: [],
            formulas: [],
          };
        }
        target = used;
      }

      target.load('address,rowCount,columnCount,rowIndex,columnIndex');
      await context.sync();

      const totalRows = target.rowCount;
      const totalCols = target.columnCount;
      const readRows = Math.min(totalRows, maxRows);
      const readCols = Math.min(totalCols, 30);

      const clipped =
        readRows < totalRows || readCols < totalCols
          ? target.getCell(0, 0).getResizedRange(readRows - 1, readCols - 1)
          : target;
      clipped.load('address,values,formulas,numberFormat');
      await context.sync();

      const formulaCells: Array<{ cell: string; formula: string; value: unknown }> = [];
      for (let r = 0; r < clipped.formulas.length; r++) {
        const fRow = clipped.formulas[r] || [];
        const vRow = clipped.values[r] || [];
        for (let c = 0; c < fRow.length; c++) {
          const f = fRow[c];
          if (typeof f === 'string' && f.startsWith('=')) {
            const addr = `${colIndexToLetter(target.columnIndex + c)}${target.rowIndex + r + 1}`;
            formulaCells.push({ cell: addr, formula: f, value: vRow[c] });
          }
        }
      }

      return {
        sheetName: ws.name,
        address: clipped.address,
        totalRows,
        totalCols,
        returnedRows: readRows,
        returnedCols: readCols,
        truncated: readRows < totalRows || readCols < totalCols,
        values: clipped.values,
        formulaCount: formulaCells.length,
        formulasSample: formulaCells.slice(0, 80),
      };
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: data.address
        ? `已读 ${data.address}（${data.returnedRows ?? 0}×${data.returnedCols ?? 0}，含 ${data.formulaCount ?? 0} 个公式）`
        : `${data.sheetName} 为空工作表`,
      output: data,
    };
  }

  private async execScanErrors(call: ToolCallRequest): Promise<ToolCallResult> {
    const targetSheet = call.args.sheetName ? String(call.args.sheetName) : undefined;

    const errors = await Excel.run(async (context) => {
      const sheets = context.workbook.worksheets;
      sheets.load('items/name');
      await context.sync();

      const targets = targetSheet
        ? sheets.items.filter((s) => s.name === targetSheet)
        : sheets.items;

      const found: Array<{
        sheet: string;
        cell: string;
        error: string;
        formula: string;
      }> = [];

      for (const ws of targets) {
        const used = ws.getUsedRangeOrNullObject(true);
        used.load('isNullObject,rowIndex,columnIndex,rowCount,columnCount');
        await context.sync();
        if (used.isNullObject) continue;

        const rCount = Math.min(used.rowCount, 500);
        const cCount = Math.min(used.columnCount, 50);
        const scanRange =
          rCount < used.rowCount || cCount < used.columnCount
            ? used.getCell(0, 0).getResizedRange(rCount - 1, cCount - 1)
            : used;
        scanRange.load('values,formulas');
        await context.sync();

        for (let r = 0; r < scanRange.values.length; r++) {
          const vRow = scanRange.values[r] || [];
          const fRow = scanRange.formulas[r] || [];
          for (let c = 0; c < vRow.length; c++) {
            const v = vRow[c];
            if (isExcelErrorValue(v)) {
              const cell = `${colIndexToLetter(used.columnIndex + c)}${used.rowIndex + r + 1}`;
              found.push({
                sheet: ws.name,
                cell,
                error: String(v),
                formula: String(fRow[c] ?? ''),
              });
              if (found.length >= 100) break;
            }
          }
          if (found.length >= 100) break;
        }
      }

      return found;
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: errors.length === 0 ? '未发现任何公式错误' : `发现 ${errors.length} 处公式错误`,
      output: { errorCount: errors.length, errors },
    };
  }

  private async execTraceDependencies(call: ToolCallRequest): Promise<ToolCallResult> {
    const sheetName = call.args.sheetName ? String(call.args.sheetName) : undefined;
    const cellAddress = String(call.args.cellAddress || '').trim();
    if (!cellAddress) {
      return { callId: call.id, name: call.name, ok: false, error: 'cellAddress 不能为空' };
    }

    const data = await Excel.run(async (context) => {
      const ws = getWorksheet(context, sheetName);
      ws.load('name');
      const cell = ws.getRange(cellAddress);
      cell.load('address,values,formulas');
      await context.sync();

      let precedents: string[] = [];
      let dependents: string[] = [];

      try {
        const prec = cell.getDirectPrecedents();
        prec.areas.load('items/address');
        await context.sync();
        precedents = prec.areas.items.map((a) => a.address);
      } catch {
        // Cell has no precedents or API unavailable
      }

      try {
        const dep = cell.getDirectDependents();
        dep.areas.load('items/address');
        await context.sync();
        dependents = dep.areas.items.map((a) => a.address);
      } catch {
        // Cell has no dependents or API unavailable
      }

      return {
        address: cell.address,
        value: cell.values[0]?.[0],
        formula: cell.formulas[0]?.[0],
        precedents,
        dependents,
      };
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `前驱 ${data.precedents.length} 处 · 后继 ${data.dependents.length} 处`,
      output: data,
    };
  }

  private async execWriteRange(call: ToolCallRequest): Promise<ToolCallResult> {
    const sheetName = call.args.sheetName ? String(call.args.sheetName) : undefined;
    const startCell = String(call.args.startCell || '').trim();
    const rawData = call.args.data;
    const numberFormat = call.args.numberFormat ? String(call.args.numberFormat) : undefined;
    const autoFitColumns = call.args.autoFitColumns !== false;

    if (!startCell) {
      return { callId: call.id, name: call.name, ok: false, error: 'startCell 不能为空' };
    }
    if (!Array.isArray(rawData) || rawData.length === 0) {
      return { callId: call.id, name: call.name, ok: false, error: 'data 必须为非空二维数组' };
    }

    const rows = rawData.map((r) => (Array.isArray(r) ? r : [r]));
    const maxCols = Math.max(...rows.map((r) => r.length));
    if (maxCols === 0) {
      return { callId: call.id, name: call.name, ok: false, error: 'data 行内容为空' };
    }

    const normalizedMatrix = rows.map((r) => {
      const padded = r.map(coerceCellInput);
      while (padded.length < maxCols) padded.push('');
      return padded;
    });

    const parsedStart = parseSheetAndRange(startCell);
    const resolvedSheetName = parsedStart.sheetName || sheetName;
    const topLeftCell = parsedStart.rangeAddress.split(':')[0] || 'A1';

    const audit = await Excel.run(async (context) => {
      const ws = getWorksheet(context, resolvedSheetName);
      ws.load('name');
      const target = ws
        .getRange(topLeftCell)
        .getResizedRange(normalizedMatrix.length - 1, maxCols - 1);
      target.load('address,rowIndex,columnIndex,formulas');
      await context.sync();

      // Save undo snapshot before mutating
      const pureAddr = target.address.includes('!')
        ? target.address.split('!').slice(1).join('!')
        : target.address;
      this.undoStack.push({
        sheetName: ws.name,
        address: pureAddr,
        previousFormulas: target.formulas,
        label: `${ws.name}!${pureAddr}`,
      });
      if (this.undoStack.length > 20) this.undoStack.shift();

      target.formulas = normalizedMatrix;
      if (numberFormat) {
        target.numberFormat = [[numberFormat]];
      }
      if (autoFitColumns) {
        target.format.autofitColumns();
      }
      context.application.calculate(Excel.CalculationType.recalculate);
      await context.sync();

      // Post-write formula error audit
      target.load('values,formulas');
      await context.sync();

      const formulaErrors: Array<{ cell: string; error: string; formula: string }> = [];
      for (let r = 0; r < target.values.length; r++) {
        const vRow = target.values[r] || [];
        const fRow = target.formulas[r] || [];
        for (let c = 0; c < vRow.length; c++) {
          if (isExcelErrorValue(vRow[c])) {
            const addr = `${colIndexToLetter(target.columnIndex + c)}${target.rowIndex + r + 1}`;
            formulaErrors.push({
              cell: addr,
              error: String(vRow[c]),
              formula: String(fRow[c] ?? ''),
            });
          }
        }
      }

      return {
        sheetName: ws.name,
        writtenAddress: target.address,
        rows: normalizedMatrix.length,
        cols: maxCols,
        formulaErrors,
        evaluatedPreview: target.values.slice(0, 10),
      };
    });

    const summary =
      audit.formulaErrors.length > 0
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

  private async execFormatRange(call: ToolCallRequest): Promise<ToolCallResult> {
    const sheetName = call.args.sheetName ? String(call.args.sheetName) : undefined;
    const address = String(call.args.address || '').trim();
    if (!address) {
      return { callId: call.id, name: call.name, ok: false, error: 'address 不能为空' };
    }
    const parsed = parseSheetAndRange(address);

    await Excel.run(async (context) => {
      const ws = getWorksheet(context, parsed.sheetName || sheetName);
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
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已完成 ${address} 样式格式化`,
      output: { address },
    };
  }

  private async execConditionalFormat(call: ToolCallRequest): Promise<ToolCallResult> {
    const sheetName = call.args.sheetName ? String(call.args.sheetName) : undefined;
    const address = String(call.args.address || '').trim();
    const kind = String(call.args.kind || '');
    const parsed = parseSheetAndRange(address);

    await Excel.run(async (context) => {
      const ws = getWorksheet(context, parsed.sheetName || sheetName);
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
          formula1: String(call.args.threshold ?? 0),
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
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已添加 ${kind} 条件格式`,
      output: { address, kind },
    };
  }

  private async execManageSheet(call: ToolCallRequest): Promise<ToolCallResult> {
    const action = String(call.args.action || '');
    const sheetName = call.args.sheetName ? String(call.args.sheetName) : undefined;
    const newName = call.args.newName ? String(call.args.newName) : undefined;
    const tableRange = call.args.tableRange ? String(call.args.tableRange) : undefined;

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
      if (action === 'create_table') {
        if (!tableRange) throw new Error('create_table 必须提供 tableRange');
        const ws = getWorksheet(context, sheetName);
        const tbl = ws.tables.add(ws.getRange(tableRange), true);
        if (newName) tbl.name = newName;
        tbl.style = 'TableStyleMedium9';
        tbl.load('name');
        await context.sync();
        return { action, tableName: tbl.name, tableRange };
      }
      throw new Error(`不支持的 action: ${action}`);
    });

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已完成工作表操作 (${action})`,
      output: out,
    };
  }

  private async execCreateChart(call: ToolCallRequest): Promise<ToolCallResult> {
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

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已创建原生图表「${title || out.chartName}」`,
      output: out,
    };
  }

  private async execCreatePivotTable(call: ToolCallRequest): Promise<ToolCallResult> {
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

    const out = await Excel.run(async (context) => {
      const parsed = parseSheetAndRange(sourceAddress);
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

    return {
      callId: call.id,
      name: call.name,
      ok: true,
      summary: `已创建数据透视表「${name}」于 ${destSheetName}!${destCell}`,
      output: out,
    };
  }
}
