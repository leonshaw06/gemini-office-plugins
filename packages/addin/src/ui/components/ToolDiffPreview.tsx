import React from 'react';
import type { ToolCallRequest } from '@gemini-office/shared';

interface ToolDiffPreviewProps {
  request: ToolCallRequest;
}

const Badge: React.FC<{ tone: 'slate' | 'emerald' | 'rose' | 'blue' | 'amber'; children: React.ReactNode }> = ({
  tone,
  children,
}) => {
  const cls =
    tone === 'emerald'
      ? 'bg-emerald-100 text-emerald-900 border-emerald-200'
      : tone === 'rose'
        ? 'bg-rose-100 text-rose-900 border-rose-200'
        : tone === 'blue'
          ? 'bg-blue-100 text-blue-900 border-blue-200'
          : tone === 'amber'
            ? 'bg-amber-100 text-amber-900 border-amber-200'
            : 'bg-slate-100 text-slate-800 border-slate-200';
  return (
    <span className={`inline-flex items-center px-1.5 py-0.5 rounded border text-[11px] font-medium ${cls}`}>
      {children}
    </span>
  );
};

export const ToolDiffPreview: React.FC<ToolDiffPreviewProps> = ({ request }) => {
  const a = request.args || {};

  if (request.name === 'word_propose_edit') {
    const op = String(a.operation || '');
    const oldText = typeof a.searchText === 'string' ? a.searchText : '';
    const newText = typeof a.newText === 'string' ? a.newText : '';
    const tracked = a.trackChanges !== false;
    return (
      <div className="space-y-1.5 text-[12px]">
        <div className="flex flex-wrap items-center gap-1">
          <Badge tone={tracked ? 'amber' : 'slate'}>{tracked ? '修订红线' : '直接修改'}</Badge>
          {a.paragraphIndex !== undefined && (
            <Badge tone="slate">第 {Number(a.paragraphIndex) + 1} 段</Badge>
          )}
          <Badge tone="blue">{op}</Badge>
        </div>
        {oldText && (
          <div className="rounded bg-rose-50 border border-rose-200 px-2 py-1 text-rose-900 line-through whitespace-pre-wrap break-words max-h-24 overflow-y-auto">
            {oldText}
          </div>
        )}
        {newText && (
          <div className="rounded bg-emerald-50 border border-emerald-200 px-2 py-1 text-emerald-950 whitespace-pre-wrap break-words max-h-28 overflow-y-auto">
            {newText}
          </div>
        )}
      </div>
    );
  }

  if (request.name === 'word_edit_table') {
    const action = String(a.action || '');
    const tableNum = Number(a.tableIndex ?? 0) + 1;
    const isAdd = action.startsWith('add_');
    const isDel = action.startsWith('delete_');
    const cells = Array.isArray(a.cells)
      ? (a.cells as Array<{ row?: number; col?: number; text?: unknown }>).slice(0, 12)
      : [];
    return (
      <div className="space-y-1.5 text-[12px]">
        <div className="flex flex-wrap items-center gap-1">
          <Badge tone="slate">表 {tableNum}</Badge>
          <Badge tone={isAdd ? 'emerald' : isDel ? 'rose' : 'blue'}>{action}</Badge>
          {isAdd && (
            <Badge tone="emerald">
              + {Number(a.count ?? 1)} {action === 'add_rows' ? '行' : '列'}（{a.location === 'start' ? '开头' : '末尾'}）
            </Badge>
          )}
          {isDel && (
            <Badge tone="rose">
              - {Number(a.count ?? 1)} {action === 'delete_rows' ? '行' : '列'}（自第 {Number(a.startIndex ?? 0) + 1} 起）
            </Badge>
          )}
        </div>
        {action === 'set_cells' && cells.length > 0 && (
          <div className="border border-slate-200 rounded overflow-hidden">
            <table className="w-full text-[11.5px] border-collapse">
              <thead className="bg-slate-100 text-slate-700">
                <tr>
                  <th className="px-1.5 py-0.5 text-left font-medium border-b border-slate-200">位置</th>
                  <th className="px-1.5 py-0.5 text-left font-medium border-b border-slate-200">新内容</th>
                </tr>
              </thead>
              <tbody>
                {cells.map((c, idx) => (
                  <tr key={idx} className="bg-emerald-50/40">
                    <td className="px-1.5 py-0.5 border-b border-slate-100 font-mono text-slate-600 whitespace-nowrap">
                      R{Number(c.row ?? 0) + 1}C{Number(c.col ?? 0) + 1}
                    </td>
                    <td className="px-1.5 py-0.5 border-b border-slate-100 text-emerald-950 break-words">
                      {String(c.text ?? '')}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>
    );
  }

  if (request.name === 'excel_write_range' && Array.isArray(a.data)) {
    const matrix = (a.data as unknown[][]).slice(0, 8).map((row) =>
      Array.isArray(row) ? row.slice(0, 6) : [row],
    );
    const totalRows = a.data.length;
    const totalCols = Array.isArray(a.data[0]) ? a.data[0].length : 0;
    return (
      <div className="space-y-1 text-[11.5px]">
        <div className="flex flex-wrap items-center gap-1">
          <Badge tone="blue">
            {a.sheetName ? `${String(a.sheetName)}!` : ''}
            {String(a.startCell || 'A1')}
          </Badge>
          <Badge tone="slate">
            {totalRows}×{totalCols}
          </Badge>
          {typeof a.numberFormat === 'string' && a.numberFormat && (
            <Badge tone="slate">{a.numberFormat}</Badge>
          )}
        </div>
        <div className="overflow-x-auto rounded border border-slate-200 bg-white">
          <table className="w-full border-collapse">
            <tbody>
              {matrix.map((row, ri) => (
                <tr key={ri} className={ri === 0 ? 'bg-slate-50 font-medium' : ''}>
                  {row.map((cell, ci) => {
                    const text = String(cell ?? '');
                    const isFormula = text.startsWith('=');
                    return (
                      <td
                        key={ci}
                        className={`px-1.5 py-0.5 border border-slate-100 whitespace-nowrap max-w-[120px] truncate ${
                          isFormula ? 'font-mono text-blue-700 bg-blue-50/50' : 'text-slate-900'
                        }`}
                        title={text}
                      >
                        {text || ' '}
                      </td>
                    );
                  })}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        {(totalRows > 8 || totalCols > 6) && (
          <div className="text-[11px] text-slate-500">
            仅预览前 {matrix.length}×{matrix[0]?.length ?? 0}（共 {totalRows}×{totalCols}）
          </div>
        )}
      </div>
    );
  }

  if (request.name === 'excel_modify_rows_cols') {
    const isRow = a.target !== 'column';
    const action = String(a.action || '');
    const tone = action === 'insert' ? 'emerald' : action === 'delete' ? 'rose' : 'amber';
    const sign = action === 'insert' ? '+' : action === 'delete' ? '-' : '•';
    return (
      <div className="flex flex-wrap items-center gap-1 text-[12px]">
        {Boolean(a.sheetName) && <Badge tone="slate">{String(a.sheetName)}</Badge>}
        <Badge tone={tone}>
          {sign} {action} {Number(a.count ?? 1)} {isRow ? '行' : '列'} @ {String(a.start || '')}
        </Badge>
      </div>
    );
  }

  if (request.name === 'excel_sort_filter') {
    const mode = String(a.mode || '');
    return (
      <div className="flex flex-wrap items-center gap-1 text-[12px]">
        {Boolean(a.sheetName) && <Badge tone="slate">{String(a.sheetName)}</Badge>}
        <Badge tone="blue">{mode}</Badge>
        {Boolean(a.address) && <Badge tone="slate">{String(a.address)}</Badge>}
        {mode === 'sort' &&
          Array.isArray(a.sortBy) &&
          a.sortBy.map((s, i) => {
            const entry = s as { column?: unknown; ascending?: boolean };
            return (
              <Badge key={i} tone="emerald">
                {String(entry.column || '')} {entry.ascending === false ? '↓' : '↑'}
              </Badge>
            );
          })}
        {mode === 'filter' && a.column !== undefined && (
          <Badge tone="amber">列: {String(a.column)}</Badge>
        )}
        {typeof a.topItems === 'number' && <Badge tone="amber">Top {a.topItems}</Badge>}
        {typeof a.criterion1 === 'string' && a.criterion1 && (
          <Badge tone="amber">{a.criterion1}</Badge>
        )}
      </div>
    );
  }

  if (request.name === 'ppt_update_shape_text') {
    return (
      <div className="space-y-1 text-[12px]">
        <div className="flex flex-wrap items-center gap-1">
          <Badge tone="slate">第 {String(a.slideIndex ?? '?')} 页</Badge>
          <Badge tone="blue">shape {String(a.shapeId || '')}</Badge>
          {typeof a.fontName === 'string' && a.fontName && <Badge tone="slate">{a.fontName}</Badge>}
          {typeof a.fontSize === 'number' && <Badge tone="slate">{a.fontSize}pt</Badge>}
        </div>
        {typeof a.text === 'string' && (
          <div className="rounded bg-emerald-50 border border-emerald-200 px-2 py-1 text-emerald-950 whitespace-pre-wrap break-words max-h-24 overflow-y-auto">
            {a.text}
          </div>
        )}
      </div>
    );
  }

  if (request.name === 'ppt_move_resize_shape') {
    const chips: string[] = [];
    if (typeof a.left === 'number') chips.push(`left→${a.left}`);
    if (typeof a.top === 'number') chips.push(`top→${a.top}`);
    if (typeof a.width === 'number') chips.push(`w→${a.width}`);
    if (typeof a.height === 'number') chips.push(`h→${a.height}`);
    return (
      <div className="flex flex-wrap items-center gap-1 text-[12px]">
        <Badge tone="slate">第 {String(a.slideIndex || '当前')} 页</Badge>
        <Badge tone="blue">shape {String(a.shapeId || '')}</Badge>
        {chips.map((c) => (
          <Badge key={c} tone="emerald">
            {c}
          </Badge>
        ))}
        {typeof a.zOrder === 'string' && a.zOrder && (
          <Badge tone="amber">zOrder: {a.zOrder}</Badge>
        )}
      </div>
    );
  }

  if (request.name === 'ppt_set_notes') {
    return (
      <div className="space-y-1 text-[12px]">
        <div className="flex flex-wrap items-center gap-1">
          <Badge tone="slate">第 {String(a.slideIndex || '当前')} 页</Badge>
          <Badge tone={a.mode === 'append' ? 'emerald' : 'amber'}>
            {a.mode === 'append' ? '追加备注' : '覆盖备注'}
          </Badge>
        </div>
        <div className="rounded bg-slate-50 border border-slate-200 px-2 py-1 text-slate-900 whitespace-pre-wrap break-words max-h-24 overflow-y-auto">
          {String(a.notes ?? '') || '（清空备注）'}
        </div>
      </div>
    );
  }

  if (request.name === 'ppt_insert_image' || request.name === 'word_insert_image') {
    return (
      <div className="space-y-1 text-[12px]">
        <div className="flex flex-wrap items-center gap-1">
          <Badge tone="blue">{request.name === 'ppt_insert_image' ? 'PPT 插图' : 'Word 插图'}</Badge>
          {typeof a.caption === 'string' && a.caption && <Badge tone="slate">图注：{a.caption}</Badge>}
          {typeof a.location === 'string' && <Badge tone="slate">{a.location}</Badge>}
        </div>
        {typeof a.prompt === 'string' && a.prompt && (
          <div className="rounded bg-blue-50/70 border border-blue-200 px-2 py-1 text-slate-900 break-words">
            {a.prompt}
          </div>
        )}
      </div>
    );
  }

  if (request.name === 'ppt_insert_diagram' || request.name === 'word_insert_diagram') {
    const fmt = a.format === 'svg' ? 'SVG' : 'Mermaid';
    return (
      <div className="space-y-1 text-[12px]">
        <div className="flex flex-wrap items-center gap-1">
          <Badge tone="blue">{fmt} 图表</Badge>
          {typeof a.theme === 'string' && a.theme && <Badge tone="slate">{a.theme}</Badge>}
          {typeof a.caption === 'string' && a.caption && <Badge tone="slate">图注：{a.caption}</Badge>}
        </div>
        {typeof a.code === 'string' && a.code && (
          <pre className="text-[11px] bg-slate-900 text-slate-100 px-2 py-1.5 rounded overflow-x-auto max-h-28">
            {a.code.slice(0, 600)}
          </pre>
        )}
      </div>
    );
  }

  if (request.name === 'python_exec') {
    const inputs = Array.isArray(a.inputs)
      ? (a.inputs as Array<{ name?: unknown }>).map((f) => String(f?.name || '')).filter(Boolean)
      : [];
    return (
      <div className="space-y-1 text-[12px]">
        <div className="flex flex-wrap items-center gap-1">
          <Badge tone="amber">Python 沙盒</Badge>
          {typeof a.timeoutSec === 'number' && <Badge tone="slate">超时 {a.timeoutSec}s</Badge>}
          {inputs.length > 0 && (
            <Badge tone="blue">输入：{inputs.join(', ').slice(0, 60)}</Badge>
          )}
        </div>
        {typeof a.code === 'string' && a.code && (
          <pre className="text-[11px] bg-slate-900 text-slate-100 px-2 py-1.5 rounded overflow-x-auto max-h-36">
            {a.code.slice(0, 800)}
          </pre>
        )}
      </div>
    );
  }

  if (request.name.startsWith('mcp__')) {
    const hasArgs = Object.keys(a).length > 0;
    return (
      <div className="space-y-1 text-[12px]">
        <div className="flex flex-wrap items-center gap-1">
          <Badge tone="blue">MCP 工具</Badge>
          <Badge tone="slate">{request.name}</Badge>
        </div>
        {hasArgs && (
          <pre className="text-[11px] bg-slate-50 border border-slate-200 text-slate-800 px-2 py-1 rounded overflow-x-auto max-h-24">
            {JSON.stringify(a, null, 2).slice(0, 500)}
          </pre>
        )}
      </div>
    );
  }

  return null;
};
