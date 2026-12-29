import React from 'react';
import { computeFineGrainedDiff, type ToolCallRequest } from '@gemini-office/shared';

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

const CUSTOM_PREVIEW_TOOL_NAMES = new Set([
  'word_propose_edit',
  'word_edit_table',
  'word_format_table',
  'excel_write_range',
  'excel_modify_rows_cols',
  'excel_sort_filter',
  'ppt_update_shape_text',
  'ppt_move_resize_shape',
  'ppt_set_notes',
  'ppt_insert_image',
  'word_insert_image',
  'ppt_insert_diagram',
  'word_insert_diagram',
  'pdf_add_annotations',
  'pdf_delete_annotations',
  'pdf_edit_body_text',
  'pdf_manage_pages',
  'pdf_ocr_pages',
  'pdf_form_fill',
  'pdf_redact',
  'pdf_compare',
  'pdf_translate',
  'pdf_stamp',
  'pdf_structure',
  'pdf_export',
  'pdf_review_annotations',
  'pdf_restore_snapshot',
  'pdf_insert_image',
  'python_exec',
]);

export function hasCustomToolDiffPreview(request: ToolCallRequest): boolean {
  if (request.name === 'excel_write_range') {
    return Array.isArray(request.args?.data);
  }
  return CUSTOM_PREVIEW_TOOL_NAMES.has(request.name) || request.name.startsWith('mcp__');
}

export const ToolDiffPreview: React.FC<ToolDiffPreviewProps> = ({ request }) => {
  const a = request.args || {};

  if (request.name === 'word_propose_edit') {
    const op = String(a.operation || '');
    const oldText = typeof a.searchText === 'string' ? a.searchText : '';
    const newText = typeof a.newText === 'string' ? a.newText : '';
    const tracked = a.trackChanges !== false;
    const inlineDiff =
      oldText && newText ? computeFineGrainedDiff(oldText, newText) : null;
    const showInlineDiff =
      inlineDiff !== null && !inlineDiff.unchanged && !inlineDiff.shouldUseWholeReplace;
    return (
      <div className="space-y-1.5 text-[12px]">
        <div className="flex flex-wrap items-center gap-1">
          <Badge tone={tracked ? 'amber' : 'slate'}>{tracked ? '修订红线' : '直接修改'}</Badge>
          {a.paragraphIndex !== undefined && (
            <Badge tone="slate">第 {Number(a.paragraphIndex) + 1} 段</Badge>
          )}
          <Badge tone="blue">{op}</Badge>
          {showInlineDiff && (
            <Badge tone="emerald">精准修改 {inlineDiff.hunks.length} 处</Badge>
          )}
        </div>
        {inlineDiff?.unchanged ? (
          <div className="rounded bg-slate-50 border border-slate-200 px-2 py-1 text-slate-600 whitespace-pre-wrap break-words max-h-24 overflow-y-auto">
            内容无变化
          </div>
        ) : showInlineDiff ? (
          <div className="rounded bg-slate-50 border border-slate-200 px-2 py-1.5 text-slate-800 whitespace-pre-wrap break-words max-h-36 overflow-y-auto leading-relaxed">
            {inlineDiff.segments.map((seg, idx) =>
              seg.kind === 'equal' ? (
                <React.Fragment key={idx}>{seg.text}</React.Fragment>
              ) : seg.kind === 'delete' ? (
                <del
                  key={idx}
                  className="bg-rose-100 text-rose-900 line-through decoration-rose-600 rounded-[2px] px-0.5"
                >
                  {seg.text}
                </del>
              ) : (
                <ins
                  key={idx}
                  className="bg-emerald-100 text-emerald-950 underline decoration-emerald-600 rounded-[2px] px-0.5"
                >
                  {seg.text}
                </ins>
              ),
            )}
          </div>
        ) : (
          <>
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
          </>
        )}
      </div>
    );
  }

  if (request.name === 'word_edit_table') {
    const action = String(a.action || '');
    const tableNum = Number(a.tableIndex ?? 0) + 1;
    const isAdd = action.startsWith('add_');
    const isDel = action.startsWith('delete_');
    const allCells = Array.isArray(a.cells)
      ? (a.cells as Array<{ row?: number; col?: number; text?: unknown }>)
      : [];
    const cells = allCells.slice(0, 12);
    return (
      <div className="space-y-1.5 text-[12px]">
        <div className="flex flex-wrap items-center gap-1">
          <Badge tone="slate">表 {tableNum}</Badge>
          <Badge tone={isAdd ? 'emerald' : isDel ? 'rose' : 'blue'}>{action}</Badge>
          {action === 'set_cells' && allCells.length > 0 && (
            <Badge tone="slate">共 {allCells.length} 格</Badge>
          )}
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
            {allCells.length > cells.length && (
              <div className="px-2 py-0.5 text-[11px] text-slate-500 bg-slate-50 border-t border-slate-200">
                仅显示前 {cells.length} 格，共 {allCells.length} 格（展开下方「查看原始 JSON」可查看全部）
              </div>
            )}
          </div>
        )}
      </div>
    );
  }

  if (request.name === 'word_format_table') {
    const tableLabel = a.tableIndex !== undefined ? `表 ${Number(a.tableIndex) + 1}` : '当前表';
    const afLabels: Record<string, string> = {
      fit_single_line: '智能单行自适应',
      content: '根据内容自适应',
      window: '根据窗口自适应',
      fixed: '锁定固定列宽',
      distribute: '平均分布列宽',
    };
    const colWidthsPt = Array.isArray(a.columnWidthsPt) ? (a.columnWidthsPt as number[]) : [];
    const colWidthPcts = Array.isArray(a.columnWidthPercents)
      ? (a.columnWidthPercents as number[])
      : [];
    const pad =
      a.cellPadding && typeof a.cellPadding === 'object'
        ? (a.cellPadding as { top?: number; bottom?: number; left?: number; right?: number })
        : null;
    const padParts: string[] = [];
    if (pad) {
      if (pad.left !== undefined) padParts.push(`左 ${pad.left}pt`);
      if (pad.right !== undefined) padParts.push(`右 ${pad.right}pt`);
      if (pad.top !== undefined) padParts.push(`上 ${pad.top}pt`);
      if (pad.bottom !== undefined) padParts.push(`下 ${pad.bottom}pt`);
    }
    return (
      <div className="space-y-1.5 text-[12px]">
        <div className="flex flex-wrap items-center gap-1">
          <Badge tone="slate">{tableLabel}</Badge>
          <Badge tone="emerald">原位保公式排版</Badge>
          {typeof a.autoFit === 'string' && (
            <Badge tone="blue">{afLabels[a.autoFit] || a.autoFit}</Badge>
          )}
          {typeof a.tableWidthPt === 'number' && (
            <Badge tone="slate">表宽 {a.tableWidthPt}pt</Badge>
          )}
          {typeof a.tableWidthPercent === 'number' && (
            <Badge tone="slate">表宽 {a.tableWidthPercent}%</Badge>
          )}
          {padParts.length > 0 && <Badge tone="amber">边距：{padParts.join(' / ')}</Badge>}
          {typeof a.cellSpacingPt === 'number' && (
            <Badge tone="amber">单元格间距 {a.cellSpacingPt}pt</Badge>
          )}
          {typeof a.alignment === 'string' && <Badge tone="slate">对齐 {a.alignment}</Badge>}
          {typeof a.fontSizePt === 'number' && <Badge tone="amber">字号 {a.fontSizePt}pt</Badge>}
          {Boolean(a.clearCellIndents) && <Badge tone="blue">清除单元格缩进</Badge>}
        </div>
        {colWidthsPt.length > 0 && (
          <div className="rounded bg-blue-50/60 border border-blue-200 px-2 py-1 text-[11.5px] font-mono text-slate-800">
            列宽 (pt)：{colWidthsPt.map((w, i) => `C${i + 1}=${w}`).join(' · ')}
          </div>
        )}
        {colWidthPcts.length > 0 && (
          <div className="rounded bg-blue-50/60 border border-blue-200 px-2 py-1 text-[11.5px] font-mono text-slate-800">
            列宽占比 (%)：{colWidthPcts.map((p, i) => `C${i + 1}=${p}%`).join(' · ')}
          </div>
        )}
      </div>
    );
  }

  if (request.name === 'excel_write_range' && Array.isArray(a.data)) {
    const rawRows = a.data as unknown[][];
    const rowLengths = rawRows.map((row) => (Array.isArray(row) ? row.length : 1));
    const totalRows = rawRows.length;
    const totalCols = rowLengths.length > 0 ? Math.max(...rowLengths) : 0;
    const hasJaggedRows = rowLengths.some((len) => len !== totalCols);
    const matrix = rawRows.slice(0, 8).map((row) =>
      Array.isArray(row) ? row.slice(0, 6) : [row],
    );
    const startCellStr = String(a.startCell || 'A1');
    const targetBadge =
      a.sheetName && !startCellStr.includes('!')
        ? `${String(a.sheetName)}!${startCellStr}`
        : startCellStr;
    return (
      <div className="space-y-1 text-[11.5px]">
        <div className="flex flex-wrap items-center gap-1">
          <Badge tone="blue">{targetBadge}</Badge>
          <Badge tone="slate">
            {totalRows}×{totalCols}
          </Badge>
          {hasJaggedRows && <Badge tone="rose">行长不一致（将被拦截）</Badge>}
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
          <>
            <pre className="text-[11px] bg-slate-900 text-slate-100 px-2 py-1.5 rounded overflow-x-auto max-h-28">
              {a.code.slice(0, 600)}
            </pre>
            {a.code.length > 600 && (
              <div className="text-[11px] text-amber-800">
                图表代码预览已截断（显示前 600 / 共 {a.code.length} 字符，可点击下方「查看原始 JSON」审阅完整内容）
              </div>
            )}
          </>
        )}
      </div>
    );
  }

  if (request.name === 'pdf_add_annotations') {
    const items = Array.isArray(a.annotations)
      ? (a.annotations as Array<{
          kind?: string;
          page?: number;
          searchText?: string;
          replacementText?: string;
          comment?: string;
        }>).slice(0, 8)
      : [];
    const kindLabels: Record<string, string> = {
      highlight: '高亮',
      underline: '下划线',
      squiggly: '波浪线',
      strikeout: '删除线',
      note: '便签',
      replace: '替换建议',
      freetext: '文本框',
    };
    return (
      <div className="space-y-1.5 text-[12px]">
        <div className="flex flex-wrap items-center gap-1">
          <Badge tone="amber">PDF 批注</Badge>
          <Badge tone="blue">{items.length} 条{Array.isArray(a.annotations) && a.annotations.length > 8 ? ` / 共 ${a.annotations.length} 条` : ''}</Badge>
        </div>
        <div className="space-y-1 max-h-36 overflow-y-auto">
          {items.map((it, idx) => (
            <div key={idx} className="rounded border border-slate-200 bg-slate-50 px-2 py-1 space-y-0.5">
              <div className="flex items-center gap-1">
                <Badge tone={it.kind === 'replace' ? 'rose' : 'blue'}>
                  {kindLabels[String(it.kind || '')] || String(it.kind || '批注')}
                </Badge>
                <Badge tone="slate">第 {Number(it.page || 1)} 页</Badge>
              </div>
              {it.searchText && (
                <div className={it.kind === 'replace' ? 'text-rose-800 line-through truncate' : 'text-slate-700 truncate'}>
                  {it.searchText}
                </div>
              )}
              {it.replacementText && (
                <div className="text-emerald-900 bg-emerald-50 rounded px-1 truncate">
                  → {it.replacementText}
                </div>
              )}
              {it.comment && (
                <div className="text-slate-600 break-words">{it.comment}</div>
              )}
            </div>
          ))}
        </div>
      </div>
    );
  }

  if (request.name === 'pdf_delete_annotations') {
    const ids = Array.isArray(a.annotIds) ? a.annotIds.map(String) : [];
    return (
      <div className="flex flex-wrap items-center gap-1 text-[12px]">
        <Badge tone="rose">删除 PDF 批注</Badge>
        {ids.length > 0 && <Badge tone="slate">{ids.length} 条指定 ID</Badge>}
        {typeof a.page === 'number' && <Badge tone="slate">第 {a.page} 页</Badge>}
        {typeof a.author === 'string' && a.author && <Badge tone="blue">作者：{a.author}</Badge>}
      </div>
    );
  }

  if (request.name === 'pdf_edit_body_text') {
    const edits = Array.isArray(a.edits)
      ? (a.edits as Array<{
          page?: number;
          operation?: string;
          searchText?: string;
          newText?: string;
          mode?: string;
        }>).slice(0, 6)
      : [];
    return (
      <div className="space-y-1.5 text-[12px]">
        <div className="flex flex-wrap items-center gap-1">
          <Badge tone="rose">直接修改 PDF 正文</Badge>
          <Badge tone="emerald">保底图/表格线</Badge>
          <Badge tone="slate">
            {edits.length} 处{Array.isArray(a.edits) && a.edits.length > 6 ? ` / 共 ${a.edits.length} 处` : ''}
          </Badge>
        </div>
        <div className="space-y-1.5 max-h-44 overflow-y-auto">
          {edits.map((ed, idx) => {
            const op = String(ed.operation || 'replace');
            const oldText = typeof ed.searchText === 'string' ? ed.searchText : '';
            const newText = typeof ed.newText === 'string' ? ed.newText : '';
            const inlineDiff =
              op === 'replace' && oldText && newText ? computeFineGrainedDiff(oldText, newText) : null;
            const showInlineDiff =
              inlineDiff !== null && !inlineDiff.unchanged && !inlineDiff.shouldUseWholeReplace;
            return (
              <div key={idx} className="rounded border border-slate-200 bg-slate-50 px-2 py-1 space-y-1">
                <div className="flex items-center gap-1">
                  <Badge tone="slate">第 {Number(ed.page || 1)} 页</Badge>
                  <Badge tone={op === 'delete' ? 'rose' : 'blue'}>{op}</Badge>
                  {ed.mode && ed.mode !== 'auto' && <Badge tone="slate">{ed.mode}</Badge>}
                </div>
                {showInlineDiff ? (
                  <div className="leading-relaxed break-words">
                    {inlineDiff.segments.map((seg, sIdx) =>
                      seg.kind === 'equal' ? (
                        <React.Fragment key={sIdx}>{seg.text}</React.Fragment>
                      ) : seg.kind === 'delete' ? (
                        <del key={sIdx} className="bg-rose-100 text-rose-900 line-through rounded-[2px] px-0.5">
                          {seg.text}
                        </del>
                      ) : (
                        <ins key={sIdx} className="bg-emerald-100 text-emerald-950 underline rounded-[2px] px-0.5">
                          {seg.text}
                        </ins>
                      ),
                    )}
                  </div>
                ) : (
                  <>
                    {oldText && (
                      <div className="rounded bg-rose-50 border border-rose-200 px-1.5 py-0.5 text-rose-900 line-through break-words">
                        {oldText}
                      </div>
                    )}
                    {newText && (
                      <div className="rounded bg-emerald-50 border border-emerald-200 px-1.5 py-0.5 text-emerald-950 break-words">
                        {newText}
                      </div>
                    )}
                  </>
                )}
              </div>
            );
          })}
        </div>
      </div>
    );
  }

  if (request.name === 'pdf_manage_pages') {
    const hasPages = Array.isArray(a.pages);
    const pages = hasPages ? (a.pages as unknown[]).join(', ') : '';
    const hasSrcPages = Array.isArray(a.sourcePages);
    const srcPages = hasSrcPages ? (a.sourcePages as unknown[]).join(', ') : '';
    const newOrder = Array.isArray(a.newOrder) ? a.newOrder.join(', ') : '';
    const ranges = Array.isArray(a.ranges)
      ? (a.ranges as unknown[]).map((r) => (Array.isArray(r) ? r.join('-') : String(r))).join(', ')
      : '';
    const margins =
      a.margins && typeof a.margins === 'object'
        ? (a.margins as { top?: number; right?: number; bottom?: number; left?: number })
        : null;
    const labels = Array.isArray(a.labels) ? a.labels.length : 0;
    return (
      <div className="space-y-1 text-[12px]">
        <div className="flex flex-wrap items-center gap-1">
          <Badge tone="blue">PDF 页面管理</Badge>
          <Badge tone="amber">{String(a.action || '')}</Badge>
          {hasPages && <Badge tone={pages ? 'slate' : 'rose'}>页码：{pages || '（空）'}</Badge>}
          {hasSrcPages && <Badge tone={srcPages ? 'slate' : 'rose'}>来源页：{srcPages || '（空）'}</Badge>}
          {typeof a.angle === 'number' && (
            <Badge tone={a.angle === 0 ? 'rose' : 'slate'}>{a.angle}°</Badge>
          )}
          {typeof a.afterPage === 'number' && <Badge tone="slate">位置：第 {a.afterPage} 页后</Badge>}
          {typeof a.count === 'number' && (
            <Badge tone={a.count <= 0 ? 'rose' : 'emerald'}>数量：{a.count}</Badge>
          )}
          {labels > 0 && <Badge tone="blue">标签：{labels} 条</Badge>}
          {ranges && <Badge tone="slate">拆分：{ranges}</Badge>}
        </div>
        {newOrder && (
          <div className="rounded bg-slate-50 border border-slate-200 px-2 py-0.5 text-[11.5px] font-mono text-slate-800 break-all">
            新页序：{newOrder}
          </div>
        )}
        {typeof a.sourcePath === 'string' && a.sourcePath && (
          <div className="rounded bg-slate-50 border border-slate-200 px-2 py-0.5 text-[11.5px] text-slate-700 truncate" title={a.sourcePath}>
            源文档：{a.sourcePath.split(/[/\\]/).pop()}
          </div>
        )}
        {margins && (
          <div className="rounded bg-slate-50 border border-slate-200 px-2 py-0.5 text-[11.5px] font-mono text-slate-800">
            裁边(pt)：上 {margins.top ?? 0} / 右 {margins.right ?? 0} / 下 {margins.bottom ?? 0} / 左 {margins.left ?? 0}
          </div>
        )}
        {typeof a.outputPath === 'string' && a.outputPath && (
          <div className="rounded bg-emerald-50/70 border border-emerald-200 px-2 py-0.5 text-[11.5px] text-emerald-950 truncate" title={a.outputPath}>
            输出：{a.outputPath.split(/[/\\]/).pop()}
          </div>
        )}
      </div>
    );
  }

  if (request.name === 'pdf_ocr_pages') {
    const pages = Array.isArray(a.pages) ? a.pages.join(', ') : '';
    return (
      <div className="flex flex-wrap items-center gap-1 text-[12px]">
        <Badge tone="blue">本地 Windows OCR</Badge>
        <Badge tone={a.writeTextLayer === true ? 'amber' : 'emerald'}>
          {a.writeTextLayer === true ? '写入隐藏文字层' : '仅缓存文本'}
        </Badge>
        {pages && <Badge tone="slate">页码：{pages}</Badge>}
        {typeof a.language === 'string' && a.language && <Badge tone="slate">{a.language}</Badge>}
        {typeof a.dpi === 'number' && <Badge tone="slate">{a.dpi} DPI</Badge>}
      </div>
    );
  }

  if (request.name === 'pdf_form_fill') {
    const allEntries =
      a.values && typeof a.values === 'object'
        ? Object.entries(a.values as Record<string, unknown>)
        : [];
    const entries = allEntries.slice(0, 10);
    return (
      <div className="space-y-1 text-[12px]">
        <div className="flex flex-wrap items-center gap-1">
          <Badge tone="amber">填写 PDF 表单</Badge>
          <Badge tone="blue">
            共 {allEntries.length} 项{allEntries.length > entries.length ? `（预览前 ${entries.length} 项）` : ''}
          </Badge>
        </div>
        {entries.length > 0 && (
          <div className="rounded border border-slate-200 bg-white overflow-hidden">
            <table className="w-full text-[11.5px] border-collapse">
              <tbody>
                {entries.map(([k, v]) => (
                  <tr key={k} className="border-b border-slate-100 last:border-b-0">
                    <td className="px-2 py-0.5 font-mono text-slate-600 bg-slate-50 whitespace-nowrap">{k}</td>
                    <td className="px-2 py-0.5 text-emerald-950 break-all">{String(v ?? '')}</td>
                  </tr>
                ))}
              </tbody>
            </table>
            {allEntries.length > entries.length && (
              <div className="px-2 py-0.5 text-[11px] text-amber-800 bg-amber-50/70 border-t border-amber-200">
                另有 {allEntries.length - entries.length} 项字段未展开，请点击下方「查看原始 JSON」核对全部内容
              </div>
            )}
          </div>
        )}
      </div>
    );
  }

  if (request.name === 'pdf_redact') {
    const allTargets = Array.isArray(a.targets)
      ? (a.targets as Array<{ preset?: string; searchText?: string; regex?: string; page?: number }>)
      : [];
    const targets = allTargets.slice(0, 8);
    const dryRun = a.dryRun !== false;
    return (
      <div className="space-y-1 text-[12px]">
        <div className="flex flex-wrap items-center gap-1">
          <Badge tone={dryRun ? 'blue' : a.inPlace === true ? 'rose' : 'amber'}>
            {dryRun ? '脱敏预览 (dryRun)' : a.inPlace === true ? '原地真脱敏（高危）' : '另存脱敏副本'}
          </Badge>
          <Badge tone="slate">
            共 {allTargets.length} 条规则{allTargets.length > targets.length ? `（预览前 ${targets.length} 条）` : ''}
          </Badge>
          {a.scrubMetadata === true && <Badge tone="rose">清除元数据</Badge>}
        </div>
        <div className="flex flex-wrap gap-1">
          {targets.map((t, idx) => (
            <Badge key={idx} tone="slate">
              {t.preset ? `预置:${t.preset}` : t.searchText ? `关键词:${t.searchText.slice(0, 20)}` : t.regex ? `正则:${t.regex.slice(0, 16)}` : '矩形区域'}
              {t.page ? ` (P${t.page})` : ''}
            </Badge>
          ))}
          {allTargets.length > targets.length && (
            <Badge tone="amber">另隐藏 {allTargets.length - targets.length} 条（见原始 JSON）</Badge>
          )}
        </div>
      </div>
    );
  }

  if (request.name === 'pdf_compare') {
    const otherName =
      typeof a.otherFilePath === 'string' && a.otherFilePath
        ? a.otherFilePath.split(/[/\\]/).pop()
        : '';
    return (
      <div className="space-y-1 text-[12px]">
        <div className="flex flex-wrap items-center gap-1">
          <Badge tone="blue">PDF 版本对比</Badge>
          <Badge tone={a.annotate === true ? 'amber' : 'emerald'}>
            {a.annotate === true ? '对比并写入批注' : '仅分析差异'}
          </Badge>
          {(a.startPage !== undefined || a.endPage !== undefined) && (
            <Badge tone="slate">第 {Number(a.startPage ?? 1)}–{a.endPage !== undefined ? String(a.endPage) : '末'} 页</Badge>
          )}
        </div>
        {otherName && (
          <div className="rounded bg-slate-50 border border-slate-200 px-2 py-0.5 text-[11.5px] text-slate-700 truncate" title={String(a.otherFilePath)}>
            旧版：{otherName}
          </div>
        )}
      </div>
    );
  }

  if (request.name === 'pdf_translate') {
    return (
      <div className="flex flex-wrap items-center gap-1 text-[12px]">
        <Badge tone="blue">PDF 翻译副本</Badge>
        <Badge tone="emerald">{a.mode === 'bilingual' ? '双语对照' : '译文覆盖'}</Badge>
        <Badge tone="slate">→ {String(a.targetLang || 'zh-CN')}</Badge>
        {(a.startPage !== undefined || a.endPage !== undefined) && (
          <Badge tone="slate">第 {Number(a.startPage ?? 1)}–{a.endPage !== undefined ? String(a.endPage) : '末'} 页</Badge>
        )}
      </div>
    );
  }

  if (request.name === 'pdf_stamp') {
    const kindMap: Record<string, string> = {
      header: '页眉',
      footer: '页脚',
      page_number: '页码',
      watermark: '水印',
      bates: 'Bates 编号',
    };
    return (
      <div className="space-y-1 text-[12px]">
        <div className="flex flex-wrap items-center gap-1">
          <Badge tone="amber">PDF 加盖{kindMap[String(a.kind || '')] || String(a.kind || '')}</Badge>
          {typeof a.position === 'string' && a.position && <Badge tone="slate">{a.position}</Badge>}
          {typeof a.opacity === 'number' && <Badge tone="slate">透明 {a.opacity}</Badge>}
        </div>
        {typeof a.text === 'string' && a.text && (
          <div className="rounded bg-slate-50 border border-slate-200 px-2 py-0.5 text-[11.5px] text-slate-800 break-words">
            {a.text}
          </div>
        )}
      </div>
    );
  }

  if (request.name === 'pdf_structure') {
    return (
      <div className="flex flex-wrap items-center gap-1 text-[12px]">
        <Badge tone="blue">PDF 结构管理</Badge>
        <Badge tone={a.action === 'read_links' ? 'emerald' : 'amber'}>{String(a.action || '')}</Badge>
        {Array.isArray(a.toc) && <Badge tone="slate">目录 {a.toc.length} 项</Badge>}
        {typeof a.uri === 'string' && a.uri && <Badge tone="slate">{a.uri.slice(0, 32)}</Badge>}
        {typeof a.targetPage === 'number' && <Badge tone="slate">跳转 P{a.targetPage}</Badge>}
      </div>
    );
  }

  if (request.name === 'pdf_export') {
    return (
      <div className="flex flex-wrap items-center gap-1 text-[12px]">
        <Badge tone="emerald">PDF 导出/压缩</Badge>
        <Badge tone="blue">{String(a.action || '')}</Badge>
        {Array.isArray(a.pages) && <Badge tone="slate">页码：{a.pages.join(', ')}</Badge>}
        {typeof a.imageDpi === 'number' && <Badge tone="slate">{a.imageDpi} DPI</Badge>}
      </div>
    );
  }

  if (request.name === 'pdf_review_annotations') {
    return (
      <div className="space-y-1 text-[12px]">
        <div className="flex flex-wrap items-center gap-1">
          <Badge tone="blue">PDF 审阅流</Badge>
          <Badge tone={!a.action || a.action === 'summary' ? 'emerald' : 'amber'}>
            {String(a.action || 'summary')}
          </Badge>
          {typeof a.status === 'string' && a.status && <Badge tone="slate">状态：{a.status}</Badge>}
          {typeof a.annotId === 'string' && a.annotId && <Badge tone="slate">ID：{a.annotId}</Badge>}
        </div>
        {typeof a.text === 'string' && a.text && (
          <div className="rounded bg-slate-50 border border-slate-200 px-2 py-0.5 text-[11.5px] text-slate-800 break-words">
            {a.text}
          </div>
        )}
      </div>
    );
  }

  if (request.name === 'pdf_restore_snapshot') {
    return (
      <div className="flex flex-wrap items-center gap-1 text-[12px]">
        <Badge tone="rose">恢复历史快照</Badge>
        <Badge tone="slate">{String(a.snapshotId || '')}</Badge>
      </div>
    );
  }

  if (request.name === 'pdf_insert_image') {
    return (
      <div className="flex flex-wrap items-center gap-1 text-[12px]">
        <Badge tone="emerald">PDF 插图</Badge>
        <Badge tone="slate">第 {Number(a.page || 1)} 页{a.newPage ? '（新建页）' : ''}</Badge>
        {typeof a.prompt === 'string' && a.prompt && (
          <Badge tone="blue">{a.prompt.slice(0, 32)}</Badge>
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
          <Badge tone="rose">本机 Python 执行（无系统隔离）</Badge>
          {typeof a.timeoutSec === 'number' && <Badge tone="slate">超时 {a.timeoutSec}s</Badge>}
          {inputs.length > 0 && (
            <Badge tone="blue">输入：{inputs.join(', ').slice(0, 60)}</Badge>
          )}
        </div>
        {typeof a.code === 'string' && a.code && (
          <>
            <pre className="text-[11px] bg-slate-900 text-slate-100 px-2 py-1.5 rounded overflow-x-auto max-h-36">
              {a.code.slice(0, 800)}
            </pre>
            {a.code.length > 800 && (
              <div className="text-[11px] text-rose-800 bg-rose-50 border border-rose-200 rounded px-2 py-0.5">
                注意：Python 代码预览已截断（仅显示前 800 / 共 {a.code.length} 字符），批准前请点击下方「查看原始 JSON」完整审阅代码！
              </div>
            )}
          </>
        )}
      </div>
    );
  }

  if (request.name.startsWith('mcp__')) {
    const hasArgs = Object.keys(a).length > 0;
    const rawJson = hasArgs ? JSON.stringify(a, null, 2) : '';
    return (
      <div className="space-y-1 text-[12px]">
        <div className="flex flex-wrap items-center gap-1">
          <Badge tone="blue">MCP 工具</Badge>
          <Badge tone="slate">{request.name}</Badge>
        </div>
        {hasArgs && (
          <>
            <pre className="text-[11px] bg-slate-50 border border-slate-200 text-slate-800 px-2 py-1 rounded overflow-x-auto max-h-24">
              {rawJson.slice(0, 500)}
            </pre>
            {rawJson.length > 500 && (
              <div className="text-[11px] text-amber-800">
                参数预览已截断（显示前 500 / 共 {rawJson.length} 字符，可点击下方「查看原始 JSON」审阅完整参数）
              </div>
            )}
          </>
        )}
      </div>
    );
  }

  return null;
};
