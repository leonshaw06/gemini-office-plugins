import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { completeTextWithUsage, mapWithConcurrency } from '../providers/complete.js';
import { withAcrobatReloadLock } from './acrobatCom.js';
import {
  createPdfBackupSnapshot,
  deletePdfBackupSnapshot,
} from './pdfBackupStore.js';
import {
  addPdfAnnotations,
  checkExpectedPdfVersion,
  copyCachedPdfPassword,
  getCurrentPdfAuthorName,
  getPdfFileVersion,
  resolveActiveOrExplicitPdfPath,
  runPdfWorker,
  validatePdfFilePath,
  type PdfAnnotationInput,
} from './pdfEngine.js';
import { ocrImagesWindows } from './windowsOcr.js';

export interface PdfOpContext {
  filePath: string;
  args: Record<string, unknown>;
  providerId?: string;
  model?: string;
  expectedDocVersion?: string;
}

export interface PdfOpDef {
  mutates: (args: Record<string, unknown>) => boolean;
  label: (args: Record<string, unknown>) => string;
  timeoutMs: number;
  run: (ctx: PdfOpContext) => Promise<Record<string, unknown>>;
}

export interface PdfPageTextItem {
  page: number;
  text: string;
  source?: string;
}

export interface PdfSectionChunk {
  startPage: number;
  endPage: number;
  text: string;
}

const PDF_OPS = new Map<string, PdfOpDef>();

export function getPdfIndexDir(): string {
  const override = process.env.GEMINI_OFFICE_PDF_INDEX_DIR?.trim();
  if (override) return path.resolve(override);
  return path.join(os.homedir(), '.gemini-office', 'pdf-index');
}

export function groupPagesIntoSections(
  pages: PdfPageTextItem[],
  maxCharsPerSection = 12_000,
  maxSections = 24,
): PdfSectionChunk[] {
  const nonEmpty = pages.filter((p) => p && typeof p.text === 'string' && p.text.trim().length > 0);
  if (nonEmpty.length === 0) return [];

  const pack = (limit: number): PdfSectionChunk[] => {
    const out: PdfSectionChunk[] = [];
    let curStart = nonEmpty[0]!.page;
    let curEnd = nonEmpty[0]!.page;
    let parts: string[] = [];
    let curLen = 0;

    for (const p of nonEmpty) {
      const piece = `[第${p.page}页]\n${p.text.trim()}`;
      if (parts.length > 0 && curLen + piece.length + 2 > limit) {
        out.push({ startPage: curStart, endPage: curEnd, text: parts.join('\n\n') });
        curStart = p.page;
        curEnd = p.page;
        parts = [piece];
        curLen = piece.length;
      } else {
        if (parts.length === 0) curStart = p.page;
        curEnd = p.page;
        parts.push(piece);
        curLen += piece.length + (parts.length > 1 ? 2 : 0);
      }
    }
    if (parts.length > 0) {
      out.push({ startPage: curStart, endPage: curEnd, text: parts.join('\n\n') });
    }
    return out;
  };

  let limit = Math.max(1000, Math.floor(maxCharsPerSection));
  let sections = pack(limit);
  let guard = 0;
  while (sections.length > maxSections && guard < 10) {
    guard += 1;
    limit = Math.ceil(limit * 1.5);
    sections = pack(limit);
  }
  return sections;
}

export function registerPdfOp(name: string, def: PdfOpDef): void {
  PDF_OPS.set(name, def);
}

export function hasPdfOp(name: string): boolean {
  return PDF_OPS.has(name);
}

export function listPdfOps(): string[] {
  return Array.from(PDF_OPS.keys());
}

export async function runPdfOp(
  opName: string,
  rawArgs: Record<string, unknown> | undefined,
  opts?: { providerId?: string; model?: string; expectedDocVersion?: string },
): Promise<Record<string, unknown>> {
  const name = String(opName || '').trim();
  const def = PDF_OPS.get(name);
  if (!def) {
    return { ok: false, unknownOp: true, error: `未知 PDF 高级操作：${name}` };
  }

  const args = rawArgs && typeof rawArgs === 'object' ? rawArgs : {};
  const explicitPath =
    typeof args.filePath === 'string' && args.filePath.trim() ? args.filePath.trim() : undefined;
  const resolved = await resolveActiveOrExplicitPdfPath(explicitPath);
  if (!resolved.ok) {
    return { ok: false, error: resolved.error };
  }

  const ctx: PdfOpContext = {
    filePath: resolved.filePath,
    args,
    providerId: opts?.providerId,
    model: opts?.model,
    expectedDocVersion: opts?.expectedDocVersion,
  };

  if (def.mutates(args)) {
    let snapshotId: string | undefined;
    const res = await withAcrobatReloadLock(resolved.filePath, async () => {
      const verCheck = checkExpectedPdfVersion(resolved.filePath, opts?.expectedDocVersion);
      if (!verCheck.ok) {
        return { ok: false, versionMismatch: true, error: verCheck.error };
      }
      const snap = createPdfBackupSnapshot(resolved.filePath, `${def.label(args)}前备份`);
      snapshotId = snap.snapshotId;
      try {
        const innerRes = await def.run(ctx);
        const noWriteOcr =
          name === 'pdf_ocr_pages' || name === 'ocr'
            ? innerRes.textLayerWritten === false
            : false;
        if (innerRes.ok === false || noWriteOcr) {
          deletePdfBackupSnapshot(snap.snapshotId);
          snapshotId = undefined;
        }
        return innerRes;
      } catch (err) {
        deletePdfBackupSnapshot(snap.snapshotId);
        snapshotId = undefined;
        throw err;
      }
    });
    const noWriteOcr =
      name === 'pdf_ocr_pages' || name === 'ocr'
        ? res.textLayerWritten === false
        : false;
    if (res.ok === false || noWriteOcr) {
      return {
        ...res,
        snapshotId: undefined,
        filePath: resolved.filePath,
      };
    }
    return {
      ...res,
      snapshotId,
      filePath: resolved.filePath,
      docVersion: getPdfFileVersion(resolved.filePath),
    };
  }

  const res = await def.run(ctx);
  return {
    ...res,
    filePath: res.filePath || resolved.filePath,
  };
}

// =========================================================================
// Stage 3: Long-document Index, BM25 Query, Map-Reduce Summarize & Win OCR
// =========================================================================

registerPdfOp('index_status', {
  mutates: () => false,
  label: () => '构建 PDF 检索索引',
  timeoutMs: 120_000,
  run: async ({ filePath, args }) =>
    runPdfWorker(
      {
        command: 'build_index',
        filePath,
        indexDir: getPdfIndexDir(),
        force: Boolean(args.force),
      },
      120_000,
    ),
});

registerPdfOp('query', {
  mutates: () => false,
  label: () => '检索 PDF 文档',
  timeoutMs: 120_000,
  run: async ({ filePath, args }) =>
    runPdfWorker(
      {
        command: 'query_index',
        filePath,
        indexDir: getPdfIndexDir(),
        query: String(args.query || ''),
        topK: typeof args.topK === 'number' ? args.topK : 8,
        startPage: typeof args.startPage === 'number' ? args.startPage : undefined,
        endPage: typeof args.endPage === 'number' ? args.endPage : undefined,
      },
      120_000,
    ),
});

registerPdfOp('ocr', {
  mutates: (args) => args.writeTextLayer === true,
  label: (args) =>
    args.writeTextLayer === true ? 'PDF OCR 识别并写入隐藏文字层' : 'PDF OCR 识别',
  timeoutMs: 60_000,
  run: async ({ filePath, args }) => {
    if (process.platform !== 'win32') {
      return {
        ok: false,
        error: '内置本地 OCR 依赖 Windows.Media.Ocr，当前非 Windows 平台暂不支持。',
      };
    }

    const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'gemini-pdf-ocr-'));
    try {
      const renderRes = await runPdfWorker<{
        ok: boolean;
        rendered?: Array<{
          page: number;
          file: string;
          zoom: number;
          rotation: number;
          widthPx: number;
          heightPx: number;
        }>;
        skippedPages?: number[];
        needsPassword?: boolean;
        error?: string;
      }>(
        {
          command: 'ocr_render',
          filePath,
          pages: Array.isArray(args.pages) ? args.pages.map(Number) : undefined,
          dpi: typeof args.dpi === 'number' ? args.dpi : 220,
          outDir: tmpDir,
          force: Boolean(args.force),
        },
        45_000,
      );
      if (!renderRes.ok) {
        return renderRes as unknown as Record<string, unknown>;
      }
      const rendered = renderRes.rendered || [];
      if (rendered.length === 0) {
        return {
          ok: true,
          pages: [],
          skippedPages: renderRes.skippedPages || [],
          textLayerWritten: false,
          message: '所选页面已有文字层（如需强制重新识别可传 force: true）。',
        };
      }

      const files = rendered.map((r) => r.file);
      const language = typeof args.language === 'string' ? args.language : 'auto';
      const ocrRes = await ocrImagesWindows(files, language);
      if (!ocrRes.ok) {
        return {
          ok: false,
          textLayerWritten: false,
          error: ocrRes.error || 'Windows OCR 失败',
          failedPages: rendered.map((r) => ({
            page: r.page,
            error: ocrRes.error || 'Windows OCR 失败',
          })),
        };
      }

      const byFile = new Map((ocrRes.pages || []).map((p) => [path.resolve(p.file).toLowerCase(), p]));
      const applyItems: Array<{
        page: number;
        zoom: number;
        rotation: number;
        lines: Array<{ text: string; x: number; y: number; w: number; h: number }>;
      }> = [];
      const failedOcrPages: Array<{ page: number; error: string; errorCode?: string }> = [];

      for (const r of rendered) {
        const hit = byFile.get(path.resolve(r.file).toLowerCase());
        if (!hit) {
          failedOcrPages.push({ page: r.page, error: 'OCR 未返回该页识别结果' });
          continue;
        }
        if (hit.error) {
          failedOcrPages.push({
            page: r.page,
            error: hit.error,
            ...(hit.errorCode ? { errorCode: hit.errorCode } : {}),
          });
          continue;
        }
        applyItems.push({
          page: r.page,
          zoom: r.zoom,
          rotation: r.rotation,
          lines: hit.lines || [],
        });
      }

      if (applyItems.length === 0 && failedOcrPages.length > 0) {
        const firstErr = failedOcrPages[0]!;
        return {
          ok: false,
          textLayerWritten: false,
          error: `OCR 全部 ${failedOcrPages.length} 页识别失败：第 ${firstErr.page} 页 ${firstErr.error}${firstErr.errorCode ? ` (${firstErr.errorCode})` : ''}`,
          failedPages: failedOcrPages,
          skippedPages: renderRes.skippedPages || [],
        };
      }

      const applied = await runPdfWorker<Record<string, unknown>>(
        {
          command: 'ocr_apply',
          filePath,
          indexDir: getPdfIndexDir(),
          results: applyItems,
          writeTextLayer: args.writeTextLayer === true,
        },
        60_000,
      );
      return {
        ...applied,
        language: ocrRes.language,
        skippedPages: renderRes.skippedPages || [],
        ...(failedOcrPages.length > 0
          ? {
              partialFailure: true,
              failedPages: failedOcrPages,
              warning: `部分页面 OCR 失败（第 ${failedOcrPages.map((f) => f.page).join(', ')} 页）：${failedOcrPages
                .map((f) => `第${f.page}页 ${f.error}`)
                .slice(0, 3)
                .join('；')}`,
            }
          : {}),
      };
    } finally {
      try {
        fs.rmSync(tmpDir, { recursive: true, force: true });
      } catch {
        // ignore cleanup failure
      }
    }
  },
});

registerPdfOp('summarize', {
  mutates: () => false,
  label: () => '生成 PDF 分段摘要',
  timeoutMs: 180_000,
  run: async ({ filePath, args, providerId, model }) => {
    const indexDir = getPdfIndexDir();
    const startPage = typeof args.startPage === 'number' ? args.startPage : undefined;
    const endPage = typeof args.endPage === 'number' ? args.endPage : undefined;
    const focus = typeof args.focus === 'string' ? args.focus.trim() : '';
    const detail =
      args.detail === 'brief' || args.detail === 'detailed' ? args.detail : 'standard';
    const force = Boolean(args.force);

    const pagesRes = await runPdfWorker<{
      ok: boolean;
      indexKey?: string;
      pathHash?: string;
      pages?: PdfPageTextItem[];
      pagesWithoutText?: number[];
      needsPassword?: boolean;
      error?: string;
    }>(
      {
        command: 'index_pages_text',
        filePath,
        indexDir,
        startPage,
        endPage,
      },
      120_000,
    );
    if (!pagesRes.ok) {
      return pagesRes as unknown as Record<string, unknown>;
    }

    const indexKey = String(pagesRes.indexKey || 'default');
    const pathHash = String(
      pagesRes.pathHash ||
        crypto
          .createHash('sha1')
          .update(process.platform === 'win32' ? path.resolve(filePath).toLowerCase() : path.resolve(filePath))
          .digest('hex')
          .slice(0, 24),
    );
    const rangeKey = `${startPage ?? 1}-${endPage ?? 'all'}`;
    const cacheSig = crypto
      .createHash('sha1')
      .update(`${focus}|${detail}|${rangeKey}|${model || ''}`)
      .digest('hex')
      .slice(0, 16);
    const summariesDir = path.join(indexDir, 'summaries');
    const cacheFileName = `${pathHash}_${indexKey}_${cacheSig}.json`;
    const cacheFile = path.join(summariesDir, cacheFileName);

    if (!force && fs.existsSync(cacheFile)) {
      try {
        const cached = JSON.parse(fs.readFileSync(cacheFile, 'utf8')) as {
          summary: string;
          sections: Array<{ startPage: number; endPage: number; summary: string }>;
        };
        if (cached && typeof cached.summary === 'string') {
          return {
            ok: true,
            summary: cached.summary,
            sections: cached.sections || [],
            pagesWithoutText: pagesRes.pagesWithoutText || [],
            cached: true,
          };
        }
      } catch {
        // regenerate on corrupt cache
      }
    }

    const sections = groupPagesIntoSections(pagesRes.pages || []);
    if (sections.length === 0) {
      return {
        ok: true,
        summary: '所选页面未包含可提取文字（如为扫描件，请先运行 pdf_ocr_pages）。',
        sections: [],
        pagesWithoutText: pagesRes.pagesWithoutText || [],
        cached: false,
      };
    }

    const focusLine = focus ? `\n本次总结重点关注：${focus}` : '';
    let sumInputTokens = 0;
    let sumOutputTokens = 0;
    let sumUsageRequests = 0;
    let sumReportedRequests = 0;

    const sectionSummaries = await mapWithConcurrency(sections, 4, async (sec) => {
      sumUsageRequests += 1;
      const res = await completeTextWithUsage({
        providerId,
        model,
        systemPrompt:
          '你是严谨的文档分析助手。请用中文以精炼要点总结给定 PDF 片段，每条要点末尾务必附上页码引用标记 [[pdf:page:N]]（N 为对应页码）。不要编造原文没有的信息。',
        userText: `请总结以下第 ${sec.startPage}–${sec.endPage} 页内容：${focusLine}\n\n${sec.text}`,
      });
      if (res.usage) {
        sumReportedRequests += 1;
        sumInputTokens += res.usage.inputTokens ?? 0;
        sumOutputTokens += res.usage.outputTokens ?? 0;
      }
      return {
        startPage: sec.startPage,
        endPage: sec.endPage,
        summary: res.text,
      };
    });

    let finalSummary: string;
    if (sectionSummaries.length === 1 && detail !== 'brief') {
      finalSummary = sectionSummaries[0]!.summary;
    } else {
      const detailHint =
        detail === 'brief'
          ? '输出简洁执行摘要（5–8 条核心要点 + 一句话总论）。'
          : detail === 'detailed'
            ? '输出结构化详尽摘要，包含核心结论、各部分关键事实/数据、风险或注意事项与行动建议。'
            : '输出清晰的结构化摘要，包含核心结论、主要章节要点、关键数据与注意事项。';
      const mergedInput = sectionSummaries
        .map((s) => `### 第 ${s.startPage}–${s.endPage} 页要点\n${s.summary}`)
        .join('\n\n');
      sumUsageRequests += 1;
      const mergedRes = await completeTextWithUsage({
        providerId,
        model,
        systemPrompt: `你是资深文档编辑。请将各分段要点汇总成一份连贯的中文文档摘要，保留并整理原有的 [[pdf:page:N]] 页码引用标记，去重合并。${detailHint}`,
        userText: `${focus ? `关注点：${focus}\n\n` : ''}${mergedInput}`,
      });
      if (mergedRes.usage) {
        sumReportedRequests += 1;
        sumInputTokens += mergedRes.usage.inputTokens ?? 0;
        sumOutputTokens += mergedRes.usage.outputTokens ?? 0;
      }
      finalSummary = mergedRes.text;
    }

    const summaryUsage =
      sumReportedRequests > 0
        ? {
            inputTokens: sumInputTokens,
            outputTokens: sumOutputTokens,
            requestCount: sumUsageRequests,
            reportedRequestCount: sumReportedRequests,
            partial: sumReportedRequests < sumUsageRequests,
          }
        : undefined;

    try {
      fs.mkdirSync(summariesDir, { recursive: true });
      fs.writeFileSync(
        cacheFile,
        JSON.stringify({ summary: finalSummary, sections: sectionSummaries }, null, 2),
        'utf8',
      );
      // Clean up stale summaries for the same file that belong to an older indexKey
      const sameFilePrefix = `${pathHash}_`;
      const keepPrefix = `${pathHash}_${indexKey}_`;
      for (const name of fs.readdirSync(summariesDir)) {
        if (name.startsWith(sameFilePrefix) && name.endsWith('.json') && !name.startsWith(keepPrefix)) {
          try {
            fs.unlinkSync(path.join(summariesDir, name));
          } catch {
            // ignore
          }
        }
      }
    } catch {
      // ignore cache write failure
    }

    return {
      ok: true,
      summary: finalSummary,
      sections: sectionSummaries,
      pagesWithoutText: pagesRes.pagesWithoutText || [],
      cached: false,
      ...(summaryUsage ? { usage: summaryUsage } : {}),
    };
  },
});

// =========================================================================
// Stage 5: Forms, Redaction, Compare, Translation, Stamp, Structure, Export, Review, Preview
// =========================================================================

registerPdfOp('form_read', {
  mutates: () => false,
  label: () => '读取 PDF 表单字段',
  timeoutMs: 45_000,
  run: async ({ filePath }) => runPdfWorker({ command: 'form_read', filePath }, 45_000),
});

registerPdfOp('form_fill', {
  mutates: () => true,
  label: () => '填写 PDF 表单',
  timeoutMs: 45_000,
  run: async ({ filePath, args }) =>
    runPdfWorker(
      {
        command: 'form_fill',
        filePath,
        values: args.values && typeof args.values === 'object' ? args.values : {},
      },
      45_000,
    ),
});

registerPdfOp('redact', {
  mutates: (args) => args.inPlace === true && args.dryRun === false,
  label: () => 'PDF 隐私脱敏',
  timeoutMs: 45_000,
  run: async ({ filePath, args }) => {
    for (const boolKey of ['dryRun', 'inPlace', 'scrubMetadata', 'allowPartial'] as const) {
      if (args[boolKey] !== undefined && typeof args[boolKey] !== 'boolean') {
        return { ok: false, error: `参数 ${boolKey} 必须为布尔值 true/false` };
      }
    }
    const outputPath =
      typeof args.outputPath === 'string' && args.outputPath.trim()
        ? validatePdfFilePath(args.outputPath.trim(), false)
        : undefined;
    const inPlace = args.inPlace === undefined ? false : args.inPlace;
    const res = await runPdfWorker<Record<string, unknown>>(
      {
        command: 'redact',
        filePath,
        targets: Array.isArray(args.targets) ? args.targets : [],
        dryRun: args.dryRun === undefined ? true : args.dryRun,
        inPlace,
        allowPartial: args.allowPartial === undefined ? false : args.allowPartial,
        outputPath,
        scrubMetadata: args.scrubMetadata === undefined ? false : args.scrubMetadata,
      },
      45_000,
    );
    if (!inPlace && res.ok && typeof res.outputPath === 'string' && res.outputPath.trim()) {
      copyCachedPdfPassword(filePath, res.outputPath);
    }
    return res;
  },
});

registerPdfOp('compare', {
  mutates: () => false, // If annotate=true, addPdfAnnotations handles its own backup/live-apply/reload
  label: () => '对比两份 PDF 版本',
  timeoutMs: 120_000,
  run: async ({ filePath, args, expectedDocVersion }) => {
    const rawOther = typeof args.otherFilePath === 'string' ? args.otherFilePath.trim() : '';
    if (!rawOther) {
      return { ok: false, error: '缺少旧版 PDF 路径 otherFilePath' };
    }
    const otherFilePath = validatePdfFilePath(rawOther, true);
    const cmpRes = await runPdfWorker<{
      ok: boolean;
      changes?: Array<{
        type: 'replace' | 'insert' | 'delete';
        oldText: string;
        newText: string;
        page: number;
        oldPage: number;
        rects: number[][];
      }>;
      error?: string;
    }>(
      {
        command: 'compare',
        filePath,
        otherFilePath,
        startPage: typeof args.startPage === 'number' ? args.startPage : undefined,
        endPage: typeof args.endPage === 'number' ? args.endPage : undefined,
        maxChanges: typeof args.maxChanges === 'number' ? args.maxChanges : 200,
      },
      120_000,
    );
    if (!cmpRes.ok || args.annotate !== true) {
      return cmpRes as unknown as Record<string, unknown>;
    }

    const annots: PdfAnnotationInput[] = [];
    for (const ch of cmpRes.changes || []) {
      const rects = Array.isArray(ch.rects) ? ch.rects : [];
      if (rects.length === 0) continue;
      if (ch.type === 'replace') {
        const msg = `修改：「${ch.oldText}」→「${ch.newText}」`;
        rects.forEach((r, idx) => {
          if (r.length === 4) {
            annots.push({
              kind: 'highlight',
              page: ch.page,
              rect: r as [number, number, number, number],
              color: '#fde047',
              subject: '版本差异·修改',
              comment: idx === 0 ? msg : '',
            });
          }
        });
      } else if (ch.type === 'insert') {
        const msg = `新增：「${ch.newText}」`;
        rects.forEach((r, idx) => {
          if (r.length === 4) {
            annots.push({
              kind: 'highlight',
              page: ch.page,
              rect: r as [number, number, number, number],
              color: '#86efac',
              subject: '版本差异·新增',
              comment: idx === 0 ? msg : '',
            });
          }
        });
      } else if (ch.type === 'delete') {
        const firstRect = rects[0];
        if (firstRect && firstRect.length === 4) {
          annots.push({
            kind: 'note',
            page: ch.page,
            rect: firstRect as [number, number, number, number],
            color: '#f87171',
            subject: '版本差异·删除',
            comment: `删除：「${ch.oldText}」`,
          });
        }
      }
    }

    let annotateResult: Record<string, unknown> | undefined;
    if (annots.length > 0) {
      annotateResult = await addPdfAnnotations({
        filePath,
        annotations: annots.slice(0, 200),
        expectedDocVersion,
      });
    }
    if (annotateResult?.versionMismatch) {
      return {
        ...cmpRes,
        ok: false,
        versionMismatch: true,
        error: String(annotateResult.error || '目标 PDF 文件版本已变化，已中止写入批注'),
        annotated: false,
        annotateResult,
      };
    }
    return {
      ...cmpRes,
      annotated: Boolean(annotateResult?.ok),
      annotateResult,
      snapshotId: annotateResult?.snapshotId,
      docVersion: annotateResult?.docVersion,
    };
  },
});

function parseJsonArrayLoose(raw: string): Array<{ id: string; text: string }> | null {
  const stripped = String(raw || '')
    .trim()
    .replace(/^```(?:json)?\s*/i, '')
    .replace(/```\s*$/i, '')
    .trim();
  try {
    const parsed = JSON.parse(stripped) as unknown;
    if (!Array.isArray(parsed)) return null;
    const out: Array<{ id: string; text: string }> = [];
    for (const item of parsed) {
      if (
        item &&
        typeof item === 'object' &&
        !Array.isArray(item) &&
        typeof (item as Record<string, unknown>).id === 'string' &&
        typeof (item as Record<string, unknown>).text === 'string'
      ) {
        const id = ((item as Record<string, unknown>).id as string).trim();
        const text = (item as Record<string, unknown>).text as string;
        if (id && text.trim().length > 0) {
          out.push({ id, text });
        }
      }
    }
    return out;
  } catch {
    return null;
  }
}

registerPdfOp('translate', {
  mutates: () => false,
  label: () => '生成翻译版/双语对照 PDF',
  timeoutMs: 180_000,
  run: async ({ filePath, args, providerId, model }) => {
    const targetLang = typeof args.targetLang === 'string' && args.targetLang.trim()
      ? args.targetLang.trim()
      : 'zh-CN';
    const mode = args.mode === 'bilingual' ? 'bilingual' : 'overlay';
    const glossary = typeof args.glossary === 'string' ? args.glossary.trim() : '';

    let sp = 1;
    if (args.startPage !== undefined && args.startPage !== null) {
      const n = typeof args.startPage === 'number' ? args.startPage : Number.NaN;
      if (!Number.isSafeInteger(n) || n < 1) {
        return { ok: false, error: `无效的 startPage=${String(args.startPage)}（必须为 >= 1 的整数）` };
      }
      sp = n;
    }
    let explicitEndPage: number | undefined;
    if (args.endPage !== undefined && args.endPage !== null) {
      const n = typeof args.endPage === 'number' ? args.endPage : Number.NaN;
      if (!Number.isSafeInteger(n) || n < 1) {
        return { ok: false, error: `无效的 endPage=${String(args.endPage)}（必须为 >= 1 的整数）` };
      }
      if (n < sp) {
        return { ok: false, error: `endPage=${n} 不能小于 startPage=${sp}` };
      }
      explicitEndPage = n;
    }

    const outputPath =
      typeof args.outputPath === 'string' && args.outputPath.trim()
        ? validatePdfFilePath(args.outputPath.trim(), false)
        : undefined;

    const extPayload: Record<string, unknown> = {
      command: 'translate_extract',
      filePath,
    };
    if (args.pages !== undefined) {
      extPayload.pages = args.pages;
    } else {
      extPayload.startPage = sp;
      if (explicitEndPage !== undefined) {
        extPayload.endPage = explicitEndPage;
      } else {
        extPayload.defaultPageWindow = 5;
      }
    }

    const extRes = await runPdfWorker<{
      ok: boolean;
      pages?: number[];
      blocks?: Array<{
        id: string;
        page: number;
        bbox: number[];
        text: string;
        fontSize: number;
        color: string;
        fontName?: string;
        flags?: number;
      }>;
      error?: string;
    }>(extPayload, 45_000);
    if (!extRes.ok) return extRes as unknown as Record<string, unknown>;
    const pages: number[] = Array.isArray(extRes.pages) && extRes.pages.length > 0
      ? extRes.pages
      : Array.from({ length: Math.min(30, (explicitEndPage ?? sp + 4) - sp + 1) }, (_, i) => sp + i);

    const blocks = extRes.blocks || [];
    if (blocks.length === 0) {
      return { ok: false, error: '所选页面未提取到需要翻译的文本块' };
    }

    // Batch blocks up to 6000 chars each
    const batches: Array<typeof blocks> = [];
    let curBatch: typeof blocks = [];
    let curChars = 0;
    for (const blk of blocks) {
      const addLen = blk.text.length + 24;
      if (curBatch.length > 0 && curChars + addLen > 6000) {
        batches.push(curBatch);
        curBatch = [blk];
        curChars = addLen;
      } else {
        curBatch.push(blk);
        curChars += addLen;
      }
    }
    if (curBatch.length > 0) batches.push(curBatch);

    const translations: Record<string, string> = {};
    const failedBlocks: Array<{ id: string; page: number; reason: string }> = [];
    const batchErrors: string[] = [];
    let usageInputTokens = 0;
    let usageOutputTokens = 0;
    let usageRequests = 0;
    let usageReported = 0;

    const sysPrompt = `你是专业文档翻译助手。请将输入 JSON 数组中的每一项 text 翻译为 ${targetLang}，严格只返回 JSON 数组 [{ "id": "...", "text": "..." }]，保留 id 不变，不要添加解释或多余文字。${glossary ? `\n术语表要求：${glossary}` : ''}`;

    await mapWithConcurrency(batches, 4, async (batch) => {
      const expectedById = new Map(batch.map((b) => [b.id, b]));
      const validById = new Map<string, string>();
      let lastError = '';

      for (let attempt = 0; attempt < 2; attempt++) {
        const missingBatch = batch.filter((b) => !validById.has(b.id));
        if (missingBatch.length === 0) break;
        const inputJson = JSON.stringify(missingBatch.map((b) => ({ id: b.id, text: b.text })));
        usageRequests += 1;
        try {
          const outRes = await completeTextWithUsage({
            providerId,
            model,
            systemPrompt: sysPrompt,
            userText: inputJson,
          });
          if (outRes.usage) {
            usageReported += 1;
            usageInputTokens += outRes.usage.inputTokens ?? 0;
            usageOutputTokens += outRes.usage.outputTokens ?? 0;
          }
          const parsed = parseJsonArrayLoose(outRes.text);
          if (parsed && parsed.length > 0) {
            let newlyAccepted = 0;
            for (const item of parsed) {
              if (
                expectedById.has(item.id) &&
                !validById.has(item.id) &&
                item.text.trim().length > 0
              ) {
                validById.set(item.id, item.text);
                newlyAccepted += 1;
              }
            }
            if (validById.size === batch.length) {
              break;
            }
            if (newlyAccepted > 0) {
              lastError = `模型返回译文缺失 ${batch.length - validById.size} 个文本块`;
            } else {
              lastError = '模型返回 JSON 中无匹配的有效文本块（非空字符串）';
            }
          } else {
            lastError = '模型未返回有效的翻译 JSON 数组（含非空字符串 text）';
          }
        } catch (err) {
          lastError = err instanceof Error ? err.message : String(err);
        }
      }

      if (lastError && validById.size < batch.length) {
        batchErrors.push(lastError);
      }

      for (const b of batch) {
        const tr = validById.get(b.id);
        if (tr !== undefined) {
          translations[b.id] = tr;
        } else {
          failedBlocks.push({
            id: b.id,
            page: b.page,
            reason: lastError || '未返回对应译文块',
          });
        }
      }
    });

    const translatedCount = Object.keys(translations).length;
    const failedBlockIds = failedBlocks.map((f) => f.id);
    const failedPages = Array.from(new Set(failedBlocks.map((f) => f.page))).sort((a, b) => a - b);
    const usage =
      usageReported > 0
        ? {
            inputTokens: usageInputTokens,
            outputTokens: usageOutputTokens,
            requestCount: usageRequests,
            reportedRequestCount: usageReported,
            partial: usageReported < usageRequests,
          }
        : undefined;

    if (translatedCount === 0) {
      const uniqueErr = Array.from(new Set(batchErrors.filter(Boolean))).slice(0, 3).join('；');
      return {
        ok: false,
        error: `PDF 翻译失败：全部 ${blocks.length} 个文本块均未能获得译文${uniqueErr ? `（${uniqueErr}）` : ''}。`,
        totalBlocks: blocks.length,
        translatedCount: 0,
        appliedCount: 0,
        failedBlockIds,
        failedPages,
        ...(usage ? { usage } : {}),
      };
    }

    const applyRes = await runPdfWorker<Record<string, unknown>>(
      {
        command: 'translate_apply',
        filePath,
        outputPath,
        mode,
        pages,
        blocks,
        translations,
      },
      180_000,
    );

    const partialFailure = failedBlocks.length > 0;
    const warning = partialFailure
      ? `部分文本块翻译失败：模型成功翻译 ${translatedCount}/${blocks.length} 块（排版写入 ${String(applyRes.appliedCount ?? 0)} 块），未完整翻译页码：第 ${failedPages.join(', ')} 页，请对上述页码重试。`
      : undefined;

    return {
      ...applyRes,
      totalBlocks: blocks.length,
      translatedCount,
      appliedCount: Number(applyRes.appliedCount ?? 0),
      partialFailure,
      failedBlockIds,
      failedPages,
      ...(partialFailure
        ? {
            retrySuggestion: {
              tool: 'pdf_translate',
              filePath,
              targetLang,
              mode,
              startPage: failedPages[0],
              endPage: failedPages[failedPages.length - 1],
              failedPages,
            },
          }
        : {}),
      ...(warning ? { warning } : {}),
      ...(usage ? { usage } : {}),
    };
  },
});

function validateOptionalStrictPages(raw: unknown, fieldName = 'pages'): string | null {
  if (raw === undefined) return null;
  if (!Array.isArray(raw) || raw.length === 0) {
    return `参数 ${fieldName} 必须为非空正整数页码数组（不会自动扩展到全文）`;
  }
  const bad = raw.filter((p) => typeof p !== 'number' || !Number.isSafeInteger(p) || p < 1);
  if (bad.length > 0) {
    return `参数 ${fieldName} 包含无效页码：${JSON.stringify(bad)}（必须为 >= 1 的整数），已中止操作`;
  }
  return null;
}

registerPdfOp('stamp', {
  mutates: () => true,
  label: (args) => `PDF 加盖内容 (${String(args.kind || 'stamp')})`,
  timeoutMs: 45_000,
  run: async ({ filePath, args }) => {
    const pagesErr = validateOptionalStrictPages(args.pages, 'pages');
    if (pagesErr) {
      return { ok: false, stampedPages: [], error: pagesErr };
    }
    return runPdfWorker(
      {
        command: 'stamp',
        filePath,
        kind: args.kind,
        text: args.text,
        pages: args.pages,
        position: args.position,
        fontSize: args.fontSize,
        color: args.color,
        opacity: args.opacity,
        rotate: args.rotate,
        margin: args.margin,
        batesPrefix: args.batesPrefix,
        batesStart: args.batesStart,
        batesDigits: args.batesDigits,
      },
      45_000,
    );
  },
});

registerPdfOp('structure', {
  mutates: (args) => args.action !== 'read_links',
  label: (args) => `PDF 文档结构操作 (${String(args.action || '')})`,
  timeoutMs: 45_000,
  run: async ({ filePath, args }) =>
    runPdfWorker(
      {
        command: 'structure',
        filePath,
        action: args.action,
        toc: args.toc,
        startPage: args.startPage,
        endPage: args.endPage,
        page: args.page,
        rect: args.rect,
        searchText: args.searchText,
        uri: args.uri,
        targetPage: args.targetPage,
        metadata: args.metadata,
      },
      45_000,
    ),
});

registerPdfOp('export', {
  mutates: () => false,
  label: (args) => `PDF 导出 (${String(args.action || '')})`,
  timeoutMs: 180_000,
  run: async ({ filePath, args }) => {
    const action = String(args.action || '').trim().toLowerCase();
    const rawOut = typeof args.outputPath === 'string' && args.outputPath.trim() ? args.outputPath.trim() : '';
    let validatedOut: string | undefined;
    if (rawOut) {
      const resolvedOut = path.resolve(rawOut);
      if (action === 'compress') {
        validatedOut = validatePdfFilePath(resolvedOut, false);
      } else if (action === 'to_markdown' && path.extname(resolvedOut).toLowerCase() !== '.md') {
        return { ok: false, error: 'to_markdown 输出文件需以 .md 结尾' };
      } else if (action === 'to_docx' && path.extname(resolvedOut).toLowerCase() !== '.docx') {
        return { ok: false, error: 'to_docx 输出文件需以 .docx 结尾' };
      } else {
        validatedOut = resolvedOut;
      }
    }
    const pagesErr = validateOptionalStrictPages(args.pages, 'pages');
    if (pagesErr) {
      return { ok: false, error: pagesErr };
    }
    return runPdfWorker(
      {
        command: 'export',
        filePath,
        action,
        pages: args.pages,
        minSize: args.minSize,
        outputDir: typeof args.outputDir === 'string' ? args.outputDir : undefined,
        outputPath: validatedOut,
        imageDpi: args.imageDpi,
        jpegQuality: args.jpegQuality,
      },
      180_000,
    );
  },
});

registerPdfOp('review', {
  mutates: (args) => args.action !== 'summary',
  label: (args) => `PDF 审阅流 (${String(args.action || 'summary')})`,
  timeoutMs: 45_000,
  run: async ({ filePath, args }) =>
    runPdfWorker(
      {
        command: 'review',
        filePath,
        action: args.action || 'summary',
        annotId: args.annotId,
        page: args.page,
        offset: args.offset,
        limit: args.limit,
        text: args.text,
        status: args.status,
        author: getCurrentPdfAuthorName(),
      },
      45_000,
    ),
});

registerPdfOp('preview_edit', {
  mutates: () => false,
  label: () => '预览 PDF 正文修改效果',
  timeoutMs: 45_000,
  run: async ({ filePath, args }) =>
    runPdfWorker(
      {
        command: 'edit_body_text',
        filePath,
        edits: Array.isArray(args.edits) ? args.edits : [],
        dryRun: true,
      },
      45_000,
    ),
});
