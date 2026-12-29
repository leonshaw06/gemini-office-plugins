import JSZip from 'jszip';
import { XMLParser } from 'fast-xml-parser';
import type { ExtractedShapeImage } from './pptEngine.js';

function asArray<T>(val: T | T[] | undefined | null): T[] {
  if (val === undefined || val === null) return [];
  return Array.isArray(val) ? val : [val];
}

function getChildByLocalName(
  obj: Record<string, unknown> | undefined,
  localName: string,
): Record<string, unknown> | undefined {
  if (!obj) return undefined;
  const direct = obj[localName];
  if (direct && typeof direct === 'object' && !Array.isArray(direct)) {
    return direct as Record<string, unknown>;
  }
  const suffix = `:${localName}`;
  for (const [key, value] of Object.entries(obj)) {
    if (!key.startsWith('@_') && key.endsWith(suffix) && value && typeof value === 'object' && !Array.isArray(value)) {
      return value as Record<string, unknown>;
    }
  }
  return undefined;
}

function getChildrenByLocalName(
  obj: Record<string, unknown> | undefined,
  localName: string,
): Record<string, unknown>[] {
  if (!obj) return [];
  const out: Record<string, unknown>[] = [];
  const suffix = `:${localName}`;
  for (const [key, value] of Object.entries(obj)) {
    if (key.startsWith('@_')) continue;
    if (key === localName || key.endsWith(suffix)) {
      for (const item of asArray(value as Record<string, unknown> | Record<string, unknown>[] | undefined)) {
        if (item && typeof item === 'object') out.push(item);
      }
    }
  }
  return out;
}

function getRelAttr(obj: Record<string, unknown> | undefined, localName: 'id' | 'embed'): string {
  if (!obj) return '';
  const direct = obj[`@_r:${localName}`];
  if (typeof direct === 'string' && direct) return direct;
  const suffix = `:${localName}`;
  for (const [key, value] of Object.entries(obj)) {
    if (key.startsWith('@_') && key.endsWith(suffix) && typeof value === 'string' && value) {
      return value;
    }
  }
  return '';
}

function resolveZipPath(baseDir: string, target: string): string {
  const cleaned = target.replace(/\\/g, '/').trim();
  if (cleaned.startsWith('/')) {
    return cleaned.replace(/^\/+/, '');
  }
  const segments = [...baseDir.split('/').filter(Boolean), ...cleaned.split('/')];
  const resolved: string[] = [];
  for (const seg of segments) {
    if (!seg || seg === '.') continue;
    if (seg === '..') resolved.pop();
    else resolved.push(seg);
  }
  return resolved.join('/');
}

function mimeFromExt(filePath: string): string {
  const lower = filePath.toLowerCase();
  if (lower.endsWith('.png')) return 'image/png';
  if (lower.endsWith('.jpg') || lower.endsWith('.jpeg')) return 'image/jpeg';
  if (lower.endsWith('.gif')) return 'image/gif';
  if (lower.endsWith('.webp')) return 'image/webp';
  if (lower.endsWith('.bmp')) return 'image/bmp';
  if (lower.endsWith('.svg')) return 'image/svg+xml';
  if (lower.endsWith('.tif') || lower.endsWith('.tiff')) return 'image/tiff';
  if (lower.endsWith('.emf')) return 'image/x-emf';
  if (lower.endsWith('.wmf')) return 'image/x-wmf';
  return 'application/octet-stream';
}

function parseRels(parser: XMLParser, xmlText: string): Map<string, string> {
  const map = new Map<string, string>();
  const doc = parser.parse(xmlText) as Record<string, unknown>;
  const root = doc['Relationships'] as Record<string, unknown> | undefined;
  const rels = asArray(
    root?.['Relationship'] as Record<string, unknown> | Record<string, unknown>[] | undefined,
  );
  for (const rel of rels) {
    const id = typeof rel['@_Id'] === 'string' ? rel['@_Id'] : '';
    const target = typeof rel['@_Target'] === 'string' ? rel['@_Target'] : '';
    if (id && target) map.set(id, target);
  }
  return map;
}

function parseCrop(blipFill: Record<string, unknown> | undefined): ExtractedShapeImage['crop'] {
  const rect = getChildByLocalName(blipFill, 'srcRect');
  if (!rect) return undefined;
  const toFrac = (v: unknown) => {
    const n = Number(v);
    if (!Number.isFinite(n) || n <= 0) return 0;
    return Math.min(0.9, n / 100000);
  };
  const left = toFrac(rect['@_l']);
  const top = toFrac(rect['@_t']);
  const right = toFrac(rect['@_r']);
  const bottom = toFrac(rect['@_b']);
  if (left === 0 && top === 0 && right === 0 && bottom === 0) return undefined;
  if (left + right >= 0.95 || top + bottom >= 0.95) return undefined;
  return { left, top, right, bottom };
}

function findBlipDeep(
  node: unknown,
): { embedId: string; crop?: ExtractedShapeImage['crop'] } | null {
  if (!node || typeof node !== 'object') return null;
  if (Array.isArray(node)) {
    for (const item of node) {
      const hit = findBlipDeep(item);
      if (hit) return hit;
    }
    return null;
  }
  const obj = node as Record<string, unknown>;
  const blipFill = getChildByLocalName(obj, 'blipFill');
  if (blipFill) {
    const blip = getChildByLocalName(blipFill, 'blip');
    const embedId = getRelAttr(blip, 'embed');
    if (embedId) {
      return { embedId, crop: parseCrop(blipFill) };
    }
  }
  for (const val of Object.values(obj)) {
    const hit = findBlipDeep(val);
    if (hit) return hit;
  }
  return null;
}

interface DrawingCandidate {
  id: string;
  name: string;
  isInline: boolean;
  inlineOrdinal: number;
  embedId: string;
  crop?: ExtractedShapeImage['crop'];
}

function collectWordDrawings(node: unknown, out: DrawingCandidate[], counter: { inline: number }): void {
  if (!node || typeof node !== 'object') return;
  if (Array.isArray(node)) {
    for (const item of node) collectWordDrawings(item, out, counter);
    return;
  }
  const obj = node as Record<string, unknown>;

  for (const localName of ['inline', 'anchor'] as const) {
    for (const item of getChildrenByLocalName(obj, localName)) {
      const isInline = localName === 'inline';
      if (isInline) counter.inline += 1;
      const docPr = getChildByLocalName(item, 'docPr');
      const id = docPr?.['@_id'] !== undefined ? String(docPr['@_id']) : '';
      const name = typeof docPr?.['@_name'] === 'string' ? docPr['@_name'] : '';
      const blipHit = findBlipDeep(item);
      if (blipHit) {
        out.push({
          id,
          name,
          isInline,
          inlineOrdinal: isInline ? counter.inline : 0,
          embedId: blipHit.embedId,
          crop: blipHit.crop,
        });
      }
    }
  }

  for (const alt of getChildrenByLocalName(obj, 'AlternateContent')) {
    const beforeOut = out.length;
    const beforeInline = counter.inline;
    for (const choice of getChildrenByLocalName(alt, 'Choice')) {
      collectWordDrawings(choice, out, counter);
    }
    if (out.length === beforeOut) {
      counter.inline = beforeInline;
      for (const fallback of getChildrenByLocalName(alt, 'Fallback')) {
        collectWordDrawings(fallback, out, counter);
      }
    }
  }

  for (const [k, v] of Object.entries(obj)) {
    if (k.startsWith('@_')) continue;
    const local = k.includes(':') ? k.slice(k.indexOf(':') + 1) : k;
    if (local === 'inline' || local === 'anchor' || local === 'AlternateContent') continue;
    if (v && typeof v === 'object') {
      collectWordDrawings(v, out, counter);
    }
  }
}

export async function extractWordShapeImageFromDocx(
  base64Docx: string,
  req: { shapeId?: string; shapeName?: string; inlineIndex?: number },
): Promise<ExtractedShapeImage | null> {
  const zip = await JSZip.loadAsync(Buffer.from(base64Docx, 'base64'));
  const parser = new XMLParser({
    ignoreAttributes: false,
    attributeNamePrefix: '@_',
  });

  const docFile = zip.file('word/document.xml');
  const relsFile = zip.file('word/_rels/document.xml.rels');
  if (!docFile || !relsFile) return null;

  const rels = parseRels(parser, await relsFile.async('string'));
  const doc = parser.parse(await docFile.async('string')) as Record<string, unknown>;
  const candidates: DrawingCandidate[] = [];
  collectWordDrawings(doc, candidates, { inline: 0 });
  if (candidates.length === 0) return null;

  const wantId = req.shapeId ? String(req.shapeId).trim() : '';
  const wantName = req.shapeName ? String(req.shapeName).trim() : '';
  const wantInline =
    typeof req.inlineIndex === 'number' && Number.isFinite(req.inlineIndex) && req.inlineIndex >= 1
      ? Math.floor(req.inlineIndex)
      : 0;

  let matched: DrawingCandidate | undefined;
  let matchedBy: 'id' | 'name' | 'inlineIndex' | undefined;
  if (wantId) {
    // Explicit shapeId must never silently degrade to name or ordinal lookup on stale ID
    matched = candidates.find((c) => c.id === wantId);
    if (!matched) return null;
    matchedBy = 'id';
  } else if (wantName) {
    const byName = candidates.filter((c) => c.name.trim() === wantName);
    if (byName.length === 0) return null;
    if (byName.length > 1) {
      throw new Error(
        `文档中存在 ${byName.length} 个同名图片对象「${wantName}」（shapeId: ${byName.map((b) => b.id).join(', ')}），请指定精确 shapeId`,
      );
    }
    matched = byName[0];
    matchedBy = 'name';
  } else if (wantInline > 0) {
    matched = candidates.find((c) => c.isInline && c.inlineOrdinal === wantInline);
    if (!matched) return null;
    matchedBy = 'inlineIndex';
  } else {
    return null;
  }

  if (!matched) return null;

  const rawTarget = rels.get(matched.embedId);
  if (!rawTarget) return null;
  const mediaPath = resolveZipPath('word', rawTarget);
  const mediaFile = zip.file(mediaPath);
  if (!mediaFile) return null;

  return {
    mimeType: mimeFromExt(mediaPath),
    dataBase64: await mediaFile.async('base64'),
    fileName: mediaPath.split('/').pop() || 'word-image.png',
    shapeId: matched.id || undefined,
    shapeName: matched.name || undefined,
    matchedBy,
    crop: matched.crop,
  };
}

interface ExcelBlipCandidate {
  id: string;
  name: string;
  embedId: string;
  crop?: ExtractedShapeImage['crop'];
}

function collectExcelDrawingBlips(node: unknown, out: ExcelBlipCandidate[]): void {
  if (!node || typeof node !== 'object') return;
  if (Array.isArray(node)) {
    for (const item of node) collectExcelDrawingBlips(item, out);
    return;
  }
  const obj = node as Record<string, unknown>;

  for (const pic of getChildrenByLocalName(obj, 'pic')) {
    const nv = getChildByLocalName(pic, 'nvPicPr');
    const cNvPr = getChildByLocalName(nv, 'cNvPr');
    const id = cNvPr?.['@_id'] !== undefined ? String(cNvPr['@_id']) : '';
    const name = typeof cNvPr?.['@_name'] === 'string' ? cNvPr['@_name'] : '';
    const blipFill = getChildByLocalName(pic, 'blipFill');
    const blip = getChildByLocalName(blipFill, 'blip');
    const embedId = getRelAttr(blip, 'embed');
    if (embedId) {
      out.push({ id, name, embedId, crop: parseCrop(blipFill) });
    }
  }

  for (const sp of getChildrenByLocalName(obj, 'sp')) {
    const nv = getChildByLocalName(sp, 'nvSpPr');
    const cNvPr = getChildByLocalName(nv, 'cNvPr');
    const id = cNvPr?.['@_id'] !== undefined ? String(cNvPr['@_id']) : '';
    const name = typeof cNvPr?.['@_name'] === 'string' ? cNvPr['@_name'] : '';
    const spPr = getChildByLocalName(sp, 'spPr');
    const blipFill = getChildByLocalName(spPr, 'blipFill');
    const blip = getChildByLocalName(blipFill, 'blip');
    const embedId = getRelAttr(blip, 'embed');
    if (embedId) {
      out.push({ id, name, embedId, crop: parseCrop(blipFill) });
    }
  }

  for (const grp of getChildrenByLocalName(obj, 'grpSp')) {
    collectExcelDrawingBlips(grp, out);
  }
  for (const anchorLocal of ['twoCellAnchor', 'oneCellAnchor', 'absoluteAnchor'] as const) {
    for (const anchor of getChildrenByLocalName(obj, anchorLocal)) {
      collectExcelDrawingBlips(anchor, out);
    }
  }
  for (const alt of getChildrenByLocalName(obj, 'AlternateContent')) {
    const before = out.length;
    for (const choice of getChildrenByLocalName(alt, 'Choice')) {
      collectExcelDrawingBlips(choice, out);
    }
    if (out.length === before) {
      for (const fallback of getChildrenByLocalName(alt, 'Fallback')) {
        collectExcelDrawingBlips(fallback, out);
      }
    }
  }
}

export async function extractExcelShapeImageFromXlsx(
  base64Xlsx: string,
  req: { sheetName?: string; shapeId?: string; shapeName?: string },
): Promise<ExtractedShapeImage | null> {
  const zip = await JSZip.loadAsync(Buffer.from(base64Xlsx, 'base64'));
  const parser = new XMLParser({
    ignoreAttributes: false,
    attributeNamePrefix: '@_',
  });

  const wbFile = zip.file('xl/workbook.xml');
  const wbRelsFile = zip.file('xl/_rels/workbook.xml.rels');
  if (!wbFile || !wbRelsFile) return null;

  const wbDoc = parser.parse(await wbFile.async('string')) as Record<string, unknown>;
  const wbRels = parseRels(parser, await wbRelsFile.async('string'));
  const wbRoot = getChildByLocalName(wbDoc, 'workbook');
  const sheetsRoot = getChildByLocalName(wbRoot, 'sheets');
  const sheets = getChildrenByLocalName(sheetsRoot, 'sheet');
  if (sheets.length === 0) return null;

  const explicitSheetName = req.sheetName ? String(req.sheetName).trim() : '';
  let sheetsToCheck: Record<string, unknown>[];
  if (explicitSheetName) {
    sheetsToCheck = sheets.filter(
      (s) => String(s['@_name'] || '').toLowerCase() === explicitSheetName.toLowerCase(),
    );
    if (sheetsToCheck.length === 0) {
      throw new Error(`未找到指定工作表「${explicitSheetName}」（当前工作簿无此表，已拒绝跨表回退提取图片）`);
    }
  } else {
    sheetsToCheck = sheets;
  }

  const wantId = req.shapeId ? String(req.shapeId).trim() : '';
  const wantName = req.shapeName ? String(req.shapeName).trim() : '';
  if (!wantId && !wantName) return null;

  const matchedBy: 'id' | 'name' = wantId ? 'id' : 'name';
  const allMatches: Array<{
    sheetName: string;
    candidate: ExcelBlipCandidate;
    mediaPath: string;
  }> = [];

  for (const s of sheetsToCheck) {
    const resolvedSheetName = String(s['@_name'] || '');
    const rId = getRelAttr(s, 'id');
    const relTarget = rId ? wbRels.get(rId) : undefined;
    if (!relTarget) continue;
    const sheetPath = resolveZipPath('xl', relTarget);
    const sheetFile = zip.file(sheetPath);
    if (!sheetFile) continue;

    const sheetDir = sheetPath.slice(0, sheetPath.lastIndexOf('/'));
    const sheetBase = sheetPath.slice(sheetPath.lastIndexOf('/') + 1);
    const sheetRelsFile = zip.file(`${sheetDir}/_rels/${sheetBase}.rels`);
    if (!sheetRelsFile) continue;
    const sheetRels = parseRels(parser, await sheetRelsFile.async('string'));

    const sheetDoc = parser.parse(await sheetFile.async('string')) as Record<string, unknown>;
    const ws = getChildByLocalName(sheetDoc, 'worksheet');
    const drawingNodes = getChildrenByLocalName(ws, 'drawing');
    for (const drawingNode of drawingNodes) {
      const drawRid = getRelAttr(drawingNode, 'id');
      const drawTarget = drawRid ? sheetRels.get(drawRid) : undefined;
      if (!drawTarget) continue;

      const drawingPath = resolveZipPath(sheetDir, drawTarget);
      const drawingFile = zip.file(drawingPath);
      const drawDir = drawingPath.slice(0, drawingPath.lastIndexOf('/'));
      const drawBase = drawingPath.slice(drawingPath.lastIndexOf('/') + 1);
      const drawRelsFile = zip.file(`${drawDir}/_rels/${drawBase}.rels`);
      if (!drawingFile || !drawRelsFile) continue;

      const drawRels = parseRels(parser, await drawRelsFile.async('string'));
      const drawDoc = parser.parse(await drawingFile.async('string')) as Record<string, unknown>;
      const wsDr = getChildByLocalName(drawDoc, 'wsDr');
      const candidates: ExcelBlipCandidate[] = [];
      collectExcelDrawingBlips(wsDr, candidates);

      // Explicit shapeId never degrades to name-based lookup when missing
      const hits = wantId
        ? candidates.filter((c) => c.id === wantId)
        : candidates.filter((c) => c.name.trim() === wantName);

      for (const hit of hits) {
        const mediaTarget = drawRels.get(hit.embedId);
        if (!mediaTarget) continue;
        const mediaPath = resolveZipPath(drawDir, mediaTarget);
        if (!zip.file(mediaPath)) continue;
        allMatches.push({ sheetName: resolvedSheetName, candidate: hit, mediaPath });
      }
    }
  }

  if (allMatches.length === 0) return null;
  if (allMatches.length > 1) {
    const desc = allMatches
      .map((m) => `${m.sheetName}#${m.candidate.id || '?'}(${m.candidate.name || '未命名'})`)
      .join('、');
    throw new Error(
      `工作簿中匹配到 ${allMatches.length} 个候选图片对象（${desc}），存在歧义，请明确指定工作表名与精确 shapeId`,
    );
  }

  const chosen = allMatches[0]!;
  const mediaFile = zip.file(chosen.mediaPath);
  if (!mediaFile) return null;

  return {
    mimeType: mimeFromExt(chosen.mediaPath),
    dataBase64: await mediaFile.async('base64'),
    fileName: chosen.mediaPath.split('/').pop() || 'excel-image.png',
    sheetName: chosen.sheetName || undefined,
    shapeId: chosen.candidate.id || undefined,
    shapeName: chosen.candidate.name || undefined,
    matchedBy,
    crop: chosen.candidate.crop,
  };
}
