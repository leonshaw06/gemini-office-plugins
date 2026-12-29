import type { OfficeHostType } from './types.js';

export type CitationTarget =
  | { host: 'word'; kind: 'paragraph'; index: number; label: string }
  | { host: 'word'; kind: 'search'; query: string; label: string }
  | { host: 'excel'; kind: 'range'; address: string; label: string }
  | { host: 'powerpoint'; kind: 'slide'; slideIndex: number; shapeId?: string; label: string }
  | { host: 'pdf'; kind: 'page'; page: number; search?: string; label: string };

export type ParsedSegment =
  | { type: 'text'; text: string }
  | { type: 'citation'; raw: string; target: CitationTarget };

const CITATION_REGEX = /\[\[(word|excel|ppt|pdf):([^\]]+)\]\]/g;

/**
 * Parses structured clickable citation tokens emitted by the model:
 * - [[word:p:12|第12段]]
 * - [[word:search:违约责任|违约责任条款]]
 * - [[excel:Sheet1!B4:D10|Q4收入]]
 * - [[excel:A|B!C1:D2|汇总]] (supports sheet names containing `|`)
 * - [[ppt:slide:3|第3页]] or [[ppt:slide:3:shape-1|第3页标题]]
 * - [[pdf:page:3|第3页]] or [[pdf:page:3:关键词|第3页·关键词]]
 */
export function parseCitations(input: string): ParsedSegment[] {
  const segments: ParsedSegment[] = [];
  let lastIndex = 0;

  for (const match of input.matchAll(CITATION_REGEX)) {
    const full = match[0];
    const hostToken = match[1];
    const rawBody = match[2] ?? '';
    let locator = '';
    let customLabel: string | undefined;

    if (hostToken === 'excel') {
      const lastPipe = rawBody.lastIndexOf('|');
      if (lastPipe >= 0) {
        const left = rawBody.slice(0, lastPipe).trim();
        const right = rawBody.slice(lastPipe + 1).trim();
        // If `|` sits inside the sheet name before `!` and there is no trailing `|label`,
        // keep the full `Sheet|Name!A1` as the locator without truncating.
        if (!left.includes('!') && right.includes('!')) {
          locator = rawBody.trim();
        } else {
          locator = left;
          customLabel = right || undefined;
        }
      } else {
        locator = rawBody.trim();
      }
    } else {
      const firstPipe = rawBody.indexOf('|');
      if (firstPipe >= 0) {
        locator = rawBody.slice(0, firstPipe).trim();
        customLabel = rawBody.slice(firstPipe + 1).trim() || undefined;
      } else {
        locator = rawBody.trim();
      }
    }
    const start = match.index ?? 0;

    if (start > lastIndex) {
      segments.push({ type: 'text', text: input.slice(lastIndex, start) });
    }

    const target = parseSingleCitation(hostToken, locator, customLabel);
    if (target) {
      segments.push({ type: 'citation', raw: full, target });
    } else {
      segments.push({ type: 'text', text: full });
    }

    lastIndex = start + full.length;
  }

  if (lastIndex < input.length) {
    segments.push({ type: 'text', text: input.slice(lastIndex) });
  }

  return segments;
}

function parseSingleCitation(
  hostToken: string | undefined,
  locator: string,
  customLabel?: string,
): CitationTarget | null {
  if (hostToken === 'word') {
    if (locator.startsWith('p:')) {
      const idx = Number.parseInt(locator.slice(2), 10);
      if (Number.isFinite(idx) && idx >= 0) {
        return {
          host: 'word',
          kind: 'paragraph',
          index: idx,
          label: customLabel || `段落 #${idx + 1}`,
        };
      }
    }
    if (locator.startsWith('search:')) {
      const query = locator.slice(7).trim();
      if (query) {
        return {
          host: 'word',
          kind: 'search',
          query,
          label: customLabel || query.slice(0, 20),
        };
      }
    }
    return null;
  }

  if (hostToken === 'excel') {
    if (locator.length > 0) {
      return {
        host: 'excel',
        kind: 'range',
        address: locator,
        label: customLabel || locator,
      };
    }
    return null;
  }

  if (hostToken === 'ppt') {
    if (locator.startsWith('slide:')) {
      const parts = locator.slice(6).split(':');
      const slideNum = Number.parseInt(parts[0] ?? '', 10);
      if (Number.isFinite(slideNum) && slideNum >= 1) {
        const shapeId = parts[1]?.trim() || undefined;
        return {
          host: 'powerpoint',
          kind: 'slide',
          slideIndex: slideNum,
          shapeId,
          label: customLabel || `第 ${slideNum} 页`,
        };
      }
    }
    return null;
  }

  if (hostToken === 'pdf') {
    let rest = '';
    if (locator.startsWith('page:')) {
      rest = locator.slice(5);
    } else if (locator.startsWith('p:')) {
      rest = locator.slice(2);
    } else {
      return null;
    }
    const colonIdx = rest.indexOf(':');
    const pageToken = colonIdx >= 0 ? rest.slice(0, colonIdx) : rest;
    const search = colonIdx >= 0 ? rest.slice(colonIdx + 1).trim() || undefined : undefined;
    const pageNum = Number.parseInt(pageToken, 10);
    if (Number.isFinite(pageNum) && pageNum >= 1) {
      return {
        host: 'pdf',
        kind: 'page',
        page: pageNum,
        search,
        label: customLabel || (search ? `第 ${pageNum} 页·${search.slice(0, 12)}` : `第 ${pageNum} 页`),
      };
    }
    return null;
  }

  return null;
}

export function getCitationInstructionForHost(host: OfficeHostType): string {
  switch (host) {
    case 'word':
      return [
        '引用文档具体段落或条款时，请使用可点击引用格式：',
        '- 按段落索引：`[[word:p:0|第1段]]`（索引从 0 开始，与工具返回的 index 一致）',
        '- 按关键词定位：`[[word:search:原文精确短语|显示标签]]`',
      ].join('\n');
    case 'excel':
      return '引用具体单元格或区域时，请使用可点击引用格式：`[[excel:Sheet1!B4:D10]]` 或 `[[excel:Sheet1!B4:D10|标签]]`。';
    case 'powerpoint':
      return '引用具体幻灯片时，请使用可点击引用格式：`[[ppt:slide:3|第3页]]`（页码从 1 开始）。';
    case 'pdf':
      return [
        '引用 PDF 具体页码或原文位置时，请使用可点击引用格式：',
        '- 优先按页码 + 原文短语定位：`[[pdf:page:3:原文精确短语|第3页·关键词]]`（从原文逐字摘取 6–30 字，且不要跨行）',
        '- 仅按页码定位：`[[pdf:page:3|第3页]]`（页码从 1 开始）',
      ].join('\n');
    default:
      return '';
  }
}
