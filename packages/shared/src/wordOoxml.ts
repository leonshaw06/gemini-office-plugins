export type WordRevisionStatus = 'none' | 'deleted' | 'inserted' | 'modified';

export interface WordRevisionSegment {
  kind: 'normal' | 'insert' | 'delete';
  text: string;
}

export interface ParsedWordParagraphRevision {
  /** Effective current text (normal + inserted, excluding deleted / moveFrom). */
  currentText: string;
  /** Original text before pending revisions (normal + deleted, excluding inserted / moveTo). */
  originalText: string;
  /** Concatenated deleted text from <w:del>, <w:moveFrom>, and <w:delText>. */
  deletedText: string;
  /** Concatenated inserted text from <w:ins> and <w:moveTo>. */
  insertedText: string;
  /** Distinct contiguous deleted text spans. */
  deletedSegments: string[];
  /** Distinct contiguous inserted text spans. */
  insertedSegments: string[];
  /** Ordered contiguous text segments across the paragraph. */
  segments: WordRevisionSegment[];
  /** Revision state classification for this paragraph or range. */
  revisionStatus: WordRevisionStatus;
  /** Inline annotated view using [-deleted-] and {+inserted+}. */
  annotatedText: string;
  /** True when the paragraph mark (<w:pPr><w:rPr><w:del/> or <w:moveFrom/>) is marked deleted. */
  paragraphMarkDeleted: boolean;
  /** True when the paragraph mark (<w:pPr><w:rPr><w:ins/> or <w:moveTo/>) is marked inserted. */
  paragraphMarkInserted: boolean;
  /** True when any text deletion/insertion or paragraph-mark revision markup exists. */
  hasTextRevisions: boolean;
  /** Internal structural flag: whether this <w:p> lived inside a <w:tc> table cell. */
  inTableCell?: boolean;
}

interface XmlToken {
  type: 'open' | 'close' | 'self' | 'text';
  name: string;
  attrs: string;
  text: string;
}

const SKIP_SUBTREE_TAGS = new Set([
  'w:instrText',
  'w:delInstrText',
  'w:rPrChange',
  'w:pPrChange',
  'w:sectPrChange',
  'w:tblPrChange',
  'w:trPrChange',
  'w:tcPrChange',
  'w:tblGridChange',
  'w:numberingChange',
  'w:drawing',
  'w:pict',
  'w:txbxContent',
  'w:object',
  'mc:Fallback',
  'm:ctrlPr',
  'w:rt',
  'w:rubyPr',
  'w:footnoteReference',
  'w:endnoteReference',
  'w:commentReference',
]);

function decodeXmlEntities(raw: string): string {
  if (!raw.includes('&')) return raw;
  return raw.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (match, body: string) => {
    switch (body) {
      case 'amp':
        return '&';
      case 'lt':
        return '<';
      case 'gt':
        return '>';
      case 'quot':
        return '"';
      case 'apos':
        return "'";
      default: {
        if (body.startsWith('#x') || body.startsWith('#X')) {
          const code = Number.parseInt(body.slice(2), 16);
          if (Number.isFinite(code) && code >= 0 && code <= 0x10ffff) {
            return String.fromCodePoint(code);
          }
        } else if (body.startsWith('#')) {
          const code = Number.parseInt(body.slice(1), 10);
          if (Number.isFinite(code) && code >= 0 && code <= 0x10ffff) {
            return String.fromCodePoint(code);
          }
        }
        return match;
      }
    }
  });
}

function getXmlAttr(attrs: string, attrName: string): string | undefined {
  if (!attrs) return undefined;
  const escaped = attrName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const re = new RegExp(`(?:^|\\s)${escaped}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`);
  const m = re.exec(attrs);
  if (!m) return undefined;
  return decodeXmlEntities(m[1] ?? m[2] ?? '');
}

/**
 * Lightweight, quote-aware XML tokenizer that safely handles '>' inside attribute values,
 * XML comments, processing instructions, CDATA sections, and self-closing tags.
 */
function tokenizeXml(xml: string): XmlToken[] {
  const tokens: XmlToken[] = [];
  const len = xml.length;
  let i = 0;

  while (i < len) {
    const lt = xml.indexOf('<', i);
    if (lt < 0) {
      if (i < len) {
        tokens.push({ type: 'text', name: '', attrs: '', text: xml.slice(i) });
      }
      break;
    }

    if (lt > i) {
      tokens.push({ type: 'text', name: '', attrs: '', text: xml.slice(i, lt) });
    }

    if (xml.startsWith('<!--', lt)) {
      const end = xml.indexOf('-->', lt + 4);
      i = end < 0 ? len : end + 3;
      continue;
    }

    if (xml.startsWith('<![CDATA[', lt)) {
      const end = xml.indexOf(']]>', lt + 9);
      if (end < 0) {
        tokens.push({ type: 'text', name: '', attrs: '', text: xml.slice(lt + 9) });
        break;
      }
      tokens.push({ type: 'text', name: '', attrs: '', text: xml.slice(lt + 9, end) });
      i = end + 3;
      continue;
    }

    if (xml.startsWith('<?', lt)) {
      const end = xml.indexOf('?>', lt + 2);
      i = end < 0 ? len : end + 2;
      continue;
    }

    if (xml.startsWith('<!', lt)) {
      // DOCTYPE or declaration
      let pos = lt + 2;
      let quote: string | null = null;
      let depth = 1;
      while (pos < len && depth > 0) {
        const ch = xml[pos]!;
        if (quote) {
          if (ch === quote) quote = null;
        } else if (ch === '"' || ch === "'") {
          quote = ch;
        } else if (ch === '<') {
          depth += 1;
        } else if (ch === '>') {
          depth -= 1;
        }
        pos += 1;
      }
      i = pos;
      continue;
    }

    // Scan tag until unquoted '>'
    let pos = lt + 1;
    let quote: string | null = null;
    while (pos < len) {
      const ch = xml[pos]!;
      if (quote) {
        if (ch === quote) quote = null;
      } else if (ch === '"' || ch === "'") {
        quote = ch;
      } else if (ch === '>') {
        break;
      }
      pos += 1;
    }

    if (pos >= len) break;

    const inner = xml.slice(lt + 1, pos).trim();
    i = pos + 1;
    if (!inner) continue;

    if (inner.startsWith('/')) {
      const closeName = inner.slice(1).trim().split(/\s/)[0] || '';
      if (closeName) {
        tokens.push({ type: 'close', name: closeName, attrs: '', text: '' });
      }
      continue;
    }

    const isSelf = inner.endsWith('/');
    const body = isSelf ? inner.slice(0, -1).trim() : inner;
    const spaceIdx = body.search(/\s/);
    const name = spaceIdx < 0 ? body : body.slice(0, spaceIdx);
    const attrs = spaceIdx < 0 ? '' : body.slice(spaceIdx + 1);
    if (name) {
      tokens.push({ type: isSelf ? 'self' : 'open', name, attrs, text: '' });
    }
  }

  return tokens;
}

/**
 * Extracts the XML substring of the main Word document part (/word/document.xml)
 * from a Flat OPC <pkg:package> returned by Word's getOoxml().
 * If the input is already a raw <w:document>, <w:body>, or <w:p> fragment, returns it as-is.
 */
function extractMainDocumentXml(ooxml: string): string {
  if (!ooxml) return '';
  if (!ooxml.includes('<pkg:package') && !ooxml.includes('<pkg:part')) {
    return ooxml;
  }

  // Locate the <pkg:part> for /word/document.xml (or main document contentType) directly
  // without tokenizing unrelated package parts (styles, themes, fonts, binary images).
  let searchPos = 0;
  while (searchPos < ooxml.length) {
    const partStart = ooxml.indexOf('<pkg:part', searchPos);
    if (partStart < 0) break;
    let tagEnd = partStart + 9;
    let quote: string | null = null;
    while (tagEnd < ooxml.length) {
      const ch = ooxml[tagEnd]!;
      if (quote) {
        if (ch === quote) quote = null;
      } else if (ch === '"' || ch === "'") {
        quote = ch;
      } else if (ch === '>') {
        break;
      }
      tagEnd += 1;
    }
    if (tagEnd >= ooxml.length) break;
    const attrs = ooxml.slice(partStart + 9, tagEnd);
    const partName = (getXmlAttr(attrs, 'pkg:name') || '').toLowerCase();
    const contentType = (getXmlAttr(attrs, 'pkg:contentType') || '').toLowerCase();
    const isMainDoc =
      partName === '/word/document.xml' ||
      partName === 'word/document.xml' ||
      contentType.includes('wordprocessingml.document.main+xml');

    const partClose = ooxml.indexOf('</pkg:part>', tagEnd + 1);
    if (isMainDoc) {
      return partClose >= 0 ? ooxml.slice(tagEnd + 1, partClose) : ooxml.slice(tagEnd + 1);
    }
    searchPos = partClose >= 0 ? partClose + 11 : tagEnd + 1;
  }

  // Fallback: if <w:body> exists directly even without a matching pkg:part header
  const bodyStart = ooxml.indexOf('<w:body');
  if (bodyStart >= 0) {
    const bodyEnd = ooxml.indexOf('</w:body>', bodyStart);
    return bodyEnd >= 0 ? ooxml.slice(bodyStart, bodyEnd + 9) : ooxml.slice(bodyStart);
  }
  return '';
}

function finalizeParagraph(
  rawSegments: WordRevisionSegment[],
  paragraphMarkDeleted: boolean,
  paragraphMarkInserted: boolean,
  inTableCell: boolean,
): ParsedWordParagraphRevision {
  const segments: WordRevisionSegment[] = [];
  for (const seg of rawSegments) {
    if (!seg.text) continue;
    const prev = segments[segments.length - 1];
    if (prev && prev.kind === seg.kind) {
      prev.text += seg.text;
    } else {
      segments.push({ kind: seg.kind, text: seg.text });
    }
  }

  let normalText = '';
  let insertedText = '';
  let deletedText = '';
  let currentText = '';
  let originalText = '';
  const deletedSegments: string[] = [];
  const insertedSegments: string[] = [];

  for (const seg of segments) {
    if (seg.kind === 'normal') {
      normalText += seg.text;
      currentText += seg.text;
      originalText += seg.text;
    } else if (seg.kind === 'insert') {
      insertedText += seg.text;
      currentText += seg.text;
      insertedSegments.push(seg.text);
    } else {
      deletedText += seg.text;
      originalText += seg.text;
      deletedSegments.push(seg.text);
    }
  }

  const hasDeletedText = deletedText.length > 0;
  const hasInsertedText = insertedText.length > 0;
  const hasSurvivingText = currentText.trim().length > 0;
  const hasNormalText = normalText.trim().length > 0;
  const hasTextRevisions =
    hasDeletedText || hasInsertedText || paragraphMarkDeleted || paragraphMarkInserted;

  let revisionStatus: WordRevisionStatus;
  if (!hasSurvivingText && (hasDeletedText || paragraphMarkDeleted)) {
    revisionStatus = 'deleted';
  } else if (!hasDeletedText && !hasNormalText && hasInsertedText) {
    revisionStatus = 'inserted';
  } else if (hasTextRevisions) {
    revisionStatus = 'modified';
  } else {
    revisionStatus = 'none';
  }

  const annotatedText = segments
    .map((s) =>
      s.kind === 'delete'
        ? `[-${s.text}-]`
        : s.kind === 'insert'
          ? `{+${s.text}+}`
          : s.text,
    )
    .join('');

  return {
    currentText,
    originalText,
    deletedText,
    insertedText,
    deletedSegments,
    insertedSegments,
    segments,
    revisionStatus,
    annotatedText,
    paragraphMarkDeleted,
    paragraphMarkInserted,
    hasTextRevisions,
    inTableCell,
  };
}

/**
 * Parses all <w:p> paragraphs from a Word OOXML package or WordprocessingML fragment,
 * accurately separating surviving current text from Track Changes deletions (<w:del>,
 * <w:moveFrom>, <w:delText>, deleted paragraph marks) and insertions (<w:ins>, <w:moveTo>).
 */
export function parseWordOoxmlParagraphs(ooxml: string): ParsedWordParagraphRevision[] {
  const mainXml = extractMainDocumentXml(ooxml);
  if (!mainXml) return [];

  const tokens = tokenizeXml(mainXml);
  const hasBodyTag = tokens.some((t) => t.type === 'open' && t.name === 'w:body');
  let insideBody = !hasBodyTag;

  const results: ParsedWordParagraphRevision[] = [];

  // Per-paragraph parsing state
  let inParagraph = false;
  let paragraphDepth = 0; // nested depth relative to active <w:p>
  let tableCellDepth = 0;
  let skipDepth = 0;
  let inPPr = false;
  let pPrDepth = 0;
  let inPPrRPr = false;
  let pPrRPrDepth = 0;
  let delDepth = 0;
  let insDepth = 0;
  let activeTextTag: 'w:t' | 'w:delText' | 'm:t' | null = null;
  let textBuffer = '';

  let currentSegments: WordRevisionSegment[] = [];
  let paragraphMarkDeleted = false;
  let paragraphMarkInserted = false;
  let paragraphInTableCell = false;

  const pushText = (text: string, forceDeleted = false) => {
    if (!text) return;
    const kind: WordRevisionSegment['kind'] =
      forceDeleted || delDepth > 0 ? 'delete' : insDepth > 0 ? 'insert' : 'normal';
    currentSegments.push({ kind, text });
  };

  for (const tok of tokens) {
    if (!insideBody) {
      if (tok.type === 'open' && tok.name === 'w:body') {
        insideBody = true;
      }
      continue;
    }

    if (hasBodyTag && tok.type === 'close' && tok.name === 'w:body') {
      break;
    }

    // Track whether we are inside a table cell (even outside <w:p>)
    if (!inParagraph) {
      if (tok.type === 'open' && tok.name === 'w:tc') {
        tableCellDepth += 1;
        continue;
      }
      if (tok.type === 'close' && tok.name === 'w:tc') {
        tableCellDepth = Math.max(0, tableCellDepth - 1);
        continue;
      }
      if (tok.type === 'open' && tok.name === 'w:p') {
        inParagraph = true;
        paragraphDepth = 1;
        skipDepth = 0;
        inPPr = false;
        pPrDepth = 0;
        inPPrRPr = false;
        pPrRPrDepth = 0;
        delDepth = 0;
        insDepth = 0;
        activeTextTag = null;
        textBuffer = '';
        currentSegments = [];
        paragraphMarkDeleted = false;
        paragraphMarkInserted = false;
        paragraphInTableCell = tableCellDepth > 0;
        continue;
      }
      if (tok.type === 'self' && tok.name === 'w:p') {
        results.push(finalizeParagraph([], false, false, tableCellDepth > 0));
        continue;
      }
      continue;
    }

    // Inside an active <w:p>
    if (skipDepth > 0) {
      if (tok.type === 'open') {
        skipDepth += 1;
        paragraphDepth += 1;
      } else if (tok.type === 'close') {
        skipDepth -= 1;
        paragraphDepth -= 1;
        if (paragraphDepth <= 0) {
          results.push(
            finalizeParagraph(
              currentSegments,
              paragraphMarkDeleted,
              paragraphMarkInserted,
              paragraphInTableCell,
            ),
          );
          inParagraph = false;
        }
      }
      continue;
    }

    if (tok.type === 'text') {
      if (activeTextTag) {
        textBuffer += decodeXmlEntities(tok.text);
      }
      continue;
    }

    if (tok.type === 'self') {
      // Check paragraph mark revision markers inside <w:pPr><w:rPr>
      if (inPPrRPr) {
        if (tok.name === 'w:del' || tok.name === 'w:moveFrom') {
          paragraphMarkDeleted = true;
        } else if (tok.name === 'w:ins' || tok.name === 'w:moveTo') {
          paragraphMarkInserted = true;
        }
        continue;
      }
      if (inPPr) continue;

      if (tok.name === 'w:tab') {
        pushText('\t');
      } else if (tok.name === 'w:br' || tok.name === 'w:cr') {
        pushText('\n');
      } else if (tok.name === 'w:noBreakHyphen') {
        pushText('-');
      }
      continue;
    }

    if (tok.type === 'open') {
      paragraphDepth += 1;

      if (SKIP_SUBTREE_TAGS.has(tok.name)) {
        skipDepth = 1;
        continue;
      }

      if (paragraphDepth === 2 && tok.name === 'w:pPr') {
        inPPr = true;
        pPrDepth = 1;
        continue;
      }

      if (inPPr) {
        pPrDepth += 1;
        if (!inPPrRPr && pPrDepth === 2 && tok.name === 'w:rPr') {
          inPPrRPr = true;
          pPrRPrDepth = 1;
        } else if (inPPrRPr) {
          pPrRPrDepth += 1;
          if (tok.name === 'w:del' || tok.name === 'w:moveFrom') {
            paragraphMarkDeleted = true;
          } else if (tok.name === 'w:ins' || tok.name === 'w:moveTo') {
            paragraphMarkInserted = true;
          }
        }
        continue;
      }

      if (tok.name === 'w:del' || tok.name === 'w:moveFrom') {
        delDepth += 1;
        continue;
      }
      if (tok.name === 'w:ins' || tok.name === 'w:moveTo') {
        insDepth += 1;
        continue;
      }
      if (tok.name === 'w:t' || tok.name === 'w:delText' || tok.name === 'm:t') {
        activeTextTag = tok.name;
        textBuffer = '';
        continue;
      }
      if (tok.name === 'w:tab') {
        pushText('\t');
      } else if (tok.name === 'w:br' || tok.name === 'w:cr') {
        pushText('\n');
      } else if (tok.name === 'w:noBreakHyphen') {
        pushText('-');
      }
      continue;
    }

    if (tok.type === 'close') {
      if (activeTextTag && tok.name === activeTextTag) {
        pushText(textBuffer, activeTextTag === 'w:delText');
        activeTextTag = null;
        textBuffer = '';
      } else if (inPPr) {
        if (inPPrRPr) {
          pPrRPrDepth -= 1;
          if (pPrRPrDepth <= 0) {
            inPPrRPr = false;
            pPrRPrDepth = 0;
          }
        }
        pPrDepth -= 1;
        if (pPrDepth <= 0) {
          inPPr = false;
          pPrDepth = 0;
        }
      } else if (tok.name === 'w:del' || tok.name === 'w:moveFrom') {
        delDepth = Math.max(0, delDepth - 1);
      } else if (tok.name === 'w:ins' || tok.name === 'w:moveTo') {
        insDepth = Math.max(0, insDepth - 1);
      }

      paragraphDepth -= 1;
      if (paragraphDepth <= 0) {
        results.push(
          finalizeParagraph(
            currentSegments,
            paragraphMarkDeleted,
            paragraphMarkInserted,
            paragraphInTableCell,
          ),
        );
        inParagraph = false;
      }
    }
  }

  return results;
}

/**
 * Merges multiple parsed paragraphs (e.g. from a multi-paragraph selection or TrackedChange range)
 * into a single summary view.
 */
export function mergeParsedWordParagraphs(
  paragraphs: ParsedWordParagraphRevision[],
): ParsedWordParagraphRevision | null {
  if (paragraphs.length === 0) return null;
  if (paragraphs.length === 1) return paragraphs[0]!;

  const combinedSegments: WordRevisionSegment[] = [];
  let anyMarkDeleted = false;
  let anyMarkInserted = false;

  for (let i = 0; i < paragraphs.length; i++) {
    const p = paragraphs[i]!;
    if (p.paragraphMarkDeleted) anyMarkDeleted = true;
    if (p.paragraphMarkInserted) anyMarkInserted = true;

    if (i > 0) {
      // Represent the line break between paragraphs according to the previous paragraph's state
      const prev = paragraphs[i - 1]!;
      const breakKind: WordRevisionSegment['kind'] =
        prev.paragraphMarkDeleted || prev.revisionStatus === 'deleted'
          ? 'delete'
          : prev.paragraphMarkInserted || prev.revisionStatus === 'inserted'
            ? 'insert'
            : 'normal';
      combinedSegments.push({ kind: breakKind, text: '\n' });
    }
    combinedSegments.push(...p.segments);
  }

  const merged = finalizeParagraph(combinedSegments, anyMarkDeleted, anyMarkInserted, false);
  // Trim leading/trailing synthetic newlines that only occur when an entire edge paragraph was deleted
  const activeLines = paragraphs
    .filter((p) => p.revisionStatus !== 'deleted')
    .map((p) => p.currentText);
  const currentText = activeLines.join('\n');

  const allDeleted = paragraphs.every(
    (p) => p.revisionStatus === 'deleted' || (!p.currentText.trim() && !p.hasTextRevisions),
  ) && paragraphs.some((p) => p.revisionStatus === 'deleted');
  const allInserted = paragraphs.every(
    (p) => p.revisionStatus === 'inserted' || (!p.currentText.trim() && !p.hasTextRevisions),
  ) && paragraphs.some((p) => p.revisionStatus === 'inserted');
  const anyRevisions = paragraphs.some((p) => p.revisionStatus !== 'none' || p.hasTextRevisions);

  return {
    ...merged,
    currentText,
    revisionStatus: allDeleted
      ? 'deleted'
      : allInserted
        ? 'inserted'
        : anyRevisions
          ? 'modified'
          : 'none',
  };
}

/**
 * Parses the OOXML returned by `paragraph.getOoxml()` for a single Word paragraph.
 * Automatically ignores the mandatory empty trailing `<w:p/>` that Word appends after `<w:tbl>`
 * when extracting a paragraph located inside a table cell.
 */
export function parseWordSingleParagraphOoxml(ooxml: string): ParsedWordParagraphRevision | null {
  let paragraphs = parseWordOoxmlParagraphs(ooxml);
  if (paragraphs.length === 0) return null;

  if (paragraphs.length > 1 && paragraphs.some((p) => p.inTableCell)) {
    const trimmed = paragraphs.filter(
      (p, idx) =>
        !(
          idx === paragraphs.length - 1 &&
          !p.inTableCell &&
          !p.currentText &&
          !p.hasTextRevisions
        ),
    );
    if (trimmed.length > 0) {
      paragraphs = trimmed;
    }
  }

  return paragraphs.length === 1 ? paragraphs[0]! : mergeParsedWordParagraphs(paragraphs);
}

/**
 * Parses the OOXML returned by `range.getOoxml()` (e.g. a user selection or TrackedChange range).
 */
export function parseWordRangeOoxml(ooxml: string): ParsedWordParagraphRevision | null {
  const paragraphs = parseWordOoxmlParagraphs(ooxml);
  return mergeParsedWordParagraphs(paragraphs);
}
