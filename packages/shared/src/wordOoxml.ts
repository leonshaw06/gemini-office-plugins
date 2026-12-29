export type WordRevisionStatus = 'none' | 'deleted' | 'inserted' | 'modified';

export interface WordRevisionSegment {
  kind: 'normal' | 'insert' | 'delete';
  text: string;
}

export interface ParsedWordMathObject {
  /** 0-based ordinal of this formula within the paragraph. */
  index: number;
  /** Structured linearized mathematical expression (or explicit placeholder when unreliable). */
  linearizedText: string;
  /** False when the formula contains unsupported/ambiguous OMML constructs and fell back to a placeholder. */
  reliable: boolean;
  /** Tracked-changes revision state enclosing this formula object. */
  revisionKind: WordRevisionSegment['kind'];
  /** Verbatim original OMML XML substring (<m:oMath>...</m:oMath>). */
  rawOmmlXml: string;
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
  /** True when this paragraph contains one or more native OMML formula objects. */
  hasMath?: boolean;
  /** Structured metadata & verbatim XML for every OMML formula object in this paragraph. */
  mathObjects?: ParsedWordMathObject[];
  /** Internal structural flag: whether this <w:p> lived inside a <w:tc> table cell. */
  inTableCell?: boolean;
}

const NS_WORD = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const NS_MATH = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const NS_MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const NS_PKG = 'http://schemas.microsoft.com/office/2006/xmlPackage';

interface XmlToken {
  type: 'open' | 'close' | 'self' | 'text';
  name: string;
  attrs: string;
  text: string;
  start: number;
  end: number;
}

const SKIP_WORD_LOCAL_TAGS = new Set([
  'instrText',
  'delInstrText',
  'rPrChange',
  'pPrChange',
  'sectPrChange',
  'tblPrChange',
  'trPrChange',
  'tcPrChange',
  'tblGridChange',
  'numberingChange',
  'drawing',
  'pict',
  'txbxContent',
  'object',
  'rt',
  'rubyPr',
  'footnoteReference',
  'endnoteReference',
  'commentReference',
]);

const SKIP_MATH_LOCAL_TAGS = new Set(['ctrlPr']);
const SKIP_MC_LOCAL_TAGS = new Set(['Fallback']);

const MATH_PROPERTY_LOCAL_TAGS = new Set([
  'rPr',
  'ctrlPr',
  'fPr',
  'sSubPr',
  'sSupPr',
  'sSubSupPr',
  'sPrePr',
  'radPr',
  'dPr',
  'naryPr',
  'limLowPr',
  'limUppPr',
  'funcPr',
  'accPr',
  'barPr',
  'boxPr',
  'borderBoxPr',
  'groupChrPr',
  'mPr',
  'mcs',
  'mc',
  'mcPr',
  'argPr',
  'oMathParaPr',
  'eqArrPr',
  'phantPr',
  'sty',
  'nor',
  'lit',
  'scr',
  'brk',
  'aln',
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

function parseXmlAttrs(attrs: string): Array<{ name: string; local: string; prefix: string; value: string }> {
  const out: Array<{ name: string; local: string; prefix: string; value: string }> = [];
  if (!attrs) return out;
  const re = /([A-Za-z_][\w.:-]*)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(attrs)) !== null) {
    const full = m[1]!;
    const colon = full.indexOf(':');
    const prefix = colon >= 0 ? full.slice(0, colon) : '';
    const local = colon >= 0 ? full.slice(colon + 1) : full;
    out.push({
      name: full,
      prefix,
      local,
      value: decodeXmlEntities(m[2] ?? m[3] ?? ''),
    });
  }
  return out;
}

function getXmlAttrByLocalName(attrs: string, localName: string): string | undefined {
  for (const attr of parseXmlAttrs(attrs)) {
    if (attr.local === localName) return attr.value;
  }
  return undefined;
}

function splitQName(rawName: string): { prefix: string; local: string } {
  const colon = rawName.indexOf(':');
  if (colon < 0) return { prefix: '', local: rawName };
  return { prefix: rawName.slice(0, colon), local: rawName.slice(colon + 1) };
}

function applyXmlnsDeclarations(
  parentScope: Map<string, string>,
  attrs: string,
): Map<string, string> {
  if (!attrs || !attrs.includes('xmlns')) return parentScope;
  let nextScope: Map<string, string> | null = null;
  for (const attr of parseXmlAttrs(attrs)) {
    if (attr.name === 'xmlns') {
      if (!nextScope) nextScope = new Map(parentScope);
      nextScope.set('', attr.value);
    } else if (attr.prefix === 'xmlns' && attr.local) {
      if (!nextScope) nextScope = new Map(parentScope);
      nextScope.set(attr.local, attr.value);
    }
  }
  return nextScope ?? parentScope;
}

function resolveElementQName(
  rawName: string,
  nsScope: Map<string, string>,
): { uri: string; local: string; prefix: string } {
  const { prefix, local } = splitQName(rawName);
  const uri = nsScope.get(prefix) ?? '';
  return { uri, local, prefix };
}

/**
 * Lightweight, quote-aware XML tokenizer that safely handles '>' inside attribute values,
 * XML comments, processing instructions, CDATA sections, and self-closing tags,
 * while preserving exact source offsets.
 */
function tokenizeXml(xml: string): XmlToken[] {
  const tokens: XmlToken[] = [];
  const len = xml.length;
  let i = 0;

  while (i < len) {
    const lt = xml.indexOf('<', i);
    if (lt < 0) {
      if (i < len) {
        tokens.push({ type: 'text', name: '', attrs: '', text: xml.slice(i), start: i, end: len });
      }
      break;
    }

    if (lt > i) {
      tokens.push({ type: 'text', name: '', attrs: '', text: xml.slice(i, lt), start: i, end: lt });
    }

    if (xml.startsWith('<!--', lt)) {
      const end = xml.indexOf('-->', lt + 4);
      i = end < 0 ? len : end + 3;
      continue;
    }

    if (xml.startsWith('<![CDATA[', lt)) {
      const end = xml.indexOf(']]>', lt + 9);
      if (end < 0) {
        tokens.push({ type: 'text', name: '', attrs: '', text: xml.slice(lt + 9), start: lt + 9, end: len });
        break;
      }
      tokens.push({ type: 'text', name: '', attrs: '', text: xml.slice(lt + 9, end), start: lt + 9, end });
      i = end + 3;
      continue;
    }

    if (xml.startsWith('<?', lt)) {
      const end = xml.indexOf('?>', lt + 2);
      i = end < 0 ? len : end + 2;
      continue;
    }

    if (xml.startsWith('<!', lt)) {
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
    const tokEnd = pos + 1;
    i = tokEnd;
    if (!inner) continue;

    if (inner.startsWith('/')) {
      const closeName = inner.slice(1).trim().split(/\s/)[0] || '';
      if (closeName) {
        tokens.push({ type: 'close', name: closeName, attrs: '', text: '', start: lt, end: tokEnd });
      }
      continue;
    }

    const isSelf = inner.endsWith('/');
    const body = isSelf ? inner.slice(0, -1).trim() : inner;
    const spaceIdx = body.search(/\s/);
    const name = spaceIdx < 0 ? body : body.slice(0, spaceIdx);
    const attrs = spaceIdx < 0 ? '' : body.slice(spaceIdx + 1);
    if (name) {
      tokens.push({
        type: isSelf ? 'self' : 'open',
        name,
        attrs,
        text: '',
        start: lt,
        end: tokEnd,
      });
    }
  }

  return tokens;
}

/**
 * Extracts the XML substring of the main Word document part (/word/document.xml)
 * from a Flat OPC package (<pkg:package> or any valid namespace alias for xmlPackage),
 * also collecting any inherited xmlns bindings from the outer package/part wrappers.
 * If the input is already a raw WordprocessingML document/body/paragraph fragment, returns it as-is.
 */
function extractMainDocumentXml(ooxml: string): { xml: string; inheritedNs: Map<string, string> } {
  const inheritedNs = new Map<string, string>([
    ['w', NS_WORD],
    ['m', NS_MATH],
    ['mc', NS_MC],
    ['pkg', NS_PKG],
  ]);
  if (!ooxml) return { xml: '', inheritedNs };

  // Detect Flat OPC package regardless of prefix alias (e.g. pkg:package, p:package, default xmlns=NS_PKG)
  const pkgOpenMatch = /<([A-Za-z_][\w.-]*:)?package\b([^>]*)>/i.exec(ooxml);
  const partOpenRe = /<((?:[A-Za-z_][\w.-]*:)?)part\b(?=[^>]*\b(?:contentType|name)\s*=)/g;

  if (!pkgOpenMatch && !partOpenRe.test(ooxml)) {
    return { xml: ooxml, inheritedNs };
  }

  let pkgScope = new Map(inheritedNs);
  if (pkgOpenMatch) {
    pkgScope = applyXmlnsDeclarations(pkgScope, pkgOpenMatch[2] || '');
  }

  partOpenRe.lastIndex = 0;
  let searchPos = 0;
  while (searchPos < ooxml.length) {
    partOpenRe.lastIndex = searchPos;
    const m = partOpenRe.exec(ooxml);
    if (!m) break;
    const partStart = m.index;
    const tagPrefixWithColon = m[1] || '';
    const partTagName = `${tagPrefixWithColon}part`;

    let tagEnd = partStart + 1 + partTagName.length;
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

    const attrs = ooxml.slice(partStart + 1 + partTagName.length, tagEnd);
    const partScope = applyXmlnsDeclarations(pkgScope, attrs);
    const qPart = resolveElementQName(partTagName, partScope);

    const closeTag = `</${partTagName}>`;
    const partClose = ooxml.indexOf(closeTag, tagEnd + 1);

    if (qPart.uri === NS_PKG || !qPart.uri) {
      const partName = (getXmlAttrByLocalName(attrs, 'name') || '').toLowerCase();
      const contentType = (getXmlAttrByLocalName(attrs, 'contentType') || '').toLowerCase();
      const isMainDoc =
        partName === '/word/document.xml' ||
        partName === 'word/document.xml' ||
        contentType.includes('wordprocessingml.document.main+xml');

      if (isMainDoc) {
        const inner = partClose >= 0 ? ooxml.slice(tagEnd + 1, partClose) : ooxml.slice(tagEnd + 1);
        return { xml: inner, inheritedNs: partScope };
      }
    }

    searchPos = partClose >= 0 ? partClose + closeTag.length : tagEnd + 1;
  }

  // Fallback: locate a <*:body> element even when Flat OPC part headers were stripped
  const bodyRe = /<((?:[A-Za-z_][\w.-]*:)?)body(?:\s[^>]*)?>/;
  const bm = bodyRe.exec(ooxml);
  if (bm) {
    const bodyTag = `${bm[1] || ''}body`;
    const closeBody = `</${bodyTag}>`;
    const bodyEnd = ooxml.indexOf(closeBody, bm.index);
    const xml = bodyEnd >= 0 ? ooxml.slice(bm.index, bodyEnd + closeBody.length) : ooxml.slice(bm.index);
    return { xml, inheritedNs: pkgScope };
  }

  return { xml: '', inheritedNs: pkgScope };
}

// =========================================================================
// Structured OMML Tree Builder & Linearizer
// =========================================================================

interface OmmlNode {
  uri: string;
  local: string;
  attrs: string;
  children: Array<OmmlNode | string>;
}

function getOmmlChild(node: OmmlNode, local: string): OmmlNode | undefined {
  for (const ch of node.children) {
    if (typeof ch !== 'string' && ch.uri === NS_MATH && ch.local === local) {
      return ch;
    }
  }
  return undefined;
}

function getOmmlChildren(node: OmmlNode, local: string): OmmlNode[] {
  const out: OmmlNode[] = [];
  for (const ch of node.children) {
    if (typeof ch !== 'string' && ch.uri === NS_MATH && ch.local === local) {
      out.push(ch);
    }
  }
  return out;
}

function getOmmlPropVal(prNode: OmmlNode | undefined, childLocal: string): string | undefined {
  if (!prNode) return undefined;
  const child = getOmmlChild(prNode, childLocal);
  if (!child) return undefined;
  return getXmlAttrByLocalName(child.attrs, 'val');
}

function hasBalancedOuterParens(s: string): boolean {
  if (s.length < 2 || s[0] !== '(' || s[s.length - 1] !== ')') return false;
  let depth = 0;
  for (let i = 0; i < s.length; i++) {
    const ch = s[i]!;
    if (ch === '(') depth += 1;
    else if (ch === ')') {
      depth -= 1;
      if (depth === 0 && i < s.length - 1) return false;
    }
  }
  return depth === 0;
}

function wrapMathScript(s: string): string {
  const trimmed = s.trim();
  if (!trimmed) return '';
  if (Array.from(trimmed).length === 1) return trimmed;
  return `{${trimmed}}`;
}

function wrapMathScriptBase(s: string): string {
  const trimmed = s.trim();
  if (!trimmed) return '';
  if (hasBalancedOuterParens(trimmed)) return trimmed;
  // Compound fraction or additive expression as base of sub/sup needs parentheses: (a/b)^2, (x+y)^2
  if (/[\/+\-−=]/.test(trimmed)) {
    return `(${trimmed})`;
  }
  return trimmed;
}

function ommlContainsNestedRevisions(node: OmmlNode): boolean {
  if (
    node.uri === NS_WORD &&
    (node.local === 'del' ||
      node.local === 'moveFrom' ||
      node.local === 'delText' ||
      node.local === 'ins' ||
      node.local === 'moveTo')
  ) {
    return true;
  }
  for (const ch of node.children) {
    if (typeof ch !== 'string' && ommlContainsNestedRevisions(ch)) {
      return true;
    }
  }
  return false;
}

function wrapMathFracOperand(s: string, isDen: boolean): string {
  const trimmed = s.trim();
  if (!trimmed) return '';
  if (hasBalancedOuterParens(trimmed)) return trimmed;
  if (/[+\-−=/,;\s]/.test(trimmed)) {
    return `(${trimmed})`;
  }
  if (isDen && /[*/]/.test(trimmed)) {
    return `(${trimmed})`;
  }
  return trimmed;
}

const NO_SPACE_AFTER_FRAC_RE = /^[+\-−=<>≤≥≠≈,;.:\])}\uFF0C\u3002\uFF1B\uFF09]/;

interface LinearizeResult {
  text: string;
  reliable: boolean;
}

function linearizeOmmlChildren(
  children: Array<OmmlNode | string>,
  formulaIndex: number,
  revisionFilter: 'current' | 'original',
): LinearizeResult {
  let out = '';
  let reliable = true;
  let prevWasFrac = false;

  for (const ch of children) {
    if (typeof ch === 'string') {
      const piece = ch;
      if (piece) {
        if (prevWasFrac && !NO_SPACE_AFTER_FRAC_RE.test(piece.trimStart())) {
          out += ' ';
        }
        out += piece;
        prevWasFrac = false;
      }
      continue;
    }

    const res = linearizeOmmlNode(ch, formulaIndex, revisionFilter);
    if (!res.reliable) reliable = false;
    if (res.text) {
      if (prevWasFrac && !NO_SPACE_AFTER_FRAC_RE.test(res.text.trimStart())) {
        out += ' ';
      }
      out += res.text;
      prevWasFrac = ch.uri === NS_MATH && ch.local === 'f';
    }
  }

  return { text: out, reliable };
}

function linearizeOmmlNode(
  node: OmmlNode,
  formulaIndex: number,
  revisionFilter: 'current' | 'original',
): LinearizeResult {
  // Handle Word revision containers nested inside an OMML formula
  if (node.uri === NS_WORD) {
    if (node.local === 'del' || node.local === 'moveFrom') {
      return revisionFilter === 'original'
        ? linearizeOmmlChildren(node.children, formulaIndex, revisionFilter)
        : { text: '', reliable: true };
    }
    if (node.local === 'ins' || node.local === 'moveTo') {
      return revisionFilter === 'current'
        ? linearizeOmmlChildren(node.children, formulaIndex, revisionFilter)
        : { text: '', reliable: true };
    }
    if (node.local === 't') {
      return { text: node.children.filter((c): c is string => typeof c === 'string').join(''), reliable: true };
    }
    if (node.local === 'delText') {
      return revisionFilter === 'original'
        ? { text: node.children.filter((c): c is string => typeof c === 'string').join(''), reliable: true }
        : { text: '', reliable: true };
    }
    if (SKIP_WORD_LOCAL_TAGS.has(node.local) || node.local === 'rPr' || node.local === 'pPr') {
      return { text: '', reliable: true };
    }
    return linearizeOmmlChildren(node.children, formulaIndex, revisionFilter);
  }

  if (node.uri === NS_MC) {
    if (node.local === 'Fallback') return { text: '', reliable: true };
    return linearizeOmmlChildren(node.children, formulaIndex, revisionFilter);
  }

  if (node.uri !== NS_MATH) {
    return linearizeOmmlChildren(node.children, formulaIndex, revisionFilter);
  }

  if (MATH_PROPERTY_LOCAL_TAGS.has(node.local)) {
    return { text: '', reliable: true };
  }

  switch (node.local) {
    case 'oMath':
    case 'oMathPara':
    case 'r':
    case 'e':
    case 'num':
    case 'den':
    case 'sub':
    case 'sup':
    case 'deg':
    case 'lim':
    case 'fName':
    case 'box':
    case 'borderBox':
      return linearizeOmmlChildren(node.children, formulaIndex, revisionFilter);

    case 'groupChr': {
      const gPr = getOmmlChild(node, 'groupChrPr');
      const chr = getOmmlPropVal(gPr, 'chr') || '\u23DF';
      const pos = (getOmmlPropVal(gPr, 'pos') || 'bot').toLowerCase();
      const eNode = getOmmlChild(node, 'e');
      const eRes = eNode
        ? linearizeOmmlChildren(eNode.children, formulaIndex, revisionFilter)
        : { text: '', reliable: true };
      const inner = eRes.text.trim();
      if (!inner) return { text: '', reliable: eRes.reliable };
      if (chr === '\u23DE' || (pos === 'top' && (chr === '⏞' || chr === '{'))) {
        return { text: `overbrace(${inner})`, reliable: eRes.reliable };
      }
      if (chr === '\u23DF' || (pos === 'bot' && (chr === '⏟' || chr === '}'))) {
        return { text: `underbrace(${inner})`, reliable: eRes.reliable };
      }
      return { text: `${pos === 'top' ? 'over' : 'under'}(${inner}, ${chr})`, reliable: eRes.reliable };
    }

    case 't':
      return {
        text: node.children.filter((c): c is string => typeof c === 'string').join(''),
        reliable: true,
      };

    case 'f': {
      const fPr = getOmmlChild(node, 'fPr');
      const fracType = (getOmmlPropVal(fPr, 'type') || 'bar').toLowerCase();
      const numNode = getOmmlChild(node, 'num');
      const denNode = getOmmlChild(node, 'den');
      const numRes = numNode
        ? linearizeOmmlChildren(numNode.children, formulaIndex, revisionFilter)
        : { text: '', reliable: false };
      const denRes = denNode
        ? linearizeOmmlChildren(denNode.children, formulaIndex, revisionFilter)
        : { text: '', reliable: false };
      const reliable = numRes.reliable && denRes.reliable && Boolean(numRes.text.trim() && denRes.text.trim());
      if (!numRes.text.trim() && !denRes.text.trim()) {
        return { text: '', reliable: true };
      }
      if (fracType === 'nobar') {
        return { text: `binom(${numRes.text.trim()}, ${denRes.text.trim()})`, reliable };
      }
      return {
        text: `${wrapMathFracOperand(numRes.text, false)}/${wrapMathFracOperand(denRes.text, true)}`,
        reliable,
      };
    }

    case 'sSub': {
      const eNode = getOmmlChild(node, 'e');
      const subNode = getOmmlChild(node, 'sub');
      const eRes = eNode ? linearizeOmmlChildren(eNode.children, formulaIndex, revisionFilter) : { text: '', reliable: true };
      const sRes = subNode ? linearizeOmmlChildren(subNode.children, formulaIndex, revisionFilter) : { text: '', reliable: true };
      const subPart = wrapMathScript(sRes.text);
      return {
        text: subPart ? `${wrapMathScriptBase(eRes.text)}_${subPart}` : eRes.text,
        reliable: eRes.reliable && sRes.reliable,
      };
    }

    case 'sSup': {
      const eNode = getOmmlChild(node, 'e');
      const supNode = getOmmlChild(node, 'sup');
      const eRes = eNode ? linearizeOmmlChildren(eNode.children, formulaIndex, revisionFilter) : { text: '', reliable: true };
      const pRes = supNode ? linearizeOmmlChildren(supNode.children, formulaIndex, revisionFilter) : { text: '', reliable: true };
      const supPart = wrapMathScript(pRes.text);
      return {
        text: supPart ? `${wrapMathScriptBase(eRes.text)}^${supPart}` : eRes.text,
        reliable: eRes.reliable && pRes.reliable,
      };
    }

    case 'sSubSup': {
      const eNode = getOmmlChild(node, 'e');
      const subNode = getOmmlChild(node, 'sub');
      const supNode = getOmmlChild(node, 'sup');
      const eRes = eNode ? linearizeOmmlChildren(eNode.children, formulaIndex, revisionFilter) : { text: '', reliable: true };
      const sRes = subNode ? linearizeOmmlChildren(subNode.children, formulaIndex, revisionFilter) : { text: '', reliable: true };
      const pRes = supNode ? linearizeOmmlChildren(supNode.children, formulaIndex, revisionFilter) : { text: '', reliable: true };
      const subPart = wrapMathScript(sRes.text);
      const supPart = wrapMathScript(pRes.text);
      const base = subPart || supPart ? wrapMathScriptBase(eRes.text) : eRes.text;
      return {
        text: `${base}${subPart ? `_${subPart}` : ''}${supPart ? `^${supPart}` : ''}`,
        reliable: eRes.reliable && sRes.reliable && pRes.reliable,
      };
    }

    case 'sPre': {
      const subNode = getOmmlChild(node, 'sub');
      const supNode = getOmmlChild(node, 'sup');
      const eNode = getOmmlChild(node, 'e');
      const sRes = subNode ? linearizeOmmlChildren(subNode.children, formulaIndex, revisionFilter) : { text: '', reliable: true };
      const pRes = supNode ? linearizeOmmlChildren(supNode.children, formulaIndex, revisionFilter) : { text: '', reliable: true };
      const eRes = eNode ? linearizeOmmlChildren(eNode.children, formulaIndex, revisionFilter) : { text: '', reliable: true };
      const subPart = wrapMathScript(sRes.text);
      const supPart = wrapMathScript(pRes.text);
      return {
        text: `{}${subPart ? `_${subPart}` : ''}${supPart ? `^${supPart}` : ''}${eRes.text}`,
        reliable: sRes.reliable && pRes.reliable && eRes.reliable,
      };
    }

    case 'rad': {
      const degNode = getOmmlChild(node, 'deg');
      const eNode = getOmmlChild(node, 'e');
      const dRes = degNode ? linearizeOmmlChildren(degNode.children, formulaIndex, revisionFilter) : { text: '', reliable: true };
      const eRes = eNode ? linearizeOmmlChildren(eNode.children, formulaIndex, revisionFilter) : { text: '', reliable: false };
      const degTxt = dRes.text.trim();
      return {
        text: degTxt ? `root(${degTxt}, ${eRes.text.trim()})` : `sqrt(${eRes.text.trim()})`,
        reliable: dRes.reliable && eRes.reliable,
      };
    }

    case 'd': {
      const dPr = getOmmlChild(node, 'dPr');
      const beg = getOmmlPropVal(dPr, 'begChr') ?? '(';
      const end = getOmmlPropVal(dPr, 'endChr') ?? ')';
      // Per ECMA-376 §22.1.2.94, the default sepChr for <m:d> is '|'
      const sep = getOmmlPropVal(dPr, 'sepChr') ?? '|';
      const es = getOmmlChildren(node, 'e');
      let ok = true;
      const parts = es.map((en) => {
        const r = linearizeOmmlChildren(en.children, formulaIndex, revisionFilter);
        if (!r.reliable) ok = false;
        return r.text;
      });
      return { text: `${beg}${parts.join(sep)}${end}`, reliable: ok };
    }

    case 'nary': {
      const nPr = getOmmlChild(node, 'naryPr');
      const chr = getOmmlPropVal(nPr, 'chr') || '∫';
      const subNode = getOmmlChild(node, 'sub');
      const supNode = getOmmlChild(node, 'sup');
      const eNode = getOmmlChild(node, 'e');
      const sRes = subNode ? linearizeOmmlChildren(subNode.children, formulaIndex, revisionFilter) : { text: '', reliable: true };
      const pRes = supNode ? linearizeOmmlChildren(supNode.children, formulaIndex, revisionFilter) : { text: '', reliable: true };
      const eRes = eNode ? linearizeOmmlChildren(eNode.children, formulaIndex, revisionFilter) : { text: '', reliable: true };
      const subPart = wrapMathScript(sRes.text);
      const supPart = wrapMathScript(pRes.text);
      const body = eRes.text.trim();
      return {
        text: `${chr}${subPart ? `_${subPart}` : ''}${supPart ? `^${supPart}` : ''}${body ? ` ${body}` : ''}`,
        reliable: sRes.reliable && pRes.reliable && eRes.reliable,
      };
    }

    case 'limLow':
    case 'limUpp': {
      const eNode = getOmmlChild(node, 'e');
      const limNode = getOmmlChild(node, 'lim');
      const eRes = eNode ? linearizeOmmlChildren(eNode.children, formulaIndex, revisionFilter) : { text: '', reliable: true };
      const lRes = limNode ? linearizeOmmlChildren(limNode.children, formulaIndex, revisionFilter) : { text: '', reliable: true };
      const op = node.local === 'limLow' ? '_' : '^';
      const limPart = wrapMathScript(lRes.text);
      return {
        text: limPart ? `${eRes.text}${op}${limPart}` : eRes.text,
        reliable: eRes.reliable && lRes.reliable,
      };
    }

    case 'func': {
      const fnNode = getOmmlChild(node, 'fName');
      const eNode = getOmmlChild(node, 'e');
      const fRes = fnNode ? linearizeOmmlChildren(fnNode.children, formulaIndex, revisionFilter) : { text: '', reliable: true };
      const eRes = eNode ? linearizeOmmlChildren(eNode.children, formulaIndex, revisionFilter) : { text: '', reliable: true };
      const arg = eRes.text.trim();
      return {
        text: arg.startsWith('(') ? `${fRes.text.trim()}${arg}` : `${fRes.text.trim()}(${arg})`,
        reliable: fRes.reliable && eRes.reliable,
      };
    }

    case 'bar': {
      const barPr = getOmmlChild(node, 'barPr');
      const pos = (getOmmlPropVal(barPr, 'pos') || 'top').toLowerCase();
      const eNode = getOmmlChild(node, 'e');
      const eRes = eNode ? linearizeOmmlChildren(eNode.children, formulaIndex, revisionFilter) : { text: '', reliable: true };
      const fn = pos === 'bot' ? 'underline' : 'bar';
      return { text: `${fn}(${eRes.text.trim()})`, reliable: eRes.reliable };
    }

    case 'acc': {
      const accPr = getOmmlChild(node, 'accPr');
      const chr = getOmmlPropVal(accPr, 'chr') || '\u0302';
      const eNode = getOmmlChild(node, 'e');
      const eRes = eNode ? linearizeOmmlChildren(eNode.children, formulaIndex, revisionFilter) : { text: '', reliable: true };
      const inner = eRes.text.trim();
      if (chr === '\u20d7') return { text: `vec(${inner})`, reliable: eRes.reliable };
      if (chr === '\u0302' || chr === '^') return { text: `hat(${inner})`, reliable: eRes.reliable };
      if (chr === '\u0304' || chr === '¯') return { text: `bar(${inner})`, reliable: eRes.reliable };
      if (chr === '\u0303' || chr === '~') return { text: `tilde(${inner})`, reliable: eRes.reliable };
      return { text: `${inner}${chr}`, reliable: eRes.reliable };
    }

    case 'm': {
      const rows = getOmmlChildren(node, 'mr');
      let ok = true;
      const renderedRows = rows.map((mr) => {
        const cells = getOmmlChildren(mr, 'e').map((cell) => {
          const r = linearizeOmmlChildren(cell.children, formulaIndex, revisionFilter);
          if (!r.reliable) ok = false;
          return r.text.trim();
        });
        return `[${cells.join(', ')}]`;
      });
      return { text: `[${renderedRows.join('; ')}]`, reliable: ok };
    }

    default:
      // Unrecognized or complex OMML construct (e.g. eqArr, phant, custom structural math):
      // Emit explicit formula placeholder rather than silently concatenating misleading characters.
      return { text: `[OMML_FORMULA:#${formulaIndex}]`, reliable: false };
  }
}

function finalizeParagraph(
  rawSegments: WordRevisionSegment[],
  paragraphMarkDeleted: boolean,
  paragraphMarkInserted: boolean,
  inTableCell: boolean,
  mathObjects: ParsedWordMathObject[],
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
    ...(mathObjects.length > 0 ? { hasMath: true, mathObjects } : {}),
    inTableCell,
  };
}

/**
 * Parses all WordprocessingML paragraphs (<*:p> in the WordprocessingML main namespace)
 * from a Flat OPC package or XML fragment, supporting arbitrary valid namespace prefix aliases
 * (e.g. w:, wx:, default xmlns), separating Track Changes deletions and insertions, and
 * structurally linearizing OMML equations (<*:oMath>) while preserving verbatim OMML XML.
 */
export function parseWordOoxmlParagraphs(ooxml: string): ParsedWordParagraphRevision[] {
  const { xml: mainXml, inheritedNs } = extractMainDocumentXml(ooxml);
  if (!mainXml) return [];

  const tokens = tokenizeXml(mainXml);

  // Pre-scan with namespace scopes to check whether a WordprocessingML <body> element exists
  let hasBodyTag = false;
  {
    const scanStack: Map<string, string>[] = [inheritedNs];
    for (const tok of tokens) {
      const curScope = scanStack[scanStack.length - 1]!;
      if (tok.type === 'open') {
        const nextScope = applyXmlnsDeclarations(curScope, tok.attrs);
        scanStack.push(nextScope);
        const q = resolveElementQName(tok.name, nextScope);
        if (q.uri === NS_WORD && q.local === 'body') {
          hasBodyTag = true;
          break;
        }
      } else if (tok.type === 'close') {
        if (scanStack.length > 1) scanStack.pop();
      }
    }
  }

  const nsStack: Map<string, string>[] = [inheritedNs];
  let insideBody = !hasBodyTag;
  const results: ParsedWordParagraphRevision[] = [];

  // Per-paragraph parsing state
  let inParagraph = false;
  let paragraphDepth = 0;
  let tableCellDepth = 0;
  let skipDepth = 0;
  let inPPr = false;
  let pPrDepth = 0;
  let inPPrRPr = false;
  let pPrRPrDepth = 0;
  let delDepth = 0;
  let insDepth = 0;
  let activeTextTag: { kind: 't' | 'delText'; rawName: string } | null = null;
  let textBuffer = '';

  // Active OMML capture state
  let oMathStack: OmmlNode[] = [];
  let oMathStartOffset = -1;

  let currentSegments: WordRevisionSegment[] = [];
  let currentMathObjects: ParsedWordMathObject[] = [];
  let paragraphMarkDeleted = false;
  let paragraphMarkInserted = false;
  let paragraphInTableCell = false;

  const isSkipElement = (q: { uri: string; local: string }): boolean => {
    if (q.uri === NS_WORD && SKIP_WORD_LOCAL_TAGS.has(q.local)) return true;
    if (q.uri === NS_MATH && SKIP_MATH_LOCAL_TAGS.has(q.local)) return true;
    if (q.uri === NS_MC && SKIP_MC_LOCAL_TAGS.has(q.local)) return true;
    return false;
  };

  const pushText = (text: string, forceDeleted = false) => {
    if (!text) return;
    const kind: WordRevisionSegment['kind'] =
      forceDeleted || delDepth > 0 ? 'delete' : insDepth > 0 ? 'insert' : 'normal';
    currentSegments.push({ kind, text });
  };

  for (const tok of tokens) {
    const parentScope = nsStack[nsStack.length - 1]!;

    if (tok.type === 'text') {
      if (inParagraph && skipDepth === 0) {
        if (oMathStack.length > 0) {
          const top = oMathStack[oMathStack.length - 1]!;
          const isLeafTextTag =
            (top.uri === NS_MATH && top.local === 't') ||
            (top.uri === NS_WORD && (top.local === 't' || top.local === 'delText'));
          if (isLeafTextTag) {
            top.children.push(decodeXmlEntities(tok.text));
          }
        } else if (activeTextTag) {
          textBuffer += decodeXmlEntities(tok.text);
        }
      }
      continue;
    }

    if (tok.type === 'self') {
      const selfScope = applyXmlnsDeclarations(parentScope, tok.attrs);
      const q = resolveElementQName(tok.name, selfScope);

      if (!insideBody) continue;

      if (!inParagraph) {
        if (q.uri === NS_WORD && q.local === 'p') {
          results.push(finalizeParagraph([], false, false, tableCellDepth > 0, []));
        }
        continue;
      }

      if (skipDepth > 0) continue;

      if (oMathStack.length > 0) {
        oMathStack[oMathStack.length - 1]!.children.push({
          uri: q.uri,
          local: q.local,
          attrs: tok.attrs,
          children: [],
        });
        continue;
      }

      if (inPPrRPr) {
        if (q.uri === NS_WORD && (q.local === 'del' || q.local === 'moveFrom')) {
          paragraphMarkDeleted = true;
        } else if (q.uri === NS_WORD && (q.local === 'ins' || q.local === 'moveTo')) {
          paragraphMarkInserted = true;
        }
        continue;
      }
      if (inPPr) continue;

      if (q.uri === NS_WORD) {
        if (q.local === 'tab') {
          pushText('\t');
        } else if (q.local === 'br' || q.local === 'cr') {
          pushText('\n');
        } else if (q.local === 'noBreakHyphen') {
          pushText('-');
        }
      }
      continue;
    }

    if (tok.type === 'open') {
      const curScope = applyXmlnsDeclarations(parentScope, tok.attrs);
      nsStack.push(curScope);
      const q = resolveElementQName(tok.name, curScope);

      if (!insideBody) {
        if (q.uri === NS_WORD && q.local === 'body') {
          insideBody = true;
        }
        continue;
      }

      if (!inParagraph) {
        if (q.uri === NS_WORD && q.local === 'tc') {
          tableCellDepth += 1;
          continue;
        }
        if (q.uri === NS_WORD && q.local === 'p') {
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
          oMathStack = [];
          oMathStartOffset = -1;
          currentSegments = [];
          currentMathObjects = [];
          paragraphMarkDeleted = false;
          paragraphMarkInserted = false;
          paragraphInTableCell = tableCellDepth > 0;
          continue;
        }
        continue;
      }

      // Inside an active <*:p>
      paragraphDepth += 1;

      if (skipDepth > 0) {
        skipDepth += 1;
        continue;
      }

      // Inside an active <*:oMath> subtree
      if (oMathStack.length > 0) {
        const childNode: OmmlNode = {
          uri: q.uri,
          local: q.local,
          attrs: tok.attrs,
          children: [],
        };
        oMathStack[oMathStack.length - 1]!.children.push(childNode);
        oMathStack.push(childNode);
        continue;
      }

      if (isSkipElement(q)) {
        skipDepth = 1;
        continue;
      }

      if (paragraphDepth === 2 && q.uri === NS_WORD && q.local === 'pPr') {
        inPPr = true;
        pPrDepth = 1;
        continue;
      }

      if (inPPr) {
        pPrDepth += 1;
        if (!inPPrRPr && pPrDepth === 2 && q.uri === NS_WORD && q.local === 'rPr') {
          inPPrRPr = true;
          pPrRPrDepth = 1;
        } else if (inPPrRPr) {
          pPrRPrDepth += 1;
          if (q.uri === NS_WORD && (q.local === 'del' || q.local === 'moveFrom')) {
            paragraphMarkDeleted = true;
          } else if (q.uri === NS_WORD && (q.local === 'ins' || q.local === 'moveTo')) {
            paragraphMarkInserted = true;
          }
        }
        continue;
      }

      if (q.uri === NS_MATH && q.local === 'oMath') {
        oMathStartOffset = tok.start;
        oMathStack = [{ uri: q.uri, local: q.local, attrs: tok.attrs, children: [] }];
        continue;
      }

      if (q.uri === NS_WORD) {
        if (q.local === 'del' || q.local === 'moveFrom') {
          delDepth += 1;
          continue;
        }
        if (q.local === 'ins' || q.local === 'moveTo') {
          insDepth += 1;
          continue;
        }
        if (q.local === 't' || q.local === 'delText') {
          activeTextTag = { kind: q.local, rawName: tok.name };
          textBuffer = '';
          continue;
        }
        if (q.local === 'tab') {
          pushText('\t');
        } else if (q.local === 'br' || q.local === 'cr') {
          pushText('\n');
        } else if (q.local === 'noBreakHyphen') {
          pushText('-');
        }
      }
      continue;
    }

    if (tok.type === 'close') {
      const closingScope = nsStack.length > 1 ? nsStack.pop()! : parentScope;
      const q = resolveElementQName(tok.name, closingScope);

      if (!insideBody) continue;

      if (hasBodyTag && !inParagraph && q.uri === NS_WORD && q.local === 'body') {
        break;
      }

      if (!inParagraph) {
        if (q.uri === NS_WORD && q.local === 'tc') {
          tableCellDepth = Math.max(0, tableCellDepth - 1);
        }
        continue;
      }

      if (skipDepth > 0) {
        skipDepth -= 1;
        paragraphDepth -= 1;
        if (paragraphDepth <= 0) {
          results.push(
            finalizeParagraph(
              currentSegments,
              paragraphMarkDeleted,
              paragraphMarkInserted,
              paragraphInTableCell,
              currentMathObjects,
            ),
          );
          inParagraph = false;
        }
        continue;
      }

      if (oMathStack.length > 0) {
        const finished = oMathStack.pop()!;
        if (oMathStack.length === 0) {
          const formulaIdx = currentMathObjects.length;
          const rawOmmlXml =
            oMathStartOffset >= 0 ? mainXml.slice(oMathStartOffset, tok.end) : '';
          oMathStartOffset = -1;
          const revKind: WordRevisionSegment['kind'] =
            delDepth > 0 ? 'delete' : insDepth > 0 ? 'insert' : 'normal';
          const formatLin = (res: LinearizeResult) =>
            res.reliable
              ? res.text
              : res.text.includes('[OMML_FORMULA:')
                ? res.text
                : `[OMML_FORMULA:#${formulaIdx}]`;

          if (revKind === 'delete') {
            // Formula inside <w:del>/<w:moveFrom>: linearize with 'original' so <w:delText> is preserved
            const lin = linearizeOmmlNode(finished, formulaIdx, 'original');
            const emittedText = formatLin(lin);
            currentMathObjects.push({
              index: formulaIdx,
              linearizedText: emittedText,
              reliable: lin.reliable,
              revisionKind: 'delete',
              rawOmmlXml,
            });
            if (emittedText) {
              currentSegments.push({ kind: 'delete', text: emittedText });
            }
          } else if (revKind === 'normal' && ommlContainsNestedRevisions(finished)) {
            // Inline tracked revisions (<w:del>/<w:ins>) nested inside an <m:oMath> formula
            const curLin = linearizeOmmlNode(finished, formulaIdx, 'current');
            const origLin = linearizeOmmlNode(finished, formulaIdx, 'original');
            const curText = formatLin(curLin);
            const origText = formatLin(origLin);
            currentMathObjects.push({
              index: formulaIdx,
              linearizedText: curText,
              reliable: curLin.reliable && origLin.reliable,
              revisionKind: 'normal',
              rawOmmlXml,
            });
            if (origText !== curText) {
              if (origText) currentSegments.push({ kind: 'delete', text: origText });
              if (curText) currentSegments.push({ kind: 'insert', text: curText });
            } else if (curText) {
              currentSegments.push({ kind: 'normal', text: curText });
            }
          } else {
            const lin = linearizeOmmlNode(finished, formulaIdx, 'current');
            const emittedText = formatLin(lin);
            currentMathObjects.push({
              index: formulaIdx,
              linearizedText: emittedText,
              reliable: lin.reliable,
              revisionKind: revKind,
              rawOmmlXml,
            });
            if (emittedText) {
              currentSegments.push({ kind: revKind, text: emittedText });
            }
          }
        }
        paragraphDepth -= 1;
        if (paragraphDepth <= 0) {
          results.push(
            finalizeParagraph(
              currentSegments,
              paragraphMarkDeleted,
              paragraphMarkInserted,
              paragraphInTableCell,
              currentMathObjects,
            ),
          );
          inParagraph = false;
        }
        continue;
      }

      if (activeTextTag && tok.name === activeTextTag.rawName) {
        pushText(textBuffer, activeTextTag.kind === 'delText');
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
      } else if (q.uri === NS_WORD && (q.local === 'del' || q.local === 'moveFrom')) {
        delDepth = Math.max(0, delDepth - 1);
      } else if (q.uri === NS_WORD && (q.local === 'ins' || q.local === 'moveTo')) {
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
            currentMathObjects,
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
  const combinedMathObjects: ParsedWordMathObject[] = [];
  let anyMarkDeleted = false;
  let anyMarkInserted = false;

  for (let i = 0; i < paragraphs.length; i++) {
    const p = paragraphs[i]!;
    if (p.paragraphMarkDeleted) anyMarkDeleted = true;
    if (p.paragraphMarkInserted) anyMarkInserted = true;

    if (i > 0) {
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
    if (p.mathObjects && p.mathObjects.length > 0) {
      for (const mo of p.mathObjects) {
        combinedMathObjects.push({ ...mo, index: combinedMathObjects.length });
      }
    }
  }

  const merged = finalizeParagraph(
    combinedSegments,
    anyMarkDeleted,
    anyMarkInserted,
    false,
    combinedMathObjects,
  );
  const activeLines = paragraphs
    .filter((p) => p.revisionStatus !== 'deleted')
    .map((p) => p.currentText);
  const currentText = activeLines.join('\n');

  const allDeleted =
    paragraphs.every(
      (p) => p.revisionStatus === 'deleted' || (!p.currentText.trim() && !p.hasTextRevisions),
    ) && paragraphs.some((p) => p.revisionStatus === 'deleted');
  const allInserted =
    paragraphs.every(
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
