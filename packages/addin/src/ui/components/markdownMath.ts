import { parseCitations } from '@gemini-office/shared';

export const CITATION_HREF_PREFIX = '#gemini-cite:';

interface CodeSegment {
  kind: 'code' | 'text';
  value: string;
  startLine: number;
  startCol?: number;
}

const FENCE_OPEN_RE = /^[ \t]{0,3}(?:>[ \t]*)*(`{3,}|~{3,})/;
const TABLE_SEP_CELL_RE = /^\s*:?-{3,}:?\s*$/;

function isEscaped(text: string, index: number): boolean {
  let backslashes = 0;
  for (let k = index - 1; k >= 0 && text[k] === '\\'; k -= 1) {
    backslashes += 1;
  }
  return backslashes % 2 === 1;
}

function stripBlockquotePrefix(line: string): string {
  return line.replace(/^[ \t]*(?:>[ \t]*)+/, '');
}

function countTableSeparatorCells(line: string): number {
  const stripped = stripBlockquotePrefix(line).trim();
  if (!stripped.includes('|')) return 0;
  let inner = stripped;
  if (inner.startsWith('|')) inner = inner.slice(1);
  if (inner.endsWith('|')) inner = inner.slice(0, -1);
  const cells = inner.split('|');
  if (cells.length === 0) return 0;
  for (const cell of cells) {
    if (!TABLE_SEP_CELL_RE.test(cell)) return 0;
  }
  return cells.length;
}

function countUnescapedPipes(line: string): number {
  let count = 0;
  for (let i = 0; i < line.length; i += 1) {
    if (line[i] === '|' && !isEscaped(line, i)) {
      count += 1;
    }
  }
  return count;
}

/**
 * Identifies 0-based line indices that belong to GFM tables (outside fenced code blocks),
 * mapping each table line index to the expected column count from its separator row.
 */
function detectTableLines(markdown: string): Map<number, number> {
  const lines = markdown.split('\n');
  const fenced = new Array<boolean>(lines.length).fill(false);

  let openFenceChar = '';
  let openFenceLen = 0;
  for (let i = 0; i < lines.length; i += 1) {
    const line = lines[i] ?? '';
    if (!openFenceChar) {
      const m = line.match(FENCE_OPEN_RE);
      if (m) {
        const fence = m[1]!;
        // Backtick fences cannot contain backticks in the info string
        const rest = line.slice((m.index ?? 0) + m[0].length);
        if (fence[0] !== '`' || !rest.includes('`')) {
          openFenceChar = fence[0]!;
          openFenceLen = fence.length;
          fenced[i] = true;
          continue;
        }
      }
    } else {
      fenced[i] = true;
      const stripped = stripBlockquotePrefix(line);
      const closeRe = new RegExp(`^[ \\t]{0,3}${openFenceChar}{${openFenceLen},}[ \\t]*$`);
      if (closeRe.test(stripped)) {
        openFenceChar = '';
        openFenceLen = 0;
      }
    }
  }

  const tableLines = new Map<number, number>();
  for (let i = 1; i < lines.length; i += 1) {
    if (fenced[i] || fenced[i - 1]) continue;
    const cols = countTableSeparatorCells(lines[i] ?? '');
    if (cols === 0) continue;
    const headerLine = stripBlockquotePrefix(lines[i - 1] ?? '').trim();
    if (!headerLine || !headerLine.includes('|')) continue;

    tableLines.set(i - 1, cols);
    tableLines.set(i, cols);

    for (let j = i + 1; j < lines.length; j += 1) {
      if (fenced[j]) break;
      const row = stripBlockquotePrefix(lines[j] ?? '').trim();
      if (!row || !row.includes('|')) break;
      tableLines.set(j, cols);
    }
  }

  return tableLines;
}

/**
 * Splits markdown into fenced-code vs non-fenced chunks (respecting streaming unclosed fences).
 */
function splitByFencedCode(markdown: string): CodeSegment[] {
  const lines = markdown.split('\n');
  const segments: CodeSegment[] = [];

  let openFenceChar = '';
  let openFenceLen = 0;
  let buf: string[] = [];
  let bufKind: 'code' | 'text' = 'text';
  let bufStartLine = 0;

  const flush = () => {
    if (buf.length > 0) {
      segments.push({ kind: bufKind, value: buf.join('\n'), startLine: bufStartLine });
      buf = [];
    }
  };

  for (let i = 0; i < lines.length; i += 1) {
    const line = lines[i] ?? '';
    if (!openFenceChar) {
      const m = line.match(FENCE_OPEN_RE);
      if (m) {
        const fence = m[1]!;
        const rest = line.slice((m.index ?? 0) + m[0].length);
        if (fence[0] !== '`' || !rest.includes('`')) {
          flush();
          openFenceChar = fence[0]!;
          openFenceLen = fence.length;
          bufKind = 'code';
          bufStartLine = i;
          buf.push(line);
          continue;
        }
      }
      if (bufKind !== 'text') {
        flush();
        bufKind = 'text';
        bufStartLine = i;
      }
      if (buf.length === 0) bufStartLine = i;
      buf.push(line);
    } else {
      buf.push(line);
      const stripped = stripBlockquotePrefix(line);
      const closeRe = new RegExp(`^[ \\t]{0,3}${openFenceChar}{${openFenceLen},}[ \\t]*$`);
      if (closeRe.test(stripped)) {
        flush();
        openFenceChar = '';
        openFenceLen = 0;
        bufKind = 'text';
        bufStartLine = i + 1;
      }
    }
  }
  flush();

  return segments;
}

/**
 * Splits a non-fenced text chunk into inline-code spans (`...`) vs plain text.
 */
function splitInlineCode(text: string, startLine: number): CodeSegment[] {
  const segments: CodeSegment[] = [];
  let cursor = 0;
  let lineNum = startLine;
  let colNum = 0;
  let textStart = 0;
  let textStartLine = startLine;
  let textStartCol = 0;

  const pushText = (end: number) => {
    if (end > textStart) {
      segments.push({
        kind: 'text',
        value: text.slice(textStart, end),
        startLine: textStartLine,
        startCol: textStartCol,
      });
    }
  };

  while (cursor < text.length) {
    if (text[cursor] === '`') {
      let ticks = 0;
      while (cursor + ticks < text.length && text[cursor + ticks] === '`') {
        ticks += 1;
      }

      // Search for matching exact backtick run without crossing a blank line (\n\n)
      let search = cursor + ticks;
      let matchEnd = -1;
      let spanNewlines = 0;
      let endCol = colNum + ticks;
      while (search < text.length) {
        if (text[search] === '\n') {
          if (text[search + 1] === '\n') break;
          spanNewlines += 1;
          endCol = 0;
          search += 1;
          continue;
        }
        if (text[search] === '`') {
          let closeTicks = 0;
          while (search + closeTicks < text.length && text[search + closeTicks] === '`') {
            closeTicks += 1;
          }
          if (closeTicks === ticks) {
            matchEnd = search + closeTicks;
            endCol += closeTicks;
            break;
          }
          search += closeTicks;
          endCol += closeTicks;
          continue;
        }
        search += 1;
        endCol += 1;
      }

      if (matchEnd !== -1) {
        pushText(cursor);
        segments.push({
          kind: 'code',
          value: text.slice(cursor, matchEnd),
          startLine: lineNum,
          startCol: colNum,
        });
        lineNum += spanNewlines;
        colNum = endCol;
        cursor = matchEnd;
        textStart = cursor;
        textStartLine = lineNum;
        textStartCol = colNum;
        continue;
      }

      cursor += ticks;
      colNum += ticks;
      continue;
    }

    if (text[cursor] === '\n') {
      lineNum += 1;
      colNum = 0;
    } else {
      colNum += 1;
    }
    cursor += 1;
  }

  pushText(text.length);
  return segments;
}

export function unwrapBacktickedCitations(markdown: string): string {
  return splitByFencedCode(markdown)
    .map((seg) => {
      if (seg.kind === 'code') return seg.value;
      return seg.value.replace(
        /`(\[\[(?:word|excel|ppt|pdf):[^\]|`]+(?:\|[^\]`]+)?\]\])`/g,
        '$1',
      );
    })
    .join('\n');
}

export function injectCitationLinks(markdown: string): string {
  return splitByFencedCode(unwrapBacktickedCitations(markdown))
    .map((fencedSeg) => {
      if (fencedSeg.kind === 'code') return fencedSeg.value;
      return splitInlineCode(fencedSeg.value, fencedSeg.startLine)
        .map((seg) => {
          if (seg.kind === 'code') return seg.value;
          const parsed = parseCitations(seg.value);
          return parsed
            .map((part) => {
              if (part.type === 'text') return part.text;
              const encoded = encodeURIComponent(JSON.stringify(part.target))
                .replace(/\(/g, '%28')
                .replace(/\)/g, '%29');
              const safeLabel = part.target.label.replace(/[\[\]]/g, '');
              return `[${safeLabel}](${CITATION_HREF_PREFIX}${encoded})`;
            })
            .join('');
        })
        .join('');
    })
    .join('\n');
}

function escapePipesForGfmMath(mathBody: string): string {
  let out = '';
  for (let i = 0; i < mathBody.length; i += 1) {
    if (mathBody[i] === '|' && !isEscaped(mathBody, i)) {
      if (mathBody[i + 1] === '|') {
        const nextChar = mathBody[i + 2] ?? '';
        out += /[a-zA-Z]/.test(nextChar) ? '\\Vert ' : '\\Vert';
        i += 1;
        continue;
      }
      const nextChar = mathBody[i + 1] ?? '';
      out += /[a-zA-Z]/.test(nextChar) ? '\\vert ' : '\\vert';
      continue;
    }
    out += mathBody[i];
  }
  return out;
}

function isLikelyInlineBracketMath(inner: string): boolean {
  const trimmed = inner.trim();
  if (!trimmed) return false;
  // Pure numeric citations/ranges like \[1\], \[1, 2\], \[1-3\]
  if (/^\d+(?:\s*[-–—,，]\s*\d+)*$/.test(trimmed)) return false;
  // Pure CJK labels/notes like \[注\], \[原文\]
  if (/^[\u4e00-\u9fff\u3000-\u303f\s]+$/.test(trimmed)) return false;
  // Must contain a LaTeX command or math operator/symbol
  return /[\\^_=+<>×÷·{}()/*−-]/.test(trimmed);
}

/**
 * Checks if a candidate single-$ span content looks like an unclosed currency amount
 * that accidentally paired with a downstream `$` (e.g. `售价$100，公式$s$`).
 */
function isLikelyCurrencySpan(inner: string): boolean {
  // Starts with digits (optionally comma-grouped / decimal + optional currency suffix)
  // immediately followed by CJK prose, closing bracket/paren, ASCII sentence punctuation,
  // table cell pipe, or currency unit + whitespace, with no LaTeX/math operator before that boundary.
  const currencyPrefixRe =
    /^\d{1,3}(?:,\d{3})*(?:\.\d+)?(?:(?:\s*(?:[kKmMbBtT]\b|USD|EUR|GBP|CNY|RMB|JPY|HKD|CAD|AUD|美元|美金|元|万|亿))(?=[，。、；：）)\]！!？?”」』;:\?"'\s\|]|,\s*[^\d\s]|\.(?!\d)|[\u4e00-\u9fff])|(?=[，。、；：）)\]！!？?”」』;:\?"']|\s*\||,\s*[^\d\s]|\.(?!\d)|[\u4e00-\u9fff]))/;
  const match = inner.match(currencyPrefixRe);
  if (!match) return false;
  const afterNum = inner.slice(match[0].length);
  return afterNum.length > 0;
}

function findNextUnescapedDelimiter(
  text: string,
  from: number,
  delimiter: string,
): number {
  let i = from;
  while (i <= text.length - delimiter.length) {
    if (text[i] === '\n' && text[i + 1] === '\n') {
      return -1;
    }
    if (text.startsWith(delimiter, i) && !isEscaped(text, i)) {
      return i;
    }
    i += 1;
  }
  return -1;
}

function findNextUnescapedSingleDollar(text: string, from: number): number {
  let i = from;
  while (i < text.length) {
    if (text[i] === '\n' && text[i + 1] === '\n') {
      return -1;
    }
    if (text[i] === '$' && !isEscaped(text, i)) {
      // Hitting `$$` means there's no valid single-`$` close before a display delimiter
      if (text[i + 1] === '$') {
        return -1;
      }
      return i;
    }
    i += 1;
  }
  return -1;
}

function findMarkdownLinkDestEnd(text: string, openParenIdx: number): number {
  let depth = 0;
  for (let i = openParenIdx; i < text.length; i += 1) {
    const ch = text[i];
    if (ch === '\n') return -1;
    if (ch === '\\') {
      i += 1;
      continue;
    }
    if (ch === '(') depth += 1;
    else if (ch === ')') {
      depth -= 1;
      if (depth === 0) return i;
    }
  }
  return -1;
}

function getLinePrefixAt(
  text: string,
  index: number,
  fullLine?: string,
  startCol = 0,
): {
  lineStart: number;
  beforeOnLine: string;
  blockquotePrefix: string;
} {
  const prevNl = text.lastIndexOf('\n', index - 1);
  const lineStart = prevNl === -1 ? 0 : prevNl + 1;
  const segBefore = text.slice(lineStart, index);
  const beforeOnLine =
    prevNl === -1 && fullLine !== undefined && startCol > 0
      ? fullLine.slice(0, startCol) + segBefore
      : segBefore;
  const bqMatch = beforeOnLine.match(/^([ \t]*(?:>[ \t]*)*)/);
  const blockquotePrefix = bqMatch ? bqMatch[1]! : '';
  return { lineStart, beforeOnLine, blockquotePrefix };
}

function normalizeLatexDelimitersInText(
  text: string,
  startLine: number,
  tableLines: Map<number, number>,
  fullLines: string[],
  startCol = 0,
): string {
  let out = '';
  let i = 0;
  let lineNum = startLine;

  while (i < text.length) {
    // Skip markdown link/image destinations `](url)` so URLs are never mutated
    if (text[i] === ']' && text[i + 1] === '(' && !isEscaped(text, i)) {
      const destEnd = findMarkdownLinkDestEnd(text, i + 1);
      if (destEnd !== -1) {
        out += text.slice(i, destEnd + 1);
        i = destEnd + 1;
        continue;
      }
    }

    // Preserve existing `$$ ... $$` untouched in this pass
    if (text[i] === '$' && text[i + 1] === '$' && !isEscaped(text, i)) {
      const closeIdx = findNextUnescapedDelimiter(text, i + 2, '$$');
      if (closeIdx !== -1) {
        const chunk = text.slice(i, closeIdx + 2);
        for (let k = 0; k < chunk.length; k += 1) {
          if (chunk[k] === '\n') lineNum += 1;
        }
        out += chunk;
        i = closeIdx + 2;
        continue;
      }
    }

    // Display math `\[ ... \]`
    if (text[i] === '\\' && text[i + 1] === '[' && !isEscaped(text, i)) {
      const closeIdx = findNextUnescapedDelimiter(text, i + 2, '\\]');
      if (closeIdx !== -1 && text[closeIdx + 2] !== '(') {
        const inner = text.slice(i + 2, closeIdx);
        const rawFullLine = fullLines[lineNum] ?? '';
        const { beforeOnLine, blockquotePrefix } = getLinePrefixAt(text, i, rawFullLine, startCol);
        const nextNl = text.indexOf('\n', closeIdx + 2);
        const afterOnLine = text.slice(closeIdx + 2, nextNl === -1 ? text.length : nextNl);
        const isStandalone =
          !inner.includes('\n') &&
          /^[ \t]*(?:>[ \t]*)*\\\[[\s\S]*\\\][ \t]*$/.test(rawFullLine) &&
          beforeOnLine.trim() === blockquotePrefix.trim() &&
          afterOnLine.trim() === '';
        const isMultiLine = inner.includes('\n');

        if (isMultiLine || isStandalone || isLikelyInlineBracketMath(inner)) {
          const inTable = tableLines.has(lineNum);
          for (let k = 0; k < inner.length; k += 1) {
            if (inner[k] === '\n') lineNum += 1;
          }
          if (inTable) {
            const singleLine = inner.replace(/\s*\n\s*/g, ' ').trim();
            out += `$$${singleLine}$$`;
          } else {
            const trimmedInner = inner.replace(/^\n+|\n+$/g, '').trim();
            const needsLeadingNl = beforeOnLine.trim() !== blockquotePrefix.trim();
            const needsTrailingNl = afterOnLine.trim() !== '';
            const lead = needsLeadingNl ? `\n${blockquotePrefix}` : '';
            const trail = needsTrailingNl ? `\n${blockquotePrefix}` : '';
            const bodyLines = trimmedInner
              .split('\n')
              .map((l) =>
                blockquotePrefix && !l.startsWith(blockquotePrefix)
                  ? `${blockquotePrefix}${l}`
                  : l,
              )
              .join('\n');
            out += `${lead}$$\n${bodyLines}\n${blockquotePrefix}$$${trail}`;
          }
          i = closeIdx + 2;
          continue;
        }
      }
    }

    // Inline math `\( ... \)`
    if (text[i] === '\\' && text[i + 1] === '(' && !isEscaped(text, i)) {
      const closeIdx = findNextUnescapedDelimiter(text, i + 2, '\\)');
      if (closeIdx !== -1) {
        const rawInner = text.slice(i + 2, closeIdx);
        const trimmed = rawInner.trim();
        if (trimmed.length > 0) {
          const inTable = tableLines.has(lineNum);
          for (let k = 0; k < rawInner.length; k += 1) {
            if (rawInner[k] === '\n') lineNum += 1;
          }
          const body = inTable ? trimmed.replace(/\s*\n\s*/g, ' ') : trimmed;
          // Prevent adjacent `\(a\)\(b\)` from merging into `$a$$b$`
          const needsLeadingSpace = out.endsWith('$') && !isEscaped(out, out.length - 1);
          const nextTwo = text.slice(closeIdx + 2, closeIdx + 4);
          const needsTrailingSpace = nextTwo === '\\(' || text[closeIdx + 2] === '$';
          out += `${needsLeadingSpace ? ' ' : ''}$${body}$${needsTrailingSpace ? ' ' : ''}`;
          i = closeIdx + 2;
          continue;
        }
      }
    }

    if (text[i] === '\n') lineNum += 1;
    out += text[i];
    i += 1;
  }

  return out;
}

/**
 * Promotes standalone single-line `$$ ... $$` (outside GFM table rows) to
 * multi-line display blocks so `remark-math` renders them in KaTeX display mode.
 */
function promoteStandaloneDisplayMath(
  text: string,
  startLine: number,
  tableLines: Map<number, number>,
  fullLines: string[],
): string {
  const lines = text.split('\n');
  const out: string[] = [];

  for (let idx = 0; idx < lines.length; idx += 1) {
    const line = lines[idx] ?? '';
    const absLine = startLine + idx;
    if (!tableLines.has(absLine)) {
      const fullLine = fullLines[absLine] ?? '';
      const fullMatches =
        /^[ \t]*(?:>[ \t]*)*\$\$[^\n]+?\$\$[ \t]*$/.test(fullLine) &&
        !fullLine.slice(fullLine.indexOf('$$') + 2, fullLine.lastIndexOf('$$')).includes('$$');
      const m = fullMatches ? line.match(/^([ \t]*(?:>[ \t]*)*)\$\$([^\n]+?)\$\$[ \t]*$/) : null;
      if (m && !m[2]!.includes('$$') && m[2]!.trim().length > 0) {
        const prefix = m[1]!;
        const inner = m[2]!.trim();
        out.push(`${prefix}$$`, `${prefix}${inner}`, `${prefix}$$`);
        continue;
      }
    }
    out.push(line);
  }

  return out.join('\n');
}

/**
 * Protects currency `$` from false pairing in `remark-math` and protects
 * unescaped `|` inside math within GFM table rows that carry extra pipes.
 */
function protectCurrencyAndTableMathPipes(
  text: string,
  startLine: number,
  tableLines: Map<number, number>,
  fullLines: string[],
): string {
  let out = '';
  let i = 0;
  let lineNum = startLine;

  const lineHasExtraTablePipes = (ln: number): boolean => {
    const expectedCols = tableLines.get(ln);
    if (!expectedCols) return false;
    const rawLine = fullLines[ln] ?? '';
    const stripped = stripBlockquotePrefix(rawLine).trim();
    const pipes = countUnescapedPipes(stripped);
    const hasOuterPipes = stripped.startsWith('|') && stripped.endsWith('|');
    const expectedPipes = hasOuterPipes ? expectedCols + 1 : expectedCols - 1;
    return pipes > expectedPipes;
  };

  while (i < text.length) {
    // Skip markdown link/image destinations `](url)`
    if (text[i] === ']' && text[i + 1] === '(' && !isEscaped(text, i)) {
      const destEnd = findMarkdownLinkDestEnd(text, i + 1);
      if (destEnd !== -1) {
        out += text.slice(i, destEnd + 1);
        i = destEnd + 1;
        continue;
      }
    }

    // Handle `$$ ... $$`
    if (text[i] === '$' && text[i + 1] === '$' && !isEscaped(text, i)) {
      const closeIdx = findNextUnescapedDelimiter(text, i + 2, '$$');
      if (closeIdx !== -1) {
        const rawInner = text.slice(i + 2, closeIdx);
        const startLn = lineNum;
        for (let k = 0; k < rawInner.length; k += 1) {
          if (rawInner[k] === '\n') lineNum += 1;
        }
        const safeInner =
          !rawInner.includes('\n') && lineHasExtraTablePipes(startLn)
            ? escapePipesForGfmMath(rawInner)
            : rawInner;
        out += `$$${safeInner}$$`;
        i = closeIdx + 2;
        continue;
      }
      // Unclosed `$$` (e.g. streaming or literal): preserve both `$` intact rather than letting
      // the second `$` fall through into single-`$` pairing or turning into `$\$`.
      out += '$$';
      i += 2;
      continue;
    }

    // Handle single `$`
    if (text[i] === '$' && text[i + 1] !== '$' && !isEscaped(text, i)) {
      const closeIdx = findNextUnescapedSingleDollar(text, i + 1);
      const inTable = tableLines.has(lineNum);
      const hasExtraPipes = inTable && lineHasExtraTablePipes(lineNum);

      let valid = false;
      if (closeIdx !== -1) {
        const inner = text.slice(i + 1, closeIdx);
        const nextAfterClose = text[closeIdx + 1] ?? '';
        const firstInner = inner[0] ?? '';
        const lastInner = inner[inner.length - 1] ?? '';

        const crossesNormalTableSeparator =
          inTable && !hasExtraPipes && /(?<!\\)\|/.test(inner);
        // Even in a table row with extra pipes (e.g. `| 费用$100 | 范数$|x|$ |`), reject a span
        // that crosses a cell-separator `|` alongside prose/CJK text (not a math norm/bar).
        const crossesCellBoundaryWithProse =
          inTable &&
          hasExtraPipes &&
          /(?<!\\)\|/.test(inner) &&
          /(?:[\u4e00-\u9fff][^\n|]*\||\|[^\n|]*[\u4e00-\u9fff]|^\d+(?:,\d{3})*(?:\.\d+)?\s*\|)/.test(
            inner,
          );
        const followedByDigit = /[0-9]/.test(nextAfterClose);
        const asymmetricTrailingSpace =
          /[ \t]/.test(lastInner) && !/[ \t]/.test(firstInner);
        const edgeNewline = firstInner === '\n' || lastInner === '\n';
        const currencySpan = isLikelyCurrencySpan(inner);

        if (
          inner.length > 0 &&
          !crossesNormalTableSeparator &&
          !crossesCellBoundaryWithProse &&
          !followedByDigit &&
          !asymmetricTrailingSpace &&
          !edgeNewline &&
          !currencySpan
        ) {
          valid = true;
          for (let k = 0; k < inner.length; k += 1) {
            if (inner[k] === '\n') lineNum += 1;
          }
          const safeInner =
            hasExtraPipes && !inner.includes('\n')
              ? escapePipesForGfmMath(inner)
              : inner;
          out += `$${safeInner}$`;
          i = closeIdx + 1;
        }
      }

      if (!valid) {
        out += '\\$';
        i += 1;
      }
      continue;
    }

    if (text[i] === '\n') lineNum += 1;
    out += text[i];
    i += 1;
  }

  return out;
}

/**
 * Full pre-render pipeline for assistant Markdown:
 * 1. Normalizes CRLF line endings
 * 2. Injects clickable document/PDF citation links (protecting fenced code blocks)
 * 3. Normalizes LaTeX `\[...\]` / `\(...\)` and standalone single-line `$$...$$`
 * 4. Protects currency `$` and GFM table pipes inside math (outside all code spans/blocks)
 */
export function prepareMarkdownForRender(markdown: string): string {
  const normalized = markdown.replace(/\r\n?/g, '\n');
  const withCitations = injectCitationLinks(normalized);

  // Pass 1: Normalize LaTeX delimiters `\[...\]` and `\(...\)` outside code
  const tableLines1 = detectTableLines(withCitations);
  const fullLines1 = withCitations.split('\n');
  const afterDelimiters = splitByFencedCode(withCitations)
    .map((fencedSeg) => {
      if (fencedSeg.kind === 'code') return fencedSeg.value;
      return splitInlineCode(fencedSeg.value, fencedSeg.startLine)
        .map((seg) =>
          seg.kind === 'code'
            ? seg.value
            : normalizeLatexDelimitersInText(
                seg.value,
                seg.startLine,
                tableLines1,
                fullLines1,
                seg.startCol ?? 0,
              ),
        )
        .join('');
    })
    .join('\n');

  // Pass 2: Promote standalone single-line `$$...$$` to display blocks & protect currency/table pipes
  const tableLines2 = detectTableLines(afterDelimiters);
  const fullLines2 = afterDelimiters.split('\n');
  return splitByFencedCode(afterDelimiters)
    .map((fencedSeg) => {
      if (fencedSeg.kind === 'code') return fencedSeg.value;
      // Split inline code first so inline code spans containing `$$` or `$` stay untouched
      return splitInlineCode(fencedSeg.value, fencedSeg.startLine)
        .map((seg) => {
          if (seg.kind === 'code') return seg.value;
          const protectedText = protectCurrencyAndTableMathPipes(
            seg.value,
            seg.startLine,
            tableLines2,
            fullLines2,
          );
          return promoteStandaloneDisplayMath(
            protectedText,
            seg.startLine,
            tableLines2,
            fullLines2,
          );
        })
        .join('');
    })
    .join('\n');
}

interface MdastNode {
  type: string;
  value?: string;
  children?: MdastNode[];
}

/**
 * Safe remark plugin that converts raw `<br>` / `<br/>` / `<br />` HTML nodes
 * (common inside GFM table cells) into real mdast `break` nodes without enabling
 * arbitrary raw HTML rendering (`rehype-raw`).
 */
export function remarkSafeHtmlBreaks() {
  const walk = (node: MdastNode) => {
    if (!Array.isArray(node.children)) return;
    for (let i = 0; i < node.children.length; i += 1) {
      const child = node.children[i]!;
      if (child.type === 'html' && typeof child.value === 'string') {
        const trimmed = child.value.trim();
        if (/^(?:<br\s*\/?>\s*)+$/i.test(trimmed)) {
          const count = (trimmed.match(/<br\s*\/?>/gi) || []).length;
          const breaks: MdastNode[] = Array.from({ length: count }, () => ({
            type: 'break',
          }));
          node.children.splice(i, 1, ...breaks);
          i += breaks.length - 1;
          continue;
        }
      }
      walk(child);
    }
  };

  return (tree: MdastNode) => {
    walk(tree);
  };
}
