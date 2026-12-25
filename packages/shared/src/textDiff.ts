export interface TextDiffSegment {
  kind: 'equal' | 'delete' | 'insert';
  text: string;
}

export interface TextDiffHunk {
  kind: 'insert' | 'delete' | 'replace';
  /** Start UTF-16 code unit offset in oldText */
  start: number;
  /** End UTF-16 code unit offset in oldText (equals start for pure insert) */
  end: number;
  /** Exact deleted substring from oldText ('' for pure insert) */
  oldText: string;
  /** Exact inserted substring from newText ('' for pure delete) */
  newText: string;
}

export interface FineGrainedDiffResult {
  unchanged: boolean;
  shouldUseWholeReplace: boolean;
  equalRatio: number;
  segments: TextDiffSegment[];
  hunks: TextDiffHunk[];
}

export interface SearchAnchor {
  anchorStart: number;
  anchorEnd: number;
  anchorText: string;
  /** 0-based non-overlapping match index of anchorText within the full source text */
  anchorOccurrenceIndex: number;
  /** True when anchorText occurs exactly once in the full source text */
  isUnique: boolean;
  /** Relative start offset of the target edit inside anchorText */
  relStart: number;
  /** Relative end offset of the target edit inside anchorText */
  relEnd: number;
  /** For insert hunks: insert after left prefix or before right suffix */
  insertSide?: 'after' | 'before';
  /** Sub-range text to search inside anchorText when refining (empty when anchorText itself is used) */
  subSearchText?: string;
  /** Non-overlapping match index of subSearchText inside anchorText */
  subOccurrenceIndex?: number;
}

interface DiffToken {
  text: string;
  start: number;
  end: number;
}

type RawOp = {
  kind: 'equal' | 'delete' | 'insert';
  text: string;
  oldStart: number;
  oldEnd: number;
};

// Keep ASCII/Latin words and integer numbers intact; keep CJK characters, punctuation,
// whitespace, and Unicode code points (including surrogate pairs) individually addressable.
const TOKEN_REGEX = /[A-Za-z\u00C0-\u024F]+|[0-9]+|\r\n|[\s\S]/gu;
const BRIDGE_KEEP_CHAR_REGEX = /[\s，。；：！？、,.!?;:]/;
const UNSAFE_WORD_FIND_CHAR_REGEX = /[\r\n\u0001\u0007\u000b\u000c\u0013\u0014\u0015\ufffc\t]/;

const MAX_MYERS_EDIT_DISTANCE = 250;
const WHOLE_REPLACE_RATIO_THRESHOLD = 0.35;

export function tokenizeForDiff(text: string): DiffToken[] {
  if (!text) return [];
  const tokens: DiffToken[] = [];
  TOKEN_REGEX.lastIndex = 0;
  let match: RegExpExecArray | null;
  while ((match = TOKEN_REGEX.exec(text)) !== null) {
    const t = match[0];
    tokens.push({
      text: t,
      start: match.index,
      end: match.index + t.length,
    });
  }
  return tokens;
}

export function escapeWordFindLiteral(text: string): string {
  return text.replace(/\^/g, '^^');
}

export function containsUnsafeWordFindChar(text: string): boolean {
  return UNSAFE_WORD_FIND_CHAR_REGEX.test(text);
}

/**
 * Returns the 0-based non-overlapping match index whose start equals targetOffset,
 * mirroring Word's Range.search() left-to-right non-overlapping semantics.
 * Returns -1 if targetOffset is skipped by an overlapping match or not found.
 */
export function findNonOverlappingMatchIndex(
  haystack: string,
  needle: string,
  targetOffset: number,
): number {
  if (!needle) return -1;
  let pos = 0;
  let idx = 0;
  while (pos <= haystack.length - needle.length) {
    const found = haystack.indexOf(needle, pos);
    if (found < 0) return -1;
    if (found === targetOffset) return idx;
    if (found > targetOffset) return -1;
    pos = found + needle.length;
    idx += 1;
  }
  return -1;
}

function isHighSurrogate(code: number): boolean {
  return code >= 0xd800 && code <= 0xdbff;
}

function isLowSurrogate(code: number): boolean {
  return code >= 0xdc00 && code <= 0xdfff;
}

function stepLeftCodePoint(text: string, index: number): number {
  if (index <= 0) return 0;
  const prev = index - 1;
  if (prev > 0 && isLowSurrogate(text.charCodeAt(prev)) && isHighSurrogate(text.charCodeAt(prev - 1))) {
    return prev - 1;
  }
  return prev;
}

function stepRightCodePoint(text: string, index: number): number {
  if (index >= text.length) return text.length;
  const cur = text.charCodeAt(index);
  if (isHighSurrogate(cur) && index + 1 < text.length && isLowSurrogate(text.charCodeAt(index + 1))) {
    return index + 2;
  }
  return index + 1;
}

function myersDiffTokens(oldTokens: DiffToken[], newTokens: DiffToken[]): RawOp[] | null {
  const n = oldTokens.length;
  const m = newTokens.length;
  const maxD = Math.min(n + m, MAX_MYERS_EDIT_DISTANCE);
  const offset = maxD;
  const size = 2 * maxD + 1;
  const v = new Int32Array(size);
  v.fill(-1);
  v[offset + 1] = 0;

  const trace: Int32Array[] = [];
  let foundD = -1;

  for (let d = 0; d <= maxD; d++) {
    const snapshot = v.slice();
    trace.push(snapshot);
    for (let k = -d; k <= d; k += 2) {
      const kIdx = offset + k;
      let x: number;
      if (k === -d || (k !== d && v[kIdx - 1]! < v[kIdx + 1]!)) {
        x = v[kIdx + 1]!;
      } else {
        x = v[kIdx - 1]! + 1;
      }
      let y = x - k;
      while (x < n && y < m && oldTokens[x]!.text === newTokens[y]!.text) {
        x += 1;
        y += 1;
      }
      v[kIdx] = x;
      if (x >= n && y >= m) {
        foundD = d;
        break;
      }
    }
    if (foundD >= 0) break;
  }

  if (foundD < 0) return null;

  const revOps: RawOp[] = [];
  let x = n;
  let y = m;

  for (let d = foundD; d >= 0; d--) {
    const prevV = trace[d]!;
    const k = x - y;
    let prevK: number;
    if (d === 0) {
      prevK = 0;
    } else if (k === -d || (k !== d && prevV[offset + k - 1]! < prevV[offset + k + 1]!)) {
      prevK = k + 1;
    } else {
      prevK = k - 1;
    }
    const prevX = d === 0 ? 0 : prevV[offset + prevK]!;
    const prevY = prevX - prevK;

    while (x > prevX && y > prevY) {
      const tok = oldTokens[x - 1]!;
      revOps.push({
        kind: 'equal',
        text: tok.text,
        oldStart: tok.start,
        oldEnd: tok.end,
      });
      x -= 1;
      y -= 1;
    }

    if (d > 0) {
      if (x === prevX) {
        const insTok = newTokens[y - 1]!;
        const anchorOffset = x < n ? oldTokens[x]!.start : n > 0 ? oldTokens[n - 1]!.end : 0;
        revOps.push({
          kind: 'insert',
          text: insTok.text,
          oldStart: anchorOffset,
          oldEnd: anchorOffset,
        });
        y -= 1;
      } else {
        const delTok = oldTokens[x - 1]!;
        revOps.push({
          kind: 'delete',
          text: delTok.text,
          oldStart: delTok.start,
          oldEnd: delTok.end,
        });
        x -= 1;
      }
    }
  }

  revOps.reverse();
  return revOps;
}

function buildHunksAndSegmentsFromOps(ops: RawOp[]): {
  segments: TextDiffSegment[];
  hunks: TextDiffHunk[];
} {
  const segments: TextDiffSegment[] = [];
  const hunks: TextDiffHunk[] = [];

  let i = 0;
  while (i < ops.length) {
    const op = ops[i]!;
    if (op.kind === 'equal') {
      let eqText = op.text;
      i += 1;
      while (i < ops.length && ops[i]!.kind === 'equal') {
        eqText += ops[i]!.text;
        i += 1;
      }
      if (eqText) {
        segments.push({ kind: 'equal', text: eqText });
      }
      continue;
    }

    let delText = '';
    let insText = '';
    let start = op.oldStart;
    let end = op.oldEnd;

    while (i < ops.length && ops[i]!.kind !== 'equal') {
      const cur = ops[i]!;
      if (cur.oldStart < start) start = cur.oldStart;
      if (cur.oldEnd > end) end = cur.oldEnd;
      if (cur.kind === 'delete') delText += cur.text;
      else insText += cur.text;
      i += 1;
    }

    if (delText) segments.push({ kind: 'delete', text: delText });
    if (insText) segments.push({ kind: 'insert', text: insText });

    hunks.push({
      kind: delText && insText ? 'replace' : delText ? 'delete' : 'insert',
      start,
      end,
      oldText: delText,
      newText: insText,
    });
  }

  return { segments, hunks };
}

function mergeTinyNoiseBridges(
  segments: TextDiffSegment[],
  oldText: string,
): { segments: TextDiffSegment[]; hunks: TextDiffHunk[] } {
  // Collapse a single-character non-punctuation/non-whitespace equal bridge only when flanked
  // by substantial edits on both sides (each >= 3 chars), preventing noisy particle splits in
  // heavily rewritten clauses while preserving genuine word/phrase edits.
  const items: Array<
    | { kind: 'equal'; text: string; oldStart: number; oldEnd: number }
    | { kind: 'edit'; delText: string; insText: string; oldStart: number; oldEnd: number }
  > = [];

  let oldCursor = 0;
  let i = 0;
  while (i < segments.length) {
    const seg = segments[i]!;
    if (seg.kind === 'equal') {
      items.push({
        kind: 'equal',
        text: seg.text,
        oldStart: oldCursor,
        oldEnd: oldCursor + seg.text.length,
      });
      oldCursor += seg.text.length;
      i += 1;
      continue;
    }
    let delText = '';
    let insText = '';
    const start = oldCursor;
    while (i < segments.length && segments[i]!.kind !== 'equal') {
      const cur = segments[i]!;
      if (cur.kind === 'delete') {
        delText += cur.text;
        oldCursor += cur.text.length;
      } else {
        insText += cur.text;
      }
      i += 1;
    }
    items.push({ kind: 'edit', delText, insText, oldStart: start, oldEnd: oldCursor });
  }

  let changed = true;
  while (changed) {
    changed = false;
    for (let j = 1; j < items.length - 1; j++) {
      const mid = items[j]!;
      const prev = items[j - 1]!;
      const next = items[j + 1]!;
      if (mid.kind !== 'equal' || prev.kind !== 'edit' || next.kind !== 'edit') continue;
      if (mid.text.length !== 1 || BRIDGE_KEEP_CHAR_REGEX.test(mid.text)) continue;
      const prevMax = Math.max(prev.delText.length, prev.insText.length);
      const nextMax = Math.max(next.delText.length, next.insText.length);
      if (prevMax < 3 || nextMax < 3) continue;

      const merged = {
        kind: 'edit' as const,
        delText: prev.delText + mid.text + next.delText,
        insText: prev.insText + mid.text + next.insText,
        oldStart: prev.oldStart,
        oldEnd: next.oldEnd,
      };
      items.splice(j - 1, 3, merged);
      changed = true;
      break;
    }
  }

  const outSegments: TextDiffSegment[] = [];
  const outHunks: TextDiffHunk[] = [];
  for (const it of items) {
    if (it.kind === 'equal') {
      outSegments.push({ kind: 'equal', text: it.text });
    } else {
      if (it.delText) outSegments.push({ kind: 'delete', text: it.delText });
      if (it.insText) outSegments.push({ kind: 'insert', text: it.insText });
      outHunks.push({
        kind: it.delText && it.insText ? 'replace' : it.delText ? 'delete' : 'insert',
        start: it.oldStart,
        end: it.oldEnd,
        oldText: oldText.slice(it.oldStart, it.oldEnd),
        newText: it.insText,
      });
    }
  }

  return { segments: outSegments, hunks: outHunks };
}

export function computeFineGrainedDiff(oldText: string, newText: string): FineGrainedDiffResult {
  if (oldText === newText) {
    return {
      unchanged: true,
      shouldUseWholeReplace: false,
      equalRatio: 1,
      segments: oldText ? [{ kind: 'equal', text: oldText }] : [],
      hunks: [],
    };
  }

  if (!oldText) {
    return {
      unchanged: false,
      shouldUseWholeReplace: true,
      equalRatio: 0,
      segments: [{ kind: 'insert', text: newText }],
      hunks: [{ kind: 'insert', start: 0, end: 0, oldText: '', newText }],
    };
  }

  if (!newText) {
    return {
      unchanged: false,
      shouldUseWholeReplace: true,
      equalRatio: 0,
      segments: [{ kind: 'delete', text: oldText }],
      hunks: [{ kind: 'delete', start: 0, end: oldText.length, oldText, newText: '' }],
    };
  }

  const oldTokens = tokenizeForDiff(oldText);
  const newTokens = tokenizeForDiff(newText);

  let prefixCount = 0;
  const minLen = Math.min(oldTokens.length, newTokens.length);
  while (prefixCount < minLen && oldTokens[prefixCount]!.text === newTokens[prefixCount]!.text) {
    prefixCount += 1;
  }

  let suffixCount = 0;
  while (
    suffixCount < minLen - prefixCount &&
    oldTokens[oldTokens.length - 1 - suffixCount]!.text ===
      newTokens[newTokens.length - 1 - suffixCount]!.text
  ) {
    suffixCount += 1;
  }

  const oldMidStartIdx = prefixCount;
  const oldMidEndIdx = oldTokens.length - suffixCount;
  const newMidStartIdx = prefixCount;
  const newMidEndIdx = newTokens.length - suffixCount;

  const prefixEndOffset = prefixCount > 0 ? oldTokens[prefixCount - 1]!.end : 0;
  const suffixStartOffset = suffixCount > 0 ? oldTokens[oldMidEndIdx]!.start : oldText.length;

  const oldMid = oldTokens.slice(oldMidStartIdx, oldMidEndIdx);
  const newMid = newTokens.slice(newMidStartIdx, newMidEndIdx);

  const ops: RawOp[] = [];
  if (prefixCount > 0) {
    ops.push({
      kind: 'equal',
      text: oldText.slice(0, prefixEndOffset),
      oldStart: 0,
      oldEnd: prefixEndOffset,
    });
  }

  if (oldMid.length === 0) {
    ops.push({
      kind: 'insert',
      text: newMid.map((t) => t.text).join(''),
      oldStart: prefixEndOffset,
      oldEnd: prefixEndOffset,
    });
  } else if (newMid.length === 0) {
    ops.push({
      kind: 'delete',
      text: oldText.slice(prefixEndOffset, suffixStartOffset),
      oldStart: prefixEndOffset,
      oldEnd: suffixStartOffset,
    });
  } else if (oldMid.length === 1 && newMid.length === 1) {
    ops.push({
      kind: 'delete',
      text: oldMid[0]!.text,
      oldStart: oldMid[0]!.start,
      oldEnd: oldMid[0]!.end,
    });
    ops.push({
      kind: 'insert',
      text: newMid[0]!.text,
      oldStart: oldMid[0]!.start,
      oldEnd: oldMid[0]!.end,
    });
  } else {
    const midOps = myersDiffTokens(oldMid, newMid);
    if (midOps) {
      ops.push(...midOps);
    } else {
      // Edit distance exceeded safety cap; keep common prefix/suffix and replace the middle span
      ops.push({
        kind: 'delete',
        text: oldText.slice(prefixEndOffset, suffixStartOffset),
        oldStart: prefixEndOffset,
        oldEnd: suffixStartOffset,
      });
      ops.push({
        kind: 'insert',
        text: newMid.map((t) => t.text).join(''),
        oldStart: prefixEndOffset,
        oldEnd: suffixStartOffset,
      });
    }
  }

  if (suffixCount > 0) {
    ops.push({
      kind: 'equal',
      text: oldText.slice(suffixStartOffset),
      oldStart: suffixStartOffset,
      oldEnd: oldText.length,
    });
  }

  const initial = buildHunksAndSegmentsFromOps(ops);
  const cleaned = mergeTinyNoiseBridges(initial.segments, oldText);

  const equalChars = cleaned.segments
    .filter((s) => s.kind === 'equal')
    .reduce((acc, s) => acc + s.text.length, 0);
  const maxLen = Math.max(oldText.length, newText.length);
  const equalRatio = maxLen > 0 ? equalChars / maxLen : 1;

  const hasSubstantialEqual = cleaned.segments.some((s) => s.kind === 'equal' && s.text.length >= 2);
  const shouldUseWholeReplace =
    equalChars === 0 ||
    equalRatio < 0.2 ||
    (equalRatio < WHOLE_REPLACE_RATIO_THRESHOLD &&
      cleaned.hunks.length > 1 &&
      (!hasSubstantialEqual || equalRatio < 0.25));

  return {
    unchanged: cleaned.hunks.length === 0,
    shouldUseWholeReplace,
    equalRatio,
    segments: shouldUseWholeReplace
      ? [
          { kind: 'delete', text: oldText },
          { kind: 'insert', text: newText },
        ]
      : cleaned.segments,
    hunks: shouldUseWholeReplace
      ? [{ kind: 'replace', start: 0, end: oldText.length, oldText, newText }]
      : cleaned.hunks,
  };
}

/**
 * Builds a Word-safe literal search anchor around [start, end) inside sourceText.
 * Expands context symmetrically up to maxAnchorLen while avoiding Word control chars
 * and keeping escaped length safely below Word's 255-character search limit.
 */
export function buildUniqueSearchAnchor(
  sourceText: string,
  start: number,
  end: number,
  maxAnchorLen = 200,
): SearchAnchor | null {
  if (start < 0 || end < start || end > sourceText.length) return null;
  const targetText = sourceText.slice(start, end);
  const isInsert = start === end;

  if (targetText && containsUnsafeWordFindChar(targetText)) {
    return null;
  }

  const fitsWordLimit = (text: string) =>
    text.length <= maxAnchorLen && escapeWordFindLiteral(text).length <= 230;

  let left = start;
  let right = end;
  let insertSide: 'after' | 'before' | undefined;

  if (isInsert) {
    if (start > 0) {
      const candidateLeft = stepLeftCodePoint(sourceText, start);
      if (!containsUnsafeWordFindChar(sourceText.slice(candidateLeft, start))) {
        left = candidateLeft;
        insertSide = 'after';
      }
    }
    if (!insertSide && end < sourceText.length) {
      const candidateRight = stepRightCodePoint(sourceText, end);
      if (!containsUnsafeWordFindChar(sourceText.slice(end, candidateRight))) {
        right = candidateRight;
        insertSide = 'before';
      }
    }
    if (!insertSide) return null;
  }

  const canExpandLeft = (nextLeft: number) => {
    if (nextLeft === left) return false;
    const chunk = sourceText.slice(nextLeft, left);
    if (containsUnsafeWordFindChar(chunk)) return false;
    return fitsWordLimit(sourceText.slice(nextLeft, right));
  };

  const canExpandRight = (nextRight: number) => {
    if (nextRight === right) return false;
    const chunk = sourceText.slice(right, nextRight);
    if (containsUnsafeWordFindChar(chunk)) return false;
    return fitsWordLimit(sourceText.slice(left, nextRight));
  };

  let preferLeft = isInsert ? insertSide === 'after' : true;

  for (let iter = 0; iter < maxAnchorLen + 4; iter++) {
    const anchorText = sourceText.slice(left, right);
    const firstIdx = sourceText.indexOf(anchorText);
    const lastIdx = sourceText.lastIndexOf(anchorText);
    const isUnique = firstIdx === lastIdx && firstIdx === left;

    if (isUnique && fitsWordLimit(anchorText)) {
      if (isInsert) {
        if (insertSide === 'after') {
          const leftPrefix = sourceText.slice(left, start);
          return {
            anchorStart: left,
            anchorEnd: right,
            anchorText,
            anchorOccurrenceIndex: 0,
            isUnique: true,
            relStart: start - left,
            relEnd: start - left,
            insertSide: 'after',
            subSearchText: leftPrefix === anchorText ? '' : leftPrefix,
            subOccurrenceIndex: 0,
          };
        }
        return {
          anchorStart: left,
          anchorEnd: right,
          anchorText,
          anchorOccurrenceIndex: 0,
          isUnique: true,
          relStart: 0,
          relEnd: 0,
          insertSide: 'before',
          subSearchText: '',
          subOccurrenceIndex: 0,
        };
      }

      const relStart = start - left;
      const relEnd = end - left;
      if (left === start && right === end) {
        return {
          anchorStart: left,
          anchorEnd: right,
          anchorText,
          anchorOccurrenceIndex: 0,
          isUnique: true,
          relStart: 0,
          relEnd: anchorText.length,
          subSearchText: '',
          subOccurrenceIndex: 0,
        };
      }

      const subIdx = findNonOverlappingMatchIndex(anchorText, targetText, relStart);
      if (subIdx >= 0) {
        return {
          anchorStart: left,
          anchorEnd: right,
          anchorText,
          anchorOccurrenceIndex: 0,
          isUnique: true,
          relStart,
          relEnd,
          subSearchText: targetText,
          subOccurrenceIndex: subIdx,
        };
      }
      // Target was shadowed by an overlapping match inside anchorText (e.g. "aa" in "aaa");
      // keep expanding slightly in case adding context clarifies, otherwise caller can use start/end.
    }

    const nextLeft = stepLeftCodePoint(sourceText, left);
    const nextRight = stepRightCodePoint(sourceText, right);
    const okLeft = canExpandLeft(nextLeft);
    const okRight = canExpandRight(nextRight);
    // Keep insertSide === 'before' anchored at index `start` so relStart stays 0
    const allowLeft = isInsert && insertSide === 'before' ? false : okLeft;

    if (!allowLeft && !okRight) break;
    if (allowLeft && okRight) {
      if (preferLeft) left = nextLeft;
      else right = nextRight;
      preferLeft = !preferLeft;
    } else if (allowLeft) {
      left = nextLeft;
    } else {
      right = nextRight;
    }
  }

  // Non-unique fallback within length limits: return widest anchor plus its non-overlapping index
  const anchorText = sourceText.slice(left, right);
  if (!anchorText || !fitsWordLimit(anchorText)) return null;
  const anchorOccurrenceIndex = findNonOverlappingMatchIndex(sourceText, anchorText, left);
  if (anchorOccurrenceIndex < 0) return null;

  if (isInsert) {
    if (insertSide === 'after') {
      const leftPrefix = sourceText.slice(left, start);
      return {
        anchorStart: left,
        anchorEnd: right,
        anchorText,
        anchorOccurrenceIndex,
        isUnique: false,
        relStart: start - left,
        relEnd: start - left,
        insertSide: 'after',
        subSearchText: leftPrefix === anchorText ? '' : leftPrefix,
        subOccurrenceIndex: 0,
      };
    }
    return {
      anchorStart: left,
      anchorEnd: right,
      anchorText,
      anchorOccurrenceIndex,
      isUnique: false,
      relStart: 0,
      relEnd: 0,
      insertSide: 'before',
      subSearchText: '',
      subOccurrenceIndex: 0,
    };
  }

  const relStart = start - left;
  const subIdx = findNonOverlappingMatchIndex(anchorText, targetText, relStart);
  if (subIdx < 0) return null;
  return {
    anchorStart: left,
    anchorEnd: right,
    anchorText,
    anchorOccurrenceIndex,
    isUnique: false,
    relStart,
    relEnd: end - left,
    subSearchText: left === start && right === end ? '' : targetText,
    subOccurrenceIndex: subIdx,
  };
}
