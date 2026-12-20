import type { ModelInfo } from './types.js';

function isWordBoundary(text: string, idx: number): boolean {
  if (idx === 0) return true;
  const prev = text[idx - 1];
  return prev === '-' || prev === '_' || prev === '/' || prev === '.' || prev === ' ';
}

function scoreFuzzyToken(text: string, token: string): number | null {
  if (!token) return 0;
  if (text === token) return 1000;

  const subIdx = text.indexOf(token);
  if (subIdx >= 0) {
    let score = 500 - subIdx * 2 - text.length * 0.1;
    if (subIdx === 0) score += 80;
    else if (isWordBoundary(text, subIdx)) score += 40;
    return score;
  }

  let qi = 0;
  let score = 0;
  let streak = 0;
  let lastMatchIdx = -1;

  for (let ti = 0; ti < text.length && qi < token.length; ti++) {
    if (text[ti] === token[qi]) {
      streak = lastMatchIdx === ti - 1 ? streak + 1 : 1;
      score += 10 + (streak - 1) * 12;
      if (isWordBoundary(text, ti)) {
        score += ti === 0 ? 15 : 10;
      }
      if (lastMatchIdx >= 0 && ti - lastMatchIdx > 1) {
        score -= Math.min(8, ti - lastMatchIdx - 1);
      }
      lastMatchIdx = ti;
      qi += 1;
    }
  }

  if (qi < token.length) return null;
  return score - text.length * 0.05;
}

/**
 * Scores a fuzzy match between `text` and whitespace-separated query tokens.
 * Returns `null` if any token fails to match as a substring or subsequence.
 */
export function scoreFuzzyMatch(text: string, query: string): number | null {
  const lowerText = text.toLowerCase();
  const tokens = query.trim().toLowerCase().split(/\s+/).filter(Boolean);
  if (tokens.length === 0) return 0;

  let total = 0;
  for (const token of tokens) {
    const s = scoreFuzzyToken(lowerText, token);
    if (s === null) return null;
    total += s;
  }
  return total;
}

/**
 * Filters and ranks models by fuzzy match against `id` and `displayName`.
 * Preserves original order when `query` is empty/whitespace or scores tie.
 */
export function filterModelsByQuery<T extends Pick<ModelInfo, 'id' | 'displayName'>>(
  models: readonly T[],
  query: string,
): T[] {
  const q = query.trim();
  if (!q) return [...models];

  return models
    .map((m, idx) => {
      const idScore = scoreFuzzyMatch(m.id, q);
      const nameScore = m.displayName ? scoreFuzzyMatch(m.displayName, q) : null;
      const best =
        idScore === null
          ? nameScore
          : nameScore === null
            ? idScore
            : Math.max(idScore, nameScore);
      return best === null ? null : { m, score: best, idx };
    })
    .filter((item): item is { m: T; score: number; idx: number } => item !== null)
    .sort((a, b) => b.score - a.score || a.idx - b.idx)
    .map((item) => item.m);
}
