import test from 'node:test';
import assert from 'node:assert/strict';
import { filterModelsByQuery, scoreFuzzyMatch } from './modelSearch.js';
import type { ModelInfo } from './types.js';

const SAMPLE_MODELS: ModelInfo[] = [
  { id: 'lyria-4', displayName: 'Lyria 4', providerKind: 'gemini' },
  { id: 'gemini-nano-banana-3', displayName: 'Nano Banana 3', providerKind: 'gemini' },
  { id: 'lyria-3.5', displayName: 'Lyria 3.5', providerKind: 'gemini' },
  { id: 'gemma-4-31b-it', displayName: 'Gemma 4 31B IT', providerKind: 'gemini' },
  { id: 'gemma-4-26b-a4b-it', displayName: 'Gemma 4 26B A4B IT', providerKind: 'gemini' },
  { id: 'gemini-omni-flash-preview', displayName: 'Gemini Omni Flash Preview', providerKind: 'gemini' },
  { id: 'gemini-omni-1.2-flash', displayName: 'Gemini Omni 1.2 Flash', providerKind: 'gemini' },
];

test('filterModelsByQuery returns original order for blank query', () => {
  const result = filterModelsByQuery(SAMPLE_MODELS, '   ');
  assert.deepEqual(
    result.map((m) => m.id),
    SAMPLE_MODELS.map((m) => m.id),
  );
});

test('filterModelsByQuery supports multi-token fuzzy matching and ranks exact/substring higher', () => {
  const exact = filterModelsByQuery(SAMPLE_MODELS, 'lyria-4');
  assert.equal(exact[0]?.id, 'lyria-4');

  const multiToken = filterModelsByQuery(SAMPLE_MODELS, 'omni flash');
  assert.deepEqual(
    multiToken.map((m) => m.id),
    ['gemini-omni-flash-preview', 'gemini-omni-1.2-flash'],
  );

  const subseq = filterModelsByQuery(SAMPLE_MODELS, 'gnb3');
  assert.deepEqual(
    subseq.map((m) => m.id),
    ['gemini-nano-banana-3'],
  );

  const gemma31 = filterModelsByQuery(SAMPLE_MODELS, 'gm 31');
  assert.deepEqual(
    gemma31.map((m) => m.id),
    ['gemma-4-31b-it'],
  );
});

test('filterModelsByQuery matches displayName case-insensitively and returns empty on miss', () => {
  const byName = filterModelsByQuery(SAMPLE_MODELS, 'NANO BANANA');
  assert.deepEqual(
    byName.map((m) => m.id),
    ['gemini-nano-banana-3'],
  );

  assert.deepEqual(filterModelsByQuery(SAMPLE_MODELS, 'claude'), []);
  assert.equal(scoreFuzzyMatch('gemma-4-31b-it', 'xyz'), null);
});
