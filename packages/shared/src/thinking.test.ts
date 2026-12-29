import test from 'node:test';
import assert from 'node:assert/strict';
import { getModelThinkingCapability, normalizeThinkingLevelForModel } from './thinking.js';

test('gemini-helium exposes minimal through xhigh via gemini-level', () => {
  const cap = getModelThinkingCapability('gemini', 'gemini-helium');
  assert.equal(cap.supported, true);
  assert.equal(cap.mode, 'gemini-level');
  assert.deepEqual(cap.levels, ['minimal', 'low', 'medium', 'high', 'xhigh']);
  assert.equal(normalizeThinkingLevelForModel('gemini', 'gemini-helium', 'off'), 'minimal');
  assert.equal(normalizeThinkingLevelForModel('gemini', 'gemini-helium', 'xhigh'), 'xhigh');
});

test('gemini-2.5-flash and gemini-2.5-pro map to gemini-budget with correct levels', () => {
  const flash = getModelThinkingCapability('gemini', 'gemini-2.5-flash');
  assert.equal(flash.mode, 'gemini-budget');
  assert.equal(flash.levels.includes('off'), true);

  const pro = getModelThinkingCapability('gemini', 'gemini-2.5-pro');
  assert.equal(pro.mode, 'gemini-budget');
  assert.equal(pro.levels.includes('off'), false);
  assert.equal(normalizeThinkingLevelForModel('gemini', 'gemini-2.5-pro', 'off'), 'medium');
});

test('gemini-3.5-flash-lite maps to gemini-level with minimal through high', () => {
  const cap = getModelThinkingCapability('gemini', 'gemini-3.5-flash-lite');
  assert.equal(cap.supported, true);
  assert.equal(cap.mode, 'gemini-level');
  assert.deepEqual(cap.levels, ['minimal', 'low', 'medium', 'high']);
  assert.equal(normalizeThinkingLevelForModel('gemini', 'gemini-3.5-flash-lite', 'off'), 'minimal');
});

test('openai and anthropic models report accurate thinking support', () => {
  assert.equal(getModelThinkingCapability('openai-compatible', 'gpt-4.1').supported, false);
  assert.equal(getModelThinkingCapability('openai-compatible', 'o3-mini').mode, 'openai-effort');
  assert.equal(
    getModelThinkingCapability('anthropic-compatible', 'claude-sonnet-4-20250514').mode,
    'anthropic-budget',
  );
});
