import test from 'node:test';
import assert from 'node:assert/strict';
import {
  isTruncatedOrAbnormalFinishReason,
  isValidToolCallFinishReason,
  validateToolCallArgs,
} from './toolValidation.js';
import type { ToolDefinition } from './types.js';

const wordResolveTool: ToolDefinition = {
  name: 'word_resolve_tracked_changes',
  description: 'resolve tracked changes',
  category: 'write',
  host: 'word',
  parameters: {
    type: 'object',
    properties: {
      action: { type: 'string', enum: ['accept', 'reject'] },
      scope: { type: 'string', enum: ['all', 'filtered'] },
      paragraphIndex: { type: 'integer' },
      containsText: { type: 'string' },
    },
    required: ['action'],
  },
};

const excelWriteTool: ToolDefinition = {
  name: 'excel_write_range',
  description: 'write range',
  category: 'write',
  host: 'excel',
  parameters: {
    type: 'object',
    properties: {
      startCell: { type: 'string' },
      data: {
        type: 'array',
        items: { type: 'array', items: { type: 'string' } },
      },
      numberFormat: { type: 'string' },
    },
    required: ['startCell', 'data'],
  },
};

test('isValidToolCallFinishReason accepts normal stops and rejects truncated/missing reasons', () => {
  for (const ok of ['STOP', 'stop', 'tool_calls', 'tool_use', 'end_turn']) {
    assert.equal(isValidToolCallFinishReason(ok), true, `expected ${ok} to be valid`);
  }
  for (const bad of [undefined, '', 'MAX_TOKENS', 'length', 'MALFORMED_FUNCTION_CALL', 'SAFETY']) {
    assert.equal(isValidToolCallFinishReason(bad), false, `expected ${String(bad)} to be rejected`);
  }
  assert.equal(isTruncatedOrAbnormalFinishReason('MAX_TOKENS'), true);
  assert.equal(isTruncatedOrAbnormalFinishReason('length'), true);
  assert.equal(isTruncatedOrAbnormalFinishReason('STOP'), false);
});

test('validateToolCallArgs rejects _raw, missing required fields, bad enums, and wrong types', () => {
  assert.equal(validateToolCallArgs(wordResolveTool, { _raw: '{"action":"rej' }).ok, false);
  assert.equal(validateToolCallArgs(wordResolveTool, {}).ok, false);
  assert.equal(validateToolCallArgs(wordResolveTool, { action: 'rej' }).ok, false);
  assert.equal(validateToolCallArgs(wordResolveTool, { action: 'reject', paragraphIndex: 1.5 }).ok, false);
  assert.equal(
    validateToolCallArgs(wordResolveTool, { action: 'reject', containsText: 'clause' }).ok,
    true,
  );
  // Excel write range allows mixed string/number/boolean cells
  assert.equal(
    validateToolCallArgs(excelWriteTool, {
      startCell: 'A1',
      data: [
        ['00123', 456, true],
      ],
    }).ok,
    true,
  );
  // Strips undeclared extra keys when properties are declared, and rejects them when additionalProperties is false
  const stripped = validateToolCallArgs(wordResolveTool, {
    action: 'reject',
    containsText: 'clause',
    applyToAll: true,
  });
  assert.equal(stripped.ok, true);
  if (stripped.ok) {
    assert.equal('applyToAll' in stripped.args, false);
  }
  const strictTool: ToolDefinition = {
    ...wordResolveTool,
    parameters: { ...wordResolveTool.parameters, additionalProperties: false },
  };
  assert.equal(
    validateToolCallArgs(strictTool, {
      action: 'accept',
      scope: 'filtered',
      applyToAll: true,
    }).ok,
    false,
  );
});
