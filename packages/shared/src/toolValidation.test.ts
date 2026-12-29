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

test('validateToolCallArgs accepts ppt_generate_native_slides mixed cells & optional nulls, and rejects rows:[null]', () => {
  const pptBuildTool: ToolDefinition = {
    name: 'ppt_generate_native_slides',
    description: 'build native slides',
    category: 'write',
    host: 'powerpoint',
    parameters: {
      type: 'object',
      properties: {
        slides: {
          type: 'array',
          items: {
            type: 'object',
            properties: {
              title: { type: 'string' },
              subtitle: { type: 'string' },
              table: {
                type: 'object',
                properties: {
                  headers: { type: 'array', items: { type: 'string' } },
                  rows: { type: 'array', items: { type: 'array', items: { type: 'string' } } },
                },
                required: ['headers', 'rows'],
              },
            },
            required: ['title'],
          },
        },
      },
      required: ['slides'],
    },
  };

  // Numeric cells inside slides[*].table.rows and optional null subtitle should pass and strip null
  const okRes = validateToolCallArgs(pptBuildTool, {
    slides: [
      {
        title: 'Q4 Summary',
        subtitle: null,
        table: {
          headers: ['Metric', 2025, 2026],
          rows: [['Revenue', 120.5, true], ['Margin', null, 0.35]],
        },
      },
    ],
  });
  assert.equal(okRes.ok, true);
  if (okRes.ok) {
    const slides = okRes.args.slides as Array<Record<string, unknown>>;
    assert.equal('subtitle' in slides[0]!, false);
  }

  // Structural null row inside rows: [null] MUST be rejected (both for excel_write_range and ppt_generate_native_slides)
  assert.equal(
    validateToolCallArgs(excelWriteTool, {
      startCell: 'A1',
      data: [null],
    }).ok,
    false,
  );
  assert.equal(
    validateToolCallArgs(pptBuildTool, {
      slides: [
        {
          title: 'Bad Table',
          table: {
            headers: ['A'],
            rows: [null],
          },
        },
      ],
    }).ok,
    false,
  );

  // Required field set to null MUST still be rejected
  assert.equal(validateToolCallArgs(wordResolveTool, { action: null }).ok, false);
  // Optional top-level field set to null is stripped cleanly
  const optNull = validateToolCallArgs(wordResolveTool, { action: 'accept', containsText: null });
  assert.equal(optNull.ok, true);
  if (optNull.ok) {
    assert.equal('containsText' in optNull.args, false);
  }
});
