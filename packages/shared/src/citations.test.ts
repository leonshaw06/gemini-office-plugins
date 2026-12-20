import test from 'node:test';
import assert from 'node:assert/strict';
import { parseCitations } from './citations.js';

test('parseCitations extracts Word, Excel, and PowerPoint clickable references', () => {
  const input =
    '风险位于 [[word:p:4|第5段违约条款]]，相关测算见 [[excel:Summary!B2:D12]]，并将在 [[ppt:slide:3|第3页汇报]] 中展示。';
  const segments = parseCitations(input);

  const citations = segments.filter((s) => s.type === 'citation');
  assert.equal(citations.length, 3);

  assert.deepEqual(citations[0]?.target, {
    host: 'word',
    kind: 'paragraph',
    index: 4,
    label: '第5段违约条款',
  });

  assert.deepEqual(citations[1]?.target, {
    host: 'excel',
    kind: 'range',
    address: 'Summary!B2:D12',
    label: 'Summary!B2:D12',
  });

  assert.deepEqual(citations[2]?.target, {
    host: 'powerpoint',
    kind: 'slide',
    slideIndex: 3,
    shapeId: undefined,
    label: '第3页汇报',
  });
});

test('parseCitations preserves plain text when no tokens exist', () => {
  const segments = parseCitations('这是一段普通文本，没有引用。');
  assert.deepEqual(segments, [{ type: 'text', text: '这是一段普通文本，没有引用。' }]);
});
