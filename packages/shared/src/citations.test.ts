import test from 'node:test';
import assert from 'node:assert/strict';
import { parseCitations } from './citations.js';

test('parseCitations extracts Word, Excel, PowerPoint, and PDF clickable references', () => {
  const input =
    '风险位于 [[word:p:4|第5段违约条款]]，相关测算见 [[excel:Summary!B2:D12]]，并将在 [[ppt:slide:3|第3页汇报]] 与 [[pdf:page:5|第5页]] / [[pdf:page:12:违约金|第12页违约金]] / [[pdf:p:2]] 中展示。';
  const segments = parseCitations(input);

  const citations = segments.filter((s) => s.type === 'citation');
  assert.equal(citations.length, 6);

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

  assert.deepEqual(citations[3]?.target, {
    host: 'pdf',
    kind: 'page',
    page: 5,
    search: undefined,
    label: '第5页',
  });

  assert.deepEqual(citations[4]?.target, {
    host: 'pdf',
    kind: 'page',
    page: 12,
    search: '违约金',
    label: '第12页违约金',
  });

  assert.deepEqual(citations[5]?.target, {
    host: 'pdf',
    kind: 'page',
    page: 2,
    search: undefined,
    label: '第 2 页',
  });
});

test('parseCitations preserves plain text when no tokens exist', () => {
  const segments = parseCitations('这是一段普通文本，没有引用。');
  assert.deepEqual(segments, [{ type: 'text', text: '这是一段普通文本，没有引用。' }]);
});

test('parseCitations handles Excel sheet names containing pipe (|) with or without custom label', () => {
  const input =
    '表一见 [[excel:A|B!C1:D2|汇总]]，表二见 [[excel:A|B!E3:F4]]，警告见 [[excel:Sheet1!A1|注意!]]';
  const citations = parseCitations(input).filter((s) => s.type === 'citation');
  assert.equal(citations.length, 3);
  assert.deepEqual(citations[0]?.target, {
    host: 'excel',
    kind: 'range',
    address: 'A|B!C1:D2',
    label: '汇总',
  });
  assert.deepEqual(citations[1]?.target, {
    host: 'excel',
    kind: 'range',
    address: 'A|B!E3:F4',
    label: 'A|B!E3:F4',
  });
  assert.deepEqual(citations[2]?.target, {
    host: 'excel',
    kind: 'range',
    address: 'Sheet1!A1',
    label: '注意!',
  });
});
