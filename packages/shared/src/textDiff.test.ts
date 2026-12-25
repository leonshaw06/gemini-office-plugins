import assert from 'node:assert/strict';
import test from 'node:test';
import {
  buildUniqueSearchAnchor,
  computeFineGrainedDiff,
  escapeWordFindLiteral,
  findNonOverlappingMatchIndex,
  tokenizeForDiff,
  type TextDiffHunk,
} from './textDiff.js';

function applyHunks(source: string, hunks: TextDiffHunk[]): string {
  // Apply right-to-left to verify disjointness and exact UTF-16 offsets
  const ordered = [...hunks].sort((a, b) => b.start - a.start);
  let out = source;
  for (const h of ordered) {
    assert.equal(
      source.slice(h.start, h.end),
      h.oldText,
      `hunk oldText mismatch at [${h.start}, ${h.end})`,
    );
    out = out.slice(0, h.start) + h.newText + out.slice(h.end);
  }
  return out;
}

test('tokenizeForDiff keeps Latin words, numbers, and surrogate pairs intact', () => {
  const tokens = tokenizeForDiff('第15条：Hello, café! 🎉完成').map((t) => t.text);
  assert.deepEqual(tokens, ['第', '15', '条', '：', 'Hello', ',', ' ', 'café', '!', ' ', '🎉', '完', '成']);
});

test('computeFineGrainedDiff handles identical and empty strings', () => {
  const same = computeFineGrainedDiff('保持不变。', '保持不变。');
  assert.equal(same.unchanged, true);
  assert.equal(same.hunks.length, 0);
  assert.equal(same.equalRatio, 1);

  const ins = computeFineGrainedDiff('', '新增文本');
  assert.equal(ins.shouldUseWholeReplace, true);
  assert.equal(applyHunks('', ins.hunks), '新增文本');

  const del = computeFineGrainedDiff('待删除文本', '');
  assert.equal(del.shouldUseWholeReplace, true);
  assert.equal(applyHunks('待删除文本', del.hunks), '');
});

test('computeFineGrainedDiff pinpoints single Chinese typo inside a full sentence', () => {
  const oldText = '我们公司将在明年三月完成产品发步并召开新闻发布会。';
  const newText = '我们公司将在明年三月完成产品发布并召开新闻发布会。';
  const diff = computeFineGrainedDiff(oldText, newText);

  assert.equal(diff.unchanged, false);
  assert.equal(diff.shouldUseWholeReplace, false);
  assert.equal(diff.hunks.length, 1);
  assert.deepEqual(diff.hunks[0], {
    kind: 'replace',
    start: 15,
    end: 16,
    oldText: '步',
    newText: '布',
  });
  assert.equal(applyHunks(oldText, diff.hunks), newText);
});

test('computeFineGrainedDiff handles pure deletion and pure insertion in Chinese sentences', () => {
  const oldDel = '乙方应当在收到甲方通知后的十五个工作日内完成交付。';
  const newDel = '乙方应当在收到甲方通知后的十个工作日内完成交付。';
  const diffDel = computeFineGrainedDiff(oldDel, newDel);
  assert.equal(diffDel.hunks.length, 1);
  assert.equal(diffDel.hunks[0]!.kind, 'delete');
  assert.equal(diffDel.hunks[0]!.oldText, '五');
  assert.equal(diffDel.hunks[0]!.newText, '');
  assert.equal(applyHunks(oldDel, diffDel.hunks), newDel);

  const oldIns = '甲方应当向乙方支付违约金人民币十万元整。';
  const newIns = '甲方应当向乙方支付违约金人民币二十万元整。';
  const diffIns = computeFineGrainedDiff(oldIns, newIns);
  assert.equal(diffIns.hunks.length, 1);
  assert.equal(diffIns.hunks[0]!.kind, 'insert');
  assert.equal(diffIns.hunks[0]!.oldText, '');
  assert.equal(diffIns.hunks[0]!.newText, '二');
  assert.equal(applyHunks(oldIns, diffIns.hunks), newIns);
});

test('computeFineGrainedDiff keeps English words and numbers whole', () => {
  const oldText = 'We should increase revenue by 15% in 2025.';
  const newText = 'We should improve revenue by 20% in 2026.';
  const diff = computeFineGrainedDiff(oldText, newText);

  assert.equal(diff.shouldUseWholeReplace, false);
  assert.deepEqual(
    diff.hunks.map((h) => ({ kind: h.kind, oldText: h.oldText, newText: h.newText })),
    [
      { kind: 'replace', oldText: 'increase', newText: 'improve' },
      { kind: 'replace', oldText: '15', newText: '20' },
      { kind: 'replace', oldText: '2025', newText: '2026' },
    ],
  );
  assert.equal(applyHunks(oldText, diff.hunks), newText);
});

test('computeFineGrainedDiff keeps % suffix on short numeric replacement', () => {
  const diff = computeFineGrainedDiff('100%', '200%');
  assert.equal(diff.shouldUseWholeReplace, false);
  assert.equal(diff.hunks.length, 1);
  assert.equal(diff.hunks[0]!.oldText, '100');
  assert.equal(diff.hunks[0]!.newText, '200');
  assert.equal(applyHunks('100%', diff.hunks), '200%');

  const diffYear = computeFineGrainedDiff('2025年', '2026年');
  assert.equal(diffYear.shouldUseWholeReplace, false);
  assert.equal(diffYear.hunks.length, 1);
  assert.equal(diffYear.hunks[0]!.oldText, '2025');
  assert.equal(diffYear.hunks[0]!.newText, '2026');
  assert.equal(applyHunks('2025年', diffYear.hunks), '2026年');
});

test('computeFineGrainedDiff handles multiple localized Chinese typos cleanly', () => {
  const oldText = '请核对以下名词：产品发步、补充协义、最终合通。';
  const newText = '请核对以下名词：产品发布、补充协议、最终合同。';
  const diff = computeFineGrainedDiff(oldText, newText);

  assert.equal(diff.shouldUseWholeReplace, false);
  assert.deepEqual(
    diff.hunks.map((h) => [h.oldText, h.newText]),
    [
      ['步', '布'],
      ['义', '议'],
      ['通', '同'],
    ],
  );
  assert.equal(applyHunks(oldText, diff.hunks), newText);
});

test('computeFineGrainedDiff falls back to whole replace for completely rewritten sentences', () => {
  const oldText = '本次会议讨论了公司未来的发展战略与目标。';
  const newText = '昨日审计确认年度财务报表全部符合会计准则。';
  const diff = computeFineGrainedDiff(oldText, newText);
  assert.equal(diff.shouldUseWholeReplace, true);
  assert.equal(diff.hunks.length, 1);
  assert.equal(applyHunks(oldText, diff.hunks), newText);

  const old2 = '我们昨天讨论了公司未来的发展计划。';
  const new2 = '昨天审计确认了年度财务报表全部合规。';
  const diff2 = computeFineGrainedDiff(old2, new2);
  assert.equal(diff2.shouldUseWholeReplace, true);
  assert.equal(applyHunks(old2, diff2.hunks), new2);
});

test('computeFineGrainedDiff merges single noisy particle bridge inside a rewritten clause', () => {
  const oldText = '第一部分保持完全不变。我们昨天在办公室讨论了新项目计划。';
  const newText = '第一部分保持完全不变。今天上午客户确认了最终合同金额。';
  const diff = computeFineGrainedDiff(oldText, newText);
  assert.equal(diff.shouldUseWholeReplace, false);
  assert.equal(diff.hunks.length, 1);
  assert.equal(diff.hunks[0]!.oldText, '我们昨天在办公室讨论了新项目计划');
  assert.equal(diff.hunks[0]!.newText, '今天上午客户确认了最终合同金额');
  assert.equal(applyHunks(oldText, diff.hunks), newText);
});

test('computeFineGrainedDiff handles emoji surrogate pairs accurately', () => {
  const oldText = '状态：🚀 已完成本次交付。';
  const newText = '状态：✅ 已完成本次交付。';
  const diff = computeFineGrainedDiff(oldText, newText);
  assert.equal(diff.hunks.length, 1);
  assert.equal(diff.hunks[0]!.oldText, '🚀');
  assert.equal(diff.hunks[0]!.newText, '✅');
  assert.equal(applyHunks(oldText, diff.hunks), newText);
});

test('findNonOverlappingMatchIndex mirrors Word Find non-overlapping semantics', () => {
  assert.equal(findNonOverlappingMatchIndex('aab', 'a', 1), 1);
  assert.equal(findNonOverlappingMatchIndex('aaa', 'aa', 0), 0);
  assert.equal(findNonOverlappingMatchIndex('aaa', 'aa', 1), -1);
  assert.equal(escapeWordFindLiteral('a^pb^^c'), 'a^^pb^^^^c');
});

test('buildUniqueSearchAnchor disambiguates repeated characters and insertions', () => {
  const text = '哈哈哈哈，这是测试，哈哈哈哈。';
  const anchor = buildUniqueSearchAnchor(text, 11, 12);
  assert.ok(anchor);
  assert.equal(anchor.isUnique, true);
  assert.equal(text.slice(anchor.anchorStart, anchor.anchorEnd), anchor.anchorText);
  assert.equal(anchor.subSearchText, '哈');
  assert.equal(
    findNonOverlappingMatchIndex(anchor.anchorText, anchor.subSearchText!, anchor.relStart),
    anchor.subOccurrenceIndex,
  );

  const text2 = '乙方应当在收到甲方通知后的十个工作日内完成交付。乙方应在十日内通知。';
  const insAnchor = buildUniqueSearchAnchor(text2, 29, 29);
  assert.ok(insAnchor);
  assert.equal(insAnchor.isUnique, true);
  assert.equal(insAnchor.insertSide, 'after');
  assert.equal(
    insAnchor.anchorStart + (insAnchor.subSearchText ? insAnchor.subSearchText.length : insAnchor.anchorText.length),
    29,
  );

  const startAnchor = buildUniqueSearchAnchor('先写这句。', 0, 0);
  assert.ok(startAnchor);
  assert.equal(startAnchor.insertSide, 'before');
  assert.equal(startAnchor.anchorStart, 0);
});
