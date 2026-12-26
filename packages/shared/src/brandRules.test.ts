import test from 'node:test';
import assert from 'node:assert/strict';
import { formatBrandRulesForHost, resolveBrandRules } from './brandRules.js';
import type { BrandRuleItem } from './types.js';

test('resolveBrandRules migrates legacy brandMemory only when brandRules is undefined', () => {
  const migrated = resolveBrandRules(undefined, '  主色 #1E3A8A  ');
  assert.equal(migrated.length, 1);
  assert.deepEqual(migrated[0], {
    id: 'legacy_brand_1',
    category: 'common',
    text: '主色 #1E3A8A',
    enabled: true,
  });

  // Explicit empty array means the user cleared rules and must NOT resurrect legacy text
  assert.deepEqual(resolveBrandRules([], '主色 #1E3A8A'), []);

  // Structured array takes precedence over legacy brandMemory
  const structured: BrandRuleItem[] = [
    { id: 'r1', category: 'powerpoint', text: '默认使用微软雅黑', enabled: true },
  ];
  assert.deepEqual(resolveBrandRules(structured, 'legacy text'), structured);
});

test('formatBrandRulesForHost respects master switch, item toggles, and host categories', () => {
  const rules: BrandRuleItem[] = [
    { id: 'r1', category: 'common', text: '数字保留两位小数', enabled: true },
    { id: 'r2', category: 'word', text: '合同必须写明整改期', enabled: true },
    { id: 'r3', category: 'excel', text: '金额列使用千分位', enabled: true },
    { id: 'r4', category: 'powerpoint', text: 'PPT 默认微软雅黑\n标题结论先行', enabled: true },
    { id: 'r4b', category: 'pdf', text: 'PDF 批注统一使用中文', enabled: true },
    { id: 'r5', category: 'common', text: '已停用规范', enabled: false },
    { id: 'r6', category: 'word', text: '   ', enabled: true },
  ];

  assert.equal(
    formatBrandRulesForHost({ brandRulesEnabled: false, brandRules: rules }, 'powerpoint'),
    '',
  );

  assert.equal(
    formatBrandRulesForHost({ brandRulesEnabled: true, brandRules: rules }, 'powerpoint'),
    '- [通用] 数字保留两位小数\n- [PPT] PPT 默认微软雅黑\n  标题结论先行',
  );

  assert.equal(
    formatBrandRulesForHost({ brandRulesEnabled: true, brandRules: rules }, 'word'),
    '- [通用] 数字保留两位小数\n- [Word] 合同必须写明整改期',
  );

  assert.equal(
    formatBrandRulesForHost({ brandRulesEnabled: true, brandRules: rules }, 'excel'),
    '- [通用] 数字保留两位小数\n- [Excel] 金额列使用千分位',
  );

  assert.equal(
    formatBrandRulesForHost({ brandRulesEnabled: true, brandRules: rules }, 'pdf'),
    '- [通用] 数字保留两位小数\n- [PDF] PDF 批注统一使用中文',
  );

  assert.equal(
    formatBrandRulesForHost({ brandRulesEnabled: true, brandRules: rules }, 'browser'),
    '- [通用] 数字保留两位小数',
  );

  // Legacy fallback works when brandRules is absent and master switch is not false
  assert.equal(
    formatBrandRulesForHost({ brandMemory: '品牌主色 #1E3A8A' }, 'word'),
    '- [通用] 品牌主色 #1E3A8A',
  );
  assert.equal(
    formatBrandRulesForHost({ brandRulesEnabled: false, brandMemory: '品牌主色 #1E3A8A' }, 'word'),
    '',
  );
});
