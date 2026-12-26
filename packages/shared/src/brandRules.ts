import type { BrandRuleCategory, BrandRuleItem, OfficeHostType } from './types.js';

export const BRAND_RULE_CATEGORIES: readonly BrandRuleCategory[] = [
  'common',
  'word',
  'excel',
  'powerpoint',
  'pdf',
] as const;

export const BRAND_RULE_CATEGORY_LABELS: Record<BrandRuleCategory, string> = {
  common: '通用',
  word: 'Word',
  excel: 'Excel',
  powerpoint: 'PPT',
  pdf: 'PDF',
};

export function resolveBrandRules(
  brandRules?: BrandRuleItem[],
  brandMemory?: string,
): BrandRuleItem[] {
  if (Array.isArray(brandRules)) {
    return brandRules;
  }
  const legacy = brandMemory?.trim();
  if (legacy) {
    return [
      {
        id: 'legacy_brand_1',
        category: 'common',
        text: legacy,
        enabled: true,
      },
    ];
  }
  return [];
}

export function formatBrandRulesForHost(
  config: {
    brandRulesEnabled?: boolean;
    brandRules?: BrandRuleItem[];
    brandMemory?: string;
  },
  host: OfficeHostType,
): string {
  if (config.brandRulesEnabled === false) {
    return '';
  }
  const rules = resolveBrandRules(config.brandRules, config.brandMemory);
  const lines = rules
    .filter((item) => {
      if (!item || item.enabled === false) return false;
      if (!item.text || !item.text.trim()) return false;
      return item.category === 'common' || item.category === host;
    })
    .map((item) => {
      const label = BRAND_RULE_CATEGORY_LABELS[item.category] || '通用';
      const body = item.text.trim().replace(/\r?\n/g, '\n  ');
      return `- [${label}] ${body}`;
    });
  return lines.join('\n');
}
