import test from 'node:test';
import assert from 'node:assert/strict';
import { createApp } from './app.js';
import { buildNativeSlidesBase64, parsePptxTheme } from './ooxml/pptEngine.js';

test('GET /api/health returns ok status', async () => {
  const app = createApp();
  const res = await app.request('/api/health');
  assert.equal(res.status, 200);
  const json = (await res.json()) as { ok: boolean; service: string };
  assert.equal(json.ok, true);
  assert.equal(json.service, 'gemini-office-hub');
});

test('GET /api/config returns masked provider list', async () => {
  const app = createApp();
  const res = await app.request('/api/config');
  assert.equal(res.status, 200);
  const json = (await res.json()) as {
    activeProviderId: string;
    providers: Array<{ id: string; hasApiKey: boolean }>;
  };
  assert.ok(json.activeProviderId);
  assert.ok(json.providers.length >= 3);
  assert.equal('apiKey' in (json.providers[0] as Record<string, unknown>), false);
});

test('PPTX buildNativeSlidesBase64 + parsePptxTheme round-trip preserves slide dimensions', async () => {
  const base64 = await buildNativeSlidesBase64({
    theme: {
      slideWidthInches: 13.333,
      slideHeightInches: 7.5,
      colors: {
        dk1: '111827',
        lt1: 'FFFFFF',
        dk2: '374151',
        lt2: 'F3F4F6',
        accent1: '1D4ED8',
        accent2: '0EA5E9',
        accent3: '059669',
        accent4: 'D97706',
        accent5: '7C3AED',
        accent6: 'DB2777',
      },
      fonts: { major: 'Microsoft YaHei', minor: 'Microsoft YaHei' },
    },
    slides: [
      {
        layout: 'title',
        title: 'Q4 经营复盘汇报',
        subtitle: 'Gemini Office 自动生成',
      },
      {
        layout: 'chart-with-insights',
        title: '各季度营收保持双位数增长',
        chart: {
          type: 'column',
          title: '季度营收（百万元）',
          categories: ['Q1', 'Q2', 'Q3', 'Q4'],
          series: [{ name: '营收', values: [120, 145, 168, 210] }],
        },
        bullets: ['Q4 环比增长 25%，创年度新高', '核心企业客户续费率达 96%'],
        notes: '本页展示全年营收增长趋势。',
      },
      {
        layout: 'cards',
        title: '关键业务指标一览',
        cards: [
          { metric: '¥2.1亿', title: 'Q4 营收', body: '同比 +32%' },
          { metric: '96%', title: '净留存率', body: '大客户续费稳健' },
          { metric: '42%', title: '毛利率', body: '较上季提升 3.1pt' },
        ],
      },
    ],
  });

  assert.ok(base64.length > 5000);
  const parsed = await parsePptxTheme(base64);
  assert.ok(Math.abs(parsed.slideWidthInches - 13.333) < 0.05);
  assert.ok(Math.abs(parsed.slideHeightInches - 7.5) < 0.05);
});

test('POST /api/workspace and GET /api/workspace round-trip works', async () => {
  const app = createApp();
  const createRes = await app.request('/api/workspace', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      id: 'ws_unit_test_1',
      title: '测试财务汇总',
      sourceHost: 'excel',
      kind: 'table',
      content: '| Q1 | Q2 |\n| 100 | 125 |',
    }),
  });
  assert.equal(createRes.status, 200);

  const getRes = await app.request('/api/workspace/ws_unit_test_1');
  assert.equal(getRes.status, 200);
  const getJson = (await getRes.json()) as { ok: boolean; artifact: { title: string } };
  assert.equal(getJson.artifact.title, '测试财务汇总');

  // Cleanup test artifact
  const delRes = await app.request('/api/workspace/ws_unit_test_1', { method: 'DELETE' });
  assert.equal(delRes.status, 200);
});
