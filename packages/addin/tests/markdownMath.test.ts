import test from 'node:test';
import assert from 'node:assert/strict';
import { unified } from 'unified';
import remarkParse from 'remark-parse';
import remarkGfm from 'remark-gfm';
import remarkCjkFriendly from 'remark-cjk-friendly';
import remarkMath from 'remark-math';
import remarkRehype from 'remark-rehype';
import rehypeKatex from 'rehype-katex';
import type { CitationTarget } from '@gemini-office/shared';
import {
  CITATION_HREF_PREFIX,
  prepareMarkdownForRender,
  remarkSafeHtmlBreaks,
} from '../src/ui/components/markdownMath.ts';

interface HastNode {
  type: string;
  tagName?: string;
  value?: string;
  properties?: Record<string, unknown>;
  children?: HastNode[];
}

async function renderToHast(markdown: string): Promise<HastNode> {
  const prepared = prepareMarkdownForRender(markdown);
  const proc = unified()
    .use(remarkParse)
    .use(remarkGfm)
    .use(remarkCjkFriendly)
    .use(remarkMath)
    .use(remarkSafeHtmlBreaks)
    .use(remarkRehype)
    .use(rehypeKatex, { strict: 'ignore' });
  return (await proc.run(proc.parse(prepared))) as unknown as HastNode;
}

function collectNodes(root: HastNode, pred: (node: HastNode) => boolean): HastNode[] {
  const out: HastNode[] = [];
  const walk = (n: HastNode) => {
    if (pred(n)) out.push(n);
    if (Array.isArray(n.children)) {
      for (const c of n.children) walk(c);
    }
  };
  walk(root);
  return out;
}

function getText(node: HastNode): string {
  if (node.type === 'text') return node.value ?? '';
  if (!Array.isArray(node.children)) return '';
  return node.children.map(getText).join('');
}

function hasClass(node: HastNode, cls: string): boolean {
  const c = node.properties?.className;
  return Array.isArray(c) && c.includes(cls);
}

function getKatexAnnotations(root: HastNode): string[] {
  return collectNodes(root, (n) => n.type === 'element' && n.tagName === 'annotation').map(
    (n) => getText(n),
  );
}

test('renders PDF assistant screenshot formulas, table <br>, citations, and CJK bold cleanly', async () => {
  const sample = [
    '| 算例 | 障碍参数 | 初位置 | 燃耗 | 来源 |',
    '| --- | --- | --- | --- | --- |',
    '| **Case 4**（三障碍，Table I） | 障碍1 [1126, 100, 1000] /$30^\\circ$/$1.115$<br>障碍2 [1000, 70, 1600] /$10^\\circ$/$1.0005$<br>障碍3 [300, 0, 200] /$20^\\circ$/$1$ | [-75, 10, 40] | **378.1808** | [[pdf:page:9|第9页]] [[pdf:page:11|第11页]] |',
    '',
    '### 三、风险与局限',
    '1. **松弛因子 $s$ 强依赖与敏感性**：$s$ 偏小无解、偏大撞障；小顶角下 $10^{-4}$ 级微调即剧烈改变轨迹与燃耗，大顶角（如 $50^\\circ$）可行带极窄 [[pdf:page:5|第5页]] [[pdf:page:9|第9页]]。',
    '2. **未建模实际工程扰动**：忽略行星自转 [[pdf:page:2|第2页]]，且未纳入控制器**积分饱和（integral windup）**与**液体推进剂晃动（liquid propellant sloshing）**影响 [[pdf:page:11|第11页]]。',
  ].join('\n');

  const hast = await renderToHast(sample);

  // All 10 inline math formulas rendered via KaTeX
  const annotations = getKatexAnnotations(hast);
  assert.deepEqual(annotations, [
    '30^\\circ',
    '1.115',
    '10^\\circ',
    '1.0005',
    '20^\\circ',
    '1',
    's',
    's',
    '10^{-4}',
    '50^\\circ',
  ]);

  // Table has 5 columns intact and both <br> rendered as real <br> elements
  const trs = collectNodes(hast, (n) => n.type === 'element' && n.tagName === 'tr');
  assert.equal(trs.length, 2);
  const tds = collectNodes(trs[1]!, (n) => n.type === 'element' && n.tagName === 'td');
  assert.equal(tds.length, 5);
  const brs = collectNodes(tds[1]!, (n) => n.type === 'element' && n.tagName === 'br');
  assert.equal(brs.length, 2);

  // CJK bold with parentheses renders the intended bold phrases (NOT just "与")
  const strongTexts = collectNodes(hast, (n) => n.type === 'element' && n.tagName === 'strong').map(
    (n) => getText(n),
  );
  assert.ok(strongTexts.includes('积分饱和（integral windup）'));
  assert.ok(strongTexts.includes('液体推进剂晃动（liquid propellant sloshing）'));
  assert.ok(!strongTexts.includes('与'));

  // All 6 clickable PDF citations preserved
  const citeLinks = collectNodes(
    hast,
    (n) =>
      n.type === 'element' &&
      n.tagName === 'a' &&
      typeof n.properties?.href === 'string' &&
      n.properties.href.startsWith(CITATION_HREF_PREFIX),
  );
  assert.equal(citeLinks.length, 6);
});

test('normalizes LaTeX \\(...\\), \\[...\\], and standalone $$...$$ to inline/display KaTeX', async () => {
  const sample = [
    '行内公式 \\(a^2 + b^2 = c^2\\) 与相邻公式 \\(x\\)\\(y\\)。',
    '',
    '单行块级公式：',
    '$$J = \\int_0^{t_f} \\|u(t)\\| \\, dt$$',
    '',
    '方括号块级公式：',
    '\\[',
    '\\min_{u} \\sum_{i=1}^{N} \\|u_i\\|_2',
    '\\]',
    '',
    '普通转义引用 \\[1\\] 和 \\[注\\] 以及转义链接 \\[标题\\](https://example.com) 不应误判为公式。',
  ].join('\n');

  const hast = await renderToHast(sample);
  const annotations = getKatexAnnotations(hast);
  assert.deepEqual(annotations, [
    'a^2 + b^2 = c^2',
    'x',
    'y',
    'J = \\int_0^{t_f} \\|u(t)\\| \\, dt',
    '\\min_{u} \\sum_{i=1}^{N} \\|u_i\\|_2',
  ]);

  const displayBlocks = collectNodes(hast, (n) => hasClass(n, 'katex-display'));
  assert.equal(displayBlocks.length, 2);
});

test('protects currency dollar signs while still rendering real math in the same sentence', async () => {
  const sample = [
    '售价 $100 和 $200 美元，区间 $10~$20。',
    '',
    '预算 $100 美元，其中松弛因子 $s$ 取 $1.115$。',
    '',
    '紧凑写法：售价$100，公式$s$很关键；括号 ($100)($x$)。',
    '',
    '流式未闭合公式 $10^{-4',
  ].join('\n');

  const hast = await renderToHast(sample);
  const annotations = getKatexAnnotations(hast);
  assert.deepEqual(annotations, ['s', '1.115', 's', 'x']);

  const paragraphs = collectNodes(hast, (n) => n.type === 'element' && n.tagName === 'p');
  assert.equal(getText(paragraphs[0]!), '售价 $100 和 $200 美元，区间 $10~$20。');
  assert.ok(getText(paragraphs[1]!).includes('预算 $100 美元'));
  assert.ok(getText(paragraphs[2]!).includes('售价$100，公式'));
  assert.equal(getText(paragraphs[3]!), '流式未闭合公式 $10^{-4');
});

test('handles pipes inside math in GFM tables without breaking columns or currency cells', async () => {
  const sample = [
    '| 项 | 表达式 | 价格 |',
    '| --- | --- | --- |',
    '| 范数 | $\\|u(t)\\|_2 \\le u_{\\max}$ | $100 |',
    '| 绝对值 | $|x| + |y|$ | $200 |',
    '| 独立变量 | $10 | $s$ |',
  ].join('\n');

  const hast = await renderToHast(sample);
  const trs = collectNodes(hast, (n) => n.type === 'element' && n.tagName === 'tr');
  assert.equal(trs.length, 4);
  for (let i = 1; i < trs.length; i += 1) {
    const tds = collectNodes(trs[i]!, (n) => n.type === 'element' && n.tagName === 'td');
    assert.equal(tds.length, 3, `row ${i} should keep exactly 3 columns`);
  }

  const annotations = getKatexAnnotations(hast);
  assert.deepEqual(annotations, [
    '\\|u(t)\\|_2 \\le u_{\\max}',
    '\\vert x\\vert + \\vert y\\vert',
    's',
  ]);
});

test('never alters math, citations, or <br> inside fenced code blocks or inline code spans', async () => {
  const sample = [
    '行内代码 `$30^\\circ$` 与 `\\(a+b\\)` 与 `$$x$$` 不应渲染，但公式 $x^2$ 应渲染。',
    '',
    '```tex',
    '$30^\\circ$ \\[E=mc^2\\] [[pdf:page:1|第1页]] <br>',
    '```',
  ].join('\n');

  const hast = await renderToHast(sample);
  const annotations = getKatexAnnotations(hast);
  assert.deepEqual(annotations, ['x^2']);

  const codeNodes = collectNodes(hast, (n) => n.type === 'element' && n.tagName === 'code');
  const codeTexts = codeNodes.map((n) => getText(n));
  assert.ok(codeTexts.includes('$30^\\circ$'));
  assert.ok(codeTexts.includes('\\(a+b\\)'));
  assert.ok(codeTexts.includes('$$x$$'));
  assert.ok(codeTexts.some((t) => t.includes('[[pdf:page:1|第1页]] <br>')));

  // Only safe <br> is converted; arbitrary HTML stays inert (no <script> / <img> elements)
  const unsafeHast = await renderToHast('安全文本<br><script>alert(1)</script><img src=x onerror=alert(1)>');
  assert.equal(collectNodes(unsafeHast, (n) => n.tagName === 'br').length, 1);
  assert.equal(collectNodes(unsafeHast, (n) => n.tagName === 'script').length, 0);
  assert.equal(collectNodes(unsafeHast, (n) => n.tagName === 'img').length, 0);
});

test('encodes parentheses inside PDF citation search phrases and survives malformed LaTeX', async () => {
  const sample =
    '详见 [[pdf:page:11:integral windup (Eq. 1)|第11页·积分饱和]]，异常公式 $\\frac{1$ 不应崩溃。';
  const hast = await renderToHast(sample);

  const citeLinks = collectNodes(
    hast,
    (n) =>
      n.type === 'element' &&
      n.tagName === 'a' &&
      typeof n.properties?.href === 'string' &&
      n.properties.href.startsWith(CITATION_HREF_PREFIX),
  );
  assert.equal(citeLinks.length, 1);
  const raw = String(citeLinks[0]!.properties!.href).slice(CITATION_HREF_PREFIX.length);
  const decoded = JSON.parse(decodeURIComponent(raw)) as CitationTarget;
  assert.deepEqual(decoded, {
    host: 'pdf',
    kind: 'page',
    page: 11,
    search: 'integral windup (Eq. 1)',
    label: '第11页·积分饱和',
  });
});

test('P1-09: protects inline-code citations, GFM table currency+math pipes, ASCII currency, unclosed $$, and display math after inline code', async () => {
  // 1) Inline code containing a citation must NOT be converted to a link, while bare `[[pdf:page:1]]` still unwraps
  const inlineCodeSample = '示例：`format: [[pdf:page:1]]`，以及 `[[pdf:page:2|第2页]]`。';
  const h1 = await renderToHast(inlineCodeSample);
  const codeNodes1 = collectNodes(h1, (n) => n.type === 'element' && n.tagName === 'code');
  assert.ok(codeNodes1.some((c) => getText(c) === 'format: [[pdf:page:1]]'));
  const citeLinks1 = collectNodes(
    h1,
    (n) =>
      n.type === 'element' &&
      n.tagName === 'a' &&
      typeof n.properties?.href === 'string' &&
      n.properties.href.startsWith(CITATION_HREF_PREFIX),
  );
  assert.equal(citeLinks1.length, 1);

  // 2) GFM table row with currency in col 1 and norm pipe math in col 2
  const tableSample = [
    '| 费用 | 范数 |',
    '| --- | --- |',
    '| 费用$100 | 范数$|x|$ |',
  ].join('\n');
  const h2 = await renderToHast(tableSample);
  const rows2 = collectNodes(h2, (n) => n.type === 'element' && n.tagName === 'tr');
  assert.equal(rows2.length, 2);
  const tds2 = collectNodes(rows2[1]!, (n) => n.type === 'element' && n.tagName === 'td');
  assert.equal(tds2.length, 2);
  assert.equal(getText(tds2[0]!).trim(), '费用$100');
  assert.deepEqual(getKatexAnnotations(h2), ['\\vert x\\vert']);

  // 3) ASCII punctuation currency + math on same line
  const asciiCurr = 'The cost is $100. Formula: $x=1$ and $25 USD for $y=2$.';
  const h3 = await renderToHast(asciiCurr);
  assert.deepEqual(getKatexAnnotations(h3), ['x=1', 'y=2']);
  assert.ok(getText(h3).includes('cost is $100.'));

  // 4) Unclosed $$ must not turn into literal `$\$` or pair with downstream $z$
  const unclosedDouble = '流式输出未闭合 $$a + b\n\n下一段正常公式 $z=3$。';
  const prep4 = prepareMarkdownForRender(unclosedDouble);
  assert.ok(!prep4.includes('$\\$'));
  const h4 = await renderToHast(unclosedDouble);
  assert.deepEqual(getKatexAnnotations(h4), ['z=3']);

  // 5) Display math `\[ ... \]` after inline code on the same line (including inside blockquote)
  const afterCode = 'Run `cmd` \\[E = mc^2\\] now\n\n> Cite `fn()` \\[a^2 + b^2 = c^2\\]';
  const h5 = await renderToHast(afterCode);
  assert.deepEqual(getKatexAnnotations(h5), ['E = mc^2', 'a^2 + b^2 = c^2']);
  const displayBlocks5 = collectNodes(h5, (n) => hasClass(n, 'katex-display'));
  assert.equal(displayBlocks5.length, 2);
});
