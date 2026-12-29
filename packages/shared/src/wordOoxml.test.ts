import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import {
  parseWordOoxmlParagraphs,
  parseWordRangeOoxml,
  parseWordSingleParagraphOoxml,
} from './wordOoxml.js';

function wrapFlatOpc(bodyInnerXml: string, extraParts = ''): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<?mso-application progid="Word.Document"?>
<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
  <pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">
    <pkg:xmlData><Relationships/></pkg:xmlData>
  </pkg:part>
  ${extraParts}
  <pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">
    <pkg:xmlData>
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                  xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
                  xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
        <w:body>
          ${bodyInnerXml}
        </w:body>
      </w:document>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/styles.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml">
    <pkg:xmlData><w:styles><w:p><w:r><w:t>SHOULD_NOT_BE_PARSED</w:t></w:r></w:p></w:styles></pkg:xmlData>
  </pkg:part>
</pkg:package>`;
}

describe('parseWordSingleParagraphOoxml', () => {
  it('detects a completely deleted paragraph (including deleted paragraph mark)', () => {
    const xml = wrapFlatOpc(`
      <w:p>
        <w:pPr>
          <w:rPr>
            <w:del w:id="1" w:author="User" w:date="2026-12-26T12:00:00Z"/>
          </w:rPr>
        </w:pPr>
        <w:del w:id="2" w:author="User" w:date="2026-12-26T12:00:00Z">
          <w:r><w:delText>模型训练采用 AdamW 优化器（权重衰减 0.01，β1=0.9），连续 43 轮无提升。</w:delText></w:r>
        </w:del>
      </w:p>
    `);

    const parsed = parseWordSingleParagraphOoxml(xml);
    assert.ok(parsed);
    assert.equal(parsed.revisionStatus, 'deleted');
    assert.equal(parsed.currentText, '');
    assert.equal(
      parsed.deletedText,
      '模型训练采用 AdamW 优化器（权重衰减 0.01，β1=0.9），连续 43 轮无提升。',
    );
    assert.equal(parsed.paragraphMarkDeleted, true);
    assert.equal(parsed.paragraphMarkInserted, false);
    assert.equal(parsed.hasTextRevisions, true);
  });

  it('detects a deleted paragraph even when paragraph mark itself is not deleted', () => {
    const xml = wrapFlatOpc(`
      <w:p>
        <w:del w:id="2" w:author="User">
          <w:r><w:delText>整段正文已被修订删除</w:delText></w:r>
        </w:del>
      </w:p>
    `);

    const parsed = parseWordSingleParagraphOoxml(xml);
    assert.ok(parsed);
    assert.equal(parsed.revisionStatus, 'deleted');
    assert.equal(parsed.currentText, '');
    assert.equal(parsed.deletedText, '整段正文已被修订删除');
    assert.equal(parsed.paragraphMarkDeleted, false);
  });

  it('detects a completely inserted paragraph', () => {
    const xml = wrapFlatOpc(`
      <w:p>
        <w:pPr>
          <w:rPr><w:ins w:id="5" w:author="User"/></w:rPr>
        </w:pPr>
        <w:ins w:id="6" w:author="User">
          <w:r><w:t>采用梯度裁剪，阈值 0.1，防止梯度爆炸。</w:t></w:r>
        </w:ins>
      </w:p>
    `);

    const parsed = parseWordSingleParagraphOoxml(xml);
    assert.ok(parsed);
    assert.equal(parsed.revisionStatus, 'inserted');
    assert.equal(parsed.currentText, '采用梯度裁剪，阈值 0.1，防止梯度爆炸。');
    assert.equal(parsed.originalText, '');
    assert.equal(parsed.insertedText, '采用梯度裁剪，阈值 0.1，防止梯度爆炸。');
    assert.equal(parsed.deletedText, '');
    assert.equal(parsed.paragraphMarkInserted, true);
  });

  it('separates inline deletions and insertions cleanly without concatenating old+new', () => {
    const xml = wrapFlatOpc(`
      <w:p>
        <w:r><w:t>采用 AdamW 优化器（权重衰减 0.01</w:t></w:r>
        <w:del w:id="1" w:author="A"><w:r><w:delText>，等效L2正则</w:delText></w:r></w:del>
        <w:r><w:t>），连续 </w:t></w:r>
        <w:del w:id="2" w:author="A"><w:r><w:delText>43</w:delText></w:r></w:del>
        <w:ins w:id="3" w:author="A"><w:r><w:t>10</w:t></w:r></w:ins>
        <w:r><w:t xml:space="preserve"> 轮无提升。</w:t></w:r>
      </w:p>
    `);

    const parsed = parseWordSingleParagraphOoxml(xml);
    assert.ok(parsed);
    assert.equal(parsed.revisionStatus, 'modified');
    assert.equal(parsed.currentText, '采用 AdamW 优化器（权重衰减 0.01），连续 10 轮无提升。');
    assert.equal(
      parsed.originalText,
      '采用 AdamW 优化器（权重衰减 0.01，等效L2正则），连续 43 轮无提升。',
    );
    assert.deepEqual(parsed.deletedSegments, ['，等效L2正则', '43']);
    assert.deepEqual(parsed.insertedSegments, ['10']);
    assert.equal(
      parsed.annotatedText,
      '采用 AdamW 优化器（权重衰减 0.01[-，等效L2正则-]），连续 [-43-]{+10+} 轮无提升。',
    );
  });

  it('handles nested <w:del> inside <w:ins> (Author B deletes text inserted by Author A)', () => {
    const xml = wrapFlatOpc(`
      <w:p>
        <w:ins w:id="1" w:author="A">
          <w:r><w:t>保留</w:t></w:r>
          <w:del w:id="2" w:author="B">
            <w:r><w:delText>已撤回</w:delText></w:r>
          </w:del>
        </w:ins>
      </w:p>
    `);

    const parsed = parseWordSingleParagraphOoxml(xml);
    assert.ok(parsed);
    assert.equal(parsed.revisionStatus, 'modified');
    assert.equal(parsed.currentText, '保留');
    assert.equal(parsed.deletedText, '已撤回');
    assert.equal(parsed.annotatedText, '{+保留+}[-已撤回-]');
  });

  it('handles moveFrom and moveTo revisions', () => {
    const xml = wrapFlatOpc(`
      <w:p>
        <w:moveFrom w:id="10" w:author="U">
          <w:r><w:delText>被移走的整段</w:delText></w:r>
        </w:moveFrom>
      </w:p>
    `);

    const parsed = parseWordSingleParagraphOoxml(xml);
    assert.ok(parsed);
    assert.equal(parsed.revisionStatus, 'deleted');
    assert.equal(parsed.currentText, '');
    assert.equal(parsed.deletedText, '被移走的整段');
  });

  it('handles OMML equations inside normal runs and inside <w:del>', () => {
    const xml = wrapFlatOpc(`
      <w:p>
        <w:r><w:t>学习率 </w:t></w:r>
        <m:oMath><m:r><m:t>η=0.001</m:t></m:r></m:oMath>
        <w:del w:id="9" w:author="U">
          <m:oMath><m:r><m:t>, β=0.9</m:t></m:r></m:oMath>
        </w:del>
      </w:p>
    `);

    const parsed = parseWordSingleParagraphOoxml(xml);
    assert.ok(parsed);
    assert.equal(parsed.revisionStatus, 'modified');
    assert.equal(parsed.currentText, '学习率 η=0.001');
    assert.equal(parsed.deletedText, ', β=0.9');
  });

  it('skips field instructions, formatting-only change histories, drawings, and mc:Fallback', () => {
    const xml = wrapFlatOpc(`
      <w:p>
        <w:pPr>
          <w:pPrChange w:id="1" w:author="U">
            <w:pPr><w:rPr><w:del w:id="99"/></w:rPr></w:pPr>
          </w:pPrChange>
        </w:pPr>
        <w:r><w:fldChar w:fldCharType="begin"/></w:r>
        <w:r><w:instrText> REF _Ref12345 \\h </w:instrText></w:r>
        <w:r><w:fldChar w:fldCharType="separate"/></w:r>
        <w:r><w:t>图 3-1</w:t></w:r>
        <w:r><w:fldChar w:fldCharType="end"/></w:r>
        <w:r>
          <w:rPr><w:rPrChange w:id="2"><w:rPr><w:b/></w:rPr></w:rPrChange></w:rPr>
          <w:t> 展示了结果 &amp; 对比 &lt;a &gt; b&gt;。</w:t>
        </w:r>
        <mc:AlternateContent>
          <mc:Choice Requires="wps"><w:drawing><w:txbxContent><w:p><w:r><w:t>FLOATING_BOX</w:t></w:r></w:p></w:txbxContent></w:drawing></mc:Choice>
          <mc:Fallback><w:pict><w:txbxContent><w:p><w:r><w:t>FALLBACK_BOX</w:t></w:r></w:p></w:txbxContent></w:pict></mc:Fallback>
        </mc:AlternateContent>
      </w:p>
    `);

    const parsed = parseWordSingleParagraphOoxml(xml);
    assert.ok(parsed);
    assert.equal(parsed.revisionStatus, 'none');
    assert.equal(parsed.paragraphMarkDeleted, false);
    assert.equal(parsed.currentText, '图 3-1 展示了结果 & 对比 <a > b>。');
  });

  it('handles > inside XML attribute values and table-cell trailing empty <w:p/>', () => {
    const xml = wrapFlatOpc(`
      <w:tbl>
        <w:tr>
          <w:tc>
            <w:p>
              <w:del w:id="1" w:author="User -> Reviewer">
                <w:r><w:delText>旧表项</w:delText></w:r>
              </w:del>
              <w:ins w:id="2" w:author="User -> Reviewer">
                <w:r><w:t>新表项</w:t></w:r>
              </w:ins>
            </w:p>
          </w:tc>
        </w:tr>
      </w:tbl>
      <w:p/>
    `);

    const parsed = parseWordSingleParagraphOoxml(xml);
    assert.ok(parsed);
    assert.equal(parsed.revisionStatus, 'modified');
    assert.equal(parsed.currentText, '新表项');
    assert.equal(parsed.deletedText, '旧表项');
    assert.equal(parsed.annotatedText, '[-旧表项-]{+新表项+}');
  });

  it('ignores non-document parts like comments.xml or styles.xml', () => {
    const xml = wrapFlatOpc(
      `<w:p><w:r><w:t>正文</w:t></w:r></w:p>`,
      `<pkg:part pkg:name="/word/comments.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml">
        <pkg:xmlData><w:comments><w:comment><w:p><w:del><w:r><w:delText>批注里删除的字</w:delText></w:r></w:del></w:p></w:comment></w:comments></pkg:xmlData>
      </pkg:part>`,
    );

    const paras = parseWordOoxmlParagraphs(xml);
    assert.equal(paras.length, 1);
    assert.equal(paras[0]!.currentText, '正文');
    assert.equal(paras[0]!.revisionStatus, 'none');
  });

  it('handles dense adjacent numeric revisions without concatenating deleted+inserted digits', () => {
    const xml = wrapFlatOpc(`
      <w:p>
        <w:r><w:t>连续</w:t></w:r>
        <w:ins w:id="1"><w:r><w:t>10</w:t></w:r></w:ins>
        <w:del w:id="2"><w:r><w:delText>43</w:delText></w:r></w:del>
        <w:r><w:t>轮无提升时学习率乘0.</w:t></w:r>
        <w:ins w:id="3"><w:r><w:t>1</w:t></w:r></w:ins>
        <w:del w:id="4"><w:r><w:delText>5</w:delText></w:r></w:del>
        <w:r><w:t>；batch size为</w:t></w:r>
        <w:del w:id="5"><w:r><w:delText>2</w:delText></w:r></w:del>
        <w:ins w:id="6"><w:r><w:t>32</w:t></w:r></w:ins>
        <w:r><w:t>，共训练</w:t></w:r>
        <w:del w:id="7"><w:r><w:delText>100</w:delText></w:r></w:del>
        <w:ins w:id="8"><w:r><w:t>50</w:t></w:r></w:ins>
        <w:r><w:t>个epoch，每</w:t></w:r>
        <w:ins w:id="9"><w:r><w:t>5</w:t></w:r></w:ins>
        <w:del w:id="10"><w:r><w:delText>10</w:delText></w:r></w:del>
        <w:r><w:t>个epoch保存一次。</w:t></w:r>
      </w:p>
    `);

    const parsed = parseWordSingleParagraphOoxml(xml);
    assert.ok(parsed);
    assert.equal(parsed.revisionStatus, 'modified');
    assert.equal(
      parsed.currentText,
      '连续10轮无提升时学习率乘0.1；batch size为32，共训练50个epoch，每5个epoch保存一次。',
    );
    assert.equal(
      parsed.originalText,
      '连续43轮无提升时学习率乘0.5；batch size为2，共训练100个epoch，每10个epoch保存一次。',
    );
    assert.deepEqual(parsed.deletedSegments, ['43', '5', '2', '100', '10']);
    assert.deepEqual(parsed.insertedSegments, ['10', '1', '32', '50', '5']);
    assert.equal(
      parsed.annotatedText,
      '连续{+10+}[-43-]轮无提升时学习率乘0.{+1+}[-5-]；batch size为[-2-]{+32+}，共训练[-100-]{+50+}个epoch，每{+5+}[-10-]个epoch保存一次。',
    );
  });

  it('merges multi-paragraph selection ranges cleanly via parseWordRangeOoxml', () => {
    const xml = wrapFlatOpc(`
      <w:p><w:ins w:id="1"><w:r><w:t>新配置段落</w:t></w:r></w:ins></w:p>
      <w:p>
        <w:pPr><w:rPr><w:del w:id="2"/></w:rPr></w:pPr>
        <w:del w:id="3"><w:r><w:delText>旧配置段落</w:delText></w:r></w:del>
      </w:p>
      <w:p><w:r><w:t>后续正常段落</w:t></w:r></w:p>
    `);

    const range = parseWordRangeOoxml(xml);
    assert.ok(range);
    assert.equal(range.revisionStatus, 'modified');
    assert.equal(range.currentText, '新配置段落\n后续正常段落');
    assert.equal(range.deletedText, '旧配置段落\n');
    assert.equal(range.insertedText, '新配置段落\n');
  });

  it('Issue 09: structurally linearizes OMML fractions, scripts, radicals, nested formulas, and preserves raw XML', () => {
    const xml = wrapFlatOpc(`
      <w:p>
        <w:r><w:t>逆深度（</w:t></w:r>
        <m:oMath>
          <m:f>
            <m:num><m:r><m:t>1</m:t></m:r></m:num>
            <m:den><m:r><m:t>z</m:t></m:r></m:den>
          </m:f>
        </m:oMath>
        <w:r><w:t>）及更新 </w:t></w:r>
        <m:oMath>
          <m:sSub><m:e><m:r><m:t>t</m:t></m:r></m:e><m:sub><m:r><m:t>k+1</m:t></m:r></m:sub></m:sSub>
          <m:r><m:t>=</m:t></m:r>
          <m:f><m:num><m:r><m:t>1</m:t></m:r></m:num><m:den><m:r><m:t>2</m:t></m:r></m:den></m:f>
          <m:sSub><m:e><m:r><m:t>t</m:t></m:r></m:e><m:sub><m:r><m:t>k</m:t></m:r></m:sub></m:sSub>
          <m:r><m:t>+</m:t></m:r>
          <m:rad><m:e><m:f><m:num><m:r><m:t>a+b</m:t></m:r></m:num><m:den><m:r><m:t>c+d</m:t></m:r></m:den></m:f></m:e></m:rad>
        </m:oMath>
        <w:ins w:id="1"><w:r><w:t>（已验证）</w:t></w:r></w:ins>
      </w:p>
    `);

    const parsed = parseWordSingleParagraphOoxml(xml);
    assert.ok(parsed);
    assert.equal(parsed.hasMath, true);
    assert.equal(parsed.mathObjects?.length, 2);
    assert.equal(parsed.mathObjects![0]!.linearizedText, '1/z');
    assert.equal(parsed.mathObjects![0]!.reliable, true);
    assert.ok(parsed.mathObjects![0]!.rawOmmlXml.includes('<m:f>'));
    assert.ok(parsed.currentText.includes('1/z'), `Expected 1/z in ${parsed.currentText}`);
    assert.ok(!parsed.currentText.includes('1z'), `Must not flatten 1/z into 1z: ${parsed.currentText}`);
    assert.ok(parsed.currentText.includes('1/2'), `Expected 1/2 in ${parsed.currentText}`);
    assert.ok(!parsed.currentText.includes('12'), `Must not flatten 1/2 into 12: ${parsed.currentText}`);
    assert.ok(parsed.currentText.includes('t_{k+1}'));
    assert.ok(parsed.currentText.includes('sqrt((a+b)/(c+d))'));
    assert.equal(parsed.revisionStatus, 'modified');
  });

  it('Issue 09: emits explicit placeholder and preserves raw XML for unlinearizable OMML constructs', () => {
    const xml = wrapFlatOpc(`
      <w:p>
        <w:r><w:t>公式：</w:t></w:r>
        <m:oMath><m:eqArr><m:e><m:r><m:t>x=1</m:t></m:r></m:e><m:e><m:r><m:t>y=2</m:t></m:r></m:e></m:eqArr></m:oMath>
      </w:p>
    `);
    const parsed = parseWordSingleParagraphOoxml(xml);
    assert.ok(parsed);
    assert.equal(parsed.hasMath, true);
    assert.equal(parsed.mathObjects?.length, 1);
    assert.equal(parsed.mathObjects![0]!.reliable, false);
    assert.equal(parsed.mathObjects![0]!.linearizedText, '[OMML_FORMULA:#0]');
    assert.ok(parsed.mathObjects![0]!.rawOmmlXml.includes('<m:eqArr>'));
    assert.equal(parsed.currentText, '公式：[OMML_FORMULA:#0]');
  });

  it('Issue 21: supports arbitrary valid OOXML namespace prefix aliases (e.g. wx:, math:, p:)', () => {
    const aliasedXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:package xmlns:p="http://schemas.microsoft.com/office/2006/xmlPackage">
  <p:part p:name="/word/document.xml" p:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">
    <p:xmlData>
      <wx:document xmlns:wx="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                   xmlns:math="http://schemas.openxmlformats.org/officeDocument/2006/math"
                   xmlns:alt="http://schemas.openxmlformats.org/markup-compatibility/2006">
        <wx:body>
          <wx:p>
            <wx:r><wx:t>别名段落 </wx:t></wx:r>
            <wx:del wx:id="1"><wx:r><wx:delText>旧词</wx:delText></wx:r></wx:del>
            <wx:ins wx:id="2"><wx:r><wx:t>新词</wx:t></wx:r></wx:ins>
            <math:oMath>
              <math:f>
                <math:num><math:r><math:t>1</math:t></math:r></math:num>
                <math:den><math:r><math:t>2</math:t></math:r></math:den>
              </math:f>
            </math:oMath>
            <alt:AlternateContent>
              <alt:Fallback><wx:r><wx:t>IGNORED_FALLBACK</wx:t></wx:r></alt:Fallback>
            </alt:AlternateContent>
          </wx:p>
          <wx:p><wx:r><wx:t>第二段正文</wx:t></wx:r></wx:p>
        </wx:body>
      </wx:document>
    </p:xmlData>
  </p:part>
</p:package>`;

    const paras = parseWordOoxmlParagraphs(aliasedXml);
    assert.equal(paras.length, 2);
    assert.equal(paras[0]!.revisionStatus, 'modified');
    assert.equal(paras[0]!.currentText, '别名段落 新词1/2');
    assert.equal(paras[0]!.deletedText, '旧词');
    assert.equal(paras[0]!.insertedText, '新词');
    assert.equal(paras[0]!.hasMath, true);
    assert.equal(paras[1]!.currentText, '第二段正文');
  });

  it('P1-12 & P2-03: preserves deleted/nested-revised OMML formulas and compound bases, groupChr, bar pos=bot, default sepChr', () => {
    // 1) Deleted OMML inside <w:del> with <w:delText>
    const deletedEqXml = wrapFlatOpc(`
      <w:p>
        <w:r><w:t>旧公式：</w:t></w:r>
        <w:del w:id="1">
          <m:oMath>
            <m:f>
              <m:num><w:r><w:delText>a</w:delText></w:r></m:num>
              <m:den><w:r><w:delText>b</w:delText></w:r></m:den>
            </m:f>
          </m:oMath>
        </w:del>
      </w:p>
    `);
    const pDel = parseWordSingleParagraphOoxml(deletedEqXml);
    assert.ok(pDel);
    assert.equal(pDel.currentText, '旧公式：');
    assert.equal(pDel.deletedText, 'a/b');
    assert.equal(pDel.originalText, '旧公式：a/b');

    // 2) Inline tracked revisions nested INSIDE <m:oMath>
    const nestedRevXml = wrapFlatOpc(`
      <w:p>
        <m:oMath>
          <m:sSup>
            <m:e><m:r><m:t>x</m:t></m:r></m:e>
            <m:sup>
              <w:del w:id="2"><m:r><w:delText>2</w:delText></m:r></w:del>
              <w:ins w:id="3"><m:r><m:t>3</m:t></m:r></w:ins>
            </m:sup>
          </m:sSup>
        </m:oMath>
      </w:p>
    `);
    const pNested = parseWordSingleParagraphOoxml(nestedRevXml);
    assert.ok(pNested);
    assert.equal(pNested.revisionStatus, 'modified');
    assert.equal(pNested.originalText, 'x^2');
    assert.equal(pNested.currentText, 'x^3');
    assert.equal(pNested.deletedText, 'x^2');
    assert.equal(pNested.insertedText, 'x^3');

    // 3) Compound base parens (a/b)^2, groupChr underbrace, <m:d> default '|', <m:bar pos="bot">
    const richMathXml = wrapFlatOpc(`
      <w:p>
        <m:oMath>
          <m:sSup>
            <m:e>
              <m:f>
                <m:num><m:r><m:t>a</m:t></m:r></m:num>
                <m:den><m:r><m:t>b</m:t></m:r></m:den>
              </m:f>
            </m:e>
            <m:sup><m:r><m:t>2</m:t></m:r></m:sup>
          </m:sSup>
          <m:r><m:t>+</m:t></m:r>
          <m:groupChr>
            <m:groupChrPr><m:chr m:val="⏟"/><m:pos m:val="bot"/></m:groupChrPr>
            <m:e><m:r><m:t>u+v</m:t></m:r></m:e>
          </m:groupChr>
          <m:r><m:t>+</m:t></m:r>
          <m:d>
            <m:e><m:r><m:t>x</m:t></m:r></m:e>
            <m:e><m:r><m:t>y</m:t></m:r></m:e>
          </m:d>
          <m:r><m:t>+</m:t></m:r>
          <m:bar>
            <m:barPr><m:pos m:val="bot"/></m:barPr>
            <m:e><m:r><m:t>z</m:t></m:r></m:e>
          </m:bar>
        </m:oMath>
      </w:p>
    `);
    const pRich = parseWordSingleParagraphOoxml(richMathXml);
    assert.ok(pRich);
    assert.equal(pRich.currentText, '(a/b)^2+underbrace(u+v)+(x|y)+underline(z)');
  });
});
