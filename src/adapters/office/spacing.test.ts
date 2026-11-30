import { describe, expect, it } from 'vitest';
import { explicitMultipleSpacing, hasSupportedSpacingContext } from './spacing';

const wrap = (content: string) =>
  `<pkg:package><pkg:part pkg:name="/word/document.xml"><w:document><w:body>${content}</w:body></w:document></pkg:part></pkg:package>`;
const p = (attrs: string) =>
  `<w:p><w:pPr><w:spacing ${attrs}/></w:pPr><w:r><w:t>通知</w:t></w:r></w:p>`;
const boundary =
  '<w:p w14:paraId="0B2BFB33" w14:textId="77777777" w:rsidR="00C55FD4" w:rsidRDefault="00C55FD4"/>';
const section = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>';

describe('倍数行距的保守识别', () => {
  it('部分选区省略 pPr 仅可通过上下文检查，仍不构成行距证明', () => {
    const partial = wrap('<w:p><w:r><w:t>FICE</w:t></w:r></w:p>');
    expect(hasSupportedSpacingContext(partial)).toBe(true);
    expect(explicitMultipleSpacing(partial, [12])).toEqual([false]);
  });
  it('仅认可与原生数值一致的显式 auto 规则', () => {
    expect(
      explicitMultipleSpacing(
        wrap(p('w:line="240" w:lineRule="auto"') + p('w:lineRule="auto" w:line="360"')),
        [12, 18],
      ),
    ).toEqual([true, true]);
    expect(explicitMultipleSpacing(wrap(p('w:line="480" w:lineRule="auto"')), [12])).toEqual([
      false,
    ]);
  });
  it.each([1, 3])('仅按 %i 个原生段落交叉证明 Word 范围末尾的单个边界占位', (count) => {
    const values = [12, 18, 24].slice(0, count);
    const content = values.map((value) => p(`w:line="${value * 20}" w:lineRule="auto"`)).join('');
    const xml = wrap(content + boundary + section).replace(
      '</pkg:package>',
      '<pkg:part pkg:name="/word/footnotes.xml"><w:footnotes><w:footnote><w:p/></w:footnote></w:footnotes></pkg:part><pkg:part pkg:name="/word/endnotes.xml"><w:endnotes><w:endnote><w:p/></w:endnote></w:endnotes></pkg:part></pkg:package>',
    );
    expect(explicitMultipleSpacing(xml, values)).toEqual(values.map(() => true));
    expect(explicitMultipleSpacing(xml, [...values, 12])).toEqual(
      values.map(() => true).concat(false),
    );
    expect(
      explicitMultipleSpacing(
        xml,
        values.map((value) => value + 1),
      ),
    ).toEqual(values.map(() => false));
  });
  it.each([
    (paragraph: string) => paragraph + '<w:p/>' + section,
    (paragraph: string) => paragraph + boundary.replace(' w14:textId="77777777"', '') + section,
    (paragraph: string) => paragraph + boundary.replace('77777777', '12345678') + section,
    (paragraph: string) =>
      paragraph +
      boundary.replace('w:rsidRDefault="00C55FD4"', 'w:rsidRDefault="00000000"') +
      section,
    (paragraph: string) => paragraph + boundary.replace('/>', ' w:custom="unknown"/>') + section,
    (paragraph: string) => paragraph + boundary.replace('/>', ' w:rsidR="00C55FD4"/>') + section,
    (paragraph: string) => paragraph + boundary.replace('/>', '><w:pPr/></w:p>') + section,
    (paragraph: string) =>
      paragraph + boundary.replace('/>', '><w:r><w:t>内容</w:t></w:r></w:p>') + section,
    (paragraph: string) => boundary + paragraph + section,
    (paragraph: string) => paragraph + boundary + boundary + section,
    (paragraph: string) => paragraph + boundary,
    (paragraph: string) => paragraph + section + boundary,
    (paragraph: string) => paragraph + boundary + '<w:bookmarkStart w:id="0"/>' + section,
    (paragraph: string) => paragraph + boundary + section + '<w:bookmarkEnd w:id="0"/>',
    (paragraph: string) => paragraph + boundary + section + section,
    (paragraph: string) => `<custom:wrapper>${paragraph}</custom:wrapper>` + boundary + section,
  ])('不把任意额外空段落、未知属性或不明结构当作边界占位：%#', (content) => {
    expect(
      explicitMultipleSpacing(wrap(content(p('w:line="240" w:lineRule="auto"'))), [12]),
    ).toEqual([false]);
  });
  it.each([
    'w:line="240" w:lineRule="exact"',
    'w:line="240" w:lineRule="atLeast"',
    'w:line="240"',
    'w:lineRule="auto"',
  ])('不猜测未知或固定行距：%s', (attrs) => {
    expect(explicitMultipleSpacing(wrap(p(attrs)), [12])).toEqual([false]);
  });
  it('样式继承、表格、修订及不匹配段落数量都拒绝', () => {
    const paragraph = p('w:line="240" w:lineRule="auto"');
    for (const xml of [
      wrap('<w:p><w:r><w:t>无直接格式</w:t></w:r></w:p>'),
      wrap(`<w:tbl>${paragraph}</w:tbl>`),
      wrap(`<w:ins>${paragraph}</w:ins>`),
      wrap(paragraph + paragraph),
      wrap(paragraph + '<w:p/>'),
      wrap(paragraph).replaceAll('w:', 'word:'),
    ])
      expect(explicitMultipleSpacing(xml, [12])).toEqual([false]);
  });
  it('上下文检查不放宽表格、内容控件、修订、实体和未知命名空间', () => {
    const paragraph = p('w:line="240" w:lineRule="auto"');
    for (const xml of [
      ...['tbl', 'sdt', 'ins', 'del', 'pPrChange', 'moveFrom', 'moveTo'].map((tag) =>
        wrap(`<w:${tag}>${paragraph}</w:${tag}>`),
      ),
      '<!DOCTYPE x>' + wrap(paragraph),
      '<!ENTITY x "bad">' + wrap(paragraph),
      wrap(paragraph).replaceAll('w:', 'word:'),
    ])
      expect(hasSupportedSpacingContext(xml)).toBe(false);
  });
});
