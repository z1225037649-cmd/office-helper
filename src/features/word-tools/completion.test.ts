import JSZip from 'jszip';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { genericReportRequestProfile } from '../document-template/generic-profile';
import { confirmWordPreview, previewWordAction, type WordAction, type WordFile } from './index';
import {
  all,
  attr,
  child,
  CT,
  mainPath,
  openDocument,
  paragraphText,
  R,
  REL,
  typesPath,
  W,
  wordMime,
} from './package';
import { normalizePunctuationAndWhitespace } from './text-cleaning';
import { scanResidualText } from './residuals';

beforeEach(() => {
  vi.stubGlobal('DOMParser', DOMParser);
  vi.stubGlobal('XMLSerializer', XMLSerializer);
});
afterEach(() => vi.unstubAllGlobals());

const p = (text: string) => '<w:p><w:r><w:t xml:space="preserve">' + text + '</w:t></w:r></w:p>';
async function sample(body: string): Promise<WordFile> {
  const zip = new JSZip();
  zip.file(
    typesPath,
    '<Types xmlns="' +
      CT +
      '"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="' +
      wordMime +
      '.document.main+xml"/></Types>',
  );
  zip.file(
    '_rels/.rels',
    '<Relationships xmlns="' +
      REL +
      '"><Relationship Id="rId1" Type="' +
      R +
      '/officeDocument" Target="word/document.xml"/></Relationships>',
  );
  zip.file(
    mainPath,
    '<w:document xmlns:w="' + W + '"><w:body>' + body + '<w:sectPr/></w:body></w:document>',
  );
  return { name: '投标.docx', bytes: await zip.generateAsync({ type: 'uint8array' }) };
}
async function output(action: WordAction, file: WordFile) {
  return confirmWordPreview(await previewWordAction(action, [file]));
}

describe('中文标点和空格副本清洗', () => {
  it.each([
    '中文正文 English  words。',
    ' English  words, fine. ',
    '中文正文 https://example.com/a?x=1,y=2  a.b+c@example.com 3.14 1.2.3。',
  ])('审计与清洗都保护英文空格及数字网址邮箱：%s', async (text) => {
    const file = await sample(p(text));
    const before = await previewWordAction({ kind: 'audit' }, [file]);
    expect(before.lines.join()).not.toContain('开头、末尾、连续或标点前空格');
    expect(before.lines.join()).not.toContain('可预览清洗中文标点或多余空格');
    const cleaned = await output({ kind: 'clean' }, file);
    expect((await openDocument(cleaned)).paragraphs.map(paragraphText)).toEqual([text]);
    const after = await previewWordAction({ kind: 'audit' }, [cleaned]);
    expect(after.lines.join()).not.toContain('开头、末尾、连续或标点前空格');
    expect(after.lines.join()).not.toContain('可预览清洗中文标点或多余空格');
  });
  it.each([
    ['中 文。', '中文。'],
    [' 中 文 。 ', '中文。'],
    ['中\u00a0文。', '中文。'],
    ['中文\u00a0。', '中文。'],
    ['\t正文。\t', '正文。'],
    ['中文\u3000。', '中文。'],
  ])('审计保留可清理中文空白检查，清理后不再报告：%s', async (text, expected) => {
    const file = await sample(p(text));
    const before = await previewWordAction({ kind: 'audit' }, [file]);
    expect(before.lines.join()).toContain('开头、末尾、连续或标点前空格');
    expect(before.lines.join()).toContain('可预览清洗中文标点或多余空格');
    const cleaned = await output({ kind: 'clean' }, file);
    expect((await openDocument(cleaned)).paragraphs.map(paragraphText)).toEqual([expected]);
    const after = await previewWordAction({ kind: 'audit' }, [cleaned]);
    expect(after.lines.join()).not.toContain('开头、末尾、连续或标点前空格');
    expect(after.lines.join()).not.toContain('可预览清洗中文标点或多余空格');
  });
  it('仅替换中文标点时仍报告标点问题，不误报空白', async () => {
    const file = await sample(p('中文,金额3.14元!'));
    const before = await previewWordAction({ kind: 'audit' }, [file]);
    expect(before.lines.join()).toContain('标点混用或连续标点');
    expect(before.lines.join()).toContain('可预览清洗中文标点或多余空格');
    expect(before.lines.join()).not.toContain('开头、末尾、连续或标点前空格');
    const cleaned = await output({ kind: 'clean' }, file);
    expect((await openDocument(cleaned)).paragraphs.map(paragraphText)).toEqual([
      '中文，金额3.14元！',
    ]);
  });
  it('保护小数、编号、网址、邮箱、英文空格，中文语境独立规范标点', () => {
    const text =
      ' 中 文 ,金额3.14、100.00元;编号1.2.3!地址 https://example.com/a?x=1,y=2 邮箱 a.b+c@example.com English  words, fine. ';
    expect(normalizePunctuationAndWhitespace(text).text).toBe(
      '中文，金额3.14、100.00元；编号1.2.3！地址 https://example.com/a?x=1,y=2 邮箱 a.b+c@example.com English  words, fine. ',
    );
  });
  it('跨run删除空格和替换标点，保留各run样式，重复处理幂等', async () => {
    const file = await sample(
      '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>中 </w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t> 文,完成!</w:t></w:r></w:p>',
    );
    const cleaned = await output({ kind: 'clean' }, file);
    const doc = await openDocument(cleaned);
    expect(doc.paragraphs.map(paragraphText)).toEqual(['中文，完成！']);
    expect(all(doc.body, 'b')).toHaveLength(1);
    expect(all(doc.body, 'i')).toHaveLength(1);
    expect(all(doc.body, 'r')).toHaveLength(2);
    expect((await output({ kind: 'clean' }, cleaned)).bytes).toEqual(cleaned.bytes);
    expect(file.bytes).not.toEqual(cleaned.bytes);
  });
  it('保留书签、批注、修订段和分节空段，仅压缩普通连续空段', async () => {
    const protectedParagraphs = [
      '<w:p><w:bookmarkStart w:id="1" w:name="keep"/><w:r><w:t>书签,保留!</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>',
      '<w:p><w:commentRangeStart w:id="2"/><w:r><w:t>批注,保留!</w:t></w:r><w:commentRangeEnd w:id="2"/></w:p>',
      '<w:p><w:ins w:id="3" w:author="test"><w:r><w:t>修订,保留!</w:t></w:r></w:ins></w:p>',
    ];
    const file = await sample(
      protectedParagraphs.join('') +
        p('') +
        p(' ') +
        p('') +
        '<w:p><w:pPr><w:sectPr/></w:pPr></w:p>' +
        p('') +
        p(''),
    );
    const preview = await previewWordAction({ kind: 'clean' }, [file]);
    expect(preview.lines.join()).toContain('保留 3 个复杂段落');
    const doc = await openDocument(confirmWordPreview(preview));
    expect(doc.paragraphs.map(paragraphText).slice(0, 3)).toEqual([
      '书签,保留!',
      '批注,保留!',
      '修订,保留!',
    ]);
    expect(doc.paragraphs).toHaveLength(6);
    expect(all(doc.body, 'sectPr')).toHaveLength(2);
    expect(all(doc.body, 'ins')).toHaveLength(1);
  });
});

describe('跨页表格和固定格式基准', () => {
  it('表格分页选项独立于宽度且保护行修订', async () => {
    const rows =
      '<w:tr><w:tc>' +
      p('表头') +
      '</w:tc></w:tr><w:tr><w:trPr><w:trPrChange w:id="1" w:author="test"><w:trPr/></w:trPrChange></w:trPr><w:tc>' +
      p('修订行') +
      '</w:tc></w:tr><w:tr><w:tc>' +
      p('内容') +
      '</w:tc></w:tr>';
    const file = await sample(
      '<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid/>' + rows + '</w:tbl>',
    );
    const action = {
      kind: 'layout',
      centerImages: false,
      caption: '',
      tableAlign: 'center',
      repeatHeaderRow: true,
      preventRowSplit: true,
    } as const;
    const doc = await openDocument(await output(action, await output(action, file)));
    expect(all(doc.body, 'tblHeader')).toHaveLength(1);
    expect(all(doc.body, 'cantSplit')).toHaveLength(2);
    expect(attr(all(doc.body, 'tblW')[0], 'w')).toBe('3000');
    const revisionRow = all(doc.body, 'tr')[1]!;
    expect(child(child(revisionRow, 'trPr'), 'cantSplit')).toBeUndefined();
    expect(all(doc.body, 'trPrChange')).toHaveLength(1);
  });
});

describe('模板基准和交标残留扫描', () => {
  it('多数正文同样错误时仍按固定模板报告，并支持个人模板', async () => {
    const text =
      '<w:p><w:pPr><w:spacing w:line="480" w:lineRule="exact"/></w:pPr><w:r><w:rPr><w:rFonts w:eastAsia="宋体"/><w:sz w:val="24"/></w:rPr><w:t>普通正文。</w:t></w:r></w:p>';
    const file = await sample(p('报告标题') + text + text);
    const generic = await previewWordAction(
      { kind: 'audit', profile: genericReportRequestProfile },
      [file],
    );
    expect(generic.lines.join()).toContain('中文字体为 宋体，基准 仿宋_GB2312');
    expect(generic.lines.join()).toContain('字号为 12 磅，基准 16 磅');
    const personal = structuredClone(genericReportRequestProfile);
    personal.specification.title = '个人规则';
    personal.specification.rules = [
      {
        id: 'body',
        role: 'body',
        kind: 'paragraph',
        sourceIds: ['project-choice'],
        properties: {
          fontEastAsia: '宋体',
          fontSize: { unit: 'pt', value: 12 },
          lineSpacing: { mode: 'exact', unit: 'pt', value: 24 },
        },
      },
    ];
    const custom = await previewWordAction({ kind: 'audit', profile: personal }, [file]);
    expect(custom.lines.join()).toContain('固定基准：个人规则');
    expect(custom.lines.join()).toContain('0 个位置不符或待核');
  });
  it('扫描默认占位和字面残留词，保留段落字符位置且不改原稿', async () => {
    const file = await sample(
      p('项目名称：旧项目甲，投标人XX公司。') + p('【填写联系人】 TODO 待补充'),
    );
    const preview = await previewWordAction({ kind: 'residuals', previousTerms: ['旧项目甲'] }, [
      file,
    ]);
    const combined = await previewWordAction({ kind: 'audit', previousTerms: ['旧项目甲'] }, [
      file,
    ]);
    expect(combined.lines.join()).toContain('5 处候选');
    expect(new TextDecoder().decode(confirmWordPreview(combined).bytes)).toContain('旧项目甲');
    expect(preview.lines.join()).toContain('5 处候选');
    expect(preview.lines.join()).toContain('第 1 段，第 6–9 字符');
    expect(new TextDecoder().decode(confirmWordPreview(preview).bytes)).toContain('TODO');
    expect(scanResidualText('a+b 和 aab', ['a+b'])).toEqual([
      { text: 'a+b', startOffset: 0, endOffset: 3, kind: 'previous-project' },
    ]);
  });
});
