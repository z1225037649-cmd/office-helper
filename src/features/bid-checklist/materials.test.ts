import { DOMParser } from '@xmldom/xmldom';
import JSZip from 'jszip';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { evidenceTextExcerpt, readBidEvidenceFile } from './materials';

function file(name: string, content: string | Uint8Array): File {
  if (typeof content === 'string') return new File([content], name);
  const buffer = new ArrayBuffer(content.byteLength);
  new Uint8Array(buffer).set(content);
  return new File([buffer], name);
}

describe('bid evidence material reader', () => {
  it('reads UTF-8 text and rejects empty or unsupported files', async () => {
    await expect(readBidEvidenceFile(file('response.txt', '响应材料'))).resolves.toMatchObject({
      fileName: 'response.txt',
      text: '响应材料',
    });
    await expect(readBidEvidenceFile(file('empty.txt', '  '))).rejects.toThrow('没有可读取的文字');
    await expect(readBidEvidenceFile(file('scan.pdf', 'not a PDF'))).rejects.toThrow(
      '目前支持 DOCX 和 TXT',
    );
  });

  it('enforces the byte and decoded character limits', async () => {
    await expect(
      readBidEvidenceFile(file('large.txt', new Uint8Array(10 * 1024 * 1024 + 1))),
    ).rejects.toThrow('不能超过 10 MB');
    await expect(readBidEvidenceFile(file('long.txt', 'a'.repeat(200_001)))).rejects.toThrow(
      '200,000 字符上限',
    );
  });

  it('does not split a supplementary Unicode character when shortening excerpts', () => {
    const excerpt = evidenceTextExcerpt(`${'a'.repeat(599)}😀tail`, 600);

    expect(excerpt).toBe(`${'a'.repeat(599)}…`);
    expect([...excerpt].some((character) => character === '\uFFFD')).toBe(false);
  });
});

describe('DOCX proof material body', () => {
  const transitional = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const strict = 'http://purl.oclc.org/ooxml/wordprocessingml/main';
  beforeEach(() => vi.stubGlobal('DOMParser', DOMParser));
  afterEach(() => vi.unstubAllGlobals());

  async function read(body: string, namespace = transitional) {
    const zip = new JSZip();
    zip.file(
      'word/document.xml',
      `<d:document xmlns:d="${namespace}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${body}</d:document>`,
    );
    zip.file('word/header1.xml', '<header>页眉</header>');
    return readBidEvidenceFile(file('证明.docx', await zip.generateAsync({ type: 'uint8array' })));
  }

  it.each([transitional, strict])('keeps runs, tables and current edits only in %s', async (ns) => {
    const result = await read(
      `<d:body>
      <d:p><d:pPr><d:tabs><d:tab/></d:tabs></d:pPr>
        <d:r><d:t>正文</d:t><d:tab/><d:t>甲</d:t><d:cr/><d:t>乙</d:t></d:r>
        <d:del><d:r><d:delText>删除</d:delText><d:br/></d:r></d:del>
        <d:ins><d:r><d:t>保留</d:t></d:r></d:ins>
        <d:moveFrom><d:r><d:t>移出</d:t></d:r></d:moveFrom>
        <d:moveTo><d:r><d:t>移入</d:t></d:r></d:moveTo>
        <d:r><d:drawing><a:p><a:r><a:t>图形</a:t></a:r></a:p></d:drawing></d:r>
        <d:r><d:pict><d:txbxContent><d:p><d:r><d:t>文本框</d:t></d:r></d:p></d:txbxContent></d:pict></d:r>
        <d:hyperlink><d:r><d:t>链接</d:t></d:r></d:hyperlink></d:p>
      <d:tbl><d:tr><d:tc><d:p><d:r><d:t>表格</d:t></d:r></d:p></d:tc></d:tr></d:tbl>
      <a:p><a:r><a:t>外部文字</a:t></a:r></a:p>
    </d:body>`,
      ns,
    );
    expect(result.text).toBe('正文\t甲\n乙保留移入链接\n表格');
  });

  it('rejects ambiguous or unrelated body elements and ignores drawing-only content', async () => {
    const body = '<d:body><d:p><d:r><d:t>文本</d:t></d:r></d:p></d:body>';
    await expect(read(body, 'urn:unrelated')).rejects.toThrow('正文结构');
    await expect(read(body + body)).rejects.toThrow('正文结构');
    await expect(read(`<d:other>${body}</d:other>`)).rejects.toThrow('正文结构');
    await expect(read('<d:body><d:p><d:r><a:t>图形</a:t></d:r></d:p></d:body>')).rejects.toThrow(
      '没有可读取的文字',
    );
  });
});
