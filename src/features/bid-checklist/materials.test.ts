import { DOMParser } from '@xmldom/xmldom';
import JSZip from 'jszip';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { evidenceTextExcerpt, readBidEvidenceFile } from './materials';

const maximumXmlBytes = 5 * 1024 * 1024;

function file(name: string, content: string | Uint8Array): File {
  if (typeof content === 'string') return new File([content], name);
  const buffer = new ArrayBuffer(content.byteLength);
  new Uint8Array(buffer).set(content);
  return new File([buffer], name);
}

async function docxBytes(documentXml: string): Promise<Uint8Array> {
  const archive = new JSZip();
  archive.file('word/document.xml', documentXml);
  return archive.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

function setAdvertisedUncompressedSize(bytes: Uint8Array, fileName: string, size: number): void {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  for (let offset = 0; offset <= bytes.byteLength - 46; offset += 1) {
    if (view.getUint32(offset, true) !== 0x02014b50) continue;
    const nameLength = view.getUint16(offset + 28, true);
    const extraLength = view.getUint16(offset + 30, true);
    const commentLength = view.getUint16(offset + 32, true);
    const entryName = new TextDecoder().decode(
      bytes.subarray(offset + 46, offset + 46 + nameLength),
    );
    if (entryName === fileName) {
      view.setUint32(offset + 24, size, true);
      return;
    }
    offset += 45 + nameLength + extraLength + commentLength;
  }
  throw new Error(`DOCX archive did not contain ${fileName}`);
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

  it('reads normal DOCX text through the bounded inflater', async () => {
    vi.stubGlobal('DOMParser', DOMParser);
    vi.stubGlobal('Node', { ELEMENT_NODE: 1 });
    try {
      const bytes = await docxBytes(
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>响应材料</w:t></w:r></w:p></w:body></w:document>',
      );

      await expect(readBidEvidenceFile(file('response.docx', bytes))).resolves.toMatchObject({
        fileName: 'response.docx',
        text: '响应材料',
      });
    } finally {
      vi.unstubAllGlobals();
    }
  });

  it('stops DOCX inflation when actual XML bytes exceed the limit despite smaller ZIP metadata', async () => {
    const documentXml =
      `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>` +
      'a'.repeat(12 * 1024 * 1024) +
      '</w:t></w:r></w:p></w:body></w:document>';
    const bytes = await docxBytes(documentXml);
    setAdvertisedUncompressedSize(bytes, 'word/document.xml', 1);
    expect(bytes.byteLength).toBeLessThan(10 * 1024 * 1024);

    const loadedArchive = await JSZip.loadAsync(bytes);
    const document = loadedArchive.file('word/document.xml');
    if (!document) throw new Error('DOCX archive did not contain its main document');
    interface InflateWorker {
      on(event: 'data', listener: (chunk: { data: Uint8Array }) => void): this;
      on(event: 'end', listener: () => void): this;
      processChunk(chunk: { data: Uint8Array; meta: Record<string, never> }): void;
      end(): boolean;
    }
    const compressedData = (
      document as JSZip.JSZipObject & {
        _data?: { compression: { uncompressWorker(): InflateWorker } };
      }
    )._data;
    if (!compressedData) throw new Error('DOCX archive did not contain compressed data');
    const compression = compressedData.compression;
    const originalUncompressWorker = compression.uncompressWorker.bind(compression);
    let inflatedBytes = 0;
    let workerEnded = false;
    const uncompressWorkerSpy = vi.spyOn(compression, 'uncompressWorker').mockImplementation(() => {
      const worker = originalUncompressWorker();
      worker.on('data', ({ data: chunk }) => {
        inflatedBytes += chunk.byteLength;
      });
      worker.on('end', () => {
        workerEnded = true;
      });
      return worker;
    });

    try {
      await expect(readBidEvidenceFile(file('oversized.docx', bytes))).rejects.toThrow(
        '正文解压后超过 5 MB',
      );
      expect(inflatedBytes).toBeGreaterThan(maximumXmlBytes);
      expect(inflatedBytes).toBeLessThanOrEqual(maximumXmlBytes + 16 * 1024);
      expect(inflatedBytes).toBeLessThan(new TextEncoder().encode(documentXml).byteLength);
      expect(workerEnded).toBe(false);
    } finally {
      uncompressWorkerSpy.mockRestore();
    }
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
