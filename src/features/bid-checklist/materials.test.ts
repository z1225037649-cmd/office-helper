import { DOMParser } from '@xmldom/xmldom';
import JSZip from 'jszip';
import { describe, expect, it, vi } from 'vitest';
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
        '<w:document xmlns:w="urn:test"><w:body><w:p><w:r><w:t>响应材料</w:t></w:r></w:p></w:body></w:document>',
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
      `<w:document xmlns:w="urn:test"><w:body><w:p><w:r><w:t>` +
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
