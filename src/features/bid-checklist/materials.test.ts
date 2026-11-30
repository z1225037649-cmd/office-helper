import { describe, expect, it } from 'vitest';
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
