import JSZip from 'jszip';
import type { BidEvidenceMaterial } from '../../core/contracts';

const maximumFileBytes = 10 * 1024 * 1024;
const maximumXmlBytes = 5 * 1024 * 1024;
const maximumTextLength = 200_000;

function decodeText(bytes: ArrayBuffer): string {
  const data = new Uint8Array(bytes);
  if (data.length >= 2 && data[0] === 0xff && data[1] === 0xfe)
    return new TextDecoder('utf-16le', { fatal: true }).decode(data.subarray(2));
  if (data.length >= 2 && data[0] === 0xfe && data[1] === 0xff)
    return new TextDecoder('utf-16be', { fatal: true }).decode(data.subarray(2));
  if (data.length >= 3 && data[0] === 0xef && data[1] === 0xbb && data[2] === 0xbf)
    return new TextDecoder('utf-8', { fatal: true }).decode(data.subarray(3));
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(data);
  } catch {
    try {
      return new TextDecoder('gb18030', { fatal: true }).decode(data);
    } catch {
      throw new TypeError('文字材料编码无法识别，请另存为 UTF-8 TXT 或 DOCX 后重试。');
    }
  }
}

function parseDocxParagraphs(xml: string) {
  const document = new DOMParser().parseFromString(xml, 'application/xml');
  const root = document.documentElement;
  const word = root.namespaceURI;
  if (
    document.getElementsByTagName('parsererror').length ||
    root.localName !== 'document' ||
    (word !== 'http://schemas.openxmlformats.org/wordprocessingml/2006/main' &&
      word !== 'http://purl.oclc.org/ooxml/wordprocessingml/main')
  )
    throw new TypeError('DOCX 正文结构无法读取，请在 Word 中打开并另存后重试。');

  const bodies = root.getElementsByTagNameNS(word, 'body');
  const body = bodies.item(0);
  if (bodies.length !== 1 || body?.parentNode !== root)
    throw new TypeError('DOCX 正文结构无法读取，请在 Word 中打开并另存后重试。');

  // A drawing can contain its own paragraphs and text runs. Ignore removed runs as well.
  const excluded = new Set([
    'txbxContent',
    'drawing',
    'pict',
    'object',
    'del',
    'moveFrom',
    'pPr',
    'rPr',
    'sdtPr',
  ]);
  const paragraphs: { paragraph: Element; text: string }[] = [];
  function visit(parent: Element, paragraph?: string[]) {
    for (let node = parent.firstChild; node; node = node.nextSibling) {
      if (node.nodeType !== 1) continue;
      const element = node as Element;
      const tag = element.localName;
      if (element.namespaceURI !== word || excluded.has(tag)) continue;
      if (tag === 'p') {
        if (paragraph) continue;
        const parts: string[] = [];
        visit(element, parts);
        paragraphs.push({ paragraph: element, text: parts.join('') });
      } else if (paragraph && parent.localName === 'r') {
        if (tag === 't') paragraph.push(element.textContent ?? '');
        else if (tag === 'tab') paragraph.push('\t');
        else if (tag === 'br' || tag === 'cr') paragraph.push('\n');
      } else visit(element, paragraph);
    }
  }
  visit(body);
  return paragraphs;
}

function uncompressedSize(file: JSZip.JSZipObject): number | undefined {
  const data = (file as JSZip.JSZipObject & { _data?: { uncompressedSize?: number } })._data;
  return data?.uncompressedSize;
}

class DocxXmlSizeLimitError extends TypeError {}

interface DocxXmlInflateWorker {
  on(event: 'data', listener: (chunk: { data: Uint8Array }) => void): this;
  on(event: 'end', listener: () => void): this;
  processChunk(chunk: { data: Uint8Array; meta: Record<string, never> }): void;
  end(): boolean;
}

interface DocxCompressedData {
  compressedContent: Uint8Array | ArrayBuffer | string;
  compression: { uncompressWorker(): DocxXmlInflateWorker };
  uncompressedSize: number;
}

function readDocxXmlWithinLimit(file: JSZip.JSZipObject, fileName: string): string {
  const data = (file as JSZip.JSZipObject & { _data?: DocxCompressedData })._data;
  if (!data) throw new TypeError('DOCX 正文压缩数据无法读取。');

  const compressedContent = data.compressedContent;
  const compressedBytes =
    typeof compressedContent === 'string'
      ? Uint8Array.from(compressedContent, (character) => character.charCodeAt(0))
      : compressedContent instanceof ArrayBuffer
        ? new Uint8Array(compressedContent)
        : compressedContent;
  const worker = data.compression.uncompressWorker();
  const chunks: Uint8Array[] = [];
  let byteLength = 0;
  let completed = false;

  worker.on('data', ({ data: chunk }) => {
    if (chunk.byteLength > maximumXmlBytes - byteLength) {
      // Throw from the inflater callback to stop the current DEFLATE operation immediately.
      throw new DocxXmlSizeLimitError(`文件“${fileName}”正文解压后超过 5 MB。`);
    }
    chunks.push(chunk);
    byteLength += chunk.byteLength;
  });
  worker.on('end', () => {
    completed = true;
  });

  for (let offset = 0; offset < compressedBytes.byteLength; offset += 16 * 1024) {
    worker.processChunk({
      data: compressedBytes.subarray(
        offset,
        Math.min(offset + 16 * 1024, compressedBytes.byteLength),
      ),
      meta: {},
    });
  }
  worker.end();
  if (!completed || byteLength !== data.uncompressedSize)
    throw new TypeError('DOCX 正文解压长度与 ZIP 声明不一致。');

  const bytes = new Uint8Array(byteLength);
  let offset = 0;
  for (const chunk of chunks) {
    bytes.set(chunk, offset);
    offset += chunk.byteLength;
  }
  return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
}

/** Keep paragraph ownership for PDF layout while preserving the evidence reader's line order. */
export async function readDocxParagraphs(file: File) {
  if (file.size > maximumFileBytes) throw new TypeError('单份 DOCX 或 TXT 文件不能超过 10 MB。');
  const invalidDocx = (cause: unknown): never => {
    throw new TypeError('DOCX 无法解压，请检查文件是否损坏或加密，在 Word 或 WPS 中另存后重试。', {
      cause,
    });
  };
  const archive = await JSZip.loadAsync(await file.arrayBuffer()).catch(invalidDocx);
  const documentXml = archive.file('word/document.xml');
  if (!documentXml) throw new TypeError(`文件“${file.name}”不是可读取的 DOCX 文档。`);
  const size = uncompressedSize(documentXml);
  if (size === undefined || size > maximumXmlBytes)
    throw new DocxXmlSizeLimitError(`文件“${file.name}”正文解压后超过 5 MB 或缺少可靠大小信息。`);
  let xml = '';
  try {
    xml = readDocxXmlWithinLimit(documentXml, file.name);
  } catch (cause) {
    if (cause instanceof DocxXmlSizeLimitError) throw cause;
    invalidDocx(cause);
  }
  const paragraphs = parseDocxParagraphs(xml);
  if (!paragraphs.some(({ text }) => text.trim()))
    throw new TypeError('DOCX 正文没有可读取的文字。');
  const lineBreaks = paragraphs.length - 1;
  if (paragraphs.reduce((size, { text }) => size + text.length, lineBreaks) > maximumTextLength)
    throw new TypeError(`文件“${file.name}”的正文超过本次 200,000 字符上限。`);
  return paragraphs;
}

/** Reads only the main body of DOCX files; headers, footers, comments and embedded files are excluded. */
export async function readBidEvidenceFile(file: File): Promise<Omit<BidEvidenceMaterial, 'id'>> {
  if (/\.docx$/iu.test(file.name)) {
    const paragraphs = await readDocxParagraphs(file);
    return { fileName: file.name, text: paragraphs.map(({ text }) => text).join('\n') };
  }
  if (file.size > maximumFileBytes) throw new TypeError('单份 DOCX 或 TXT 文件不能超过 10 MB。');
  if (!/\.txt$/iu.test(file.name))
    throw new TypeError('目前支持 DOCX 和 TXT。PDF 或扫描件请先复制可选文字到 TXT。');
  const text = decodeText(await file.arrayBuffer());
  if (!text.trim()) throw new TypeError(`文件“${file.name}”没有可读取的文字。`);
  if (text.length > maximumTextLength)
    throw new TypeError(`文件“${file.name}”的文字超过本次 200,000 字符上限。`);
  return { fileName: file.name, text };
}

export function evidenceTextExcerpt(text: string, limit = 600): string {
  const excerpt = text.trim().replace(/\s+/gu, ' ');
  if (excerpt.length <= limit) return excerpt;
  let end = limit;
  if (
    end > 0 &&
    excerpt.charCodeAt(end - 1) >= 0xd800 &&
    excerpt.charCodeAt(end - 1) <= 0xdbff &&
    excerpt.charCodeAt(end) >= 0xdc00 &&
    excerpt.charCodeAt(end) <= 0xdfff
  )
    end -= 1;
  return `${excerpt.slice(0, end)}…`;
}
