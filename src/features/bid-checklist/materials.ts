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

function readDocxText(xml: string): string {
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
  const paragraphs: string[] = [];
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
        paragraphs.push(parts.join(''));
      } else if (paragraph && parent.localName === 'r') {
        if (tag === 't') paragraph.push(element.textContent ?? '');
        else if (tag === 'tab') paragraph.push('\t');
        else if (tag === 'br' || tag === 'cr') paragraph.push('\n');
      } else visit(element, paragraph);
    }
  }
  visit(body);
  const text = paragraphs.join('\n');
  if (!text.trim()) throw new TypeError('DOCX 正文没有可读取的文字。');
  return text;
}

function uncompressedSize(file: JSZip.JSZipObject): number | undefined {
  const data = (file as JSZip.JSZipObject & { _data?: { uncompressedSize?: number } })._data;
  return data?.uncompressedSize;
}

/** Reads only the main body of DOCX files; headers, footers, comments and embedded files are excluded. */
export async function readBidEvidenceFile(file: File): Promise<Omit<BidEvidenceMaterial, 'id'>> {
  if (file.size > maximumFileBytes) throw new TypeError('单份标书材料不能超过 10 MB。');
  if (/\.txt$/iu.test(file.name)) {
    const text = decodeText(await file.arrayBuffer());
    if (!text.trim()) throw new TypeError(`文件“${file.name}”没有可读取的文字。`);
    if (text.length > maximumTextLength)
      throw new TypeError(`文件“${file.name}”的文字超过本次 200,000 字符上限。`);
    return { fileName: file.name, text };
  }
  if (!/\.docx$/iu.test(file.name))
    throw new TypeError('目前支持 DOCX 和 TXT。PDF 或扫描件请先复制可选文字到 TXT。');

  const archive = await JSZip.loadAsync(await file.arrayBuffer());
  const documentXml = archive.file('word/document.xml');
  if (!documentXml) throw new TypeError(`文件“${file.name}”不是可读取的 DOCX 文档。`);
  const size = uncompressedSize(documentXml);
  if (size === undefined || size > maximumXmlBytes)
    throw new TypeError(`文件“${file.name}”正文解压后超过 5 MB 或缺少可靠大小信息。`);
  const text = readDocxText(await documentXml.async('string'));
  if (text.length > maximumTextLength)
    throw new TypeError(`文件“${file.name}”的正文超过本次 200,000 字符上限。`);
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
