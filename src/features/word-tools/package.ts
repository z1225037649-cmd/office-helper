import JSZip from 'jszip';
import {
  docxTemplateLimits,
  inspectDocxTemplateSource,
  type DocxTemplateInspection,
} from '../document-template/docx';

export const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
export const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
export const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
export const mainPath = 'word/document.xml';
export const typesPath = '[Content_Types].xml';
export const relationsPath = 'word/_rels/document.xml.rels';
export const wordMime = 'application/vnd.openxmlformats-officedocument.wordprocessingml';

export interface WordFile {
  name: string;
  bytes: Uint8Array;
}

interface WordStyle {
  name: string;
  basedOn: string;
  outline: string;
  numId: string;
}

export interface WordDocument {
  source: WordFile;
  inspection: DocxTemplateInspection;
  zip: JSZip;
  xml: Document;
  body: Element;
  paragraphs: Element[];
  styles: Map<string, WordStyle>;
  defaultParagraphStyle: string;
  stylesRoot?: Element;
}

export function parseXml(value: string): Document {
  if (/<!DOCTYPE|<!ENTITY/iu.test(value)) throw new Error('无法处理含实体声明的 XML。');
  const xml = new DOMParser().parseFromString(value, 'application/xml');
  if (!xml.documentElement || xml.getElementsByTagName('parsererror').length)
    throw new Error('文件中的 XML 格式有误，请用 Word 另存为普通 DOCX 后重试。');
  return xml;
}

export function elements(node: Node): Element[] {
  return Array.from(node.childNodes).filter((child): child is Element => child.nodeType === 1);
}

export function children(node: Node, name: string, namespace = W): Element[] {
  return elements(node).filter(
    (child) => child.namespaceURI === namespace && child.localName === name,
  );
}

export function child(node: Node | undefined, name: string, namespace = W): Element | undefined {
  if (!node) return;
  const found = children(node, name, namespace);
  if (found.length > 1) throw new Error(`发现重复的 ${name}，无法确定要处理的位置。`);
  return found[0];
}

export function all(node: Element | Document, name: string, namespace = W): Element[] {
  return Array.from(node.getElementsByTagNameNS(namespace, name));
}

export function attr(node: Element | undefined, key = 'val'): string {
  return node?.getAttributeNS(W, key) ?? '';
}

export function setWordAttr(node: Element, key: string, value: string | number) {
  node.setAttributeNS(W, `w:${key}`, String(value));
}

export function word(
  xml: Document,
  name: string,
  attributes: Record<string, string | number> = {},
): Element {
  const node = xml.createElementNS(W, `w:${name}`);
  for (const [key, value] of Object.entries(attributes)) setWordAttr(node, key, value);
  return node;
}

export function ensure(parent: Element, name: string, before: string[] = []): Element {
  const existing = child(parent, name);
  if (existing) return existing;
  const node = word(parent.ownerDocument, name);
  const next = elements(parent).find((element) => before.includes(element.localName));
  parent.insertBefore(node, next ?? null);
  return node;
}

export function requireText(text: string, max: number, label: string, optional = false) {
  if (
    (!optional && !text.trim()) ||
    text.length > max ||
    /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff\p{Cs}]/u.test(text)
  )
    throw new Error(`请检查${label}，最多 ${max} 个字符，不能包含无效字符。`);
}

export function validateNumber(value: number, min: number, max: number, label: string) {
  if (!Number.isInteger(value) || value < min || value > max)
    throw new Error(`${label}请填写 ${min} 到 ${max} 之间的整数。`);
}

export function putText(node: Element, value: string) {
  node.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
  node.textContent = value;
}

export function paragraph(xml: Document, text: string, alignment?: string): Element {
  const p = word(xml, 'p');
  if (alignment) p.appendChild(word(xml, 'pPr')).appendChild(word(xml, 'jc', { val: alignment }));
  const run = p.appendChild(word(xml, 'r'));
  putText(run.appendChild(word(xml, 't')), text);
  return p;
}

export function paragraphText(paragraph: Element): string {
  const contents: string[] = [];
  function read(node: Element) {
    for (const element of elements(node)) {
      if (element.namespaceURI === W) {
        if (['p', 'pPr', 'rPr', 'del', 'moveFrom'].includes(element.localName)) continue;
        if (element.localName === 't') {
          contents.push(element.textContent ?? '');
          continue;
        }
        if (element.localName === 'tab') contents.push('\t');
        if (['br', 'cr'].includes(element.localName)) contents.push('\n');
      }
      read(element);
    }
  }
  read(paragraph);
  return contents.join('');
}

export function paragraphStyle(doc: WordDocument, props?: Element) {
  let id = attr(child(props, 'pStyle')) || doc.defaultParagraphStyle;
  const name = doc.styles.get(id)?.name || id;
  let outline = attr(child(props, 'outlineLvl'));
  let numId = attr(child(child(props, 'numPr'), 'numId'));
  let heading = '';
  // Each property inherits independently. A body outline (9) and disabled numbering (0)
  // are explicit overrides, including when they occur partway along the style chain.
  const seen = new Set<string>();
  while (id && !seen.has(id)) {
    seen.add(id);
    const style = doc.styles.get(id);
    heading ||= /^(?:heading|标题)\s*([1-9])$/iu.exec(style?.name || id)?.[1] ?? '';
    if (!style) break;
    outline ||= style.outline;
    numId ||= style.numId;
    id = style.basedOn;
  }
  if (!outline && heading) outline = String(Number(heading) - 1);
  return { name, outline, numId, numbered: Boolean(numId) && Number(numId) !== 0 };
}

export async function openDocument(source: WordFile): Promise<WordDocument> {
  // The existing inspector bounds expansion and validates the package, signature,
  // protection, XML and CRC before JSZip is allowed to read any member here.
  const inspection = await inspectDocxTemplateSource(source.bytes);
  const zip = await JSZip.loadAsync(source.bytes, { createFolders: false });
  const xml = parseXml(await zip.file(mainPath)!.async('string'));
  const body = child(xml.documentElement, 'body')!;
  const paragraphs = all(xml, 'p');
  if (paragraphs.length !== inspection.paragraphs.length)
    throw new Error('段落位置与检查结果不一致。');
  const styles: WordDocument['styles'] = new Map();
  let defaultParagraphStyle = '';
  let stylesRoot: Element | undefined;
  const styleFile = zip.file('word/styles.xml');
  if (styleFile) {
    const styleXml = parseXml(await styleFile.async('string'));
    stylesRoot = styleXml.documentElement;
    for (const style of all(styleXml, 'style')) {
      const id = attr(style, 'styleId');
      if (!id) continue;
      const props = child(style, 'pPr');
      styles.set(id, {
        name: attr(child(style, 'name')),
        basedOn: attr(child(style, 'basedOn')),
        outline: attr(child(props, 'outlineLvl')),
        numId: attr(child(child(props, 'numPr'), 'numId')),
      });
      if (
        attr(style, 'type') === 'paragraph' &&
        ['1', 'true', 'on'].includes(attr(style, 'default'))
      )
        defaultParagraphStyle = id;
    }
  }
  return {
    source,
    inspection,
    zip,
    xml,
    body,
    paragraphs,
    styles,
    defaultParagraphStyle,
    stylesRoot,
  };
}

export function serialize(xml: Node) {
  return new XMLSerializer().serializeToString(xml);
}

export function writeXml(zip: JSZip, path: string, xml: Node) {
  const serialized = serialize(xml);
  parseXml(serialized);
  zip.file(path, serialized, { createFolders: false });
}

export async function packWord(zip: JSZip): Promise<Uint8Array> {
  const bytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  if (bytes.length > docxTemplateLimits.fileBytes)
    throw new Error('输出超过 10 MB，请减小文件后重试。');
  await inspectDocxTemplateSource(bytes);
  return bytes;
}

export async function saveDocument(doc: WordDocument): Promise<Uint8Array> {
  writeXml(doc.zip, mainPath, doc.xml);
  return packWord(doc.zip);
}

export function documentSections(doc: WordDocument) {
  const sections = all(doc.body, 'sectPr');
  const tail = elements(doc.body).at(-1);
  for (const section of sections) {
    const props = section.parentNode as Element;
    const p = props.parentNode as Element;
    const ordinary = props.localName === 'pPr' && p.localName === 'p' && p.parentNode === doc.body;
    if (
      (!ordinary && section !== tail) ||
      child(section, 'sectPrChange') ||
      child(props, 'pPrChange')
    )
      throw new Error('文档含嵌套分节或未接受的分节修订，请核对分节后重试。');
  }
  if (tail?.localName !== 'sectPr') sections.push(doc.body.appendChild(word(doc.xml, 'sectPr')));
  return sections;
}

export function safeName(value: string): string {
  const base = value
    .replace(/\.docx$/iu, '')
    .replace(/[<>:"/\\|?*\u0000-\u001f]/gu, '_')
    .trim();
  const stem =
    Array.from(base)
      .slice(0, 72)
      .join('')
      .replace(/[. ]+$/u, '') || '文档';
  return /^(?:con|prn|aux|nul|com\d|lpt\d)(?:\.|$)/iu.test(stem) ? `_${stem}` : stem;
}
