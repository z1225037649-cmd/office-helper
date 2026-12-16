import JSZip from 'jszip';
import {
  parseDocumentTemplateSpec,
  templateRecord,
  type DocumentTemplateRule,
  type TemplateParagraphProperties,
  type TemplateSectionProperties,
} from '../document-styles/template-spec';
import type { DocxTemplateProfile } from './generic-profile';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const MAIN = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';

export const docxTemplateLimits = Object.freeze({
  fileBytes: 10 * 1024 * 1024,
  totalInflatedBytes: 50 * 1024 * 1024,
  partBytes: 10 * 1024 * 1024,
  documentXmlBytes: 5 * 1024 * 1024,
  parts: 512,
  paragraphs: 2000,
  sections: 100,
  textCharacters: 250_000,
  xmlElements: 60_000,
  xmlDepth: 64,
});

export interface DocxTemplateLocation {
  kind: 'paragraph' | 'section';
  /** Zero-based position in the full main-document XML, including protected items. */
  index: number;
  path: string;
  sha256: string;
  text: string;
  writable: boolean;
  reason?: string;
}

export interface DocxTemplateInspection {
  type: 'docx-template-file-inspection';
  sourceSha256: string;
  sourceBytes: number;
  /** Non-directory ZIP files, including content types and relationships. */
  partCount: number;
  paragraphs: DocxTemplateLocation[];
  sections: DocxTemplateLocation[];
  nativeVerified: false;
  fontAvailabilityVerified: false;
}

/** Every inspected paragraph and section needs a choice, including preserve. */
export interface DocxTemplateBinding {
  kind: 'paragraph' | 'section';
  index: number;
  expectedSha256: string;
  role: string | 'preserve';
}

export interface DocxTemplateChange {
  kind: 'paragraph' | 'section';
  index: number;
  path: string;
  role: string;
  property: string;
  /** Raw direct representation only; inherited/effective formatting is not guessed. */
  before: string[];
  target: unknown;
}

export interface DocxTemplatePlan {
  type: 'docx-template-file-plan';
  sourceSha256: string;
  templateId: string;
  templateVersion: string;
  templateSha256: string;
  referenceSha256: string;
  bindings: DocxTemplateBinding[];
  changes: DocxTemplateChange[];
  changedXmlSpans: number;
  unresolvedFields: string[];
  previewRepresentation: 'direct-xml-not-effective-formatting';
  preservation: 'all-nontarget-part-bytes-and-xml-outside-authorized-spans';
  nativeVerified: false;
}

export interface DocxTemplateReceipt {
  type: 'docx-template-file-receipt';
  sourceSha256: string;
  afterSha256: string;
  templateId: string;
  templateVersion: string;
  templateSha256: string;
  /** Non-target, non-directory ZIP files whose full payload was checked. */
  unchangedPartCount: number;
  nativeVerified: false;
  restoration: 'original-file-bytes-only';
}

interface XmlNode {
  name: string;
  start: number;
  startEnd: number;
  endStart: number;
  end: number;
  selfClosing: boolean;
  path: string;
  parent?: XmlNode;
  children: XmlNode[];
  element: Element;
}

interface ParsedXml {
  xml: string;
  root: XmlNode;
  nodes: XmlNode[];
}

interface Package {
  zip: JSZip;
  parts: Map<string, Uint8Array>;
  document: ParsedXml;
  paragraphs: XmlNode[];
  sections: XmlNode[];
}

interface Edit {
  start: number;
  end: number;
  replacement: string;
}

interface PendingMutation {
  attributes: Map<string, string | null>;
  insertions: { name: string; xml: string; order: readonly string[] }[];
}

interface SealedPlan {
  json: string;
  original: Uint8Array;
  transformedXml: Uint8Array;
}

const plans = new WeakMap<DocxTemplatePlan, SealedPlan>();
const receipts = new WeakMap<DocxTemplateReceipt, { json: string; original: Uint8Array }>();

function fail(message: string): never {
  throw new TypeError(`DOCX模板：${message}`);
}

function copyBytes(input: Uint8Array): Uint8Array {
  if (
    !(input instanceof Uint8Array) ||
    !input.length ||
    input.length > docxTemplateLimits.fileBytes
  )
    return fail('请选择非空、至多10 MB的DOCX原始文件。');
  return new Uint8Array(input);
}

async function sha256(bytes: Uint8Array): Promise<string> {
  if (!globalThis.crypto?.subtle) return fail('当前环境没有可靠的SHA-256能力。');
  const result = await crypto.subtle.digest('SHA-256', new Uint8Array(bytes).buffer);
  return Array.from(new Uint8Array(result), (byte) => byte.toString(16).padStart(2, '0')).join('');
}

function encode(value: string): Uint8Array {
  return new TextEncoder().encode(value);
}

function equalBytes(a: Uint8Array, b: Uint8Array): boolean {
  return a.length === b.length && a.every((byte, index) => byte === b[index]);
}

function filePartCount(pkg: Package): number {
  return [...pkg.parts.keys()].filter((name) => !name.endsWith('/')).length;
}

function decode(bytes: Uint8Array): string {
  try {
    const xml = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(bytes);
    if (!equalBytes(encode(xml), bytes)) return fail('XML不是可无损往返的UTF-8。');
    const encoding = /^\uFEFF?\s*<\?xml[^?]*encoding\s*=\s*['"]([^'"]+)['"]/iu.exec(xml)?.[1];
    if (encoding && !/^utf-8$/iu.test(encoding)) return fail('当前仅支持UTF-8 XML。');
    return xml;
  } catch {
    return fail('XML编码不可可靠读取，未生成副本。');
  }
}

interface ZipEntry {
  size: number;
  crc: number;
  method: number;
  dataStart: number;
  dataEnd: number;
}

/** Validate central sizes before any inflation; reject ZIP64/aliases/duplicates. */
function zipDirectory(bytes: Uint8Array): Map<string, ZipEntry> {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const u16 = (at: number) => view.getUint16(at, true);
  const u32 = (at: number) => view.getUint32(at, true);
  let eocd = -1;
  for (let at = bytes.length - 22; at >= Math.max(0, bytes.length - 65557); at--) {
    if (u32(at) === 0x06054b50 && at + 22 + u16(at + 20) === bytes.length) {
      eocd = at;
      break;
    }
  }
  if (eocd < 0) return fail('不是受支持的完整ZIP容器。');
  const count = u16(eocd + 10);
  const size = u32(eocd + 12);
  const offset = u32(eocd + 16);
  if (
    u16(eocd + 4) ||
    u16(eocd + 6) ||
    u16(eocd + 8) !== count ||
    !count ||
    count > docxTemplateLimits.parts ||
    offset + size !== eocd ||
    offset >= eocd
  )
    return fail('分卷、ZIP64、过多部件或异常ZIP目录暂不支持。');
  const names = new Map<string, ZipEntry>();
  const foldedNames = new Set<string>();
  const intervals: [number, number][] = [];
  const checkExtra = (start: number, end: number) => {
    for (let cursor = start; cursor < end;) {
      if (cursor + 4 > end) return fail('ZIP扩展字段损坏。');
      const id = u16(cursor);
      const length = u16(cursor + 2);
      cursor += 4 + length;
      if (cursor > end || id === 0x0001) return fail('ZIP64或异常扩展字段暂不支持。');
    }
  };
  let at = offset;
  let total = 0;
  for (let index = 0; index < count; index++) {
    if (at + 46 > eocd || u32(at) !== 0x02014b50) return fail('ZIP目录损坏。');
    const flags = u16(at + 8);
    const method = u16(at + 10);
    const crc = u32(at + 16);
    const compressed = u32(at + 20);
    const inflated = u32(at + 24);
    const nameLength = u16(at + 28);
    const extraLength = u16(at + 30);
    const commentLength = u16(at + 32);
    const local = u32(at + 42);
    const end = at + 46 + nameLength + extraLength + commentLength;
    if (end > eocd || !nameLength || flags & ~0x080e || ![0, 8].includes(method) || u16(at + 34))
      return fail('加密、未知压缩方式或异常ZIP条目暂不支持。');
    const nameBytes = bytes.slice(at + 46, at + 46 + nameLength);
    let name: string;
    try {
      name = new TextDecoder('utf-8', { fatal: true }).decode(nameBytes);
    } catch {
      return fail('部件名编码暂不支持。');
    }
    if (
      /[\\\u0000-\u001f:%]/u.test(name) ||
      name.startsWith('/') ||
      name
        .split('/')
        .some((part, i, all) => part === '.' || part === '..' || (!part && i !== all.length - 1)) ||
      foldedNames.has(name.toLocaleLowerCase('en-US')) ||
      name.normalize('NFC') !== name
    )
      return fail('重复、转义或不安全的部件名。');
    checkExtra(at + 46 + nameLength, at + 46 + nameLength + extraLength);
    const unixKind = (u32(at + 38) >>> 16) & 0xf000;
    if (unixKind && ![0x4000, 0x8000].includes(unixKind))
      return fail('符号链接或特殊ZIP条目暂不支持。');
    if (method === 0 && compressed !== inflated) return fail('未压缩ZIP条目大小不一致。');
    if (
      inflated >
      (name === 'word/document.xml'
        ? docxTemplateLimits.documentXmlBytes
        : docxTemplateLimits.partBytes)
    )
      return fail('单部件解压大小超过限制。');
    total += inflated;
    if (total > docxTemplateLimits.totalInflatedBytes) return fail('总解压大小超过50 MB限制。');
    if (
      local + 30 > offset ||
      u32(local) !== 0x04034b50 ||
      u16(local + 6) !== flags ||
      u16(local + 8) !== method
    )
      return fail('ZIP本地头与目录不一致。');
    const localName = u16(local + 26);
    const localExtra = u16(local + 28);
    const dataStart = local + 30 + localName + localExtra;
    const dataEnd = dataStart + compressed;
    if (dataEnd > offset || !equalBytes(bytes.slice(local + 30, local + 30 + localName), nameBytes))
      return fail('ZIP本地路径或压缩范围不一致。');
    checkExtra(local + 30 + localName, dataStart);
    if (
      !(flags & 8) &&
      (u32(local + 14) !== crc || u32(local + 18) !== compressed || u32(local + 22) !== inflated)
    )
      return fail('ZIP本地大小或CRC与目录不一致。');
    intervals.push([local, dataEnd]);
    names.set(name, { size: inflated, crc, method, dataStart, dataEnd });
    foldedNames.add(name.toLocaleLowerCase('en-US'));
    at = end;
  }
  intervals.sort((a, b) => a[0] - b[0]);
  if (at !== eocd || intervals.some((range, i) => i > 0 && range[0] < intervals[i - 1]![1]))
    return fail('ZIP目录或压缩范围重叠。');
  return names;
}

const crcTable = Uint32Array.from({ length: 256 }, (_, byte) => {
  let crc = byte;
  for (let bit = 0; bit < 8; bit++) crc = crc & 1 ? 0xedb88320 ^ (crc >>> 1) : crc >>> 1;
  return crc >>> 0;
});

function crc32(bytes: Uint8Array): number {
  let crc = 0xffffffff;
  for (const byte of bytes) crc = crcTable[(crc ^ byte) & 255]! ^ (crc >>> 8);
  return (crc ^ 0xffffffff) >>> 0;
}

/**
 * Never let JSZip inflate attacker-declared sizes. Native streaming output is
 * counted before retention; compressed input chunks are capped at 512 bytes so
 * an individual transform cannot expand the entire archive before cancellation.
 * Missing raw-DEFLATE support is an explicit refusal, never an unbounded fallback.
 */
async function inflateEntry(bytes: Uint8Array, entry: ZipEntry): Promise<Uint8Array> {
  let data: Uint8Array;
  if (entry.method === 0) data = bytes.slice(entry.dataStart, entry.dataEnd);
  else {
    let decompressor: DecompressionStream;
    try {
      decompressor = new DecompressionStream('deflate-raw');
    } catch {
      return fail('当前环境缺少有界raw-DEFLATE流解压能力，未生成副本。');
    }
    let cursor = entry.dataStart;
    const input = new ReadableStream<Uint8Array<ArrayBuffer>>({
      pull(controller) {
        if (cursor === entry.dataEnd) {
          controller.close();
          return;
        }
        const end = Math.min(cursor + 512, entry.dataEnd);
        controller.enqueue(bytes.slice(cursor, end));
        cursor = end;
      },
    });
    const reader = input.pipeThrough(decompressor).getReader();
    const chunks: Uint8Array[] = [];
    let size = 0;
    try {
      while (true) {
        const { done, value } = await reader.read();
        if (done) break;
        size += value.length;
        if (size > entry.size) return fail('ZIP部件实际解压大小超过声明或限制。');
        chunks.push(value);
      }
    } catch (error) {
      try {
        await reader.cancel();
      } catch {
        /* Stream may already be errored. */
      }
      if (error instanceof TypeError && error.message.startsWith('DOCX模板：')) throw error;
      return fail('ZIP部件流式解压失败。');
    } finally {
      reader.releaseLock();
    }
    data = new Uint8Array(size);
    let at = 0;
    for (const chunk of chunks) {
      data.set(chunk, at);
      at += chunk.length;
    }
  }
  if (data.length !== entry.size) return fail('ZIP部件实际解压大小不一致。');
  if (crc32(data) !== entry.crc) return fail('ZIP容器无法读取：部件CRC不一致。');
  return data;
}

/** DOM validates namespaces only. All writes use original lexical offsets, never serialization. */
function parseXml(xml: string): ParsedXml {
  if (/<!DOCTYPE|<!ENTITY/iu.test(xml) || typeof DOMParser === 'undefined')
    return fail('DTD/实体声明或缺少可靠XML解析器，无法安全处理。');
  const nodes: XmlNode[] = [];
  const stack: XmlNode[] = [];
  let root: XmlNode | undefined;
  let at = 0;
  while ((at = xml.indexOf('<', at)) >= 0) {
    if (xml.startsWith('<!--', at) || xml.startsWith('<![CDATA[', at) || xml.startsWith('<?', at)) {
      const terminal = xml.startsWith('<!--', at) ? '-->' : xml.startsWith('<?', at) ? '?>' : ']]>';
      const end = xml.indexOf(terminal, at + 2);
      if (end < 0) return fail('XML注释或声明未结束。');
      at = end + terminal.length;
      continue;
    }
    let end = at + 1;
    let quote = '';
    for (; end < xml.length; end++) {
      const char = xml[end]!;
      if (quote) {
        if (char === quote) quote = '';
      } else if (char === '"' || char === "'") quote = char;
      else if (char === '>') break;
    }
    if (end >= xml.length) return fail('XML标签未结束。');
    const token = xml.slice(at, end + 1);
    const name = /^<\/?([^\s/>]+)/u.exec(token)?.[1];
    if (!name || token.startsWith('<!')) return fail('不支持的XML标记。');
    if (token.startsWith('</')) {
      const node = stack.pop();
      if (!node || node.name !== name) return fail('XML结束标签不匹配。');
      node.endStart = at;
      node.end = end + 1;
    } else {
      const parent = stack[stack.length - 1];
      const node: XmlNode = {
        name,
        start: at,
        startEnd: end + 1,
        endStart: end + 1,
        end: end + 1,
        selfClosing: /\/\s*>$/u.test(token),
        parent,
        children: [],
        path: parent ? `${parent.path}/${parent.children.length}` : '/0',
        element: undefined as unknown as Element,
      };
      if (!parent && root) return fail('XML存在多个根元素。');
      if (parent) parent.children.push(node);
      else root = node;
      nodes.push(node);
      if (nodes.length > docxTemplateLimits.xmlElements) return fail('XML元素数超过限制。');
      if (!node.selfClosing) stack.push(node);
      if (stack.length > docxTemplateLimits.xmlDepth) return fail('XML嵌套深度超过限制。');
    }
    at = end + 1;
  }
  if (!root || stack.length) return fail('XML根节点或标签结构不完整。');
  let document: Document;
  try {
    document = new DOMParser().parseFromString(xml, 'application/xml');
  } catch {
    return fail('XML解析失败。');
  }
  if (document.getElementsByTagName('parsererror').length || !document.documentElement)
    return fail('XML解析失败。');
  const pending: Element[] = [document.documentElement];
  let index = 0;
  while (pending.length) {
    const element = pending.pop()!;
    const node = nodes[index++];
    if (!node || node.name !== element.nodeName) return fail('XML词法与命名空间解析不一致。');
    node.element = element;
    const elements = Array.from(element.childNodes).filter(
      (child) => child.nodeType === 1,
    ) as Element[];
    pending.push(...elements.reverse());
  }
  if (index !== nodes.length) return fail('XML元素索引不一致。');
  return { xml, root, nodes };
}

function is(node: XmlNode, local: string): boolean {
  return node.element.namespaceURI === W && node.element.localName === local;
}

function children(node: XmlNode, local: string): XmlNode[] {
  return node.children.filter((child) => is(child, local));
}

function one(node: XmlNode, local: string): XmlNode | undefined {
  const found = children(node, local);
  if (found.length > 1) return fail(`目标中重复的${local}属性无法安全处理。`);
  return found[0];
}

function raw(xml: string, node: XmlNode): string {
  return xml.slice(node.start, node.end);
}

function descendants(node: XmlNode): XmlNode[] {
  const list: XmlNode[] = [];
  const pending = [node];
  while (pending.length) {
    const item = pending.pop()!;
    list.push(item);
    pending.push(...[...item.children].reverse());
  }
  return list;
}

function hasAncestor(node: XmlNode, local: string): boolean {
  for (let parent = node.parent; parent; parent = parent.parent) if (is(parent, local)) return true;
  return false;
}

async function readPackage(bytes: Uint8Array): Promise<Package> {
  const directory = zipDirectory(bytes);
  if (
    [...directory.keys()].some(
      (name) => /^_xmlsignatures\//iu.test(name) || /(?:^|\/)vbaProject\.bin$/iu.test(name),
    )
  )
    return fail('带签名或宏的文档暂不支持生成格式副本。');
  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(bytes, { checkCRC32: false, createFolders: false });
  } catch {
    return fail('ZIP容器无法读取。');
  }
  if (Object.keys(zip.files).length !== directory.size) return fail('ZIP部件集合发生别名或丢失。');
  const parts = new Map<string, Uint8Array>();
  for (const [name, descriptor] of directory) {
    const entry = zip.files[name];
    const declared = (entry as JSZip.JSZipObject & { _data?: { uncompressedSize?: number } })?._data
      ?.uncompressedSize;
    if (!entry || (descriptor.size && declared !== descriptor.size))
      return fail('ZIP解压大小信息不一致。');
    parts.set(name, await inflateEntry(bytes, descriptor));
  }
  const required = (name: string) => parts.get(name) ?? fail(`缺少必要部件${name}。`);
  const types = parseXml(decode(required('[Content_Types].xml')));
  if (types.root.element.namespaceURI !== CT || types.root.element.localName !== 'Types')
    return fail('内容类型根节点不受支持。');
  const mainTypes = types.root.children.filter(
    (node) =>
      node.element.namespaceURI === CT &&
      node.element.localName === 'Override' &&
      node.element.getAttribute('PartName') === '/word/document.xml',
  );
  if (
    mainTypes.length !== 1 ||
    mainTypes[0]!.element.getAttribute('ContentType') !== MAIN ||
    /macroEnabled|digital-signature/iu.test(types.xml)
  )
    return fail('仅支持无宏、无签名的普通DOCX主文档。');
  const relations = parseXml(decode(required('_rels/.rels')));
  if (
    relations.root.element.namespaceURI !== REL ||
    relations.root.element.localName !== 'Relationships'
  )
    return fail('包关系根节点不受支持。');
  const mains = relations.root.children.filter(
    (node) =>
      node.element.getAttribute('Type') ===
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument',
  );
  if (
    mains.length !== 1 ||
    !['word/document.xml', '/word/document.xml'].includes(
      mains[0]!.element.getAttribute('Target') ?? '',
    ) ||
    mains[0]!.element.hasAttribute('TargetMode')
  )
    return fail('主文档关系不明确或不受支持。');
  const settings = parts.get('word/settings.xml');
  if (settings) {
    const parsed = parseXml(decode(settings));
    if (
      parsed.nodes.some(
        (node) =>
          (is(node, 'documentProtection') || is(node, 'writeProtection')) &&
          !['0', 'false', 'off'].includes(node.element.getAttributeNS(W, 'enforcement') ?? ''),
      )
    )
      return fail('文档存在保护限制，请使用已获准编辑的普通副本。');
  }
  const document = parseXml(decode(required('word/document.xml')));
  if (!is(document.root, 'document') || children(document.root, 'body').length !== 1)
    return fail('仅支持标准过渡版Word主文档及单一body。');
  const paragraphs = document.nodes.filter((node) => is(node, 'p'));
  const sections = document.nodes.filter((node) => is(node, 'sectPr'));
  const textSize = document.nodes
    .filter((node) => is(node, 't'))
    .reduce((sum, node) => sum + (node.element.textContent?.length ?? 0), 0);
  if (
    paragraphs.length > docxTemplateLimits.paragraphs ||
    sections.length > docxTemplateLimits.sections ||
    textSize > docxTemplateLimits.textCharacters
  )
    return fail('段落、节或文字总量超过本次处理限制。');
  return { zip, parts, document, paragraphs, sections };
}

const pOrder =
  'pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange'.split(
    ' ',
  );
const rOrder =
  'rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange'.split(
    ' ',
  );
const sOrder =
  'headerReference footerReference footnotePr endnotePr type pgSz pgMar paperSrc pgBorders lnNumType pgNumType cols formProt vAlign noEndnote titlePg textDirection bidi rtlGutter docGrid printerSettings sectPrChange'.split(
    ' ',
  );
const pChildren =
  'pPr r bookmarkStart bookmarkEnd commentRangeStart commentRangeEnd proofErr'.split(' ');
const rChildren = 'rPr t tab br cr'.split(' ');
const knownTargetNodes = new Set([
  'p',
  ...pChildren,
  ...pOrder,
  ...rChildren,
  ...rOrder,
  ...sOrder,
  ...'top left bottom right between bar tab numFmt numStart numRestart pos'.split(' '),
]);

function reason(node: XmlNode, kind: 'paragraph' | 'section'): string | undefined {
  if (!node.element.lookupPrefix(W)) return '目标未声明可用于属性写入的Word命名空间前缀';
  if (kind === 'section') {
    if (!(
      node.parent &&
      (is(node.parent, 'body') ||
        (is(node.parent, 'pPr') &&
          node.parent.parent?.parent &&
          is(node.parent.parent.parent, 'body')))
    ))
      return '嵌套或修订中的节必须保持';
    if (descendants(node).some((child) => is(child, 'sectPrChange'))) return '带修订的节必须保持';
    if (
      node.children.some(
        (child) => child.element.namespaceURI !== W || !sOrder.includes(child.element.localName),
      )
    )
      return '节包含未知或不支持的直接结构，必须保持';
    if (children(node, 'pgMar').length > 1) return '节包含重复页边距';
    if (
      descendants(node).some(
        (child) =>
          child.element.namespaceURI !== W || !knownTargetNodes.has(child.element.localName),
      )
    )
      return '节包含未知嵌套结构，必须保持';
    if (children(node, 'pgMar')[0]?.children.length) return '页边距属性包含嵌套结构，必须保持';
    return;
  }
  if (hasAncestor(node, 'tbl')) return '表格内段落必须保持';
  if (!node.parent || !is(node.parent, 'body')) return '内容控件、文本框或其他嵌套段落必须保持';
  if (!node.element.textContent?.trim()) return '空段落必须保持，不推断空行的字体或行距';
  for (const item of descendants(node)) {
    const local = item.element.localName;
    if (item.element.namespaceURI !== W) return '目标包含图形、兼容或未知命名空间结构，必须保持';
    if (!knownTargetNodes.has(local)) return '目标包含未知Word结构，必须保持';
    if (
      [
        'ins',
        'del',
        'moveFrom',
        'moveTo',
        'pPrChange',
        'rPrChange',
        'sectPrChange',
        'numPr',
        'fldSimple',
        'fldChar',
        'instrText',
      ].includes(local)
    )
      return '目标包含编号、域或修订，必须保持';
    if (item === node) {
      if (item.children.some((child) => !pChildren.includes(child.element.localName)))
        return '目标包含尚不支持的段落内容，必须保持';
    } else if (is(item, 'pPr')) {
      if (item.children.some((child) => !pOrder.includes(child.element.localName)))
        return '目标包含未知段落属性，必须保持';
    } else if (is(item, 'r')) {
      if (item.children.some((child) => !rChildren.includes(child.element.localName)))
        return '目标包含域、引用、图形或未知行内内容，必须保持';
    } else if (is(item, 'rPr')) {
      if (item.children.some((child) => !rOrder.includes(child.element.localName)))
        return '目标包含未知文字属性，必须保持';
    }
    if (['p', 'pPr', 'r', 'rPr', 'sectPr'].includes(local)) {
      const unique =
        local === 'p'
          ? ['pPr']
          : local === 'r'
            ? ['rPr']
            : local === 'pPr'
              ? pOrder
              : local === 'rPr'
                ? rOrder
                : sOrder;
      if (
        unique.some(
          (name) =>
            children(item, name).length > 1 &&
            !['headerReference', 'footerReference'].includes(name),
        )
      )
        return '目标包含重复属性，必须保持';
    }
    if (['rFonts', 'sz', 'szCs', 'spacing', 'jc', 'pgMar'].includes(local) && item.children.length)
      return '目标属性包含未知嵌套结构，必须保持';
  }
}

async function locations(
  pkg: Package,
  kind: 'paragraph' | 'section',
): Promise<DocxTemplateLocation[]> {
  const nodes = kind === 'paragraph' ? pkg.paragraphs : pkg.sections;
  return Promise.all(
    nodes.map(async (node, index) => {
      const unavailable = reason(node, kind);
      return {
        kind,
        index,
        path: node.path,
        sha256: await sha256(encode(raw(pkg.document.xml, node))),
        text:
          kind === 'paragraph'
            ? descendants(node)
                .filter((item) => is(item, 't'))
                .map((item) => item.element.textContent ?? '')
                .join('')
            : `节 ${index + 1}`,
        writable: !unavailable,
        ...(unavailable ? { reason: unavailable } : {}),
      };
    }),
  );
}

export async function inspectDocxTemplateSource(
  input: Uint8Array,
): Promise<DocxTemplateInspection> {
  const bytes = copyBytes(input);
  const pkg = await readPackage(bytes);
  return {
    type: 'docx-template-file-inspection',
    sourceSha256: await sha256(bytes),
    sourceBytes: bytes.length,
    partCount: filePartCount(pkg),
    paragraphs: await locations(pkg, 'paragraph'),
    sections: await locations(pkg, 'section'),
    nativeVerified: false,
    fontAvailabilityVerified: false,
  };
}

function escape(value: string): string {
  return value.replace(
    /[&<>"']/gu,
    (char) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;' })[char]!,
  );
}

function prefix(node: XmlNode): string {
  return node.element.lookupPrefix(W) ?? fail('目标缺少Word属性前缀。');
}

function markup(node: XmlNode, name: string, attributes: Record<string, string | null>): string {
  const p = prefix(node);
  return `<${p}:${name}${Object.entries(attributes)
    .filter(([, value]) => value !== null)
    .map(([key, value]) => ` ${p}:${key}="${escape(value!)}"`)
    .join('')}/>`;
}

class LexicalMutations {
  private readonly mutations = new Map<XmlNode, PendingMutation>();
  constructor(private readonly xml: string) {}
  private mutation(node: XmlNode): PendingMutation {
    let mutation = this.mutations.get(node);
    if (!mutation) {
      mutation = { attributes: new Map(), insertions: [] };
      this.mutations.set(node, mutation);
    }
    return mutation;
  }
  attributes(node: XmlNode, values: Record<string, string | null>): void {
    for (const [name, value] of Object.entries(values))
      this.mutation(node).attributes.set(name, value);
  }
  child(
    node: XmlNode,
    name: string,
    values: Record<string, string | null>,
    order: readonly string[],
  ): void {
    const existing = one(node, name);
    if (existing) this.attributes(existing, values);
    else this.insert(node, name, markup(node, name, values), order);
  }
  insert(node: XmlNode, name: string, xml: string, order: readonly string[]): void {
    const mutation = this.mutation(node);
    if (mutation.insertions.some((item) => item.name === name)) return fail('内部重复插入已拒绝。');
    mutation.insertions.push({ name, xml, order });
  }
  private startTag(node: XmlNode, changes: Map<string, string | null>): string {
    const text = this.xml.slice(node.start, node.startEnd);
    const edits: Edit[] = [];
    const seen = new Set<string>();
    const attributes = /([^\s=<>/]+)\s*=\s*("[^"]*"|'[^']*')/gu;
    let match: RegExpExecArray | null;
    while ((match = attributes.exec(text))) {
      const attribute = node.element.getAttributeNode(match[1]!);
      if (attribute?.namespaceURI !== W || !changes.has(attribute.localName)) continue;
      const local = attribute.localName;
      seen.add(local);
      const value = changes.get(local)!;
      if (value === attribute.value) continue;
      if (value === null)
        edits.push({ start: match.index, end: match.index + match[0].length, replacement: '' });
      else {
        const valueStart = match.index + match[0].length - match[2]!.length + 1;
        edits.push({
          start: valueStart,
          end: valueStart + match[2]!.length - 2,
          replacement: escape(value),
        });
      }
    }
    const added = [...changes]
      .filter(([name, value]) => !seen.has(name) && value !== null)
      .map(([name, value]) => ` ${prefix(node)}:${name}="${escape(value!)}"`)
      .join('');
    if (added) {
      const at = text.search(/\/?\s*>$/u);
      edits.push({ start: at, end: at, replacement: added });
    }
    return applyEdits(text, edits);
  }
  edits(): Edit[] {
    const edits: Edit[] = [];
    const insertions = new Map<number, string[]>();
    for (const [node, mutation] of this.mutations) {
      let startTag = this.startTag(node, mutation.attributes);
      const added = mutation.insertions.sort(
        (a, b) => a.order.indexOf(a.name) - b.order.indexOf(b.name),
      );
      if (node.selfClosing && added.length) {
        startTag =
          startTag.replace(/\/\s*>$/u, '>') +
          added.map((item) => item.xml).join('') +
          `</${node.name}>`;
      } else {
        for (const item of added) {
          const next = node.children.find(
            (child) => item.order.indexOf(child.element.localName) > item.order.indexOf(item.name),
          );
          const at = next?.start ?? node.endStart;
          const values = insertions.get(at) ?? [];
          values.push(item.xml);
          insertions.set(at, values);
        }
      }
      if (startTag !== this.xml.slice(node.start, node.startEnd))
        edits.push({ start: node.start, end: node.startEnd, replacement: startTag });
    }
    for (const [start, values] of insertions)
      edits.push({ start, end: start, replacement: values.join('') });
    return edits;
  }
}

function applyEdits(xml: string, edits: Edit[]): string {
  const sorted = [...edits].sort((a, b) => a.start - b.start || a.end - b.end);
  let result = '';
  let at = 0;
  for (const edit of sorted) {
    if (edit.start < at || edit.start < 0 || edit.end < edit.start || edit.end > xml.length)
      return fail('内部XML补丁范围重叠。');
    result += xml.slice(at, edit.start) + edit.replacement;
    at = edit.end;
  }
  return result + xml.slice(at);
}

function integerUnit(value: number, factor: number, maximum: number): string {
  const scaled = value * factor;
  if (Math.abs(scaled - Math.round(scaled)) > 1e-7 || scaled < 0 || scaled > maximum)
    return fail('目标值不能精确表示为本路径支持的OOXML整数单位。');
  return String(Math.round(scaled));
}

function fontMarkup(node: XmlNode, properties: TemplateParagraphProperties): string {
  const attributes: Record<string, string | null> = {};
  if (properties.fontEastAsia !== undefined)
    Object.assign(attributes, { eastAsia: properties.fontEastAsia, eastAsiaTheme: null });
  if (properties.fontLatin !== undefined)
    Object.assign(attributes, {
      ascii: properties.fontLatin,
      hAnsi: properties.fontLatin,
      asciiTheme: null,
      hAnsiTheme: null,
    });
  if (properties.fontComplexScript !== undefined)
    Object.assign(attributes, {
      cs: properties.fontComplexScript,
      cstheme: null,
    });
  return Object.keys(attributes).length ? markup(node, 'rFonts', attributes) : '';
}

function writeRun(
  mutations: LexicalMutations,
  node: XmlNode,
  properties: TemplateParagraphProperties,
  isParagraphProperties = false,
): void {
  const existing = one(node, 'rPr');
  const size = properties.fontSize ? integerUnit(properties.fontSize.value, 2, 800) : undefined;
  const fonts = fontMarkup(node, properties);
  if (!existing) {
    const xml =
      fonts + (size ? markup(node, 'sz', { val: size }) + markup(node, 'szCs', { val: size }) : '');
    if (xml)
      mutations.insert(
        node,
        'rPr',
        `<${prefix(node)}:rPr>${xml}</${prefix(node)}:rPr>`,
        isParagraphProperties ? pOrder : ['rPr', ...rChildren.filter((name) => name !== 'rPr')],
      );
    return;
  }
  if (fonts) {
    const values: Record<string, string | null> = {};
    if (properties.fontEastAsia !== undefined)
      Object.assign(values, { eastAsia: properties.fontEastAsia, eastAsiaTheme: null });
    if (properties.fontLatin !== undefined)
      Object.assign(values, {
        ascii: properties.fontLatin,
        hAnsi: properties.fontLatin,
        asciiTheme: null,
        hAnsiTheme: null,
      });
    if (properties.fontComplexScript !== undefined)
      Object.assign(values, {
        cs: properties.fontComplexScript,
        cstheme: null,
      });
    mutations.child(existing, 'rFonts', values, rOrder);
  }
  if (size) {
    mutations.child(existing, 'sz', { val: size }, rOrder);
    mutations.child(existing, 'szCs', { val: size }, rOrder);
  }
}

function paragraphAttributes(
  properties: TemplateParagraphProperties,
): { name: string; attributes: Record<string, string> }[] {
  const values: { name: string; attributes: Record<string, string> }[] = [];
  const spacing = properties.lineSpacing;
  if (spacing)
    values.push({
      name: 'spacing',
      attributes: {
        line: integerUnit(spacing.value, spacing.mode === 'multiple' ? 240 : 20, 31680),
        lineRule: spacing.mode === 'multiple' ? 'auto' : spacing.mode,
      },
    });
  if (properties.alignment) values.push({ name: 'jc', attributes: { val: properties.alignment } });
  return values;
}

function writeParagraph(
  mutations: LexicalMutations,
  node: XmlNode,
  properties: TemplateParagraphProperties,
): void {
  const pPr = one(node, 'pPr');
  const values = paragraphAttributes(properties);
  if (pPr) {
    for (const value of values) mutations.child(pPr, value.name, value.attributes, pOrder);
    writeRun(mutations, pPr, properties, true);
  } else {
    const fonts = fontMarkup(node, properties);
    const size = properties.fontSize ? integerUnit(properties.fontSize.value, 2, 800) : undefined;
    const run =
      fonts + (size ? markup(node, 'sz', { val: size }) + markup(node, 'szCs', { val: size }) : '');
    const content =
      values.map((value) => markup(node, value.name, value.attributes)).join('') +
      (run ? `<${prefix(node)}:rPr>${run}</${prefix(node)}:rPr>` : '');
    if (content)
      mutations.insert(
        node,
        'pPr',
        `<${prefix(node)}:pPr>${content}</${prefix(node)}:pPr>`,
        pChildren,
      );
  }
  for (const run of children(node, 'r')) writeRun(mutations, run, properties);
}

const marginNames = {
  marginTop: 'top',
  marginRight: 'right',
  marginBottom: 'bottom',
  marginLeft: 'left',
  headerDistance: 'header',
  footerDistance: 'footer',
} as const;

function writeSection(
  mutations: LexicalMutations,
  node: XmlNode,
  properties: TemplateSectionProperties,
): void {
  const attributes: Record<string, string> = {};
  for (const [property, attr] of Object.entries(marginNames)) {
    const value = properties[property as keyof TemplateSectionProperties];
    if (value) attributes[attr] = integerUnit(value.value, 20, 31680);
  }
  mutations.child(node, 'pgMar', attributes, sOrder);
}

function directBefore(xml: string, node: XmlNode, property: string): string[] {
  const pPr = one(node, 'pPr');
  if (Object.hasOwn(marginNames, property)) {
    const margin = one(node, 'pgMar');
    const value = margin?.element.getAttributeNS(
      W,
      marginNames[property as keyof typeof marginNames],
    );
    return [value == null || value === '' ? '(未显式设置)' : value];
  }
  if (property === 'lineSpacing' || property === 'alignment') {
    const item = pPr && one(pPr, property === 'alignment' ? 'jc' : 'spacing');
    return item ? [raw(xml, item)] : ['(继承或未显式设置)'];
  }
  return [pPr, ...children(node, 'r')]
    .filter((item): item is XmlNode => !!item)
    .map((item) => {
      const rPr = one(item, 'rPr');
      if (!rPr) return '(继承或未显式设置)';
      const names = property === 'fontSize' ? ['sz', 'szCs'] : ['rFonts'];
      return names
        .map((name) => {
          const found = one(rPr, name);
          return found ? raw(xml, found) : '(继承或未显式设置)';
        })
        .join(' ');
    });
}

export interface DocxTemplateExtractedStyle {
  kind: 'paragraph' | 'section';
  role: string;
  properties: TemplateParagraphProperties | TemplateSectionProperties;
}

export interface DocxTemplateStyleExtraction {
  styles: DocxTemplateExtractedStyle[];
  unresolvedFields: string[];
  /** Styles come only from direct XML values, never inherited Word styles. */
  representation: 'direct-xml-only';
}

function xmlAttribute(node: XmlNode | undefined, name: string): string | undefined {
  if (!node) return;
  const value = node.element.getAttributeNS(W, name);
  return value ? value : undefined;
}

function directRunAttribute(
  node: XmlNode,
  elementName: string,
  attributeName: string,
): string | undefined {
  const pPr = one(node, 'pPr');
  const runs = [...(pPr ? children(pPr, 'rPr') : []), ...children(node, 'r')];
  const values = runs.map((run) => {
    const properties = is(run, 'rPr') ? run : one(run, 'rPr');
    return xmlAttribute(properties && one(properties, elementName), attributeName);
  });
  if (!values.length || values.some((value) => value === undefined)) return;
  const first = values[0]!;
  return values.every((value) => value === first) ? first : undefined;
}

function extractParagraphStyle(node: XmlNode): {
  properties: TemplateParagraphProperties;
  unresolved: string[];
} {
  const properties: TemplateParagraphProperties = {};
  const unresolved: string[] = [];
  const captureFont = (
    property: 'fontEastAsia' | 'fontLatin' | 'fontComplexScript',
    names: string[],
  ) => {
    const values = names.map((attribute) => directRunAttribute(node, 'rFonts', attribute));
    if (values.length && values[0] && values.every((value) => value === values[0]))
      properties[property] = values[0];
    else unresolved.push(property);
  };
  captureFont('fontEastAsia', ['eastAsia']);
  captureFont('fontLatin', ['ascii', 'hAnsi']);
  captureFont('fontComplexScript', ['cs']);

  const sizes = ['sz', 'szCs'].map((name) => directRunAttribute(node, name, 'val'));
  if (sizes[0] && sizes[1] && sizes[0] === sizes[1] && /^\d+$/u.test(sizes[0]))
    properties.fontSize = { unit: 'pt', value: Number(sizes[0]) / 2 };
  else unresolved.push('fontSize');

  const pPr = one(node, 'pPr');
  const spacing = pPr && one(pPr, 'spacing');
  const spacingValue = xmlAttribute(spacing, 'line');
  const spacingRule = xmlAttribute(spacing, 'lineRule');
  if (spacingValue && /^\d+$/u.test(spacingValue)) {
    const value = Number(spacingValue);
    if ((spacingRule === undefined || spacingRule === 'auto') && value > 0)
      properties.lineSpacing = { mode: 'multiple', value: value / 240 };
    else if ((spacingRule === 'exact' || spacingRule === 'atLeast') && value > 0)
      properties.lineSpacing = { mode: spacingRule, unit: 'pt', value: value / 20 };
    else unresolved.push('lineSpacing');
  } else unresolved.push('lineSpacing');

  const alignment = xmlAttribute(pPr && one(pPr, 'jc'), 'val');
  if (alignment && ['left', 'center', 'right', 'both'].includes(alignment))
    properties.alignment = alignment as NonNullable<TemplateParagraphProperties['alignment']>;
  else unresolved.push('alignment');
  return { properties, unresolved };
}

function extractSectionStyle(node: XmlNode): {
  properties: TemplateSectionProperties;
  unresolved: string[];
} {
  const properties: TemplateSectionProperties = {};
  const unresolved: string[] = [];
  const margins = one(node, 'pgMar');
  for (const [property, attribute] of Object.entries(marginNames)) {
    const value = xmlAttribute(margins, attribute);
    if (value && /^-?\d+$/u.test(value) && Number(value) >= 0)
      properties[property as keyof TemplateSectionProperties] = {
        unit: 'pt',
        value: Number(value) / 20,
      };
    else unresolved.push(property);
  }
  return { properties, unresolved };
}

/**
 * Read common direct formatting from explicitly role-bound sample locations.
 * Missing, inherited, conflicting, unsupported and protected values stay unresolved.
 */
export async function extractDocxTemplateStyles(
  input: Uint8Array,
  bindingInput: readonly DocxTemplateBinding[],
): Promise<DocxTemplateStyleExtraction> {
  const bytes = copyBytes(input);
  const pkg = await readPackage(bytes);
  const bindings = parseBindings(bindingInput);
  const all = [...(await locations(pkg, 'paragraph')), ...(await locations(pkg, 'section'))];
  if (all.length !== bindings.length) return fail('每个示例段落和节都必须明确分类或保留。');
  const bound = new Set<string>();
  const groups = new Map<
    string,
    {
      kind: 'paragraph' | 'section';
      role: string;
      samples: { properties: object; unresolved: string[] }[];
    }
  >();
  for (const binding of bindings) {
    const key = `${binding.kind}:${binding.index}`;
    const location = all.find((item) => item.kind === binding.kind && item.index === binding.index);
    if (!location || bound.has(key) || location.sha256 !== binding.expectedSha256)
      return fail('示例绑定重复、位置不匹配或原文已经变化。');
    bound.add(key);
    if (binding.role === 'preserve') continue;
    if (!location.writable)
      return fail(`示例的第${binding.index + 1}个位置包含受保护内容，不能提取格式。`);
    const groupKey = `${binding.kind}:${binding.role}`;
    const group = groups.get(groupKey) ?? {
      kind: binding.kind,
      role: binding.role,
      samples: [],
    };
    const node = (binding.kind === 'paragraph' ? pkg.paragraphs : pkg.sections)[binding.index]!;
    group.samples.push(
      binding.kind === 'paragraph' ? extractParagraphStyle(node) : extractSectionStyle(node),
    );
    groups.set(groupKey, group);
  }

  const styles: DocxTemplateExtractedStyle[] = [];
  const unresolvedFields: string[] = [];
  for (const group of groups.values()) {
    const properties = Object.create(null) as Record<string, unknown>;
    const propertyNames = new Set(
      group.samples.flatMap((sample) => Object.keys(sample.properties)),
    );
    const unresolvedNames = new Set(group.samples.flatMap((sample) => sample.unresolved));
    for (const property of propertyNames) {
      const values = group.samples.map(
        (sample) => (sample.properties as Record<string, unknown>)[property],
      );
      if (
        values.every(
          (value) => value !== undefined && JSON.stringify(value) === JSON.stringify(values[0]),
        )
      )
        properties[property] = values[0];
      else unresolvedNames.add(property);
    }
    for (const property of unresolvedNames)
      unresolvedFields.push(`${group.role}：${property}未显式设置、无法表示或在示例位置间不一致`);
    if (Object.keys(properties).length)
      styles.push({ kind: group.kind, role: group.role, properties } as DocxTemplateExtractedStyle);
  }
  return {
    styles,
    unresolvedFields: [...new Set(unresolvedFields)],
    representation: 'direct-xml-only',
  };
}

const protectedNames = new Set(
  'tbl fldChar fldSimple instrText bookmarkStart bookmarkEnd commentRangeStart commentRangeEnd commentReference ins del moveFrom moveTo moveFromRangeStart moveFromRangeEnd moveToRangeStart moveToRangeEnd drawing object pict sdt customXml hyperlink altChunk headerReference footerReference'.split(
    ' ',
  ),
);

function assertXmlPreserved(before: ParsedXml, after: ParsedXml): void {
  const protectedXml = (document: ParsedXml) =>
    document.nodes
      .filter(
        (node) => protectedNames.has(node.element.localName) || node.element.namespaceURI !== W,
      )
      .map((node) => raw(document.xml, node));
  const texts = (document: ParsedXml) =>
    document.nodes.filter((node) => is(node, 't')).map((node) => raw(document.xml, node));
  if (
    JSON.stringify(protectedXml(before)) !== JSON.stringify(protectedXml(after)) ||
    JSON.stringify(texts(before)) !== JSON.stringify(texts(after))
  )
    return fail('表格、域、书签、批注、修订、图形或原文字节保全核验失败。');
  if (
    before.nodes.filter((node) => is(node, 'p')).length !==
      after.nodes.filter((node) => is(node, 'p')).length ||
    before.nodes.filter((node) => is(node, 'sectPr')).length !==
      after.nodes.filter((node) => is(node, 'sectPr')).length
  )
    return fail('段落或节结构保全核验失败。');
}

function parseBindings(input: unknown): DocxTemplateBinding[] {
  const maximum = docxTemplateLimits.paragraphs + docxTemplateLimits.sections;
  if (!Array.isArray(input)) return fail('绑定必须是限制内的完整数据数组。');
  const lengthDescriptor = Object.getOwnPropertyDescriptor(input, 'length');
  const length: unknown = lengthDescriptor?.value;
  if (
    !lengthDescriptor ||
    !('value' in lengthDescriptor) ||
    typeof length !== 'number' ||
    !Number.isSafeInteger(length) ||
    length < 0 ||
    length > maximum ||
    Reflect.ownKeys(input).some(
      (key) =>
        key !== 'length' &&
        (typeof key !== 'string' || !/^(0|[1-9]\d*)$/u.test(key) || Number(key) >= length),
    )
  )
    return fail('绑定必须是限制内的完整数据数组。');
  return Array.from({ length }, (_, index) => {
    const descriptor = Object.getOwnPropertyDescriptor(input, String(index));
    if (!descriptor?.enumerable || !('value' in descriptor))
      return fail('绑定不能缺项或包含访问器。');
    const value: unknown = descriptor.value;
    const record = templateRecord(
      value,
      ['kind', 'index', 'expectedSha256', 'role'],
      ['kind', 'index', 'expectedSha256', 'role'],
      `bindings[${index}]`,
    );
    if (
      (record.kind !== 'paragraph' && record.kind !== 'section') ||
      !Number.isSafeInteger(record.index) ||
      (record.index as number) < 0 ||
      typeof record.expectedSha256 !== 'string' ||
      !/^[a-f\d]{64}$/u.test(record.expectedSha256) ||
      typeof record.role !== 'string' ||
      !record.role.trim()
    )
      return fail('绑定必须包含明确类型、位置、原XML哈希和角色。');
    return {
      kind: record.kind,
      index: record.index as number,
      expectedSha256: record.expectedSha256,
      role: record.role,
    };
  });
}

export async function prepareDocxTemplate(
  input: Uint8Array,
  profileInput: DocxTemplateProfile,
  bindingInput: readonly DocxTemplateBinding[],
): Promise<DocxTemplatePlan> {
  const bytes = copyBytes(input);
  const pkg = await readPackage(bytes);
  const profileData = templateRecord(
    profileInput,
    ['referenceSha256', 'specification'],
    ['referenceSha256', 'specification'],
    'profile',
  );
  if (
    typeof profileData.referenceSha256 !== 'string' ||
    !/^[a-f\d]{64}$/u.test(profileData.referenceSha256)
  )
    return fail('模板来源缺少SHA-256绑定。');
  const spec = parseDocumentTemplateSpec(profileData.specification);
  const bindings = parseBindings(bindingInput);
  const all = [...(await locations(pkg, 'paragraph')), ...(await locations(pkg, 'section'))];
  const bound = new Set<string>();
  if (all.length !== bindings.length) return fail('每个段落和节都必须显式选择角色或preserve。');
  const rules = new Map<string, DocumentTemplateRule[]>();
  for (const rule of spec.rules) {
    if (rule.role === 'preserve') return fail('模板不能使用保留角色名称preserve。');
    const key = `${rule.kind}:${rule.role}`;
    rules.set(key, [...(rules.get(key) ?? []), rule]);
  }
  const mutations = new LexicalMutations(pkg.document.xml);
  const changes: DocxTemplateChange[] = [];
  for (const binding of bindings) {
    const key = `${binding.kind}:${binding.index}`;
    const location = all.find((item) => item.kind === binding.kind && item.index === binding.index);
    if (!location || bound.has(key) || location.sha256 !== binding.expectedSha256)
      return fail('绑定重复、位置不匹配或原文已经变化。');
    bound.add(key);
    if (binding.role === 'preserve') continue;
    if (!location.writable)
      return fail(
        `第${binding.index + 1}个${binding.kind === 'paragraph' ? '段落' : '节'}不可写：${location.reason}。`,
      );
    const selectedRules = rules.get(`${binding.kind}:${binding.role}`);
    if (!selectedRules?.length) return fail('所选角色不属于本版本模板。');
    const node = (binding.kind === 'paragraph' ? pkg.paragraphs : pkg.sections)[binding.index]!;
    const properties = Object.assign({}, ...selectedRules.map((rule) => rule.properties));
    for (const [property, target] of Object.entries(properties))
      changes.push({
        kind: binding.kind,
        index: binding.index,
        path: node.path,
        role: binding.role,
        property,
        before: directBefore(pkg.document.xml, node, property),
        target: structuredClone(target),
      });
    if (binding.kind === 'paragraph') writeParagraph(mutations, node, properties);
    else writeSection(mutations, node, properties);
  }
  const edits = mutations.edits();
  const transformed = applyEdits(pkg.document.xml, edits);
  const encoded = encode(transformed);
  if (encoded.length > docxTemplateLimits.documentXmlBytes)
    return fail('目标正文XML超过大小限制。');
  assertXmlPreserved(pkg.document, parseXml(transformed));
  const plan: DocxTemplatePlan = {
    type: 'docx-template-file-plan',
    sourceSha256: await sha256(bytes),
    templateId: spec.id,
    templateVersion: spec.version,
    referenceSha256: profileData.referenceSha256,
    templateSha256: await sha256(
      encode(JSON.stringify({ referenceSha256: profileData.referenceSha256, specification: spec })),
    ),
    bindings,
    changes,
    changedXmlSpans: edits.length,
    unresolvedFields: [...spec.unresolvedFields],
    previewRepresentation: 'direct-xml-not-effective-formatting',
    preservation: 'all-nontarget-part-bytes-and-xml-outside-authorized-spans',
    nativeVerified: false,
  };
  plans.set(plan, { json: JSON.stringify(plan), original: bytes, transformedXml: encoded });
  return plan;
}

function sealedPlan(plan: DocxTemplatePlan): SealedPlan {
  const sealed = plans.get(plan);
  if (!sealed || JSON.stringify(plan) !== sealed.json)
    return fail('预览已取消、被修改或不属于本会话，请重新检查。');
  return sealed;
}

/** Cancels only the in-memory preview; it never generates/downloads/writes a file. */
export function cancelDocxTemplate(plan: DocxTemplatePlan): void {
  sealedPlan(plan);
  plans.delete(plan);
}

async function verifyOutput(
  sealed: SealedPlan,
  input: Uint8Array,
  output: Uint8Array,
): Promise<{ unchangedPartCount: number }> {
  if (!equalBytes(input, sealed.original)) return fail('原始文件字节已经变化，请重新预览。');
  const before = await readPackage(input);
  const after = await readPackage(output);
  if (
    before.parts.size !== after.parts.size ||
    !equalBytes(after.parts.get('word/document.xml')!, sealed.transformedXml)
  )
    return fail('输出正文或部件集合不符合已确认预览。');
  for (const [name, bytes] of before.parts) {
    if (
      name !== 'word/document.xml' &&
      (!after.parts.has(name) || !equalBytes(bytes, after.parts.get(name)!))
    )
      return fail(`非目标部件${name}的完整解压字节发生变化。`);
  }
  assertXmlPreserved(before.document, after.document);
  return { unchangedPartCount: filePartCount(before) - 1 };
}

/** Recheck saved/downloaded output bytes. This is strict package checking, not native acceptance. */
export async function verifyDocxTemplateOutput(
  plan: DocxTemplatePlan,
  original: Uint8Array,
  output: Uint8Array,
): Promise<{ unchangedPartCount: number; nativeVerified: false }> {
  return {
    ...(await verifyOutput(sealedPlan(plan), copyBytes(original), copyBytes(output))),
    nativeVerified: false,
  };
}

export async function applyDocxTemplate(
  original: Uint8Array,
  plan: DocxTemplatePlan,
): Promise<{ bytes: Uint8Array; receipt: DocxTemplateReceipt }> {
  const sealed = sealedPlan(plan);
  const bytes = copyBytes(original);
  if (!equalBytes(bytes, sealed.original) || (await sha256(bytes)) !== plan.sourceSha256)
    return fail('原始文件已经变化，请重新预览。');
  const pkg = await readPackage(bytes);
  let output: Uint8Array;
  if (equalBytes(pkg.parts.get('word/document.xml')!, sealed.transformedXml))
    output = new Uint8Array(bytes);
  else {
    pkg.zip.file('word/document.xml', sealed.transformedXml, { createFolders: false });
    output = await pkg.zip.generateAsync({
      type: 'uint8array',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 },
    });
    if (output.length > docxTemplateLimits.fileBytes)
      return fail('输出文件超过10 MB限制，未交付部分文件。');
  }
  const verified = await verifyOutput(sealed, bytes, output);
  const receipt: DocxTemplateReceipt = {
    type: 'docx-template-file-receipt',
    sourceSha256: plan.sourceSha256,
    afterSha256: await sha256(output),
    templateId: plan.templateId,
    templateVersion: plan.templateVersion,
    templateSha256: plan.templateSha256,
    unchangedPartCount: verified.unchangedPartCount,
    nativeVerified: false,
    restoration: 'original-file-bytes-only',
  };
  receipts.set(receipt, {
    json: JSON.stringify(receipt),
    original: new Uint8Array(sealed.original),
  });
  return { bytes: output, receipt };
}

/** Exact original bytes, never a regenerated ZIP; conflicting output refuses restoration. */
export async function restoreDocxTemplate(
  currentOutput: Uint8Array,
  receipt: DocxTemplateReceipt,
): Promise<Uint8Array> {
  const sealed = receipts.get(receipt);
  if (!sealed || JSON.stringify(receipt) !== sealed.json)
    return fail('恢复凭据已变化或不属于本会话。');
  if ((await sha256(copyBytes(currentOutput))) !== receipt.afterSha256)
    return fail('输出文件存在后续修改，拒绝覆盖式恢复。');
  if ((await sha256(sealed.original)) !== receipt.sourceSha256) return fail('原字节恢复校验失败。');
  return new Uint8Array(sealed.original);
}
