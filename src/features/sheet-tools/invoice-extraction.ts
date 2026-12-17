import { inflateEntry, zipDirectory } from '../../core/zip';
import type { SheetBatchSource } from '../sheet-batch/types';
import { parseSheetAmount, parseSheetDate } from './fields';

export interface InvoiceRecord {
  readonly sourceFile: string;
  readonly location: string;
  /** Always text, including 20-digit digital invoice numbers and leading zeros. */
  readonly number: string;
  readonly date: string;
  readonly seller: string;
  readonly total: string;
  readonly issues: readonly string[];
  readonly reviewed?: boolean;
}
type InvoiceField = 'number' | 'date' | 'seller' | 'total';
type Candidates = Record<InvoiceField, string[]>;
export const invoiceExtractionLimits = {
  fileBytes: 10 * 1024 * 1024,
  xmlBytes: 1024 * 1024,
  xmlNodes: 20_000,
  xmlDepth: 64,
  archiveParts: 512,
  inflatedBytes: 20 * 1024 * 1024,
  textCharacters: 2_000_000,
  pdfPages: 20,
  files: 20,
} as const;
const aliases: Record<InvoiceField, readonly string[]> = {
  number: [
    'invoicenumber',
    'invoiceno',
    'digitalinvoiceno',
    'digitalinvoicenumber',
    'fphm',
    'fp号码',
    '发票号码',
    '发票号',
  ],
  date: [
    'issuedate',
    'issuetime',
    'invoicedate',
    'invoiceissuedate',
    'kprq',
    '开票日期',
    '开票时间',
  ],
  seller: [
    'sellername',
    'salername',
    'sellertaxpayername',
    'salespartyname',
    'xsfmc',
    'xhdwmc',
    '销方名称',
    '销售方名称',
    '销货单位名称',
  ],
  total: [
    'totaltaxincludedamount',
    'totaltaxinclusiveamount',
    'taxincludedamount',
    'taxinclusiveamount',
    'totalamountwithtax',
    'amountwithtax',
    'jshj',
    '价税合计',
  ],
};
const emptyCandidates = (): Candidates => ({ number: [], date: [], seller: [], total: [] });
function normalizedName(name: string) {
  return name.toLocaleLowerCase('en-US').replace(/[-_.\s]/gu, '');
}
function normalizeField(field: InvoiceField, value: string): string | undefined {
  const text = value.trim();
  if (field === 'number') {
    const digits = text.replace(/[ \t\u00a0\u202f]/gu, '');
    return /^(?:\d{8}|\d{20})$/u.test(digits) ? digits : undefined;
  }
  if (field === 'date')
    return (
      parseSheetDate(text) ??
      (/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d+)?(?:Z|[+-]\d{2}:\d{2})?$/u.test(text)
        ? parseSheetDate(text.slice(0, 10))
        : undefined)
    );
  if (field === 'total') return parseSheetAmount(text)?.normalized;
  return text.length >= 2 && text.length <= 200 && !/[\p{Cc}]/u.test(text) ? text : undefined;
}
const labels: Record<InvoiceField, string> = {
  number: '发票号码',
  date: '开票日期',
  seller: '销方名称',
  total: '价税合计',
};
function fromCandidates(
  candidates: Candidates,
  sourceFile: string,
  location: string,
  notes: readonly string[] = [],
): InvoiceRecord {
  const issues = [...notes];
  const fields = { number: '', date: '', seller: '', total: '' };
  for (const field of Object.keys(fields) as InvoiceField[]) {
    const raw = [...new Set(candidates[field].map((value) => value.trim()).filter(Boolean))];
    const values = [
      ...new Set(
        raw
          .map((value) => normalizeField(field, value))
          .filter((value): value is string => value !== undefined),
      ),
    ];
    if (!raw.length) issues.push('缺少' + labels[field] + '，请对照原票补充。');
    else if (values.length !== 1 || raw.some((value) => normalizeField(field, value) === undefined))
      issues.push(
        labels[field] +
          (values.length > 1 ? '有多个不同候选，未自动选择。' : '格式无法确定，未自动转换。'),
      );
    else fields[field] = values[0]!;
  }
  return { sourceFile, location, ...fields, issues };
}

function decodeXml(bytes: Uint8Array): string {
  if (bytes.length > invoiceExtractionLimits.xmlBytes)
    throw new TypeError('发票 XML 单部件超过 1 MB。');
  let encoding = 'utf-8';
  if (bytes[0] === 0xff && bytes[1] === 0xfe) encoding = 'utf-16le';
  else if (bytes[0] === 0xfe && bytes[1] === 0xff) encoding = 'utf-16be';
  else {
    const declared = /encoding\s*=\s*['"]([^'"]+)['"]/iu
      .exec(new TextDecoder('ascii').decode(bytes.slice(0, 200)))?.[1]
      ?.toLowerCase();
    if (declared) {
      if (!['utf-8', 'utf8', 'gbk', 'gb2312', 'gb18030'].includes(declared))
        throw new TypeError('发票 XML 编码暂不支持，请另存为 UTF-8。');
      encoding = declared;
    }
  }
  try {
    return new TextDecoder(encoding, { fatal: true }).decode(bytes);
  } catch {
    throw new TypeError('发票 XML 编码无法读取。');
  }
}

function invoiceXml(text: string): { candidates: Candidates; texts: string[] } {
  if (text.length > invoiceExtractionLimits.xmlBytes || /<!DOCTYPE|<!ENTITY/iu.test(text))
    throw new TypeError('发票 XML 过大或包含不受支持的实体声明。');
  if (typeof DOMParser === 'undefined') throw new TypeError('当前环境缺少 XML 解析器。');
  const document = new DOMParser().parseFromString(text, 'application/xml');
  if (!document.documentElement || document.getElementsByTagName('parsererror').length)
    throw new TypeError('发票 XML 格式损坏。');
  const candidates = emptyCandidates();
  const texts: string[] = [];
  const stack: { element: Element; depth: number }[] = [
    { element: document.documentElement, depth: 1 },
  ];
  let nodes = 0;
  while (stack.length) {
    const { element, depth } = stack.pop()!;
    if (++nodes > invoiceExtractionLimits.xmlNodes || depth > invoiceExtractionLimits.xmlDepth)
      throw new TypeError('发票 XML 节点或嵌套层数超过限制。');
    const children = Array.from(element.childNodes).filter(
      (node): node is Element => node.nodeType === 1,
    );
    for (const child of children.reverse()) stack.push({ element: child, depth: depth + 1 });
    if (children.length) continue;
    const name = normalizedName(element.localName || element.nodeName.split(':').at(-1)!);
    const value = element.textContent?.trim() ?? '';
    if (!value) continue;
    if (name === 'textcode') texts.push(value);
    for (const field of Object.keys(aliases) as InvoiceField[])
      if (aliases[field].includes(name)) candidates[field].push(value);
    if (name === 'name' || name === 'taxpayername') {
      const parent = normalizedName(
        element.parentElement?.localName ?? element.parentNode?.nodeName.split(':').at(-1) ?? '',
      );
      if (['seller', 'salesparty', 'saler', 'sellerinformation', 'sellerinfo'].includes(parent))
        candidates.seller.push(value);
    }
  }
  return { candidates, texts };
}

export function parseInvoiceXml(text: string, sourceFile: string): InvoiceRecord {
  return fromCandidates(invoiceXml(text).candidates, sourceFile, 'XML 票面字段');
}

function textCandidates(text: string): Candidates {
  if (text.length > invoiceExtractionLimits.textCharacters)
    throw new TypeError('发票文字量超过 200 万字符。');
  const fields = emptyCandidates();
  const collect = (field: InvoiceField, expression: RegExp) => {
    for (const match of text.matchAll(expression)) {
      fields[field].push(match[1]!.trim());
      if (fields[field].length > 100) throw new TypeError('发票字段候选过多，请使用单张发票文件。');
    }
  };
  collect('number', /(?:发票号码|数电票号码|发票号)[ \t：:]*([0-9][0-9 \t\u00a0]{6,40})/gu);
  collect(
    'date',
    /(?:开票日期|开票时间)[ \t：:]*([0-9]{4}(?:[-/.][0-9]{1,2}[-/.][0-9]{1,2}|年[0-9]{1,2}月[0-9]{1,2}日|[0-9]{4}))/gu,
  );
  collect('seller', /(?:销方名称|销售方名称|销货单位名称)[ \t：:]+([^\r\n\t]{2,200})/gu);
  collect(
    'total',
    /(?:价税合计(?:[（(]小写[）)])?|[（(]小写[）)])[ \t：:]*([+\-¥￥0-9][+\-¥￥0-9,. \t\u00a0]*)/gu,
  );
  const lines = text.split(/\r?\n/u);
  for (let i = 0; i < lines.length; i++) {
    if (!/销售方(?:信息)?|销货单位/u.test(lines[i]!) || /购买方/u.test(lines[i]!)) continue;
    const section: string[] = [];
    for (let j = i; j < Math.min(lines.length, i + 8); j++) {
      if (j > i && /购买方|货物或应税|项目名称|价税合计/u.test(lines[j]!)) break;
      section.push(lines[j]!);
    }
    const name = /名[ \t]*称[ \t：:]+([^\r\n\t]{2,200})/u.exec(section.join('\n'))?.[1];
    if (name) fields.seller.push(name.trim());
  }
  return fields;
}

export function parseInvoiceText(
  text: string,
  sourceFile: string,
  location = '文本 PDF 票面',
): InvoiceRecord {
  return fromCandidates(
    textCandidates(text),
    sourceFile,
    location,
    !text.trim()
      ? ['未读取到文字；图片型 PDF 不在本次自动提取范围，请用文件工具识别后人工核对。']
      : [],
  );
}

async function extractOfd(bytes: Uint8Array, sourceFile: string): Promise<InvoiceRecord> {
  const directory = zipDirectory(bytes, {
    parts: invoiceExtractionLimits.archiveParts,
    partBytes: (name) =>
      /\.xml$/iu.test(name) ? invoiceExtractionLimits.xmlBytes : 8 * 1024 * 1024,
    totalInflatedBytes: invoiceExtractionLimits.inflatedBytes,
  });
  if (!directory.has('OFD.xml')) throw new TypeError('OFD 容器缺少 OFD.xml，无法读取。');
  const combined = emptyCandidates();
  const texts: string[] = [];
  const locations: string[] = [];
  for (const [name, entry] of directory) {
    if (!/\.xml$/iu.test(name)) continue;
    const parsed = invoiceXml(decodeXml(await inflateEntry(bytes, entry)));
    const score = Object.values(parsed.candidates).filter((values) => values.length).length;
    if (score >= 2) {
      locations.push(name);
      for (const field of Object.keys(combined) as InvoiceField[])
        combined[field].push(...parsed.candidates[field]);
    }
    texts.push(...parsed.texts);
  }
  if (locations.length)
    return fromCandidates(
      combined,
      sourceFile,
      'OFD 内嵌 XML：' + locations.slice(0, 5).join('、'),
    );
  return fromCandidates(textCandidates(texts.join('\n')), sourceFile, 'OFD TextCode 版式文字', [
    'OFD 版式文字的阅读顺序可能不完整，请对照原票核对四项字段。',
  ]);
}

export async function extractInvoiceFile(
  file: File,
  progress: (message: string) => void = () => {},
): Promise<InvoiceRecord> {
  if (file.size > invoiceExtractionLimits.fileBytes)
    throw new TypeError('单张发票文件最多 10 MB。');
  if (/\.xml$/iu.test(file.name))
    return parseInvoiceXml(decodeXml(new Uint8Array(await file.arrayBuffer())), file.name);
  if (/\.ofd$/iu.test(file.name))
    return extractOfd(new Uint8Array(await file.arrayBuffer()), file.name);
  if (/\.pdf$/iu.test(file.name)) {
    const { readLocalFile } = await import('../file-tools/reader');
    const pages = await readLocalFile(file, '', 'off', progress);
    if (pages.length > invoiceExtractionLimits.pdfPages)
      throw new TypeError('发票 PDF 超过 20 页，请拆分后再提取。');
    const result = parseInvoiceText(
      pages.map((page) => page.text).join('\n'),
      file.name,
      '文本 PDF：' + pages.map((page) => page.label).join('、'),
    );
    return pages.some((page) => !page.text.trim()) && pages.some((page) => page.text.trim())
      ? {
          ...result,
          issues: [...result.issues, '部分 PDF 页面没有文字，可能有图片票面遗漏，请复核。'],
        }
      : result;
  }
  throw new TypeError('请选择 XML、OFD 或带文字的 PDF 发票。');
}

/** A normal source for the existing two-table reconciliation tool. */
export function invoiceRecordsToSource(
  records: readonly InvoiceRecord[],
  sourceLabel = '发票提取批次',
): SheetBatchSource {
  if (!records.length || records.length > invoiceExtractionLimits.files)
    throw new TypeError('发票批次须包含 1–20 张发票。');
  return {
    sourceLabel,
    headers: [
      '发票号码',
      '开票日期',
      '销方名称',
      '价税合计',
      '提取状态',
      '待复核原因',
      '发票来源文件',
      '提取位置',
    ],
    rows: records.map((record) => {
      const checked = fromCandidates(
        {
          number: [record.number],
          date: [record.date],
          seller: [record.seller],
          total: [record.total],
        },
        record.sourceFile,
        record.location,
        record.issues,
      );
      return [
        String(checked.number),
        checked.date,
        checked.seller,
        parseSheetAmount(checked.total)?.value ?? '',
        record.reviewed ? '已人工复核' : checked.issues.length ? '待复核' : '已提取，待核对',
        [...new Set(checked.issues)].join('；'),
        record.sourceFile,
        record.location,
      ];
    }),
    numberFormats: records.map(() => [undefined, undefined, undefined, '#,##0.00']),
    provenance: { sourceFile: sourceLabel },
  };
}
