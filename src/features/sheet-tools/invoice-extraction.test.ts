import { DOMParser } from '@xmldom/xmldom';
import JSZip from 'jszip';
import * as XLSX from '@e965/xlsx';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createSheetReconcilePlan } from '../sheet-batch/reconcile';
import { prepareSheetBatchXlsx } from '../sheet-batch/xlsx';
import {
  extractInvoiceFile,
  invoiceExtractionLimits,
  invoiceRecordsToSource,
  parseInvoiceText,
  parseInvoiceXml,
} from './invoice-extraction';

const readLocalFile = vi.hoisted(() => vi.fn());
vi.mock('../file-tools/reader', () => ({ readLocalFile }));
const invoiceXml = (number = '00123456789012345678') =>
  '<Invoice><InvoiceNumber>' +
  number +
  '</InvoiceNumber><IssueDate>2026-12-16T09:00:00+08:00</IssueDate><Seller><Name>甲方科技有限公司</Name></Seller><TotalTax-includedAmount>￥1,234.50</TotalTax-includedAmount></Invoice>';
const text =
  '发票号码：00123456789012345678\n开票日期：2026年12月16日\n销售方名称：甲方科技有限公司\n价税合计（小写）：￥1,234.50';
async function zipBytes(zip: JSZip, compressed = false) {
  return Uint8Array.from(
    await zip.generateAsync({ type: 'uint8array', compression: compressed ? 'DEFLATE' : 'STORE' }),
  ).buffer;
}

beforeEach(() => {
  vi.stubGlobal('DOMParser', DOMParser);
  readLocalFile.mockReset();
});
afterEach(() => vi.unstubAllGlobals());

describe('local electronic invoice extraction', () => {
  it('extracts structured namespaces, seller parent fields and exact text invoice numbers', () => {
    const record = parseInvoiceXml(
      invoiceXml()
        .replaceAll('<Invoice>', '<i:Invoice xmlns:i="urn:test">')
        .replaceAll('</Invoice>', '</i:Invoice>'),
      'invoice.xml',
    );
    expect(record).toMatchObject({
      sourceFile: 'invoice.xml',
      number: '00123456789012345678',
      date: '2026-12-16',
      seller: '甲方科技有限公司',
      total: '1234.50',
      issues: [],
    });
    expect(parseInvoiceXml(invoiceXml('00012345'), 'old.xml').number).toBe('00012345');
  });

  it('extracts displayed PDF/OFD fields without mistaking buyer details for seller details', () => {
    expect(parseInvoiceText(text, 'invoice.pdf')).toMatchObject({
      number: '00123456789012345678',
      date: '2026-12-16',
      seller: '甲方科技有限公司',
      total: '1234.50',
      issues: [],
    });
    const sections =
      '购买方\n名称：买方有限公司\n销售方\n名称：卖方有限公司\n价税合计：100.00\n发票号码：00012345\n开票日期：2026/12/16';
    expect(parseInvoiceText(sections, 'layout.pdf').seller).toBe('卖方有限公司');
    expect(parseInvoiceText('购买方 销售方\n名称：无法确定有限公司', 'ambiguous.pdf').seller).toBe(
      '',
    );
  });

  it('leaves missing, invalid and conflicting fields blank with explicit review notes', () => {
    const multiple = parseInvoiceXml(
      invoiceXml().replace(
        '</Invoice>',
        '<InvoiceNo>11111111</InvoiceNo><InvoiceDate>2025-02-29</InvoiceDate></Invoice>',
      ),
      'multiple.xml',
    );
    expect(multiple.number).toBe('');
    expect(multiple.date).toBe('');
    expect(multiple.issues.join('；')).toContain('多个不同候选');
    expect(multiple.issues.join('；')).toContain('格式无法确定');
    expect(parseInvoiceText(text + '\n价税合计：2,000.00', 'two.pdf').total).toBe('');
    expect(
      parseInvoiceXml('<Invoice><InvoiceNumber>123456789</InvoiceNumber></Invoice>', 'invalid.xml')
        .issues,
    ).toHaveLength(4);
    const empty = parseInvoiceText('', 'image.pdf');
    expect(empty.issues.join('；')).toContain('图片型 PDF');
    expect(empty.number).toBe('');
  });

  it('refuses DTD/entities and bounds XML nodes, depth and size', () => {
    expect(() =>
      parseInvoiceXml(
        '<!DOCTYPE Invoice [<!ENTITY x SYSTEM "file:///private">]><Invoice>&x;</Invoice>',
        'unsafe.xml',
      ),
    ).toThrow('实体');
    expect(() => parseInvoiceXml('<x>'.repeat(65) + '</x>'.repeat(65), 'deep.xml')).toThrow('嵌套');
    expect(() => parseInvoiceXml('<x>' + '<n/>'.repeat(20_001) + '</x>', 'nodes.xml')).toThrow(
      '节点',
    );
    expect(() =>
      parseInvoiceXml('x'.repeat(invoiceExtractionLimits.xmlBytes + 1), 'big.xml'),
    ).toThrow('过大');
    expect(() =>
      parseInvoiceText('x'.repeat(invoiceExtractionLimits.textCharacters + 1), 'big.pdf'),
    ).toThrow('200 万');
  });

  it('reads embedded OFD semantic XML and requires review for layout TextCode extraction', async () => {
    const semantic = new JSZip();
    semantic.file('OFD.xml', '<OFD/>');
    semantic.file('Doc_0/Invoice.xml', invoiceXml());
    const embedded = await extractInvoiceFile(
      new File([await zipBytes(semantic, true)], 'semantic.ofd'),
    );
    expect(embedded.number).toBe('00123456789012345678');
    expect(embedded.issues).toEqual([]);
    expect(embedded.location).toContain('Invoice.xml');
    const layout = new JSZip();
    layout.file('OFD.xml', '<OFD/>');
    layout.file(
      'Doc_0/Content.xml',
      '<Page>' +
        text
          .split('\n')
          .map((line) => '<TextCode>' + line + '</TextCode>')
          .join('') +
        '</Page>',
    );
    const result = await extractInvoiceFile(new File([await zipBytes(layout)], 'layout.ofd'));
    expect(result.number).toBe('00123456789012345678');
    expect(result.issues.join('；')).toContain('阅读顺序');
  });

  it('refuses invalid OFD containers, unsafe paths, oversized parts and corrupt CRCs', async () => {
    const missing = new JSZip().file('Invoice.xml', invoiceXml());
    await expect(
      extractInvoiceFile(new File([await zipBytes(missing)], 'missing.ofd')),
    ).rejects.toThrow('OFD.xml');
    const unsafe = new JSZip().file('OFD.xml', '<OFD/>').file('../escape.xml', '<x/>');
    await expect(
      extractInvoiceFile(new File([await zipBytes(unsafe)], 'unsafe.ofd')),
    ).rejects.toThrow();
    const oversized = new JSZip()
      .file('OFD.xml', '<OFD/>')
      .file('big.xml', 'x'.repeat(invoiceExtractionLimits.xmlBytes + 1));
    await expect(
      extractInvoiceFile(new File([await zipBytes(oversized, true)], 'big.ofd')),
    ).rejects.toThrow();
    const bytes = await new JSZip().file('OFD.xml', '<OFD/>').generateAsync({ type: 'uint8array' });
    bytes[37] = bytes[37]! ^ 1;
    await expect(
      extractInvoiceFile(new File([Uint8Array.from(bytes).buffer], 'corrupt.ofd')),
    ).rejects.toThrow();
  });

  it('reuses the existing PDF reader with OCR off and surfaces image/missing-page cases', async () => {
    readLocalFile.mockResolvedValue([{ label: '第 1 页', text }]);
    const file = new File(['pdf'], 'invoice.pdf');
    expect((await extractInvoiceFile(file)).number).toBe('00123456789012345678');
    expect(readLocalFile).toHaveBeenCalledWith(file, '', 'off', expect.any(Function));
    readLocalFile.mockResolvedValue([{ label: '第 1 页', text: '' }]);
    expect((await extractInvoiceFile(file)).issues.join('；')).toContain('图片型 PDF');
    readLocalFile.mockResolvedValue([
      { label: '1', text },
      { label: '2', text: '' },
    ]);
    expect((await extractInvoiceFile(file)).issues.join('；')).toContain('页面没有文字');
    readLocalFile.mockResolvedValue(
      Array.from({ length: 21 }, (_, i) => ({ label: String(i), text })),
    );
    await expect(extractInvoiceFile(file)).rejects.toThrow('20 页');
  });

  it('decodes UTF-16 XML, enforces size/type limits and refuses unknown XML encodings', async () => {
    const encoded = Buffer.concat([
      Buffer.from([0xff, 0xfe]),
      Buffer.from(invoiceXml(), 'utf16le'),
    ]);
    expect((await extractInvoiceFile(new File([encoded], 'utf16.xml'))).number).toBe(
      '00123456789012345678',
    );
    await expect(
      extractInvoiceFile(
        new File(['<?xml version="1.0" encoding="x-unknown"?><Invoice/>'], 'unknown.xml'),
      ),
    ).rejects.toThrow('编码');
    await expect(extractInvoiceFile(new File(['x'], 'image.png'))).rejects.toThrow('XML');
    await expect(
      extractInvoiceFile(
        new File([new Uint8Array(invoiceExtractionLimits.fileBytes + 1)], 'big.xml'),
      ),
    ).rejects.toThrow('10 MB');
  });

  it('creates a normal reconciliation source and exports invoice IDs as XLSX text', () => {
    const record = parseInvoiceXml(invoiceXml(), 'source.xml');
    const source = invoiceRecordsToSource([{ ...record, reviewed: true }]);
    expect(source.rows[0]?.slice(0, 5)).toEqual([
      '00123456789012345678',
      '2026-12-16',
      '甲方科技有限公司',
      1234.5,
      '已人工复核',
    ]);
    const result = createSheetReconcilePlan(
      source,
      {
        sourceLabel: 'bank.csv',
        headers: ['票号', '付款金额'],
        rows: [['00123456789012345678', 1234.5]],
      },
      {
        keyColumns: [{ left: '发票号码', right: '票号' }],
        compareColumns: [{ left: '价税合计', right: '付款金额' }],
        supplementColumns: [],
        trimKeyWhitespace: true,
        ignoreKeyCase: false,
      },
    );
    expect(result.counts.same).toBe(1);
    const output = prepareSheetBatchXlsx(source.headers, source.rows);
    const book = XLSX.read(output.bytes, { type: 'array' });
    expect(book.Sheets[book.SheetNames[0]!]!.A2).toMatchObject({
      t: 's',
      v: '00123456789012345678',
    });
    expect(() => invoiceRecordsToSource([])).toThrow('1–20');
  });
});
