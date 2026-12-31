import { SheetReconcileTool } from './SheetReconcileTool';
import * as XLSX from '@e965/xlsx';
import { DOMParser } from '@xmldom/xmldom';
import { parseHTML } from 'linkedom';
import { act, createElement } from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createSheetBatchPlan } from '../features/sheet-batch/consolidate';
import type { SheetBatchSource } from '../features/sheet-batch/types';
import { BankRulesTool } from './BankRulesTool';
import { InvoiceImportTool } from './InvoiceImportTool';
import { SheetBatchTool } from './SheetBatchTool';

const downloads = vi.hoisted(() => ({
  downloadFile: vi.fn(),
  backupFiles: vi.fn(),
  rememberFile: vi.fn(),
}));
vi.mock('../services/local-files', () => downloads);
const xml =
  '<Invoice><InvoiceNo>00123456789012345678</InvoiceNo><InvoiceDate>2026-12-16</InvoiceDate><SellerName>甲公司</SellerName><TaxInclusiveAmount>1234.50</TaxInclusiveAmount></Invoice>';
const rules = [
  {
    id: 'salary',
    priority: 100,
    field: 'summary',
    mode: 'keyword',
    pattern: '工资',
    direction: 'income',
    account: '应付职工薪酬',
  },
];

describe('financial tools confirmed workflows', () => {
  let root: Root;
  const saved = new Map<string, string>();
  beforeEach(() => {
    const window = parseHTML('<html><head></head><body><main></main></body></html>');
    vi.stubGlobal('window', window);
    vi.stubGlobal('document', window.document);
    vi.stubGlobal('DOMParser', DOMParser);
    vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
    saved.clear();
    vi.stubGlobal('localStorage', {
      getItem: (key: string) => saved.get(key) ?? null,
      setItem: (key: string, value: string) => saved.set(key, value),
    });
    downloads.downloadFile.mockClear();
    downloads.backupFiles.mockClear();
    root = createRoot(document.querySelector('main')!);
  });
  afterEach(() => {
    act(() => root.unmount());
    vi.unstubAllGlobals();
  });

  function button(text: string): HTMLButtonElement {
    const result = Array.from(document.querySelectorAll('button')).find(
      (candidate) => candidate.textContent?.trim() === text,
    );
    expect(result, text).toBeDefined();
    return result!;
  }
  async function choose(label: string, ...files: File[]) {
    const input = document.querySelector<HTMLInputElement>('input[aria-label="' + label + '"]')!;
    expect(input).not.toBeNull();
    Object.defineProperty(input, 'files', { configurable: true, value: files });
    await act(async () => {
      input.dispatchEvent(new window.Event('change', { bubbles: true }));
    });
  }
  function select(label: string, value: string) {
    const input = document.querySelector<HTMLSelectElement>('select[aria-label="' + label + '"]')!;
    expect(input).not.toBeNull();
    const option = Array.from(input.options).find((candidate) => candidate.value === value)!;
    option.selected = true;
    act(() => {
      input.dispatchEvent(new window.Event('change', { bubbles: true }));
    });
  }
  function check(label: string) {
    const input = document.querySelector<HTMLInputElement>('input[aria-label="' + label + '"]')!;
    input.checked = true;
    act(() => {
      input.click();
    });
  }

  it('按所选范围分页预览并下载所有未匹配行，变更来源后撤销下载', async () => {
    const left: SheetBatchSource = {
      sourceLabel: '报销',
      headers: ['编号', '金额'],
      rows: Array.from({ length: 11 }, (_, index) => ['单据' + index, index]),
      provenance: {
        sourceFile: '报销.xlsx',
        sheetName: '一月',
        firstDataRow: 6,
        selectedRange: 'B5:C16',
      },
    };
    const right: SheetBatchSource = {
      sourceLabel: '银行',
      headers: ['编号', '金额'],
      rows: [
        ['单据0', 0],
        ['单据1', 100],
      ],
      provenance: { sourceFile: '银行.xlsx', sheetName: '流水', firstDataRow: 2 },
    };
    const render = (other: SheetBatchSource) =>
      act(() =>
        root.render(createElement(SheetReconcileTool, { sources: [left, other], busy: false })),
      );
    render(right);
    for (const [label, value] of [
      ['选择关键字段', '编号'],
      ['选择需要比对的字段', '金额'],
    ] as const) {
      const picker = document.querySelector<HTMLSelectElement>(
        'section[aria-label="' + label + '"] select',
      )!;
      picker.querySelector<HTMLOptionElement>('option[value="' + value + '"]')!.selected = true;
      act(() => picker.dispatchEvent(new window.Event('change', { bubbles: true })));
    }
    act(() => button('生成对账结果').click());
    select('预览和导出范围', 'unmatched');
    expect(document.querySelectorAll('tbody tr')).toHaveLength(8);
    expect(document.querySelector('tbody')?.textContent).not.toContain('单据0');
    act(() => button('下一页').click());
    expect(document.querySelectorAll('tbody tr')).toHaveLength(1);
    expect(document.querySelector('tbody')?.textContent).toContain('单据10');
    await act(async () => {
      button('下载未匹配待核对清单.xlsx').click();
      await vi.waitFor(() => expect(downloads.downloadFile).toHaveBeenCalledOnce());
    });
    const [name, blob] = downloads.downloadFile.mock.calls[0]!;
    expect(name).toBe('未匹配待核对清单.xlsx');
    const sheet = XLSX.read(await blob.arrayBuffer(), { type: 'array' }).Sheets[
      '未匹配待核对清单'
    ]!;
    const records = XLSX.utils.sheet_to_json(sheet);
    expect(records).toHaveLength(9);
    expect(records[0]).toMatchObject({
      左侧工作表: '一月',
      左侧来源文件: '报销.xlsx',
      左侧原始行: 8,
      差异说明: expect.stringContaining('右侧未找到'),
    });
    expect(records.at(-1)).toMatchObject({ 左侧原始行: 16 });
    select('预览和导出范围', 'different');
    expect(document.querySelector('tbody')?.textContent).toContain('单据1');
    expect(document.querySelector('tbody')?.textContent).toContain('金额 ↔ 金额');
    render({ ...right, rows: left.rows });
    expect(document.querySelector('.sheet-reconcile-result')).toBeNull();
  });
  it('requires original-invoice review before adding a source with text ID and numeric amount', async () => {
    const added = vi.fn();
    act(() =>
      root.render(
        createElement(InvoiceImportTool, {
          busy: false,
          remainingFiles: 20,
          remainingBytes: 50 * 1024 * 1024,
          onAddSource: added,
        }),
      ),
    );
    const file = new File([xml], 'invoice.xml');
    await choose('选择 XML、OFD 或 PDF 发票', file);
    expect(
      document.querySelector<HTMLInputElement>('[aria-label="invoice.xml 发票号码"]')?.value,
    ).toBe('00123456789012345678');
    expect(button('确认发票字段并加入批次').disabled).toBe(true);
    check('invoice.xml 已对照原票复核');
    expect(button('确认发票字段并加入批次').disabled).toBe(false);
    act(() => button('确认发票字段并加入批次').click());
    expect(added).toHaveBeenCalledOnce();
    const source: SheetBatchSource = added.mock.calls[0]![0];
    expect(source.rows[0]?.slice(0, 5)).toEqual([
      '00123456789012345678',
      '2026-12-16',
      '甲公司',
      1234.5,
      '已人工复核',
    ]);
    expect(added.mock.calls[0]![1]).toEqual([file]);
    expect(document.querySelector('[aria-label="发票提取字段核对表"]')).toBeNull();
  });

  it('blocks incomplete/ambiguous invoices even if the review checkbox is checked', async () => {
    const added = vi.fn();
    act(() =>
      root.render(
        createElement(InvoiceImportTool, {
          busy: false,
          remainingFiles: 20,
          remainingBytes: 50 * 1024 * 1024,
          onAddSource: added,
        }),
      ),
    );
    await choose(
      '选择 XML、OFD 或 PDF 发票',
      new File(['<Invoice><InvoiceNo>12345678</InvoiceNo></Invoice>'], 'missing.xml'),
    );
    check('missing.xml 已对照原票复核');
    expect(button('确认发票字段并加入批次').disabled).toBe(true);
    expect(document.body.textContent).toContain('缺少价税合计');
    expect(added).not.toHaveBeenCalled();
  });

  it('previews local rule results before explicit XLSX export and invalidates on mapping change', async () => {
    saved.set('office-helper.bank-rules.v1', JSON.stringify(rules));
    const plan = createSheetBatchPlan([
      {
        sourceLabel: 'bank.csv',
        headers: ['摘要', '方向'],
        rows: [
          ['工资', '收入'],
          ['其他', '收入'],
        ],
      },
    ]);
    act(() => root.render(createElement(BankRulesTool, { plan, busy: false })));
    select('摘要列', '摘要');
    select('收支方向列', '方向');
    expect(document.body.textContent).not.toContain('确认分类并下载新 XLSX');
    act(() => button('预览流水分类').click());
    expect(document.body.textContent).toContain('已分类 1 行，规则冲突 0 行，未命中 1 行');
    expect(downloads.downloadFile).not.toHaveBeenCalled();
    await act(async () => {
      button('确认分类并下载新 XLSX').click();
      await vi.waitFor(() => expect(downloads.downloadFile).toHaveBeenCalledOnce());
    });
    expect(downloads.downloadFile).toHaveBeenCalledWith('银行流水-规则分类.xlsx', expect.any(Blob));
    select('摘要列', '方向');
    expect(document.body.textContent).not.toContain('确认分类并下载新 XLSX');
  });

  it('adds reviewed invoices to the existing batch and exposes two-table reconciliation', async () => {
    act(() => root.render(createElement(SheetBatchTool, { busy: false, onClose: vi.fn() })));
    await choose(
      '选择 CSV、TSV 或 XLSX 文件',
      new File(['票号,付款金额\n00123456789012345678,1234.50'], 'bank.csv'),
    );
    await choose('选择 XML、OFD 或 PDF 发票', new File([xml], 'invoice.xml'));
    check('invoice.xml 已对照原票复核');
    act(() => button('确认发票字段并加入批次').click());
    expect(document.querySelector('[aria-label="已加入批次的数据范围"]')?.textContent).toContain(
      '发票提取批次',
    );
    expect(document.body.textContent).toContain('两表对账');
    expect(document.body.textContent).toContain('00123456789012345678');
    expect(downloads.backupFiles).toHaveBeenCalledWith([
      expect.objectContaining({ name: 'invoice.xml' }),
    ]);
  });

  it('uses explicit per-column types for batch cleaning and resets them after batch input changes', async () => {
    act(() => root.render(createElement(SheetBatchTool, { busy: false, onClose: vi.fn() })));
    await choose(
      '选择 CSV、TSV 或 XLSX 文件',
      new File(['金额,编号\n"￥ 1,234.50",00123456789012345678'], 'finance.csv'),
    );
    const section = () => document.querySelector<HTMLElement>('[aria-label="选择清洗规则"]')!;
    expect(section().textContent).toContain('尚未选择清洗规则');
    select('金额 清洗字段类型', 'amount');
    select('编号 清洗字段类型', 'identifier');
    expect(section().textContent).toContain('预览 1 项变化');
    act(() => button('确认清洗并生成下载').click());
    expect(section().textContent).toContain('下载清洗结果 XLSX');
    await choose('选择 CSV、TSV 或 XLSX 文件', new File(['金额,编号\n2,001'], 'extra.csv'));
    expect(section().textContent).toContain('尚未选择清洗规则');
    expect(section().textContent).not.toContain('下载清洗结果 XLSX');
  });
});
