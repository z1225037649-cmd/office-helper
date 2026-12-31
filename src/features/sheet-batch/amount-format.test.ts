import * as XLSX from '@e965/xlsx';
import { DOMParser } from '@xmldom/xmldom';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { previewSheetCleaning } from './cleaning';
import { createSheetBatchPlan } from './consolidate';
import { createSheetBatchExportTable } from './provenance';
import { mapXlsxRangeColumns } from './xlsx-mapping';
import { readXlsxRange, serializeSheetBatchXlsx } from './xlsx';
import { createSheetReconcilePlan, selectReconcileRows } from './reconcile';
import type { SheetBatchSource, SheetNumberFormats } from './types';
import { classifyBankTransactions } from '../sheet-tools/bank-rules';
import { invoiceRecordsToSource } from '../sheet-tools/invoice-extraction';

beforeEach(() => vi.stubGlobal('DOMParser', DOMParser));
afterEach(() => vi.unstubAllGlobals());

function exported(source: SheetBatchSource) {
  const table = createSheetBatchExportTable(createSheetBatchPlan([source]));
  const bytes = serializeSheetBatchXlsx(table.columns, table.rows, {
    numberFormats: table.numberFormats,
  });
  return { bytes, ...table };
}

function imported(bytes: ArrayBuffer, label: string, columns: readonly string[]) {
  const range = readXlsxRange(
    bytes,
    label,
    '合并结果',
    'A1:' + XLSX.utils.encode_cell({ r: 3, c: columns.length - 1 }),
  );
  return mapXlsxRangeColumns(range, range.sourceHeaders);
}

function stored(bytes: ArrayBuffer) {
  return XLSX.read(bytes, { type: 'array', cellNF: true }).Sheets['合并结果']!;
}

function expectAmount(sheet: XLSX.WorkSheet, row: number, column: number, value: number) {
  const cell = sheet[XLSX.utils.encode_cell({ r: row, c: column })]!;
  expect(cell).toMatchObject({ t: 'n', v: value, z: '#,##0.00' });
  expect(XLSX.utils.format_cell(cell)).toBe(
    value.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }),
  );
}

describe('explicit amount formats through financial XLSX stages', () => {
  it('keeps invoice totals, cleaned amounts, classification and both reconciliation sides at two decimals', () => {
    const ids = ['00123456789012345678', '00012345', '00123456789012345679'];
    const amounts = [1234.5, 0, 230.1];
    const invoices = invoiceRecordsToSource(
      ids.map((number, index) => ({
        number,
        date: '2026-12-17',
        seller: '验收公司',
        total: amounts[index]!.toFixed(2),
        sourceFile: 'invoice-' + index + '.xml',
        location: 'XML',
        issues: [],
        reviewed: true,
      })),
    );
    const invoiceFile = exported(invoices);
    amounts.forEach((amount, index) =>
      expectAmount(stored(invoiceFile.bytes), index + 1, 3, amount),
    );
    const right = imported(invoiceFile.bytes, 'invoices.xlsx', invoiceFile.columns);

    const input: SheetBatchSource = {
      sourceLabel: 'bank.csv',
      headers: ['摘要', '发票号码', '收支', '自定义金额列', '普通指标'],
      rows: ids.map((id, index) => [
        '客户回款',
        id,
        '收入',
        amounts[index]!.toFixed(2),
        12 + index,
      ]),
    };
    const clean = previewSheetCleaning(createSheetBatchPlan([input]), [], {
      自定义金额列: 'amount',
    });
    const cleanFile = exported({ ...input, rows: clean.rows, numberFormats: clean.numberFormats });
    const cleanSheet = stored(cleanFile.bytes);
    amounts.forEach((amount, index) => {
      expectAmount(cleanSheet, index + 1, 3, amount);
      expect(cleanSheet['B' + (index + 2)]).toMatchObject({ t: 's', v: ids[index] });
      expect(XLSX.utils.format_cell(cleanSheet['E' + (index + 2)]!)).toBe(String(12 + index));
    });
    const bank = imported(cleanFile.bytes, 'clean.xlsx', cleanFile.columns);
    const classified = classifyBankTransactions(
      createSheetBatchPlan([bank]),
      [
        {
          id: 'income',
          priority: 100,
          field: 'summary',
          mode: 'keyword',
          pattern: '客户回款',
          direction: 'income',
          account: '销售回款',
        },
      ],
      { summary: '摘要', direction: '收支' },
    ).table;
    const classifiedBytes = serializeSheetBatchXlsx(classified.columns, classified.rows, {
      numberFormats: classified.numberFormats,
    });
    const left = imported(classifiedBytes, 'classified.xlsx', classified.columns);
    const recon = createSheetReconcilePlan(left, right, {
      keyColumns: [{ left: '发票号码', right: '发票号码' }],
      compareColumns: [{ left: '自定义金额列', right: '价税合计' }],
      supplementColumns: [],
      trimKeyWhitespace: true,
      ignoreKeyCase: false,
    });
    expect(recon.counts.same).toBe(3);
    const result = stored(
      serializeSheetBatchXlsx(recon.outputColumns, recon.rows, {
        numberFormats: recon.numberFormats,
      }),
    );
    const leftAmount = recon.outputColumns.indexOf('左侧 · 自定义金额列');
    const rightAmount = recon.outputColumns.indexOf('右侧 · 价税合计');
    expect(leftAmount).toBeGreaterThan(0);
    expect(rightAmount).toBeGreaterThan(leftAmount);
    amounts.forEach((amount, index) => {
      expectAmount(result, index + 1, leftAmount, amount);
      expectAmount(result, index + 1, rightAmount, amount);
      const countColumn = recon.outputColumns.indexOf('左侧 · 普通指标');
      expect(
        XLSX.utils.format_cell(result[XLSX.utils.encode_cell({ r: index + 1, c: countColumn })]!),
      ).toBe(String(12 + index));
    });
  });

  it('treats formatting existing numeric amounts as a confirmable, idempotent change', () => {
    const source: SheetBatchSource = {
      sourceLabel: 'numeric.csv',
      headers: ['总价', '次数'],
      rows: [
        [12, 12],
        [0, 0],
      ],
    };
    const first = previewSheetCleaning(createSheetBatchPlan([source]), [], { 总价: 'amount' });
    expect(first.rows).toEqual(source.rows);
    expect(first.changes.map((change) => change.columnName)).toEqual(['总价', '总价']);
    expect(first.numberFormats).toEqual([['#,##0.00'], ['#,##0.00']]);
    const second = previewSheetCleaning(
      createSheetBatchPlan([{ ...source, numberFormats: first.numberFormats }]),
      [],
      { 总价: 'amount' },
    );
    expect(second.changes).toEqual([]);
  });

  it('aligns row formats for left-only, right-only and duplicated keys without formatting missing values', () => {
    const left: SheetBatchSource = {
      sourceLabel: 'left',
      headers: ['id', 'price', 'ordinary'],
      rows: [
        ['L', 12, 12],
        ['DUP', 1, 1],
        ['DUP', 2, 2],
      ],
      numberFormats: [
        [undefined, '0.00'],
        [undefined, '#,##0.00'],
        [undefined, '0.00'],
      ],
    };
    const right: SheetBatchSource = {
      sourceLabel: 'right',
      headers: ['total', 'id'],
      rows: [[99, 'R']],
      numberFormats: [['#,##0.00']],
    };
    const recon = createSheetReconcilePlan(left, right, {
      keyColumns: [{ left: 'id', right: 'id' }],
      compareColumns: [{ left: 'price', right: 'total' }],
      supplementColumns: [],
      trimKeyWhitespace: true,
      ignoreKeyCase: false,
    });
    expect(recon.counts).toMatchObject({ leftOnly: 1, rightOnly: 1, leftAmbiguous: 2 });
    const sheet = stored(
      serializeSheetBatchXlsx(recon.outputColumns, recon.rows, {
        numberFormats: recon.numberFormats,
      }),
    );
    expect(XLSX.utils.format_cell(sheet.D2!)).toBe('12.00');
    expect(XLSX.utils.format_cell(sheet.D3!)).toBe('1.00');
    expect(XLSX.utils.format_cell(sheet.D4!)).toBe('2.00');
    expect(sheet.D5).toBeUndefined();
    const rightAmount = recon.outputColumns.indexOf('右侧 · total');
    expectAmount(sheet, 4, rightAmount, 99);
    expect(XLSX.utils.format_cell(sheet.E2!)).toBe('12');
  });

  it('does not infer money from names, format text IDs, or spread a format to other source rows', () => {
    const sources: SheetBatchSource[] = [
      {
        sourceLabel: 'one',
        headers: ['金额', 'id'],
        rows: [[12, '00012345']],
        numberFormats: [['0.00']],
      },
      { sourceLabel: 'two', headers: ['id', '金额'], rows: [['00123456789012345678', 12]] },
    ];
    const table = createSheetBatchExportTable(createSheetBatchPlan(sources));
    const sheet = stored(
      serializeSheetBatchXlsx(table.columns, table.rows, { numberFormats: table.numberFormats }),
    );
    expect(XLSX.utils.format_cell(sheet.A2!)).toBe('12.00');
    expect(XLSX.utils.format_cell(sheet.A3!)).toBe('12');
    expect(sheet.B2).toMatchObject({ t: 's', v: '00012345' });
    expect(sheet.B3).toMatchObject({ t: 's', v: '00123456789012345678' });
    const textWithFormat = stored(
      serializeSheetBatchXlsx(['编号'], [['00012345']], { numberFormats: [['#,##0.00']] }),
    );
    expect(textWithFormat.A2).toMatchObject({ t: 's', v: '00012345' });
    expect(XLSX.utils.format_cell(textWithFormat.A2!)).toBe('00012345');
  });

  it('keeps supported formats through explicit header mappings and ignores unrelated formats', () => {
    const sheet = XLSX.utils.aoa_to_sheet([
      ['A', 'B', 'C', 'D', 'E', 'F'],
      [12, 12, 12, 12, -12, 12],
    ]);
    sheet.A2!.z = '0.00';
    sheet.B2!.z = '#,##0.00';
    sheet.C2!.z = '0.00%';
    sheet.D2!.z = '0.000';
    sheet.E2!.z = '#,##0.00;(#,##0.00)';
    sheet.F2!.z = '"¥"#,##0.00';
    const book = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(book, sheet, 'Data');
    const preview = readXlsxRange(
      XLSX.write(book, { type: 'array', bookType: 'xlsx' }),
      'source.xlsx',
      'Data',
      'A1:F2',
    );
    const mapped = mapXlsxRangeColumns(preview, [
      '任意甲',
      '任意乙',
      '比率',
      '指标',
      '盈亏',
      '人民币',
    ]);
    expect(mapped.numberFormats).toEqual([
      ['0.00', '#,##0.00', undefined, undefined, '#,##0.00;(#,##0.00)', '"¥"#,##0.00'],
    ]);
    const result = stored(exported(mapped).bytes);
    expect(XLSX.utils.format_cell(result.A2!)).toBe('12.00');
    expect(XLSX.utils.format_cell(result.B2!)).toBe('12.00');
    expect(XLSX.utils.format_cell(result.C2!)).toBe('12');
    expect(XLSX.utils.format_cell(result.D2!)).toBe('12');
    expect(XLSX.utils.format_cell(result.E2!)).toBe('(12.00)');
    expect(XLSX.utils.format_cell(result.F2!)).toBe('¥12.00');
    expect(() =>
      serializeSheetBatchXlsx(['Value'], [[12]], {
        numberFormats: [['0.000']] as unknown as SheetNumberFormats,
      }),
    ).toThrow('两位小数');
  });
});
it('筛出未匹配项导出后人民币及负数括号格式不串行、不转为文本', () => {
  const left: SheetBatchSource = {
    sourceLabel: '银行',
    headers: ['编号', '金额'],
    rows: [
      ['A', 10],
      ['L', 1234],
      ['B', 0],
    ],
    numberFormats: [
      [undefined, '0.00'],
      [undefined, '"¥"#,##0.00'],
      [undefined, '0.00'],
    ],
  };
  const right: SheetBatchSource = {
    sourceLabel: '台账',
    headers: ['金额', '编号'],
    rows: [
      [10, 'A'],
      [-1234.5, 'R'],
      [0, 'B'],
    ],
    numberFormats: [['0.00'], ['#,##0.00;(#,##0.00)'], ['0.00']],
  };
  const plan = createSheetReconcilePlan(left, right, {
    keyColumns: [{ left: '编号', right: '编号' }],
    compareColumns: [{ left: '金额', right: '金额' }],
    trimKeyWhitespace: true,
    ignoreKeyCase: false,
    supplementColumns: [],
  });
  const selected = selectReconcileRows(plan, 'unmatched');
  const sheet = stored(
    serializeSheetBatchXlsx(plan.outputColumns, selected.rows, {
      numberFormats: selected.numberFormats,
    }),
  );
  const address = (row: number, side: string) =>
    XLSX.utils.encode_cell({ r: row, c: plan.outputColumns.indexOf(side + ' · 金额') });
  const currency = sheet[address(1, '左侧')]!;
  const negative = sheet[address(2, '右侧')]!;
  expect(currency).toMatchObject({ v: 1234, t: 'n', z: '"¥"#,##0.00' });
  expect(negative).toMatchObject({ v: -1234.5, t: 'n', z: '#,##0.00;(#,##0.00)' });
  expect(XLSX.utils.format_cell(currency)).toBe('¥1,234.00');
  expect(XLSX.utils.format_cell(negative)).toBe('(1,234.50)');
  expect(sheet[address(2, '左侧')]).toBeUndefined();
  expect(sheet[address(1, '右侧')]).toBeUndefined();
});
