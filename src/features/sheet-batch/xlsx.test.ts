import * as XLSX from '@e965/xlsx';
import { describe, expect, it } from 'vitest';
import {
  analyzeSheetNormalization,
  createSheetBatchExportTable,
  createSheetBatchPlan,
  inspectXlsxWorkbook,
  mapXlsxRangeColumns,
  readXlsxRange,
  serializeSheetBatchXlsx,
} from './index';

function createWorkbookBytes(): ArrayBuffer {
  const workbook = XLSX.utils.book_new();
  const data = XLSX.utils.aoa_to_sheet(
    [
      ['Name', 'ID', 'Count', 'Active', 'Created', 'Formula'],
      [' Ada ', '00042', 0, true, new Date('2024-02-29T12:34:56.000Z'), null],
      ['Lin', '00043', 4.5, false, new Date('2024-03-01T00:00:00.000Z'), null],
    ],
    { cellDates: true, UTC: true },
  );
  data.F2 = { t: 'n', f: 'C2+1', v: 1 };
  const second = XLSX.utils.aoa_to_sheet([
    ['Code', 'Value'],
    ['A', 10],
  ]);
  XLSX.utils.book_append_sheet(workbook, data, 'Data');
  XLSX.utils.book_append_sheet(workbook, second, 'Other');
  return XLSX.write(workbook, { bookType: 'xlsx', type: 'array' }) as ArrayBuffer;
}

function createWorkbookBytesWithErrorCell(formula?: string): ArrayBuffer {
  const workbook = XLSX.utils.book_new();
  const data = XLSX.utils.aoa_to_sheet([
    ['Name', 'Value'],
    ['Ada', null],
  ]);
  data.B2 = { t: 'e', v: 7, ...(formula ? { f: formula } : {}) };
  XLSX.utils.book_append_sheet(workbook, data, 'Data');
  return XLSX.write(workbook, { bookType: 'xlsx', type: 'array' }) as ArrayBuffer;
}

describe('XLSX workbook inspection and range import', () => {
  it('lists worksheets and reads a selected range with typed values and source rows', () => {
    const bytes = createWorkbookBytes();

    expect(inspectXlsxWorkbook(bytes, 'source.xlsx')).toEqual([
      { name: 'Data', usedRange: 'A1:F3' },
      { name: 'Other', usedRange: 'A1:B2' },
    ]);
    expect(readXlsxRange(bytes, 'source.xlsx', 'Data', '$a$1:$f$3')).toEqual({
      sourceLabel: 'source.xlsx · Data!A1:F3',
      sourceHeaders: ['Name', 'ID', 'Count', 'Active', 'Created', 'Formula'],
      rows: [
        [' Ada ', '00042', 0, true, new Date('2024-02-29T12:34:56.000Z'), '=C2+1'],
        ['Lin', '00043', 4.5, false, new Date('2024-03-01T00:00:00.000Z'), undefined],
      ],
      provenance: {
        sourceFile: 'source.xlsx',
        sheetName: 'Data',
        selectedRange: 'A1:F3',
        firstDataRow: 2,
      },
    });
  });

  it('round-trips XLSX output with native value types and formula-like text preserved as text', () => {
    const date = new Date('2026-11-28T07:08:09.000Z');
    const bytes = serializeSheetBatchXlsx(
      ['ID', 'Amount', 'Enabled', 'Created', 'Note'],
      [['00042', 0, false, date, '=1+1']],
    );

    expect(readXlsxRange(bytes, 'output.xlsx', '合并结果', 'A1:E2')).toMatchObject({
      sourceHeaders: ['ID', 'Amount', 'Enabled', 'Created', 'Note'],
      rows: [['00042', 0, false, date, '=1+1']],
    });
    const stored = XLSX.read(bytes, { type: 'array', cellDates: true, cellFormula: true }).Sheets[
      '合并结果'
    ]!;
    expect(stored.A2).toMatchObject({ t: 's', v: '00042' });
    expect(stored.B2).toMatchObject({ t: 'n', v: 0 });
    expect(stored.C2).toMatchObject({ t: 'b', v: false });
    expect(stored.D2).toMatchObject({ t: 'd', v: date });
    expect(stored.E2).toMatchObject({ t: 's', v: '=1+1' });
    expect(stored.E2?.f).toBeUndefined();
  });

  it.each([
    ['2026-11-28T07:08:09.000Z', '2026-11-28 07:08:09', 'yyyy-mm-dd hh:mm:ss'],
    ['2024-03-01T00:00:00.000Z', '2024-03-01 00:00:00', 'yyyy-mm-dd hh:mm:ss'],
    ['2024-02-29T12:34:56.007Z', '2024-02-29 12:34:56.007', 'yyyy-mm-dd hh:mm:ss.000'],
    ['2024-02-29T23:59:59.999Z', '2024-02-29 23:59:59.999', 'yyyy-mm-dd hh:mm:ss.000'],
  ])(
    'exports the full date-time display for %s without changing its value',
    (iso, display, format) => {
      const date = new Date(iso);
      const bytes = serializeSheetBatchXlsx(['Created'], [[date]]);
      const stored = XLSX.read(bytes, {
        type: 'array',
        cellDates: true,
        cellNF: true,
        UTC: true,
      }).Sheets['合并结果']!;

      expect(stored.A2).toMatchObject({ t: 'd', v: date, z: format, w: display });
      expect(readXlsxRange(bytes, 'output.xlsx', '合并结果', 'A1:A2').rows).toEqual([[date]]);
    },
  );

  it('keeps non-A1 worksheet addresses through mapping, analysis, and export provenance', () => {
    const workbook = XLSX.utils.book_new();
    const sheet: XLSX.WorkSheet = {};
    XLSX.utils.sheet_add_aoa(
      sheet,
      [
        ['Name', 'ID', 'Amount'],
        [' Ada ', '00042', 0],
        ['Lin', '00043', false],
      ],
      { origin: 'B3' },
    );
    XLSX.utils.book_append_sheet(workbook, sheet, "O'Brien Data");
    const bytes = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' }) as ArrayBuffer;
    const source = mapXlsxRangeColumns(
      readXlsxRange(bytes, 'offset.xlsx', "O'Brien Data", '$b$3:$d$5'),
      ['Customer', 'ID', 'Amount'],
    );
    const plan = createSheetBatchPlan([source]);
    const table = createSheetBatchExportTable(plan);

    expect(plan.columns).toEqual(['Customer', 'ID', 'Amount']);
    expect(plan.rows.map(({ values }) => values)).toEqual([
      [' Ada ', '00042', 0],
      ['Lin', '00043', false],
    ]);
    expect(analyzeSheetNormalization([source]).findings).toEqual(
      expect.arrayContaining([
        expect.objectContaining({ columnName: 'Customer', sourceAddress: "'O''Brien Data'!B4" }),
      ]),
    );
    expect(table.rows.map((row) => row.slice(-4))).toEqual([
      ['offset.xlsx', "O'Brien Data", 'B3:D5', 4],
      ['offset.xlsx', "O'Brien Data", 'B3:D5', 5],
    ]);
  });

  it('reads another worksheet and enforces explicit, unambiguous column mappings', () => {
    const bytes = createWorkbookBytes();
    const preview = readXlsxRange(bytes, 'source.xlsx', 'Other', 'A1:B2');

    expect(mapXlsxRangeColumns(preview, ['Item', 'Amount'])).toMatchObject({
      headers: ['Item', 'Amount'],
      rows: [['A', 10]],
      provenance: {
        sourceFile: 'source.xlsx',
        sheetName: 'Other',
        selectedRange: 'A1:B2',
        firstDataRow: 2,
      },
    });
    expect(() => mapXlsxRangeColumns(preview, ['Item', ' Item '])).toThrow('重复');
    expect(() => mapXlsxRangeColumns(preview, ['Item'])).toThrow('每个来源列');
    expect(() => readXlsxRange(bytes, 'source.xlsx', 'Missing', 'A1:B2')).toThrow('没有名为');
  });

  it.each([undefined, '1/0'])('rejects Excel error cells with their source address', (formula) => {
    const bytes = createWorkbookBytesWithErrorCell(formula);

    expect(() => readXlsxRange(bytes, 'errors.xlsx', 'Data', 'A1:B2')).toThrow(
      '文件“errors.xlsx · Data!A1:B2”单元格 B2 含 Excel 错误值，无法安全导入',
    );
  });

  it('rejects text, damaged ZIPs, and other workbook formats mislabeled as XLSX', () => {
    const text = new TextEncoder().encode('Name,Amount\nAda,1').buffer;
    expect(() => inspectXlsxWorkbook(text, 'mislabelled.xlsx')).toThrow('不是有效的 XLSX');
    expect(() => readXlsxRange(text, 'mislabelled.xlsx', 'Sheet1', 'A1:B2')).toThrow(
      '不是有效的 XLSX',
    );
    expect(() =>
      inspectXlsxWorkbook(new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0]).buffer, 'broken.xlsx'),
    ).toThrow('文件可能已损坏');

    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet([['Name'], ['Ada']]), 'Data');
    for (const bookType of ['xlsb', 'ods'] as const) {
      const bytes = XLSX.write(workbook, { bookType, type: 'array' }) as ArrayBuffer;
      expect(() => inspectXlsxWorkbook(bytes, `${bookType}.xlsx`)).toThrow('不是有效的 XLSX');
    }
  });

  it('rejects invalid ranges, missing headers, and ranges over configured limits', () => {
    const bytes = createWorkbookBytes();

    expect(() => readXlsxRange(bytes, 'source.xlsx', 'Data', 'A1')).toThrow('矩形范围');
    expect(() => readXlsxRange(bytes, 'source.xlsx', 'Data', 'B2:A1')).toThrow('范围格式无效');
    expect(() =>
      readXlsxRange(bytes, 'source.xlsx', 'Data', 'A1:B2', { maximumColumns: 1 }),
    ).toThrow('超过 1 列');
    expect(() => readXlsxRange(bytes, 'source.xlsx', 'Data', 'A1:B3', { maximumRows: 1 })).toThrow(
      '超过 1 条数据记录',
    );
    expect(() => readXlsxRange(bytes, 'source.xlsx', 'Data', 'A1:B2', { maximumCells: 3 })).toThrow(
      '超过 3 个单元格',
    );
    expect(() => inspectXlsxWorkbook(bytes, 'large.xlsx', { maximumBytes: 1 })).toThrow(
      '超过 1 字节',
    );
    expect(() =>
      readXlsxRange(bytes, 'source.xlsx', 'Data', 'A1:B2', { maximumCells: Number.NaN }),
    ).toThrow('正安全整数');

    const blankHeader = XLSX.utils.book_new();
    const sheet = XLSX.utils.aoa_to_sheet([
      ['Name', null],
      ['Ada', 1],
    ]);
    XLSX.utils.book_append_sheet(blankHeader, sheet, 'Data');
    const blankHeaderBytes = XLSX.write(blankHeader, {
      bookType: 'xlsx',
      type: 'array',
    }) as ArrayBuffer;
    expect(() => readXlsxRange(blankHeaderBytes, 'blank.xlsx', 'Data', 'A1:B2')).toThrow(
      '没有表头',
    );
  });
});
