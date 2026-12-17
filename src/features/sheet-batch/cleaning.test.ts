import { describe, expect, it } from 'vitest';
import {
  createSheetBatchExportTable,
  createSheetBatchPlan,
  previewSheetCleaning,
  serializeSheetCleaningChangeLog,
  serializeSheetCleaningCsv,
} from './index';
import type { SheetBatchSource } from './index';

describe('confirmed sheet cleaning output', () => {
  it('keeps the original rows and reports no changes when no rule is selected', () => {
    const plan = createSheetBatchPlan([
      {
        sourceLabel: 'input.csv',
        headers: ['Name', 'Note'],
        rows: [
          [' Ada ', ''],
          ['Lin', '   '],
        ],
      },
    ]);

    const preview = previewSheetCleaning(plan, []);

    expect(preview.rows).toEqual([
      [' Ada ', ''],
      ['Lin', '   '],
    ]);
    expect(preview.changes).toEqual([]);
  });

  it('creates an immutable preview and tracks original XLSX row and source values', () => {
    const source: SheetBatchSource = {
      sourceLabel: 'book.xlsx · Data!A1:B4',
      headers: ['Name', '来源文件'],
      rows: [
        ['  Ada  ', 'old.csv'],
        ['   ', 'book.xlsx'],
        [null, false],
      ],
      provenance: {
        sourceFile: 'book.xlsx',
        sheetName: 'Data',
        selectedRange: 'A1:B4',
        firstDataRow: 2,
      },
    };
    const before = structuredClone(source);
    const plan = createSheetBatchPlan([source]);

    const preview = previewSheetCleaning(plan, ['trim-text-whitespace', 'blank-text-to-empty']);

    expect(preview.rows).toEqual([
      ['Ada', 'old.csv'],
      ['', 'book.xlsx'],
      [null, false],
    ]);
    expect(preview.changes).toEqual([
      expect.objectContaining({
        sourceFile: 'book.xlsx',
        sheetName: 'Data',
        selectedRange: 'A1:B4',
        originalRecordNumber: 2,
        columnName: 'Name',
        oldValue: '  Ada  ',
        newValue: 'Ada',
        rule: 'trim-text-whitespace',
      }),
      expect.objectContaining({
        originalRecordNumber: 3,
        oldValue: '   ',
        newValue: '',
        rule: 'blank-text-to-empty',
      }),
    ]);
    expect(source).toEqual(before);
    expect(plan.rows[0]?.values).toEqual(['  Ada  ', 'old.csv']);
  });

  it('allocates unique provenance column names and serializes results and full change logs', () => {
    const plan = createSheetBatchPlan([
      {
        sourceLabel: 'book.xlsx · Data!A1:B3',
        headers: ['Name', '来源文件'],
        rows: [
          [' Ada ', 'book.xlsx'],
          ['Lin', '=1+1'],
        ],
        provenance: {
          sourceFile: 'book.xlsx',
          sheetName: 'Data',
          selectedRange: 'A1:B3',
          firstDataRow: 2,
        },
      },
    ]);
    const preview = previewSheetCleaning(plan, ['trim-text-whitespace']);
    const exportTable = createSheetBatchExportTable(plan);

    expect(exportTable.columns).toEqual([
      'Name',
      '来源文件',
      '来源文件（工具生成）',
      '来源工作表',
      '来源范围',
      '原始记录号',
    ]);
    expect(serializeSheetCleaningCsv(plan, preview)).toBe(
      '\uFEFFName,来源文件,来源文件（工具生成）,来源工作表,来源范围,原始记录号\r\n' +
        'Ada,book.xlsx,book.xlsx,Data,A1:B3,2\r\n' +
        'Lin,=1+1,book.xlsx,Data,A1:B3,3\r\n',
    );
    expect(serializeSheetCleaningChangeLog(preview)).toBe(
      '\uFEFF来源文件,来源工作表,来源范围,原始记录号,列名,原值,新值,规则\r\n' +
        'book.xlsx,Data,A1:B3,2,Name, Ada ,Ada,去除文本首尾空格\r\n',
    );
  });
});
