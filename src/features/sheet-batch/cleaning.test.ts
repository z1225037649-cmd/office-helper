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
  it('converts only explicitly selected financial columns with a per-cell provenance audit', () => {
    const source: SheetBatchSource = {
      sourceLabel: 'finance.xlsx · A3:E5',
      headers: ['金额', '日期', '编号', '未选金额', '安全数值编号'],
      rows: [[' ￥ 1,234.50 ', '2024年2月29日', '00123456789012345678', '￥99.00', 12345]],
      provenance: {
        sourceFile: 'finance.xlsx',
        sheetName: '流水',
        selectedRange: 'A3:E5',
        firstDataRow: 4,
      },
    };
    const before = structuredClone(source);
    const preview = previewSheetCleaning(createSheetBatchPlan([source]), [], {
      金额: 'amount',
      日期: 'date',
      编号: 'identifier',
      安全数值编号: 'identifier',
    });
    expect(preview.rows[0]).toEqual([
      1234.5,
      '2024-02-29',
      '00123456789012345678',
      '￥99.00',
      '12345',
    ]);
    expect(preview.issues).toEqual([]);
    expect(preview.changes.map(({ columnName, rule }) => [columnName, rule])).toEqual([
      ['金额', 'normalize-amount'],
      ['日期', 'normalize-date'],
      ['安全数值编号', 'identifier-as-text'],
    ]);
    expect(
      preview.changes.every(
        (change) =>
          change.sourceFile === 'finance.xlsx' &&
          change.originalRecordNumber === 4 &&
          change.sheetName === '流水',
      ),
    ).toBe(true);
    expect(source).toEqual(before);
  });

  it('preserves original invalid values and long identifier text even when trim is selected', () => {
    const plan = createSheetBatchPlan([
      {
        sourceLabel: 'bank.csv',
        headers: ['金额', '日期', '编号', '已损失精度'],
        rows: [[' 01.25 ', ' 2025-02-29 ', ' 00123456789012345678 ', 12345678901234567890]],
      },
    ]);
    const preview = previewSheetCleaning(plan, ['trim-text-whitespace'], {
      金额: 'amount',
      日期: 'date',
      编号: 'identifier',
      已损失精度: 'identifier',
    });
    expect(preview.rows[0]?.slice(0, 3)).toEqual([
      ' 01.25 ',
      ' 2025-02-29 ',
      ' 00123456789012345678 ',
    ]);
    expect(typeof preview.rows[0]?.[3]).toBe('string');
    expect(preview.issues).toHaveLength(3);
    expect(preview.issues[2]?.message).toContain('无法恢复');
    expect(preview.changes).toHaveLength(1);
  });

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

  it('applies only the selected trim rule and leaves non-text values unchanged', () => {
    const plan = createSheetBatchPlan([
      {
        sourceLabel: 'input.csv',
        headers: ['Value'],
        rows: [['  Ada  '], ['  '], ['Lin\t'], ['Plain'], [null], [false]],
      },
    ]);

    const preview = previewSheetCleaning(plan, ['trim-text-whitespace']);

    expect(preview.rows).toEqual([['Ada'], [''], ['Lin'], ['Plain'], [null], [false]]);
    expect(preview.changes).toEqual([
      expect.objectContaining({
        oldValue: '  Ada  ',
        newValue: 'Ada',
        rule: 'trim-text-whitespace',
      }),
      expect.objectContaining({
        oldValue: '  ',
        newValue: '',
        rule: 'trim-text-whitespace',
      }),
      expect.objectContaining({
        oldValue: 'Lin\t',
        newValue: 'Lin',
        rule: 'trim-text-whitespace',
      }),
    ]);
  });

  it('applies only the selected blank-text rule and preserves other surrounding whitespace', () => {
    const plan = createSheetBatchPlan([
      {
        sourceLabel: 'input.csv',
        headers: ['Value'],
        rows: [['  Ada  '], ['  '], ['Plain'], [''], [null], [false]],
      },
    ]);

    const preview = previewSheetCleaning(plan, ['blank-text-to-empty']);

    expect(preview.rows).toEqual([['  Ada  '], [''], ['Plain'], [''], [null], [false]]);
    expect(preview.changes).toEqual([
      expect.objectContaining({
        oldValue: '  ',
        newValue: '',
        rule: 'blank-text-to-empty',
      }),
    ]);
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

  it('preserves reserved business columns and continues suffixing occupied provenance names', () => {
    const plan = createSheetBatchPlan([
      {
        sourceLabel: 'reserved-columns.csv · Data!A1:D2',
        headers: ['编号', '来源文件', '原始记录号', '来源文件（工具生成）'],
        rows: [['001', '用户提供的来源文件', '业务记录号', '用户提供的工具后缀字段']],
        provenance: {
          sourceFile: 'reserved-columns.csv',
          sheetName: 'Data',
          selectedRange: 'A1:D2',
          firstDataRow: 2,
        },
      },
    ]);
    const preview = previewSheetCleaning(plan, []);

    expect(createSheetBatchExportTable(plan)).toEqual({
      columns: [
        '编号',
        '来源文件',
        '原始记录号',
        '来源文件（工具生成）',
        '来源文件（工具生成 2）',
        '来源工作表',
        '来源范围',
        '原始记录号（工具生成）',
      ],
      rows: [
        [
          '001',
          '用户提供的来源文件',
          '业务记录号',
          '用户提供的工具后缀字段',
          'reserved-columns.csv',
          'Data',
          'A1:D2',
          2,
        ],
      ],
      source: {
        sourceLabel: 'merged.csv',
        headers: [
          '编号',
          '来源文件',
          '原始记录号',
          '来源文件（工具生成）',
          '来源文件（工具生成 2）',
          '来源工作表',
          '来源范围',
          '原始记录号（工具生成）',
        ],
        rows: [
          [
            '001',
            '用户提供的来源文件',
            '业务记录号',
            '用户提供的工具后缀字段',
            'reserved-columns.csv',
            'Data',
            'A1:D2',
            2,
          ],
        ],
      },
    });
    expect(serializeSheetCleaningCsv(plan, preview)).toBe(
      '\uFEFF编号,来源文件,原始记录号,来源文件（工具生成）,来源文件（工具生成 2）,来源工作表,来源范围,原始记录号（工具生成）\r\n' +
        '001,用户提供的来源文件,业务记录号,用户提供的工具后缀字段,reserved-columns.csv,Data,A1:D2,2\r\n',
    );
  });
});
