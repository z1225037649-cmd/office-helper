import { describe, expect, it } from 'vitest';
import {
  analyzeSheetNormalization,
  createSheetBatchExportTable,
  createSheetBatchPlan,
  parseDelimitedText,
} from './index';
import type { SheetBatchSource } from './index';

describe('standalone sheet batch preview', () => {
  it('aligns case-sensitive headers and keeps row indexes based on logical records', () => {
    const parsed = parseDelimitedText(
      'Name,name\r\n"first\ncontinued",-2\r\n\r\nlast,',
      'source.csv',
    );
    const plan = createSheetBatchPlan([parsed]);

    expect(plan.columns).toEqual(['Name', 'name']);
    expect(plan.rows).toEqual([
      {
        values: ['first\ncontinued', '-2'],
        sourceLabel: 'source.csv',
        originalRowIndex: 0,
      },
      { values: ['', undefined], sourceLabel: 'source.csv', originalRowIndex: 1 },
      { values: ['last', ''], sourceLabel: 'source.csv', originalRowIndex: 2 },
    ]);
  });

  it('unions exact header names, aligns values, appends rows, and keeps source row provenance', () => {
    const sources: SheetBatchSource[] = [
      {
        sourceLabel: 'January',
        headers: ['Name', 'Amount'],
        rows: [
          ['Ada', 10],
          ['Lin', 20],
        ],
      },
      { sourceLabel: 'February', headers: ['Amount', 'Memo'], rows: [[30, 'paid'], [40]] },
    ];

    expect(createSheetBatchPlan(sources)).toEqual({
      columns: ['Name', 'Amount', 'Memo'],
      sources: [
        { sourceLabel: 'January', rowCount: 2, missingColumns: ['Memo'], extraColumns: [] },
        { sourceLabel: 'February', rowCount: 2, missingColumns: ['Name'], extraColumns: ['Memo'] },
      ],
      rowCountSummary: { sourceCount: 2, inputRowCount: 4, plannedRowCount: 4 },
      rows: [
        { values: ['Ada', 10, undefined], sourceLabel: 'January', originalRowIndex: 0 },
        { values: ['Lin', 20, undefined], sourceLabel: 'January', originalRowIndex: 1 },
        { values: [undefined, 30, 'paid'], sourceLabel: 'February', originalRowIndex: 0 },
        { values: [undefined, 40, undefined], sourceLabel: 'February', originalRowIndex: 1 },
      ],
    });
  });

  it('preserves order, value types, and input data without mutating any source', () => {
    const sources: SheetBatchSource[] = [
      { sourceLabel: 'First', headers: ['value'], rows: [[0], [false], [null], ['']] },
      { sourceLabel: 'Second', headers: ['value'], rows: [['  unchanged  ']] },
    ];
    const before = structuredClone(sources);

    const plan = createSheetBatchPlan(sources);

    expect(plan.rows.map((row) => row.values[0])).toEqual([0, false, null, '', '  unchanged  ']);
    expect(sources).toEqual(before);
  });

  it('rejects ambiguous headers, duplicate source labels, and cells without header names', () => {
    expect(() =>
      createSheetBatchPlan([{ sourceLabel: 'A', headers: ['Name', 'Name'], rows: [] }]),
    ).toThrow('duplicate header');
    expect(() =>
      createSheetBatchPlan([
        { sourceLabel: 'A', headers: ['Name'], rows: [] },
        { sourceLabel: 'A', headers: ['Name'], rows: [] },
      ]),
    ).toThrow('unique');
    expect(() =>
      createSheetBatchPlan([{ sourceLabel: 'A', headers: ['Name'], rows: [['Ada', 10]] }]),
    ).toThrow('more cells than headers');
  });

  it('rejects different batch labels for the same actual XLSX source without changing existing inputs', () => {
    const existing: SheetBatchSource[] = [
      {
        sourceLabel: 'people.xlsx · Data!D5:E7',
        headers: ['Name'],
        rows: [['Ada'], ['Lin']],
        provenance: {
          sourceFile: 'people.xlsx',
          sheetName: 'Data',
          selectedRange: 'D5:E7',
          firstDataRow: 6,
        },
      },
    ];
    const incoming: SheetBatchSource = {
      ...existing[0]!,
      sourceLabel: 'people (2).xlsx · Data!D5:E7',
      rows: [['Bob'], ['Cara']],
    };
    const before = structuredClone({ existing, incoming });
    const previousPlan = createSheetBatchPlan(existing);
    const previousRows = structuredClone(previousPlan.rows);

    expect(() => createSheetBatchPlan([...existing, incoming])).toThrow(
      '实际文件名、工作表和范围相同，无法区分导出来源',
    );
    expect(() => createSheetBatchPlan([...existing, incoming])).toThrow(
      '若为重复导入，请移除重复范围；若为不同的同名文件，请将文件另存为不同文件名后重新选择',
    );
    expect({ existing, incoming }).toEqual(before);
    expect(previousPlan.rows).toEqual(previousRows);
    expect(createSheetBatchPlan(existing)).toEqual(previousPlan);
  });

  it('allows the same XLSX file across different sheets or ranges and preserves export provenance', () => {
    const sources: SheetBatchSource[] = [
      {
        sourceLabel: 'book.xlsx · First!A1:A2',
        headers: ['Name'],
        rows: [['Ada']],
        provenance: {
          sourceFile: 'book.xlsx',
          sheetName: 'First',
          selectedRange: 'A1:A2',
          firstDataRow: 2,
        },
      },
      {
        sourceLabel: 'book.xlsx · Second!A1:A2',
        headers: ['Name'],
        rows: [['Lin']],
        provenance: {
          sourceFile: 'book.xlsx',
          sheetName: 'Second',
          selectedRange: 'A1:A2',
          firstDataRow: 2,
        },
      },
      {
        sourceLabel: 'book.xlsx · First!C4:C5',
        headers: ['Name'],
        rows: [['Bob']],
        provenance: {
          sourceFile: 'book.xlsx',
          sheetName: 'First',
          selectedRange: 'C4:C5',
          firstDataRow: 5,
        },
      },
    ];
    const before = structuredClone(sources);

    const plan = createSheetBatchPlan(sources);

    expect(plan.rowCountSummary).toEqual({ sourceCount: 3, inputRowCount: 3, plannedRowCount: 3 });
    expect(plan.rows.map(({ provenance }) => provenance)).toEqual(
      sources.map(({ provenance }) => provenance),
    );
    const exported = createSheetBatchExportTable(plan);
    expect(exported.columns).toEqual(['Name', '来源文件', '来源工作表', '来源范围', '原始记录号']);
    expect(exported.rows).toEqual([
      ['Ada', 'book.xlsx', 'First', 'A1:A2', 2],
      ['Lin', 'book.xlsx', 'Second', 'A1:A2', 2],
      ['Bob', 'book.xlsx', 'First', 'C4:C5', 5],
    ]);
    expect(sources).toEqual(before);
  });
});

describe('read-only normalization analysis', () => {
  it('reports whitespace, varied blanks, invalid and mixed ISO dates, and mixed value types', () => {
    const sources: SheetBatchSource[] = [
      {
        sourceLabel: 'People',
        headers: ['Name', 'Date', 'Score'],
        rows: [
          [' Ada ', '2024-02-29', 12],
          ['   ', '2024-02-30', '12'],
          [null, 'not a date', 15],
          ['', '2024-03-01', 18],
        ],
      },
    ];
    const before = structuredClone(sources);

    const analysis = analyzeSheetNormalization(sources);

    expect(analysis.findingCount).toBe(analysis.findings.length);
    expect(analysis.findings).toEqual(
      expect.arrayContaining([
        expect.objectContaining({
          kind: 'surrounding-whitespace',
          columnName: 'Name',
          rowIndex: 0,
        }),
        expect.objectContaining({
          kind: 'blank-representation',
          columnName: 'Name',
          rowIndex: null,
          blankRepresentations: ['whitespace-string', 'null', 'empty-string'],
        }),
        expect.objectContaining({
          kind: 'invalid-date-like-value',
          columnName: 'Date',
          rowIndex: 1,
        }),
        expect.objectContaining({
          kind: 'mixed-date-like-values',
          columnName: 'Date',
          rowIndex: null,
        }),
        expect.objectContaining({
          kind: 'mixed-value-types',
          columnName: 'Score',
          observedTypes: ['number', 'text'],
        }),
      ]),
    );
    expect(sources).toEqual(before);
  });

  it('accepts consistent blank values and valid homogeneous ISO dates without findings', () => {
    const sources: SheetBatchSource[] = [
      {
        sourceLabel: 'Dates',
        headers: ['Date', 'Note'],
        rows: [
          ['2024-02-29', null],
          ['2024-03-01', null],
        ],
      },
    ];
    expect(analyzeSheetNormalization(sources)).toEqual({ findings: [], findingCount: 0 });
  });

  it('reports non-finite numbers but never proposes a replacement', () => {
    const result = analyzeSheetNormalization([
      { sourceLabel: 'Values', headers: ['Value'], rows: [[Infinity]] },
    ]);
    expect(result.findings).toEqual([
      expect.objectContaining({ kind: 'non-finite-number', rowIndex: 0 }),
    ]);
    expect(result.findings[0]).not.toHaveProperty('replacementValue');
  });

  it('accepts valid ISO datetime separators consistently in either letter case', () => {
    expect(
      analyzeSheetNormalization([
        {
          sourceLabel: 'dates.csv',
          headers: ['Created'],
          rows: [['2024-02-29T12:34:56Z'], ['2024-02-29t12:34:56z']],
        },
      ]),
    ).toEqual({ findings: [], findingCount: 0 });
  });

  it('reports exact XLSX cell addresses for row and column findings', () => {
    const analysis = analyzeSheetNormalization([
      {
        sourceLabel: 'book.xlsx · Data Sheet!$B$2:$B$4',
        headers: ['Name'],
        rows: [['   '], [null], ['']],
        provenance: {
          sourceFile: 'book.xlsx',
          sheetName: 'Data Sheet',
          selectedRange: '$B$2:$B$4',
          firstDataRow: 3,
        },
      },
    ]);

    expect(analysis.findings).toEqual(
      expect.arrayContaining([
        expect.objectContaining({
          kind: 'surrounding-whitespace',
          rowIndex: 0,
          sourceAddress: "'Data Sheet'!B3",
        }),
        expect.objectContaining({
          kind: 'blank-representation',
          relatedSourceAddresses: ["'Data Sheet'!B3", "'Data Sheet'!B4", "'Data Sheet'!B5"],
        }),
      ]),
    );
  });

  it('bounds stored review findings and related row samples while keeping full counts', () => {
    const blanks = Array.from({ length: 600 }, (_, index) => [index % 2 ? '' : null]);
    const whitespace = Array.from({ length: 600 }, (_, index) => [` x${index} `]);
    const analysis = analyzeSheetNormalization([
      { sourceLabel: 'Blanks', headers: ['Name'], rows: blanks },
      { sourceLabel: 'Whitespace', headers: ['Name'], rows: whitespace },
    ]);
    expect(analysis.findings).toHaveLength(500);
    expect(analysis.findingCount).toBe(601);
    expect(analysis.findings[0]?.relatedRowIndexes).toHaveLength(200);
    expect(analysis.findings[0]?.relatedRowIndexCount).toBe(600);
  });
});
