import * as XLSX from '@e965/xlsx';
import { DOMParser } from '@xmldom/xmldom';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import {
  analyzeSheetNormalization,
  createSheetBatchExportTable,
  createSheetBatchPlan,
  mapXlsxRangeColumns,
  parseDelimitedText,
  readXlsxRange,
} from './index';
import type { SheetBatchSource } from './index';

beforeEach(() => vi.stubGlobal('DOMParser', DOMParser));
afterEach(() => vi.unstubAllGlobals());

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
        provenance: { sourceFile: 'source.csv' },
      },
      {
        values: ['', undefined],
        sourceLabel: 'source.csv',
        originalRowIndex: 1,
        provenance: { sourceFile: 'source.csv' },
      },
      {
        values: ['last', ''],
        sourceLabel: 'source.csv',
        originalRowIndex: 2,
        provenance: { sourceFile: 'source.csv' },
      },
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

  it('checks signed UTC offsets through 14:00 without interpreting minutes as hours', () => {
    const offsets = [
      '+05:30',
      '-03:30',
      '+05:45',
      '+13:45',
      '+14:00',
      '-14:00',
      'Z',
      '+14:01',
      '+15:00',
      '-15:00',
      '+05:60',
    ];
    const rows = offsets.map((offset) => `2024-02-29T12:34:56.789${offset}`);
    const source = parseDelimitedText(['Date', ...rows].join('\r\n'), 'dates.csv');
    const analysis = analyzeSheetNormalization([source]);
    expect(analysis.findings.map((finding) => [finding.kind, finding.rowIndex])).toEqual([
      ['invalid-date-like-value', 7],
      ['invalid-date-like-value', 8],
      ['invalid-date-like-value', 9],
      ['invalid-date-like-value', 10],
    ]);
    expect(source.rows.flat()).toEqual(rows);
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

  it('keeps full counts and only creates source addresses for the first 500 findings', () => {
    let provenanceReads = 0;
    const provenance = {
      sourceFile: 'people.xlsx',
      sheetName: 'People',
      selectedRange: 'A1:A601',
      firstDataRow: 2,
    };
    const source: SheetBatchSource = {
      sourceLabel: 'people.xlsx',
      headers: ['Name'],
      rows: Array.from({ length: 600 }, (_, index) => [` person ${index} `]),
      get provenance() {
        provenanceReads += 1;
        return provenance;
      },
    };

    const analysis = analyzeSheetNormalization([source]);

    expect(analysis.findingCount).toBe(600);
    expect(analysis.findings).toHaveLength(500);
    expect(analysis.findings[0]).toMatchObject({
      kind: 'surrounding-whitespace',
      columnName: 'Name',
      rowIndex: 0,
      sourceAddress: 'People!A2',
    });
    expect(analysis.findings[499]).toMatchObject({
      kind: 'surrounding-whitespace',
      columnName: 'Name',
      rowIndex: 499,
      sourceAddress: 'People!A501',
    });
    // Validation reads provenance twice; the 500 stored findings each resolve an address.
    // The 100 truncated findings do not resolve provenance or build their details.
    expect(provenanceReads).toBe(502);
  });
});

describe('cross-source output-column type review', () => {
  function workbookSource(
    file: string,
    cells: Record<string, XLSX.CellObject>,
    range = 'A1:A2',
    mappedHeaders = ['金额'],
    sheet = 'Data',
  ): SheetBatchSource {
    const workbook = XLSX.utils.book_new();
    const addresses = Object.keys(cells).map((address) => XLSX.utils.decode_cell(address));
    const usedRange = XLSX.utils.encode_range({
      s: {
        r: Math.min(...addresses.map((address) => address.r)),
        c: Math.min(...addresses.map((address) => address.c)),
      },
      e: {
        r: Math.max(...addresses.map((address) => address.r)),
        c: Math.max(...addresses.map((address) => address.c)),
      },
    });
    XLSX.utils.book_append_sheet(workbook, { ...cells, '!ref': usedRange }, sheet);
    const bytes = XLSX.write(workbook, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
    return mapXlsxRangeColumns(readXlsxRange(bytes, file, sheet, range), mappedHeaders);
  }

  it('finds the number 12/text "12" mismatch after importing two real XLSX workbooks', () => {
    const sources = [
      workbookSource('amount-number.xlsx', { A1: { t: 's', v: '金额' }, A2: { t: 'n', v: 12 } }),
      workbookSource('amount-text.xlsx', { A1: { t: 's', v: '金额' }, A2: { t: 's', v: '12' } }),
    ];
    const before = structuredClone(sources);
    expect(sources.map((source) => analyzeSheetNormalization([source]).findingCount)).toEqual([
      0, 0,
    ]);

    const analysis = analyzeSheetNormalization(sources);

    expect(analysis.findingCount).toBe(1);
    expect(analysis.findings).toEqual([
      expect.objectContaining({
        kind: 'mixed-value-types',
        scope: 'cross-source',
        sourceLabel: '合并结果（跨来源）',
        columnName: '金额',
        rowIndex: null,
        observedTypes: ['number', 'text'],
        relatedRowIndexCount: 2,
        relatedSourceAddresses: ['amount-number.xlsx · Data!A2', 'amount-text.xlsx · Data!A2'],
        relatedSourceCells: sources.map((source) => ({
          sourceLabel: source.sourceLabel,
          rowIndex: 0,
          sourceAddress: 'Data!A2',
          provenance: source.provenance,
        })),
      }),
    ]);
    expect(analysis.findings[0]).not.toHaveProperty('relatedRowIndexes');
    expect(analysis.findings[0]).not.toHaveProperty('replacementValue');
    expect(createSheetBatchPlan(sources).rows.map((row) => row.values)).toEqual([[12], ['12']]);
    expect(sources).toEqual(before);
  });

  it('aligns explicit output mappings while preserving different source offsets and quoted addresses', () => {
    const sources = [
      workbookSource(
        'number.xlsx',
        {
          B3: { t: 's', v: '金额' },
          C3: { t: 's', v: '备注' },
          B4: { t: 'n', v: 12 },
          C4: { t: 's', v: 'first' },
        },
        'B3:C4',
        ['Amount', 'Note'],
        'Number Data',
      ),
      workbookSource(
        'text.xlsx',
        {
          D5: { t: 's', v: '备注' },
          E5: { t: 's', v: 'Price' },
          D6: { t: 's', v: 'second' },
          E6: { t: 's', v: '12' },
        },
        'D5:E6',
        ['Note', 'Amount'],
        "O'Brien Data",
      ),
    ];

    const analysis = analyzeSheetNormalization(sources);

    expect(createSheetBatchPlan(sources).columns).toEqual(['Amount', 'Note']);
    expect(analysis.findingCount).toBe(1);
    expect(analysis.findings[0]).toMatchObject({
      columnName: 'Amount',
      relatedSourceAddresses: ["number.xlsx · 'Number Data'!B4", "text.xlsx · 'O''Brien Data'!E6"],
    });
  });

  it.each([
    ['different names', 'Amount', 'Price'],
    ['case-sensitive names', 'Amount', 'amount'],
    ['distinct explicit mappings', 'Amount', 'Other amount'],
  ])('does not compare %s', (_, first, second) => {
    const sources = [
      workbookSource('number.xlsx', { A1: { t: 's', v: 'Raw' }, A2: { t: 'n', v: 12 } }, 'A1:A2', [
        first,
      ]),
      workbookSource('text.xlsx', { A1: { t: 's', v: 'Raw' }, A2: { t: 's', v: '12' } }, 'A1:A2', [
        second,
      ]),
    ];
    expect(analyzeSheetNormalization(sources)).toEqual({ findings: [], findingCount: 0 });
  });

  it('ignores cells outside the selected ranges, absent columns, and blank cells', () => {
    const sources = [
      workbookSource('first.xlsx', {
        A1: { t: 's', v: '金额' },
        A2: { t: 'n', v: 12 },
        B1: { t: 's', v: 'Excluded' },
        B2: { t: 's', v: '12' },
      }),
      workbookSource('second.xlsx', {
        A1: { t: 's', v: '金额' },
        A2: { t: 'n', v: 24 },
        B1: { t: 's', v: 'Excluded' },
        B2: { t: 'b', v: false },
      }),
      { sourceLabel: 'blanks', headers: ['金额'], rows: [[null], [null]] },
      { sourceLabel: 'missing', headers: ['Note'], rows: [['12']] },
    ];
    expect(analyzeSheetNormalization(sources)).toEqual({ findings: [], findingCount: 0 });
  });

  it('finds different blank representations only after the original columns are mapped together', () => {
    const empty = workbookSource(
      'a.xlsx',
      { E1: { t: 's', v: '联系方式' }, E2: { t: 's', v: '' } },
      'E1:E2',
      ['联系方式'],
      'A-Q2',
    );
    const missing = workbookSource(
      'b.xlsx',
      {
        F1: { t: 's', v: 'ID' },
        G1: { t: 's', v: '部门' },
        F2: { t: 'n', v: 0 },
        F3: { t: 'n', v: 1 },
      },
      'F1:G3',
      ['ID', '部门'],
      '合并结果',
    );
    expect(analyzeSheetNormalization([empty, missing]).findingCount).toBe(0);
    const mapped = { ...missing, headers: ['ID', '联系方式'] };
    const absent = { sourceLabel: 'unrelated', headers: ['姓名'], rows: [['Bob']] };
    for (const sources of [
      [empty, mapped, absent],
      [mapped, empty, absent],
    ]) {
      const before = structuredClone(sources);
      const result = analyzeSheetNormalization(sources);
      expect(result.findingCount).toBe(1);
      expect(result.findings[0]).toMatchObject({
        kind: 'blank-representation',
        scope: 'cross-source',
        columnName: '联系方式',
        blankRepresentations: expect.arrayContaining(['empty-string', 'undefined']),
        relatedRowIndexCount: 3,
        relatedSourceAddresses: expect.arrayContaining([
          "a.xlsx · 'A-Q2'!E2",
          "b.xlsx · '合并结果'!G2",
          "b.xlsx · '合并结果'!G3",
        ]),
      });
      expect(sources).toEqual(before);
    }
  });

  it('samples both CSV blank forms, skips missing columns and does not repeat reported pairs', () => {
    const empty = {
      sourceLabel: 'empty.csv',
      headers: ['备注'],
      rows: Array.from({ length: 220 }, () => ['']),
    };
    const omitted = parseDelimitedText('姓名,备注\n甲,内容\n乙', 'missing.csv');
    const result = analyzeSheetNormalization([empty, omitted]);
    expect(result.findingCount).toBe(1);
    expect(result.findings[0]?.relatedRowIndexCount).toBe(221);
    expect(result.findings[0]?.relatedSourceCells).toHaveLength(200);
    expect(result.findings[0]?.relatedSourceAddresses?.slice(0, 2)).toEqual([
      'empty.csv · 逻辑记录 1',
      'missing.csv · 逻辑记录 2',
    ]);
    const local = { sourceLabel: 'local.csv', headers: ['备注'], rows: [[''], [undefined]] };
    expect(analyzeSheetNormalization([empty, omitted, local])).toEqual(
      analyzeSheetNormalization([local]),
    );
    const extra = { sourceLabel: 'other', headers: ['备注'], rows: [[null]] };
    expect(analyzeSheetNormalization([empty, omitted, local, extra]).findings).toHaveLength(2);
  });

  it('keeps zero and false as real types and maps CSV logical records without fabricating addresses', () => {
    const analysis = analyzeSheetNormalization([
      {
        sourceLabel: 'numbers',
        headers: ['Value'],
        rows: [[0]],
        provenance: { sourceFile: 'a.csv' },
      },
      {
        sourceLabel: 'flags',
        headers: ['Value'],
        rows: [[false]],
        provenance: { sourceFile: 'b.tsv' },
      },
      { sourceLabel: 'empty', headers: ['Value'], rows: [[''], [undefined]] },
    ]);
    expect(analysis.findingCount).toBe(2); // One existing empty-representation finding plus one type mismatch.
    expect(analysis.findings[1]).toMatchObject({
      scope: 'cross-source',
      observedTypes: ['number', 'boolean'],
      relatedRowIndexCount: 2,
      relatedSourceAddresses: ['a.csv · 逻辑记录 1', 'b.tsv · 逻辑记录 1'],
    });
    expect(
      analysis.findings[1]?.relatedSourceCells?.every((cell) => cell.sourceAddress === undefined),
    ).toBe(true);
  });

  it('accepts homogeneous values across sources and preserves actual Date types', () => {
    const date = new Date('2024-02-29T00:00:00.000Z');
    expect(
      analyzeSheetNormalization([
        { sourceLabel: 'one', headers: ['Value'], rows: [[date]] },
        { sourceLabel: 'two', headers: ['Value'], rows: [[new Date(date)]] },
      ]),
    ).toEqual({ findings: [], findingCount: 0 });
    expect(
      analyzeSheetNormalization([
        { sourceLabel: 'one', headers: ['Value'], rows: [[date]] },
        { sourceLabel: 'two', headers: ['Value'], rows: [['2024-02-29']] },
      ]).findings,
    ).toEqual([
      expect.objectContaining({ observedTypes: ['date', 'text'], scope: 'cross-source' }),
    ]);
  });

  it('reports date text mixed with non-date text only after mapping to the same output column', () => {
    const dates = workbookSource(
      'a.xlsx',
      {
        E1: { t: 's', v: '日期' },
        E2: { t: 's', v: '2026-11-28' },
        E3: { t: 's', v: '2026-11-29' },
      },
      'E1:E3',
      ['日期'],
      'A-Q1',
    );
    const remarks = workbookSource(
      'b.xlsx',
      {
        F1: { t: 's', v: '备注' },
        F2: { t: 's', v: 'N/A' },
      },
      'F1:F2',
      ['备注'],
      'B-Q2',
    );
    expect(analyzeSheetNormalization([dates, remarks]).findingCount).toBe(0);
    const mapped = { ...remarks, headers: ['日期'] };
    for (const sources of [
      [dates, mapped],
      [mapped, dates],
    ]) {
      const analysis = analyzeSheetNormalization(sources);
      expect(analysis.findingCount).toBe(1);
      expect(analysis.findings[0]).toMatchObject({
        kind: 'mixed-date-like-values',
        scope: 'cross-source',
        columnName: '日期',
        relatedRowIndexCount: 3,
        relatedSourceAddresses: expect.arrayContaining([
          "a.xlsx · 'A-Q1'!E2",
          "a.xlsx · 'A-Q1'!E3",
          "b.xlsx · 'B-Q2'!F2",
        ]),
      });
    }
  });

  it('samples both sides of a date mismatch and excludes blanks and separately flagged invalid dates', () => {
    const dates = {
      sourceLabel: 'dates',
      headers: ['Date'],
      rows: Array.from({ length: 220 }, () => ['2024-02-29']),
    };
    const other = parseDelimitedText('Date\n2024-02-30\n\nunknown', 'notes.csv');
    const analysis = analyzeSheetNormalization([dates, other]);
    expect(analysis.findings.map((finding) => finding.kind)).toEqual([
      'invalid-date-like-value',
      'mixed-date-like-values',
    ]);
    const mixed = analysis.findings[1]!;
    expect(mixed.relatedRowIndexCount).toBe(221);
    expect(mixed.relatedSourceCells).toHaveLength(200);
    expect(mixed.relatedSourceAddresses?.slice(0, 2)).toEqual([
      'dates · 逻辑记录 1',
      'notes.csv · 逻辑记录 3',
    ]);
    const local = parseDelimitedText('Date\n2024-02-29\nunknown', 'local.csv');
    expect(
      analyzeSheetNormalization([dates, local, other]).findings.filter(
        (finding) => finding.kind === 'mixed-date-like-values',
      ),
    ).toEqual(analyzeSheetNormalization([local]).findings);
  });

  it('preserves existing within-source findings without duplicating an already reported type pair', () => {
    const first = { sourceLabel: 'one', headers: ['Amount'], rows: [[12], ['12']] };
    const original = analyzeSheetNormalization([first]);
    expect(
      analyzeSheetNormalization([first, { sourceLabel: 'two', headers: ['Amount'], rows: [[24]] }]),
    ).toEqual(original);
  });

  it('adds a batch warning when another source introduces a previously unreported type pair', () => {
    const analysis = analyzeSheetNormalization([
      { sourceLabel: 'one', headers: ['Amount'], rows: [[12], ['12']] },
      { sourceLabel: 'two', headers: ['Amount'], rows: [[false]] },
    ]);
    expect(analysis.findingCount).toBe(2);
    expect(analysis.findings[0]).not.toHaveProperty('scope');
    expect(analysis.findings[1]).toMatchObject({
      scope: 'cross-source',
      observedTypes: ['number', 'text', 'boolean'],
    });
  });

  it('does not duplicate type pairs already covered by different within-source findings', () => {
    const analysis = analyzeSheetNormalization([
      { sourceLabel: 'one', headers: ['Amount'], rows: [[12], ['12']] },
      { sourceLabel: 'two', headers: ['Amount'], rows: [[false], ['12']] },
      { sourceLabel: 'three', headers: ['Amount'], rows: [[12], [false]] },
    ]);
    expect(analysis.findingCount).toBe(3);
    expect(analysis.findings.every((finding) => finding.scope === undefined)).toBe(true);
  });

  it('bounds source-cell samples while retaining complete counts and examples of both types', () => {
    const analysis = analyzeSheetNormalization([
      { sourceLabel: 'one', headers: ['Amount'], rows: Array.from({ length: 201 }, () => [12]) },
      { sourceLabel: 'two', headers: ['Amount'], rows: Array.from({ length: 201 }, () => ['12']) },
    ]);
    expect(analysis.findingCount).toBe(1);
    expect(analysis.findings[0]?.relatedRowIndexCount).toBe(402);
    expect(analysis.findings[0]?.relatedSourceCells).toHaveLength(200);
    expect(analysis.findings[0]?.relatedSourceAddresses).toHaveLength(200);
    expect(
      analysis.findings[0]?.relatedSourceCells?.slice(0, 2).map((cell) => cell.sourceLabel),
    ).toEqual(['one', 'two']);
  });

  it('retains the full count when cross-source findings exceed the stored preview budget', () => {
    const analysis = analyzeSheetNormalization([
      {
        sourceLabel: 'one',
        headers: ['Amount'],
        rows: Array.from({ length: 500 }, () => [' 12 ']),
      },
      { sourceLabel: 'two', headers: ['Amount'], rows: [[12]] },
    ]);
    expect(analysis.findingCount).toBe(501);
    expect(analysis.findings).toHaveLength(500);
  });

  it('continues to reject duplicate headers and ambiguous original sources before any review', () => {
    expect(() =>
      analyzeSheetNormalization([{ sourceLabel: 'one', headers: ['Amount', 'Amount'], rows: [] }]),
    ).toThrow('duplicate header');
    const source = {
      sourceLabel: 'one',
      headers: ['Amount'],
      rows: [[12]],
      provenance: { sourceFile: 'same.xlsx', sheetName: 'Data', selectedRange: 'A1:A2' },
    };
    expect(() =>
      analyzeSheetNormalization([source, { ...source, sourceLabel: 'two', rows: [['12']] }]),
    ).toThrow('无法区分导出来源');
  });
});
