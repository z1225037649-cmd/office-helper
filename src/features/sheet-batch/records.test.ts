import { describe, expect, it } from 'vitest';
import {
  analyzeSheetBatchRecords,
  createSheetBatchPlan,
  mapSheetBatchRecordOptions,
} from './index';
import { findMissingSheetBatchRecordColumns } from './records';
import type { DuplicateOptions } from '../../core/contracts';
import type { SheetBatchPlan, SheetBatchSource } from './index';

function options(overrides: Partial<DuplicateOptions> = {}): DuplicateOptions {
  return {
    keyColumns: [0],
    requiredColumns: [],
    trimWhitespace: true,
    ignoreCase: false,
    hasHeader: true,
    ...overrides,
  };
}

describe('batch duplicate and required-field checks', () => {
  it('uses composite typed keys across sources and preserves 0 and false as values', () => {
    const plan = createSheetBatchPlan([
      {
        sourceLabel: 'first.csv',
        headers: ['Name', 'Code'],
        rows: [
          ['Ada', '001'],
          [0, false],
          ['0', 'false'],
        ],
      },
      {
        sourceLabel: 'second.csv',
        headers: ['Code', 'Name'],
        rows: [
          ['001', 'Ada'],
          [false, 0],
          ['002', 'Ada'],
        ],
      },
    ]);

    const report = analyzeSheetBatchRecords(plan, options({ keyColumns: [0, 1] }));

    expect(report.returnedFindingCount).toBe(2);
    expect(report.findings.map(({ sourceLocation }) => sourceLocation)).toEqual([
      'second.csv · 原始逻辑记录 1',
      'second.csv · 原始逻辑记录 2',
    ]);
    expect(report.findings.every(({ label }) => label.includes('疑似重复'))).toBe(true);
  });

  it('applies whitespace and case options while mapping XLSX findings to worksheet rows', () => {
    const plan = createSheetBatchPlan([
      {
        sourceLabel: 'people.xlsx · Data!A1:A3',
        headers: ['Name'],
        rows: [[' Ada '], ['ada']],
        provenance: {
          sourceFile: 'people.xlsx',
          sheetName: 'Data',
          selectedRange: 'A1:A3',
          firstDataRow: 2,
        },
      },
    ]);

    expect(analyzeSheetBatchRecords(plan, options()).returnedFindingCount).toBe(0);
    const report = analyzeSheetBatchRecords(plan, options({ ignoreCase: true }));

    expect(report.findings[0]?.sourceLocation).toBe('people.xlsx · Data!A1:A3 · 原始工作表行 3');
  });

  it('preserves unique batch labels for ambiguous XLSX sources in an existing plan snapshot', () => {
    const sources: SheetBatchSource[] = [
      {
        sourceLabel: 'people.xlsx · Data!D5:E7',
        headers: ['Name', 'Status'],
        rows: [
          ['Ada', null],
          ['Bob', 'ok'],
        ],
        provenance: {
          sourceFile: 'people.xlsx',
          sheetName: 'Data',
          selectedRange: 'D5:E7',
          firstDataRow: 6,
        },
      },
      {
        sourceLabel: 'people (2).xlsx · Data!D5:E7',
        headers: ['Name', 'Status'],
        rows: [
          ['Ada', null],
          ['Cara', 'ok'],
        ],
        provenance: {
          sourceFile: 'people.xlsx',
          sheetName: 'Data',
          selectedRange: 'D5:E7',
          firstDataRow: 6,
        },
      },
    ];
    const before = structuredClone(sources);
    const first = createSheetBatchPlan([sources[0]!]);
    const second = createSheetBatchPlan([sources[1]!]);
    const plan: SheetBatchPlan = {
      columns: first.columns,
      sources: [...first.sources, ...second.sources],
      rowCountSummary: { sourceCount: 2, inputRowCount: 4, plannedRowCount: 4 },
      rows: [...first.rows, ...second.rows],
    };

    const report = analyzeSheetBatchRecords(plan, options({ requiredColumns: [1] }));

    expect(report.returnedFindingCount).toBe(3);
    expect(report.findings.map(({ sourceLocation }) => sourceLocation)).toEqual([
      'people.xlsx · Data!D5:E7 · 原始工作表行 6',
      'people.xlsx · Data!D5:E7 · 原始工作表行 6 · 批次来源「people (2).xlsx · Data!D5:E7」',
      'people.xlsx · Data!D5:E7 · 原始工作表行 6 · 批次来源「people (2).xlsx · Data!D5:E7」',
    ]);
    expect(report.findings.map(({ columnName }) => columnName)).toEqual([
      'Status',
      'Name',
      'Status',
    ]);
    expect(sources).toEqual(before);
  });

  it('reports missing cells for absent union columns and treats only blank text or null as missing', () => {
    const sources: SheetBatchSource[] = [
      {
        sourceLabel: 'records.xlsx · Data!A1:B5',
        headers: ['Name', 'Status'],
        rows: [
          ['Alice', 'ok'],
          ['Bob', '   '],
          ['Cara', 0],
          ['Dee', false],
        ],
        provenance: {
          sourceFile: 'records.xlsx',
          sheetName: 'Data',
          selectedRange: 'A1:B5',
          firstDataRow: 2,
        },
      },
      { sourceLabel: 'other.csv', headers: ['Name'], rows: [['Eve']] },
    ];
    const plan = createSheetBatchPlan(sources);

    const report = analyzeSheetBatchRecords(
      plan,
      options({ keyColumns: [], requiredColumns: [1] }),
    );

    expect(report.returnedFindingCount).toBe(2);
    expect(report.findings.map(({ sourceLocation }) => sourceLocation)).toEqual([
      'records.xlsx · Data!A1:B5 · 原始工作表行 3',
      'other.csv · 原始逻辑记录 1',
    ]);
    expect(report.findings.map(({ columnName }) => columnName)).toEqual(['Status', 'Status']);
  });

  it('keeps provenance columns out of the selectable business-column range', () => {
    const plan = createSheetBatchPlan([
      { sourceLabel: 'source.csv', headers: ['Name'], rows: [['Ada']] },
    ]);

    expect(() => analyzeSheetBatchRecords(plan, options({ keyColumns: [1] }))).toThrow(
      '来源追踪字段',
    );
  });

  it('keeps selected names attached to the correct columns when sources are removed or reordered', () => {
    const selected = {
      keyColumns: ['Name'],
      requiredColumns: ['Status'],
      trimWhitespace: true,
      ignoreCase: true,
      hasHeader: true,
    };
    const changedPlan = createSheetBatchPlan([
      {
        sourceLabel: 'remaining.csv',
        headers: ['Status', 'Name'],
        rows: [
          [0, 'Ada'],
          [false, 'ADA'],
        ],
      },
    ]);
    const mapped = mapSheetBatchRecordOptions(changedPlan.columns, selected);

    expect(mapped).toEqual({ ...selected, keyColumns: [1], requiredColumns: [0] });
    const report = analyzeSheetBatchRecords(changedPlan, mapped);
    expect(report.returnedFindingCount).toBe(1);
    expect(report.findings[0]?.columnName).toBe('Name');
    expect(report.findings[0]?.sourceLocation).toBe('remaining.csv · 原始逻辑记录 2');
    expect(findMissingSheetBatchRecordColumns(changedPlan.columns, selected)).toEqual({
      keyColumns: [],
      requiredColumns: [],
    });
    expect(mapSheetBatchRecordOptions(['Other'], selected)).toEqual({
      ...selected,
      keyColumns: [],
      requiredColumns: [],
    });
    expect(findMissingSheetBatchRecordColumns(['Other'], selected)).toEqual({
      keyColumns: ['Name'],
      requiredColumns: ['Status'],
    });
    expect(
      findMissingSheetBatchRecordColumns(['Name'], {
        ...selected,
        keyColumns: ['Name', 'Status'],
        requiredColumns: ['Status'],
      }),
    ).toEqual({ keyColumns: ['Status'], requiredColumns: ['Status'] });
    expect(selected.keyColumns).toEqual(['Name']);
  });

  it('returns at most 200 detail rows while reporting the complete finding count', () => {
    const plan = createSheetBatchPlan([
      {
        sourceLabel: 'large.csv',
        headers: ['Id'],
        rows: Array.from({ length: 202 }, () => ['same']),
      },
    ]);

    const report = analyzeSheetBatchRecords(plan, options());

    expect(report.displayLimit).toBe(200);
    expect(report.returnedFindingCount).toBe(200);
    expect(report.findings).toHaveLength(200);
    expect(report.message).toContain('共 201 条结果');
  });
});
