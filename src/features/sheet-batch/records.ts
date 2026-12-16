import type { CellType, DuplicateOptions, SelectionSnapshot } from '../../core/contracts';
import { checkRecords } from '../check-records/feature';
import type { SheetBatchPlan, SheetCellValue } from './types';

const displayLimit = 200;

/** Keep UI selections attached to exact business names when the union schema changes. */
export interface SheetBatchRecordOptions extends Omit<
  DuplicateOptions,
  'keyColumns' | 'requiredColumns'
> {
  readonly keyColumns: readonly string[];
  readonly requiredColumns: readonly string[];
}

export interface MissingSheetBatchRecordColumns {
  readonly keyColumns: readonly string[];
  readonly requiredColumns: readonly string[];
}

export function findMissingSheetBatchRecordColumns(
  columns: readonly string[],
  options: SheetBatchRecordOptions,
): MissingSheetBatchRecordColumns {
  const availableColumns = new Set(columns);
  const missingColumns = (selected: readonly string[]) =>
    [...new Set(selected)].filter((column) => !availableColumns.has(column));

  return {
    keyColumns: missingColumns(options.keyColumns),
    requiredColumns: missingColumns(options.requiredColumns),
  };
}

export function mapSheetBatchRecordOptions(
  columns: readonly string[],
  options: SheetBatchRecordOptions,
): DuplicateOptions {
  const indexes = new Map(columns.map((column, index) => [column, index]));
  const selectedIndexes = (names: readonly string[]) =>
    [...new Set(names)].flatMap((name) => {
      const index = indexes.get(name);
      return index === undefined ? [] : [index];
    });
  return {
    ...options,
    keyColumns: selectedIndexes(options.keyColumns),
    requiredColumns: selectedIndexes(options.requiredColumns),
  };
}

export interface SheetBatchRecordFinding {
  readonly id: string;
  readonly label: string;
  readonly description: string;
  readonly sourceLocation: string;
  readonly columnName: string;
}

export interface SheetBatchRecordReport {
  readonly summary: string;
  readonly message: string;
  readonly findings: readonly SheetBatchRecordFinding[];
  /** Findings returned by the shared checker; its message reports the full count. */
  readonly returnedFindingCount: number;
  readonly displayLimit: number;
}

function cellType(value: SheetCellValue): CellType {
  if (value === null || value === undefined || value === '') return 'empty';
  if (value instanceof Date) return Number.isFinite(value.getTime()) ? 'date' : 'unknown';
  if (typeof value === 'string') return 'text';
  if (typeof value === 'number' && Number.isFinite(value)) return 'number';
  if (typeof value === 'boolean') return 'boolean';
  return 'unknown';
}

function originalRecordNumber(
  plan: SheetBatchPlan,
  rowIndex: number,
): { row: SheetBatchPlan['rows'][number]; recordNumber: number } {
  const row = plan.rows[rowIndex]!;
  const recordNumber = row.provenance?.firstDataRow
    ? row.provenance.firstDataRow + row.originalRowIndex
    : row.originalRowIndex + 1;
  return { row, recordNumber };
}

function sourceLocation(plan: SheetBatchPlan, rowIndex: number): string {
  if (rowIndex < 0) return '合并结果的列名行';
  const { row, recordNumber } = originalRecordNumber(plan, rowIndex);
  const sourceFile = row.provenance?.sourceFile ?? row.sourceLabel;
  const worksheet = row.provenance?.sheetName
    ? ` · ${row.provenance.sheetName}!${row.provenance.selectedRange ?? ''}`
    : '';
  const source = `${sourceFile}${worksheet}`;
  const batchSource = row.sourceLabel === source ? '' : ` · 批次来源「${row.sourceLabel}」`;
  const origin = row.provenance?.sheetName ? '工作表行' : '逻辑记录';
  return `${source} · 原始${origin} ${recordNumber}${batchSource}`;
}

/**
 * Run the same duplicate/required-field rules as the native range feature, then map
 * its merged-range findings back to each input file and original row.
 */
export function analyzeSheetBatchRecords(
  plan: SheetBatchPlan,
  options: DuplicateOptions,
): SheetBatchRecordReport {
  if (!plan.columns.length) throw new TypeError('批量结果没有可检查的业务列。');
  if (!options.keyColumns.length && !options.requiredColumns.length)
    throw new TypeError('请至少选择一个判重列或必填列。');
  for (const index of [...options.keyColumns, ...options.requiredColumns]) {
    if (!Number.isSafeInteger(index) || index < 0 || index >= plan.columns.length)
      throw new TypeError('所选列必须来自合并后的业务列，不能选择来源追踪字段。');
  }

  const values: SheetCellValue[][] = [
    [...plan.columns],
    ...plan.rows.map((row) =>
      plan.columns.map((_, columnIndex) => row.values[columnIndex] ?? null),
    ),
  ];
  const selection: SelectionSnapshot = {
    documentId: 'sheet-batch',
    documentName: '批量合并结果',
    kind: 'sheet',
    targetId: 'sheet-batch-result',
    targetLabel: '批量合并结果',
    revision: JSON.stringify(values),
    values: values as (string | number | boolean | null)[][],
    cellTypes: values.map((row) => row.map(cellType)),
    rowScope: 'all',
  };
  const prepared = checkRecords.prepare(selection, { duplicates: options });
  if (prepared.plan.type !== 'report') throw new TypeError('批量记录检查未返回只读结果。');

  const findings = prepared.plan.findings ?? [];
  const mappedFindings = findings.map((finding) => {
    const dataRowIndex = finding.row - 1;
    const isHeader = dataRowIndex < 0;
    const columnName = plan.columns[finding.column] ?? `第 ${finding.column + 1} 列`;
    const origin = sourceLocation(plan, dataRowIndex);
    return {
      id: finding.id,
      label: `${finding.label} · ${columnName}`,
      description: `${finding.description}${isHeader ? '该结果来自合并输出列名行。' : ''}`,
      sourceLocation: origin,
      columnName,
    };
  });

  return {
    summary: prepared.summary,
    message: prepared.plan.message,
    findings: mappedFindings,
    returnedFindingCount: mappedFindings.length,
    displayLimit,
  };
}
