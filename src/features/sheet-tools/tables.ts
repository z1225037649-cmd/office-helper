import { createSheetBatchPlan } from '../sheet-batch/consolidate';
import { sheetBatchOutputLimits, validateSheetBatchXlsxOutputSize } from '../sheet-batch/limits';
import { createSheetBatchExportTable } from '../sheet-batch/provenance';
import type {
  SheetBatchPlan,
  SheetBatchSource,
  SheetCellValue,
  SheetNumberFormats,
} from '../sheet-batch/types';

export interface ToolTable {
  name: string;
  columns: readonly string[];
  rows: readonly (readonly SheetCellValue[])[];
  numberFormats?: SheetNumberFormats;
}

export interface ToolResult {
  summary: string;
  sheets: readonly ToolTable[];
}

export function result(summary: string, sheets: ToolTable[]): ToolResult {
  if (!sheets.length) throw new TypeError('所选范围没有数据行。');
  let cells = 0;
  for (const sheet of sheets) {
    validateSheetBatchXlsxOutputSize(sheet.rows.length, sheet.columns.length);
    cells += (sheet.rows.length + 1) * sheet.columns.length;
    if (cells > sheetBatchOutputLimits.maximumCells) {
      throw new TypeError('结果含表头和来源列超过 100 万格，请缩小范围。');
    }
  }
  return { summary, sheets };
}

export function fieldIndex(columns: readonly string[], name: string): number {
  const index = columns.indexOf(name);
  if (index < 0) throw new TypeError('请先选择有效的字段。');
  return index;
}

export function blank(value: SheetCellValue) {
  return value == null || (typeof value === 'string' && !value.trim());
}

export function display(value: SheetCellValue) {
  if (value instanceof Date) return value.toISOString();
  return value == null ? '' : String(value);
}

/** Distinguish text IDs, numbers, booleans and dates even when they look alike. */
export function valueKey(value: SheetCellValue) {
  return blank(value) ? 'blank' : `${typeof value}:${display(value)}`;
}

export function distinctColumns(existing: readonly string[], added: readonly string[]) {
  const used = new Set(existing);
  return added.map((base) => {
    let name = base;
    let index = 1;
    while (used.has(name)) name = `${base}（${++index}）`;
    used.add(name);
    return name;
  });
}

/** Keep the original row, including its source, beside each derived result. */
export function withResults(
  plan: SheetBatchPlan,
  name: string,
  headings: readonly string[],
  derive: (values: readonly SheetCellValue[], index: number) => SheetCellValue[],
): ToolTable {
  validateSheetBatchXlsxOutputSize(plan.rows.length, plan.columns.length + headings.length + 4);
  const source = createSheetBatchExportTable(plan);
  const columns = [...distinctColumns(source.columns, headings), ...source.columns];
  const rows = source.rows.map((row, index) => [
    ...derive(plan.rows[index]!.values, index),
    ...row,
  ]);
  return {
    name,
    columns,
    rows,
    ...(source.numberFormats
      ? {
          numberFormats: source.numberFormats.map((row) => [
            ...Array<undefined>(headings.length).fill(undefined),
            ...row,
          ]),
        }
      : {}),
  };
}

export function matchColumns(
  left: SheetBatchSource,
  right: SheetBatchSource,
  leftKey: string,
  rightKey: string,
  fields: readonly string[],
): ToolResult {
  if (left.sourceLabel === right.sourceLabel) throw new TypeError('请选择两个不同的来源。');
  if (!fields.length) throw new TypeError('请勾选至少一个需要补充的字段。');
  const leftIndex = fieldIndex(left.headers, leftKey);
  const rightIndex = fieldIndex(right.headers, rightKey);
  const supplements = [...new Set(fields)].map((field) => fieldIndex(right.headers, field));
  const source = createSheetBatchExportTable(createSheetBatchPlan([right]));
  const matches = new Map<string, number | null>();
  let missing = 0;
  right.rows.forEach((row, index) => {
    const value = row[rightIndex];
    if (blank(value)) {
      missing++;
      return;
    }
    const key = valueKey(value);
    matches.set(key, matches.has(key) ? null : index);
  });
  const used = new Set<string>();
  const duplicate = new Set<string>();
  for (const row of left.rows) {
    const key = valueKey(row[leftIndex]);
    if (used.has(key)) duplicate.add(key);
    used.add(key);
  }
  let matched = 0;
  const headings = [
    '匹配结果',
    ...supplements.map((i) => `补充 · ${right.headers[i]}`),
    ...source.columns.slice(-4).map((field) => `补充 · ${field}`),
  ];
  const table = withResults(createSheetBatchPlan([left]), '匹配补列', headings, (row) => {
    const value = row[leftIndex];
    const key = valueKey(value);
    const index = matches.get(key);
    let problem = '';
    if (blank(value)) problem = '主表关键字段为空';
    else if (duplicate.has(key)) problem = '主表关键字段重复';
    else if (index === null) problem = '补充表关键字段重复';
    else if (index === undefined) problem = '未匹配';
    if (problem || index == null) return [problem, ...Array(headings.length - 1).fill(null)];
    matched++;
    const other = source.rows[index]!;
    return ['已补充', ...supplements.map((i) => other[i]), ...other.slice(-4)];
  });
  return result(
    `主表共 ${left.rows.length} 行，成功补充 ${matched} 行。补充表有 ${missing} 行关键字段为空。`,
    [table],
  );
}

function worksheetName(value: SheetCellValue, used: Set<string>) {
  const raw = display(value)
    .replace(/[\p{Cc}\\/?*\[\]:]/gu, '_')
    .trim()
    .replace(/^'+|'+$/gu, '');
  const base = raw || '空白';
  let suffix = '';
  let number = 1;
  for (;;) {
    // Excel limits names by UTF-16 length. Never slice a surrogate pair in half.
    const stem = base.slice(0, 31 - suffix.length).replace(/[\uD800-\uDBFF']+$/u, '');
    const name = `${stem}${suffix}`;
    if (!used.has(name.toLowerCase())) {
      used.add(name.toLowerCase());
      return name;
    }
    suffix = ` (${++number})`;
  }
}

export function splitSheets(plan: SheetBatchPlan, field: string) {
  const column = fieldIndex(plan.columns, field);
  const table = createSheetBatchExportTable(plan);
  const used = new Set(['history', '__proto__']);
  const groups = new Map<
    string,
    { name: string; columns: readonly string[]; rows: (readonly SheetCellValue[])[] }
  >();
  for (const row of table.rows) {
    const value = row[column];
    const key = valueKey(value);
    let group = groups.get(key);
    if (!group) {
      if (groups.size >= 100) throw new TypeError('拆分超过 100 张工作表，请选择类别更少的字段。');
      group = { name: worksheetName(value, used), columns: table.columns, rows: [] };
      groups.set(key, group);
    }
    group.rows.push(row);
  }
  return result(`按“${field}”拆为 ${groups.size} 张工作表，共 ${plan.rows.length} 行。`, [
    ...groups.values(),
  ]);
}
