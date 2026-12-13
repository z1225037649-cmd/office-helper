import type { SheetBatchPlan, SheetCellValue } from '../sheet-batch/types';
import {
  blank,
  display,
  distinctColumns,
  fieldIndex,
  result,
  valueKey,
  withResults,
  type ToolTable,
} from './tables';

function numeric(value: SheetCellValue, includeText: boolean) {
  if (typeof value === 'number' && Number.isFinite(value)) return value;
  if (
    includeText &&
    typeof value === 'string' &&
    /^[+-]?(?:\d+\.?\d*|\.\d+)$/u.test(value.trim())
  ) {
    const number = Number(value);
    if (Number.isFinite(number) && Math.abs(number) <= Number.MAX_SAFE_INTEGER) return number;
  }
  return undefined;
}

function sum(numbers: readonly number[]) {
  let total = 0;
  let compensation = 0;
  for (const number of numbers) {
    const next = total + number;
    compensation +=
      Math.abs(total) >= Math.abs(number) ? total - next + number : number - next + total;
    total = next;
  }
  if (!Number.isFinite(total + compensation)) throw new TypeError('合计超出可计算的数值范围。');
  return total + compensation;
}

function percentage(part: number | undefined, total: number) {
  if (part === undefined || !total) return undefined;
  const percent = (part / total) * 100;
  if (!Number.isFinite(percent)) throw new TypeError('占比超出可计算的数值范围。');
  return Number(percent.toFixed(8));
}

interface Group {
  label: SheetCellValue;
  count: number;
  numbers: number[];
}

export function summarize(
  plan: SheetBatchPlan,
  groupField: string,
  measure: string,
  includeText: boolean,
) {
  if (!plan.rows.length) throw new TypeError('所选范围没有数据行。');
  const grouping = groupField ? fieldIndex(plan.columns, groupField) : undefined;
  const column = measure ? fieldIndex(plan.columns, measure) : undefined;
  const groups = new Map<string, Group>();
  const values = plan.rows.map(({ values }) => {
    const label = grouping === undefined ? '全部' : values[grouping];
    const key = valueKey(label);
    let group = groups.get(key);
    if (!group) {
      group = { label: blank(label) ? undefined : label, count: 0, numbers: [] };
      groups.set(key, group);
    }
    group.count++;
    const number = column === undefined ? undefined : numeric(values[column], includeText);
    if (number !== undefined) group.numbers.push(number);
    return number;
  });
  const numbers = values.filter((value) => value !== undefined);
  if (measure && !numbers.length)
    throw new TypeError('所选列没有可统计的数字。文本数字须勾选“计入十进制数字文本”。');
  const total = sum(numbers);
  const headings = ['记录数', '行数占比（%）'];
  if (measure)
    headings.push(
      '数字个数',
      '未计入',
      '合计',
      '平均值',
      '最大值',
      '最小值',
      '中位数',
      '金额或数值占比（%）',
    );
  const groupHeading = groupField || '范围';
  const summary: ToolTable = {
    name: '分类汇总',
    columns: [groupHeading, ...distinctColumns([groupHeading], headings)],
    rows: [...groups.values()].map(({ label, count, numbers }) => {
      const row = [label, count, percentage(count, values.length)];
      if (!measure) return row;
      const n = numbers.length;
      if (!n) return [...row, 0, count, null, null, null, null, null, null];
      const subtotal = sum(numbers);
      numbers.sort((a, b) => a - b);
      const mid = Math.floor(n / 2);
      const median = n % 2 ? numbers[mid] : numbers[mid - 1]! / 2 + numbers[mid]! / 2;
      return [
        ...row,
        n,
        count - n,
        subtotal,
        subtotal / n,
        numbers[n - 1],
        numbers[0],
        median,
        percentage(subtotal, total),
      ];
    }),
  };
  const selected = [...new Set([groupField, measure].filter(Boolean))];
  const projection = selected.map((name) => plan.columns.indexOf(name));
  const detail = withResults(
    {
      ...plan,
      columns: selected,
      rows: plan.rows.map((row) => ({
        ...row,
        values: projection.map((index) => row.values[index]),
      })),
    },
    '统计明细',
    measure ? ['计入数值', '占总数值（%）'] : [],
    (_, i) => (measure ? [values[i], percentage(values[i], total)] : []),
  );
  const notice = measure
    ? `“${measure}”计入 ${numbers.length} 个数字，跳过 ${values.length - numbers.length} 行。${total === 0 ? '合计为零，数值占比留空。' : ''}`
    : '';
  return result(`共 ${values.length} 行，${groups.size} 组。${notice}`, [summary, detail]);
}

export type ChartKind = 'bar' | 'line' | 'pie';
export interface ChartPoint {
  label: string;
  value: number;
}

export function chartPoints(summary: ToolTable, measure: string, kind: ChartKind): ChartPoint[] {
  if (summary.rows.length > 20)
    throw new TypeError('图表支持最多 20 个分组，请选择类别更少的字段。');
  const points = summary.rows.map((row) => {
    const value = row[measure ? 5 : 1];
    if (typeof value !== 'number')
      throw new TypeError('部分组没有可统计的数字，请改用记录数或核对数据。');
    return { label: display(row[0]) || '（空白）', value };
  });
  if (
    kind === 'pie' &&
    (points.some(({ value }) => value < 0) || !points.some(({ value }) => value > 0))
  ) {
    throw new TypeError('饼图需要非负数据，且至少一组大于零。');
  }
  return points;
}
