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
    const digits = value
      .trim()
      .replace('.', '')
      .replace(/^[+-]?0*/u, '');
    if (
      Math.abs(number) > Number.MAX_SAFE_INTEGER ||
      /[1-9]/u.test(digits.slice(15)) ||
      (number === 0 && digits.length)
    )
      throw new TypeError(
        '数字文本超出 Excel 可可靠统计的精度，请核对超过 15 位有效数字或超出范围的值。',
      );
    return number;
  }
  return undefined;
}

function sum(numbers: readonly number[]) {
  // Accumulate decimal digits before rounding back to a worksheet number. In particular,
  // 0.1 + 0.2 - 0.3 must not leave a tiny denominator for the percentage column.
  let total = 0n;
  let places = 0;
  for (const number of numbers) {
    const [mantissa = '', exponent = '0'] = String(number).split('e');
    const decimals = (mantissa.split('.')[1]?.length ?? 0) - Number(exponent);
    if (decimals > places) {
      total *= 10n ** BigInt(decimals - places);
      places = decimals;
    }
    total += BigInt(mantissa.replace('.', '')) * 10n ** BigInt(places - decimals);
  }
  const value = Number(`${total}e-${places}`);
  if (!Number.isFinite(value)) throw new TypeError('合计超出可计算的数值范围。');
  return value;
}

function midpoint(left: number, right: number) {
  if (Math.max(Math.abs(left), Math.abs(right)) > Number.MAX_VALUE / 2) return left / 2 + right / 2;
  return sum([left, right]) / 2;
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
      const median = n % 2 ? numbers[mid] : midpoint(numbers[mid - 1]!, numbers[mid]!);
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
