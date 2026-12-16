import { sheetBatchOutputLimits } from '../sheet-batch/limits';
import type { SheetBatchPlan, SheetCellValue } from '../sheet-batch/types';
import { splitContacts } from './contacts';
import { blank, display, fieldIndex, result, withResults } from './tables';

export const cleaningLabels = {
  trim: '去掉文字首尾空格',
  date: '日期统一为年-月-日',
  mobile: '手机号码去区号、空格和连接符',
  amount: '金额去人民币符号和千位分隔，保留两位小数',
  half: '全角字母、数字、标点和空格转半角',
  full: '半角字母、数字、标点和空格转全角',
  special: '移除控制符、不可见字符和指定字符',
};
export const checkLabels = {
  id: '18 位居民身份证号码',
  mobile: '11 位大陆手机号',
  amount: '人民币金额（最多两位小数）',
  range: '人民币金额范围（含上下限）',
  date: '有效日期',
  contains: '自定义 · 包含文字',
  starts: '自定义 · 以指定文字开头',
  equals: '自定义 · 等于指定文字',
  length: '自定义 · 固定字符数',
};
export type CleaningRule = keyof typeof cleaningLabels;
export type CheckRule = keyof typeof checkLabels;

function halfWidth(text: string) {
  return text.replace(/[！-～　]/gu, (char) =>
    char === '　' ? ' ' : String.fromCharCode(char.charCodeAt(0) - 0xfee0),
  );
}

/** Calendar dates only; numeric spreadsheet serials and arbitrary IDs are never guessed. */
export function parseSheetDate(value: SheetCellValue): string | undefined {
  if (value instanceof Date) {
    if (Number.isFinite(value.getTime())) return value.toISOString().slice(0, 10);
    return undefined;
  }
  if (typeof value !== 'string') return undefined;
  const text = halfWidth(value)
    .replace(/[ \t\u00a0\u202f]/gu, '')
    .trim();
  const match = /^(\d{4})([-./])(\d{1,2})\2(\d{1,2})$/u.exec(text);
  const parts = match
    ? [match[1], match[3], match[4]]
    : (/^(\d{4})年(\d{1,2})月(\d{1,2})日$/u.exec(text)?.slice(1) ??
      /^(\d{4})(\d{2})(\d{2})$/u.exec(text)?.slice(1));
  if (!parts) return undefined;
  const [year, month, day] = parts.map(Number);
  if (!year || !month || !day || year < 1000) return undefined;
  const date = new Date(Date.UTC(year, month - 1, day));
  if (
    date.getUTCFullYear() !== year ||
    date.getUTCMonth() + 1 !== month ||
    date.getUTCDate() !== day
  )
    return undefined;
  return date.toISOString().slice(0, 10);
}

function normalizedAmount(text: string): string | undefined {
  const match = /^([+-]?)(?:[¥￥]?)((?:\d{1,3}(?:,\d{3})+|\d+))(?:\.(\d{1,2}))?元?$/u.exec(
    halfWidth(text)
      .replace(/[ \t\u00a0\u202f]/gu, '')
      .trim(),
  );
  if (!match) return undefined;
  const integer = match[2]!.replaceAll(',', '').replace(/^0+(?=\d)/u, '');
  return `${match[1] === '-' ? '-' : ''}${integer}.${(match[3] ?? '').padEnd(2, '0')}`;
}

export interface ParsedSheetAmount {
  readonly normalized: string;
  readonly cents: bigint;
  readonly value: number;
}

/**
 * Strict parser shared by batch and live WPS cleaning. Long or leading-zero IDs,
 * exponent notation and amounts that cannot retain exact cents stay unchanged.
 * The older field cleaner intentionally keeps its arbitrary-precision text output.
 */
export function parseSheetAmount(value: SheetCellValue): ParsedSheetAmount | undefined {
  if (typeof value !== 'string' && typeof value !== 'number') return undefined;
  if (typeof value === 'number' && !Number.isFinite(value)) return undefined;
  const text = halfWidth(String(value))
    .replace(/[ \t\u00a0\u202f]/gu, '')
    .trim();
  const digits = /^[+-]?[¥￥]?(\d[\d,]*)(?:\.\d{1,2})?元?$/u.exec(text)?.[1]?.replaceAll(',', '');
  if (!digits || digits.length > 15 || (digits.length > 1 && digits.startsWith('0')))
    return undefined;
  let normalized = normalizedAmount(text);
  if (!normalized) return undefined;
  const cents = BigInt(normalized.replace('.', ''));
  if (cents > BigInt(Number.MAX_SAFE_INTEGER) || cents < BigInt(Number.MIN_SAFE_INTEGER))
    return undefined;
  if (cents === 0n) normalized = '0.00';
  const number = Number(normalized);
  if (
    !Number.isFinite(number) ||
    number.toFixed(2) !== normalized ||
    normalizedAmount(String(number)) !== normalized
  )
    return undefined;
  return { normalized, cents, value: number };
}

export function validId(text: string) {
  if (
    !/^[1-9]\d{16}[\dXx]$/u.test(text) ||
    !parseSheetDate(text.slice(6, 14)) ||
    text.slice(14, 17) === '000'
  )
    return false;
  const weights = [7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2];
  const sum = weights.reduce((acc, weight, i) => acc + Number(text[i]) * weight, 0);
  return '10X98765432'[sum % 11] === text[17]!.toUpperCase();
}

const mobileFormat = /^1[3-9]\d{9}$/u;

export function prepareFieldCleaning(
  plan: SheetBatchPlan,
  field: string,
  rule: CleaningRule,
  remove = '',
) {
  const column = fieldIndex(plan.columns, field);
  const characters = new Set(remove);
  function clean(value: SheetCellValue) {
    const text = display(value);
    switch (rule) {
      case 'trim':
        return typeof value === 'string' ? text.trim() : value;
      case 'date':
        return parseSheetDate(value);
      case 'mobile': {
        const digits = halfWidth(text)
          .replace(/[\s-]/gu, '')
          .replace(/^(?:\+86|0086|86)(?=1\d{10}$)/u, '');
        return mobileFormat.test(digits) ? digits : undefined;
      }
      case 'amount':
        return normalizedAmount(halfWidth(text).trim());
      case 'half':
        return typeof value === 'string' ? halfWidth(text) : value;
      case 'full':
        return typeof value === 'string'
          ? text.replace(/[ -~]/gu, (char) =>
              char === ' ' ? '　' : String.fromCharCode(char.charCodeAt(0) + 0xfee0),
            )
          : value;
      case 'special':
        return typeof value === 'string'
          ? Array.from(text)
              .filter((char) => !/[\p{Cc}\u200B\u2060\uFEFF]/u.test(char) && !characters.has(char))
              .join('')
          : value;
    }
  }
  let changed = 0;
  const invalid = new Set<number>();
  const sheet = withResults(plan, '清洗结果', [`清洗后 · ${field}`, '处理情况'], (row, index) => {
    const before = row[column];
    if (before == null || before === '') return [before, '空白'];
    const after = clean(before);
    if (after == null) {
      invalid.add(index);
      return [before, '无法转换，保留原值'];
    }
    if (after === before) return [before, '相同'];
    changed++;
    return [after, '已转换'];
  });
  const summary = `已转换 ${changed} 行，${invalid.size} 行无法转换。`;
  return { sheet, summary, invalid };
}

export function cleanField(plan: SheetBatchPlan, field: string, rule: CleaningRule, remove = '') {
  const { sheet, summary } = prepareFieldCleaning(plan, field, rule, remove);
  return result(`${summary}日期、手机和金额结果按文本保存。`, [sheet]);
}

function parseMoneyRange(minimum: string, maximum: string) {
  const lower = normalizedAmount(halfWidth(minimum).trim());
  const upper = normalizedAmount(halfWidth(maximum).trim());
  if (!lower || !upper) throw new TypeError('请填入有效的金额上下限，最多两位小数。');
  const min = BigInt(lower.replace('.', ''));
  const max = BigInt(upper.replace('.', ''));
  if (min > max) throw new TypeError('金额下限不能大于上限。');
  return (text: string) => {
    const amount = normalizedAmount(halfWidth(text).trim());
    if (!amount) return '请核对金额、千位分隔或小数位数';
    const cents = BigInt(amount.replace('.', ''));
    return cents < min || cents > max ? `金额超出 ${lower} 至 ${upper} 元的范围` : '';
  };
}

export function checkField(
  plan: SheetBatchPlan,
  field: string,
  rule: CheckRule,
  argument = '',
  maximum = '',
) {
  const column = fieldIndex(plan.columns, field);
  const checkRange = rule === 'range' ? parseMoneyRange(argument, maximum) : undefined;
  if (['contains', 'starts', 'equals'].includes(rule) && !argument)
    throw new TypeError('请填写要检查的文字。');
  if (rule === 'length' && (!/^[1-9]\d*$/u.test(argument) || Number(argument) > 32767))
    throw new TypeError('请输入 1 至 32767 之间的字符数。');
  function reason(value: SheetCellValue) {
    if (blank(value)) return '未填写';
    const text = display(value);
    switch (rule) {
      case 'id':
        return validId(text) ? '' : '请核对位数、出生日期、顺序码及校验码';
      case 'mobile':
        return mobileFormat.test(text) ? '' : '请核对手机号格式';
      case 'date':
        return parseSheetDate(value) ? '' : '请核对年月日及分隔符';
      case 'amount':
        return normalizedAmount(text) ? '' : '请核对金额、千位分隔或小数位数';
      case 'range':
        return checkRange!(text);
      case 'contains':
        return text.includes(argument) ? '' : `缺少“${argument}”`;
      case 'starts':
        return text.startsWith(argument) ? '' : `开头应为“${argument}”`;
      case 'equals':
        return text === argument ? '' : `应等于“${argument}”`;
      case 'length':
        return Array.from(text).length === Number(argument) ? '' : `应为 ${argument} 个字符`;
    }
  }
  let problems = 0;
  const sheet = withResults(plan, '字段检查', [`检查 · ${field}`, '原因'], (row) => {
    const issue = reason(row[column]);
    if (issue) problems++;
    return [issue ? '待核对' : '通过', issue];
  });
  return result(`已检查 ${sheet.rows.length} 行，其中 ${problems} 行待核对。`, [sheet]);
}

export const operationLabels = {
  sequence: '按当前顺序编序号',
  fill: '用上方的值填空白',
  constant: '用指定文字填空白',
  join: '按选择顺序合并多列',
  contact: '智能拆分姓名和地址',
  split: '按分隔符拆列',
};
export type FieldOperation = keyof typeof operationLabels;

export function editFields(
  plan: SheetBatchPlan,
  operation: FieldOperation,
  field: string,
  second: string | readonly string[],
  argument: string,
) {
  const name = operationLabels[operation];
  if (operation === 'sequence') {
    return result(`已编排 ${plan.rows.length} 条序号。`, [
      withResults(plan, name, ['序号'], (_, i) => [i + 1]),
    ]);
  }
  if (operation === 'join') {
    const fields = [field, ...(typeof second === 'string' ? [second] : second)];
    if (fields.length < 2 || new Set(fields).size !== fields.length)
      throw new TypeError('请选择至少两个不同的字段。');
    const indexes = fields.map((value) => fieldIndex(plan.columns, value));
    const sheet = withResults(plan, name, [fields.join(' + ')], (row) => [
      indexes
        .map((index) => row[index])
        .filter((v) => !blank(v))
        .map(display)
        .join(argument),
    ]);
    return result(`已合并 ${sheet.rows.length} 行，空白项跳过。`, [sheet]);
  }
  if (operation === 'contact') return splitContacts(plan, field);
  const column = fieldIndex(plan.columns, field);
  if (operation === 'split') {
    if (!argument) throw new TypeError('请输入一个分隔符。');
    let count = 1;
    const parts = plan.rows.map(({ values }) => {
      const items = display(values[column]).split(argument, sheetBatchOutputLimits.maximumColumns);
      count = Math.max(count, items.length);
      if (count + plan.columns.length + 4 > sheetBatchOutputLimits.maximumColumns)
        throw new TypeError('拆分后超过 200 列，请换一个分隔符。');
      return items;
    });
    const headings = Array.from({ length: count }, (_, i) => `${field} · ${i + 1}`);
    const sheet = withResults(plan, name, headings, (_, index) =>
      headings.map((_, i) => parts[index]![i]),
    );
    return result(`拆成 ${count} 列，保留连续分隔符之间的空白。`, [sheet]);
  }
  if (operation === 'constant' && !argument.trim()) throw new TypeError('请输入要填入的文字。');
  let previous: SheetCellValue;
  let filled = 0;
  const sheet = withResults(plan, name, [`填充后 · ${field}`], (row, index) => {
    if (plan.rows[index]?.sourceLabel !== plan.rows[index - 1]?.sourceLabel) previous = undefined;
    const current = row[column];
    if (!blank(current)) {
      previous = current;
      return [current];
    }
    const replacement = operation === 'constant' ? argument : previous;
    if (!blank(replacement)) filled++;
    return [replacement ?? current];
  });
  return result(`已填充 ${filled} 个空白。向下填充按各自来源计算。`, [sheet]);
}
