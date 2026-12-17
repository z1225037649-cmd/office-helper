import type {
  SelectionSnapshot,
  SheetCleanOptions,
  SheetFinanceActionPlan,
  SheetFormulaInput,
} from '../../core/contracts';
import { HelperError } from '../../core/errors';
import { generateFormula } from '../sheet-tools/formulas';
import { parseSheetAmount, parseSheetDate } from '../sheet-tools/fields';

export const amountNumberFormat = '#,##0.00';
export const dateTextFormat = '@';

export function formulaFromInput(input: SheetFormulaInput): string {
  if (!input || typeof input !== 'object')
    throw new HelperError('INVALID_PLAN', '请填写公式要求。');
  let request: string;
  switch (input.mode) {
    case 'phrase':
      request = input.request;
      break;
    case 'aggregate': {
      const operations = {
        SUM: '求和',
        AVERAGE: '平均值',
        COUNT: '计数',
        MAX: '最大值',
        MIN: '最小值',
      };
      if (!Object.hasOwn(operations, input.operation))
        throw new HelperError('INVALID_PLAN', '请选择计算方式。');
      request = `${operations[input.operation]} ${input.range}`;
      break;
    }
    case 'lookup':
      request = `查找 ${input.key} 在 ${input.searchRange} 返回 ${input.returnRange}`;
      break;
    case 'sumifs':
    case 'countifs':
      if (
        !Array.isArray(input.conditions) ||
        input.conditions.length < 1 ||
        input.conditions.length > 5 ||
        input.conditions.some(
          (c) =>
            !c ||
            typeof c.range !== 'string' ||
            typeof c.condition !== 'string' ||
            !c.range.trim() ||
            !c.condition.trim(),
        )
      )
        throw new HelperError('INVALID_PLAN', '请填写 1 到 5 个完整条件。');
      request =
        input.mode === 'sumifs'
          ? `条件求和 ${input.conditions.map((c) => `${c.range} ${c.condition}`).join(' 且 ')} 求和 ${input.sumRange}`
          : `条件计数 ${input.conditions.map((c) => `${c.range} ${c.condition}`).join(' 且 ')}`;
      break;
    case 'duplicate':
      request = `条件计数 ${input.range} 等于 ${input.key}`;
      break;
    default:
      throw new HelperError('INVALID_PLAN', '请选择支持的公式方式。');
  }
  if (typeof request !== 'string') throw new HelperError('INVALID_PLAN', '请填写完整公式要求。');
  try {
    return generateFormula(request);
  } catch (error) {
    throw new HelperError(
      'INVALID_PLAN',
      error instanceof Error ? error.message : '无法识别公式要求。',
    );
  }
}

export function requireSheetWrite(selection: SelectionSnapshot) {
  const state = selection.sheetWrite;
  const values = selection.values;
  if (selection.kind !== 'sheet' || !state || !values?.length || !values[0]?.length)
    throw new HelperError('UNAVAILABLE', '请在 WPS 表格中选择连续单元格，并重新打开此功能。');
  const columns = values[0].length;
  if (state.merged || state.protected || state.readOnly)
    throw new HelperError(
      'UNAVAILABLE',
      '合并单元格、只读或受保护的工作表不能写入，请先在 WPS 中处理。',
    );
  if (
    values.some((row) => row.length !== columns) ||
    state.formulas.length !== values.length ||
    state.numberFormats.length !== values.length ||
    state.errors?.length !== values.length ||
    state.formulas.some(
      (row) => row.length !== columns || row.some((v) => typeof v !== 'string'),
    ) ||
    state.numberFormats.some(
      (row) => row.length !== columns || row.some((v) => typeof v !== 'string' || !v),
    ) ||
    state.errors.some((row) => row.length !== columns || row.some((v) => typeof v !== 'boolean')) ||
    state.columnWidths.length !== columns ||
    state.columnWidths.some((v) => !Number.isFinite(v) || v < 0)
  )
    throw new HelperError(
      'UNAVAILABLE',
      '当前版本无法完整读取值、公式、数字格式或列宽，暂不能安全写入。',
    );
  return { state, values, columns };
}

function validateCleanSelection(
  selection: SelectionSnapshot,
  options: SheetCleanOptions,
  emptyColumnMessage: string,
) {
  const { values, state, columns } = requireSheetWrite(selection);
  if (
    !options ||
    typeof options.hasHeader !== 'boolean' ||
    !Array.isArray(options.columns) ||
    !options.columns.length ||
    new Set(options.columns).size !== options.columns.length ||
    options.columns.some((c) => !Number.isInteger(c) || c < 0 || c >= columns)
  )
    throw new HelperError('INVALID_PLAN', emptyColumnMessage);
  return { values, state };
}

export function cleanAmountCells(selection: SelectionSnapshot, options: SheetCleanOptions) {
  const { values, state } = validateCleanSelection(selection, options, '请明确选择至少一列金额。');
  const cells: Extract<SheetFinanceActionPlan, { type: 'sheet.cleanValues' }>['cells'] = [];
  const kept = { formulas: 0, identifiers: 0, other: 0, blank: 0 };
  for (let row = options.hasHeader ? 1 : 0; row < values.length; row++) {
    for (const column of options.columns) {
      const value = values[row]![column];
      if (state.formulas[row]![column]) {
        kept.formulas++;
        continue;
      }
      // Native Value2 encodes dates and errors as numbers on some WPS versions.
      const formatTokens = state.numberFormats[row]![column]!.replace(
        /"[^"]*"|\\.|_.|\*.|\[[^\]]*\]/gu,
        '',
      ).toLowerCase();
      if (state.errors[row]![column] || /[ymdhs]/u.test(formatTokens)) {
        kept.other++;
        continue;
      }
      if (value === null || value === '') {
        kept.blank++;
        continue;
      }
      if (typeof value !== 'string' && typeof value !== 'number') {
        kept.other++;
        continue;
      }
      const compact = typeof value === 'string' ? value.normalize('NFKC').replace(/\s/gu, '') : '';
      if (/^[+-]?(?:0\d+|\d{16,})$/u.test(compact)) {
        kept.identifiers++;
        continue;
      }
      const parsed = parseSheetAmount(value);
      if (!parsed) {
        kept.other++;
        continue;
      }
      if (value !== parsed.value || state.numberFormats[row]![column] !== amountNumberFormat)
        cells.push({ row, column, value: parsed.value });
    }
  }
  return { cells, kept };
}

export function cleanDateCells(selection: SelectionSnapshot, options: SheetCleanOptions) {
  const { values, state } = validateCleanSelection(selection, options, '请明确选择至少一列日期。');
  const cells: Extract<SheetFinanceActionPlan, { type: 'sheet.cleanDates' }>['cells'] = [];
  const kept = { formulas: 0, other: 0, blank: 0 };
  for (let row = options.hasHeader ? 1 : 0; row < values.length; row++) {
    for (const column of options.columns) {
      const value = values[row]![column];
      if (state.formulas[row]![column]) {
        kept.formulas++;
        continue;
      }
      if (state.errors[row]![column]) {
        kept.other++;
        continue;
      }
      if (value === null || value === '') {
        kept.blank++;
        continue;
      }
      const parsed = parseSheetDate(value);
      if (!parsed) {
        kept.other++;
        continue;
      }
      if (value !== parsed || state.numberFormats[row]![column] !== dateTextFormat)
        cells.push({ row, column, value: parsed });
    }
  }
  return { cells, kept };
}

export function validateSheetFinancePlan(
  plan: SheetFinanceActionPlan,
  selection: SelectionSnapshot,
) {
  const { values } = requireSheetWrite(selection);
  if (plan.type === 'sheet.writeFormula') {
    if (values.length !== 1 || values[0]!.length !== 1)
      throw new HelperError('INVALID_PLAN', '公式只写入当前一个单元格，请先选择结果格。');
    if (selection.sheetWrite!.errors[0]![0] && !selection.sheetWrite!.formulas[0]![0])
      throw new HelperError('UNAVAILABLE', '当前格含有无法完整恢复的原生错误值，请另选结果格。');
    if (plan.formula !== formulaFromInput(plan.input))
      throw new HelperError('INVALID_PLAN', '公式与预览要求不一致，请重新生成。');
    return;
  }
  if (plan.type === 'sheet.cleanDates') {
    if (
      !Array.isArray(plan.cells) ||
      !plan.cells.length ||
      JSON.stringify(plan.cells) !== JSON.stringify(cleanDateCells(selection, plan.options).cells)
    )
      throw new HelperError('INVALID_PLAN', '日期清洗计划与原选区不一致，请重新预览。');
    return;
  }
  if (
    plan.type !== 'sheet.cleanValues' ||
    !Array.isArray(plan.cells) ||
    !plan.cells.length ||
    JSON.stringify(plan.cells) !== JSON.stringify(cleanAmountCells(selection, plan.options).cells)
  )
    throw new HelperError('INVALID_PLAN', '金额清洗计划与原选区不一致，请重新预览。');
}
