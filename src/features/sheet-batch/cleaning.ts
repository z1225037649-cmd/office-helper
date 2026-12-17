import type {
  SheetBatchPlan,
  SheetCellValue,
  SheetNumberFormat,
  SheetNumberFormats,
} from './types';
import { createProvenanceColumnNames } from './provenance';
import { serializeSheetBatchCsv } from './delimited';
import { parseSheetAmount, parseSheetDate } from '../sheet-tools/fields';

export type SheetCleaningRule =
  | 'trim-text-whitespace'
  | 'blank-text-to-empty'
  | 'normalize-amount'
  | 'normalize-date'
  | 'identifier-as-text';
export type SheetCleaningFieldType = 'amount' | 'date' | 'identifier';
export type SheetCleaningFields = Readonly<Record<string, SheetCleaningFieldType | undefined>>;

export const sheetCleaningRuleLabels: Readonly<Record<SheetCleaningRule, string>> = {
  'trim-text-whitespace': '去除文本首尾空格',
  'blank-text-to-empty': '将仅含空格的文本清为空字符串',
  'normalize-amount': '指定金额列转为数值并显示两位小数',
  'normalize-date': '指定日期列统一为年-月-日文本',
  'identifier-as-text': '指定编号列强制保留文本',
};

export interface SheetCleaningChange {
  readonly sourceFile: string;
  readonly sheetName: string;
  readonly selectedRange: string;
  readonly originalRecordNumber: number;
  readonly columnName: string;
  readonly oldValue: SheetCellValue;
  readonly newValue: SheetCellValue;
  readonly rule: SheetCleaningRule;
}

export interface SheetCleaningPreview {
  readonly rows: readonly (readonly SheetCellValue[])[];
  readonly numberFormats?: SheetNumberFormats;
  readonly changes: readonly SheetCleaningChange[];
  readonly issues: readonly SheetCleaningIssue[];
}

export interface SheetCleaningIssue {
  readonly sourceLabel: string;
  readonly originalRecordNumber: number;
  readonly columnName: string;
  readonly message: string;
}

function cleanValue(
  value: SheetCellValue,
  rules: ReadonlySet<SheetCleaningRule>,
): {
  value: SheetCellValue;
  rule?: SheetCleaningRule;
} {
  if (typeof value !== 'string') return { value };
  if (rules.has('blank-text-to-empty') && value.length > 0 && value.trim() === '') {
    return { value: '', rule: 'blank-text-to-empty' };
  }
  if (rules.has('trim-text-whitespace') && value.trim() !== value) {
    return { value: value.trim(), rule: 'trim-text-whitespace' };
  }
  return { value };
}

export function previewSheetCleaning(
  plan: SheetBatchPlan,
  selectedRules: readonly SheetCleaningRule[],
  fields: SheetCleaningFields = {},
): SheetCleaningPreview {
  const rules = new Set(selectedRules);
  const changes: SheetCleaningChange[] = [];
  const issues: SheetCleaningIssue[] = [];
  const numberFormats: (SheetNumberFormat | undefined)[][] = [];
  const rows = plan.rows.map((row) => {
    const formats = [...(row.numberFormats ?? [])];
    numberFormats.push(formats);
    const values = row.values.map((oldValue, columnIndex) => {
      const columnName = plan.columns[columnIndex] ?? `第 ${columnIndex + 1} 列`;
      const originalRecordNumber = row.provenance?.firstDataRow
        ? row.provenance.firstDataRow + row.originalRowIndex
        : row.originalRowIndex + 1;
      let cleaned = cleanValue(oldValue, rules);
      const fieldType = fields[columnName];
      const issue = (message: string) =>
        issues.push({ sourceLabel: row.sourceLabel, originalRecordNumber, columnName, message });
      if (oldValue !== null && oldValue !== undefined && oldValue !== '') {
        if (fieldType === 'amount') {
          const amount = parseSheetAmount(cleaned.value);
          if (amount) {
            cleaned = { value: amount.value, rule: 'normalize-amount' };
            formats[columnIndex] = '#,##0.00';
          } else {
            cleaned = { value: oldValue };
            issue('金额格式不明确、含编号特征或超出分精度范围，保留原值待复核。');
          }
        } else if (fieldType === 'date') {
          const date = parseSheetDate(cleaned.value);
          if (date) cleaned = { value: date, rule: 'normalize-date' };
          else {
            cleaned = { value: oldValue };
            issue('不是有效的年月日，未猜测日期或 Excel 序列号，保留原值待复核。');
          }
        } else if (fieldType === 'identifier') {
          if (typeof oldValue === 'string') cleaned = { value: oldValue };
          else if (typeof oldValue === 'number' && Number.isFinite(oldValue)) {
            cleaned = { value: String(oldValue), rule: 'identifier-as-text' };
            if (!Number.isSafeInteger(oldValue))
              issue(
                '原编号已为非安全整数或小数，现按文本保存；可能丢失的数字无法恢复，请核对原件。',
              );
          } else {
            cleaned = { value: oldValue };
            issue('编号不是文本或有限数值，保留原值待复核。');
          }
        }
      }
      const formatChanged = formats[columnIndex] !== row.numberFormats?.[columnIndex];
      if (cleaned.value === oldValue && !formatChanged) return oldValue;
      if (!cleaned.rule) return cleaned.value;
      const provenance = row.provenance;
      changes.push({
        sourceFile: provenance?.sourceFile ?? row.sourceLabel,
        sheetName: provenance?.sheetName ?? '',
        selectedRange: provenance?.selectedRange ?? '',
        originalRecordNumber,
        columnName,
        oldValue,
        newValue: cleaned.value,
        rule: cleaned.rule,
      });
      return cleaned.value;
    });
    return values;
  });
  return {
    rows,
    changes,
    issues,
    ...(numberFormats.some((row) => row.some(Boolean)) ? { numberFormats } : {}),
  };
}

export function serializeSheetCleaningCsv(
  plan: SheetBatchPlan,
  preview: SheetCleaningPreview,
): string {
  const provenance = createProvenanceColumnNames(plan.columns);
  const columns = [
    ...plan.columns,
    provenance.sourceFile,
    provenance.sheetName,
    provenance.selectedRange,
    provenance.originalRecordNumber,
  ];
  const rows = preview.rows.map((values, index) => {
    const row = plan.rows[index]!;
    const source = row.provenance?.sourceFile ?? row.sourceLabel;
    const sheet = row.provenance?.sheetName ?? '';
    const range = row.provenance?.selectedRange ?? '';
    const record = row.provenance?.firstDataRow
      ? row.provenance.firstDataRow + row.originalRowIndex
      : row.originalRowIndex + 1;
    return [...values, source, sheet, range, record];
  });
  return serializeSheetBatchCsv(columns, rows);
}

export function serializeSheetCleaningChangeLog(preview: SheetCleaningPreview): string {
  const rows = preview.changes.map((change) => [
    change.sourceFile,
    change.sheetName,
    change.selectedRange,
    change.originalRecordNumber,
    change.columnName,
    change.oldValue,
    change.newValue,
    sheetCleaningRuleLabels[change.rule],
  ]);
  return serializeSheetBatchCsv(
    ['来源文件', '来源工作表', '来源范围', '原始记录号', '列名', '原值', '新值', '规则'],
    rows,
  );
}
