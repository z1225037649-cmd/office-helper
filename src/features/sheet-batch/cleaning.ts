import type { SheetBatchPlan, SheetCellValue } from './types';
import { createProvenanceColumnNames } from './provenance';
import { serializeSheetBatchCsv } from './delimited';

export type SheetCleaningRule = 'trim-text-whitespace' | 'blank-text-to-empty';

export const sheetCleaningRuleLabels: Readonly<Record<SheetCleaningRule, string>> = {
  'trim-text-whitespace': '去除文本首尾空格',
  'blank-text-to-empty': '将仅含空格的文本清为空字符串',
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
  readonly changes: readonly SheetCleaningChange[];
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
): SheetCleaningPreview {
  const rules = new Set(selectedRules);
  const changes: SheetCleaningChange[] = [];
  const rows = plan.rows.map((row) => {
    const values = row.values.map((oldValue, columnIndex) => {
      const cleaned = cleanValue(oldValue, rules);
      if (!cleaned.rule) return cleaned.value;
      const provenance = row.provenance;
      changes.push({
        sourceFile: provenance?.sourceFile ?? row.sourceLabel,
        sheetName: provenance?.sheetName ?? '',
        selectedRange: provenance?.selectedRange ?? '',
        originalRecordNumber: provenance?.firstDataRow
          ? provenance.firstDataRow + row.originalRowIndex
          : row.originalRowIndex + 1,
        columnName: plan.columns[columnIndex] ?? `第 ${columnIndex + 1} 列`,
        oldValue,
        newValue: cleaned.value,
        rule: cleaned.rule,
      });
      return cleaned.value;
    });
    return values;
  });
  return { rows, changes };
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
