import type { SheetBatchRecordOptions } from './records';
import type { SheetCleaningFields, SheetCleaningRule } from './cleaning';
import {
  createPresetLibrary,
  hasExactKeys,
  isRecord,
  maximumPresets,
  maximumPresetNameLength,
  type NamedPreset,
} from '../../services/preset-library';

export const maximumSheetBatchPresets = maximumPresets;
export const maximumSheetBatchPresetNameLength = maximumPresetNameLength;
const validCleaningRules: readonly SheetCleaningRule[] = [
  'trim-text-whitespace',
  'blank-text-to-empty',
];

export interface SheetBatchPresetMapping {
  readonly sourceFile?: string;
  readonly sheetName?: string;
  readonly selectedRange?: string;
  readonly sourceHeaders: readonly string[];
  readonly mappedHeaders: readonly string[];
}

export interface SheetBatchPresetSettings {
  readonly mappings: readonly SheetBatchPresetMapping[];
  readonly recordOptions: SheetBatchRecordOptions;
  readonly cleaningRules: readonly SheetCleaningRule[];
  readonly cleaningFields?: SheetCleaningFields;
}

export type SheetBatchPreset = NamedPreset<SheetBatchPresetSettings>;
export type SheetBatchPresetStorage = Pick<Storage, 'getItem' | 'setItem'>;

function stringArray(value: unknown): value is string[] {
  return Array.isArray(value) && value.every((item) => typeof item === 'string');
}

function validMapping(value: unknown): value is SheetBatchPresetMapping {
  if (!isRecord(value)) return false;
  const columns = ['sourceHeaders', 'mappedHeaders'];
  const legacy = ['sourceFile', 'sheetName', 'selectedRange'];
  if (
    !hasExactKeys(value, columns) &&
    !(
      hasExactKeys(value, [...columns, ...legacy]) &&
      legacy.every((key) => typeof value[key] === 'string')
    )
  )
    return false;
  if (
    !stringArray(value.sourceHeaders) ||
    !stringArray(value.mappedHeaders) ||
    value.sourceHeaders.length === 0 ||
    value.sourceHeaders.length !== value.mappedHeaders.length
  ) {
    return false;
  }
  const outputHeaders = value.mappedHeaders.map((header) => header.trim());
  return outputHeaders.every(Boolean) && new Set(outputHeaders).size === outputHeaders.length;
}

function validSettings(
  value: Record<string, unknown>,
): value is SheetBatchPresetSettings & Record<string, unknown> {
  const keys = ['mappings', 'recordOptions', 'cleaningRules'];
  if (Object.hasOwn(value, 'cleaningFields')) {
    keys.push('cleaningFields');
    if (
      !isRecord(value.cleaningFields) ||
      !Object.entries(value.cleaningFields).every(
        ([column, field]) =>
          column.trim() && (field === 'amount' || field === 'date' || field === 'identifier'),
      )
    )
      return false;
  }
  if (
    !hasExactKeys(value, keys) ||
    !Array.isArray(value.mappings) ||
    !value.mappings.every(validMapping)
  ) {
    return false;
  }
  if (!isRecord(value.recordOptions)) return false;
  const options = value.recordOptions;
  if (
    !hasExactKeys(options, [
      'keyColumns',
      'requiredColumns',
      'trimWhitespace',
      'ignoreCase',
      'hasHeader',
    ]) ||
    !stringArray(options.keyColumns) ||
    !stringArray(options.requiredColumns) ||
    typeof options.trimWhitespace !== 'boolean' ||
    typeof options.ignoreCase !== 'boolean' ||
    typeof options.hasHeader !== 'boolean' ||
    !Array.isArray(value.cleaningRules) ||
    !value.cleaningRules.every(
      (rule): rule is SheetCleaningRule =>
        typeof rule === 'string' && validCleaningRules.includes(rule as SheetCleaningRule),
    )
  ) {
    return false;
  }
  return true;
}

export const sheetPresetLibrary = createPresetLibrary<SheetBatchPresetSettings>(
  'office-helper.sheet-batch-presets.v1',
  (settings) => {
    if (!validSettings(settings)) throw new TypeError('方案设置格式无效，未保存。');
    return {
      mappings: settings.mappings.map((mapping) => ({
        ...mapping,
        sourceHeaders: [...mapping.sourceHeaders],
        mappedHeaders: [...mapping.mappedHeaders],
      })),
      recordOptions: {
        ...settings.recordOptions,
        keyColumns: [...settings.recordOptions.keyColumns],
        requiredColumns: [...settings.recordOptions.requiredColumns],
      },
      cleaningRules: [...settings.cleaningRules],
      cleaningFields: { ...settings.cleaningFields },
    };
  },
);

export const readSheetBatchPresets = sheetPresetLibrary.read;
export const saveSheetBatchPreset = sheetPresetLibrary.save;
export const updateSheetBatchPreset = sheetPresetLibrary.update;
export const deleteSheetBatchPreset = sheetPresetLibrary.remove;

export function rebindSheetHeaders(
  mappings: readonly SheetBatchPresetMapping[],
  headers: readonly string[],
  provenance: { sourceFile: string; sheetName: string; selectedRange: string },
): string[] | undefined {
  const exact = mappings.filter(
    (mapping) =>
      mapping.sourceFile === provenance.sourceFile &&
      mapping.sheetName === provenance.sheetName &&
      mapping.selectedRange === provenance.selectedRange &&
      mapping.sourceHeaders.length === headers.length &&
      mapping.sourceHeaders.every((header, index) => header === headers[index]),
  );
  if (exact.length === 1) return [...exact[0]!.mappedHeaders];
  const current = new Set(headers);
  if (!mappings.length) return undefined;
  if (current.size !== headers.length || headers.some((header) => !header.trim()))
    throw new TypeError('来源表头重复或为空，请先手动核对列映射。');
  const matches = mappings.filter(({ sourceHeaders }) =>
    sourceHeaders.every((header) => current.has(header)),
  );
  const full = matches.filter(({ sourceHeaders }) => sourceHeaders.length === headers.length);
  let result: string[] | undefined;
  for (const mapping of full.length ? full : matches) {
    const aliases = new Map(
      mapping.sourceHeaders.map((header, index) => [header, mapping.mappedHeaders[index]!]),
    );
    const mapped = headers.map((header) => aliases.get(header) ?? header);
    if (
      aliases.size !== mapping.sourceHeaders.length ||
      (result && mapped.some((header, index) => header !== result![index]))
    )
      throw new TypeError('同一组表头对应多种列映射，请先手动核对列映射。');
    if (new Set(mapped.map((header) => header.trim())).size !== mapped.length)
      throw new TypeError('新增列与方案映射后的列名重复，请核对表头。');
    result = mapped;
  }
  return result;
}
