import type { SheetBatchRecordOptions } from './records';
import type { SheetCleaningRule } from './cleaning';

export const maximumSheetBatchPresets = 20;
export const maximumSheetBatchPresetNameLength = 80;

const storageKey = 'office-helper.sheet-batch-presets.v1';
const validCleaningRules: readonly SheetCleaningRule[] = [
  'trim-text-whitespace',
  'blank-text-to-empty',
];

export interface SheetBatchPresetMapping {
  readonly sourceFile: string;
  readonly sheetName: string;
  readonly selectedRange: string;
  readonly sourceHeaders: readonly string[];
  readonly mappedHeaders: readonly string[];
}

export interface SheetBatchPresetSettings {
  readonly mappings: readonly SheetBatchPresetMapping[];
  readonly recordOptions: SheetBatchRecordOptions;
  readonly cleaningRules: readonly SheetCleaningRule[];
}

export interface SheetBatchPreset extends SheetBatchPresetSettings {
  readonly id: string;
  readonly name: string;
  readonly createdAt: string;
}

export interface SheetBatchPresetStorage {
  getItem(key: string): string | null;
  setItem(key: string, value: string): void;
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function hasExactKeys(value: Record<string, unknown>, expected: readonly string[]): boolean {
  const keys = Object.keys(value);
  return keys.length === expected.length && expected.every((key) => keys.includes(key));
}

function stringArray(value: unknown): value is string[] {
  return Array.isArray(value) && value.every((item) => typeof item === 'string');
}

function validMapping(value: unknown): value is SheetBatchPresetMapping {
  if (
    !isRecord(value) ||
    !hasExactKeys(value, [
      'sourceFile',
      'sheetName',
      'selectedRange',
      'sourceHeaders',
      'mappedHeaders',
    ])
  ) {
    return false;
  }
  if (
    typeof value.sourceFile !== 'string' ||
    typeof value.sheetName !== 'string' ||
    typeof value.selectedRange !== 'string' ||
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

function validSettings(value: unknown): value is SheetBatchPresetSettings {
  if (
    !isRecord(value) ||
    !hasExactKeys(value, ['mappings', 'recordOptions', 'cleaningRules']) ||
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

function validateName(name: string): string {
  const normalized = name.trim();
  if (!normalized) throw new TypeError('请输入方案名称。');
  if (normalized.length > maximumSheetBatchPresetNameLength) {
    throw new TypeError(`方案名称不能超过 ${maximumSheetBatchPresetNameLength} 个字符。`);
  }
  return normalized;
}

function parsePresets(value: string | null): SheetBatchPreset[] {
  if (value === null) return [];
  let parsed: unknown;
  try {
    parsed = JSON.parse(value);
  } catch {
    throw new TypeError('本地方案数据无法读取，已停止保存以保护已有方案。');
  }
  if (!Array.isArray(parsed) || parsed.length > maximumSheetBatchPresets) {
    throw new TypeError('本地方案数据结构无效，已停止保存以保护已有方案。');
  }
  const valid = parsed.every((preset) => {
    if (
      !isRecord(preset) ||
      !hasExactKeys(preset, [
        'id',
        'name',
        'createdAt',
        'mappings',
        'recordOptions',
        'cleaningRules',
      ]) ||
      typeof preset.id !== 'string' ||
      preset.id.length === 0 ||
      typeof preset.name !== 'string' ||
      preset.name.trim().length === 0 ||
      preset.name.length > maximumSheetBatchPresetNameLength ||
      typeof preset.createdAt !== 'string' ||
      !Number.isFinite(Date.parse(preset.createdAt))
    ) {
      return false;
    }

    return validSettings({
      mappings: preset.mappings,
      recordOptions: preset.recordOptions,
      cleaningRules: preset.cleaningRules,
    });
  });
  if (!valid) throw new TypeError('本地方案数据结构无效，已停止保存以保护已有方案。');
  const presets = parsed as SheetBatchPreset[];
  const ids = new Set(presets.map(({ id }) => id));
  const names = new Set(presets.map(({ name }) => name.trim().toLocaleLowerCase()));
  if (ids.size !== presets.length || names.size !== presets.length) {
    throw new TypeError('本地方案存在重复标识或名称，已停止保存以保护已有方案。');
  }
  return presets;
}

function readFromStorage(storage: SheetBatchPresetStorage): SheetBatchPreset[] {
  try {
    return parsePresets(storage.getItem(storageKey));
  } catch (error) {
    if (error instanceof TypeError) throw error;
    throw new TypeError('无法读取本地方案，请检查浏览器本地存储设置。');
  }
}

function writeToStorage(storage: SheetBatchPresetStorage, presets: readonly SheetBatchPreset[]) {
  try {
    storage.setItem(storageKey, JSON.stringify(presets));
  } catch {
    throw new TypeError('无法保存本地方案，请检查浏览器本地存储空间后重试。');
  }
}

export function readSheetBatchPresets(
  storage: SheetBatchPresetStorage,
): readonly SheetBatchPreset[] {
  return readFromStorage(storage);
}

export function saveSheetBatchPreset(
  storage: SheetBatchPresetStorage,
  name: string,
  settings: SheetBatchPresetSettings,
  id: string,
  createdAt = new Date().toISOString(),
): readonly SheetBatchPreset[] {
  const normalizedName = validateName(name);
  if (!validSettings(settings)) throw new TypeError('方案设置格式无效，未保存。');
  if (!id.trim() || !Number.isFinite(Date.parse(createdAt))) {
    throw new TypeError('方案标识或保存时间无效，未保存。');
  }

  const presets = readFromStorage(storage);
  if (presets.some((preset) => preset.id === id)) {
    throw new TypeError('方案标识重复，未保存。');
  }
  if (
    presets.some(
      (preset) => preset.name.trim().toLocaleLowerCase() === normalizedName.toLocaleLowerCase(),
    )
  ) {
    throw new TypeError('已有同名方案。请更改名称后再保存。');
  }
  if (presets.length >= maximumSheetBatchPresets) {
    throw new TypeError(`最多保存 ${maximumSheetBatchPresets} 个方案，请删除旧方案后再保存。`);
  }

  const savedSettings: SheetBatchPresetSettings = {
    mappings: settings.mappings.map((mapping) => ({
      sourceFile: mapping.sourceFile,
      sheetName: mapping.sheetName,
      selectedRange: mapping.selectedRange,
      sourceHeaders: [...mapping.sourceHeaders],
      mappedHeaders: [...mapping.mappedHeaders],
    })),
    recordOptions: {
      keyColumns: [...settings.recordOptions.keyColumns],
      requiredColumns: [...settings.recordOptions.requiredColumns],
      trimWhitespace: settings.recordOptions.trimWhitespace,
      ignoreCase: settings.recordOptions.ignoreCase,
      hasHeader: settings.recordOptions.hasHeader,
    },
    cleaningRules: [...settings.cleaningRules],
  };
  const next = [...presets, { ...savedSettings, id, name: normalizedName, createdAt }];
  writeToStorage(storage, next);
  return next;
}

export function deleteSheetBatchPreset(
  storage: SheetBatchPresetStorage,
  id: string,
): readonly SheetBatchPreset[] {
  const presets = readFromStorage(storage);
  const next = presets.filter((preset) => preset.id !== id);
  writeToStorage(storage, next);
  return next;
}
