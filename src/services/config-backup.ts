import { sheetPresetLibrary, type SheetBatchPreset } from '../features/sheet-batch/presets';
import { pdfPresetLibrary } from '../features/file-tools/pdf-presets';
import { auditPresetLibrary } from '../features/word-tools/audit-presets';
import type { PresetLibrary, NamedPreset } from './preset-library';
import {
  documentTemplateLibraryKey,
  documentTemplateLibraryLimit,
  parseSavedDocxTemplates,
  readSavedDocxTemplates,
  writeSavedDocxTemplates,
  type SavedDocxTemplate,
} from '../features/document-template/authoring';
import {
  bankRuleLimits,
  bankRulesStorageKey,
  readBankRules,
  saveBankRules,
  validateBankRules,
  type BankRule,
} from '../features/sheet-tools/bank-rules';
import {
  maximumPinnedFeatures,
  pinnedFeaturesStorageKey,
  readPinnedFeatureIds,
  writePinnedFeatureIds,
} from './pinned-features';

export interface LocalConfigBackup {
  readonly schemaVersion: 1 | 2;
  readonly sheetPresets: SheetBatchPreset[];
  readonly auditPresets: ReturnType<typeof auditPresetLibrary.read>;
  readonly pdfPresets: ReturnType<typeof pdfPresetLibrary.read>;
  readonly product: 'office-helper';
  readonly exportedAt: string;
  readonly templates: readonly SavedDocxTemplate[];
  readonly bankRules: readonly BankRule[];
  readonly pinnedFeatures: readonly string[];
}

export type LocalConfigStorage = Pick<Storage, 'getItem' | 'setItem' | 'removeItem'>;

export const localConfigBackupLimits = {
  maxBytes: 512_000,
} as const;

function portableSheets(items: SheetBatchPreset[]) {
  return items.map((item) => ({
    ...item,
    mappings: item.mappings.map(({ sourceHeaders, mappedHeaders }) => ({
      sourceHeaders,
      mappedHeaders,
    })),
  }));
}

function checkSize(text: string) {
  if (new TextEncoder().encode(text).byteLength > localConfigBackupLimits.maxBytes)
    throw new TypeError('配置备份文件过大，最多支持 500 KB。');
}

export function createLocalConfigBackup(
  storage: Pick<Storage, 'getItem'>,
  now = Date.now(),
): LocalConfigBackup {
  return {
    schemaVersion: 2,
    sheetPresets: portableSheets(sheetPresetLibrary.read(storage)),
    auditPresets: auditPresetLibrary.read(storage),
    pdfPresets: pdfPresetLibrary.read(storage),
    product: 'office-helper',
    exportedAt: new Date(now).toISOString(),
    templates: readSavedDocxTemplates(storage),
    bankRules: readBankRules(storage),
    pinnedFeatures: readPinnedFeatureIds(storage),
  };
}

export function serializeLocalConfigBackup(
  storage: Pick<Storage, 'getItem'>,
  now = Date.now(),
): string {
  const json = JSON.stringify(createLocalConfigBackup(storage, now));
  checkSize(json);
  return json;
}

export function parseLocalConfigBackup(rawText: string): LocalConfigBackup {
  if (typeof rawText !== 'string' || !rawText.trim())
    throw new TypeError('配置备份文件为空，请重新选择。');
  checkSize(rawText);
  let parsed: unknown;
  try {
    parsed = JSON.parse(rawText.replace(/^\uFEFF/u, ''));
  } catch {
    throw new TypeError('配置备份文件不是有效的 JSON。');
  }
  if (typeof parsed !== 'object' || parsed === null || Array.isArray(parsed))
    throw new TypeError('配置备份格式无效。');
  const record = parsed as Record<string, unknown>;
  const expectedKeys = [
    'schemaVersion',
    'product',
    'exportedAt',
    'templates',
    'bankRules',
    'pinnedFeatures',
  ];
  if (record.schemaVersion === 2) expectedKeys.push('sheetPresets', 'auditPresets', 'pdfPresets');
  if (
    Object.keys(record).length !== expectedKeys.length ||
    !expectedKeys.every((key) => Object.hasOwn(record, key))
  )
    throw new TypeError('配置备份字段不完整或包含未知字段。');
  if (
    (record.schemaVersion !== 1 && record.schemaVersion !== 2) ||
    record.product !== 'office-helper'
  )
    throw new TypeError('配置备份版本不受支持。');
  if (typeof record.exportedAt !== 'string' || Number.isNaN(Date.parse(record.exportedAt)))
    throw new TypeError('配置备份导出时间无效。');
  const templates = parseSavedDocxTemplates({ schemaVersion: 1, templates: record.templates });
  const bankRules = validateBankRules(record.bankRules);
  if (
    !Array.isArray(record.pinnedFeatures) ||
    record.pinnedFeatures.length > maximumPinnedFeatures ||
    record.pinnedFeatures.some(
      (item) => typeof item !== 'string' || !item.trim() || item.length > 100,
    )
  )
    throw new TypeError('常用功能列表无效。');
  const pinnedFeatures = [...new Set(record.pinnedFeatures.map((item) => item.trim()))];
  return {
    schemaVersion: record.schemaVersion,
    sheetPresets:
      record.schemaVersion === 2
        ? portableSheets(sheetPresetLibrary.parse(record.sheetPresets))
        : [],
    auditPresets: record.schemaVersion === 2 ? auditPresetLibrary.parse(record.auditPresets) : [],
    pdfPresets: record.schemaVersion === 2 ? pdfPresetLibrary.parse(record.pdfPresets) : [],
    product: 'office-helper',
    exportedAt: record.exportedAt,
    templates,
    bankRules,
    pinnedFeatures,
  };
}

function mergeById<Item extends { id: string }>(
  existing: readonly Item[],
  incoming: readonly Item[],
) {
  const items = new Map(existing.map((item) => [item.id, item]));
  for (const item of incoming) items.set(item.id, item);
  return [...items.values()];
}

function commitChanges(storage: LocalConfigStorage, changes: Map<string, string | null>) {
  const original = new Map<string, string | null>();
  function write(key: string, value: string | null) {
    if (value === null) storage.removeItem(key);
    else storage.setItem(key, value);
  }
  try {
    for (const [key, value] of changes) {
      const before = storage.getItem(key);
      if (before === value) continue;
      write(key, value);
      original.set(key, before);
    }
  } catch {
    let failed = false;
    for (const [key, value] of [...original].reverse()) {
      try {
        write(key, value);
      } catch {
        failed = true;
      }
    }
    throw new TypeError(
      failed
        ? '恢复本机配置失败，请检查存储空间并从备份还原。'
        : '无法写入本机配置，已撤销本次更改。',
    );
  }
}

export function importLocalConfigBackup(
  storage: LocalConfigStorage,
  rawText: string,
  mode: 'merge' | 'replace' = 'merge',
) {
  const incoming = parseLocalConfigBackup(rawText);
  const merge = mode === 'merge';
  const templates = merge
    ? mergeById(readSavedDocxTemplates(storage), incoming.templates)
    : incoming.templates;
  const rules = merge ? mergeById(readBankRules(storage), incoming.bankRules) : incoming.bankRules;
  const pinned = merge
    ? [...new Set([...readPinnedFeatureIds(storage), ...incoming.pinnedFeatures])].slice(
        0,
        maximumPinnedFeatures,
      )
    : incoming.pinnedFeatures;
  if (templates.length > documentTemplateLibraryLimit || rules.length > bankRuleLimits.rules)
    throw new TypeError('合并后模板或流水规则数量超过上限，请先删除旧配置或改用覆盖导入。');
  const changes = new Map<string, string | null>();
  const staged = {
    getItem: (key: string) => storage.getItem(key),
    setItem: (key: string, value: string) => {
      changes.set(key, value);
    },
  };
  writeSavedDocxTemplates(staged, templates);
  saveBankRules(staged, rules);
  writePinnedFeatureIds(staged, pinned);
  function stage<Settings extends object>(
    library: PresetLibrary<Settings>,
    items: NamedPreset<Settings>[],
  ) {
    if (incoming.schemaVersion === 1) return 0;
    const next = library.parse(merge ? mergeById(library.read(storage), items) : items);
    changes.set(library.key, next.length ? JSON.stringify(next) : null);
    return next.length;
  }
  const sheetPresets = stage(sheetPresetLibrary, incoming.sheetPresets);
  const auditPresets = stage(auditPresetLibrary, incoming.auditPresets);
  const pdfPresets = stage(pdfPresetLibrary, incoming.pdfPresets);
  commitChanges(storage, changes);
  return {
    templates: templates.length,
    bankRules: rules.length,
    pinnedFeatures: pinned.length,
    sheetPresets,
    auditPresets,
    pdfPresets,
    legacy: incoming.schemaVersion === 1,
  };
}

export function clearLocalConfig(storage: LocalConfigStorage): void {
  commitChanges(
    storage,
    new Map(
      [
        documentTemplateLibraryKey,
        bankRulesStorageKey,
        pinnedFeaturesStorageKey,
        sheetPresetLibrary.key,
        auditPresetLibrary.key,
        pdfPresetLibrary.key,
      ].map((key) => [key, null]),
    ),
  );
}
