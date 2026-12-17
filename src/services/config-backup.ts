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
  readonly schemaVersion: 1;
  readonly product: 'office-helper';
  readonly exportedAt: string;
  readonly templates: readonly SavedDocxTemplate[];
  readonly bankRules: readonly BankRule[];
  readonly pinnedFeatures: readonly string[];
}

export type LocalConfigStorage = Pick<Storage, 'getItem' | 'setItem' | 'removeItem'>;

export const localConfigBackupLimits = {
  maxCharacters: 512_000,
} as const;

export function createLocalConfigBackup(
  storage: Pick<Storage, 'getItem'>,
  now = Date.now(),
): LocalConfigBackup {
  return {
    schemaVersion: 1,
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
  return JSON.stringify(createLocalConfigBackup(storage, now), null, 2);
}

export function parseLocalConfigBackup(rawText: string): LocalConfigBackup {
  if (typeof rawText !== 'string' || !rawText.trim())
    throw new TypeError('配置备份文件为空，请重新选择。');
  if (rawText.length > localConfigBackupLimits.maxCharacters)
    throw new TypeError('配置备份文件过大，最多支持 512,000 个字符。');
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
  if (
    Object.keys(record).length !== expectedKeys.length ||
    !expectedKeys.every((key) => Object.hasOwn(record, key))
  )
    throw new TypeError('配置备份字段不完整或包含未知字段。');
  if (record.schemaVersion !== 1 || record.product !== 'office-helper')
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
    schemaVersion: 1,
    product: 'office-helper',
    exportedAt: record.exportedAt,
    templates,
    bankRules,
    pinnedFeatures,
  };
}

export function importLocalConfigBackup(
  storage: LocalConfigStorage,
  rawText: string,
  mode: 'merge' | 'replace' = 'merge',
): { templates: number; bankRules: number; pinnedFeatures: number } {
  const incoming = parseLocalConfigBackup(rawText);
  if (mode === 'replace') {
    writeSavedDocxTemplates(storage, incoming.templates);
    saveBankRules(storage, incoming.bankRules);
    writePinnedFeatureIds(storage, incoming.pinnedFeatures);
    return {
      templates: incoming.templates.length,
      bankRules: incoming.bankRules.length,
      pinnedFeatures: incoming.pinnedFeatures.length,
    };
  }
  const existingTemplates = readSavedDocxTemplates(storage);
  const templateMap = new Map(existingTemplates.map((item) => [item.id, item]));
  for (const item of incoming.templates) templateMap.set(item.id, item);
  const mergedTemplates = [...templateMap.values()];
  if (mergedTemplates.length > documentTemplateLibraryLimit)
    throw new TypeError(
      `合并后模板数量（${mergedTemplates.length}）超过上限 ${documentTemplateLibraryLimit} 份，请先删除旧模板或改用“覆盖导入”。`,
    );

  const existingRules = readBankRules(storage);
  const ruleMap = new Map(existingRules.map((item) => [item.id, item]));
  for (const item of incoming.bankRules) ruleMap.set(item.id, item);
  const mergedRules = [...ruleMap.values()];
  if (mergedRules.length > bankRuleLimits.rules)
    throw new TypeError(
      `合并后银行流水规则（${mergedRules.length}）超过上限 ${bankRuleLimits.rules} 条，请改用“覆盖导入”。`,
    );

  const mergedPinned = [
    ...new Set([...readPinnedFeatureIds(storage), ...incoming.pinnedFeatures]),
  ].slice(0, maximumPinnedFeatures);

  writeSavedDocxTemplates(storage, mergedTemplates);
  saveBankRules(storage, mergedRules);
  writePinnedFeatureIds(storage, mergedPinned);
  return {
    templates: mergedTemplates.length,
    bankRules: mergedRules.length,
    pinnedFeatures: mergedPinned.length,
  };
}

export function clearLocalConfig(storage: Pick<Storage, 'removeItem'>): void {
  storage.removeItem(documentTemplateLibraryKey);
  storage.removeItem(bankRulesStorageKey);
  storage.removeItem(pinnedFeaturesStorageKey);
}
