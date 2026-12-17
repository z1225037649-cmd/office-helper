import { describe, expect, it } from 'vitest';
import { genericReportRequestProfile } from '../features/document-template/generic-profile';
import {
  documentTemplateLibraryKey,
  writeSavedDocxTemplates,
  type SavedDocxTemplate,
} from '../features/document-template/authoring';
import {
  bankRulesStorageKey,
  saveBankRules,
  type BankRule,
} from '../features/sheet-tools/bank-rules';
import { pinnedFeaturesStorageKey, writePinnedFeatureIds } from './pinned-features';
import {
  clearLocalConfig,
  importLocalConfigBackup,
  parseLocalConfigBackup,
  serializeLocalConfigBackup,
} from './config-backup';

function memoryStorage() {
  const map = new Map<string, string>();
  return {
    getItem: (key: string) => map.get(key) ?? null,
    setItem: (key: string, value: string) => {
      map.set(key, value);
    },
    removeItem: (key: string) => {
      map.delete(key);
    },
    dump: () => Object.fromEntries(map),
  };
}

function sampleTemplate(id: string, title: string): SavedDocxTemplate {
  return {
    id,
    name: title,
    createdAt: '2026-12-17T08:00:00.000Z',
    profile: {
      referenceSha256: 'a'.repeat(64),
      specification: {
        ...genericReportRequestProfile.specification,
        id,
        title,
      },
    },
  };
}

function sampleRule(id: string): BankRule {
  return {
    id,
    priority: 100,
    field: 'summary',
    mode: 'keyword',
    pattern: '社保',
    direction: 'expense',
    account: '应付职工薪酬-社保',
  };
}

describe('本机配置导出与导入备份', () => {
  it('完整导出模板、银行流水规则和常用功能，并可在新环境还原（含 BOM）', () => {
    const source = memoryStorage();
    writeSavedDocxTemplates(source, [sampleTemplate('tpl-1', '标书模板一')]);
    saveBankRules(source, [sampleRule('rule-1')]);
    writePinnedFeatureIds(source, ['sheet.writeFormula', 'sheet.cleanDates']);

    const json = '\ufeff' + serializeLocalConfigBackup(source, Date.UTC(2026, 11, 17));
    const target = memoryStorage();
    const counts = importLocalConfigBackup(target, json, 'replace');
    expect(counts).toEqual({ templates: 1, bankRules: 1, pinnedFeatures: 2 });
    expect(target.dump()).toEqual(source.dump());
  });

  it('合并导入保留既有项并按 ID 更新，不重复叠加', () => {
    const storage = memoryStorage();
    writeSavedDocxTemplates(storage, [sampleTemplate('tpl-1', '旧模板')]);
    saveBankRules(storage, [sampleRule('rule-1')]);
    writePinnedFeatureIds(storage, ['text.enlarge']);

    const incoming = JSON.stringify({
      schemaVersion: 1,
      product: 'office-helper',
      exportedAt: '2026-12-17T09:00:00.000Z',
      templates: [sampleTemplate('tpl-2', '新模板')],
      bankRules: [sampleRule('rule-2')],
      pinnedFeatures: ['sheet.cleanDates', 'text.enlarge'],
    });
    const counts = importLocalConfigBackup(storage, incoming, 'merge');
    expect(counts).toEqual({ templates: 2, bankRules: 2, pinnedFeatures: 2 });
  });

  it('遇到损坏 JSON、未知版本或非法规则时原子拒绝，不破坏既有配置', () => {
    const storage = memoryStorage();
    writeSavedDocxTemplates(storage, [sampleTemplate('tpl-1', '现有模板')]);
    const snapshot = storage.dump();

    expect(() => parseLocalConfigBackup('{')).toThrow('JSON');
    expect(() =>
      importLocalConfigBackup(
        storage,
        JSON.stringify({
          schemaVersion: 2,
          product: 'office-helper',
          exportedAt: '2026-12-17T09:00:00.000Z',
          templates: [],
          bankRules: [],
          pinnedFeatures: [],
        }),
      ),
    ).toThrow('版本');
    expect(() =>
      importLocalConfigBackup(
        storage,
        JSON.stringify({
          schemaVersion: 1,
          product: 'office-helper',
          exportedAt: '2026-12-17T09:00:00.000Z',
          templates: [],
          bankRules: [{ id: 'bad' }],
          pinnedFeatures: [],
        }),
      ),
    ).toThrow();
    expect(storage.dump()).toEqual(snapshot);
  });

  it('一键清空只清理小帮手配置键', () => {
    const storage = memoryStorage();
    storage.setItem('unrelated.key', 'keep');
    writeSavedDocxTemplates(storage, [sampleTemplate('tpl-1', '现有模板')]);
    saveBankRules(storage, [sampleRule('rule-1')]);
    writePinnedFeatureIds(storage, ['text.enlarge']);

    clearLocalConfig(storage);
    expect(storage.getItem(documentTemplateLibraryKey)).toBeNull();
    expect(storage.getItem(bankRulesStorageKey)).toBeNull();
    expect(storage.getItem(pinnedFeaturesStorageKey)).toBeNull();
    expect(storage.getItem('unrelated.key')).toBe('keep');
  });
});
