import { sheetPresetLibrary } from '../features/sheet-batch/presets';
import { auditPresetLibrary } from '../features/word-tools/audit-presets';
import {
  overlayDefaults,
  pdfPresetLibrary,
  captureOverlays,
} from '../features/file-tools/pdf-presets';
import { stampPageNumbers } from '../features/file-tools/layout';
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
    expect(counts).toMatchObject({ templates: 1, bankRules: 1, pinnedFeatures: 2 });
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
    expect(counts).toMatchObject({ templates: 2, bankRules: 2, pinnedFeatures: 2 });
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
          schemaVersion: 3,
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
describe('工作方案备份', () => {
  function sample() {
    const source = memoryStorage();
    sheetPresetLibrary.save(
      source,
      '报销',
      {
        mappings: [
          {
            sourceFile: '私密.xlsx',
            sheetName: '私密表',
            selectedRange: 'B3:B5',
            sourceHeaders: ['合计'],
            mappedHeaders: ['金额'],
          },
        ],
        recordOptions: {
          keyColumns: [],
          requiredColumns: ['金额'],
          hasHeader: true,
          ignoreCase: false,
          trimWhitespace: true,
        },
        cleaningRules: [],
        cleaningFields: { 金额: 'amount' },
      },
      'sheet',
    );
    auditPresetLibrary.save(
      source,
      '审阅',
      { baseline: 'generic', previousTerms: ['旧项目'] },
      'audit',
    );
    const overlay = {
      ...overlayDefaults,
      stamp: true,
      stampPages: '3-1',
      stampMode: 'crossPage' as const,
      stampImage: '私密印章',
      compress: true,
    };
    pdfPresetLibrary.save(source, '骑缝章', { settings: captureOverlays(overlay) }, 'pdf');
    return source;
  }
  it('三类方案可迁移、合并和清除，不导出来源及印章图片', () => {
    const source = sample();
    const json = serializeLocalConfigBackup(source);
    expect(json).not.toMatch(/私密|B3:B5|stampImage|compress/);
    const target = memoryStorage();
    for (const mode of ['replace', 'merge'] as const)
      expect(importLocalConfigBackup(target, json, mode)).toMatchObject({
        sheetPresets: 1,
        auditPresets: 1,
        pdfPresets: 1,
      });
    expect(sheetPresetLibrary.read(target)[0]?.cleaningFields).toEqual({ 金额: 'amount' });
    expect(auditPresetLibrary.read(target)).toEqual(auditPresetLibrary.read(source));
    expect(pdfPresetLibrary.read(target)).toEqual(pdfPresetLibrary.read(source));
    clearLocalConfig(target);
    expect(target.dump()).toEqual({});
  });
  it('旧版覆盖导入保留三类方案', () => {
    const target = sample();
    const json = JSON.stringify({
      schemaVersion: 1,
      product: 'office-helper',
      exportedAt: new Date().toISOString(),
      templates: [],
      pinnedFeatures: [],
      bankRules: [],
    });
    const before = target.dump();
    expect(importLocalConfigBackup(target, json, 'replace').legacy).toBe(true);
    expect(target.dump()).toMatchObject(before);
  });
  it('拒绝附加字段、越界参数、重复骑缝页码，换文件重查范围', () => {
    const backup = JSON.parse(serializeLocalConfigBackup(sample()));
    const settings = backup.pdfPresets[0].settings;
    expect(stampPageNumbers(settings.stampPages, 3, settings.stampMode)).toEqual([3, 2, 1]);
    expect(() => stampPageNumbers(settings.stampPages, 2, settings.stampMode)).toThrow();
    expect(() => stampPageNumbers('全部', 1, 'crossPage')).toThrow('至少');
    for (const extra of [
      { image: 'image' },
      { stampX: -1 },
      { stampPages: '1,1' },
      { watermarkOpacity: 1 },
    ]) {
      backup.pdfPresets[0].settings = { ...settings, ...extra };
      expect(() => parseLocalConfigBackup(JSON.stringify(backup))).toThrow();
    }
  });
  it('合并遇到同名方案或写入失败时保留之前所有值', () => {
    const target = memoryStorage();
    auditPresetLibrary.save(target, '审阅', { baseline: 'common', previousTerms: null }, 'other');
    const before = target.dump();
    const json = serializeLocalConfigBackup(sample());
    expect(() => importLocalConfigBackup(target, json)).toThrow('同名');
    expect(target.dump()).toEqual(before);
    expect(() =>
      importLocalConfigBackup(
        {
          ...target,
          setItem(key, value) {
            if (key === pdfPresetLibrary.key) throw new Error();
            target.setItem(key, value);
          },
        },
        json,
        'replace',
      ),
    ).toThrow('撤销');
    expect(target.dump()).toEqual(before);
  });
});
