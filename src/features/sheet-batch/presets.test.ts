import { describe, expect, it } from 'vitest';
import {
  deleteSheetBatchPreset,
  updateSheetBatchPreset,
  rebindSheetHeaders,
  maximumSheetBatchPresets,
  readSheetBatchPresets,
  saveSheetBatchPreset,
  type SheetBatchPresetSettings,
  type SheetBatchPresetStorage,
} from './presets';

const storageKey = 'office-helper.sheet-batch-presets.v1';

class MemoryStorage implements SheetBatchPresetStorage {
  readonly values = new Map<string, string>();

  getItem(key: string): string | null {
    return this.values.get(key) ?? null;
  }

  setItem(key: string, value: string): void {
    this.values.set(key, value);
  }
}

const settings: SheetBatchPresetSettings = {
  mappings: [
    {
      sourceFile: 'records.xlsx',
      sheetName: '明细',
      selectedRange: 'A1:B3',
      sourceHeaders: ['原编号', '姓名'],
      mappedHeaders: ['编号', '联系人'],
    },
  ],
  recordOptions: {
    keyColumns: ['编号'],
    requiredColumns: ['联系人'],
    trimWhitespace: true,
    ignoreCase: false,
    hasHeader: true,
  },
  cleaningRules: ['trim-text-whitespace'],
};

describe('sheet batch presets', () => {
  it('stores only reusable settings and reads them on the next load', () => {
    const storage = new MemoryStorage();

    const saved = saveSheetBatchPreset(
      storage,
      '  月度对账  ',
      settings,
      'preset-1',
      '2026-12-13T00:00:00Z',
    );

    expect(saved).toHaveLength(1);
    expect(saved[0]).toMatchObject({ id: 'preset-1', name: '月度对账', ...settings });
    expect(readSheetBatchPresets(storage)).toEqual(saved);
    expect(storage.getItem(storageKey)).not.toContain('rows');
  });

  it('rejects duplicate names without replacing the existing preset', () => {
    const storage = new MemoryStorage();
    saveSheetBatchPreset(storage, '月度对账', settings, 'preset-1', '2026-12-13T00:00:00Z');
    const before = storage.getItem(storageKey);

    expect(() => saveSheetBatchPreset(storage, ' 月度对账 ', settings, 'preset-2')).toThrow(
      '已有同名方案。请更改名称后再保存。',
    );
    expect(storage.getItem(storageKey)).toBe(before);
  });

  it('rejects duplicate identifiers without making the preset library unreadable', () => {
    const storage = new MemoryStorage();
    saveSheetBatchPreset(storage, '月度对账', settings, 'preset-1', '2026-12-13T00:00:00Z');
    const before = storage.getItem(storageKey);

    expect(() => saveSheetBatchPreset(storage, '年度对账', settings, 'preset-1')).toThrow(
      '方案标识重复，未保存。',
    );
    expect(storage.getItem(storageKey)).toBe(before);
    expect(readSheetBatchPresets(storage)).toHaveLength(1);
  });

  it('does not overwrite malformed stored settings', () => {
    const storage = new MemoryStorage();
    storage.setItem(storageKey, '{');

    expect(() => saveSheetBatchPreset(storage, '新方案', settings, 'preset-1')).toThrow(
      '本地方案数据无法读取，已停止保存以保护已有方案。',
    );
    expect(storage.getItem(storageKey)).toBe('{');
  });

  it('rejects malformed mappings before changing storage', () => {
    const storage = new MemoryStorage();
    const malformed = {
      ...settings,
      mappings: [
        {
          ...settings.mappings[0]!,
          mappedHeaders: ['同名', '同名'],
        },
      ],
    };

    expect(() => saveSheetBatchPreset(storage, '新方案', malformed, 'preset-1')).toThrow(
      '方案设置格式无效，未保存。',
    );
    expect(storage.getItem(storageKey)).toBeNull();
  });

  it('enforces the preset limit and deletes by identifier', () => {
    const storage = new MemoryStorage();
    for (let index = 0; index < maximumSheetBatchPresets; index += 1) {
      saveSheetBatchPreset(
        storage,
        `方案 ${index}`,
        settings,
        `preset-${index}`,
        '2026-12-13T00:00:00Z',
      );
    }

    expect(() => saveSheetBatchPreset(storage, '额外方案', settings, 'extra')).toThrow(
      `最多保存 ${maximumSheetBatchPresets} 个方案，请删除旧方案后再保存。`,
    );
    expect(deleteSheetBatchPreset(storage, 'preset-0')).toHaveLength(maximumSheetBatchPresets - 1);
  });

  it('reports local storage write failures', () => {
    const storage: SheetBatchPresetStorage = {
      getItem: () => null,
      setItem: () => {
        throw new Error('quota');
      },
    };

    expect(() => saveSheetBatchPreset(storage, '新方案', settings, 'preset-1')).toThrow(
      '无法保存本地方案，请检查浏览器本地存储空间后重试。',
    );
  });
});
it('按列名重绑不同文件、列序和新增列，遇到多义映射停止', () => {
  const origin = { sourceFile: '次月.xlsx', sheetName: '本月', selectedRange: 'A1:C4' };
  expect(rebindSheetHeaders(settings.mappings, ['姓名', '新增', '原编号'], origin)).toEqual([
    '联系人',
    '新增',
    '编号',
  ]);
  expect(() =>
    rebindSheetHeaders(
      [...settings.mappings, { ...settings.mappings[0]!, mappedHeaders: ['编码', '姓名'] }],
      ['原编号', '姓名'],
      origin,
    ),
  ).toThrow('多种');
});
it('升级旧方案保留编号和创建时间，禁止过期覆盖', () => {
  const storage = new MemoryStorage();
  storage.setItem(
    storageKey,
    JSON.stringify([
      { ...settings, id: 'first', name: '旧方案', createdAt: '2026-12-13T00:00:00Z' },
    ]),
  );
  const old = readSheetBatchPresets(storage)[0]!;
  expect(old.cleaningFields).toEqual({});
  const next = updateSheetBatchPreset(storage, old, '报销', {
    ...settings,
    cleaningFields: { 编号: 'identifier' },
  });
  expect(next[0]).toMatchObject({
    id: old.id,
    createdAt: old.createdAt,
    cleaningFields: { 编号: 'identifier' },
  });
  expect(() => updateSheetBatchPreset(storage, old, '再次更新', settings)).toThrow('已更改');
});
