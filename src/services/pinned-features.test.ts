import { describe, expect, it } from 'vitest';
import {
  maximumPinnedFeatures,
  readPinnedFeatureIds,
  togglePinnedFeatureId,
  type PinnedFeatureStorage,
} from './pinned-features';

class MemoryStorage implements PinnedFeatureStorage {
  private readonly values = new Map<string, string>();

  getItem(key: string): string | null {
    return this.values.get(key) ?? null;
  }

  setItem(key: string, value: string): void {
    this.values.set(key, value);
  }
}

describe('pinned feature preferences', () => {
  it('reads valid identifiers and safely ignores malformed stored data', () => {
    const storage = new MemoryStorage();

    expect(readPinnedFeatureIds(storage)).toEqual([]);
    storage.setItem('office-helper.pinned-features.v1', '{');
    expect(readPinnedFeatureIds(storage)).toEqual([]);
    storage.setItem(
      'office-helper.pinned-features.v1',
      JSON.stringify(['sheet.sum', '', 4, 'sheet.sum', 'text.bold']),
    );
    expect(readPinnedFeatureIds(storage)).toEqual(['sheet.sum', 'text.bold']);
  });

  it('adds and removes pinned identifiers while preserving their order', () => {
    const storage = new MemoryStorage();

    expect(togglePinnedFeatureId(storage, 'sheet.sum', [])).toEqual(['sheet.sum']);
    expect(togglePinnedFeatureId(storage, 'text.bold', ['sheet.sum'])).toEqual([
      'sheet.sum',
      'text.bold',
    ]);
    expect(togglePinnedFeatureId(storage, 'sheet.sum', ['sheet.sum', 'text.bold'])).toEqual([
      'text.bold',
    ]);
    expect(readPinnedFeatureIds(storage)).toEqual(['text.bold']);
  });

  it('allows unpinning at the limit and rejects an additional pin', () => {
    const storage = new MemoryStorage();
    const ids = Array.from({ length: maximumPinnedFeatures }, (_, index) => `feature-${index}`);

    expect(togglePinnedFeatureId(storage, ids[0]!, ids)).toEqual(ids.slice(1));
    expect(() => togglePinnedFeatureId(storage, 'another-feature', ids)).toThrow(
      `最多固定 ${maximumPinnedFeatures} 个常用功能。`,
    );
  });

  it('reports storage write failures with a readable message', () => {
    const storage: PinnedFeatureStorage = {
      getItem: () => null,
      setItem: () => {
        throw new Error('quota');
      },
    };

    expect(() => togglePinnedFeatureId(storage, 'sheet.sum', [])).toThrow(
      '无法保存常用功能设置，请检查浏览器本地存储后重试。',
    );
  });
});
