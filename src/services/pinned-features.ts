export const maximumPinnedFeatures = 30;
export const pinnedFeaturesStorageKey = 'office-helper.pinned-features.v1';

const storageKey = pinnedFeaturesStorageKey;

export interface PinnedFeatureStorage {
  getItem(key: string): string | null;
  setItem(key: string, value: string): void;
}

function parsePinnedFeatureIds(value: string | null): string[] {
  if (value === null) return [];
  let parsed: unknown;
  try {
    parsed = JSON.parse(value);
  } catch {
    return [];
  }
  if (!Array.isArray(parsed)) return [];

  const ids = parsed.filter((id): id is string => typeof id === 'string' && id.trim().length > 0);
  return [...new Set(ids)].slice(0, maximumPinnedFeatures);
}

export function readPinnedFeatureIds(
  storage: Pick<PinnedFeatureStorage, 'getItem'>,
): readonly string[] {
  return parsePinnedFeatureIds(storage.getItem(storageKey));
}

export function writePinnedFeatureIds(
  storage: Pick<PinnedFeatureStorage, 'setItem'>,
  ids: readonly string[],
): readonly string[] {
  const unique = [...new Set(ids.map((id) => id.trim()).filter(Boolean))];
  if (unique.length > maximumPinnedFeatures)
    throw new TypeError(`最多固定 ${maximumPinnedFeatures} 个常用功能。`);
  try {
    storage.setItem(storageKey, JSON.stringify(unique));
  } catch {
    throw new TypeError('无法保存常用功能设置，请检查浏览器本地存储后重试。');
  }
  return unique;
}

export function togglePinnedFeatureId(
  storage: PinnedFeatureStorage,
  featureId: string,
  currentIds: readonly string[],
): readonly string[] {
  if (!featureId.trim()) throw new TypeError('功能标识不能为空。');

  const nextIds = currentIds.includes(featureId)
    ? currentIds.filter((id) => id !== featureId)
    : currentIds.length >= maximumPinnedFeatures
      ? undefined
      : [...currentIds, featureId];
  if (!nextIds) throw new TypeError(`最多固定 ${maximumPinnedFeatures} 个常用功能。`);

  try {
    storage.setItem(storageKey, JSON.stringify(nextIds));
  } catch {
    throw new TypeError('无法保存常用功能设置，请检查浏览器本地存储后重试。');
  }
  return nextIds;
}
