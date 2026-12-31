export const maximumPresets = 20;
export const maximumPresetNameLength = 80;
export const configChangedEvent = 'office-helper:config-changed';

export type NamedPreset<Settings> = Settings & {
  readonly id: string;
  readonly name: string;
  readonly createdAt: string;
};

export function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

export function hasExactKeys(value: Record<string, unknown>, expected: readonly string[]): boolean {
  return (
    Object.keys(value).length === expected.length &&
    expected.every((key) => Object.hasOwn(value, key))
  );
}

type LibraryStorage = Pick<Storage, 'getItem' | 'setItem'>;

export function createPresetLibrary<Settings extends object>(
  key: string,
  parseSettings: (value: Record<string, unknown>) => Settings,
) {
  type Preset = NamedPreset<Settings>;

  function parse(value: unknown): Preset[] {
    if (!Array.isArray(value)) throw new TypeError('本地方案数据结构无效。');
    if (value.length > maximumPresets)
      throw new TypeError(`最多保存 ${maximumPresets} 个方案，请删除旧方案后再保存。`);
    const ids = new Set<string>();
    const names = new Set<string>();
    return value.map((item) => {
      if (!isRecord(item)) throw new TypeError('方案设置格式无效，未保存。');
      const { id, name, createdAt, ...settings } = item;
      if (
        typeof id !== 'string' ||
        !id.trim() ||
        typeof createdAt !== 'string' ||
        !Number.isFinite(Date.parse(createdAt))
      )
        throw new TypeError('方案标识或保存时间无效，未保存。');
      if (typeof name !== 'string' || !name.trim()) throw new TypeError('请输入方案名称。');
      if (name.trim().length > maximumPresetNameLength)
        throw new TypeError(`方案名称不能超过 ${maximumPresetNameLength} 个字符。`);
      const normalized = name.trim().toLocaleLowerCase();
      if (ids.has(id)) throw new TypeError('方案标识重复，未保存。');
      if (names.has(normalized)) throw new TypeError('已有同名方案。请更改名称后再保存。');
      ids.add(id);
      names.add(normalized);
      return { ...parseSettings(settings), id, name: name.trim(), createdAt };
    });
  }

  function read(storage: Pick<Storage, 'getItem'>): Preset[] {
    let value: unknown;
    try {
      const raw = storage.getItem(key);
      if (raw === null) return [];
      value = JSON.parse(raw);
    } catch {
      throw new TypeError('本地方案数据无法读取，已停止保存以保护已有方案。');
    }
    return parse(value);
  }

  function write(storage: LibraryStorage, items: Preset[]): Preset[] {
    const next = parse(items);
    try {
      storage.setItem(key, JSON.stringify(next));
    } catch {
      throw new TypeError('无法保存本地方案，请检查浏览器本地存储空间后重试。');
    }
    return next;
  }

  function save(
    storage: LibraryStorage,
    name: string,
    settings: Settings,
    id: string,
    createdAt = new Date().toISOString(),
  ) {
    return write(storage, [...read(storage), { ...settings, id, name, createdAt }]);
  }

  function update(storage: LibraryStorage, previous: Preset, name: string, settings: Settings) {
    const items = read(storage);
    const index = items.findIndex((item) => item.id === previous.id);
    if (index < 0 || JSON.stringify(items[index]) !== JSON.stringify(previous))
      throw new TypeError('该方案已更改或删除，请重新选择。');
    items[index] = { ...settings, id: previous.id, createdAt: previous.createdAt, name };
    return write(storage, items);
  }

  function remove(storage: LibraryStorage, id: string) {
    return write(
      storage,
      read(storage).filter((item) => item.id !== id),
    );
  }

  return { key, parse, read, save, update, remove };
}

export type PresetLibrary<Settings extends object> = ReturnType<
  typeof createPresetLibrary<Settings>
>;
