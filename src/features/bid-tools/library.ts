import type { BidSource } from './model';

const libraryKey = 'office-helper.bid-materials.v1';

function validateLibrary(value: unknown): BidSource[] {
  if (
    !Array.isArray(value) ||
    !value.every(
      (entry) =>
        entry &&
        typeof entry.fileName === 'string' &&
        entry.fileName.trim() &&
        typeof entry.text === 'string' &&
        entry.text.trim() &&
        entry.text.length <= 200_000,
    )
  ) {
    throw new TypeError('材料库内容无法识别，请检查本机存储。');
  }
  return value.map(({ fileName, text }) => ({ fileName, text }));
}

export function readLibrary(storage: Pick<Storage, 'getItem'>): BidSource[] {
  const data = storage.getItem(libraryKey);
  return data === null ? [] : validateLibrary(JSON.parse(data));
}

export function saveLibrary(
  storage: Pick<Storage, 'getItem' | 'setItem' | 'removeItem'>,
  previous: BidSource[],
  next: BidSource[],
): BidSource[] {
  const checked = validateLibrary(next);
  if (JSON.stringify(readLibrary(storage)) !== JSON.stringify(previous)) {
    throw new Error('其他窗口更新了材料库，请刷新材料库后再试。');
  }
  if (checked.length) storage.setItem(libraryKey, JSON.stringify(checked));
  else storage.removeItem(libraryKey);
  return checked;
}
