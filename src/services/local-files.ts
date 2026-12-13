export interface RecentFile {
  id: string;
  name: string;
  blob: Blob;
  backup: boolean;
  time: number;
}

const subscribers = new Set<() => void>();
const maximumBytes = 150 * 1024 * 1024;
let files: readonly RecentFile[] = [];
let storage = { enabled: false, error: '', busy: false };
let pending = Promise.resolve();
let initialized = false;
let cleared = 0;
let retryCleanup: 'disable' | 'clear' | undefined;
export const fileStorage = () => storage;
export const recentFiles = () => files;
export function watchFiles(callback: () => void) {
  subscribers.add(callback);
  return () => {
    subscribers.delete(callback);
  };
}
function publish(next: RecentFile[]) {
  files = next;
  subscribers.forEach((notify) => notify());
}
export function forgetFiles() {
  cleared++;
  publish([]);
  if (typeof indexedDB !== 'undefined' || storage.error) sync('clear');
}

function limited(entries: readonly RecentFile[], backup: boolean) {
  let size = 0;
  let count = 0;
  return entries.filter((file) => {
    if (file.backup !== backup) return true;
    count++;
    size += file.blob.size;
    return count <= 30 && size <= maximumBytes;
  });
}

type Change = 'read' | 'enable' | 'disable' | 'clear' | 'add';

// Read, trim and append in one transaction so a second window cannot replace newer exports.
async function changeStorage(change: Change, additions: RecentFile[]) {
  const db = await new Promise<IDBDatabase>((resolve, reject) => {
    const request = indexedDB.open('office-helper-recent', 1);
    request.onupgradeneeded = () => request.result.createObjectStore('outputs');
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
  try {
    return await new Promise<{ enabled: boolean; items: RecentFile[] }>((resolve, reject) => {
      const tx = db.transaction('outputs', change === 'read' ? 'readonly' : 'readwrite');
      const store = tx.objectStore('outputs');
      const read = store.get('recent');
      let enabled = false;
      let items: RecentFile[] = [];
      read.onsuccess = () => {
        enabled = change !== 'disable' && (change === 'enable' || Array.isArray(read.result));
        if (enabled && change !== 'clear') {
          const previous: RecentFile[] = Array.isArray(read.result) ? read.result : [];
          const ids = new Set(additions.map((item) => item.id));
          const retained = previous.filter(
            (item) =>
              item &&
              typeof item.id === 'string' &&
              item.backup === false &&
              !ids.has(item.id) &&
              typeof item.name === 'string' &&
              item.blob instanceof Blob &&
              Number.isFinite(item.time),
          );
          items = limited(
            [...additions, ...retained].sort((a, b) => b.time - a.time),
            false,
          );
        }
        if (change === 'read') return;
        if (enabled) store.put(items, 'recent');
        else store.delete('recent');
      };
      tx.onabort = () => reject(tx.error);
      tx.oncomplete = () => resolve({ enabled, items });
    });
  } finally {
    db.close();
  }
}

function sync(change: Change, additions: RecentFile[] = []) {
  const generation = cleared;
  const previous = storage.enabled;
  storage = {
    ...storage,
    enabled: change === 'enable' || (change !== 'disable' && previous),
    busy: true,
  };
  subscribers.forEach((notify) => notify());
  const task = pending.then(async () => {
    try {
      // A failed erase must finish before another export can merge in stored records.
      if (retryCleanup) {
        await changeStorage(retryCleanup, []);
        retryCleanup = undefined;
      }
      const { enabled, items } = await changeStorage(change, additions);
      storage = {
        enabled: pending === task ? enabled : storage.enabled,
        error: '',
        busy: pending !== task,
      };
      if (enabled && (change === 'read' || change === 'enable') && generation === cleared) {
        const ids = new Set(files.map((item) => item.id));
        publish(limited([...files, ...items.filter((item) => !ids.has(item.id))], false));
      }
    } catch {
      if (change === 'disable' || (change === 'clear' && !retryCleanup)) retryCleanup = change;
      storage = {
        enabled: retryCleanup === 'disable' || previous,
        busy: pending !== task,
        error: retryCleanup
          ? '清理本机记录失败，请重试或在浏览器中清除此站点的数据。'
          : '无法读写本机记录，请检查存储空间和权限。当前文件仍可下载。',
      };
    }
    subscribers.forEach((notify) => notify());
  });
  pending = task;
}

export function loadFileStorage() {
  if (initialized || typeof indexedDB === 'undefined') return;
  initialized = true;
  sync('read');
}

export function persistOutputs(enabled: boolean) {
  sync(enabled ? 'enable' : 'disable', enabled ? files.filter((item) => !item.backup) : []);
}

/** Separate quotas keep an export from evicting its input. Originals stay in memory. */
export function rememberFile(name: string, blob: Blob, backup = false) {
  if (blob.size > maximumBytes) return;
  if (files.some((item) => item.blob === blob && item.backup === backup && item.name === name))
    return;
  const entry = { id: crypto.randomUUID(), name, blob, backup, time: Date.now() };
  publish(limited([entry, ...files], backup));
  if (!backup && (storage.enabled || storage.busy)) sync('add', [entry]);
}
export function backupFiles(sources: readonly File[]) {
  for (const file of sources) rememberFile(file.name, file, true);
}

export function downloadFile(fileName: string, blob: Blob, record = true) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  try {
    link.href = url;
    link.download = fileName;
    document.body.appendChild(link);
    link.click();
    if (record) rememberFile(fileName, blob);
  } finally {
    link.remove();
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  }
}
