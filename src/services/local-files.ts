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
  publish([]);
}

/** Separate quotas keep an export from evicting its input. Nothing is persisted across reloads. */
export function rememberFile(name: string, blob: Blob, backup = false) {
  if (blob.size > maximumBytes) return;
  if (files.some((item) => item.blob === blob && item.backup === backup && item.name === name))
    return;
  let bytes = 0;
  let entries = 0;
  const next = [{ id: crypto.randomUUID(), name, blob, backup, time: Date.now() }, ...files];
  publish(
    next.filter((item) => {
      if (item.backup !== backup) return true;
      entries++;
      bytes += item.blob.size;
      return entries <= 30 && bytes <= maximumBytes;
    }),
  );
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
