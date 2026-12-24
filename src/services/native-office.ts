export interface PageOptions {
  firstNumberedPage: number;
  firstNumber: number;
  header: string;
  footer: string;
}

export class NativeOfficeUnavailableError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'NativeOfficeUnavailableError';
  }
}

async function requestOffice(action: string, body: Blob, options?: PageOptions) {
  const response = await fetch(`/local-office/${action}`, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/octet-stream',
      'X-Office-Helper': 'local-file',
      ...(options && { 'X-Page-Settings': encodeURIComponent(JSON.stringify(options)) }),
    },
    body,
    redirect: 'error',
  }).catch(() => undefined);
  if (response?.headers.get('X-Office-Helper') !== 'local-file')
    throw new Error('请在 Windows 便携版中启动小帮手，再使用本机 WPS 功能。');
  if (!response.ok) {
    const message = await response.text();
    const marker = response.headers.get('X-Office-Helper-Error');
    if (
      action !== 'reveal' &&
      ((response.status === 503 && marker === 'native-unavailable') ||
        ((response.status === 503 || response.status === 504) && marker === 'cleanup-pending'))
    )
      throw new NativeOfficeUnavailableError(message);
    throw new Error(message);
  }
  return response;
}

export async function refreshWordFields(bytes: Uint8Array) {
  const response = await requestOffice('contents', new Blob([new Uint8Array(bytes)]));
  return new Uint8Array(await response.arrayBuffer());
}

export async function paginateWord(bytes: Uint8Array, options: PageOptions) {
  const response = await requestOffice('pages', new Blob([new Uint8Array(bytes)]), options);
  return new Uint8Array(await response.arrayBuffer());
}

export async function renderOfficePdf(file: File) {
  const action = /\.xlsx$/iu.test(file.name) ? 'excel-pdf' : 'word-pdf';
  const response = await requestOffice(action, file);
  return response.blob();
}

export async function revealDownload(name: string, blob: Blob) {
  const hash = await crypto.subtle.digest('SHA-256', await blob.arrayBuffer());
  const digest = Array.from(new Uint8Array(hash), (b) => b.toString(16).padStart(2, '0')).join('');
  await requestOffice('reveal', new Blob([JSON.stringify({ name, digest, size: blob.size })]));
}
