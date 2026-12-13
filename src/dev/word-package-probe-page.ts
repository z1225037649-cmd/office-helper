import { createWordPackageProbeSession } from './word-package-probe-session';
import type { WordPackageProbeApi } from './word-package-probe';

declare const __WORD_PACKAGE_PROBE_BUILD_ID__: string | undefined;

const buildId =
  typeof __WORD_PACKAGE_PROBE_BUILD_ID__ === 'string'
    ? __WORD_PACKAGE_PROBE_BUILD_ID__
    : 'development-unbound';
const captureButton = document.querySelector<HTMLButtonElement>('#capture-package')!;
const packageButton = document.querySelector<HTMLButtonElement>('#download-package')!;
const reportButton = document.querySelector<HTMLButtonElement>('#download-report')!;
const status = document.querySelector<HTMLElement>('#probe-status')!;
const summary = document.querySelector<HTMLElement>('#probe-summary')!;
document.querySelector<HTMLElement>('#probe-build-id')!.textContent = buildId;

const session = createWordPackageProbeSession({
  buildId,
  async sha256(bytes) {
    const digest = await crypto.subtle.digest('SHA-256', bytes.slice().buffer);
    return [...new Uint8Array(digest)].map((byte) => byte.toString(16).padStart(2, '0')).join('');
  },
});
let api: WordPackageProbeApi | undefined;

function download(data: BlobPart, type: string, filename: string) {
  const url = URL.createObjectURL(new Blob([data], { type }));
  const anchor = document.createElement('a');
  try {
    anchor.href = url;
    anchor.download = filename;
    document.body.appendChild(anchor);
    anchor.click();
  } finally {
    anchor.remove();
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  }
}

captureButton.addEventListener('click', () => {
  if (!api || session.state !== 'idle') return;
  captureButton.disabled = true;
  status.textContent = '正在采集完整包；本页只执行这一次采集。';
  void session.capture(api).then(
    (report) => {
      summary.textContent = JSON.stringify(report, null, 2);
      reportButton.disabled = false;
      packageButton.disabled = report.status !== 'captured';
      status.textContent =
        report.status === 'captured'
          ? '完整包采集完成，文件句柄已关闭。可分别下载原始 ZIP 和调用记录。'
          : `采集失败（${report.errorCode}），没有可下载的完整包。请下载调用记录。`;
    },
    () => {
      status.textContent = '采集未完成，没有可下载的完整包。需要新采集时请重新打开独立页面。';
    },
  );
});

packageButton.addEventListener('click', () => {
  const bytes = session.getPackageBytes();
  if (!bytes) return;
  try {
    download(bytes.slice().buffer, 'application/zip', 'word-compressed-package.zip');
    status.textContent = '已请求下载原始 ZIP；请核对实际下载文件的大小与 SHA-256。';
  } catch {
    status.textContent = 'ZIP 下载请求未完成；已采集的数据仍可再次下载。';
  }
});

reportButton.addEventListener('click', () => {
  if (!session.report) return;
  try {
    download(
      JSON.stringify(session.report, null, 2) + '\n',
      'application/json;charset=utf-8',
      'word-compressed-package-observation.json',
    );
    status.textContent = '已请求下载调用记录。';
  } catch {
    status.textContent = '调用记录下载请求未完成，可以重试下载。';
  }
});

async function connectOffice(): Promise<void> {
  // This standalone entry never imports the business App, adapters or runtime.
  // Office.onReady only identifies the host. No document or selection read runs on page load.
  await new Promise<void>((resolve, reject) => {
    if (typeof Office !== 'undefined') {
      resolve();
      return;
    }
    const script = document.createElement('script');
    const timer = window.setTimeout(() => {
      script.remove();
      reject(new Error('SDK_TIMEOUT'));
    }, 15_000);
    script.src = 'https://appsforoffice.microsoft.com/lib/1/hosted/office.js';
    script.onload = () => {
      window.clearTimeout(timer);
      resolve();
    };
    script.onerror = () => {
      window.clearTimeout(timer);
      script.remove();
      reject(new Error('SDK_FAILED'));
    };
    document.head.appendChild(script);
  });
  const ready = await new Promise<Awaited<ReturnType<typeof Office.onReady>>>((resolve, reject) => {
    const timer = window.setTimeout(() => reject(new Error('HOST_TIMEOUT')), 15_000);
    void Office.onReady().then(
      (info) => {
        window.clearTimeout(timer);
        resolve(info);
      },
      () => {
        window.clearTimeout(timer);
        reject(new Error('HOST_FAILED'));
      },
    );
  });
  if (
    ready.host !== Office.HostType.Word ||
    String(Office.FileType.Compressed) !== 'compressed' ||
    typeof Office.context.document?.getFileAsync !== 'function'
  ) {
    status.textContent = '请在 Word 的独立任务窗格中打开此页面；当前宿主不支持完整包采集。';
    return;
  }
  api = {
    document: Office.context.document as unknown as WordPackageProbeApi['document'],
    compressedFileType: Office.FileType.Compressed,
    succeededStatus: Office.AsyncResultStatus.Succeeded,
  };
  status.textContent = 'Word 已连接。尚未读取文档；点击后采集一次完整包。';
  captureButton.disabled = false;
}

void connectOffice().catch(() => {
  status.textContent = 'Word 连接未完成。请从 Word 的独立任务窗格重新打开此页。';
});
