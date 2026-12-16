import type { PDFDocumentProxy } from 'pdfjs-dist';

/** Release both dimensions, including failed renders, to avoid retaining canvas buffers. */
export function releaseCanvas(canvas: HTMLCanvasElement) {
  canvas.width = 0;
  canvas.height = 0;
}

export function canvasBlob(
  canvas: HTMLCanvasElement,
  mime: 'image/png' | 'image/jpeg' = 'image/png',
  quality?: number,
): Promise<Blob> {
  return new Promise((resolve, reject) =>
    canvas.toBlob(
      (blob) =>
        blob ? resolve(blob) : reject(new Error('无法生成页面图像，请降低清晰度后重试。')),
      mime,
      quality,
    ),
  );
}

/** The caller owns the returned canvas and must dispose it after encoding/display. */
export async function renderPdfPage(
  pdf: PDFDocumentProxy,
  pageNumber: number,
  options: { dpi?: number; maxDimension?: number } = {},
) {
  const dpi = options.dpi ?? 150;
  const maxDimension = options.maxDimension ?? 8192;
  if (!Number.isFinite(dpi) || dpi < 36 || dpi > 300)
    throw new Error('页面清晰度须在 36 至 300 DPI 之间。');
  if (!Number.isFinite(maxDimension) || maxDimension < 1 || maxDimension > 16384)
    throw new Error('预览尺寸无效。');
  if (!Number.isInteger(pageNumber) || pageNumber < 1 || pageNumber > pdf.numPages)
    throw new Error('预览页码超出范围。');
  const page = await pdf.getPage(pageNumber);
  const canvas = document.createElement('canvas');
  let succeeded = false;
  try {
    const visible = page.getViewport({ scale: 1 });
    if (
      !(visible.width > 0 && visible.height > 0) ||
      !Number.isFinite(visible.width + visible.height)
    )
      throw new Error('PDF 页面尺寸无效。');
    // Bound memory even for unusually large scans; process exactly one page at a time.
    const scale = Math.min(
      dpi / 72,
      maxDimension / Math.max(visible.width, visible.height),
      Math.sqrt(16_000_000 / (visible.width * visible.height)),
    );
    const viewport = page.getViewport({ scale });
    canvas.width = Math.max(1, Math.floor(viewport.width));
    canvas.height = Math.max(1, Math.floor(viewport.height));
    if (!canvas.getContext('2d')) throw new Error('当前窗口无法绘制 PDF，请在新版浏览器中打开。');
    await page.render({ canvas, viewport, background: '#ffffff' }).promise;
    succeeded = true;
    return {
      canvas,
      widthPt: visible.width,
      heightPt: visible.height,
      dispose: () => releaseCanvas(canvas),
    };
  } finally {
    if (!succeeded) releaseCanvas(canvas);
    page.cleanup();
  }
}
