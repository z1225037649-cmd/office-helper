import type { PDFDocumentProxy } from 'pdfjs-dist';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { canvasBlob, renderPdfPage } from './pdf-render';

function fixture(width = 600, height = 800) {
  const context = {} as CanvasRenderingContext2D;
  const canvas = {
    width: 0,
    height: 0,
    getContext: vi.fn(() => context),
    toBlob: vi.fn((callback: BlobCallback) => callback(new Blob(['pixels']))),
  };
  const page = {
    getViewport: vi.fn(({ scale }: { scale: number }) => ({
      width: width * scale,
      height: height * scale,
    })),
    render: vi.fn((_: unknown) => ({ promise: Promise.resolve() })),
    cleanup: vi.fn(),
  };
  const getPage = vi.fn(async () => page);
  const pdf = { numPages: 2, getPage } as unknown as PDFDocumentProxy;
  const createElement = vi.fn(() => canvas);
  vi.stubGlobal('document', { createElement });
  return { canvas, page, pdf, getPage, createElement };
}

afterEach(() => vi.unstubAllGlobals());

describe('PDF 页面画布的资源生命周期', () => {
  it('等待绘制完成再清理 PDF 页，编码后可显式释放画布', async () => {
    const { canvas, page, pdf } = fixture();
    let finish!: () => void;
    page.render.mockReturnValue({ promise: new Promise<void>((resolve) => (finish = resolve)) });
    const pending = renderPdfPage(pdf, 1, { dpi: 144 });
    await vi.waitFor(() => expect(page.render).toHaveBeenCalledTimes(1));
    expect(page.cleanup).not.toHaveBeenCalled();
    expect(canvas.width).toBe(1200);
    expect(canvas.height).toBe(1600);
    finish();
    const rendered = await pending;
    expect(page.cleanup).toHaveBeenCalledTimes(1);
    expect(rendered.widthPt).toBe(600);
    expect(rendered.heightPt).toBe(800);
    expect(page.render.mock.calls[0]?.[0]).toMatchObject({ background: '#ffffff' });
    expect(canvas.width).toBe(1200);
    rendered.dispose();
    expect(canvas.width).toBe(0);
    expect(canvas.height).toBe(0);
  });

  it.each([
    [100_000, 100],
    [10_000, 10_000],
  ])('超大页 %s×%s 同时受到最长边和总像素上限限制', async (width, height) => {
    const { canvas, pdf } = fixture(width, height);
    const rendered = await renderPdfPage(pdf, 1, { dpi: 300 });
    expect(Math.max(canvas.width, canvas.height)).toBeLessThanOrEqual(8192);
    expect(canvas.width * canvas.height).toBeLessThanOrEqual(16_000_000);
    expect(canvas.width).toBeGreaterThan(0);
    expect(canvas.height).toBeGreaterThan(0);
    expect(rendered.widthPt).toBe(width);
    expect(rendered.heightPt).toBe(height);
    rendered.dispose();
  });

  it('预览的自定最长边不会改变输出 PDF 的点尺寸', async () => {
    const { canvas, pdf } = fixture(600, 800);
    const rendered = await renderPdfPage(pdf, 1, { dpi: 200, maxDimension: 1000 });
    expect(canvas.width).toBe(750);
    expect(canvas.height).toBe(1000);
    expect(rendered.widthPt).toBe(600);
    expect(rendered.heightPt).toBe(800);
    rendered.dispose();
  });

  it('PDF.js 绘制失败时也释放两个画布尺寸并清理页面', async () => {
    const { canvas, page, pdf } = fixture();
    page.render.mockImplementation(() => ({ promise: Promise.reject(new Error('render failed')) }));
    await expect(renderPdfPage(pdf, 1)).rejects.toThrow('render failed');
    expect(canvas.width).toBe(0);
    expect(canvas.height).toBe(0);
    expect(page.cleanup).toHaveBeenCalledTimes(1);
  });

  it('无法创建绘图上下文时释放已分配的画布', async () => {
    const { canvas, page, pdf } = fixture();
    canvas.getContext.mockReturnValue(null as unknown as CanvasRenderingContext2D);
    await expect(renderPdfPage(pdf, 1)).rejects.toThrow(/绘制/u);
    expect(canvas.width).toBe(0);
    expect(canvas.height).toBe(0);
    expect(page.render).not.toHaveBeenCalled();
    expect(page.cleanup).toHaveBeenCalledTimes(1);
  });

  it.each([0, NaN, Infinity])('无效页面宽度 %s 在分配像素前被拒绝', async (width) => {
    const { canvas, page, pdf } = fixture(width, 800);
    await expect(renderPdfPage(pdf, 1)).rejects.toThrow(/尺寸/u);
    expect(canvas.width).toBe(0);
    expect(canvas.height).toBe(0);
    expect(page.render).not.toHaveBeenCalled();
    expect(page.cleanup).toHaveBeenCalledTimes(1);
  });

  it.each([
    { page: 0, options: {} },
    { page: 3, options: {} },
    { page: 1, options: { dpi: 301 } },
    { page: 1, options: { dpi: NaN } },
    { page: 1, options: { maxDimension: Infinity } },
  ])('无效绘制参数不打开页面或创建画布 %#', async ({ page, options }) => {
    const { pdf, getPage, createElement } = fixture();
    await expect(renderPdfPage(pdf, page, options)).rejects.toThrow();
    expect(getPage).not.toHaveBeenCalled();
    expect(createElement).not.toHaveBeenCalled();
  });

  it('JPEG 编码传递指定质量并对空结果报错', async () => {
    const { canvas } = fixture();
    await expect(
      canvasBlob(canvas as unknown as HTMLCanvasElement, 'image/jpeg', 0.8),
    ).resolves.toBeInstanceOf(Blob);
    expect(canvas.toBlob).toHaveBeenLastCalledWith(expect.any(Function), 'image/jpeg', 0.8);
    canvas.toBlob.mockImplementation((callback) => callback(null));
    await expect(canvasBlob(canvas as unknown as HTMLCanvasElement)).rejects.toThrow(/图像/u);
  });
});
