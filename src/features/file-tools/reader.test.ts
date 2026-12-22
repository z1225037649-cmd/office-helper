import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { LocalReader } from './reader';

const state = vi.hoisted(() => ({ pdf: undefined as any }));

vi.mock('pdfjs-dist/legacy/build/pdf.mjs', () => ({
  GlobalWorkerOptions: { workerSrc: '' },
  getDocument: () => ({ promise: Promise.resolve(state.pdf), destroy: vi.fn() }),
}));

function createPdf(page: object) {
  return {
    numPages: 1,
    getPage: async () => page,
    destroy: vi.fn(),
  };
}

describe('PDF page canvas cleanup', () => {
  const canvases: { width: number; height: number }[] = [];

  beforeEach(() => {
    canvases.length = 0;
    vi.stubGlobal('window', { location: { href: 'http://localhost/' } });
    vi.stubGlobal('document', {
      createElement: (tag: string) => {
        expect(tag).toBe('canvas');
        const canvas = { width: 0, height: 0, getContext: () => ({}) };
        canvases.push(canvas);
        return canvas;
      },
    });
  });

  afterEach(() => {
    vi.unstubAllGlobals();
  });

  it('clears both pixel-buffer dimensions when PDF.js render fails before OCR begins', async () => {
    const page = {
      getViewport: () => ({ width: 640, height: 480 }),
      getTextContent: async () => ({ items: [] }),
      render: () => ({ promise: Promise.reject(new Error('render failed')) }),
      cleanup: vi.fn(),
    };
    state.pdf = createPdf(page);

    await expect(new LocalReader().read(new File(['pdf'], 'scan.pdf'))).rejects.toThrow(
      'render failed',
    );
    expect(canvases).toHaveLength(1);
    expect(canvases[0]).toMatchObject({ width: 0, height: 0 });
    expect(page.cleanup).toHaveBeenCalledOnce();
  });

  it('preserves the PDF.js invalid-document cause when wrapping the read error', async () => {
    const cause = Object.assign(new Error('malformed PDF'), { name: 'InvalidPDFException' });
    const page = {
      getViewport: () => ({ width: 640, height: 480 }),
      getTextContent: async () => {
        throw cause;
      },
      cleanup: vi.fn(),
    };
    state.pdf = createPdf(page);

    let result: unknown;
    try {
      await new LocalReader().read(new File(['pdf'], 'scan.pdf'));
    } catch (error) {
      result = error;
    }
    expect(result).toBeInstanceOf(Error);
    expect((result as Error).cause).toBe(cause);
  });
});
