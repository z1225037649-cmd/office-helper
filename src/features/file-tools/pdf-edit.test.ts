import { resolve } from 'node:path';
import {
  PDFDict,
  PDFArray,
  PDFDocument,
  PDFName,
  PDFNumber,
  PDFRawStream,
  decodePDFRawStream,
  degrees,
} from 'pdf-lib';
import { getDocument, type PDFDocumentProxy } from 'pdfjs-dist/legacy/build/pdf.mjs';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { editPdf, preparePdfPreview, prepareStampPng, type PdfEditOptions } from './pdf-edit';

const standardFontDataUrl = resolve('node_modules/pdfjs-dist/standard_fonts') + '/';

// PDF parsing/writing is real. The Node suite replaces only browser canvas pixels.
type CanvasRecord = {
  canvas: HTMLCanvasElement;
  context: CanvasRenderingContext2D;
  fills: unknown[][];
  words: string[];
  pixels: Uint8ClampedArray;
  wrotePixels: boolean;
};
const state = vi.hoisted(() => ({
  canvases: [] as CanvasRecord[],
  renders: [] as { page: number; text: string; record: CanvasRecord }[],
  encodeFails: false,
  jpegPadding: 0,
  jpegExceedsLimit: false,
  stampPixels: undefined as readonly number[] | undefined,
}));
const png = Uint8Array.from(
  Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==',
    'base64',
  ),
);
const transparentPng = Uint8Array.from(
  Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DQAAAEgQGALFXOsAAAAABJRU5ErkJggg==',
    'base64',
  ),
);

const jpeg = Uint8Array.of(
  255,
  216,
  255,
  192,
  0,
  17,
  8,
  0,
  1,
  0,
  1,
  3,
  1,
  17,
  0,
  2,
  17,
  1,
  3,
  17,
  1,
  255,
  217,
);

function makeCanvas() {
  const fills: unknown[][] = [];
  const words: string[] = [];
  const pixels = new Uint8ClampedArray(
    state.stampPixels ?? [255, 255, 255, 255, 245, 245, 245, 255, 0, 0, 0, 128, 255, 0, 0, 255],
  );
  const record = { fills, words, pixels, wrotePixels: false } as CanvasRecord;
  const context = {
    fillRect: (...args: unknown[]) => fills.push(args),
    clearRect: vi.fn(),
    drawImage: vi.fn(),
    fillText: (text: string) => words.push(text),
    measureText: (text: string) => ({ width: Array.from(text).length * 16 }),
    save: vi.fn(),
    restore: vi.fn(),
    translate: vi.fn(),
    rotate: vi.fn(),
    scale: vi.fn(),
    setTransform: vi.fn(),
    getImageData: () => ({
      data: pixels,
      width: state.stampPixels ? pixels.length / 4 : 2,
      height: state.stampPixels ? 1 : 2,
    }),
    putImageData: (imageData: ImageData) => {
      pixels.set(imageData.data);
      record.wrotePixels = true;
    },
  } as unknown as CanvasRenderingContext2D;
  const canvas = {
    width: 0,
    height: 0,
    getContext: () => context,
    toBlob: (callback: BlobCallback, type = 'image/png') => {
      const blob = new Blob(
        type === 'image/jpeg' ? [jpeg, new Uint8Array(state.jpegPadding)] : [png],
        { type },
      );
      if (type === 'image/jpeg' && state.jpegExceedsLimit)
        Object.defineProperty(blob, 'arrayBuffer', {
          value: async () => ({ byteLength: 150 * 1024 * 1024 + 1 }),
        });
      callback(state.encodeFails ? null : blob);
    },
  } as unknown as HTMLCanvasElement;
  Object.assign(record, { canvas, context });
  state.canvases.push(record);
  return record;
}

vi.mock('./reader', async (importOriginal) => ({
  ...(await importOriginal<typeof import('./reader')>()),
  openPdfDocument: async (input: File | Uint8Array) =>
    getDocument({
      data: input instanceof Uint8Array ? input.slice() : await input.arrayBuffer(),
      standardFontDataUrl,
      isEvalSupported: false,
    }).promise,
}));

vi.mock('./pdf-render', async (importOriginal) => ({
  ...(await importOriginal<typeof import('./pdf-render')>()),
  renderPdfPage: async (pdf: PDFDocumentProxy, number: number, options?: { dpi?: number }) => {
    const page = await pdf.getPage(number);
    const view = page.getViewport({ scale: 1 });
    const record = makeCanvas();
    record.canvas.width = Math.ceil((view.width * (options?.dpi ?? 150)) / 72);
    record.canvas.height = Math.ceil((view.height * (options?.dpi ?? 150)) / 72);
    state.renders.push({
      page: number,
      text: (await page.getTextContent()).items
        .flatMap((item) => ('str' in item ? item.str : []))
        .join(''),
      record,
    });
    page.cleanup();
    return {
      canvas: record.canvas,
      widthPt: view.width,
      heightPt: view.height,
      dispose: () => {
        record.canvas.width = 0;
        record.canvas.height = 0;
      },
    };
  },
}));

async function source(count = 2, configure?: (pdf: PDFDocument) => void) {
  const pdf = await PDFDocument.create();
  for (let number = 1; number <= count; number++)
    pdf.addPage([400, 300]).drawText(number === 1 ? 'SECRET-13800000000' : 'KEEP-VECTOR-TEXT', {
      x: 70,
      y: 110,
      size: 14,
    });
  configure?.(pdf);
  return new File([new Uint8Array(await pdf.save())], '材料.pdf');
}

async function scanSource(count = 1) {
  const pdf = await PDFDocument.create();
  let seed = 0x12345678;
  const pixels = Uint8Array.from({ length: 256 * 256 * 3 }, () => {
    seed ^= seed << 13;
    seed ^= seed >>> 17;
    seed ^= seed << 5;
    return seed & 255;
  });
  const image = pdf.context.register(
    pdf.context.flateStream(pixels, {
      Type: 'XObject',
      Subtype: 'Image',
      Width: 256,
      Height: 256,
      ColorSpace: 'DeviceRGB',
      BitsPerComponent: 8,
    }),
  );
  for (let index = 0; index < count; index++) {
    const page = pdf.addPage([400, 300]);
    page.node.set(PDFName.of('Resources'), pdf.context.obj({ XObject: { Scan: image } }));
    page.node.set(
      PDFName.of('Contents'),
      pdf.context.register(pdf.context.flateStream('q 400 0 0 300 0 0 cm /Scan Do Q')),
    );
  }
  return new File([new Uint8Array(await pdf.save())], '扫描件.pdf');
}

async function resourceLeakSource(nested: boolean) {
  const pdf = await PDFDocument.create();
  const font = pdf.context.register(
    pdf.context.obj({
      Type: 'Font',
      Subtype: 'Type1',
      BaseFont: 'Helvetica',
      Encoding: 'WinAnsiEncoding',
    }),
  );
  const text = (value: string) => 'BT /F1 14 Tf 70 110 Td (' + value + ') Tj ET';
  const secret = pdf.context.register(
    pdf.context.flateStream(text('SECRET_PHONE_13800138000'), {
      Type: 'XObject',
      Subtype: 'Form',
      BBox: [0, 0, 400, 300],
      Resources: { Font: { F1: font } },
    }),
  );
  // The public content never invokes /Secret, but the resources still reference it.
  const sharedResources = pdf.context.register(
    pdf.context.obj({ Font: { F1: font }, XObject: { Secret: secret } }),
  );
  const first = pdf.addPage([400, 300]);
  first.node.set(PDFName.of('Resources'), sharedResources);
  first.node.set(
    PDFName.of('Contents'),
    pdf.context.register(pdf.context.flateStream('q /Secret Do Q')),
  );

  const second = pdf.addPage([400, 300]);
  if (nested) {
    const publicForm = pdf.context.register(
      pdf.context.flateStream(text('PUBLIC_TEXT'), {
        Type: 'XObject',
        Subtype: 'Form',
        BBox: [0, 0, 400, 300],
        Resources: sharedResources,
      }),
    );
    second.node.set(PDFName.of('Resources'), pdf.context.obj({ XObject: { Public: publicForm } }));
    second.node.set(
      PDFName.of('Contents'),
      pdf.context.register(pdf.context.flateStream('q /Public Do Q')),
    );
  } else {
    second.node.set(PDFName.of('Resources'), sharedResources);
    second.node.set(
      PDFName.of('Contents'),
      pdf.context.register(pdf.context.flateStream(text('PUBLIC_TEXT'))),
    );
  }
  return new File([new Uint8Array(await pdf.save())], '共享资源.pdf');
}

async function patternSource() {
  return source(2, (pdf) => {
    const pattern = pdf.context.register(
      pdf.context.flateStream('0.7 0.7 0.7 rg 0 0 4 4 re f', {
        Type: 'Pattern',
        PatternType: 1,
        PaintType: 1,
        TilingType: 1,
        BBox: [0, 0, 8, 8],
        XStep: 8,
        YStep: 8,
        Resources: {},
      }),
    );
    const page = pdf.getPage(1);
    page.node.Resources()!.set(PDFName.of('Pattern'), pdf.context.obj({ Hatch: pattern }));
    page.node.addContentStream(
      pdf.context.register(pdf.context.flateStream('q /Pattern cs /Hatch scn 0 0 40 40 re f Q')),
    );
  });
}

async function sharedDrawingSource(kind: 'contents' | 'form' | 'nested-form' | 'image' | 'mask') {
  const pdf = await PDFDocument.create();
  const font = pdf.context.register(
    pdf.context.obj({ Type: 'Font', Subtype: 'Type1', BaseFont: 'Helvetica' }),
  );
  const text =
    'BT /F1 14 Tf 30 100 Td (CROPPED-SECRET-13800138000) Tj ET\n' +
    'BT /F1 14 Tf 330 100 Td (PUBLIC-RIGHT-HALF) Tj ET';
  const imageKind = kind === 'image' || kind === 'mask';
  const pixels = Uint8Array.from({ length: 600 * 200 * (kind === 'mask' ? 1 : 3) }, (_, i) =>
    i % 43 < 21 ? 28 : 203,
  );
  const shared = pdf.context.register(
    pdf.context.flateStream(
      imageKind ? pixels : text,
      imageKind
        ? {
            Type: 'XObject',
            Subtype: 'Image',
            Width: 600,
            Height: 200,
            ColorSpace: kind === 'mask' ? 'DeviceGray' : 'DeviceRGB',
            BitsPerComponent: 8,
          }
        : {
            Type: 'XObject',
            Subtype: 'Form',
            BBox: [0, 0, 600, 200],
            Resources: { Font: { F1: font } },
          },
    ),
  );
  // This wrapper deliberately inherits the invoking page's resources.
  const wrapper =
    kind === 'nested-form'
      ? pdf.context.register(
          pdf.context.flateStream('q /Shared Do Q', {
            Type: 'XObject',
            Subtype: 'Form',
            BBox: [0, 0, 600, 200],
          }),
        )
      : undefined;
  const sharedContents = pdf.context.register(pdf.context.flateStream(text));
  for (let index = 0; index < 2; index++) {
    const page = pdf.addPage([600, 200]);
    page.setCropBox(index * 300, 0, 300, 200);
    // Separate base images share only the soft mask, which also carries source pixels.
    const drawing =
      kind === 'mask'
        ? pdf.context.register(
            pdf.context.flateStream(new Uint8Array(600 * 200 * 3).fill(80), {
              Type: 'XObject',
              Subtype: 'Image',
              Width: 600,
              Height: 200,
              ColorSpace: 'DeviceRGB',
              BitsPerComponent: 8,
              SMask: shared,
            }),
          )
        : shared;
    page.node.set(
      PDFName.of('Resources'),
      pdf.context.obj({
        Font: { F1: font },
        XObject: { Shared: drawing, ...(wrapper ? { Wrapper: wrapper } : {}) },
      }),
    );
    page.node.set(
      PDFName.of('Contents'),
      kind === 'contents'
        ? pdf.context.obj([sharedContents])
        : pdf.context.register(
            pdf.context.flateStream(
              imageKind
                ? 'q 600 0 0 200 0 0 cm /Shared Do Q'
                : wrapper
                  ? 'q /Wrapper Do Q'
                  : 'q /Shared Do Q',
            ),
          ),
    );
  }
  // A common font alone must not flatten this unrelated page.
  const third = pdf.addPage([600, 200]);
  third.node.set(PDFName.of('Resources'), pdf.context.obj({ Font: { F1: font } }));
  third.node.set(
    PDFName.of('Contents'),
    pdf.context.register(
      pdf.context.flateStream('BT /F1 14 Tf 30 100 Td (INDEPENDENT-PUBLIC-TEXT) Tj ET'),
    ),
  );
  return { file: new File([new Uint8Array(await pdf.save())], '裁剪共享内容.pdf'), pixels };
}

async function inspect(input: Uint8Array | Blob) {
  const job = getDocument({
    data: input instanceof Uint8Array ? input.slice() : await input.arrayBuffer(),
    standardFontDataUrl,
    isEvalSupported: false,
  });
  try {
    const pdf = await job.promise;
    const pages = [];
    for (let number = 1; number <= pdf.numPages; number++) {
      const page = await pdf.getPage(number);
      const viewport = page.getViewport({ scale: 1 });
      const content = await page.getTextContent();
      const items = content.items.flatMap((item) =>
        'str' in item
          ? [
              {
                text: item.str,
                point: viewport.convertToViewportPoint(item.transform[4], item.transform[5]),
              },
            ]
          : [],
      );
      pages.push({ width: viewport.width, height: viewport.height, items });
      page.cleanup();
    }
    return pages;
  } finally {
    await job.destroy();
  }
}

function streams(pdf: PDFDocument) {
  return pdf.context
    .enumerateIndirectObjects()
    .flatMap(([, object]) =>
      object instanceof PDFRawStream &&
      object.dict.get(PDFName.of('Subtype')) !== PDFName.of('Image')
        ? [Buffer.from(decodePDFRawStream(object).decode()).toString('latin1')]
        : [],
    )
    .join(String.fromCharCode(10));
}

function imageStreams(pdf: PDFDocument) {
  return pdf.context
    .enumerateIndirectObjects()
    .map(([, object]) => object)
    .filter(
      (object): object is PDFRawStream =>
        object instanceof PDFRawStream &&
        object.dict.get(PDFName.of('Subtype')) === PDFName.of('Image'),
    );
}

function expectPageImagesPainted(pdf: PDFDocument, index: number) {
  const page = pdf.getPage(index);
  const contents = page.node.Contents();
  const objects = contents instanceof PDFArray ? contents.asArray() : [contents];
  const content = objects
    .map((object) => pdf.context.lookup(object))
    .flatMap((object) =>
      object instanceof PDFRawStream
        ? [Buffer.from(decodePDFRawStream(object).decode()).toString('latin1')]
        : [],
    )
    .join('\n');
  const resources = page.node.Resources()!;
  const imageNames = resources
    .lookup(PDFName.of('XObject'), PDFDict)
    .entries()
    .filter(([, ref]) => {
      const object = pdf.context.lookup(ref);
      return (
        object instanceof PDFRawStream &&
        object.dict.get(PDFName.of('Subtype')) === PDFName.of('Image')
      );
    })
    .map(([name]) => name.asString());
  for (const name of imageNames) expect(content).toContain(name + ' Do');
  for (const [name] of resources.lookup(PDFName.of('ExtGState'), PDFDict).entries())
    expect(content).toContain(name.asString() + ' gs');
  return imageNames.length;
}

function alphaValues(pdf: PDFDocument) {
  const values: number[] = [];
  const seen = new Set<unknown>();
  const visit = (object: unknown) => {
    if (seen.has(object)) return;
    seen.add(object);
    if (object instanceof PDFDict) {
      const alpha = object.lookupMaybe(PDFName.of('ca'), PDFNumber);
      if (alpha) values.push(alpha.asNumber());
      for (const [, value] of object.entries()) visit(pdf.context.lookup(value));
    } else if (object instanceof PDFArray) {
      for (const value of object.asArray()) visit(pdf.context.lookup(value));
    }
  };
  for (const [, object] of pdf.context.enumerateIndirectObjects()) visit(object);
  return values;
}

const stamp = () => ({
  pngBytes: png.slice(),
  pagesSpec: '1',
  widthMm: 30,
  opacity: 0.4,
  xRatio: 0.5,
  yRatio: 0.5,
});

async function cleanedStampPixels(input: readonly number[], strength?: number) {
  state.stampPixels = input;
  await prepareStampPng(new File([png], '印章.png', { type: 'image/png' }), true, strength);
  return state.canvases.at(-1)!.pixels;
}

describe('PDF 编辑参数与结构保护', () => {
  it.each([
    { watermark: { text: '内部', opacity: 0.81, fontSizePt: 28, angle: -35, tiled: false } },
    { watermark: { text: ' ', opacity: 0.2, fontSizePt: 28, angle: -35, tiled: false } },
    { watermark: { text: '内部', opacity: 0.2, fontSizePt: Infinity, angle: -35, tiled: false } },
    { compress: { dpi: 72, jpegQuality: 0.8 } },
    { compress: { dpi: 150, jpegQuality: 0.99 } },
    { redactions: [{ page: 1, xRatio: 0.9, yRatio: 0, wRatio: 0.2, hRatio: 0.2 }] },
    { redactions: [{ page: 1, xRatio: 0.1, yRatio: 0, wRatio: 0, hRatio: 0.2 }] },
    { redactions: [{ page: 1, xRatio: 0.1, yRatio: NaN, wRatio: 0.2, hRatio: 0.2 }] },
  ])('拒绝非法水印、压缩与打码范围 %#', async (options) => {
    await expect(editPdf(await source(), options as PdfEditOptions)).rejects.toThrow();
    expect(state.renders).toHaveLength(0);
  });
  it.each([
    { stamp: { ...stamp(), opacity: 1.01 } },
    { stamp: { ...stamp(), opacity: 0.09 } },
    { stamp: { ...stamp(), opacity: NaN } },
    { stamp: { ...stamp(), widthMm: 9 } },
    { stamp: { ...stamp(), widthMm: 121 } },
    { stamp: { ...stamp(), xRatio: -0.01 } },
    { stamp: { ...stamp(), yRatio: Infinity } },
    { stamp: { ...stamp(), pagesSpec: '3' } },
    { stamp: { ...stamp(), pagesSpec: '1,' } },
    { stamp: { ...stamp(), mode: 'crossPage', pagesSpec: '1' } },
    { stamp: { ...stamp(), mode: 'crossPage', pagesSpec: '1,1' } },
    { stamp: { ...stamp(), mode: 'invalid' } },
    { stamp: { ...stamp(), mode: 'crossPage', edge: 'top' } },
    { rotations: [{ page: 0, angle: 90 }] },
    { rotations: [{ page: 3, angle: 90 }] },
    { rotations: [{ page: 1, angle: 45 }] },
  ])('拒绝非法印章与旋转参数 %#', async (options) => {
    await expect(editPdf(await source(), options as PdfEditOptions)).rejects.toThrow();
    expect(state.renders).toHaveLength(0);
  });
  it('拒绝损坏、加密、交互表单和 XFA', async () => {
    await expect(editPdf(new File(['broken'], '损坏.pdf'), {})).rejects.toThrow(/损坏|读取/u);
    const form = await source(1, (pdf) =>
      pdf.getForm().createTextField('name').addToPage(pdf.getPage(0)),
    );
    await expect(editPdf(form, {})).rejects.toThrow(/表单|静态/u);
    const xfa = await source(1, (pdf) =>
      pdf.getForm().acroForm.dict.set(PDFName.of('XFA'), pdf.context.obj([])),
    );
    await expect(editPdf(xfa, {})).rejects.toThrow(/表单|静态/u);
    const encrypted = await source(1, (pdf) => {
      pdf.context.trailerInfo.Encrypt = pdf.context.register(
        pdf.context.obj({ Filter: 'Standard' }),
      );
    });
    await expect(editPdf(encrypted, {})).rejects.toThrow(/加密/u);
  });

  it('在处理前限制 40 MB 和 500 页', async () => {
    const tooBig = await source(1);
    Object.defineProperty(tooBig, 'size', { value: 40 * 1024 * 1024 + 1 });
    await expect(editPdf(tooBig, {})).rejects.toThrow(/40/u);
    await expect(editPdf(await source(501), {})).rejects.toThrow(/500/u);
    expect(state.renders).toHaveLength(0);
  });
  it('拒绝未拍平的批注和印章，提示先导出静态 PDF', async () => {
    const file = await source(1, (pdf) => {
      const annotation = pdf.context.register(
        pdf.context.obj({ Type: 'Annot', Subtype: 'Stamp', Rect: [20, 20, 80, 80] }),
      );
      pdf.getPage(0).node.addAnnot(annotation);
    });
    await expect(editPdf(file, {})).rejects.toThrow(/注释|印章|静态/u);
    expect(state.renders).toHaveLength(0);
  });
});

beforeEach(() => {
  state.canvases.length = 0;
  state.renders.length = 0;
  state.encodeFails = false;
  state.jpegPadding = 0;
  state.jpegExceedsLimit = false;
  state.stampPixels = undefined;
  vi.stubGlobal('document', { createElement: () => makeCanvas().canvas });
  vi.stubGlobal('createImageBitmap', async () => ({
    width: state.stampPixels ? state.stampPixels.length / 4 : 2,
    height: state.stampPixels ? 1 : 2,
    close: vi.fn(),
  }));
});
afterEach(() => vi.unstubAllGlobals());

describe('真打码的内容销毁和内存释放', () => {
  it.each(
    (['contents', 'form', 'nested-form', 'image', 'mask'] as const).flatMap((kind) =>
      [false, true].map((compress) => ({ kind, compress })),
    ),
  )(
    '裁剪页共用 $kind 时栅格化关联页并删除隐藏原件，压缩回退=$compress',
    async ({ kind, compress }) => {
      if (compress) state.jpegPadding = 40_000;
      const { file, pixels } = await sharedDrawingSource(kind);
      const { output, compression } = await editPdf(file, {
        redactions: [{ page: 1, xRatio: 0.02, yRatio: 0.3, wRatio: 0.96, hRatio: 0.5 }],
        ...(compress ? { compress: { dpi: 150 as const, jpegQuality: 0.8 } } : {}),
      });
      if (compress) expect(compression?.applied).toBe(false);
      const after = await inspect(output.blob);
      expect(after.map((page) => [page.width, page.height])).toEqual([
        [300, 200],
        [300, 200],
        [600, 200],
      ]);
      expect(after[0]?.items).toHaveLength(0);
      expect(after[1]?.items).toHaveLength(0);
      expect(after[2]?.items.map((item) => item.text).join('')).toBe('INDEPENDENT-PUBLIC-TEXT');
      expect(state.renders.map((render) => render.page)).toEqual(
        compress ? [1, 2, 1, 2, 3] : [1, 2],
      );
      expect(state.renders[0]?.record.fills.length).toBeGreaterThan(0);
      expect(state.renders[1]?.record.fills).toHaveLength(0);
      const pdf = await PDFDocument.load(await output.blob.arrayBuffer());
      expect(streams(pdf)).not.toContain('CROPPED-SECRET-13800138000');
      for (const [, object] of pdf.context.enumerateIndirectObjects()) {
        if (
          object instanceof PDFRawStream &&
          object.dict.get(PDFName.of('Subtype')) === PDFName.of('Image')
        )
          expect(Buffer.from(decodePDFRawStream(object).decode()).equals(Buffer.from(pixels))).toBe(
            false,
          );
      }
      expect(
        state.renders.every(
          ({ record }) => record.canvas.width === 0 && record.canvas.height === 0,
        ),
      ).toBe(true);
    },
  );

  it('无法分析的图案自动安全转图片，同一输入也可继续执行最后的压缩', async () => {
    const file = await patternSource();
    const options = {
      redactions: [{ page: 1, xRatio: 0.1, yRatio: 0.2, wRatio: 0.8, hRatio: 0.5 }],
    };
    const before = await inspect(file);
    expect(before[1]?.items.map((item) => item.text).join('')).toBe('KEEP-VECTOR-TEXT');
    const mixed = await editPdf(file, options);
    const mixedPages = await inspect(mixed.output.blob);
    expect(mixedPages.every((page) => page.items.length === 0)).toBe(true);
    expect(state.renders.map((render) => render.page)).toEqual([1, 2]);
    expect(streams(await PDFDocument.load(await mixed.output.blob.arrayBuffer()))).not.toContain(
      'SECRET-13800000000',
    );
    expect(
      state.renders.every(({ record }) => record.canvas.width === 0 && record.canvas.height === 0),
    ).toBe(true);

    const previousRenders = state.renders.length;
    const { output } = await editPdf(file, {
      ...options,
      compress: { dpi: 150, jpegQuality: 0.8 },
    });
    const after = await inspect(output.blob);
    expect(after).toHaveLength(2);
    expect(after.every((page) => page.items.length === 0)).toBe(true);
    expect(new Set(state.renders.slice(previousRenders).map((render) => render.page))).toEqual(
      new Set([1, 2]),
    );
    const pdf = await PDFDocument.load(await output.blob.arrayBuffer());
    const decoded = streams(pdf);
    expect(decoded).not.toContain('SECRET-13800000000');
    expect(decoded).not.toContain(Buffer.from('SECRET-13800000000').toString('hex').toUpperCase());
  });

  it.each(['内容流字典', '字体字典'])(
    '删除%s指向敏感 Form 的私有引用，保留公共文字',
    async (location) => {
      const pdf = await PDFDocument.load(await (await resourceLeakSource(false)).arrayBuffer());
      const page = pdf.getPage(1);
      const resources = page.node.Resources()!.clone();
      const secret = resources.lookup(PDFName.of('XObject'), PDFDict).get(PDFName.of('Secret'))!;
      // Only the private reference can carry /Secret from this page; its drawing resources cannot.
      resources.delete(PDFName.of('XObject'));
      page.node.set(PDFName.of('Resources'), resources);
      const contents = page.node.lookup(PDFName.of('Contents'));
      if (!(contents instanceof PDFRawStream))
        throw new Error('Expected a raw content stream fixture');
      const holder =
        location === '内容流字典'
          ? contents.dict
          : resources.lookup(PDFName.of('Font'), PDFDict).lookup(PDFName.of('F1'), PDFDict);
      holder.set(PDFName.of('PrivateSource'), secret);
      const file = new File([new Uint8Array(await pdf.save())], '私有资源引用.pdf');
      expect(streams(await PDFDocument.load(await file.arrayBuffer()))).toContain(
        'SECRET_PHONE_13800138000',
      );
      const { output } = await editPdf(file, {
        redactions: [{ page: 1, xRatio: 0.1, yRatio: 0.2, wRatio: 0.8, hRatio: 0.5 }],
      });
      const after = await inspect(output.blob);
      expect(after[0]?.items).toHaveLength(0);
      expect(after[1]?.items.map((item) => item.text).join('')).toBe('PUBLIC_TEXT');
      const decoded = streams(await PDFDocument.load(await output.blob.arrayBuffer()));
      expect(decoded).not.toContain('SECRET_PHONE_13800138000');
      expect(decoded.toLowerCase()).not.toContain(
        Buffer.from('SECRET_PHONE_13800138000').toString('hex'),
      );
    },
  );

  it('字符串、转义括号、十六进制和注释中的假资源操作不会带入未使用的敏感 Form', async () => {
    const pdf = await PDFDocument.load(await (await resourceLeakSource(false)).arrayBuffer());
    const slash = String.fromCharCode(92);
    const hexText = Buffer.from('/Secret Do').toString('hex');
    const contents = [
      '% /Secret Do',
      'BT /F1 14 Tf 70 110 Td (PUBLIC_TEXT /Secret Do) Tj',
      '0 -20 Td (escaped ' + slash + '( /Secret Do ' + slash + ')) Tj',
      '0 -20 Td <' + hexText + '> Tj ET',
    ].join(String.fromCharCode(10));
    pdf
      .getPage(1)
      .node.set(PDFName.of('Contents'), pdf.context.register(pdf.context.flateStream(contents)));
    const file = new File([new Uint8Array(await pdf.save())], '文字中的资源名.pdf');
    const before = await inspect(file);
    const publicText = before[1]!.items.map((item) => item.text).join('');
    expect(publicText).toContain('PUBLIC_TEXT /Secret Do');
    expect(publicText).toContain('escaped ( /Secret Do )');
    expect(publicText.split('/Secret Do')).toHaveLength(4);
    const { output } = await editPdf(file, {
      redactions: [{ page: 1, xRatio: 0.1, yRatio: 0.2, wRatio: 0.8, hRatio: 0.5 }],
    });
    const after = await inspect(output.blob);
    expect(after[1]?.items.map((item) => item.text).join('')).toBe(publicText);
    expect(streams(await PDFDocument.load(await output.blob.arrayBuffer()))).not.toContain(
      'SECRET_PHONE_13800138000',
    );
    expect(state.renders).toHaveLength(1);
  });

  it.each([
    { nested: false, label: '共享 Resources 中未用的 Secret XObject' },
    { nested: true, label: '嵌套 Form Resources 中未用的 Secret XObject' },
  ])('打码后彻底移除 $label，保留未打码页的矢量文字', async ({ nested }) => {
    const file = await resourceLeakSource(nested);
    const before = await inspect(file);
    expect(before[0]?.items.map((item) => item.text).join('')).toBe('SECRET_PHONE_13800138000');
    expect(before[1]?.items.map((item) => item.text).join('')).toBe('PUBLIC_TEXT');

    const { output } = await editPdf(file, {
      redactions: [{ page: 1, xRatio: 0.1, yRatio: 0.2, wRatio: 0.8, hRatio: 0.5 }],
    });
    const after = await inspect(output.blob);
    expect(after[0]?.items).toHaveLength(0);
    expect(after[1]?.items.map((item) => item.text).join('')).toBe('PUBLIC_TEXT');
    expect(state.renders).toHaveLength(1);
    expect(state.renders[0]?.text).toBe('SECRET_PHONE_13800138000');

    const pdf = await PDFDocument.load(await output.blob.arrayBuffer());
    const decoded = streams(pdf);
    expect(decoded).not.toContain('SECRET_PHONE_13800138000');
    expect(decoded.toLowerCase()).not.toContain(
      Buffer.from('SECRET_PHONE_13800138000').toString('hex').toLowerCase(),
    );
  });

  it('选中较小的压缩结果时，安全底稿转为无原始文字层的图片页', async () => {
    const { output, compression } = await editPdf(await source(), {
      redactions: [{ page: 1, xRatio: 0.1, yRatio: 0.2, wRatio: 0.6, hRatio: 0.2 }],
      stamp: stamp(),
      compress: { dpi: 150, jpegQuality: 0.8 },
    });
    const pages = await inspect(output.blob);
    expect(compression?.applied).toBe(true);
    expect(output.blob.size).toBe(compression?.candidateSize);
    expect(pages).toHaveLength(2);
    expect(pages.every((page) => page.items.length === 0)).toBe(true);
    const pdf = await PDFDocument.load(await output.blob.arrayBuffer());
    expect(streams(pdf)).not.toContain(Buffer.from('SECRET').toString('hex').toUpperCase());
    expect(state.renders.length).toBeGreaterThanOrEqual(2);
    expect(state.renders.at(-1)?.record.fills.length).toBe(0);
    expect(
      state.renders.every(({ record }) => record.canvas.width === 0 && record.canvas.height === 0),
    ).toBe(true);
  });

  it('编码失败也释放已分配的页画布', async () => {
    state.encodeFails = true;
    await expect(
      editPdf(await source(), {
        redactions: [{ page: 1, xRatio: 0.1, yRatio: 0.2, wRatio: 0.6, hRatio: 0.2 }],
      }),
    ).rejects.toThrow();
    expect(state.renders).toHaveLength(1);
    expect(state.renders[0]?.record.canvas.width).toBe(0);
    expect(state.renders[0]?.record.canvas.height).toBe(0);
  });
  it('仅栅格化打码页，跨页链接也不能把原始敏感内容带入导出', async () => {
    const file = await source(2, (pdf) => {
      const link = pdf.context.register(
        pdf.context.obj({
          Type: 'Annot',
          Subtype: 'Link',
          Rect: [0, 0, 80, 20],
          Dest: [pdf.getPage(0).ref, 'Fit'],
        }),
      );
      pdf.getPage(1).node.addAnnot(link);
    });
    const { output } = await editPdf(file, {
      redactions: [{ page: 1, xRatio: 0.1, yRatio: 0.2, wRatio: 0.6, hRatio: 0.2 }],
    });
    const pages = await inspect(output.blob);
    expect(pages[0]?.items).toHaveLength(0);
    expect(pages[1]?.items.map((item) => item.text).join('')).toContain('KEEP-VECTOR-TEXT');
    const pdf = await PDFDocument.load(await output.blob.arrayBuffer());
    const decoded = streams(pdf);
    expect(decoded).not.toContain('SECRET-13800000000');
    expect(decoded.toLowerCase()).not.toContain(
      Buffer.from('SECRET-13800000000').toString('hex').toLowerCase(),
    );
    expect(state.renders).toHaveLength(1);
    expect(state.renders[0]?.record.fills.length).toBeGreaterThan(0);
    expect(
      state.renders.every(({ record }) => record.canvas.width === 0 && record.canvas.height === 0),
    ).toBe(true);
    for (const [, object] of pdf.context.enumerateIndirectObjects())
      if (object instanceof PDFDict)
        expect(object.get(PDFName.of('Subtype'))).not.toBe(PDFName.of('Link'));
  });
});

describe('压缩结果选择与清晰覆盖图层', () => {
  it.each(
    (['single', 'crossPage'] as const).flatMap((mode) =>
      [false, true].map((applied) => ({ mode, applied })),
    ),
  )('最终页内容流实际绘制$mode章、页码和水印，采用压缩=$applied', async ({ mode, applied }) => {
    if (!applied) state.jpegPadding = 40_000;
    const widePng = png.slice();
    new DataView(widePng.buffer).setUint32(16, 4);
    new DataView(widePng.buffer).setUint32(20, 4);
    vi.stubGlobal('createImageBitmap', async () => ({ width: 4, height: 4, close: vi.fn() }));
    const { output, compression } = await editPdf(applied ? await scanSource(3) : await source(3), {
      stamp: {
        ...stamp(),
        pngBytes: mode === 'crossPage' ? widePng : transparentPng,
        mode,
        pagesSpec: '1-3',
      },
      watermark: { text: '每页可见', opacity: 0.2, fontSizePt: 28, angle: 0, tiled: false },
      pageNumber: {
        format: 'page-of-total',
        position: 'bottom-center',
        skipFirstPage: false,
        fontSizePt: 10,
      },
      compress: { dpi: 150, jpegQuality: 0.8 },
    });
    expect(compression?.applied).toBe(applied);
    const pdf = await PDFDocument.load(await output.blob.arrayBuffer());
    for (let index = 0; index < 3; index++) {
      // Decode only streams reachable from this page's /Contents. Images and
      // opacity dictionaries in /Resources do not prove that anything is drawn.
      expect(expectPageImagesPainted(pdf, index)).toBe(applied ? 4 : 3);
    }
  });

  it('压缩候选提前超过150MB时释放画布并回退到安全编辑结果', async () => {
    state.jpegExceedsLimit = true;
    const { output, compression } = await editPdf(await source(), {
      redactions: [{ page: 1, xRatio: 0.1, yRatio: 0.2, wRatio: 0.8, hRatio: 0.5 }],
      compress: { dpi: 150, jpegQuality: 0.8 },
    });
    expect(compression).toEqual({ applied: false, uncompressedSize: output.blob.size });
    const pages = await inspect(output.blob);
    expect(pages[0]?.items).toHaveLength(0);
    expect(pages[1]?.items.map((item) => item.text).join('')).toBe('KEEP-VECTOR-TEXT');
    expect(streams(await PDFDocument.load(await output.blob.arrayBuffer()))).not.toContain(
      'SECRET',
    );
    expect(state.canvases.every(({ canvas }) => canvas.width === 0 && canvas.height === 0)).toBe(
      true,
    );
  });

  it('未压缩安全底稿超过150MB时仍可导出合规的较小压缩候选', async () => {
    const file = await source();
    const NativeBlob = Blob;
    let pdfBlobs = 0;
    vi.stubGlobal(
      'Blob',
      class extends NativeBlob {
        private readonly oversized: boolean;
        constructor(parts: BlobPart[], options: BlobPropertyBag) {
          super(parts, options);
          this.oversized = options.type === 'application/pdf' && pdfBlobs++ === 0;
        }
        get size() {
          return this.oversized ? 150 * 1024 * 1024 + 1 : super.size;
        }
      },
    );
    const { output, compression } = await editPdf(file, {
      compress: { dpi: 150, jpegQuality: 0.8 },
    });
    expect(compression?.applied).toBe(true);
    expect(compression?.uncompressedSize).toBe(150 * 1024 * 1024 + 1);
    expect(output.blob.size).toBe(compression?.candidateSize);
    expect(output.blob.size).toBeLessThan(150 * 1024 * 1024);
  });

  it.each([false, true])('压缩变大时保留全部修改和安全资源，嵌套资源=%s', async (nested) => {
    state.jpegPadding = 40_000;
    const file = await resourceLeakSource(nested);
    const { output, compression } = await editPdf(file, {
      rotations: [{ page: 1, angle: 90 }],
      normalizeToA4: true,
      redactions: [{ page: 1, xRatio: 0.1, yRatio: 0.2, wRatio: 0.8, hRatio: 0.5 }],
      stamp: stamp(),
      watermark: { text: '机密', opacity: 0.2, fontSizePt: 28, angle: 0, tiled: false },
      pageNumber: {
        format: 'page-of-total',
        position: 'bottom-center',
        skipFirstPage: false,
        fontSizePt: 10,
      },
      compress: { dpi: 150, jpegQuality: 0.8 },
    });
    expect(compression?.applied).toBe(false);
    expect(compression!.candidateSize).toBeGreaterThan(compression!.uncompressedSize);
    expect(output.blob.size).toBe(compression!.uncompressedSize);
    const pages = await inspect(output.blob);
    expect(pages[0]?.items).toHaveLength(0);
    expect(pages[1]?.items.map((item) => item.text).join('')).toBe('PUBLIC_TEXT');
    for (const page of pages) {
      expect(page.width).toBeCloseTo(595.28, 1);
      expect(page.height).toBeCloseTo(841.89, 1);
    }
    const pdf = await PDFDocument.load(await output.blob.arrayBuffer());
    const decoded = streams(pdf);
    expect(decoded).not.toContain('SECRET_PHONE_13800138000');
    expect(decoded.toLowerCase()).not.toContain(
      Buffer.from('SECRET_PHONE_13800138000').toString('hex'),
    );
    expect(alphaValues(pdf)).toEqual(expect.arrayContaining([0.4, 0.2]));
    for (let index = 0; index < pdf.getPageCount(); index++) expectPageImagesPainted(pdf, index);
    for (const page of pdf.getPages())
      expect(
        page.node.Resources()!.lookup(PDFName.of('XObject'), PDFDict).entries().length,
      ).toBeGreaterThanOrEqual(3);
    expect(state.canvases.flatMap(({ words }) => words)).toEqual(
      expect.arrayContaining(['机密', '第 1 页 / 共 2 页', '第 2 页 / 共 2 页']),
    );
    // The original sensitive page is read once for redaction. Compression reads
    // only the safe base and never sees its removed text or any overlay pixels.
    expect(state.renders[0]?.record.fills.length).toBeGreaterThan(0);
    expect(state.renders.slice(1).every(({ text }) => !text.includes('SECRET'))).toBe(true);
    expect(
      imageStreams(pdf).some(
        (image) => image.dict.get(PDFName.of('Filter')) === PDFName.of('DCTDecode'),
      ),
    ).toBe(false);
    expect(state.canvases.every(({ canvas }) => canvas.width === 0 && canvas.height === 0)).toBe(
      true,
    );
  });

  it('扫描图像确实缩小时采用压缩结果，印章、页码和水印仍是独立无损透明图层', async () => {
    const file = await scanSource();
    expect(file.size).toBeGreaterThan(150_000);
    const { output, compression } = await editPdf(file, {
      stamp: { ...stamp(), pngBytes: transparentPng },
      watermark: { text: '清晰水印', opacity: 0.2, fontSizePt: 28, angle: 0, tiled: false },
      pageNumber: {
        format: 'page-only',
        position: 'bottom-center',
        skipFirstPage: false,
        fontSizePt: 10,
      },
      compress: { dpi: 150, jpegQuality: 0.8 },
    });
    expect(compression?.applied).toBe(true);
    expect(output.blob.size).toBe(compression!.candidateSize);
    expect(output.blob.size).toBeLessThan(compression!.uncompressedSize / 10);
    const pdf = await PDFDocument.load(await output.blob.arrayBuffer());
    const pageImages = pdf.getPage(0).node.Resources()!.lookup(PDFName.of('XObject'), PDFDict);
    const images = pageImages.entries().map(([, ref]) => {
      const image = pdf.context.lookup(ref);
      if (!(image instanceof PDFRawStream)) throw new Error('Expected an image stream');
      return image;
    });
    expect(images.map((image) => image.dict.get(PDFName.of('Filter')))).toEqual([
      PDFName.of('DCTDecode'),
      PDFName.of('FlateDecode'),
      PDFName.of('FlateDecode'),
      PDFName.of('FlateDecode'),
    ]);
    expect(images.at(-1)!.dict.has(PDFName.of('SMask'))).toBe(true);
    const alpha = pdf.context.lookup(images.at(-1)!.dict.get(PDFName.of('SMask')));
    if (!(alpha instanceof PDFRawStream)) throw new Error('Expected a stamp alpha stream');
    expect(Array.from(decodePDFRawStream(alpha).decode())).toEqual([128]);
    expect(alphaValues(pdf)).toEqual(expect.arrayContaining([0.4, 0.2]));
    expect(expectPageImagesPainted(pdf, 0)).toBe(4);
    expect(state.renders).toHaveLength(1);
    expect(state.renders[0]?.record.words).toHaveLength(0);
    expect(state.canvases.every(({ canvas }) => canvas.width === 0 && canvas.height === 0)).toBe(
      true,
    );
  });
});

describe('透明印章、页码和中文水印', () => {
  it('默认抠除灰纸底，保护淡红、极淡红和黑墨的原始颜色与透明度', async () => {
    const pixels = await cleanedStampPixels([
      200, 198, 195, 255, 250, 220, 220, 255, 250, 244, 244, 128, 0, 0, 0, 64,
    ]);
    expect(pixels[3]).toBe(0);
    expect(Array.from(pixels.slice(4))).toEqual([
      250, 220, 220, 255, 250, 244, 244, 128, 0, 0, 0, 64,
    ]);
  });

  it('提高抠除强度时灰底透明度单调增加，强度两个端点均可使用', async () => {
    const grayPaper = [175, 173, 171, 255];
    const alphas = [];
    for (const strength of [0, 50, 100])
      alphas.push((await cleanedStampPixels(grayPaper, strength))[3]!);
    expect(alphas[0]).toBeGreaterThan(alphas[1]!);
    expect(alphas[1]).toBeGreaterThan(alphas[2]!);
  });

  it('默认羽化产生中间 alpha，并按比例乘以已有 alpha', async () => {
    const pixels = await cleanedStampPixels([
      187, 187, 187, 255, 187, 187, 187, 128, 187, 187, 187, 0,
    ]);
    const opaque = pixels[3]!;
    const translucent = pixels[7]!;
    expect(opaque).toBeGreaterThan(0);
    expect(opaque).toBeLessThan(255);
    expect(translucent).toBeGreaterThan(0);
    expect(translucent).toBeLessThan(128);
    expect(Math.abs(translucent - (opaque * 128) / 255)).toBeLessThanOrEqual(1);
    expect(pixels[11]).toBe(0);
  });

  it('羽化去除混白污染，红色边缘保持红色且 RGB 不会漂白', async () => {
    const pixels = await cleanedStampPixels([192, 188, 188, 255]);
    const [red, green, blue, alpha] = Array.from(pixels) as [number, number, number, number];
    expect(alpha).toBeGreaterThan(0);
    expect(alpha).toBeLessThan(255);
    expect(red).toBeGreaterThan(green);
    expect(green).toBe(blue);
    expect(red).toBeLessThan(192);
    expect(green).toBeLessThan(188);
    const beforeSaturation = (192 - 188) / 192;
    expect((red - green) / red).toBeGreaterThanOrEqual(beforeSaturation);
  });

  it('关闭印章去底时完整保留 RGB 和已有 alpha', async () => {
    const original = [200, 198, 195, 255, 250, 220, 220, 128, 0, 0, 0, 64, 195, 195, 195, 0];
    state.stampPixels = original;
    await prepareStampPng(new File([png], '印章.png', { type: 'image/png' }), false);
    const record = state.canvases[0]!;
    expect(Array.from(record.pixels)).toEqual(original);
    expect(record.wrotePixels).toBe(false);
    expect(record.fills).toHaveLength(0);
    expect(record.canvas.width).toBe(0);
    expect(record.canvas.height).toBe(0);
  });

  it.each([-1, 101, NaN, Infinity])('拒绝无效的印章抠除强度 %s', async (strength) => {
    await expect(
      prepareStampPng(new File([png], '印章.png', { type: 'image/png' }), true, strength),
    ).rejects.toThrow();
    expect(state.canvases).toHaveLength(0);
  });

  it('去白底保持彩色与原有透明度，未勾选时保持 PNG 透明背景', async () => {
    const file = new File([png], '印章.png', { type: 'image/png' });
    await prepareStampPng(file, true);
    const cleaned = state.canvases[0]!;
    expect(cleaned.fills).toHaveLength(0);
    expect(cleaned.wrotePixels).toBe(true);
    expect(cleaned.pixels[3]).toBe(0);
    expect(cleaned.pixels[11]).toBe(128);
    expect(cleaned.pixels[15]).toBe(255);
    expect(cleaned.canvas.width).toBe(0);
    expect(cleaned.canvas.height).toBe(0);
    await prepareStampPng(file, false);
    const original = state.canvases[1]!;
    expect(original.fills).toHaveLength(0);
    expect(original.wrotePixels).toBe(false);
    expect(original.pixels[3]).toBe(255);
    expect(original.pixels[11]).toBe(128);
  });
  it('本地画布绘制中文页码和水印，跳过首页，保留原文矢量', async () => {
    const { output } = await editPdf(await source(), {
      pageNumber: {
        format: 'page-of-total',
        position: 'bottom-right',
        skipFirstPage: true,
        fontSizePt: 10,
      },
      watermark: {
        text: '内部资料 请勿外传',
        opacity: 0.2,
        fontSizePt: 28,
        angle: -35,
        tiled: true,
      },
    });
    const words = state.canvases.flatMap((record) => record.words).join('|');
    expect(words).toContain('内部资料 请勿外传');
    expect(words).toMatch(/2/u);
    expect(words).not.toMatch(/第 1 页/u);
    const pdf = await PDFDocument.load(await output.blob.arrayBuffer());
    expect(alphaValues(pdf)).toContain(0.2);
    const pages = await inspect(output.blob);
    expect(pages[0]?.items.map((item) => item.text).join('')).toContain('SECRET');
    expect(pages[1]?.items.map((item) => item.text).join('')).toContain('KEEP-VECTOR-TEXT');
    expect(
      state.canvases.every((record) => record.canvas.width === 0 && record.canvas.height === 0),
    ).toBe(true);
  });
  it('印章使用毫米尺寸、顶部中心坐标和指定透明度', async () => {
    const { output } = await editPdf(await source(), { stamp: stamp() });
    const pdf = await PDFDocument.load(await output.blob.arrayBuffer());
    const widthPt = (30 * 72) / 25.4;
    expect(alphaValues(pdf)).toContain(0.4);
    const matrices = streams(pdf)
      .split(String.fromCharCode(10))
      .filter((line) => line.endsWith(' cm'))
      .map((line) => line.split(' ').slice(0, 6).map(Number));
    expect(
      matrices.some((m) => Math.abs(m[0]! - widthPt) < 0.001 && Math.abs(m[3]! - widthPt) < 0.001),
    ).toBe(true);
    expect(
      matrices.some(
        (m) =>
          Math.abs(m[4]! - (200 - widthPt / 2)) < 0.001 &&
          Math.abs(m[5]! - (150 - widthPt / 2)) < 0.001,
      ),
    ).toBe(true);
    expect(state.renders).toHaveLength(0);
  });

  it.each([false, true])(
    '骑缝章切分贴齐边缘并保留清晰图层、透明度和释放画布，压缩=%s',
    async (compress) => {
      const widePng = png.slice();
      new DataView(widePng.buffer).setUint32(16, 4);
      new DataView(widePng.buffer).setUint32(20, 4);
      vi.stubGlobal('createImageBitmap', async () => ({
        width: 4,
        height: 4,
        close: vi.fn(),
      }));
      await expect(
        editPdf(await source(5), {
          stamp: {
            ...stamp(),
            pngBytes: widePng,
            pagesSpec: '1-5',
            mode: 'crossPage',
            edge: 'right',
          },
        }),
      ).rejects.toThrow('宽度像素不足');

      const { output, compression } = await editPdf(
        compress ? await scanSource(3) : await source(3),
        {
          stamp: {
            ...stamp(),
            pngBytes: widePng,
            pagesSpec: '1-3',
            mode: 'crossPage',
            edge: 'right',
            opacity: 0.65,
            widthMm: 30,
          },
          ...(compress ? { compress: { dpi: 150 as const, jpegQuality: 0.8 } } : {}),
        },
      );
      const pdf = await PDFDocument.load(await output.blob.arrayBuffer());
      if (compress) {
        expect(compression?.applied).toBe(true);
        for (const page of pdf.getPages()) {
          const images = page.node.Resources()!.lookup(PDFName.of('XObject'), PDFDict).entries();
          expect(images).toHaveLength(2);
          const base = pdf.context.lookup(images[0]![1]);
          const slice = pdf.context.lookup(images[1]![1]);
          expect(base).toBeInstanceOf(PDFRawStream);
          expect(slice).toBeInstanceOf(PDFRawStream);
          expect((base as PDFRawStream).dict.get(PDFName.of('Filter'))).toBe(
            PDFName.of('DCTDecode'),
          );
          expect((slice as PDFRawStream).dict.get(PDFName.of('Filter'))).toBe(
            PDFName.of('FlateDecode'),
          );
        }
      }
      expect(alphaValues(pdf)).toContain(0.65);
      const fullWidth = (30 * 72) / 25.4;
      const sliceWidth = fullWidth * (1 / 4);
      const matrices = streams(pdf)
        .split(String.fromCharCode(10))
        .filter((line) => line.endsWith(' cm'))
        .map((line) => line.split(' ').slice(0, 6).map(Number));
      expect(matrices.some((m) => Math.abs(m[4]! - (400 - sliceWidth)) < 0.05)).toBe(true);
      expect(
        state.canvases.every((record) => record.canvas.width === 0 && record.canvas.height === 0),
      ).toBe(true);
    },
  );
});

describe('PDF 编辑的视觉坐标与矢量保留', () => {
  it('UserUnit=2 与旋转、裁剪展平后保留实际尺寸和文字位置', async () => {
    const file = await source(1, (pdf) => {
      const page = pdf.getPage(0);
      page.setCropBox(40, 30, 300, 220);
      page.setRotation(degrees(90));
      page.node.set(PDFName.of('UserUnit'), PDFNumber.of(2));
    });
    const before = (await inspect(file))[0]!;
    const bytes = await preparePdfPreview(file);
    const after = (await inspect(bytes))[0]!;
    const pdf = await PDFDocument.load(bytes);
    expect(after.width).toBeCloseTo(440, 4);
    expect(after.height).toBeCloseTo(600, 4);
    expect(after.width).toBeCloseTo(before.width, 4);
    expect(after.height).toBeCloseTo(before.height, 4);
    expect(after.items[0]?.point[0]).toBeCloseTo(before.items[0]!.point[0]!, 3);
    expect(after.items[0]?.point[1]).toBeCloseTo(before.items[0]!.point[1]!, 3);
    expect(pdf.getPage(0).node.get(PDFName.of('UserUnit'))).toBeUndefined();
    expect(state.renders).toHaveLength(0);
  });
  it('偏移媒体框和超出媒体框的 CropBox 使用实际可见交集', async () => {
    const file = await source(1, (pdf) => {
      pdf.getPage(0).setMediaBox(20, 10, 380, 280);
      pdf.getPage(0).setCropBox(0, 0, 450, 350);
    });
    const before = (await inspect(file))[0]!;
    const after = (await inspect(await preparePdfPreview(file)))[0]!;
    expect(after.width).toBeCloseTo(before.width, 4);
    expect(after.height).toBeCloseTo(before.height, 4);
    expect(after.items[0]?.point[0]).toBeCloseTo(before.items[0]!.point[0]!, 3);
    expect(after.items[0]?.point[1]).toBeCloseTo(before.items[0]!.point[1]!, 3);
  });
  it('没有内容流的空白页也可以统一尺寸', async () => {
    const blank = await PDFDocument.create();
    blank.addPage([200, 300]);
    const file = new File([new Uint8Array(await blank.save())], '空白.pdf');
    const { output } = await editPdf(file, { normalizeToA4: true });
    const result = await PDFDocument.load(await output.blob.arrayBuffer());
    expect(result.getPageCount()).toBe(1);
    expect(result.getPage(0).getWidth()).toBeCloseTo(595.28, 1);
  });
  it.each([0, 90, 180, 270])('原始 %s° 旋转和偏移裁剪框展平后保持文字视觉位置', async (angle) => {
    const file = await source(1, (pdf) => {
      const page = pdf.getPage(0);
      page.setCropBox(40, 30, 300, 220);
      page.setRotation(degrees(angle));
    });
    const before = (await inspect(file))[0]!;
    const bytes = await preparePdfPreview(file);
    const result = await PDFDocument.load(bytes);
    const after = (await inspect(bytes))[0]!;
    expect(result.getPage(0).getRotation().angle).toBe(0);
    expect(after.width).toBeCloseTo(before.width, 4);
    expect(after.height).toBeCloseTo(before.height, 4);
    expect(after.items[0]?.text).toBe(before.items[0]?.text);
    expect(after.items[0]?.point[0]).toBeCloseTo(before.items[0]!.point[0]!, 3);
    expect(after.items[0]?.point[1]).toBeCloseTo(before.items[0]!.point[1]!, 3);
    expect(state.renders).toHaveLength(0);
  });

  it('额外旋转与 A4 统一保持矢量文字并输出正立坐标', async () => {
    const file = await source();
    const { output, count, originalSize } = await editPdf(file, {
      rotations: [{ page: 1, angle: 90 }],
      normalizeToA4: true,
    });
    const pdf = await PDFDocument.load(await output.blob.arrayBuffer());
    expect(count).toBe(2);
    expect(originalSize).toBe(file.size);
    expect(output.name).toBe('材料_已处理.pdf');
    for (const page of pdf.getPages()) {
      expect(page.getWidth()).toBeCloseTo(595.28, 1);
      expect(page.getHeight()).toBeCloseTo(841.89, 1);
      expect(page.getRotation().angle).toBe(0);
    }
    const pages = await inspect(output.blob);
    expect(pages[0]?.items.map((item) => item.text).join('')).toContain('SECRET-13800000000');
    expect(pages[1]?.items.map((item) => item.text).join('')).toContain('KEEP-VECTOR-TEXT');
    expect(state.renders).toHaveLength(0);
  });
});
