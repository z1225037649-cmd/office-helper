import { PDFDict, PDFDocument, PDFName, PDFNumber, PDFPage, type PDFImage } from 'pdf-lib';
import { pageNumbers, safeName } from './layout';
import { canvasBlob, releaseCanvas, renderPdfPage } from './pdf-render';
import { openPdfDocument, type Progress } from './reader';
import { redactionSharedPages, safeVectorResources } from './pdf-safe-resources';
import type { OutputFile } from './outputs';

export interface PdfEditOptions {
  rotations?: readonly { page: number; angle: 90 | 180 | 270 }[];
  normalizeToA4?: boolean;
  pageNumber?: {
    format: 'page-of-total' | 'page-only';
    position: 'bottom-center' | 'bottom-right';
    skipFirstPage: boolean;
    fontSizePt: number;
  };
  watermark?: {
    text: string;
    opacity: number;
    fontSizePt: number;
    angle: number;
    tiled: boolean;
  };
  stamp?: {
    pngBytes: Uint8Array;
    pagesSpec: string;
    widthMm: number;
    opacity: number;
    /** Center in the final page's visible, top-left coordinate system. */
    xRatio: number;
    yRatio: number;
    mode?: 'single' | 'crossPage';
    edge?: 'right' | 'left';
  };
  redactions?: readonly {
    page: number;
    xRatio: number;
    yRatio: number;
    wRatio: number;
    hRatio: number;
  }[];
  compress?: { dpi: 96 | 150 | 200; jpegQuality: number };
}

export interface PdfEditResult {
  output: OutputFile;
  count: number;
  originalSize: number;
  compression?: {
    applied: boolean;
    uncompressedSize: number;
    /** Omitted when the candidate exceeded the output limit before it finished. */
    candidateSize?: number;
  };
}

const A4 = { width: 595.28, height: 841.89 };
const PT_PER_MM = 72 / 25.4;
const MAX_OUTPUT = 150 * 1024 * 1024;
type GeometryOptions = Pick<PdfEditOptions, 'rotations' | 'normalizeToA4'>;

function range(value: number, min: number, max: number, label: string) {
  if (!Number.isFinite(value) || value < min || value > max)
    throw new Error(label + '须在 ' + min + ' 至 ' + max + ' 之间。');
}

function validPage(page: number, total: number) {
  if (!Number.isInteger(page) || page < 1 || page > total)
    throw new Error('页码超出范围，这份文件共 ' + total + ' 页。');
}

function validateGeometry(options: GeometryOptions, total: number) {
  if (options.normalizeToA4 !== undefined && typeof options.normalizeToA4 !== 'boolean')
    throw new Error('请选择是否统一为 A4。');
  const rotated = new Set<number>();
  for (const item of options.rotations ?? []) {
    validPage(item.page, total);
    if (![90, 180, 270].includes(item.angle)) throw new Error('旋转角度仅支持 90、180、270 度。');
    if (rotated.has(item.page)) throw new Error('同一页只能设置一次旋转，请合并旋转角度。');
    rotated.add(item.page);
  }
}

function validateOptions(options: PdfEditOptions, total: number) {
  validateGeometry(options, total);
  const numbering = options.pageNumber;
  if (numbering) {
    if (
      !['page-of-total', 'page-only'].includes(numbering.format) ||
      !['bottom-center', 'bottom-right'].includes(numbering.position) ||
      typeof numbering.skipFirstPage !== 'boolean'
    )
      throw new Error('页码样式或位置无效。');
    range(numbering.fontSizePt, 6, 36, '页码字号');
  }
  const watermark = options.watermark;
  if (watermark) {
    if (
      typeof watermark.text !== 'string' ||
      !watermark.text.trim() ||
      Array.from(watermark.text).length > 150 ||
      /[\p{Cc}]/u.test(watermark.text)
    )
      throw new Error('水印请填写 1 至 150 个可见字符。');
    range(watermark.opacity, 0.05, 0.8, '水印不透明度');
    range(watermark.fontSizePt, 8, 120, '水印字号');
    range(watermark.angle, -180, 180, '水印角度');
    if (typeof watermark.tiled !== 'boolean') throw new Error('请选择水印平铺方式。');
  }
  const stamp = options.stamp;
  let stampPages: number[] = [];
  if (stamp) {
    range(stamp.widthMm, 10, 120, '印章宽度（mm）');
    range(stamp.opacity, 0.1, 1, '印章不透明度');
    range(stamp.xRatio, 0, 1, '印章横向位置');
    range(stamp.yRatio, 0, 1, '印章纵向位置');
    if (stamp.mode !== undefined && !['single', 'crossPage'].includes(stamp.mode))
      throw new Error('印章模式无效。');
    if (stamp.edge !== undefined && !['right', 'left'].includes(stamp.edge))
      throw new Error('骑缝章边缘位置无效。');
    if (
      !(stamp.pngBytes instanceof Uint8Array) ||
      !stamp.pngBytes.length ||
      stamp.pngBytes.length > 20 * 1024 * 1024
    )
      throw new Error('请选用不超过 20 MB 的有效 PNG 印章。');
    if (typeof stamp.pagesSpec !== 'string') throw new Error('请填写盖章页码。');
    stampPages = pageNumbers(stamp.pagesSpec.trim() === '全部' ? '' : stamp.pagesSpec, total);
    if (stamp.mode === 'crossPage') {
      if (stampPages.length < 2) throw new Error('骑缝章至少需要选择 2 页。');
      if (new Set(stampPages).size !== stampPages.length) throw new Error('骑缝章页码不能重复。');
      if (stampPages.length > 200) throw new Error('骑缝章一次最多跨越 200 页，请分批处理。');
    }
  }
  const redactions = options.redactions ?? [];
  if (redactions.length > 5000) throw new Error('涂黑框最多 5000 个，请分批处理。');
  for (const rect of redactions) {
    validPage(rect.page, total);
    range(rect.xRatio, 0, 1, '涂黑框横向位置');
    range(rect.yRatio, 0, 1, '涂黑框纵向位置');
    range(rect.wRatio, Number.EPSILON, 1, '涂黑框宽度');
    range(rect.hRatio, Number.EPSILON, 1, '涂黑框高度');
    if (rect.xRatio + rect.wRatio > 1 + 1e-9 || rect.yRatio + rect.hRatio > 1 + 1e-9)
      throw new Error('涂黑框不能超出页面范围。');
  }
  if (options.compress) {
    if (![96, 150, 200].includes(options.compress.dpi))
      throw new Error('压缩清晰度仅支持 96、150、200 DPI。');
    range(options.compress.jpegQuality, 0.5, 0.92, 'JPEG 质量');
  }
  return { stampPages: new Set(stampPages), stampOrder: stampPages };
}

async function loadEditablePdf(file: File) {
  if (!/\.pdf$/iu.test(file.name)) throw new Error('PDF 修改仅支持 PDF 文件。');
  if (file.size > 40 * 1024 * 1024) throw new Error('单个 PDF 最多 40 MB。');
  let pdf: PDFDocument;
  try {
    pdf = await PDFDocument.load(await file.arrayBuffer(), { updateMetadata: false });
  } catch (cause) {
    throw new Error('无法读取 PDF，请检查文件是否加密或损坏。', { cause });
  }
  if (pdf.isEncrypted) throw new Error('不支持加密 PDF，请先在原软件中导出静态 PDF。');
  const total = pdf.getPageCount();
  if (total < 1) throw new Error('PDF 里没有可用的页面。');
  if (total > 500) throw new Error('单个 PDF 最多 500 页，请先拆分文件。');
  try {
    if (pdf.catalog.has(PDFName.of('AcroForm'))) {
      const form = pdf.catalog.getAcroForm();
      if (form?.dict.has(PDFName.of('XFA')) || form?.getFields().length)
        throw new Error('PDF 包含交互表单或 XFA，请先在原软件中导出保留填写内容的静态 PDF。');
    }
    for (const page of pdf.getPages()) {
      const annots = page.node.Annots();
      for (let i = 0; i < (annots?.size() ?? 0); i++) {
        const annot = annots!.lookup(i, PDFDict);
        if (annot.lookupMaybe(PDFName.of('Subtype'), PDFName)?.asString() !== '/Link')
          throw new Error('PDF 包含尚未拍平的注释或印章，请先在原软件中导出静态 PDF。');
      }
    }
  } catch (cause) {
    if (cause instanceof Error && /静态 PDF/u.test(cause.message)) throw cause;
    throw new Error('PDF 表单或注释结构损坏，请先在原软件中导出静态 PDF。', { cause });
  }
  return pdf;
}

function pageGeometry(page: PDFPage, addedRotation: number, normalize: boolean) {
  const media = page.getMediaBox();
  const crop = page.getCropBox();
  const left = Math.max(media.x, crop.x);
  const bottom = Math.max(media.y, crop.y);
  const right = Math.min(media.x + media.width, crop.x + crop.width);
  const top = Math.min(media.y + media.height, crop.y + crop.height);
  const rawWidth = right - left;
  const rawHeight = top - bottom;
  const userUnit = page.node.lookupMaybe(PDFName.of('UserUnit'), PDFNumber)?.asNumber() ?? 1;
  const rotation = (((page.getRotation().angle + addedRotation) % 360) + 360) % 360;
  if (
    ![0, 90, 180, 270].includes(rotation) ||
    !(rawWidth > 0 && rawHeight > 0 && userUnit > 0) ||
    ![left, bottom, right, top, userUnit].every(Number.isFinite)
  )
    throw new Error('PDF 的页面尺寸、裁剪框或旋转角度无效，请重新导出 PDF。');
  const turned = rotation === 90 || rotation === 270;
  const visibleWidth = (turned ? rawHeight : rawWidth) * userUnit;
  const visibleHeight = (turned ? rawWidth : rawHeight) * userUnit;
  if (
    !Number.isFinite(visibleWidth + visibleHeight) ||
    Math.max(visibleWidth, visibleHeight) > 14400
  )
    throw new Error('PDF 页面尺寸过大，请先缩小页面后再处理。');
  const width = normalize ? A4.width : visibleWidth;
  const height = normalize ? A4.height : visibleHeight;
  const scale = normalize ? Math.min(width / visibleWidth, height / visibleHeight) : 1;
  const offsetX = (width - visibleWidth * scale) / 2;
  const offsetY = (height - visibleHeight * scale) / 2;
  // PDF /Rotate is clockwise. Bake crop origin, UserUnit and rotation into one matrix.
  const matrices: Record<number, [number, number, number, number, number, number]> = {
    0: [1, 0, 0, 1, -left, -bottom],
    90: [0, -1, 1, 0, -bottom, right],
    180: [-1, 0, 0, -1, right, top],
    270: [0, 1, -1, 0, top, -left],
  };
  const matrix = matrices[rotation]!.map((value) => value * userUnit * scale) as [
    number,
    number,
    number,
    number,
    number,
    number,
  ];
  matrix[4]! += offsetX;
  matrix[5]! += offsetY;
  return { width, height, matrix, box: { left, bottom, right, top } };
}

/** Import content/resources only: links and structure trees may reference other pages. */
async function addVectorPage(
  target: PDFDocument,
  source: PDFPage,
  geometry: ReturnType<typeof pageGeometry>,
  resources = source.node.Resources(),
  contents = source.node.Contents(),
) {
  const result = target.addPage([geometry.width, geometry.height]);
  if (!source.node.Contents()) return result;
  const leaf = source.node.clone();
  for (const key of leaf.keys()) {
    if (!['/Type', '/Contents'].includes(key.asString())) leaf.delete(key);
  }
  leaf.set(PDFName.of('MediaBox'), source.node.MediaBox());
  if (contents) leaf.set(PDFName.of('Contents'), contents);
  if (resources) leaf.set(PDFName.of('Resources'), resources);
  const contentOnly = PDFPage.of(leaf, source.ref, source.doc);
  const embedded = await target.embedPage(contentOnly, geometry.box, geometry.matrix);
  result.drawPage(embedded, { x: 0, y: 0, xScale: 1, yScale: 1 });
  return result;
}

async function geometryDocument(
  source: PDFDocument,
  options: GeometryOptions,
  progress?: Progress,
) {
  validateGeometry(options, source.getPageCount());
  const target = await PDFDocument.create();
  for (const [index, page] of source.getPages().entries()) {
    progress?.('正在调整第 ' + (index + 1) + ' / ' + source.getPageCount() + ' 页…');
    const angle = options.rotations?.find((rotation) => rotation.page === index + 1)?.angle ?? 0;
    await addVectorPage(target, page, pageGeometry(page, angle, options.normalizeToA4 ?? false));
  }
  return target;
}

export async function preparePdfPreview(file: File, options: GeometryOptions = {}) {
  const source = await loadEditablePdf(file);
  return (await geometryDocument(source, options)).save();
}

/** Decode on a transparent canvas; the OCR reader intentionally uses a white canvas. */
export async function prepareStampPng(file: File, removeWhiteBg: boolean, strength = 50) {
  if (!/\.(?:png|jpe?g|bmp|webp)$/iu.test(file.name))
    throw new Error('印章请使用 PNG、JPEG、BMP 或 WebP 图片。');
  if (file.size > 20 * 1024 * 1024) throw new Error('印章图片最多 20 MB。');
  range(strength, 0, 100, '抠除强度');
  let image: ImageBitmap;
  try {
    image = await createImageBitmap(file);
  } catch (cause) {
    throw new Error('印章图片无法读取，请检查文件是否损坏。', { cause });
  }
  const canvas = document.createElement('canvas');
  try {
    const scale = Math.min(
      1,
      3000 / Math.max(image.width, image.height),
      Math.sqrt(6_000_000 / (image.width * image.height)),
    );
    canvas.width = Math.max(1, Math.round(image.width * scale));
    canvas.height = Math.max(1, Math.round(image.height * scale));
    const ctx = canvas.getContext('2d');
    if (!ctx) throw new Error('当前窗口无法处理印章图片。');
    ctx.drawImage(image, 0, 0, canvas.width, canvas.height);
    if (removeWhiteBg) {
      const pixels = ctx.getImageData(0, 0, canvas.width, canvas.height);
      const data = pixels.data;
      const cutoff = 245 - strength;
      const smoothstep = (start: number, end: number, value: number) => {
        const t = Math.min(1, Math.max(0, (value - start) / (end - start)));
        return t * t * (3 - 2 * t);
      };
      for (let i = 0; i < data.length; i += 4) {
        const r = data[i]!;
        const g = data[i + 1]!;
        const b = data[i + 2]!;
        const high = Math.max(r, g, b);
        const low = Math.min(r, g, b);
        const saturation = high ? (high - low) / high : 0;
        const luminance = 0.2126 * r + 0.7152 * g + 0.0722 * b;
        // Neutral, bright paper may be gray or slightly warm. Protect even pale
        // colored ink when one channel leads, independently of the brightness.
        const middle = r + g + b - high - low;
        const neutral =
          (1 - smoothstep(0.035, 0.07, saturation)) * (1 - smoothstep(2, 5, high - middle));
        const keep = 1 - smoothstep(cutoff - 24, cutoff, luminance) * neutral;
        data[i + 3] = Math.round(data[i + 3]! * keep);
        if (keep < 1) {
          // Remove the white matte from feathered pixels, avoiding pale fringes
          // when the signature is placed over colored PDF content.
          for (let channel = 0; channel < 3; channel++)
            data[i + channel] =
              keep > 0
                ? Math.round(
                    Math.min(255, Math.max(0, (data[i + channel]! - 255 * (1 - keep)) / keep)),
                  )
                : 0;
        }
      }
      ctx.putImageData(pixels, 0, 0);
    }
    return new Uint8Array(await (await canvasBlob(canvas)).arrayBuffer());
  } finally {
    image.close();
    releaseCanvas(canvas);
  }
}

function textCanvas(widthPt: number, heightPt: number) {
  const canvas = document.createElement('canvas');
  const scale = Math.min(
    3,
    8192 / Math.max(widthPt, heightPt),
    Math.sqrt(16_000_000 / (widthPt * heightPt)),
  );
  canvas.width = Math.max(1, Math.ceil(widthPt * scale));
  canvas.height = Math.max(1, Math.ceil(heightPt * scale));
  const ctx = canvas.getContext('2d');
  if (!ctx) {
    releaseCanvas(canvas);
    throw new Error('当前窗口无法绘制中文页码或水印。');
  }
  ctx.scale(scale, scale);
  return { canvas, ctx };
}

interface OverlayImageBytes {
  bytes: Uint8Array;
  width: number;
  height: number;
}

async function pageNumberPng(text: string, size: number): Promise<OverlayImageBytes> {
  const measured = textCanvas(1, 1);
  let width: number;
  try {
    measured.ctx.font = size + 'px "Microsoft YaHei", sans-serif';
    width = Math.ceil(measured.ctx.measureText(text).width + 4);
  } finally {
    releaseCanvas(measured.canvas);
  }
  const height = size * 1.6;
  const { canvas, ctx } = textCanvas(width, height);
  try {
    ctx.font = size + 'px "Microsoft YaHei", sans-serif';
    ctx.fillStyle = '#333333';
    ctx.textBaseline = 'middle';
    ctx.textAlign = 'center';
    ctx.fillText(text, width / 2, height / 2);
    return {
      bytes: new Uint8Array(await (await canvasBlob(canvas)).arrayBuffer()),
      width,
      height,
    };
  } finally {
    releaseCanvas(canvas);
  }
}

async function watermarkPng(
  width: number,
  height: number,
  options: NonNullable<PdfEditOptions['watermark']>,
) {
  const { canvas, ctx } = textCanvas(width, height);
  try {
    ctx.font = options.fontSizePt + 'px "Microsoft YaHei", sans-serif';
    ctx.fillStyle = '#6b7280';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.translate(width / 2, height / 2);
    ctx.rotate((-options.angle * Math.PI) / 180);
    if (options.tiled) {
      const extent = Math.hypot(width, height) / 2;
      const stepX = Math.max(180, ctx.measureText(options.text).width + 70);
      const stepY = Math.max(110, options.fontSizePt * 4);
      for (let row = -Math.ceil(extent / stepY); row <= Math.ceil(extent / stepY); row++)
        for (let col = -Math.ceil(extent / stepX); col <= Math.ceil(extent / stepX); col++)
          ctx.fillText(options.text, col * stepX, row * stepY);
    } else ctx.fillText(options.text, 0, 0);
    return new Uint8Array(await (await canvasBlob(canvas)).arrayBuffer());
  } finally {
    releaseCanvas(canvas);
  }
}

function validatePngBytes(bytes: Uint8Array) {
  const signature = [137, 80, 78, 71, 13, 10, 26, 10];
  if (bytes.length < 24 || signature.some((value, index) => bytes[index] !== value))
    throw new Error('印章必须是有效的 PNG 图片，请重新选择印章图片。');
  const header = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const width = header.getUint32(16);
  const height = header.getUint32(20);
  if (!width || !height || Math.max(width, height) > 8192 || width * height > 16_000_000)
    throw new Error('印章图片尺寸过大，请缩小图片后重试。');
  return { width, height };
}

async function stampImage(pdf: PDFDocument, bytes: Uint8Array) {
  validatePngBytes(bytes);
  try {
    return await pdf.embedPng(bytes);
  } catch (cause) {
    throw new Error('PNG 印章已损坏，请重新选择印章图片。', { cause });
  }
}

interface CrossPageSlice {
  bytes: Uint8Array;
  widthRatio: number;
  aspectRatio: number;
}

async function crossPageStampSlices(
  bytes: Uint8Array,
  pages: readonly number[],
): Promise<Map<number, CrossPageSlice>> {
  const { width, height } = validatePngBytes(bytes);
  if (width < pages.length)
    throw new Error('印章图片宽度像素不足以切分给 ' + pages.length + ' 页骑缝章。');
  let bitmap: ImageBitmap;
  try {
    bitmap = await createImageBitmap(
      new Blob([new Uint8Array(bytes).buffer], { type: 'image/png' }),
    );
  } catch (cause) {
    throw new Error('无法切分骑缝章图片，请更换 PNG 印章后重试。', { cause });
  }
  const result = new Map<number, CrossPageSlice>();
  try {
    const srcW = bitmap.width || width;
    const srcH = bitmap.height || height;
    if (srcW < pages.length)
      throw new Error('印章图片宽度像素不足以切分给 ' + pages.length + ' 页骑缝章。');
    for (const [index, pageNumber] of pages.entries()) {
      const startX = Math.round((index * srcW) / pages.length);
      const endX = Math.round(((index + 1) * srcW) / pages.length);
      const sliceW = Math.max(1, endX - startX);
      const canvas = document.createElement('canvas');
      canvas.width = sliceW;
      canvas.height = srcH;
      try {
        const ctx = canvas.getContext('2d');
        if (!ctx) throw new Error('当前窗口无法切分骑缝章图片。');
        ctx.drawImage(bitmap, startX, 0, sliceW, srcH, 0, 0, sliceW, srcH);
        const sliceBytes = new Uint8Array(await (await canvasBlob(canvas)).arrayBuffer());
        result.set(pageNumber, {
          bytes: sliceBytes,
          widthRatio: sliceW / srcW,
          aspectRatio: srcH / srcW,
        });
      } finally {
        releaseCanvas(canvas);
      }
    }
    return result;
  } finally {
    bitmap.close();
  }
}

interface PreparedOverlays {
  stampBytes?: Uint8Array;
  crossSlices?: Map<number, CrossPageSlice>;
  watermarks: Map<number, Uint8Array>;
  pageNumbers: Map<number, OverlayImageBytes>;
}

async function prepareOverlays(
  pdf: PDFDocument,
  options: PdfEditOptions,
  stampOrder: readonly number[],
): Promise<PreparedOverlays> {
  const watermarks = new Map<number, Uint8Array>();
  const watermarkBytesBySize = new Map<string, Uint8Array>();
  const pageNumbers = new Map<number, OverlayImageBytes>();
  const pageNumberBytesByText = new Map<string, OverlayImageBytes>();
  if (options.watermark || options.pageNumber) {
    for (const [index, page] of pdf.getPages().entries()) {
      const number = index + 1;
      const { width, height } = page.getSize();
      if (options.watermark) {
        const key = width + ':' + height;
        let bytes = watermarkBytesBySize.get(key);
        if (!bytes) {
          bytes = await watermarkPng(width, height, options.watermark);
          watermarkBytesBySize.set(key, bytes);
        }
        watermarks.set(number, bytes);
      }
      if (options.pageNumber && !(number === 1 && options.pageNumber.skipFirstPage)) {
        const text =
          options.pageNumber.format === 'page-only'
            ? '第 ' + number + ' 页'
            : '第 ' + number + ' 页 / 共 ' + pdf.getPageCount() + ' 页';
        const key = text + ':' + options.pageNumber.fontSizePt;
        let rendered = pageNumberBytesByText.get(key);
        if (!rendered) {
          rendered = await pageNumberPng(text, options.pageNumber.fontSizePt);
          pageNumberBytesByText.set(key, rendered);
        }
        pageNumbers.set(number, rendered);
      }
    }
  }
  const isCrossPage = options.stamp?.mode === 'crossPage';
  return {
    stampBytes: options.stamp && !isCrossPage ? options.stamp.pngBytes : undefined,
    crossSlices:
      options.stamp && isCrossPage
        ? await crossPageStampSlices(options.stamp.pngBytes, stampOrder)
        : undefined,
    watermarks,
    pageNumbers,
  };
}

export async function editPdf(
  file: File,
  options: PdfEditOptions,
  progress: Progress = () => {},
): Promise<PdfEditResult> {
  const source = await loadEditablePdf(file);
  const total = source.getPageCount();
  const { stampPages, stampOrder } = validateOptions(options, total);
  // Geometry is identical to the interactive preview. Raster pages never enter the output
  // as PDF objects: removing a page from a loaded PDF would leave its streams recoverable.
  const redactedPages = new Set(options.redactions?.map((rect) => rect.page));
  const needsRaster = redactedPages.size > 0;
  // A differently cropped page can expose the same original scan or Form. Flatten
  // those related pages too so they cannot retain pixels/text erased elsewhere.
  const relatedPages = needsRaster
    ? redactionSharedPages(source.getPages(), redactedPages)
    : new Set<number>();
  const normalized = needsRaster ? await geometryDocument(source, options, progress) : undefined;
  let target: PDFDocument | undefined = await PDFDocument.create();
  const renderedPdf = normalized ? await openPdfDocument(await normalized.save()) : undefined;
  let rasterBytes = 0;
  try {
    for (let index = 0; index < total; index++) {
      const n = index + 1;
      progress('正在处理第 ' + n + ' / ' + total + ' 页…');
      const original = source.getPage(index);
      const angle = options.rotations?.find((rotation) => rotation.page === n)?.angle ?? 0;
      const geometry = pageGeometry(original, angle, options.normalizeToA4 ?? false);
      const { width, height } = geometry;
      const redactions = options.redactions?.filter((rect) => rect.page === n) ?? [];
      if (redactions.length || relatedPages.has(n)) {
        const rendered = await renderPdfPage(renderedPdf!, n, { dpi: 200 });
        try {
          const ctx = rendered.canvas.getContext('2d');
          if (!ctx) throw new Error('当前窗口无法绘制涂黑区域。');
          ctx.fillStyle = '#000000';
          for (const rect of redactions) {
            // Round outward so even subpixel boundaries are fully erased.
            const x = Math.floor(rect.xRatio * rendered.canvas.width);
            const y = Math.floor(rect.yRatio * rendered.canvas.height);
            const right = Math.ceil((rect.xRatio + rect.wRatio) * rendered.canvas.width);
            const bottom = Math.ceil((rect.yRatio + rect.hRatio) * rendered.canvas.height);
            ctx.fillRect(x, y, right - x, bottom - y);
          }
          const bytes = await (await canvasBlob(rendered.canvas)).arrayBuffer();
          rasterBytes += bytes.byteLength;
          if (rasterBytes > MAX_OUTPUT) throw new Error('页面图像超过 150 MB，请分批处理。');
          const image = await target!.embedPng(bytes);
          const page = target!.addPage([width, height]);
          page.drawImage(image, { x: 0, y: 0, width, height });
        } finally {
          rendered.dispose();
        }
      } else {
        // Shared resource dictionaries can retain unused forms from a redacted page.
        // Import only this page's drawing resources into mixed vector/raster output.
        const safe = needsRaster ? safeVectorResources(original) : undefined;
        await addVectorPage(target!, original, geometry, safe?.resources, safe?.contents);
      }
    }
    // Rasterize the safe edited base, then add the same clean PNG overlays to both
    // candidates. JPEG recompression must never blur stamp slices or their alpha.
    let safeBase = options.compress ? await target!.save() : undefined;
    if (options.compress) target = undefined;
    const compressed = options.compress
      ? await compressPdf(safeBase!, options.compress, progress)
      : undefined;
    // pdf-lib caches serialized content streams. Reload the immutable safe base
    // before adding operators, otherwise a fallback can save the cached streams
    // without painting its newly added stamps, page numbers or watermarks.
    const uncompressedPdf = safeBase
      ? await PDFDocument.load(safeBase, { updateMetadata: false })
      : target!;
    safeBase = undefined;
    const overlays = await prepareOverlays(uncompressedPdf, options, stampOrder);
    // Both candidates now have their own page graphs. Drop the temporary base
    // byte array before producing either final serialized output.
    await addDocumentOverlays(uncompressedPdf, options, stampPages, overlays);
    const uncompressed = await editedOutput(uncompressedPdf, file);
    if (!options.compress) return checkedOutput(uncompressed);
    if (!compressed)
      return checkedOutput({
        ...uncompressed,
        compression: { applied: false, uncompressedSize: uncompressed.output.blob.size },
      });
    await addDocumentOverlays(compressed, options, stampPages, overlays);
    const candidate = await editedOutput(compressed, file);
    const applied = candidate.output.blob.size < uncompressed.output.blob.size;
    // Both choices contain every requested edit and permanent redaction. Never
    // fall back to the uploaded original, which can still contain erased data.
    return checkedOutput({
      ...(applied ? candidate : uncompressed),
      compression: {
        applied,
        uncompressedSize: uncompressed.output.blob.size,
        candidateSize: candidate.output.blob.size,
      },
    });
  } finally {
    await renderedPdf?.destroy();
  }
}

async function addDocumentOverlays(
  pdf: PDFDocument,
  options: PdfEditOptions,
  stampPages: ReadonlySet<number>,
  overlays: PreparedOverlays,
) {
  const isCrossPage = options.stamp?.mode === 'crossPage';
  const stamp =
    options.stamp && !isCrossPage && overlays.stampBytes
      ? await stampImage(pdf, overlays.stampBytes)
      : undefined;
  const crossSlices = new Map<number, CrossPageImage>();
  if (isCrossPage && overlays.crossSlices) {
    for (const [pageNumber, slice] of overlays.crossSlices) {
      crossSlices.set(pageNumber, { ...slice, image: await stampImage(pdf, slice.bytes) });
    }
  }
  const watermarkImages = new Map<Uint8Array, PDFImage>();
  const pageNumberImages = new Map<OverlayImageBytes, PDFImage>();
  for (const [index, page] of pdf.getPages().entries()) {
    const pageNumber = index + 1;
    const watermarkBytes = overlays.watermarks.get(pageNumber);
    let watermark: PDFImage | undefined;
    if (watermarkBytes) {
      watermark = watermarkImages.get(watermarkBytes);
      if (!watermark) {
        watermark = await pdf.embedPng(watermarkBytes);
        watermarkImages.set(watermarkBytes, watermark);
      }
    }
    const pageNumberBytes = overlays.pageNumbers.get(pageNumber);
    let rendered: (OverlayImageBytes & { image: PDFImage }) | undefined;
    if (pageNumberBytes) {
      let image = pageNumberImages.get(pageNumberBytes);
      if (!image) {
        image = await pdf.embedPng(pageNumberBytes.bytes);
        pageNumberImages.set(pageNumberBytes, image);
      }
      rendered = { ...pageNumberBytes, image };
    }
    await addOverlays(
      page,
      options,
      stampPages.has(index + 1) ? stamp : undefined,
      crossSlices?.get(index + 1),
      watermark,
      rendered,
    );
  }
}

interface CrossPageImage extends CrossPageSlice {
  image: PDFImage;
}

async function addOverlays(
  page: PDFPage,
  options: PdfEditOptions,
  stamp?: PDFImage,
  crossSlice?: CrossPageImage,
  watermark?: PDFImage,
  pageNumberImage?: OverlayImageBytes & { image: PDFImage },
) {
  const { width, height } = page.getSize();
  if (options.watermark && watermark) {
    page.drawImage(watermark, { x: 0, y: 0, width, height, opacity: options.watermark.opacity });
  }
  if (options.pageNumber && pageNumberImage) {
    page.drawImage(pageNumberImage.image, {
      x:
        options.pageNumber.position === 'bottom-center'
          ? (width - pageNumberImage.width) / 2
          : width - pageNumberImage.width - 20,
      y: 16,
      width: pageNumberImage.width,
      height: pageNumberImage.height,
    });
  }
  if (crossSlice && options.stamp) {
    const fullWidth = options.stamp.widthMm * PT_PER_MM;
    const drawWidth = fullWidth * crossSlice.widthRatio;
    const drawHeight = fullWidth * crossSlice.aspectRatio;
    const x = options.stamp.edge === 'left' ? 0 : width - drawWidth;
    const y = Math.max(
      0,
      Math.min(height - drawHeight, height * (1 - options.stamp.yRatio) - drawHeight / 2),
    );
    page.drawImage(crossSlice.image, {
      x,
      y,
      width: drawWidth,
      height: drawHeight,
      opacity: options.stamp.opacity,
    });
  } else if (stamp && options.stamp) {
    const drawWidth = options.stamp.widthMm * PT_PER_MM;
    const drawHeight = (drawWidth * stamp.height) / stamp.width;
    page.drawImage(stamp, {
      x: width * options.stamp.xRatio - drawWidth / 2,
      y: height * (1 - options.stamp.yRatio) - drawHeight / 2,
      width: drawWidth,
      height: drawHeight,
      opacity: options.stamp.opacity,
    });
  }
}

async function editedOutput(pdf: PDFDocument, file: File): Promise<PdfEditResult> {
  const bytes = new Uint8Array(await pdf.save());
  const output: OutputFile = {
    name: safeName(file.name.replace(/\.pdf$/iu, '') + '_已处理') + '.pdf',
    blob: new Blob([bytes.buffer], { type: 'application/pdf' }),
  };
  return { output, count: pdf.getPageCount(), originalSize: file.size };
}

function checkedOutput(result: PdfEditResult) {
  if (result.output.blob.size > MAX_OUTPUT) throw new Error('处理结果超过 150 MB，请分批处理。');
  return result;
}

async function compressPdf(
  safeBase: Uint8Array,
  options: NonNullable<PdfEditOptions['compress']>,
  progress: Progress,
) {
  // The input already has erased pixels and safe resources. Overlays are added
  // afterwards so stamps, page numbers and watermarks stay lossless.
  const doc = await openPdfDocument(safeBase);
  const target = await PDFDocument.create();
  let size = 0;
  try {
    for (let n = 1; n <= doc.numPages; n++) {
      progress('正在压缩第 ' + n + ' / ' + doc.numPages + ' 页…');
      const rendered = await renderPdfPage(doc, n, { dpi: options.dpi });
      try {
        const bytes = await (
          await canvasBlob(rendered.canvas, 'image/jpeg', options.jpegQuality)
        ).arrayBuffer();
        size += bytes.byteLength;
        // This candidate is already too large to export. Keep the safe edited
        // alternative available instead of turning an optional compression into
        // an operation failure. The finally blocks still release page/doc memory.
        if (size > MAX_OUTPUT) return undefined;
        const image = await target.embedJpg(bytes);
        const page = target.addPage([rendered.widthPt, rendered.heightPt]);
        page.drawImage(image, { x: 0, y: 0, width: rendered.widthPt, height: rendered.heightPt });
      } finally {
        rendered.dispose();
      }
    }
    return target;
  } finally {
    await doc.destroy();
  }
}
