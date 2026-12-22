import type { Worker as OcrWorker } from 'tesseract.js';
import { readBidEvidenceFile } from '../bid-checklist/materials';
import { readDelimitedRows } from '../sheet-batch/delimited';
import { encodeCell, layoutText, pageNumbers, type TextBox } from './layout';

export interface ReadPage {
  label: string;
  text: string;
  confidence?: number;
  table?: boolean;
}
export const imagePattern = /\.(?:png|jpe?g|bmp|webp)$/iu;
export const supportedFiles = /\.(?:pdf|docx|xlsx|txt|csv|tsv|png|jpe?g|bmp|webp)$/iu;
export type OcrMode = 'auto' | 'always' | 'off';
export type Progress = (message: string) => void;

function assetRoot() {
  return new URL('/assets/readers/', window.location.href).href;
}

/** One offline PDF.js configuration for reading, previews and PDF editing. */
export async function openPdfDocument(input: File | Uint8Array) {
  const { getDocument, GlobalWorkerOptions } = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const base = assetRoot();
  GlobalWorkerOptions.workerSrc = base + 'pdf-worker.js';
  const job = getDocument({
    // PDF.js transfers this buffer to its worker. Never detach the caller's copy.
    data: input instanceof Uint8Array ? new Uint8Array(input) : await input.arrayBuffer(),
    isEvalSupported: false,
    cMapUrl: base,
    cMapPacked: true,
    standardFontDataUrl: base,
    wasmUrl: base,
    maxImageSize: 32_000_000,
  });
  try {
    return await job.promise;
  } catch (cause) {
    await job.destroy();
    if (cause instanceof Error && /PasswordException|InvalidPDFException/u.test(cause.name))
      throw new Error('PDF 已加密或文件损坏，请使用可直接打开的 PDF。', { cause });
    throw cause;
  }
}

async function startOcr() {
  const { createWorker } = await import('tesseract.js');
  const base = assetRoot();
  // Tesseract reports some language and initialization failures only via errorHandler.
  return new Promise<OcrWorker>((resolve, reject) => {
    let finished = false;
    const timer = setTimeout(() => fail(new Error('加载识别组件超时。')), 60_000);
    function fail(reason: unknown) {
      if (finished) return;
      finished = true;
      clearTimeout(timer);
      reject(reason);
    }
    createWorker(['chi_sim', 'eng'], 1, {
      workerPath: base + 'ocr-worker.js',
      corePath: base + 'ocr-core.js',
      langPath: base,
      workerBlobURL: false,
      cacheMethod: 'none',
      errorHandler: fail,
    })
      .then((worker) => {
        if (finished) return worker.terminate();
        finished = true;
        clearTimeout(timer);
        resolve(worker);
      })
      .catch(fail);
  });
}

export async function imageCanvas(file: File) {
  const image = await createImageBitmap(file).catch((cause) => {
    throw new Error('图片无法读取，请检查文件是否损坏，或另存为 PNG、JPEG 后重试。', { cause });
  });
  try {
    const scale = Math.min(
      1,
      4000 / Math.max(image.width, image.height),
      Math.sqrt(10_000_000 / (image.width * image.height)),
    );
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.round(image.width * scale));
    canvas.height = Math.max(1, Math.round(image.height * scale));
    const context = canvas.getContext('2d');
    if (!context) throw new Error('当前窗口无法处理图片，请在新版浏览器中打开。');
    context.fillStyle = '#fff';
    context.fillRect(0, 0, canvas.width, canvas.height);
    context.drawImage(image, 0, 0, canvas.width, canvas.height);
    return canvas;
  } finally {
    image.close();
  }
}

async function readWorkbook(file: File): Promise<ReadPage[]> {
  const { read, utils, SSF } = await import('@e965/xlsx');
  let book;
  try {
    book = read(await file.arrayBuffer(), {
      type: 'array',
      cellHTML: false,
      cellStyles: true,
      cellNF: true,
    });
  } catch (cause) {
    throw new Error('工作簿无法读取，请检查文件是否损坏或加密，另存为 XLSX 后重试。', { cause });
  }
  if (book.bookType !== 'xlsx') throw new Error('请使用有效的 XLSX 文件。');
  let cells = 0;
  const pages: ReadPage[] = [];
  for (const [index, label] of book.SheetNames.entries()) {
    if (book.Workbook?.Sheets?.[index]?.Hidden) continue;
    const sheet = book.Sheets[label]!;
    if (!sheet['!ref']) continue;
    const range = utils.decode_range(sheet['!ref']);
    cells += (range.e.r - range.s.r + 1) * (range.e.c - range.s.c + 1);
    if (cells > 500_000) throw new Error('工作簿超过 50 万格，请选用较小的文件。');
    const rows: string[] = [];
    for (let r = range.s.r; r <= range.e.r; r++) {
      if (sheet['!rows']?.[r]?.hidden) continue;
      const columns: string[] = [];
      for (let c = range.s.c; c <= range.e.c; c++) {
        if (sheet['!cols']?.[c]?.hidden) continue;
        const cell = sheet[utils.encode_cell({ r, c })];
        let text = utils.format_cell(cell);
        if (cell?.f && cell.v == null && cell.z !== ';;;') text = `=${cell.f}`;
        else if (
          text &&
          cell?.t === 'n' &&
          !SSF.is_date(String(cell.z ?? 'General')) &&
          !/^0{2,}$/u.test(String(cell.z))
        )
          text = String(cell.v);
        columns.push(encodeCell(text));
      }
      rows.push(columns.join('\t'));
    }
    pages.push({ label, text: rows.join('\n'), table: true });
  }
  return pages;
}

/** Reuse one recognizer across the whole batch, releasing it even on a failed page. */
export class LocalReader {
  private worker?: OcrWorker;
  constructor(private readonly progress: Progress = () => {}) {}

  async close() {
    await this.worker?.terminate();
    this.worker = undefined;
  }

  private async recognize(canvas: HTMLCanvasElement, label: string): Promise<ReadPage> {
    try {
      if (!this.worker) {
        this.progress('正在加载本机中英文识别组件…');
        this.worker = await startOcr();
      }
      this.progress(`正在识别 ${label}…`);
      const { data } = await this.worker.recognize(canvas, {}, { text: true, blocks: true });
      const boxes: TextBox[] = [];
      for (const block of data.blocks ?? [])
        for (const paragraph of block.paragraphs) {
          for (const line of paragraph.lines)
            for (const { bbox, text } of line.words) {
              boxes.push({
                text,
                x: bbox.x0,
                y: (bbox.y0 + bbox.y1) / 2,
                width: bbox.x1 - bbox.x0,
                height: bbox.y1 - bbox.y0,
              });
            }
        }
      return {
        label,
        text: layoutText(boxes) || data.text.trim(),
        confidence: Math.round(data.confidence),
      };
    } catch (cause) {
      await this.close();
      throw new Error('本地文字识别失败，请运行环境自检，检查识别组件和语言包。', { cause });
    } finally {
      canvas.width = 0;
      canvas.height = 0;
    }
  }

  private async readPdf(file: File, spec: string, ocr: OcrMode) {
    const pdf = await openPdfDocument(file);
    const pages: ReadPage[] = [];
    try {
      let chars = 0;
      for (const number of pageNumbers(spec, pdf.numPages, 200)) {
        const label = `第 ${number} 页`;
        this.progress(`正在读取 ${file.name} · ${label}…`);
        const page = await pdf.getPage(number);
        try {
          const viewport = page.getViewport({ scale: 1 });
          const boxes: TextBox[] = [];
          if (ocr !== 'always') {
            for (const item of (await page.getTextContent()).items) {
              if (!('str' in item)) continue;
              const point = viewport.convertToViewportPoint(item.transform[4], item.transform[5]);
              boxes.push({
                x: point[0]!,
                y: point[1]!,
                width: item.width,
                height: item.height,
                text: item.str,
              });
            }
          }
          let read: ReadPage = { label, text: layoutText(boxes) };
          if (!read.text && ocr !== 'off') {
            const scale = Math.min(
              2.5,
              4000 / Math.max(viewport.width, viewport.height),
              Math.sqrt(9_000_000 / (viewport.width * viewport.height)),
            );
            const renderView = page.getViewport({ scale });
            const canvas = document.createElement('canvas');
            canvas.width = Math.ceil(renderView.width);
            canvas.height = Math.ceil(renderView.height);
            try {
              await page.render({ canvas, viewport: renderView }).promise;
              read = await this.recognize(canvas, label);
            } finally {
              // recognize() only owns cleanup after it starts. A PDF.js render
              // rejection leaves this full-resolution canvas with no owner.
              canvas.width = 0;
              canvas.height = 0;
            }
          }
          chars += read.text.length;
          if (chars > 2_000_000) throw new Error('文字量过大，请缩小页码范围。');
          pages.push(read);
        } finally {
          page.cleanup();
        }
      }
    } catch (cause) {
      if (cause instanceof Error && /PasswordException|InvalidPDFException/u.test(cause.name))
        throw new Error('PDF 已加密或文件损坏，请使用可直接打开的 PDF。', { cause });
      throw cause;
    } finally {
      await pdf.destroy();
    }
    return pages;
  }

  async read(file: File, spec = '', ocr: OcrMode = 'auto'): Promise<ReadPage[]> {
    if (file.size > 40 * 1024 * 1024) throw new Error('单个文件最多 40 MB。');
    if (!supportedFiles.test(file.name)) throw new Error('请选择 DOCX、XLSX、PDF、文本或图片。');
    if (/\.pdf$/iu.test(file.name)) return this.readPdf(file, spec, ocr);
    if (imagePattern.test(file.name)) {
      if (ocr === 'off') throw new Error('读取图片需要开启本地识别。');
      return [await this.recognize(await imageCanvas(file), file.name)];
    }
    if (/\.xlsx$/iu.test(file.name)) return readWorkbook(file);
    if (/\.(csv|tsv)$/iu.test(file.name)) {
      const rows = readDelimitedRows(await file.arrayBuffer(), file.name);
      return [
        {
          label: '数据',
          table: true,
          text: rows.map((row) => row.map(encodeCell).join('\t')).join('\n'),
        },
      ];
    }
    return [{ label: '正文', text: (await readBidEvidenceFile(file)).text }];
  }
}

export async function readLocalFile(
  file: File,
  spec = '',
  ocr: OcrMode = 'auto',
  progress?: Progress,
) {
  const reader = new LocalReader(progress);
  try {
    return await reader.read(file, spec, ocr);
  } finally {
    await reader.close();
  }
}
