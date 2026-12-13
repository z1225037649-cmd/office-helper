import JSZip from 'jszip';
import { PDFDocument, PDFName } from 'pdf-lib';
import { columnsPerPage, documentRows, type PrintRow } from './document-rows';
import { decodeCell, pageNumbers, reserveName } from './layout';
import { addPdfText, type PrintedLine } from './pdf-text';
import { imageCanvas, imagePattern, readLocalFile, type ReadPage } from './reader';

export interface OutputFile {
  name: string;
  blob: Blob;
}

export async function packageFiles(files: OutputFile[], name: string): Promise<OutputFile> {
  if (!files.length) throw new Error('没有可导出的文件。');
  const archive = new JSZip();
  for (const file of files) {
    if (archive.file(file.name) || /[/\\]/u.test(file.name))
      throw new Error('输出文件名冲突，请检查命名规则。');
    archive.file(file.name, await file.blob.arrayBuffer());
  }
  return { name, blob: await archive.generateAsync({ type: 'blob' }) };
}

async function pdfBlob(pdf: PDFDocument) {
  return new Blob([new Uint8Array(await pdf.save()).buffer], { type: 'application/pdf' });
}

export async function arrangePdf(inputs: readonly { file: File; pages: string }[], split: boolean) {
  if (!inputs.length) throw new Error('请先选择 PDF。');
  const merged = await PDFDocument.create();
  const files: OutputFile[] = [];
  let count = 0;
  let size = 0;
  for (const input of inputs) {
    if (!/\.pdf$/iu.test(input.file.name)) throw new Error('页面整理仅支持 PDF 文件。');
    let source: PDFDocument;
    try {
      source = await PDFDocument.load(await input.file.arrayBuffer(), { updateMetadata: false });
    } catch {
      throw new Error(`无法读取“${input.file.name}”，请检查 PDF 是否加密或损坏。`);
    }
    if (source.catalog.has(PDFName.of('AcroForm'))) {
      const form = source.catalog.getAcroForm();
      if (form?.dict.has(PDFName.of('XFA')) || form?.getFields().length) {
        throw new Error(
          `“${input.file.name}”包含交互表单，请先在原软件中导出保留填写内容的静态 PDF。`,
        );
      }
    }
    const pages = pageNumbers(input.pages, source.getPageCount());
    if (count + pages.length > 500) throw new Error('所选页面合计超过 500 页，请分批处理。');
    if (!split) {
      for (const page of await merged.copyPages(
        source,
        pages.map((n) => n - 1),
      ))
        merged.addPage(page);
      count += pages.length;
      continue;
    }
    for (const n of pages) {
      const single = await PDFDocument.create();
      const [copy] = await single.copyPages(source, [n - 1]);
      single.addPage(copy!);
      const blob = await pdfBlob(single);
      size += blob.size;
      if (size > 150 * 1024 * 1024) throw new Error('拆分结果超过 150 MB，请分批处理。');
      files.push({ name: `${String(++count).padStart(3, '0')}-第${n}页.pdf`, blob });
    }
  }
  const output = split
    ? await packageFiles(files, '逐页拆分.zip')
    : { name: '页面整理.pdf', blob: await pdfBlob(merged) };
  return { output, count };
}

async function addCanvas(pdf: PDFDocument, canvas: HTMLCanvasElement) {
  if (pdf.getPageCount() >= 200) throw new Error('转换结果超过 200 页，请分批转换。');
  const jpg = await new Promise<Blob>((resolve, reject) =>
    canvas.toBlob(
      (blob) => (blob ? resolve(blob) : reject(new Error('无法渲染这一页。'))),
      'image/jpeg',
      0.94,
    ),
  );
  const image = await pdf.embedJpg(await jpg.arrayBuffer());
  const page = pdf.addPage(canvas.width > canvas.height ? [842, 595] : [595, 842]);
  const { width, height } = image.scaleToFit(page.getWidth(), page.getHeight());
  const x = (page.getWidth() - width) / 2;
  const y = (page.getHeight() - height) / 2;
  page.drawImage(image, { x, y, width, height });
  return { page, scale: width / canvas.width, left: x, top: y + height };
}

function wrappedLines(ctx: CanvasRenderingContext2D, text: string, width: number) {
  const wrapped: string[] = [];
  for (const line of text.split(/\r\n?|\n/u)) {
    let row = '';
    for (const char of line.replace(/\t/gu, '    ')) {
      if (ctx.measureText(row + char).width > width) {
        wrapped.push(row);
        row = '';
      }
      row += char;
    }
    wrapped.push(row);
  }
  return wrapped;
}

function tableRows(page: ReadPage) {
  return page.text.split(/\r?\n/u).map((line) => {
    const values = line.split('\t');
    return page.table ? values.map(decodeCell) : values;
  });
}

/** Reflow visible content with local fonts. Each table column keeps its own origin across rows. */
async function addContent(
  pdf: PDFDocument,
  rows: PrintRow[],
  repeatHeader: boolean,
  sheetName?: string,
) {
  const columns = rows.reduce((max, row) => Math.max(max, row.cells.length), 1);
  const landscape = columns > 5;
  const canvas = document.createElement('canvas');
  canvas.width = landscape ? 1754 : 1240;
  canvas.height = landscape ? 1240 : 1754;
  const ctx = canvas.getContext('2d');
  if (!ctx) throw new Error('当前窗口无法绘制 PDF 页面。');
  const fontSize = 25;
  ctx.font = `${fontSize}px "Microsoft YaHei", sans-serif`;
  const lines: PrintedLine[] = [];
  const print = (text: string, x: number, baseline: number) => {
    if (!text) return;
    ctx.fillText(text, x, baseline);
    lines.push({ text, x, baseline });
  };
  const savePage = async () => {
    const placed = await addCanvas(pdf, canvas);
    addPdfText(placed, lines, (text) => ctx.measureText(text).width, fontSize);
    lines.length = 0;
  };
  const lineHeight = 41;
  const rowNumberWidth = columns > columnsPerPage ? 110 : 0;
  const margin = 85;
  const top = sheetName ? 135 : margin;
  const capacity = Math.floor((canvas.height - top - margin) / lineHeight);
  for (let first = 0; first < columns; first += columnsPerPage) {
    const end = Math.min(first + columnsPerPage, columns);
    const availableWidth = canvas.width - 2 * margin - rowNumberWidth;
    const heading = rowNumberWidth ? `${sheetName} · 第 ${first + 1}–${end} 列` : sheetName;
    const clear = () => {
      ctx.fillStyle = '#fff';
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      ctx.fillStyle = '#222';
      ctx.strokeStyle = '#c4cbd2';
      if (heading) print(heading, margin, 98);
    };
    let used = 0;
    const drawRow = (cells: string[][], index: number, offset: number, count: number) => {
      const y = top + used * lineHeight;
      const cellWidth = availableWidth / cells.length;
      if (rowNumberWidth) print(String(index + 1), margin, y + 29);
      cells.forEach((cell, column) => {
        const x = margin + rowNumberWidth + column * cellWidth;
        if (rows[index]!.table) ctx.strokeRect(x, y, cellWidth, count * lineHeight);
        cell.slice(offset, offset + count).forEach((line, i) => {
          print(line, x + 10, y + 29 + i * lineHeight);
        });
      });
      used += count;
    };
    clear();
    let header: { cells: string[][]; index: number; height: number } | undefined;
    for (const [index, row] of rows.entries()) {
      if (row.first || !row.table) header = undefined;
      const width = sheetName ? end - first : row.cells.length;
      const cells = Array.from({ length: width }, (_, column) =>
        wrappedLines(ctx, row.cells[first + column] ?? '', availableWidth / width - 20),
      );
      const height = Math.max(...cells.map((cell) => cell.length));
      const hasNextRow = rows[index + 1]?.table && !rows[index + 1]?.first;
      const repeat = repeatHeader && row.first && hasNextRow;
      if (repeat && height >= capacity)
        throw new Error(`“${sheetName ?? '文档表格'}”首行过长，请取消重复首行后再试。`);
      let offset = 0;
      while (offset < height) {
        const keepTogether = offset === 0 && height <= capacity - (header?.height ?? 0);
        const wanted = height + (repeat ? 1 : 0);
        if (used === capacity || (keepTogether && used + wanted > capacity)) {
          await savePage();
          clear();
          used = 0;
          if (header) drawRow(header.cells, header.index, 0, header.height);
        }
        const count = Math.min(capacity - used, height - offset);
        drawRow(cells, index, offset, count);
        offset += count;
      }
      if (repeat) header = { cells, index, height };
    }
    await savePage();
  }
  canvas.width = 0;
}

export async function convertPdf(
  file: File,
  used: Set<string>,
  repeatHeader = false,
  originalLayout = false,
) {
  if (originalLayout && /\.(?:docx|xlsx)$/iu.test(file.name)) {
    const { renderOfficePdf } = await import('../../services/native-office');
    const blob = await renderOfficePdf(file);
    return { name: reserveName(file.name.replace(/\.[^.]+$/u, ''), '.pdf', used), blob };
  }
  const pdf = await PDFDocument.create();
  if (imagePattern.test(file.name)) {
    const canvas = await imageCanvas(file);
    await addCanvas(pdf, canvas);
    canvas.width = 0;
  } else if (/\.docx$/iu.test(file.name)) {
    await addContent(pdf, await documentRows(file), repeatHeader);
  } else {
    const pages = await readLocalFile(file);
    if (!pages.some((page) => page.text.trim()))
      throw new Error(`“${file.name}”没有可转换的内容。`);
    for (const page of pages) {
      const rows = page.table
        ? tableRows(page).map((cells, index) => ({ cells, table: true, first: index === 0 }))
        : page.text.split(/\r\n?|\n/u).map((text) => ({ cells: [text] }));
      await addContent(pdf, rows, repeatHeader, page.table ? page.label : undefined);
    }
  }
  return {
    name: reserveName(file.name.replace(/\.[^.]+$/u, ''), '.pdf', used),
    blob: await pdfBlob(pdf),
  };
}

export async function pagesToXlsx(pages: ReadPage[]): Promise<Blob> {
  const { utils, write } = await import('@e965/xlsx');
  const book = utils.book_new();
  let cells = 0;
  for (const [index, page] of pages.entries()) {
    const rows = tableRows(page);
    const widths: number[] = [];
    for (const row of rows) {
      cells += row.length;
      if (cells > 500_000 || row.length > 500) throw new Error('导出范围过大，请减少页数或列数。');
      row.forEach((text, col) => {
        if (text.length > 32767) throw new Error('一个单元格超过 32767 字符，请先分列。');
        widths[col] = Math.min(50, Math.max(widths[col] ?? 12, text.length * 2 + 2));
      });
    }
    const sheet = utils.aoa_to_sheet(rows);
    sheet['!cols'] = widths.map((wch) => ({ wch }));
    const label = page.label
      .replace(/[\\/?*:\[\]\p{Cc}]/gu, '_')
      .slice(0, 22)
      .replace(/'+$/u, '');
    utils.book_append_sheet(book, sheet, `${index + 1} ${label}`);
  }
  return new Blob([write(book, { type: 'array', bookType: 'xlsx', compression: true })], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}
