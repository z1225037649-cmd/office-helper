import * as XLSX from '@e965/xlsx';
import JSZip from 'jszip';
import { reserveName } from '../file-tools/layout';
import { validateSheetBatchXlsxOutputSize } from '../sheet-batch/limits';
import type { SheetBatchPlan, SheetBatchPreviewRow, SheetCellValue } from '../sheet-batch/types';
import { serializeSheetBatchXlsx } from '../sheet-batch/xlsx';
import { inspectFormula, parseArea } from './formulas';
import { summarize } from './statistics';
import { result, type ToolResult } from './tables';

export interface InspectionBook {
  fileName: string;
  workbook: XLSX.WorkBook;
}

export function readInspectionBook(fileName: string, bytes: ArrayBuffer): InspectionBook {
  if (bytes.byteLength > 10 * 1024 * 1024) throw new TypeError('请选用 10 MB 以内的 XLSX 工作簿。');
  const input = new Uint8Array(bytes);
  if (input[0] === 80 && input[1] === 75 && input[2] === 3 && input[3] === 4) {
    try {
      const workbook = XLSX.read(input, {
        type: 'array',
        cellStyles: true,
        cellFormula: true,
        cellDates: true,
        UTC: true,
        sheetStubs: true,
      });
      if (workbook.bookType === 'xlsx' && workbook.SheetNames.length) return { fileName, workbook };
    } catch {
      throw new TypeError('工作簿读取失败，请检查文件后另存为 XLSX。');
    }
  }
  throw new TypeError('请选择有效的 XLSX 工作簿。');
}

function columnRange(book: InspectionBook, sheetName: string, area: string) {
  const range = parseArea(area);
  if (range.s.c !== range.e.c) throw new TypeError('请选择一列数据，去掉表头，例如 D2:D60。');
  validateSheetBatchXlsxOutputSize(range.e.r - range.s.r + 1, 6);
  const sheet = book.workbook.Sheets[sheetName];
  if (!sheet || !book.workbook.SheetNames.includes(sheetName) || !sheet['!ref'])
    throw new TypeError('所选工作表没有可检查的数据。');
  const used = XLSX.utils.decode_range(sheet['!ref']);
  if (
    range.s.c < used.s.c ||
    range.s.c > used.e.c ||
    range.e.r < used.s.r ||
    range.s.r > used.e.r
  ) {
    throw new TypeError('所选列与工作表已用范围没有交集，请核对地址。');
  }
  return { range, sheet };
}

export function auditFormulas(book: InspectionBook, sheetName: string, area: string) {
  const { range, sheet } = columnRange(book, sheetName, area);
  const names = new Set(book.workbook.SheetNames.map((name) => name.toLowerCase()));
  const frequencies = new Map<string, number>();
  const records = [];
  let formulaCount = 0;
  for (let r = range.s.r; r <= range.e.r; r++) {
    const address = XLSX.utils.encode_cell({ r, c: range.s.c });
    const cell: XLSX.CellObject | undefined = sheet[address];
    const formula = cell?.f;
    const { pattern, problems } = inspectFormula(formula ?? '', r + 1, names);
    if (cell?.t === 'e') problems.push(`Excel 错误值 ${cell.w ?? cell.v}`);
    if (cell?.F) problems.push('数组公式范围，请核对整个数组');
    else if (!formula)
      problems.push(cell?.v == null || cell.v === '' ? '缺少公式' : '该单元格是固定值');
    else {
      formulaCount++;
      frequencies.set(pattern, (frequencies.get(pattern) ?? 0) + 1);
    }
    const original: SheetCellValue = formula
      ? `=${formula}`
      : cell?.t === 'e'
        ? (cell.w ?? String(cell.v))
        : cell?.v;
    records.push({ address, original, pattern: cell?.F ? '' : pattern, problems });
  }
  const majority = [...frequencies].find(
    ([, count]) => count >= 2 && count > formulaCount / 2,
  )?.[0];
  let issues = 0;
  const rows = records.map(({ address, original, pattern, problems }) => {
    if (majority && pattern && pattern !== majority)
      problems.push('与本列多数公式的相对引用或计算方式不同');
    if (problems.length) issues++;
    return [address, problems.join('；') || '未发现异常', original, book.fileName, sheetName, area];
  });
  const note = majority
    ? '已按本列多数公式比较相对引用。'
    : '无多数公式可作参照，仅检查缺式、错误值和引用。';
  return result(`共 ${records.length} 格，${issues} 格待核对。${note}`, [
    {
      name: '公式检查',
      columns: ['单元格', '检查结果', '原始公式或值', '来源文件', '来源工作表', '来源范围'],
      rows,
    },
  ]);
}

export function visibleStatistics(
  book: InspectionBook,
  sheetName: string,
  area: string,
  includeText: boolean,
) {
  const { range, sheet } = columnRange(book, sheetName, area);
  const sheetIndex = book.workbook.SheetNames.indexOf(sheetName);
  if (book.workbook.Workbook?.Sheets?.[sheetIndex]?.Hidden)
    throw new TypeError('请选择可见工作表。');
  if (sheet['!cols']?.[range.s.c]?.hidden) throw new TypeError('所选列已隐藏，请选择可见列。');
  const rows: SheetBatchPreviewRow[] = [];
  const column = XLSX.utils.encode_col(range.s.c);
  let hidden = 0;
  let formulas = 0;
  for (let r = range.s.r; r <= range.e.r; r++) {
    if (sheet['!rows']?.[r]?.hidden) {
      hidden++;
      continue;
    }
    const cell: XLSX.CellObject | undefined = sheet[`${column}${r + 1}`];
    if (cell?.t === 'e') throw new TypeError(`${column}${r + 1} 含 Excel 错误值，请核对后重试。`);
    if (cell?.f || cell?.F) formulas++;
    const value = cell?.f ? `=${cell.f}` : cell?.F ? `数组公式 ${cell.F}` : cell?.v;
    rows.push({
      sourceLabel: book.fileName,
      originalRowIndex: r - range.s.r,
      provenance: {
        sourceFile: book.fileName,
        sheetName,
        selectedRange: area,
        firstDataRow: range.s.r + 1,
      },
      values: [value],
    });
  }
  if (!rows.length) throw new TypeError('范围内没有可见行。');
  const plan: SheetBatchPlan = {
    columns: [column],
    rows,
    sources: [
      { sourceLabel: book.fileName, rowCount: rows.length, missingColumns: [], extraColumns: [] },
    ],
    rowCountSummary: { sourceCount: 1, inputRowCount: rows.length, plannedRowCount: rows.length },
  };
  const stats = summarize(plan, '', column, includeText);
  return {
    ...stats,
    summary: `跳过 ${hidden} 个已隐藏行，另有 ${formulas} 个可见公式未计入。${stats.summary}`,
  };
}

export function serializeToolResult(output: ToolResult): ArrayBuffer {
  const workbook = Object.assign(XLSX.utils.book_new(), { SSF: { 0: 'General' } });
  for (const sheet of output.sheets) {
    // The existing scalar writer checks date precision and writes every formula-like value as text.
    // Import only its generated worksheet, preserving numeric date serials and formats.
    const bytes = serializeSheetBatchXlsx(sheet.columns, sheet.rows);
    const generated = XLSX.read(bytes, {
      type: 'array',
      cellNF: true,
      cellStyles: true,
      cellDates: false,
      cellText: false,
    });
    XLSX.utils.book_append_sheet(workbook, generated.Sheets[generated.SheetNames[0]!]!, sheet.name);
  }
  const bytes: ArrayBuffer | Uint8Array = XLSX.write(workbook, {
    bookType: 'xlsx',
    compression: true,
    type: 'array',
  });
  return bytes instanceof ArrayBuffer ? bytes : new Uint8Array(bytes).buffer;
}

/** Reuse the exact groups shown in the preview. File names have stricter rules than sheet names. */
export async function serializeSplitArchive(output: ToolResult) {
  if (!output.sheets.length) throw new TypeError('没有可拆分的工作表。');
  const archive = new JSZip();
  const used = new Set<string>();
  for (const sheet of output.sheets) {
    const name = reserveName(sheet.name, '.xlsx', used);
    archive.file(name, serializeSheetBatchXlsx(sheet.columns, sheet.rows, sheet.name));
  }
  return archive.generateAsync({ type: 'arraybuffer' });
}
