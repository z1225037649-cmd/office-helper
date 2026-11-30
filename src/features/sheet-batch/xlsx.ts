import * as XLSX from '@e965/xlsx';
import { validateSheetBatchXlsxOutputSize } from './limits';
import type { SheetCellValue } from './types';

export interface XlsxWorksheetInfo {
  readonly name: string;
  readonly usedRange: string;
}

export interface XlsxRangePreview {
  readonly sourceLabel: string;
  readonly sourceHeaders: readonly string[];
  readonly rows: readonly (readonly SheetCellValue[])[];
  readonly provenance: {
    readonly sourceFile: string;
    readonly sheetName: string;
    readonly selectedRange: string;
    readonly firstDataRow: number;
  };
}

export interface XlsxParseLimits {
  readonly maximumBytes: number;
  readonly maximumRows: number;
  readonly maximumColumns: number;
  readonly maximumCells: number;
}

const defaultLimits: XlsxParseLimits = {
  maximumBytes: 10 * 1024 * 1024,
  maximumRows: 100_000,
  maximumColumns: 200,
  maximumCells: 1_000_000,
};

interface ParsedAddress {
  readonly row: number;
  readonly column: number;
}

interface ParsedRange {
  readonly start: ParsedAddress;
  readonly end: ParsedAddress;
  readonly canonical: string;
}

function columnNumberToLetters(column: number): string {
  let remaining = column;
  let letters = '';
  while (remaining > 0) {
    const digit = (remaining - 1) % 26;
    letters = String.fromCharCode(65 + digit) + letters;
    remaining = Math.floor((remaining - 1) / 26);
  }
  return letters;
}

function parseCellAddress(value: string): ParsedAddress | undefined {
  const match = /^\$?([A-Z]{1,3})\$?([1-9]\d*)$/iu.exec(value);
  if (!match) return undefined;
  let column = 0;
  for (const letter of match[1]!.toUpperCase()) {
    column = column * 26 + letter.charCodeAt(0) - 64;
  }
  const row = Number(match[2]);
  if (column > 16_384 || row > 1_048_576) return undefined;
  return { row, column };
}

function parseRange(value: string): ParsedRange {
  const parts = value.trim().split(':');
  if (parts.length !== 2) throw new TypeError('请输入一个矩形范围，例如 A1:F20。');
  const start = parseCellAddress(parts[0]!);
  const end = parseCellAddress(parts[1]!);
  if (!start || !end || end.row < start.row || end.column < start.column) {
    throw new TypeError('范围格式无效；请使用从左上到右下的单一矩形范围，例如 A1:F20。');
  }
  return {
    start,
    end,
    canonical: `${columnNumberToLetters(start.column)}${start.row}:${columnNumberToLetters(end.column)}${end.row}`,
  };
}

function resolveLimits(limits: Partial<XlsxParseLimits> = {}): XlsxParseLimits {
  const resolved = { ...defaultLimits, ...limits };
  for (const [name, value] of Object.entries(resolved)) {
    if (!Number.isSafeInteger(value) || value < 1) {
      throw new TypeError(`XLSX 解析限制 ${name} 必须是正安全整数。`);
    }
  }
  return resolved;
}

function readWorkbook(
  bytes: ArrayBuffer,
  sourceLabel: string,
  maximumBytes: number,
): XLSX.WorkBook {
  if (!(bytes instanceof ArrayBuffer)) throw new TypeError('XLSX 内容必须是 ArrayBuffer。');
  if (bytes.byteLength > maximumBytes) {
    throw new TypeError(`文件“${sourceLabel}”超过 ${maximumBytes} 字节。`);
  }
  const data = new Uint8Array(bytes);
  const invalidFormat = `文件“${sourceLabel}”不是有效的 XLSX 工作簿，请另存为 XLSX 后重试。`;
  if (data[0] !== 0x50 || data[1] !== 0x4b || data[2] !== 0x03 || data[3] !== 0x04) {
    throw new TypeError(invalidFormat);
  }
  let workbook: XLSX.WorkBook;
  try {
    workbook = XLSX.read(data, {
      type: 'array',
      cellDates: true,
      UTC: true,
      cellFormula: true,
      cellNF: false,
      cellText: false,
      sheetStubs: true,
    });
  } catch (cause) {
    throw new TypeError(`无法读取工作簿“${sourceLabel}”；文件可能已损坏。请另存为 XLSX 后重试。`, {
      cause,
    });
  }
  if (workbook.bookType !== 'xlsx') throw new TypeError(invalidFormat);
  return workbook;
}

function getWorksheet(workbook: XLSX.WorkBook, sheetName: string): XLSX.WorkSheet {
  const worksheet = workbook.Sheets[sheetName];
  if (!worksheet) throw new TypeError(`工作簿中没有名为“${sheetName}”的工作表。`);
  return worksheet;
}

function worksheetUsedRange(worksheet: XLSX.WorkSheet): string | undefined {
  const reference = worksheet['!ref'];
  if (!reference) return undefined;
  const decoded = XLSX.utils.decode_range(reference);
  return `${columnNumberToLetters(decoded.s.c + 1)}${decoded.s.r + 1}:${columnNumberToLetters(decoded.e.c + 1)}${decoded.e.r + 1}`;
}

function cellValue(
  worksheet: XLSX.WorkSheet,
  address: ParsedAddress,
  sourceLabel: string,
): SheetCellValue {
  const cell = worksheet[XLSX.utils.encode_cell({ r: address.row - 1, c: address.column - 1 })];
  if (!cell || cell.t === 'z') return undefined;
  if (cell.t === 'e') {
    throw new TypeError(
      `文件“${sourceLabel}”单元格 ${columnNumberToLetters(address.column)}${address.row} 含 Excel 错误值，无法安全导入。请先检查原表后重试。`,
    );
  }
  if (cell.f !== undefined) return `=${cell.f}`;
  if (cell.t === 'd' || cell.v instanceof Date) {
    if (!(cell.v instanceof Date) || !Number.isFinite(cell.v.getTime())) {
      throw new TypeError(
        `文件“${sourceLabel}”单元格 ${columnNumberToLetters(address.column)}${address.row} 的日期无法读取。`,
      );
    }
    return cell.v;
  }
  if (cell.v === undefined || cell.v === null) return null;
  if (typeof cell.v === 'string' || typeof cell.v === 'number' || typeof cell.v === 'boolean')
    return cell.v;
  throw new TypeError(
    `文件“${sourceLabel}”单元格 ${columnNumberToLetters(address.column)}${address.row} 含不支持的值类型。`,
  );
}

function arrayBufferFrom(value: unknown): ArrayBuffer {
  if (value instanceof ArrayBuffer) return value;
  if (ArrayBuffer.isView(value)) {
    const view = new Uint8Array(value.buffer, value.byteOffset, value.byteLength);
    return view.slice().buffer;
  }
  throw new TypeError('XLSX 库没有返回可下载的工作簿内容。');
}

function outputColumnWidths(
  columns: readonly string[],
  rows: readonly (readonly SheetCellValue[])[],
): { wch: number }[] {
  return columns.map((header, columnIndex) => {
    const longest = rows.reduce(
      (width, row) => {
        const value = row[columnIndex];
        if (value === null || value === undefined) return width;
        const text = value instanceof Date ? value.toISOString() : String(value);
        return Math.max(width, [...text].length);
      },
      [...header].length,
    );
    // Keep exported sheets readable without allowing an unusually long note to
    // consume the whole window. Excel's width unit is approximately one glyph.
    return { wch: Math.min(32, Math.max(10, longest + 2)) };
  });
}

/** Serialize one-sheet output with explicit cell types; text values are never formulas. */
export function serializeSheetBatchXlsx(
  columns: readonly string[],
  rows: readonly (readonly SheetCellValue[])[],
): ArrayBuffer {
  validateSheetBatchXlsxOutputSize(rows.length, columns.length);

  const workbook = XLSX.utils.book_new();
  const worksheet: XLSX.WorkSheet = {};
  const matrix: readonly (readonly SheetCellValue[])[] = [columns, ...rows];
  matrix.forEach((row, rowIndex) => {
    if (row.length > columns.length)
      throw new TypeError(`第 ${rowIndex + 1} 行的单元格数量超过列数。`);
    row.forEach((value, columnIndex) => {
      if (value === null || value === undefined) return;
      const address = XLSX.utils.encode_cell({ r: rowIndex, c: columnIndex });
      if (value instanceof Date) {
        if (!Number.isFinite(value.getTime()))
          throw new TypeError(`第 ${rowIndex + 1} 行第 ${columnIndex + 1} 列含无效日期。`);
        worksheet[address] = {
          t: 'd',
          v: value,
          z: value.getUTCMilliseconds() === 0 ? 'yyyy-mm-dd hh:mm:ss' : 'yyyy-mm-dd hh:mm:ss.000',
        };
      } else if (typeof value === 'string') {
        worksheet[address] = { t: 's', v: value };
      } else if (typeof value === 'boolean') {
        worksheet[address] = { t: 'b', v: value };
      } else if (typeof value === 'number' && Number.isFinite(value)) {
        worksheet[address] = { t: 'n', v: value };
      } else {
        throw new TypeError(`第 ${rowIndex + 1} 行第 ${columnIndex + 1} 列含不支持的值。`);
      }
    });
  });
  worksheet['!ref'] = XLSX.utils.encode_range({
    s: { r: 0, c: 0 },
    e: { r: rows.length, c: columns.length - 1 },
  });
  worksheet['!cols'] = outputColumnWidths(columns, rows);
  XLSX.utils.book_append_sheet(workbook, worksheet, '合并结果');
  return arrayBufferFrom(
    XLSX.write(workbook, {
      bookType: 'xlsx',
      type: 'array',
      cellDates: true,
      compression: true,
    }),
  );
}

function toHeader(value: SheetCellValue, index: number): string {
  if (value === null || value === undefined || String(value).trim() === '') {
    throw new TypeError(`选定范围的第 ${index + 1} 列没有表头，请选择包含完整表头的范围。`);
  }
  return String(value);
}

export function inspectXlsxWorkbook(
  bytes: ArrayBuffer,
  sourceLabel: string,
  limits: Partial<XlsxParseLimits> = {},
): readonly XlsxWorksheetInfo[] {
  const resolved = resolveLimits(limits);
  const workbook = readWorkbook(bytes, sourceLabel, resolved.maximumBytes);
  return workbook.SheetNames.map((name) => {
    const worksheet = workbook.Sheets[name]!;
    return { name, usedRange: worksheetUsedRange(worksheet) ?? '' };
  });
}

export function readXlsxRange(
  bytes: ArrayBuffer,
  sourceFile: string,
  sheetName: string,
  selectedRange: string,
  limits: Partial<XlsxParseLimits> = {},
): XlsxRangePreview {
  const resolved = resolveLimits(limits);
  const range = parseRange(selectedRange);
  const rowCount = range.end.row - range.start.row + 1;
  const columnCount = range.end.column - range.start.column + 1;
  const dataRowCount = rowCount - 1;
  const cellCount = rowCount * columnCount;
  if (columnCount > resolved.maximumColumns) {
    throw new TypeError(`选定范围超过 ${resolved.maximumColumns} 列。`);
  }
  if (dataRowCount > resolved.maximumRows) {
    throw new TypeError(`选定范围超过 ${resolved.maximumRows.toLocaleString()} 条数据记录。`);
  }
  if (cellCount > resolved.maximumCells) {
    throw new TypeError(`选定范围超过 ${resolved.maximumCells.toLocaleString()} 个单元格。`);
  }

  const workbook = readWorkbook(bytes, sourceFile, resolved.maximumBytes);
  const worksheet = getWorksheet(workbook, sheetName);
  const sourceLabel = `${sourceFile} · ${sheetName}!${range.canonical}`;
  const sourceHeaders = Array.from({ length: columnCount }, (_, index) =>
    toHeader(
      cellValue(
        worksheet,
        { row: range.start.row, column: range.start.column + index },
        sourceLabel,
      ),
      index,
    ),
  );
  const rows: SheetCellValue[][] = [];
  for (let row = range.start.row + 1; row <= range.end.row; row += 1) {
    rows.push(
      Array.from({ length: columnCount }, (_, index) =>
        cellValue(worksheet, { row, column: range.start.column + index }, sourceLabel),
      ),
    );
  }

  return {
    sourceLabel,
    sourceHeaders,
    rows,
    provenance: {
      sourceFile,
      sheetName,
      selectedRange: range.canonical,
      firstDataRow: range.start.row + 1,
    },
  };
}
