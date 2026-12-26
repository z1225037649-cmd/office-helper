import JSZip from 'jszip';
import type {
  CellValue,
  ChangeReceipt,
  DocumentKind,
  ExtendedActionPlan,
  FileBackup,
  PrintSettingsSnapshot,
  SelectionReadOptions,
  SelectionSnapshot,
  SheetLayoutSnapshot,
} from '../../core/contracts';
import { HelperError } from '../../core/errors';
import { noticeText, validateExtendedPlan } from '../../core/extended-actions';
import { assertSameSelection, MAX_SELECTION_CELLS } from '../../core/selection';
import { UndoStack } from '../shared/undo-stack';
import { readWpsSheetDetails } from './sheet-details';
import { checkSheetInstance } from './sheet-context';
import { exportPdfPrintCopy } from './pdf-print-copy';
import { wpsSheetPdfClipWarning } from './sheet-pdf-clipping';
import type {
  WpsApplication,
  WpsDocument,
  WpsFileSystem,
  WpsPageSetup,
  WpsSelection,
  WpsSheetPdfSource,
  WpsSheetCell,
  WpsWorkbook,
  WpsWorksheet,
  WpsWriterPdfSelection,
} from './bridge';

// Desktop JSAPI only. No async web-office API or guessed enum values are used.
const unavailable = (message = '当前 WPS 未提供可核对的完整接口，请使用 WPS 原生功能。') =>
  new HelperError('UNAVAILABLE', message);
const stale = () => new HelperError('STALE_SELECTION', '范围或内容已改变，请重新预览。');
function same(a: unknown, b: unknown): boolean {
  if (Object.is(a, b)) return true;
  if (!a || !b || typeof a !== 'object' || typeof b !== 'object') return false;
  if (Array.isArray(a) || Array.isArray(b))
    return (
      Array.isArray(a) &&
      Array.isArray(b) &&
      a.length === b.length &&
      a.every((value, i) => same(value, b[i]))
    );
  const left = a as Record<string, unknown>;
  const right = b as Record<string, unknown>;
  const keys = Object.keys(left);
  return (
    keys.length === Object.keys(right).length &&
    keys.every(
      (key) => Object.prototype.hasOwnProperty.call(right, key) && same(left[key], right[key]),
    )
  );
}
const identity = (object: { Name: string; FullName?: string }) => object.FullName || object.Name;

/** Windows paths only; reject traversal, URL/device schemes and ambiguous trailing characters. */
function absolutePath(raw: string): string | undefined {
  const path = raw.replace(/\//gu, '\\');
  if (path !== path.trim() || /[\u0000-\u001f<>"|?*]/u.test(path) || /^\\\\[?.]\\/u.test(path))
    return;
  const drive = /^[A-Za-z]:\\/u.test(path);
  const unc = /^\\\\[^\\]+\\[^\\]+(?:\\|$)/u.test(path);
  if (!drive && !unc) return;
  if (drive && path.length === 3) return path;
  const rest = path.slice(drive ? 3 : 2);
  if (rest.includes(':')) return;
  const segments = rest.replace(/\\$/u, '').split('\\');
  if (
    segments.some(
      (part) =>
        !part ||
        part === '.' ||
        part === '..' ||
        /[. ]$/u.test(part) ||
        /^(con|prn|aux|nul|com[1-9]|lpt[1-9])(?:\.|$)/iu.test(part),
    )
  )
    return;
  return path.replace(/\\$/u, '') || path;
}

function pathParent(path: string): string {
  const i = path.lastIndexOf('\\');
  return i === 2 ? path.slice(0, 3) : path.slice(0, i);
}

function exists(fs: WpsFileSystem, path: string): boolean {
  if (typeof fs.Exists !== 'function') throw unavailable('当前版本缺少文件存在性检查。');
  return nativeBoolean(fs.Exists(path));
}

function directoryExists(fs: WpsFileSystem, path: string): boolean {
  try {
    return (
      exists(fs, path) &&
      typeof fs.readdirSync === 'function' &&
      Array.isArray(fs.readdirSync(path))
    );
  } catch {
    return false;
  }
}

/** Sheets (not Worksheets) covers both worksheets and chart sheets. Never activate/unhide. */
function pdfSheetScope(app: WpsApplication, book: WpsWorkbook): string[] {
  const visible = app.Enum?.xlSheetVisible ?? app.Enum?.XlSheetVisibility?.xlSheetVisible;
  if (!Number.isSafeInteger(visible)) throw unavailable('无法读取工作表可见状态枚举。');
  const sheets = book.Sheets;
  const count = sheets?.Count;
  // This is an assistant safety budget, not a native worksheet-count limit.
  if (
    !sheets ||
    typeof sheets.Item !== 'function' ||
    !Number.isSafeInteger(count) ||
    !count ||
    count < 1 ||
    count > 1000
  )
    throw unavailable('无法完整枚举所有工作表（含图表表），或工作表数量超出 1,000 张核对范围。');
  const names: string[] = [];
  const seen = new Set<string>();
  for (let index = 1; index <= count; index++) {
    const sheet = sheets.Item(index);
    if (
      !sheet ||
      typeof sheet.Name !== 'string' ||
      !sheet.Name.trim() ||
      !sheet.Parent ||
      identity(sheet.Parent) !== identity(book) ||
      seen.has(sheet.Name.toLowerCase())
    )
      throw unavailable('所有工作表的目录、归属或名称无法完整核对。');
    if (sheet.Visible !== visible)
      throw unavailable('存在隐藏工作表或未知可见状态，无法保证所有工作表均被导出。');
    names.push(sheet.Name);
    seen.add(sheet.Name.toLowerCase());
  }
  if (sheets.Count !== count) throw unavailable('工作表目录在核对期间发生变化，请重新预览。');
  return names;
}

/** Grouped worksheets can change native export scope; never ungroup them for the user. */
function assertSinglePdfSheet(app: WpsApplication, book: WpsWorkbook, sheet: WpsWorksheet): void {
  const selected = app.ActiveWindow?.SelectedSheets;
  if (!selected || selected.Count !== 1 || typeof selected.Item !== 'function')
    throw unavailable(
      '无法确认仅选中一张工作表，或当前工作表已成组选择。请在原生导出窗口核对范围。',
    );
  const current = selected.Item(1);
  if (
    !current ||
    current.Name !== sheet.Name ||
    app.ActiveSheet?.Name !== sheet.Name ||
    !current.Parent ||
    !sheet.Parent ||
    !app.ActiveSheet.Parent ||
    identity(current.Parent) !== identity(book) ||
    identity(sheet.Parent) !== identity(book) ||
    identity(app.ActiveSheet.Parent) !== identity(book) ||
    selected.Count !== 1
  )
    throw unavailable('当前工作表的单表选择状态或归属无法可靠确认，请在原生导出窗口核对范围。');
}

function assertPdfTextBody(
  app: WpsApplication,
  selection: WpsSelection | undefined,
  expected: SelectionSnapshot,
  documentId: string,
): void {
  const main = app.Enum?.wdMainTextStory ?? app.Enum?.WdStoryType?.wdMainTextStory;
  const range = selection?.Range;
  if (
    !Number.isSafeInteger(main) ||
    !range ||
    range.StoryType !== main ||
    !range.Document ||
    identity(range.Document) !== documentId ||
    `${selection?.Start}:${selection?.End}` !== expected.targetId ||
    `${range.Start}:${range.End}` !== expected.targetId ||
    selection?.Text !== expected.text ||
    range.Text !== expected.text
  )
    throw unavailable(
      '选区 PDF 仅支持可准确确认的正文选区；页眉、页脚、文本框及未知文字区域请使用原生导出。',
    );
}

/** Native file reads are accepted only when their byte representation is unambiguous. */
const MAX_FILE_BYTES = 128 * 1024 * 1024;

// Official spelling and binary contract; capability is still optional in desktop add-ins.
// https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/macro-editor-api/FileSystem/member/ReadFileAsArrayBuffer
// Keep this local until the active add-in host's method/version support is established.
type WpsBinaryFileSystem = WpsFileSystem & {
  ReadFileAsArrayBuffer?(absolutePath: string): unknown;
};
type FileReader = 'readAsBinaryString' | 'ReadFileAsArrayBuffer' | 'ReadFile';

/** Inspect descriptors only: unused native readers may be accessor-backed. */
function fileReaderAvailability(fs: WpsFileSystem, name: FileReader): string {
  try {
    let owner: object | null = fs;
    for (let depth = 0; owner && depth < 4; depth++) {
      const descriptor = Object.getOwnPropertyDescriptor(owner, name);
      if (descriptor) return 'value' in descriptor ? typeof descriptor.value : 'accessor-unread';
      owner = Object.getPrototypeOf(owner) as object | null;
    }
    return owner ? 'unknown-in-bounds' : 'missing';
  } catch {
    return 'inspection-unavailable';
  }
}

function fileBytesUnavailable(
  message: string,
  fs: WpsFileSystem,
  binaryReaderType: string,
  selectedReader: FileReader,
  raw: unknown,
): HelperError {
  if (!import.meta.env.DEV) return unavailable(message);
  const shape: Record<string, unknown> = {
    version: 2,
    readers: {
      readAsBinaryString: binaryReaderType,
      ReadFileAsArrayBuffer: fileReaderAvailability(fs, 'ReadFileAsArrayBuffer'),
      ReadFile: fileReaderAvailability(fs, 'ReadFile'),
    },
    selectedReader,
    returnedType: typeof raw,
    arrayBufferIsView: ArrayBuffer.isView(raw),
  };
  const recordLength = (key: string, value: unknown) => {
    if (typeof value === 'number' && Number.isSafeInteger(value) && value >= 0) shape[key] = value;
  };
  // Intrinsic brand-checking getters cannot invoke shadowed properties on raw.
  // Never inspect unknown length/byteLength, then, constructor, keys or contents.
  try {
    if (typeof raw === 'string') recordLength('stringLength', raw.length);
    else if (ArrayBuffer.isView(raw)) {
      const prototype = Object.getPrototypeOf(Uint8Array.prototype) as object;
      try {
        recordLength(
          'typedArrayLength',
          Object.getOwnPropertyDescriptor(prototype, 'length')?.get?.call(raw),
        );
        recordLength(
          'typedArrayByteLength',
          Object.getOwnPropertyDescriptor(prototype, 'byteLength')?.get?.call(raw),
        );
      } catch {
        recordLength(
          'dataViewByteLength',
          Object.getOwnPropertyDescriptor(DataView.prototype, 'byteLength')?.get?.call(raw),
        );
      }
    } else if (Array.isArray(raw)) {
      const descriptor = Object.getOwnPropertyDescriptor(raw, 'length');
      if (descriptor && 'value' in descriptor) recordLength('arrayLength', descriptor.value);
    } else {
      recordLength(
        'arrayBufferByteLength',
        Object.getOwnPropertyDescriptor(ArrayBuffer.prototype, 'byteLength')?.get?.call(raw),
      );
    }
  } catch {
    // Unknown/native objects remain unknown; diagnostics must not replace the rejection.
  }
  return unavailable(`${message}[WPS fileBytes DEV ${JSON.stringify(shape)}]`);
}

type NativeFileBytes = { value: string } | { oversized: true } | undefined;

/** Use intrinsic brands/lengths: never trust a native wrapper's shadowed properties. */
function nativeFileBytes(raw: unknown, allowBinaryString: boolean): NativeFileBytes {
  if (typeof raw === 'string') {
    if (raw.length > MAX_FILE_BYTES) return { oversized: true };
    return allowBinaryString && raw.length > 0 && !/[^\u0000-\u00ff]/u.test(raw)
      ? { value: raw }
      : undefined;
  }

  let buffer: ArrayBuffer;
  let length: number;
  let offset = 0;
  try {
    const bufferLength = Object.getOwnPropertyDescriptor(ArrayBuffer.prototype, 'byteLength')!.get!;
    if (ArrayBuffer.isView(raw)) {
      const prototype = Object.getPrototypeOf(Uint8Array.prototype) as object;
      // Accept only unsigned eight-bit views, including their exact nonzero-offset slice.
      // SharedArrayBuffer views, DataView and wider/signed/clamped arrays are unsupported.
      const name = Object.getOwnPropertyDescriptor(prototype, Symbol.toStringTag)!.get!.call(raw);
      if (name !== 'Uint8Array') return;
      buffer = Object.getOwnPropertyDescriptor(prototype, 'buffer')!.get!.call(raw) as ArrayBuffer;
      const size = bufferLength.call(buffer) as number;
      offset = Object.getOwnPropertyDescriptor(prototype, 'byteOffset')!.get!.call(raw) as number;
      length = Object.getOwnPropertyDescriptor(prototype, 'byteLength')!.get!.call(raw) as number;
      if (
        !Number.isSafeInteger(offset) ||
        offset < 0 ||
        !Number.isSafeInteger(size) ||
        offset > size ||
        length > size - offset
      )
        return;
    } else {
      length = bufferLength.call(raw) as number;
      buffer = raw as ArrayBuffer;
    }
    if (!Number.isSafeInteger(length) || length <= 0) return;
    if (length > MAX_FILE_BYTES) return { oversized: true };
  } catch {
    // Proxies, detached/unknown native wrappers and SharedArrayBuffer fail the brand check.
    return;
  }

  let bytes: Uint8Array;
  try {
    // A fresh intrinsic view avoids user-defined length, iterator or subarray hooks on raw.
    bytes = new Uint8Array(buffer, offset, length);
  } catch {
    return;
  }
  let result = '';
  for (let i = 0; i < bytes.length; i += 8192)
    result += String.fromCharCode(...bytes.subarray(i, i + 8192));
  return { value: result };
}

function fileBytes(fs: WpsFileSystem, path: string): string {
  const binaryReader = fs.readAsBinaryString;
  const binaryReaderType = typeof binaryReader;
  let selectedReader: FileReader = 'readAsBinaryString';
  let raw: unknown;
  const failure = (message: string) =>
    fileBytesUnavailable(message, fs, binaryReaderType, selectedReader, raw);
  const checked = (allowBinaryString: boolean) => {
    const bytes = nativeFileBytes(raw, allowBinaryString);
    if (bytes && 'oversized' in bytes)
      throw failure('文件超过 128 MiB，助手不继续读取、转换或比较。请使用 WPS 原生功能核验。');
    return bytes?.value;
  };

  if (typeof binaryReader === 'function') {
    raw = binaryReader.call(fs, path);
    const value = checked(true);
    if (value !== undefined) return value;
    // Only an unsupported return can try the documented raw-byte reader, once.
    // Exceptions and oversized reads stop immediately; never retry the save/export.
    const arrayBufferReader = (fs as WpsBinaryFileSystem).ReadFileAsArrayBuffer;
    if (typeof arrayBufferReader !== 'function') throw failure('文件内容无法按字节读回核验。');
    selectedReader = 'ReadFileAsArrayBuffer';
    raw = arrayBufferReader.call(fs, path);
  } else {
    const arrayBufferReader = (fs as WpsBinaryFileSystem).ReadFileAsArrayBuffer;
    if (typeof arrayBufferReader === 'function') {
      selectedReader = 'ReadFileAsArrayBuffer';
      raw = arrayBufferReader.call(fs, path);
    } else {
      selectedReader = 'ReadFile';
      raw = fs.ReadFile?.(path);
    }
  }
  // ReadFile's text contract cannot establish raw bytes, even for Latin-1-looking text.
  // In particular, never mask high code units, infer an encoding or accept a short prefix.
  const value = checked(false);
  if (value === undefined) throw failure('文件内容无法按字节读回核验。');
  return value;
}

function nativeBoolean(value: unknown): boolean {
  if (value === true || value === -1) return true;
  if (value === false || value === 0) return false;
  throw unavailable('无法读取单个单元格的明确格式或合并状态，请使用 WPS 原生功能。');
}

function dimensions(range: WpsSelection): [number, number] {
  const rows = range.Rows?.Count;
  const columns = range.Columns?.Count;
  if (
    range.Areas?.Count !== 1 ||
    !Number.isInteger(rows) ||
    !Number.isInteger(columns) ||
    !rows ||
    !columns ||
    rows < 1 ||
    columns < 1
  )
    throw unavailable('只支持可完整读取的单个连续矩形区域，不支持多区域选区。');
  if (rows * columns > MAX_SELECTION_CELLS)
    throw new HelperError('SELECTION_TOO_LARGE', '请缩小到 5,000 个单元格以内。');
  return [rows, columns];
}

export function readWpsValues(range: WpsSelection, rows: number, columns: number): CellValue[][] {
  const raw = range.Value2;
  const matrix = Array.isArray(raw) ? raw : rows === 1 && columns === 1 ? [[raw]] : undefined;
  if (
    !matrix ||
    matrix.length !== rows ||
    !matrix.every(
      (row) =>
        Array.isArray(row) &&
        row.length === columns &&
        row.every(
          (value) =>
            value === null ||
            typeof value === 'string' ||
            typeof value === 'boolean' ||
            typeof value === 'number',
        ),
    )
  )
    throw unavailable('WPS 返回的数据不完整或含有无法识别的值，无法安全处理。');
  return matrix.map((row) => [...row]) as CellValue[][];
}

function isRangeAddress(address: unknown): address is string {
  return (
    typeof address === 'string' &&
    /^\$?[A-Z]{1,3}\$?[1-9]\d*(?::\$?[A-Z]{1,3}\$?[1-9]\d*)?$/iu.test(address)
  );
}

function addressOf(range: WpsSelection): string {
  const address = typeof range.Address === 'function' ? range.Address() : range.Address;
  if (!isRangeAddress(address)) throw unavailable('无法确认单个连续区域的地址，请重新选择单元格。');
  return address;
}

function cellAt(range: WpsSelection, row: number, column: number): WpsSheetCell {
  if (typeof range.Cells?.Item !== 'function') throw unavailable();
  const cell = range.Cells.Item(row, column);
  if (!cell || typeof cell !== 'object') throw unavailable();
  return cell;
}

function sheetOf(app: WpsApplication, range: WpsSelection): WpsWorksheet {
  const book = app.ActiveWorkbook;
  const sheet = range.Worksheet;
  if (
    !book ||
    !sheet ||
    !sheet.Parent ||
    !app.ActiveSheet ||
    sheet.Name !== app.ActiveSheet.Name ||
    identity(sheet.Parent) !== identity(book)
  )
    throw unavailable('无法确认选区属于当前工作簿与工作表。');
  if (typeof book.ReadOnly !== 'boolean' || typeof sheet.ProtectContents !== 'boolean')
    throw unavailable('无法读取工作簿只读状态或工作表保护状态。');
  return sheet;
}

function belongsToReportSheet(range: WpsSelection, sheetName: string, workbookId: string): boolean {
  const worksheet = range.Worksheet;
  const parent = range.Parent;
  const matches = (sheet: WpsWorksheet) =>
    sheet.Name === sheetName && !!sheet.Parent && identity(sheet.Parent) === workbookId;
  return (
    !!(worksheet || parent) && (!worksheet || matches(worksheet)) && (!parent || matches(parent))
  );
}

/** ColumnWidth is the native character-width unit, not a point measurement. */
export function readWpsSheetLayout(app: WpsApplication, range: WpsSelection): SheetLayoutSnapshot {
  const [rows, columns] = dimensions(range);
  const sheet = sheetOf(app, range);
  if (
    !Number.isInteger(range.Row) ||
    !Number.isInteger(range.Column) ||
    !range.Row ||
    !range.Column ||
    range.Row < 1 ||
    range.Column < 1
  )
    throw unavailable();
  const columnWidths: number[] = [];
  const headerBold: boolean[] = [];
  const wrapText: boolean[][] = [];
  let merged = false;
  for (let r = 1; r <= rows; r++) {
    const wraps: boolean[] = [];
    for (let c = 1; c <= columns; c++) {
      const cell = cellAt(range, r, c);
      merged = nativeBoolean(cell.MergeCells) || merged;
      wraps.push(nativeBoolean(cell.WrapText));
      if (r === 1) {
        const width = cell.ColumnWidth;
        if (typeof width !== 'number' || !Number.isFinite(width) || width < 0 || width > 255)
          throw unavailable('无法准确读取各列原始列宽。');
        columnWidths.push(width);
        headerBold.push(nativeBoolean(cell.Font?.Bold));
      }
    }
    wrapText.push(wraps);
  }
  return {
    columnWidths,
    widthUnit: 'characters',
    wrapText,
    headerBold,
    merged,
    protected: app.ActiveWorkbook!.ReadOnly! || sheet.ProtectContents!,
    firstRow: range.Row - 1,
    firstColumn: range.Column - 1,
    sheetName: sheet.Name,
  };
}

type PrintState = {
  PrintArea: string;
  Orientation: number;
  Zoom: number | false;
  FitToPagesWide: number | false;
  FitToPagesTall: number | false;
};
const printKeys = ['PrintArea', 'Orientation', 'Zoom', 'FitToPagesWide', 'FitToPagesTall'] as const;
type PrintProperty = (typeof printKeys)[number];
const printFailureStages = [
  'write',
  'layout-readback',
  'dimensions-readback',
  'identity-check',
  'content-readback',
  'print-readback',
  'layout-match',
  'print-match',
] as const;
const printErrorKinds = [
  'host-error',
  'type-error',
  'range-error',
  'unavailable',
  'stale-selection',
  'unknown',
] as const;
type PrintWriteStep = 0 | 1 | 2 | 3 | 4 | 5 | 6;
type PrintProgress = {
  stage: (typeof printFailureStages)[number];
  property: PrintProperty | 'none';
  // Current/most recently attempted assignment, not a count of successful writes.
  writeStep: PrintWriteStep;
};
type PrintDiagnosticValues = {
  PrintArea: string;
  Orientation: number | 'unknown';
  Zoom: number | false | 'unknown';
  FitToPagesWide: number | false | 'unknown';
  FitToPagesTall: number | false | 'unknown';
};
export type WpsPrintDiagnostic = PrintProgress & {
  version: 1;
  errorKind: (typeof printErrorKinds)[number];
  before: PrintDiagnosticValues;
  desired: PrintDiagnosticValues;
  actual: PrintDiagnosticValues;
};

/** Diagnostics accept only an unqualified A1 cell/range; never a sheet/book name or path. */
function diagnosticPrintArea(value: unknown): string {
  if (value === 'unknown' || value === 'redacted' || value === '') return value;
  if (typeof value !== 'string') return 'unknown';
  if (value.length > 32) return 'redacted';
  const match =
    /^\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6})(?::\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6}))?$/u.exec(value);
  if (!match) return 'redacted';
  for (const [column, row] of [
    [match[1]!, match[2]!],
    [match[3], match[4]],
  ]) {
    if (!column || !row) continue;
    let index = 0;
    for (const character of column.toUpperCase()) index = index * 26 + character.charCodeAt(0) - 64;
    if (index > 16384 || Number(row) > 1048576) return 'redacted';
  }
  return value;
}

function diagnosticPrintNumber(value: unknown): number | 'unknown' {
  return typeof value === 'number' && Number.isFinite(value) && Math.abs(value) <= 1_000_000
    ? value
    : 'unknown';
}

/** Each native getter is attempted once and independently, even after another getter fails. */
function diagnosticPrintValues(read: (key: PrintProperty) => unknown): PrintDiagnosticValues {
  const safeRead = (key: PrintProperty): unknown => {
    try {
      return read(key);
    } catch {
      return undefined;
    }
  };
  const scale = (key: 'Zoom' | 'FitToPagesWide' | 'FitToPagesTall') => {
    const value = safeRead(key);
    return value === false ? false : diagnosticPrintNumber(value);
  };
  return {
    PrintArea: diagnosticPrintArea(safeRead('PrintArea')),
    Orientation: diagnosticPrintNumber(safeRead('Orientation')),
    Zoom: scale('Zoom'),
    FitToPagesWide: scale('FitToPagesWide'),
    FitToPagesTall: scale('FitToPagesTall'),
  };
}

function printErrorKind(error: unknown): WpsPrintDiagnostic['errorKind'] {
  try {
    if (error instanceof HelperError) {
      if (error.code === 'UNAVAILABLE') return 'unavailable';
      if (error.code === 'STALE_SELECTION') return 'stale-selection';
    }
    if (error instanceof TypeError) return 'type-error';
    if (error instanceof RangeError) return 'range-error';
    return error instanceof Error ? 'host-error' : 'unknown';
  } catch {
    return 'unknown';
  }
}

/** Exact own data fields only: do not invoke accessors, toJSON or native object coercion. */
function diagnosticRecord(
  value: unknown,
  keys: readonly string[],
): Record<string, unknown> | undefined {
  if (!value || typeof value !== 'object') return undefined;
  const prototype: unknown = Object.getPrototypeOf(value);
  if (prototype !== Object.prototype && prototype !== null) return undefined;
  if (Reflect.ownKeys(value).length !== keys.length) return undefined;
  const record: Record<string, unknown> = {};
  for (const key of keys) {
    const descriptor = Object.getOwnPropertyDescriptor(value, key);
    if (!descriptor || !('value' in descriptor) || !descriptor.enumerable) return undefined;
    record[key] = descriptor.value;
  }
  return record;
}

/** Development reporting boundary: copy only this bounded schema, never the error itself. */
export function readWpsPrintDiagnostic(error: unknown): WpsPrintDiagnostic | undefined {
  try {
    if (!error || (typeof error !== 'object' && typeof error !== 'function')) return undefined;
    const descriptor = Object.getOwnPropertyDescriptor(error, 'printDiagnostic');
    if (!descriptor || !('value' in descriptor)) return undefined;
    const record = diagnosticRecord(descriptor.value, [
      'version',
      'stage',
      'property',
      'writeStep',
      'errorKind',
      'before',
      'desired',
      'actual',
    ]);
    if (
      !record ||
      record.version !== 1 ||
      !(printFailureStages as readonly unknown[]).includes(record.stage) ||
      !([...printKeys, 'none'] as readonly unknown[]).includes(record.property) ||
      !(printErrorKinds as readonly unknown[]).includes(record.errorKind) ||
      typeof record.writeStep !== 'number' ||
      !Number.isInteger(record.writeStep) ||
      record.writeStep < 0 ||
      record.writeStep > 6
    )
      return undefined;
    const values = (raw: unknown): PrintDiagnosticValues | undefined => {
      const fields = diagnosticRecord(raw, printKeys);
      if (!fields) return undefined;
      const copy = diagnosticPrintValues((key) => fields[key]);
      return printKeys.every((key) => fields[key] === copy[key]) ? copy : undefined;
    };
    const before = values(record.before);
    const desired = values(record.desired);
    const actual = values(record.actual);
    if (!before || !desired || !actual) return undefined;
    return {
      version: 1,
      stage: record.stage as WpsPrintDiagnostic['stage'],
      property: record.property as WpsPrintDiagnostic['property'],
      writeStep: record.writeStep as PrintWriteStep,
      errorKind: record.errorKind as WpsPrintDiagnostic['errorKind'],
      before,
      desired,
      actual,
    };
  } catch {
    return undefined;
  }
}

function orientationEnum(app: WpsApplication, key: 'xlLandscape' | 'xlPortrait'): number {
  const value = app.Enum?.[key] ?? app.Enum?.XlPageOrientation?.[key];
  if (typeof value !== 'number' || !Number.isFinite(value))
    throw unavailable('当前版本缺少页面方向枚举。');
  return value;
}

function printState(
  setup: WpsPageSetup | undefined,
  reading?: (key: PrintProperty) => void,
): PrintState {
  const read = <Key extends PrintProperty>(key: Key): PrintState[Key] => {
    reading?.(key);
    return setup![key] as PrintState[Key];
  };
  if (
    !setup ||
    typeof read('PrintArea') !== 'string' ||
    typeof read('Orientation') !== 'number' ||
    !Number.isFinite(read('Orientation')) ||
    !(
      read('Zoom') === false ||
      (typeof read('Zoom') === 'number' &&
        Number.isFinite(read('Zoom')) &&
        (read('Zoom') as number) > 0)
    ) ||
    ![read('FitToPagesWide'), read('FitToPagesTall')].every((value, index) => {
      reading?.(index === 0 ? 'FitToPagesWide' : 'FitToPagesTall');
      return (
        value === false || (typeof value === 'number' && Number.isInteger(value) && value >= 0)
      );
    })
  )
    throw unavailable('当前版本无法完整读取页面设置，不能安全写入或恢复。');
  return {
    PrintArea: read('PrintArea'),
    Orientation: read('Orientation'),
    Zoom: read('Zoom'),
    FitToPagesWide: read('FitToPagesWide'),
    FitToPagesTall: read('FitToPagesTall'),
  };
}

export function readWpsPrintSettings(
  app: WpsApplication,
  range: WpsSelection,
): PrintSettingsSnapshot {
  try {
    dimensions(range);
    const sheet = sheetOf(app, range);
    addressOf(range);
    if (typeof sheet.Range !== 'function')
      throw unavailable('当前版本无法取得可核对的固定选区，不能安全设置或恢复打印参数。');
    const state = printState(sheet.PageSetup);
    const landscape = orientationEnum(app, 'xlLandscape');
    const portrait = orientationEnum(app, 'xlPortrait');
    if (landscape === portrait || ![landscape, portrait].includes(state.Orientation))
      throw unavailable();
    return {
      available: true,
      printArea: state.PrintArea,
      orientation: state.Orientation === landscape ? 'landscape' : 'portrait',
      zoom: state.Zoom,
      fitWide: state.FitToPagesWide === false ? 0 : state.FitToPagesWide,
      fitTall: state.FitToPagesTall === false ? 0 : state.FitToPagesTall,
    };
  } catch (error) {
    return {
      available: false,
      reason: error instanceof HelperError ? error.message : 'WPS 页面设置读取失败。',
      printArea: '',
      orientation: '',
      zoom: false,
      fitWide: 0,
      fitTall: 0,
    };
  }
}

function readOptions(expected: SelectionSnapshot): SelectionReadOptions {
  return {
    includeCellTypes: expected.cellTypes !== undefined,
    includeSheetLayout: expected.sheetLayout !== undefined,
    includePrintSettings: expected.printSettings !== undefined,
  };
}

function assertEditable(layout: SheetLayoutSnapshot): void {
  if (layout.merged || layout.protected)
    throw unavailable('合并单元格、受保护工作表或只读工作簿不能由助手修改。');
}

function requireRowHeightPreservation(type: ExtendedActionPlan['type']): void {
  // WrapText may resize rows. Numeric RowHeight and UseStandardHeight cannot
  // establish or restore the original automatic/manual row-height mode.
  if (type === 'sheet.wrap')
    throw unavailable(
      '当前 WPS 的行高模式无法可靠保留与恢复，助手未执行本次自动换行或恢复。请使用 WPS 原生自动换行或撤销，并核对行高。',
    );
}

function layoutProperty(
  type: ExtendedActionPlan['type'],
): 'columnWidths' | 'wrapText' | 'headerBold' {
  if (type === 'sheet.autofit') return 'columnWidths';
  return type === 'sheet.wrap' ? 'wrapText' : 'headerBold';
}

type RowState = { height: number; hidden: boolean };

/** WrapText may resize entire rows, including cells outside the selected columns. */
function readWrapRows(range: WpsSelection): RowState[] {
  const [rows] = dimensions(range);
  const sheet = range.Worksheet;
  if (!sheet?.Range || !Number.isSafeInteger(range.Row) || range.Row! < 1)
    throw unavailable('无法读取逐行行高与隐藏状态，未启用自动换行。');
  return Array.from({ length: rows }, (_, r) => {
    const row = sheet.Range!(`A${range.Row! + r}`);
    const hidden = nativeBoolean(row.EntireRow?.Hidden);
    const height = row.RowHeight;
    if (
      typeof height !== 'number' ||
      !Number.isFinite(height) ||
      height < 0 ||
      (!hidden && height === 0)
    )
      throw unavailable('无法准确读取逐行行高，未启用自动换行。');
    return { height, hidden };
  });
}

type SheetChange = {
  token: string;
  documentId: string;
  sheetInstanceId?: string;
  range: WpsSelection;
  address: string;
  values: CellValue[][];
  before: SheetLayoutSnapshot;
  after: SheetLayoutSnapshot;
} & (
  | { type: 'sheet.autofit' | 'sheet.header' }
  | { type: 'sheet.wrap'; beforeRows: RowState[]; afterRows: RowState[] }
  | { type: 'sheet.print'; setup: WpsPageSetup; beforePrint: PrintState; afterPrint: PrintState }
);

interface TaskHost {
  kind: DocumentKind;
  application(): WpsApplication;
  documentId(app: WpsApplication): string;
  readSelection(options?: SelectionReadOptions): Promise<SelectionSnapshot>;
  invalidateText(): void;
}

export class WpsTasks {
  private readonly changes = new UndoStack<SheetChange>();
  private get change(): SheetChange | undefined {
    return this.changes.current;
  }
  private set change(value: SheetChange | undefined) {
    if (value) this.changes.push(value);
    else this.changes.clear();
  }
  private readonly results = new Map<string, { path: string; file?: string }>();
  constructor(private readonly host: TaskHost) {}

  private backupSource() {
    const app = this.host.application();
    const source = this.host.kind === 'sheet' ? app.ActiveWorkbook : app.ActiveDocument;
    const fs = app.FileSystem;
    const path = source?.FullName && absolutePath(source.FullName);
    if (
      !source ||
      !path ||
      !fs ||
      typeof fs.Exists !== 'function' ||
      ![fs.readAsBinaryString, fs.ReadFileAsArrayBuffer, fs.ReadFile].some(
        (reader) => typeof reader === 'function',
      ) ||
      !/\.(?:docx?|docm|wps|wpt|xlsx?|xlsm|xlsb|et|ett|csv)$/iu.test(path) ||
      path.split('\\').at(-1)?.toLowerCase() !== source.Name.toLowerCase() ||
      (source.Saved !== true && typeof source.SaveCopyAs !== 'function')
    )
      return;
    return { app, source, fs, path };
  }

  get canBackupFile() {
    try {
      return !!this.backupSource();
    } catch {
      return false;
    }
  }

  async captureFileBackup(expected: SelectionSnapshot): Promise<FileBackup> {
    const current = this.backupSource();
    if (!current) throw unavailable('请先在 WPS 保存原稿并重新预览，再备份整份文件。');
    const { source, fs, path } = current;
    const initialName = source.Name;
    const initialState = source.Saved;
    const initialText =
      this.host.kind === 'text' ? current.app.ActiveDocument?.Content?.Text : undefined;
    const verify = () => {
      const app = this.host.application();
      const active = this.host.kind === 'sheet' ? app.ActiveWorkbook : app.ActiveDocument;
      // Saved backups only read the captured absolute path through the captured fs.
      // Native bridges can recreate wrappers; SaveCopyAs still needs a stable connection.
      if (
        initialState !== true &&
        (app !== current.app || active !== source || app.FileSystem !== fs)
      )
        throw new HelperError(
          'STALE_SELECTION',
          '无法确认未保存原稿的备份连接。请先在 WPS 保存原稿，再重新预览并备份整份文件。',
        );
      if (
        !active ||
        active.Name !== initialName ||
        active.Saved !== initialState ||
        (initialText !== undefined && app.ActiveDocument?.Content?.Text !== initialText) ||
        this.host.documentId(app) !== expected.documentId ||
        absolutePath(active.FullName ?? '') !== path
      )
        throw stale();
    };
    verify();
    const suffix = initialName.slice(initialName.lastIndexOf('.'));
    const name = `${initialName.slice(0, -suffix.length)}-操作前备份-${crypto.randomUUID().slice(0, 12)}${suffix}`;
    let target = path;
    if (initialState !== true) {
      const copy = source.SaveCopyAs;
      const destination = absolutePath(`${pathParent(path).replace(/\\$/u, '')}\\${name}`);
      if (!destination || !copy || exists(fs, destination))
        throw unavailable('无法创建唯一的 WPS 备份副本。');
      verify();
      if ((await copy.call(source, destination)) === false)
        throw unavailable('WPS 未能保存操作前副本，请先保存原稿。');
      target = destination;
    }
    verify();
    if (!exists(fs, target)) throw unavailable('未能确认 WPS 备份文件，请检查原稿或备份位置。');
    const data = fileBytes(fs, target);
    verify();
    const bytes = new Uint8Array(data.length);
    for (let i = 0; i < data.length; i++) bytes[i] = data.charCodeAt(i);
    if (/\.(?:docx|docm|xlsx|xlsm|xlsb)$/iu.test(suffix)) {
      const archive = await JSZip.loadAsync(bytes).catch(() => undefined);
      const main =
        this.host.kind === 'text'
          ? 'word/document.xml'
          : /\.xlsb$/iu.test(suffix)
            ? 'xl/workbook.bin'
            : 'xl/workbook.xml';
      if (!archive?.file('[Content_Types].xml') || !archive.file(main))
        throw unavailable('未能读回完整的 WPS 备份，请保存文件后重新预览。');
    }
    verify();
    return { name, bytes };
  }

  clear(): void {
    this.changes.clear();
  }
  retainUndo(tokens: readonly string[]) {
    return this.changes.retain(tokens);
  }
  hasUndoToken(token: string) {
    return this.changes.some((change) => change.token === token);
  }
  dispose(): void {
    this.clear();
    this.results.clear();
  }
  owns(receipt: ChangeReceipt): boolean {
    return receipt.token.startsWith('wps-task:');
  }

  private guidance(message: string, outcome: 'guidance' | 'cancelled' = 'guidance'): ChangeReceipt {
    return { token: `wps-task:${crypto.randomUUID()}`, canUndo: false, outcome, message };
  }

  async apply(plan: ExtendedActionPlan, expected: SelectionSnapshot): Promise<ChangeReceipt> {
    validateExtendedPlan(plan);
    assertSameSelection(expected, await this.host.readSelection(readOptions(expected)));
    const app = this.host.application();
    if (this.host.documentId(app) !== expected.documentId) throw stale();
    if (plan.type === 'document.exportPdf' && plan.mode === 'printCopy') {
      if (this.host.kind !== 'sheet' || expected.kind !== 'sheet')
        return this.guidance('独立打印副本仅支持 WPS 表格；未创建副本或 PDF。');
      return exportPdfPrintCopy(
        {
          application: () => this.host.application(),
          verifySelection: async () => {
            assertSameSelection(expected, await this.host.readSelection(readOptions(expected)));
            if (this.host.documentId(this.host.application()) !== expected.documentId)
              throw stale();
          },
          absolutePath,
          exists,
          directoryExists,
          fileBytes,
        },
        plan,
      );
    }
    if (plan.type === 'document.saveCopy' || plan.type === 'document.exportPdf')
      return this.save(app, plan, expected);
    if (plan.type === 'document.notice') return this.notice(app, plan);
    if (this.host.kind !== 'sheet' || expected.kind !== 'sheet')
      throw unavailable('请在 WPS 表格中操作。');
    return this.sheet(app, plan, expected);
  }

  private fixedRange(app: WpsApplication, expected: SelectionSnapshot): WpsSelection {
    const selection = app.Selection;
    if (!selection) throw stale();
    const sheet = sheetOf(app, selection);
    const address = addressOf(selection);
    if (`${sheet.Name}!${address}` !== expected.targetId || typeof sheet.Range !== 'function')
      throw stale();
    const range = sheet.Range(address);
    checkSheetInstance(expected.sheetInstanceId, app, this.host.application, range);
    const [rows, columns] = dimensions(range);
    if (
      addressOf(range) !== address ||
      sheetOf(app, range).Name !== sheet.Name ||
      !same(readWpsValues(range, rows, columns), expected.values)
    )
      throw stale();
    if (expected.cellTypes) {
      const details = readWpsSheetDetails(range, app, expected.values!);
      if (!same(details.cellTypes, expected.cellTypes) || details.rowScope !== expected.rowScope)
        throw stale();
    }
    if (expected.sheetLayout && !same(readWpsSheetLayout(app, range), expected.sheetLayout))
      throw stale();
    if (expected.printSettings && !same(readWpsPrintSettings(app, range), expected.printSettings))
      throw stale();
    return range;
  }

  // Native reads may redirect a range or change the active window. Check after
  // those reads while a refusal can still leave the previous receipt intact.
  private checkWriteTarget(
    range: WpsSelection,
    documentId: string,
    layout: SheetLayoutSnapshot,
    targetId: string,
    checkSelection: boolean,
    sheetInstanceId?: string,
  ): void {
    const app = this.host.application();
    const book = app.ActiveWorkbook;
    if (!book) throw stale();
    const workbookId = identity(book);
    const { sheetName } = layout;
    const matches = (candidate: WpsSelection | undefined) =>
      !!candidate &&
      `${sheetName}!${addressOf(candidate)}` === targetId &&
      candidate.Areas?.Count === 1 &&
      candidate.Rows?.Count === layout.wrapText.length &&
      candidate.Columns?.Count === layout.columnWidths.length &&
      candidate.Row === layout.firstRow + 1 &&
      candidate.Column === layout.firstColumn + 1 &&
      belongsToReportSheet(candidate, sheetName, workbookId);
    if (
      !matches(range) ||
      (checkSelection && !matches(app.Selection)) ||
      range.Worksheet?.ProtectContents !== false ||
      book.ReadOnly !== false
    )
      throw stale();
    const current = this.host.application();
    checkSheetInstance(sheetInstanceId, current, this.host.application, range);
    const active = current.ActiveSheet;
    if (
      active?.Name !== sheetName ||
      (active.Parent && identity(active.Parent) !== workbookId) ||
      this.host.documentId(current) !== documentId
    )
      throw stale();
  }

  private sheet(
    app: WpsApplication,
    plan: Exclude<
      ExtendedActionPlan,
      { type: 'document.saveCopy' | 'document.exportPdf' } | { type: 'document.notice' }
    >,
    expected: SelectionSnapshot,
  ): ChangeReceipt {
    // A preview without the original opt-in layout cannot authorize a format write.
    if (!expected.sheetLayout) {
      if (plan.type === 'sheet.print')
        return this.guidance(
          '尚未取得完整选区版式快照，未更改打印设置。请在 WPS 页面布局中设置当前选区、横向、宽 1 页和高自动，并打开原生打印预览。',
        );
      throw unavailable('请重新预览以读取原始列宽、换行、表头和保护状态。');
    }
    if (plan.type === 'sheet.print' && !expected.printSettings?.available)
      return this.guidance(
        `${expected.printSettings?.reason ?? '当前版本没有完整页面设置接口。'}未更改打印设置。请在 WPS 中设置打印区域为当前选区、横向、宽 1 页和高自动，再打开原生打印预览。`,
      );
    const range = this.fixedRange(app, expected);
    if (
      expected.values?.some((row) =>
        row.some((value) => typeof value === 'number' && !Number.isFinite(value)),
      )
    )
      throw unavailable('选区包含非有限数值，不能安全修改格式。');
    const before = readWpsSheetLayout(app, range);
    assertEditable(before);
    if (!same(before, expected.sheetLayout)) throw stale();
    requireRowHeightPreservation(plan.type);
    const beforeRows = plan.type === 'sheet.wrap' ? readWrapRows(range) : undefined;
    // A native getter may return a different range or method on the next read.
    // Capture both before checking the active sheet and selection for the last time.
    const fitColumns = plan.type === 'sheet.autofit' ? range.Columns : undefined;
    const autoFit = fitColumns?.AutoFit;
    if (plan.type === 'sheet.autofit') {
      if (typeof autoFit !== 'function') throw unavailable('当前版本没有可用的列宽自适应接口。');
      if (fitColumns?.Count !== before.columnWidths.length) throw stale();
    }
    const setup = plan.type === 'sheet.print' ? range.Worksheet?.PageSetup : undefined;
    const beforePrint = plan.type === 'sheet.print' ? printState(setup) : undefined;
    const desiredPrint: PrintState | undefined = beforePrint
      ? {
          PrintArea: addressOf(range),
          Orientation: orientationEnum(app, 'xlLandscape'),
          Zoom: false,
          FitToPagesWide: 1,
          FitToPagesTall: 0,
        }
      : undefined;
    this.checkWriteTarget(
      range,
      expected.documentId,
      before,
      expected.targetId,
      true,
      expected.sheetInstanceId,
    );
    this.host.invalidateText();
    let after: SheetLayoutSnapshot;
    let afterPrint: PrintState | undefined;
    let afterRows: RowState[] | undefined;
    const printProgress: PrintProgress = { stage: 'write', property: 'none', writeStep: 0 };
    const printStage = (stage: PrintProgress['stage']) => {
      printProgress.stage = stage;
      printProgress.property = 'none';
    };
    try {
      if (plan.type === 'sheet.print')
        this.writePrint(setup!, desiredPrint!, (property, writeStep) => {
          printProgress.property = property;
          printProgress.writeStep = writeStep;
        });
      else if (plan.type === 'sheet.autofit') Reflect.apply(autoFit!, fitColumns, []);
      else this.writeLayout(range, plan.type);
      printStage('layout-readback');
      after = readWpsSheetLayout(app, range);
      if (plan.type === 'sheet.wrap') {
        afterRows = readWrapRows(range);
        if (
          afterRows.some(
            (row, r) =>
              row.hidden !== beforeRows![r]!.hidden ||
              (row.hidden && row.height !== beforeRows![r]!.height),
          )
        )
          throw stale();
      }
      printStage('dimensions-readback');
      const [rows, columns] = dimensions(range);
      printStage('identity-check');
      if (this.host.documentId(app) !== expected.documentId) throw stale();
      printStage('content-readback');
      if (!same(readWpsValues(range, rows, columns), expected.values)) throw stale();
      if (plan.type === 'sheet.print') {
        printStage('print-readback');
        afterPrint = printState(setup, (key) => {
          printProgress.property = key;
        });
        printStage('layout-match');
        if (!same(after, before)) throw stale();
        printStage('print-match');
        if (
          !this.printMatches(afterPrint, desiredPrint!, (key) => {
            printProgress.property = key;
          })
        )
          throw stale();
      } else {
        const key = layoutProperty(plan.type);
        const projected = { ...before, [key]: after[key] };
        if (
          !same(projected, after) ||
          (plan.type === 'sheet.wrap' &&
            after.wrapText.some((row) => row.some((value) => !value))) ||
          (plan.type === 'sheet.header' && after.headerBold.some((value) => !value))
        )
          throw stale();
      }
    } catch (error) {
      this.clear();
      const failure = new HelperError(
        'INVALID_PLAN',
        'WPS 可能已部分修改，但读回核对未通过。请检查原范围并使用 WPS 原生撤销；助手没有可用的恢复凭证。',
      );
      if (plan.type === 'sheet.print')
        Object.assign(failure, {
          printDiagnostic: {
            version: 1,
            ...printProgress,
            errorKind: printErrorKind(error),
            before: diagnosticPrintValues((key) => beforePrint![key]),
            desired: diagnosticPrintValues((key) => desiredPrint![key]),
            actual: diagnosticPrintValues((key) => setup?.[key]),
          } satisfies WpsPrintDiagnostic,
        });
      throw failure;
    }
    const token = `wps-task:${crypto.randomUUID()}`;
    const base = {
      token,
      documentId: expected.documentId,
      sheetInstanceId: expected.sheetInstanceId,
      range,
      address: addressOf(range),
      values: expected.values!.map((row) => [...row]),
      before,
      after,
    };
    this.change =
      plan.type === 'sheet.print'
        ? {
            ...base,
            type: plan.type,
            setup: setup!,
            beforePrint: beforePrint!,
            afterPrint: afterPrint!,
          }
        : plan.type === 'sheet.wrap'
          ? { ...base, type: plan.type, beforeRows: beforeRows!, afterRows: afterRows! }
          : { ...base, type: plan.type };
    const messages = {
      'sheet.autofit': '已对选区所涉及的整列自适应列宽，可恢复各列原宽度。',
      'sheet.wrap':
        '已对选区启用自动换行，可恢复各格原换行属性及可见行原行高。隐藏行保持隐藏且不写入行高；隐藏行内部高度请在 WPS 原生界面检查。',
      'sheet.header': '已加粗选区首行，可逐格恢复原粗细。',
      'sheet.print':
        '已设置当前选区为打印区域、横向、宽 1 页和高自动。请按 Ctrl+P 打开原生打印预览，核对纸张、分页和缩放。放大后对照原表，检查长文字的末字是否完整。助手没有打印或测算页数。',
    };
    return { token, canUndo: true, outcome: 'completed', message: messages[plan.type] };
  }

  private writeLayout(range: WpsSelection, type: 'sheet.wrap' | 'sheet.header'): void {
    const [rows, columns] = dimensions(range);
    for (let r = 1; r <= (type === 'sheet.wrap' ? rows : 1); r++)
      for (let c = 1; c <= columns; c++) {
        const cell = cellAt(range, r, c);
        if (type === 'sheet.wrap') cell.WrapText = true;
        else cell.Font!.Bold = -1;
      }
  }

  /** Restore only cells/columns actually changed by this receipt, preserving independent edits. */
  private layoutRestoration(
    change: SheetChange,
    current: SheetLayoutSnapshot,
  ): SheetLayoutSnapshot {
    const result = structuredClone(current);
    if (change.type === 'sheet.print') return result;
    const property = layoutProperty(change.type);
    const restore = (before: unknown, after: unknown, actual: unknown) => {
      if (same(before, after)) return actual;
      if (!same(after, actual))
        throw new HelperError('STALE_SELECTION', '要恢复的格式后来又被修改，不能覆盖新的修改。');
      return before;
    };
    if (property === 'wrapText') {
      result.wrapText = current.wrapText.map((row, r) =>
        row.map(
          (value, c) =>
            restore(change.before.wrapText[r]![c], change.after.wrapText[r]![c], value) as boolean,
        ),
      );
    } else if (property === 'columnWidths') {
      result.columnWidths = current.columnWidths.map(
        (value, c) =>
          restore(change.before.columnWidths[c], change.after.columnWidths[c], value) as number,
      );
    } else {
      result.headerBold = current.headerBold.map(
        (value, c) =>
          restore(change.before.headerBold[c], change.after.headerBold[c], value) as boolean,
      );
    }
    return result;
  }

  private restoreLayout(
    range: WpsSelection,
    type: 'sheet.autofit' | 'sheet.wrap' | 'sheet.header',
    current: SheetLayoutSnapshot,
    desired: SheetLayoutSnapshot,
  ): void {
    const [rows, columns] = dimensions(range);
    for (let r = 0; r < (type === 'sheet.wrap' ? rows : 1); r++)
      for (let c = 0; c < columns; c++) {
        const cell = cellAt(range, r + 1, c + 1);
        if (type === 'sheet.autofit' && current.columnWidths[c] !== desired.columnWidths[c])
          cell.ColumnWidth = desired.columnWidths[c]!;
        else if (type === 'sheet.wrap' && current.wrapText[r]![c] !== desired.wrapText[r]![c])
          cell.WrapText = desired.wrapText[r]![c]!;
        else if (type === 'sheet.header' && current.headerBold[c] !== desired.headerBold[c])
          cell.Font!.Bold = desired.headerBold[c] ? -1 : 0;
      }
  }

  private writePrint(
    setup: WpsPageSetup,
    values: PrintState,
    writing?: (key: PrintProperty, step: Exclude<PrintWriteStep, 0>) => void,
    keys: readonly PrintProperty[] = printKeys,
  ): void {
    if (keys.includes('PrintArea')) {
      writing?.('PrintArea', 1);
      setup.PrintArea = values.PrintArea;
    }
    if (keys.includes('Orientation')) {
      writing?.('Orientation', 2);
      setup.Orientation = values.Orientation;
    }
    const fit = keys.includes('FitToPagesWide') || keys.includes('FitToPagesTall');
    // Zoom=false must precede fit values. Do not repeat it after the final height:
    // desktop bridges can coerce false page counts or reset a linked fit property.
    if (fit || (keys.includes('Zoom') && values.Zoom === false)) {
      writing?.('Zoom', 3);
      setup.Zoom = false;
    }
    if (fit) {
      writing?.('FitToPagesWide', 4);
      setup.FitToPagesWide = values.FitToPagesWide === false ? 0 : values.FitToPagesWide;
      writing?.('FitToPagesTall', 5);
      setup.FitToPagesTall = values.FitToPagesTall === false ? 0 : values.FitToPagesTall;
    }
    if ((fit || keys.includes('Zoom')) && values.Zoom !== false) {
      writing?.('Zoom', 6);
      setup.Zoom = values.Zoom;
    }
  }

  private printPropertyMatches<Key extends PrintProperty>(
    key: Key,
    actual: PrintState[Key],
    expected: PrintState[Key],
  ): boolean {
    return key === 'FitToPagesTall' || key === 'FitToPagesWide'
      ? (actual === false ? 0 : actual) === (expected === false ? 0 : expected)
      : actual === expected;
  }

  private printMatches(
    actual: PrintState,
    expected: PrintState,
    checking?: (key: PrintProperty) => void,
  ): boolean {
    return printKeys.every((key) => {
      checking?.(key);
      return this.printPropertyMatches(key, actual[key], expected[key]);
    });
  }

  async undo(receipt: ChangeReceipt): Promise<void> {
    const change = this.change;
    if (!change || change.token !== receipt.token)
      throw new HelperError('EXPIRED_TASK', '这次修改已无法从助手恢复。');
    const app = this.host.application();
    if (this.host.documentId(app) !== change.documentId) throw stale();
    // The stored native Range remains tied to the original cells after selection moves.
    const sheet = change.range.Worksheet;
    if (
      !sheet ||
      !sheet.Parent ||
      !app.ActiveWorkbook ||
      identity(sheet.Parent) !== identity(app.ActiveWorkbook)
    )
      throw stale();
    // Reading another sheet's fixed range must not activate or redirect the user's selection.
    if (app.ActiveSheet?.Name !== sheet.Name)
      throw new HelperError('STALE_SELECTION', '请回到原工作表后再恢复。');
    checkSheetInstance(change.sheetInstanceId, app, this.host.application, change.range);
    const current = readWpsSheetLayout(app, change.range);
    assertEditable(current);
    const [rows, columns] = dimensions(change.range);
    if (
      addressOf(change.range) !== change.address ||
      !same(readWpsValues(change.range, rows, columns), change.values) ||
      !same(
        [current.firstRow, current.firstColumn, current.sheetName],
        [change.after.firstRow, change.after.firstColumn, change.after.sheetName],
      )
    )
      throw stale();
    // Retained wrap receipts also lack a trustworthy row-height mode snapshot.
    // Refuse before restoring any property and keep the receipt available.
    requireRowHeightPreservation(change.type);
    let desiredPrint: PrintState | undefined;
    let printRestoreKeys: (typeof printKeys)[number][] = [];
    const projected = this.layoutRestoration(change, current);
    if (change.type === 'sheet.wrap' && !same(readWrapRows(change.range), change.afterRows))
      throw new HelperError(
        'STALE_SELECTION',
        '原范围的行高或隐藏状态后来又被修改，不能覆盖新的修改。',
      );
    if (change.type === 'sheet.print') {
      const currentPrint = printState(change.setup);
      desiredPrint = { ...currentPrint };
      printRestoreKeys = printKeys.filter(
        (key) => !this.printPropertyMatches(key, change.beforePrint[key], change.afterPrint[key]),
      );
      for (const key of printRestoreKeys) {
        if (!this.printPropertyMatches(key, currentPrint[key], change.afterPrint[key]))
          throw new HelperError(
            'STALE_SELECTION',
            '要恢复的打印属性后来又被修改，不能覆盖新设置。',
          );
      }
      desiredPrint = {
        ...currentPrint,
        ...Object.fromEntries(printRestoreKeys.map((key) => [key, change.beforePrint[key]])),
      };
    }
    this.checkWriteTarget(
      change.range,
      change.documentId,
      change.after,
      `${change.after.sheetName}!${change.address}`,
      false,
      change.sheetInstanceId,
    );
    try {
      if (change.type === 'sheet.print') {
        // Linked scaling setters need the companion fit value reasserted; desiredPrint
        // already preserves later edits to properties this receipt did not change.
        this.writePrint(change.setup, desiredPrint!, undefined, printRestoreKeys);
      } else this.restoreLayout(change.range, change.type, current, projected);
      if (change.type === 'sheet.wrap') {
        // A WrapText restore can resize a row again. Restore visible heights last;
        // assigning a hidden row's height may unhide it, so never write that property.
        const actualRows = readWrapRows(change.range);
        for (let r = 0; r < actualRows.length; r++) {
          const before = change.beforeRows[r]!;
          if (actualRows[r]!.hidden !== before.hidden) throw stale();
          if (!before.hidden && actualRows[r]!.height !== before.height)
            sheet.Range!(`A${change.range.Row! + r}`).RowHeight = before.height;
        }
        if (!same(readWrapRows(change.range), change.beforeRows)) throw stale();
      }
      const after = readWpsSheetLayout(app, change.range);
      if (
        !same(after, projected) ||
        !same(readWpsValues(change.range, rows, columns), change.values) ||
        (change.type === 'sheet.print' &&
          !this.printMatches(printState(change.setup), desiredPrint!))
      )
        throw stale();
    } catch {
      this.clear();
      throw new HelperError(
        'INVALID_PLAN',
        '恢复可能只完成了一部分，请查看原范围并使用 WPS 原生撤销。',
      );
    }
    this.changes.pop();
  }

  private async save(
    app: WpsApplication,
    plan: Extract<ExtendedActionPlan, { type: 'document.saveCopy' | 'document.exportPdf' }>,
    expected: SelectionSnapshot,
  ): Promise<ChangeReceipt> {
    const label = plan.type === 'document.exportPdf' ? '导出 PDF' : '保存副本';
    const scope = plan.type === 'document.exportPdf' ? (plan.scope ?? 'document') : 'document';
    const scopeLabel =
      scope === 'selection'
        ? '仅当前选区'
        : scope === 'activeSheet'
          ? '仅当前工作表（忽略原打印区域）'
          : this.host.kind === 'sheet'
            ? '整个工作簿（所有工作表）'
            : '整份文档';
    const next =
      plan.type === 'document.exportPdf'
        ? '在 WPS 的“输出为 PDF”中选择此位置并确认导出'
        : '在 WPS 的“另存为／保存副本”中选择此位置并确认保存';
    const pdf = plan.type === 'document.exportPdf';
    const verifyLayout =
      this.host.kind === 'sheet'
        ? '请逐页核对分页、表头、正文和末行。页数相同也可能缺字。'
        : scope === 'selection'
          ? 'WPS 单独导出选区时可能替换字体或改变字号。请打开 PDF，对照原文核对选区首尾、字体、字号和换行。'
          : '请打开 PDF 核对版式与分页。';
    const hint = `请${next}，文件名使用“${plan.fileName}”${plan.folder ? `，文件夹为“${plan.folder}”` : ''}${pdf ? `，范围选择“${scopeLabel}”` : ''}。${pdf ? verifyLayout : '完成后核对实际文件。'}助手尚未${label}，不会覆盖原件。`;
    // A second ActiveWorkbook read can pick up a different window. Validate
    // the same workbook that will receive the native export call.
    const workbook = this.host.kind === 'sheet' ? app.ActiveWorkbook : undefined;
    const pdfWorkbook = pdf ? workbook : undefined;
    const source = this.host.kind === 'sheet' ? workbook : app.ActiveDocument;
    const fs = app.FileSystem;
    let sheetScope: string[] | undefined;
    let sheetExporter: WpsSheetPdfSource | undefined;
    let writerSelection: WpsWriterPdfSelection | undefined;
    if (pdf && scope === 'activeSheet' && this.host.kind !== 'sheet')
      return this.guidance('当前工作表范围仅适用于表格；助手未导出或保存。');
    if (pdf && scope === 'selection' && this.host.kind === 'text') {
      writerSelection = app.Selection as WpsWriterPdfSelection | undefined;
      if (!expected.text?.trim() || typeof writerSelection?.ExportAsFixedFormat !== 'function')
        return this.guidance(`当前宿主没有可靠的文字选区导出接口。${hint}`);
      try {
        if (!source) throw unavailable('无法确认原稿。');
        assertPdfTextBody(app, writerSelection, expected, identity(source));
      } catch {
        return this.guidance(`选区 PDF 仅支持可确认的正文区域；当前文字区域无法可靠核对。${hint}`);
      }
    }
    if (pdf && this.host.kind === 'sheet') {
      try {
        if (!pdfWorkbook) throw unavailable('无法取得当前工作簿。');
        if (scope === 'document') {
          sheetScope = pdfSheetScope(app, pdfWorkbook);
          sheetExporter = pdfWorkbook;
        } else {
          const range = this.fixedRange(app, expected);
          assertSinglePdfSheet(app, pdfWorkbook, sheetOf(app, range));
          sheetExporter =
            scope === 'selection'
              ? (range as WpsSelection & WpsSheetPdfSource)
              : sheetOf(app, range);
        }
        if (typeof sheetExporter?.ExportAsFixedFormat !== 'function')
          throw unavailable('当前宿主没有所选范围的 PDF 导出接口。');
        if (typeof fs?.readdirSync !== 'function') throw unavailable('无法可靠核对目标文件夹。');
      } catch (error) {
        const reason = error instanceof HelperError ? error.message : 'WPS 工作表目录读取失败。';
        return this.guidance(
          `${reason}无法可靠确认 PDF 范围为${scopeLabel}，助手未自动导出或保存。${scope === 'document' ? '请在 WPS“输出为 PDF”中核对所有工作表（包括隐藏工作表）均纳入导出，并检查各表打印区域没有遗漏内容，确认完整预览后再导出。' : ''}${hint}`,
        );
      }
    }
    if (
      !source ||
      !fs ||
      typeof fs.Exists !== 'function' ||
      (typeof fs.readAsBinaryString !== 'function' &&
        typeof (fs as WpsBinaryFileSystem).ReadFileAsArrayBuffer !== 'function' &&
        typeof fs.ReadFile !== 'function')
    )
      return this.guidance(hint);
    const sourceId = identity(source);
    // Range(address) may return a fresh handle. The export call still uses the
    // handle captured before the dialog, so verify both against the preview.
    const checkSheetExport = (currentApp: WpsApplication) => {
      const current = this.fixedRange(currentApp, expected);
      const sheet = sheetOf(currentApp, current);
      const actual =
        scope === 'selection'
          ? sheetOf(currentApp, sheetExporter as WpsSelection)
          : (sheetExporter as WpsWorksheet);
      if (actual.Name !== sheet.Name || !actual.Parent || identity(actual.Parent) !== sourceId)
        throw stale();
      if (scope === 'selection') {
        const range = sheetExporter as WpsSelection;
        const [rows, columns] = dimensions(current);
        if (
          !belongsToReportSheet(range, sheet.Name, sourceId) ||
          range.Areas?.Count !== 1 ||
          range.Rows?.Count !== rows ||
          range.Columns?.Count !== columns ||
          range.Row !== current.Row ||
          range.Column !== current.Column ||
          `${sheet.Name}!${addressOf(range)}` !== expected.targetId ||
          !same(readWpsValues(range, rows, columns), expected.values)
        )
          throw stale();
        checkSheetInstance(expected.sheetInstanceId, currentApp, this.host.application, range);
      }
      assertSinglePdfSheet(currentApp, pdfWorkbook!, actual);
    };
    // Public fields and shared method references cannot prove a fresh native alias.
    // Stable-reference mode only: the exact authorized source and connection must
    // remain current; no identity/owner/lifetime provider is inferred here.
    const unverifiedConnection = () => {
      if (this.host.application() !== app) return '应用';
      if (app.FileSystem !== fs) return '文件系统';
      if (this.host.kind === 'sheet') return app.ActiveWorkbook === source ? undefined : '工作簿';
      return app.ActiveDocument === source ? undefined : '文档';
    };
    const assertConnection = (stage: string) => {
      const connection = unverifiedConnection();
      if (!connection) return;
      const manual = pdf
        ? `在 WPS“输出为 PDF”中核对范围为“${scopeLabel}”，另选新文件名导出。${verifyLayout}`
        : '在 WPS“另存为／保存副本”中用新文件名保存，再打开副本核对内容。';
      throw new HelperError(
        'STALE_SELECTION',
        `${stage}，无法确认${connection}连接是否稳定。助手未${label}。请先核对当前原稿。若反复出现此提示，请${manual}`,
      );
    };
    const assertSourceIdentity = (currentApp: WpsApplication) => {
      if (this.host.documentId(currentApp) !== expected.documentId || identity(source) !== sourceId)
        throw new HelperError(
          'STALE_SELECTION',
          `当前窗口或原稿标识与预览时不一致。助手未${label}。请回到原文件，核对选区后重新预览。`,
        );
    };
    const extension = /\.[^.]+$/u.exec(source.Name)?.[0]?.toLowerCase();
    if (
      !pdf &&
      (!extension ||
        !/\.(xlsx?|xlsm|xlsb|xltx|xltm|et|ett|csv|docx?|docm|dotx|dotm|wps|wpt)$/iu.test(
          extension,
        ) ||
        !plan.fileName.toLowerCase().endsWith(extension))
    )
      return this.guidance(`保存副本必须保留原文件格式及扩展名，助手未保存。${hint}`);
    const pdfEnum = pdfWorkbook
      ? (app.Enum?.xlTypePDF ?? app.Enum?.XlFixedFormatType?.xlTypePDF)
      : (app.Enum?.wdExportFormatPDF ?? app.Enum?.WdExportFormat?.wdExportFormatPDF);
    if (
      pdf
        ? (!sheetExporter &&
            !writerSelection &&
            typeof source.ExportAsFixedFormat !== 'function') ||
          !Number.isSafeInteger(pdfEnum)
        : this.host.kind === 'sheet'
          ? typeof workbook?.SaveCopyAs !== 'function'
          : typeof fs.copyFileSync !== 'function' ||
            app.ActiveDocument?.Saved !== true ||
            !app.ActiveDocument.FullName
    )
      return this.guidance(
        `${!pdf && this.host.kind === 'text' ? '文字副本仅支持已保存且没有未保存改动的磁盘原稿。' : ''}${hint}`,
      );
    let target = plan.folder
      ? absolutePath(`${plan.folder.replace(/[\\/]+$/u, '')}\\${plan.fileName}`)
      : undefined;
    if (plan.folder && !target)
      return this.guidance(`目标必须是明确的 Windows 绝对路径，助手未保存。${hint}`);
    let attempted = false;
    try {
      assertConnection('核对保存位置前');
      if (!target) {
        const kind =
          app.Enum?.msoFileDialogSaveAs ?? app.Enum?.MsoFileDialogType?.msoFileDialogSaveAs;
        if (typeof app.FileDialog !== 'function' || typeof kind !== 'number')
          return this.guidance(hint);
        const dialog = app.FileDialog(kind);
        if (
          typeof dialog?.Show !== 'function' ||
          !('InitialFileName' in dialog) ||
          !('Title' in dialog) ||
          !('ButtonName' in dialog)
        )
          return this.guidance(hint);
        dialog.InitialFileName = plan.fileName;
        dialog.Title = `${label}：选择新文件位置，已有文件不会覆盖`;
        dialog.ButtonName = '选择位置';
        const result = dialog.Show();
        if (result === 0)
          return this.guidance(`已取消${label}；助手未保存或导出文件。`, 'cancelled');
        if (
          result !== -1 ||
          dialog.SelectedItems?.Count !== 1 ||
          typeof dialog.SelectedItems.Item !== 'function'
        )
          return this.guidance(hint);
        const selected = dialog.SelectedItems.Item(1);
        if (typeof selected !== 'string') return this.guidance(hint);
        target = absolutePath(selected);
        if (
          !target ||
          target.slice(target.lastIndexOf('\\') + 1).toLowerCase() !== plan.fileName.toLowerCase()
        )
          return this.guidance(
            `路径或文件名与预览不一致，请重新填写文件名后预览。助手未保存。${hint}`,
          );
      }
      assertSameSelection(expected, await this.host.readSelection(readOptions(expected)));
      assertSourceIdentity(this.host.application());
      const sourcePath = source.FullName ? absolutePath(source.FullName) : undefined;
      if (sourcePath?.toLowerCase() === target.toLowerCase())
        throw new HelperError('INVALID_PLAN', '目标与原文件相同，请更换文件名；原文件没有被覆盖。');
      if (pdfWorkbook ? !directoryExists(fs, pathParent(target)) : !exists(fs, pathParent(target)))
        return this.guidance(`目标文件夹不存在或无法可靠确认为目录，助手未保存。${hint}`);
      if (exists(fs, target))
        throw new HelperError('INVALID_PLAN', '目标已存在，请更换新文件名；助手不会覆盖已有文件。');
      let originalBytes: string | undefined;
      const sourceDocument = this.host.kind === 'text' ? app.ActiveDocument : undefined;
      let originalText: string | undefined;
      if (!pdf && this.host.kind === 'text') {
        if (
          !sourcePath ||
          !exists(fs, sourcePath) ||
          sourceDocument?.Saved !== true ||
          typeof sourceDocument.Content?.Text !== 'string'
        )
          return this.guidance(hint);
        originalText = sourceDocument.Content.Text;
        originalBytes = fileBytes(fs, sourcePath);
      }
      if (pdf && scope !== 'document')
        assertSameSelection(expected, await this.host.readSelection(readOptions(expected)));
      let createFile: () => unknown;
      // Official desktop signature: ignore every print area; omit page bounds and
      // disable opening. Whole-book scope is authorized only by the Sheets checks.
      // https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/et/Workbook/member/ExportAsFixedFormat
      if (sheetExporter) {
        const receiver = sheetExporter;
        const method = receiver.ExportAsFixedFormat;
        if (typeof method !== 'function') throw unavailable();
        createFile = () =>
          Reflect.apply(method, receiver, [
            pdfEnum!,
            target,
            undefined,
            undefined,
            true,
            undefined,
            undefined,
            false,
          ]);
      }
      // ExportCurrentPage=false is essential: true would include unselected text.
      // Official WPS desktop Selection.ExportAsFixedFormat signature.
      else if (writerSelection) {
        const receiver = writerSelection;
        const method = receiver.ExportAsFixedFormat;
        if (typeof method !== 'function') throw unavailable();
        createFile = () =>
          Reflect.apply(method, receiver, [target, pdfEnum!, false, undefined, false]);
      } else if (pdf) {
        const receiver = source as WpsDocument;
        const method = receiver.ExportAsFixedFormat;
        if (typeof method !== 'function') throw unavailable();
        createFile = () => Reflect.apply(method, receiver, [target, pdfEnum!, false]);
      } else if (this.host.kind === 'sheet') {
        const receiver = source as WpsWorkbook;
        const method = receiver.SaveCopyAs;
        if (typeof method !== 'function') throw unavailable();
        createFile = () => Reflect.apply(method, receiver, [target]);
      } else {
        const receiver = fs;
        const method = receiver.copyFileSync;
        if (typeof method !== 'function') throw unavailable();
        createFile = () => Reflect.apply(method, receiver, [sourcePath!, target]);
      }
      // Selection reads may yield and native method lookups may re-enter the host.
      // Recheck the destination after both, then validate the captured source.
      if (exists(fs, target))
        throw new HelperError('INVALID_PLAN', '目标刚刚被创建，请更换文件名。');
      assertConnection('复查目标文件时');
      assertSourceIdentity(app);
      if (sheetScope && !same(pdfSheetScope(app, pdfWorkbook!), sheetScope))
        return this.guidance(`所有工作表的目录或可见状态发生变化，助手未导出，请重新预览。${hint}`);
      if (pdf && scope !== 'document') {
        if (this.host.kind === 'sheet') {
          checkSheetExport(app);
        } else {
          assertPdfTextBody(app, writerSelection, expected, sourceId);
          assertPdfTextBody(app, app.Selection, expected, sourceId);
        }
      }
      if (
        originalText !== undefined &&
        (sourceDocument?.Saved !== true || sourceDocument.Content?.Text !== originalText)
      )
        throw stale();
      assertConnection('写入前');
      attempted = true;
      await createFile();
      if (!exists(fs, target))
        return this.guidance(
          `已请求${label}，但目标文件尚不能确认存在；请核对实际文件，不要视为完成。`,
        );
      const bytes = fileBytes(fs, target);
      if (
        (pdf && (!bytes.startsWith('%PDF-') || !/%%EOF\s*$/u.test(bytes.slice(-2048)))) ||
        (originalBytes !== undefined && bytes !== originalBytes) ||
        (!pdf &&
          originalBytes === undefined &&
          /\.(xlsx|xlsm|xlsb|xltx|xltm)$/iu.test(target) &&
          !bytes.startsWith('PK\u0003\u0004')) ||
        (!pdf &&
          originalBytes === undefined &&
          /\.xls$/iu.test(target) &&
          !bytes.startsWith('\u00d0\u00cf\u0011\u00e0\u00a1\u00b1\u001a\u00e1'))
      )
        return this.guidance(
          `已请求${label}，但文件内容核验未通过。可能留下未完成文件，请在 WPS 检查；助手不报告保存成功。`,
        );
      const inspection = pdfWorkbook && wpsSheetPdfClipWarning(bytes);
      const clipWarning = inspection && (await inspection);
      if (inspection && (unverifiedConnection() || fileBytes(fs, target) !== bytes))
        return this.guidance(
          `核对期间原稿连接或 PDF 已改变，请核对原稿和“${target}”。助手不报告完成。`,
        );
      if (
        unverifiedConnection() ||
        identity(source) !== sourceId ||
        this.host.documentId(this.host.application()) !== expected.documentId ||
        (sheetScope && !same(pdfSheetScope(this.host.application(), pdfWorkbook!), sheetScope)) ||
        (originalText !== undefined &&
          (sourceDocument?.Saved !== true ||
            sourceDocument.Content?.Text !== originalText ||
            fileBytes(fs, sourcePath!) !== originalBytes))
      )
        return this.guidance(
          `输出文件已出现，但原稿状态发生变化，请核对原稿和目标文件；助手不报告完成。`,
        );
      const actions: NonNullable<ChangeReceipt['actions']> = [];
      if (pdf && scope !== 'document') {
        try {
          assertSameSelection(expected, await this.host.readSelection(readOptions(expected)));
          const currentApp = this.host.application();
          if (this.host.kind === 'sheet') checkSheetExport(currentApp);
          else {
            assertPdfTextBody(currentApp, writerSelection, expected, sourceId);
            assertPdfTextBody(currentApp, currentApp.Selection, expected, sourceId);
          }
        } catch {
          return this.guidance(
            `输出文件已出现，但选区、文字区域、工作表分组或内容在导出期间发生变化或无法核对。请核对“${target}”及原稿，不要直接重复导出；助手不报告完成。`,
          );
        }
      }
      if (unverifiedConnection())
        return this.guidance(
          '输出文件已出现，但原稿或文件系统连接发生变化，请核对原稿和目标文件；助手不报告完成。',
        );
      if (clipWarning)
        return this.guidance(`已生成“${target}”。${clipWarning}${verifyLayout}助手不报告完成。`);
      // Retain at most one verified output's bytes, rather than accumulating large file buffers.
      this.results.clear();
      if (typeof app.OAAssist?.ShellExecute === 'function') {
        const open = `wps-result:${crypto.randomUUID()}`;
        this.results.set(open, { path: target, file: bytes });
        actions.push({ id: open, label: '打开结果' });
        if (directoryExists(fs, pathParent(target))) {
          const folder = `wps-result:${crypto.randomUUID()}`;
          this.results.set(folder, { path: pathParent(target) });
          actions.push({ id: folder, label: '打开文件夹' });
        }
      }
      return {
        token: `wps-task:${crypto.randomUUID()}`,
        canUndo: false,
        outcome: 'completed',
        location: target,
        message: `已${label}到“${target}”，${pdf ? '已核对 PDF 文件头和结束标记' : '并按字节读回核验'}。原稿名称与路径未改变。${sheetScope ? '已导出整个工作簿（所有工作表，含图表表），忽略各表打印区域。' : pdf ? `已导出${scopeLabel}。` : ''}${pdf ? verifyLayout : ''}`,
        ...(actions.length ? { actions } : {}),
      };
    } catch (error) {
      if (error instanceof HelperError && ['STALE_SELECTION', 'INVALID_PLAN'].includes(error.code))
        throw error;
      const reason =
        error instanceof HelperError ? error.message : 'WPS 原生接口没有完成可靠返回。';
      return this.guidance(
        attempted
          ? `已请求${label}，但未通过可靠核验：${reason}目标位置可能已生成文件，请人工检查；助手不报告完成。`
          : `${reason}${hint}`,
      );
    }
  }

  async openResult(actionId: string): Promise<void> {
    const result = this.results.get(actionId);
    if (!result) throw new HelperError('EXPIRED_TASK', '结果操作已失效，请重新保存并核验。');
    const app = this.host.application();
    const fs = app.FileSystem;
    if (
      !fs ||
      typeof app.OAAssist?.ShellExecute !== 'function' ||
      !absolutePath(result.path) ||
      !exists(fs, result.path)
    )
      throw unavailable('结果路径当前不可用，请从 WPS 原生界面打开。');
    if (result.file !== undefined && fileBytes(fs, result.path) !== result.file)
      throw new HelperError('STALE_SELECTION', '输出文件在保存后被修改，请自行核对。');
    if (result.file === undefined && !directoryExists(fs, result.path))
      throw unavailable('结果文件夹当前无法确认为目录，未调用打开操作。');
    // Only an adapter-owned path reaches this API; never execute caller-supplied paths or commands.
    await app.OAAssist.ShellExecute(result.path, '');
  }

  private notice(
    app: WpsApplication,
    plan: Extract<ExtendedActionPlan, { type: 'document.notice' }>,
  ): ChangeReceipt {
    if (this.host.kind !== 'text') throw unavailable('请在 WPS 文字中新建通知。');
    const content = noticeText(plan.fields).replace(/\r\n?/gu, '\n');
    const source = app.ActiveDocument;
    const documents = app.Documents;
    if (
      !source ||
      !source.Content ||
      typeof source.Content.Text !== 'string' ||
      typeof documents?.Add !== 'function'
    )
      return this.guidance(
        `当前版本无法核对新建文档接口。请在 WPS 文字新建空白文档后复制以下完整通知，原件未修改。\n\n${content}`,
      );
    const original = source.Content.Text;
    const sourceId = identity(source);
    const text = content.replace(/\n/gu, '\r');
    try {
      const target = documents.Add();
      if (
        !target ||
        target === source ||
        identity(target) === sourceId ||
        !target.Content ||
        !target.Content.Document ||
        identity(target.Content.Document) !== identity(target) ||
        typeof target.Content.Text !== 'string' ||
        !/^[\r\n]*$/u.test(target.Content.Text) ||
        target.ReadOnly !== false ||
        target.ProtectionType !== -1 ||
        !app.ActiveDocument ||
        identity(app.ActiveDocument) !== identity(target) ||
        identity(source) !== sourceId ||
        source.Content.Text !== original
      )
        throw unavailable();
      target.Content.Text = text;
      const normalized = target.Content.Text.replace(/\r\n?/gu, '\n').replace(/\n$/u, '');
      if (
        normalized !== text.replace(/\r/gu, '\n') ||
        identity(source) !== sourceId ||
        source.Content.Text !== original
      )
        throw unavailable();
      return {
        token: `wps-task:${crypto.randomUUID()}`,
        canUndo: false,
        outcome: 'completed',
        message: `已在新的未保存文档“${target.Name}”中生成通知。请检查后另存；原文档未修改。`,
      };
    } catch {
      throw new HelperError(
        'INVALID_PLAN',
        '新通知文档生成未通过核对。请查看可能已创建的未保存文档；助手没有保存文件或自动关闭文档。',
      );
    }
  }

  async locate(expected: SelectionSnapshot, row: number, column: number): Promise<void> {
    if (
      this.host.kind !== 'sheet' ||
      expected.kind !== 'sheet' ||
      !Number.isInteger(row) ||
      !Number.isInteger(column) ||
      row < 0 ||
      column < 0 ||
      !expected.values?.[row] ||
      column >= expected.values[row]!.length
    )
      throw new HelperError('INVALID_PLAN', '定位坐标超出原检查范围。');
    const app = this.host.application();
    if (this.host.documentId(app) !== expected.documentId) throw stale();
    const sheet = app.ActiveSheet;
    // Recover by the original sheet name/address; do not depend on the current selection.
    const sheetName = sheet?.Name;
    const address = expected.targetLabel;
    if (
      !sheet ||
      !sheetName ||
      typeof sheet.Range !== 'function' ||
      !isRangeAddress(address) ||
      expected.targetId !== `${sheetName}!${address}`
    )
      throw stale();
    checkSheetInstance(expected.sheetInstanceId, app, this.host.application);
    const range = sheet.Range(address);
    checkSheetInstance(expected.sheetInstanceId, app, this.host.application, range);
    const [rows, columns] = dimensions(range);
    const firstRow = range.Row;
    const firstColumn = range.Column;
    if (
      !Number.isSafeInteger(firstRow) ||
      !firstRow ||
      firstRow < 1 ||
      !Number.isSafeInteger(firstColumn) ||
      !firstColumn ||
      firstColumn < 1
    )
      throw unavailable('无法读取原检查范围的行列位置，未进行定位。');
    const source = sheetOf(app, range);
    const workbookId = identity(source.Parent!);
    if (
      addressOf(range) !== address ||
      source.Name !== sheetName ||
      !same(readWpsValues(range, rows, columns), expected.values)
    )
      throw stale();
    if (expected.cellTypes) {
      const details = readWpsSheetDetails(range, app, expected.values);
      if (!same(details.cellTypes, expected.cellTypes) || details.rowScope !== expected.rowScope)
        throw stale();
    }
    if (expected.sheetLayout && !same(readWpsSheetLayout(app, range), expected.sheetLayout))
      throw stale();
    if (expected.printSettings && !same(readWpsPrintSettings(app, range), expected.printSettings))
      throw stale();
    const targetRow = firstRow + row;
    const targetColumn = firstColumn + column;
    const target = cellAt(range, row + 1, column + 1);
    if (typeof target.Select !== 'function')
      throw unavailable('当前 WPS 版本没有可核对的单元格定位接口。');
    // A native range can move while the per-cell probes run, even if its values
    // do not change. Recheck the source after resolving the target as well.
    if (
      addressOf(range) !== address ||
      range.Row !== firstRow ||
      range.Column !== firstColumn ||
      range.Rows?.Count !== rows ||
      range.Columns?.Count !== columns ||
      range.Areas?.Count !== 1 ||
      !belongsToReportSheet(range, sheetName, workbookId) ||
      !same(readWpsValues(range, rows, columns), expected.values)
    )
      throw stale();
    const beforeSelect = this.host.application();
    checkSheetInstance(expected.sheetInstanceId, beforeSelect, this.host.application, range);
    if (
      this.host.documentId(beforeSelect) !== expected.documentId ||
      beforeSelect.ActiveSheet?.Name !== sheetName
    )
      throw stale();
    target.Select();
    const currentApp = this.host.application();
    const selected = currentApp.Selection;
    if (
      this.host.documentId(currentApp) !== expected.documentId ||
      currentApp.ActiveSheet?.Name !== sheetName ||
      selected?.Row !== targetRow ||
      selected.Column !== targetColumn ||
      selected.Rows?.Count !== 1 ||
      selected.Columns?.Count !== 1 ||
      selected.Areas?.Count !== 1 ||
      !belongsToReportSheet(selected, sheetName, workbookId)
    )
      throw unavailable('WPS 未返回预期的定位结果，请在原检查范围中手动查看该单元格。');
    checkSheetInstance(expected.sheetInstanceId, currentApp, this.host.application, selected);
  }
}
