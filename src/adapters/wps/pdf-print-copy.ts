import type { ChangeReceipt, ExtendedActionPlan } from '../../core/contracts';
import type {
  WpsApplication,
  WpsFileSystem,
  WpsRowRange,
  WpsSelection,
  WpsWindow,
  WpsWorkbook,
  WpsWorksheet,
} from './bridge';
import { wpsSheetPdfClipWarning } from './sheet-pdf-clipping';

/** Desktop JSAPI candidate. Unknown ownership or native variants never authorize a write. */
export interface PdfPrintCopyContext {
  application(): WpsApplication;
  verifySelection(): Promise<void>;
  absolutePath(raw: string): string | undefined;
  exists(fs: WpsFileSystem, path: string): boolean;
  directoryExists(fs: WpsFileSystem, path: string): boolean;
  fileBytes(fs: WpsFileSystem, path: string): string;
}

type Scalar = string | number | boolean | null;
interface CellState {
  value: Scalar;
  formula: Scalar;
  wrap: boolean;
  text: boolean;
}
interface SheetState {
  sheet: WpsWorksheet;
  name: string;
  firstRow: number;
  firstColumn: number;
  rows: number;
  columns: number;
  widths: number[];
  hiddenColumns: boolean[];
  rowStates: { hidden: boolean; height: number }[];
  cells: CellState[][];
}
interface SourceState {
  book: WpsWorkbook;
  name: string;
  fullName: string;
  saved: boolean;
  window: WpsWindow;
  hwnd: number;
  books: WpsWorkbook[];
  windows: WpsWindow[];
  sheets: SheetState[];
  bytes: string;
}

type NativeTraceJson = Scalar | NativeTraceJson[] | { [key: string]: NativeTraceJson };
interface NativeTraceState {
  events: string[];
  complete: boolean;
  dropped: number;
}
const NATIVE_TRACE_RUN = 'acceptance-wps-pdf-native-20261205-r1';
const NATIVE_TRACE_TAG = '[WPS PDF printCopy DEV trace r1]';
let armedNativeTrace: NativeTraceState | undefined;
let lastNativeTrace: NativeTraceState | undefined;

/** Explicit one-shot opt-in; never creates a context or calls any WPS API. */
export function armPdfPrintCopyNativeTrace(run: string): boolean {
  if (!import.meta.env.DEV || run !== NATIVE_TRACE_RUN || lastNativeTrace?.complete === false)
    return false;
  armedNativeTrace = { events: [], complete: false, dropped: 0 };
  lastNativeTrace = armedNativeTrace;
  return true;
}

/** Returns detached JSON text only; no host proxies escape through diagnostics. */
export function readPdfPrintCopyNativeTrace(run: string): string | undefined {
  if (!import.meta.env.DEV || run !== NATIVE_TRACE_RUN || !lastNativeTrace) return;
  return JSON.stringify({
    run,
    complete: lastNativeTrace.complete,
    dropped: lastNativeTrace.dropped,
    events: lastNativeTrace.events.map((event) => JSON.parse(event) as NativeTraceJson),
  });
}

function nativeTraceEvent(
  trace: NativeTraceState | undefined,
  event: string,
  details: () => NativeTraceJson,
): void {
  if (!trace) return;
  // Diagnostics cannot throw into the existing safety or cleanup path.
  try {
    if (trace.events.length >= 12_000) {
      trace.dropped++;
      return;
    }
    const json = JSON.stringify({
      run: NATIVE_TRACE_RUN,
      sequence: trace.events.length + 1,
      atMs: Date.now(),
      event,
      details: details(),
    });
    trace.events.push(json);
    try {
      console.info(`${NATIVE_TRACE_TAG} ${json}`);
    } catch {
      // The module cache remains available even if Console output fails.
    }
  } catch {
    // A diagnostic serialization failure never changes the native result.
  }
}

function nativeTraceSheets(sheets: SheetState[]): NativeTraceJson {
  // Every field below was already read and validated by inspectSheets.
  // Deliberately omit sheet (the only host proxy in SheetState).
  return sheets.map((sheet) => ({
    name: sheet.name,
    firstRow: sheet.firstRow,
    firstColumn: sheet.firstColumn,
    rows: sheet.rows,
    columns: sheet.columns,
    widths: sheet.widths.map((width) => width),
    hiddenColumns: sheet.hiddenColumns.map((hidden) => hidden),
    rowStates: sheet.rowStates.map((row) => ({ hidden: row.hidden, height: row.height })),
    cells: sheet.cells.map((row) =>
      row.map((cell) => ({
        value: cell.value,
        formula: cell.formula,
        wrap: cell.wrap,
        text: cell.text,
      })),
    ),
  }));
}

const MAX_CELLS = 5000;
const MAX_SHEETS = 50;
const MAX_BOOKS = 100;
const fail = (reason: string): never => {
  throw new Error(reason);
};
const check = (condition: unknown, reason: string): void => {
  if (!condition) fail(reason);
};
const parentPath = (path: string) => path.slice(0, path.lastIndexOf('\\') + 1);
const fileName = (path: string) => path.slice(path.lastIndexOf('\\') + 1);
const samePath = (left: string, right: string) => left.toLowerCase() === right.toLowerCase();
const same = (left: unknown, right: unknown) => JSON.stringify(left) === JSON.stringify(right);

function bool(value: unknown): boolean {
  if (value === true || value === -1) return true;
  if (value === false || value === 0) return false;
  return fail('单元格、隐藏或合并状态无法明确读取。');
}
function scalar(value: unknown): Scalar {
  if (
    value === null ||
    typeof value === 'string' ||
    typeof value === 'boolean' ||
    (typeof value === 'number' && Number.isFinite(value))
  )
    return value;
  return fail('单元格值或公式无法逐个读取为明确的标量。');
}
function finite(value: unknown): number {
  check(typeof value === 'number' && Number.isFinite(value) && value >= 0, '行高或列宽不可核对。');
  return value as number;
}
function positive(value: unknown, limit: number): number {
  check(
    Number.isSafeInteger(value) && (value as number) > 0 && (value as number) <= limit,
    '原生集合超出有界核对范围。',
  );
  return value as number;
}
function columnName(column: number): string {
  let result = '';
  for (let current = column; current; current = Math.floor((current - 1) / 26))
    result = String.fromCharCode(65 + ((current - 1) % 26)) + result;
  return result;
}
function rangeOf(sheet: WpsWorksheet, address: string): WpsSelection {
  check(typeof sheet.Range === 'function', '只支持可读取普通单元格的工作表。');
  const range = sheet.Range!(address);
  check(
    range?.Parent === sheet && range.Worksheet === sheet,
    'Range.Parent 或 Worksheet 不属于捕获的工作表。',
  );
  check(range.Areas?.Count === 1, '只支持可确认的单区域。');
  return range;
}
function boundedRow(sheet: WpsWorksheet, rowIndex: number, firstColumn: number, columns: number) {
  const range = rangeOf(
    sheet,
    `${columnName(firstColumn)}${rowIndex}:${columnName(firstColumn + columns - 1)}${rowIndex}`,
  );
  // Rows can be accessor-backed. Never validate one receiver and invoke another.
  const rows = range.Rows;
  const autoFit = rows?.AutoFit;
  const inspect = (requireVisible: boolean) => {
    // Read height before the final bounds/visibility checks: native getters may have effects.
    const height = finite(range.RowHeight);
    check(
      range.Parent === sheet &&
        range.Worksheet === sheet &&
        range.Areas?.Count === 1 &&
        range.Row === rowIndex &&
        range.Column === firstColumn &&
        range.Columns?.Count === columns &&
        rows &&
        rows.Parent === sheet &&
        rows.Worksheet === sheet &&
        rows.Areas?.Count === 1 &&
        rows.Row === rowIndex &&
        rows.Column === firstColumn &&
        rows.Columns?.Count === columns &&
        rows.Count === 1 &&
        typeof autoFit === 'function',
      '实际 Rows.AutoFit 对象的工作表、单区域或有界行列不可确认。',
    );
    const hidden = bool(rows!.EntireRow?.Hidden);
    check(
      hidden === bool(range.EntireRow?.Hidden) && (!requireVisible || !hidden),
      '实际 Rows 与外层范围的隐藏状态不一致，或待适配行已隐藏。',
    );
    return { hidden, height };
  };
  return {
    ...inspect(false),
    rows: rows as WpsRowRange,
    autoFit: autoFit as NonNullable<WpsRowRange['AutoFit']>,
    verifyVisible: () => inspect(true),
  };
}
function booksOf(app: WpsApplication): WpsWorkbook[] {
  const books = app.Workbooks;
  check(books && typeof books.Item === 'function', '无法核对打开的工作簿目录。');
  const count = positive(books!.Count, MAX_BOOKS);
  const result: WpsWorkbook[] = [];
  const paths = new Set<string>();
  for (let i = 1; i <= count; i++) {
    const book = books!.Item(i);
    check(book && !result.includes(book), '打开工作簿的对象归属不稳定。');
    // Other open workbooks may be unsaved; object identity remains mandatory.
    if (book.FullName) {
      const path = book.FullName.toLowerCase();
      check(!paths.has(path), '存在路径相同的工作簿对象。');
      paths.add(path);
    }
    result.push(book);
  }
  check(books!.Count === count, '打开工作簿的目录发生变化。');
  return result;
}
function readWindows(book: WpsWorkbook, observeHwnd: (window: WpsWindow) => number): WpsWindow[] {
  const windows = book.Windows;
  check(windows && typeof windows.Item === 'function', '无法核对工作簿窗口归属。');
  const count = positive(windows!.Count, 100);
  const result: WpsWindow[] = [];
  const handles = new Set<number>();
  for (let i = 1; i <= count; i++) {
    const window = windows!.Item(i);
    check(window, '窗口对象无法读取。');
    const hwnd = observeHwnd(window);
    check(!result.includes(window) && !handles.has(hwnd), '窗口对象或句柄不唯一。');
    result.push(window);
    handles.add(hwnd);
  }
  check(windows!.Count === count, '工作簿窗口目录发生变化。');
  return result;
}
function sameBooks(actual: WpsWorkbook[], expected: WpsWorkbook[]): void {
  check(
    actual.length === expected.length && expected.every((book) => actual.includes(book)),
    '有其他工作簿介入或对象引用已变化。',
  );
}

function inspectSheets(app: WpsApplication, book: WpsWorkbook): SheetState[] {
  const visible = app.Enum?.xlSheetVisible ?? app.Enum?.XlSheetVisibility?.xlSheetVisible;
  check(Number.isSafeInteger(visible), '缺少官方工作表可见枚举。');
  const sheets = book.Sheets;
  check(sheets && typeof sheets.Item === 'function', '无法枚举全部工作表。');
  const count = positive(sheets!.Count, MAX_SHEETS);
  const states: SheetState[] = [];
  const names = new Set<string>();
  let cells = 0;
  for (let index = 1; index <= count; index++) {
    const sheet = sheets!.Item(index) as WpsWorksheet;
    check(
      sheet &&
        sheet.Parent === book &&
        typeof sheet.Name === 'string' &&
        sheet.Name.trim() &&
        !names.has(sheet.Name.toLowerCase()),
      '工作表名称或精确 Parent 无法核对。',
    );
    check(
      sheet.Visible === visible && sheet.ProtectContents === false,
      '首版仅支持全部可见且未保护的普通工作表。',
    );
    check(typeof sheet.Range === 'function', '图表表或未知工作表不在独立打印副本的范围内。');
    names.add(sheet.Name.toLowerCase());
    const used = sheet.UsedRange;
    check(
      used?.Parent === sheet && used.Worksheet === sheet && used.Areas?.Count === 1,
      'UsedRange 的精确归属无法核对。',
    );
    const firstRow = positive(used!.Row, 1048576);
    const firstColumn = positive(used!.Column, 16384);
    const rows = positive(used!.Rows?.Count, MAX_CELLS);
    const columns = positive(used!.Columns?.Count, MAX_CELLS);
    cells += rows * columns;
    check(
      cells <= MAX_CELLS && firstRow + rows - 1 <= 1048576 && firstColumn + columns - 1 <= 16384,
      '全部工作表的使用范围超出 5,000 个单元格核对预算。',
    );
    const widths: number[] = [];
    const hiddenColumns: boolean[] = [];
    for (let column = 0; column < columns; column++) {
      const range = rangeOf(sheet, `${columnName(firstColumn + column)}${firstRow}`);
      widths.push(finite(range.ColumnWidth));
      hiddenColumns.push(bool(range.EntireColumn?.Hidden));
    }
    const rowStates: SheetState['rowStates'] = [];
    const matrix: CellState[][] = [];
    for (let row = 0; row < rows; row++) {
      const rowIndex = firstRow + row;
      const rowRange = boundedRow(sheet, rowIndex, firstColumn, columns);
      rowStates.push({ hidden: rowRange.hidden, height: rowRange.height });
      const rowCells: CellState[] = [];
      for (let column = 0; column < columns; column++) {
        const cell = rangeOf(sheet, `${columnName(firstColumn + column)}${rowIndex}`);
        check(
          cell.Row === rowIndex &&
            cell.Column === firstColumn + column &&
            cell.Rows?.Count === 1 &&
            cell.Columns?.Count === 1,
          '单个单元格的范围不明确。',
        );
        check(!bool(cell.MergeCells), '合并单元格的行高无法可靠自动适配，请使用原生导出。');
        const value = scalar(cell.Value2);
        const formula = scalar(cell.Formula);
        let text = false;
        if (typeof value === 'string' && value.length > 0) {
          check(typeof app.WorksheetFunction?.IsError === 'function', '无法区分文本与表格错误。');
          text = !bool(app.WorksheetFunction!.IsError!(cell));
        }
        rowCells.push({ value, formula, text, wrap: bool(cell.WrapText) });
      }
      matrix.push(rowCells);
    }
    states.push({
      sheet,
      name: sheet.Name,
      firstRow,
      firstColumn,
      rows,
      columns,
      widths,
      hiddenColumns,
      rowStates,
      cells: matrix,
    });
  }
  check(sheets!.Count === count, '工作表目录在读取时发生变化。');
  return states;
}

/** Compare scalar contents/formulas separately from the explicitly permitted copy layout. */
function compareSheets(actual: SheetState[], before: SheetState[], layout: 'same' | 'print'): void {
  check(actual.length === before.length, '副本或原稿的工作表数量发生变化。');
  for (let i = 0; i < before.length; i++) {
    const a = actual[i]!;
    const b = before[i]!;
    check(
      a.name === b.name &&
        a.firstRow === b.firstRow &&
        a.firstColumn === b.firstColumn &&
        a.rows === b.rows &&
        a.columns === b.columns &&
        same(a.widths, b.widths) &&
        same(a.hiddenColumns, b.hiddenColumns),
      '范围、列宽、隐藏列或工作表顺序发生变化。',
    );
    for (let row = 0; row < b.rows; row++) {
      const oldRow = b.rowStates[row]!;
      const newRow = a.rowStates[row]!;
      check(
        newRow.hidden === oldRow.hidden &&
          (layout === 'print' && !oldRow.hidden
            ? newRow.height > 0
            : newRow.height === oldRow.height),
        '行高或隐藏状态与预期不符，请核对可见行和隐藏行。',
      );
      for (let column = 0; column < b.columns; column++) {
        const oldCell = b.cells[row]![column]!;
        const newCell = a.cells[row]![column]!;
        check(
          Object.is(newCell.value, oldCell.value) &&
            Object.is(newCell.formula, oldCell.formula) &&
            newCell.text === oldCell.text,
          '单元格内容、公式或计算结果发生变化。',
        );
        const wrap =
          layout === 'print' && !oldRow.hidden && !b.hiddenColumns[column] && oldCell.text
            ? true
            : oldCell.wrap;
        check(newCell.wrap === wrap, '换行设置未按明确的副本范围生效。');
      }
    }
  }
}

export async function exportPdfPrintCopy(
  context: PdfPrintCopyContext,
  plan: Extract<ExtendedActionPlan, { type: 'document.exportPdf' }>,
): Promise<ChangeReceipt> {
  let nativeTrace: NativeTraceState | undefined;
  if (import.meta.env.DEV) {
    nativeTrace = armedNativeTrace;
    armedNativeTrace = undefined;
    nativeTraceEvent(nativeTrace, 'run.begin', () => ({
      traceVersion: 1,
      baseR3Sha256: '5569e09c7db38e1e7d340322a30617ab20fc503955fbe7afa02971e0aeeff9b6',
    }));
  }
  let phase = '预检';
  let source: SourceState | undefined;
  let copy: WpsWorkbook | undefined;
  let copyWindow: WpsWindow | undefined;
  let copyHwnd: number | undefined;
  let copyHandleLost = false;
  let workPath: string | undefined;
  let printPath: string | undefined;
  let readOnly = false;
  let target: string | undefined;
  let copyAttempted = false;
  let printAttempted = false;
  let openAttempted = false;
  let closeAttempted = false;
  let layoutVerified = false;
  let exportAttempted = false;
  let closed = false;
  let restored = false;
  let verifiedPdf = false;
  let issue: string | undefined;
  let cleanupIssue: string | undefined;
  const receipt = (
    outcome: 'guidance' | 'cancelled' | 'completed',
    message: string,
  ): ChangeReceipt => {
    const result: ChangeReceipt = {
      token: `wps-task:${crypto.randomUUID()}`,
      canUndo: false,
      outcome,
      message,
      ...(outcome === 'completed' ? { location: target } : {}),
    };
    if (import.meta.env.DEV) {
      nativeTraceEvent(nativeTrace, 'receipt', () => ({
        token: result.token,
        canUndo: false,
        outcome,
        message,
        location: result.location ?? null,
        target: target ?? null,
      }));
      if (nativeTrace) nativeTrace.complete = true;
    }
    return result;
  };
  const app = context.application();
  const fs = app.FileSystem;
  const observedWindowHwnds = new Map<WpsWindow, number>();
  const copyHandleIssue = '副本窗口句柄已改变或不可读，停止后续写入、关闭或激活。';
  // Every actual Hwnd read, including directory enumeration, passes this observer.
  // A closed proxy may report null only after Close and exact directory restoration.
  function observeWindowHwnd(window: WpsWindow): number;
  function observeWindowHwnd(window: WpsWindow, afterClose: true): number | null;
  function observeWindowHwnd(window: WpsWindow, afterClose = false): number | null {
    const ownedCopy = window === copyWindow;
    check(!ownedCopy || !copyHandleLost, copyHandleIssue);
    try {
      const value = window.Hwnd;
      if (afterClose && closed && ownedCopy && value === null) {
        if (import.meta.env.DEV)
          nativeTraceEvent(nativeTrace, 'copy.hwnd-observed', () => ({ phase, hwnd: null }));
        return null;
      }
      const hwnd = positive(value, Number.MAX_SAFE_INTEGER);
      if (import.meta.env.DEV && ownedCopy && (phase === '关闭副本' || phase === '返回原窗口'))
        nativeTraceEvent(nativeTrace, 'copy.hwnd-observed', () => ({ phase, hwnd }));
      if (ownedCopy && (copyHwnd === undefined || hwnd !== copyHwnd)) {
        copyHandleLost = true;
        fail(copyHandleIssue);
      }
      observedWindowHwnds.set(window, hwnd);
      return hwnd;
    } catch (error) {
      if (ownedCopy) {
        copyHandleLost = true;
        if (import.meta.env.DEV)
          nativeTraceEvent(nativeTrace, 'copy.hwnd-revoked', () => ({ phase }));
        fail(copyHandleIssue);
      }
      throw error;
    }
  }
  const windowsOf = (book: WpsWorkbook) => readWindows(book, observeWindowHwnd);
  const stableApp = () => {
    check(context.application() === app && app.FileSystem === fs, 'WPS 应用或文件系统连接已改变。');
    return app;
  };
  const sourceIdentity = () => {
    check(
      source &&
        source.book.Name === source.name &&
        source.book.FullName === source.fullName &&
        source.book.Saved === source.saved &&
        source.book.ReadOnly === false,
      '原稿名称、路径或保存状态已改变。',
    );
    check(observeWindowHwnd(source!.window) === source!.hwnd, '原稿窗口句柄已改变。');
    const currentWindows = windowsOf(source!.book);
    check(
      currentWindows.length === source!.windows.length &&
        source!.windows.every((window) => currentWindows.includes(window)),
      '原稿窗口目录发生变化。',
    );
  };
  const sourceUnchanged = () => {
    sourceIdentity();
    const current = inspectSheets(stableApp(), source!.book);
    check(
      current.every((sheet, index) => sheet.sheet === source!.sheets[index]?.sheet),
      '原稿工作表代理对象已变化。',
    );
    compareSheets(current, source!.sheets, 'same');
    check(context.fileBytes(fs!, source!.fullName) === source!.bytes, '磁盘原稿字节发生变化。');
    if (import.meta.env.DEV)
      nativeTraceEvent(nativeTrace, 'source.unchanged', () => ({
        phase,
        sheets: nativeTraceSheets(current),
      }));
  };
  const sourceActive = () => {
    stableApp();
    sourceUnchanged();
    sameBooks(booksOf(app), source!.books);
    check(
      app.ActiveWorkbook === source!.book && app.ActiveWindow === source!.window,
      '当前窗口已离开捕获的原稿。',
    );
  };
  const copyHandleUnchanged = () => {
    if (!copyWindow || copyHwnd === undefined) copyHandleLost = true;
    check(!copyHandleLost, copyHandleIssue);
    observeWindowHwnd(copyWindow!);
  };
  const copyActive = () => {
    const copyPath = readOnly ? printPath : workPath;
    copyHandleUnchanged();
    stableApp();
    sourceIdentity();
    check(
      copy &&
        copy !== source!.book &&
        copy.FullName === copyPath &&
        copy.Name === fileName(copyPath!) &&
        copy.ReadOnly === readOnly,
      '副本对象或精确路径不匹配。',
    );
    sameBooks(booksOf(app), [...source!.books, copy!]);
    const windows = windowsOf(copy!);
    check(
      windows.length === 1 &&
        windows[0] === copyWindow &&
        copyHwnd !== source!.hwnd &&
        app.ActiveWorkbook === copy &&
        app.ActiveWindow === copyWindow,
      '副本须保持唯一窗口且当前焦点属于副本；有其他文档介入时停止。',
    );
    check(!source!.windows.includes(copyWindow!), '副本窗口与原稿窗口重合。');
    check(
      source!.books.every((book) =>
        windowsOf(book).every(
          (window) => window !== copyWindow && observedWindowHwnds.get(window) !== copyHwnd,
        ),
      ),
      '副本窗口句柄与其他工作簿重合。',
    );
    copyHandleUnchanged();
    check(
      app.ActiveWorkbook === copy && app.ActiveWindow === copyWindow,
      '核对窗口期间切换了工作簿或窗口。',
    );
  };
  const readCopy = (path: string) => {
    check(context.exists(fs!, path), '副本未在预定路径找到。');
    const bytes = context.fileBytes(fs!, path);
    check(bytes.startsWith('PK\u0003\u0004'), '副本未按 ZIP 字节读回。');
    return bytes;
  };
  const requireNewPath = (path: string) => {
    check(!context.exists(fs!, path), `路径已被占用，停止写入“${path}”。`);
  };
  const openCopy = async (path: string, bytes: string, asReadOnly: boolean) => {
    phase = asReadOnly ? '只读复开打印副本' : '打开工作副本';
    const books = app.Workbooks;
    const open = books?.Open;
    check(typeof open === 'function', '打开工作簿的方法已改变。');
    check(readCopy(path) === bytes, '打开前副本磁盘字节发生变化。');
    requireNewPath(target!);
    check(books === app.Workbooks, '打开工作簿的目录已改变。');
    sourceActive();
    // Each open must return a new, independently owned workbook and window.
    const previous = copy;
    const previousWindow = copyWindow;
    copy = undefined;
    copyWindow = undefined;
    copyHwnd = undefined;
    readOnly = asReadOnly;
    openAttempted = true;
    closeAttempted = closed = restored = false;
    if (import.meta.env.DEV)
      nativeTraceEvent(nativeTrace, 'Workbooks.Open.before', () => ({ args: [path, 0, readOnly] }));
    // UpdateLinks=0 suppresses link updates. Do not change global settings.
    const opened = await Reflect.apply(open!, books, [path, 0, readOnly]);
    if (import.meta.env.DEV)
      nativeTraceEvent(nativeTrace, 'Workbooks.Open.after', () => ({ path }));
    check(
      opened &&
        !source!.books.includes(opened) &&
        opened !== previous &&
        opened.FullName === path &&
        opened.Name === fileName(path) &&
        opened.ReadOnly === readOnly &&
        typeof opened.Close === 'function',
      '打开返回的对象与副本路径、读写方式或归属不符。',
    );
    const openedWindows = windowsOf(opened);
    check(
      openedWindows.length === 1 &&
        openedWindows[0] !== previousWindow &&
        openedWindows[0] === app.ActiveWindow,
      '副本不是可确认的独立单窗口工作簿。',
    );
    copy = opened;
    copyWindow = openedWindows[0]!;
    // Freeze the enumeration's observed scalar; a later getter is not a new baseline.
    copyHwnd = observedWindowHwnds.get(copyWindow);
    if (import.meta.env.DEV)
      nativeTraceEvent(nativeTrace, 'copy.claimed-enumerated-hwnd', () => ({
        hwnd: copyHwnd ?? null,
        sourceHwnd: source!.hwnd,
        path,
      }));
    copyActive();
    sourceUnchanged();
    check(readCopy(path) === bytes, '打开期间副本磁盘字节发生变化。');
    copyActive();
    return opened;
  };
  const closeAndRestore = async () => {
    if (!copy || closeAttempted) return fail('没有待关闭的已确认副本。');
    closeAttempted = true;
    phase = '关闭副本';
    const closeCopy = copy.Close;
    check(typeof closeCopy === 'function', '副本关闭方法已改变。');
    copyActive();
    // SaveChanges is ignored by WPS for multi-window workbooks: the guard
    // above requires one exact copy window immediately before this call.
    if (import.meta.env.DEV)
      nativeTraceEvent(nativeTrace, 'Close.before', () => ({
        args: [false, null, false],
        undefinedPositions: [1],
        claimedHwnd: copyHwnd ?? null,
      }));
    await Reflect.apply(closeCopy!, copy, [false, undefined, false]);
    if (import.meta.env.DEV)
      nativeTraceEvent(nativeTrace, 'Close.after', () => ({ claimedHwnd: copyHwnd ?? null }));
    stableApp();
    sameBooks(booksOf(app), source!.books);
    check(!booksOf(app).includes(copy), '关闭副本后仍在打开目录中。');
    closed = true;
    phase = '返回原窗口';
    sourceUnchanged();
    const closedHwnd = observeWindowHwnd(copyWindow!, true);
    if (closedHwnd !== null) {
      // Capture the method before the final focus check. A getter can switch documents.
      const activateSource = source!.window.Activate;
      check(typeof activateSource === 'function', '原窗口激活方法已改变。');
      sameBooks(booksOf(app), source!.books);
      const sourceWindows = windowsOf(source!.book);
      copyHandleUnchanged();
      check(
        app.ActiveWorkbook === source!.book && sourceWindows.includes(app.ActiveWindow!),
        '关闭后当前焦点不属于原稿，不抢占其他文档焦点。',
      );
      if (import.meta.env.DEV)
        nativeTraceEvent(nativeTrace, 'Activate.before', () => ({
          args: [],
          sourceHwnd: source!.hwnd,
        }));
      await Reflect.apply(activateSource!, source!.window, []);
      if (import.meta.env.DEV)
        nativeTraceEvent(nativeTrace, 'Activate.after', () => ({ sourceHwnd: source!.hwnd }));
    }
    // With a null handle, WPS must already have returned to the exact captured window.
    // A stale proxy cannot authorize activation or change state across selection checks.
    const verifyReturn = () => {
      sourceActive();
      check(observeWindowHwnd(copyWindow!, true) === closedHwnd, copyHandleIssue);
      check(
        app.ActiveWorkbook === source!.book && app.ActiveWindow === source!.window,
        '核对关闭状态期间原稿窗口已改变。',
      );
    };
    verifyReturn();
    if (import.meta.env.DEV)
      nativeTraceEvent(nativeTrace, 'verifySelection.before', () => ({ phase }));
    await context.verifySelection();
    if (import.meta.env.DEV)
      nativeTraceEvent(nativeTrace, 'verifySelection.after', () => ({ phase }));
    verifyReturn();
    restored = true;
  };
  try {
    check(
      plan.mode === 'printCopy' && (plan.scope ?? 'document') === 'document',
      '独立打印副本仅支持整个工作簿。',
    );
    const book = app.ActiveWorkbook;
    const window = app.ActiveWindow;
    const path = book?.FullName && context.absolutePath(book.FullName);
    check(
      book &&
        path &&
        path === book.FullName &&
        /\.xlsx$/iu.test(book.Name) &&
        fileName(path) === book.Name &&
        book.ReadOnly === false &&
        book.Saved === true,
      '请先保存原稿。独立打印副本仅支持有明确磁盘路径且没有待保存改动的普通可写 .xlsx 文件。',
    );
    check(
      fs &&
        typeof fs.Exists === 'function' &&
        typeof fs.readdirSync === 'function' &&
        (typeof fs.readAsBinaryString === 'function' ||
          typeof fs.ReadFileAsArrayBuffer === 'function' ||
          typeof fs.ReadFile === 'function'),
      '缺少可靠的目录或字节核验接口。',
    );
    check(
      window &&
        typeof window.Activate === 'function' &&
        typeof book!.SaveCopyAs === 'function' &&
        typeof app.Workbooks?.Open === 'function',
      '缺少独立副本或精确窗口生命周期接口。',
    );
    const sourceHwnd = observeWindowHwnd(window!);
    check(context.exists(fs!, path!), '磁盘原稿不存在。');
    const books = booksOf(app);
    const windows = windowsOf(book!);
    const identityGuidance =
      '无法确认当前窗口和原稿的对应关系。可手动另存工作簿，在副本中调整换行与行高，再导出整个工作簿。';
    check(books.includes(book!), `WPS 无法核对当前工作簿的对象引用。${identityGuidance}`);
    check(windows.includes(window!), `WPS 无法核对当前窗口的对象引用。${identityGuidance}`);
    const allHandles = books.flatMap((item) =>
      windowsOf(item).map((itemWindow) => observedWindowHwnds.get(itemWindow)!),
    );
    check(new Set(allHandles).size === allHandles.length, '打开工作簿的窗口句柄不唯一。');
    const sourceBytes = context.fileBytes(fs!, path!);
    check(
      sourceBytes.startsWith('PK\u0003\u0004'),
      '普通 .xlsx 原稿的磁盘文件未通过 ZIP 签名核验。',
    );
    source = {
      book: book!,
      name: book!.Name,
      fullName: path!,
      saved: true,
      window: window!,
      hwnd: sourceHwnd,
      books,
      windows,
      sheets: inspectSheets(app, book!),
      bytes: sourceBytes,
    };
    if (import.meta.env.DEV)
      nativeTraceEvent(nativeTrace, 'source.snapshot', () => ({
        name: source!.name,
        fullName: source!.fullName,
        saved: source!.saved,
        hwnd: source!.hwnd,
        diskReadStringLength: source!.bytes.length,
        sheets: nativeTraceSheets(source!.sheets),
      }));
    const pdfEnum = app.Enum?.xlTypePDF ?? app.Enum?.XlFixedFormatType?.xlTypePDF;
    check(Number.isSafeInteger(pdfEnum), '缺少官方 PDF 格式枚举。');
    // Picker cancellation happens before SaveCopyAs, Open, wrapping or any file creation.
    phase = '选择位置';
    if (plan.folder)
      target = context.absolutePath(`${plan.folder.replace(/[\\/]+$/u, '')}\\${plan.fileName}`);
    else {
      const kind =
        app.Enum?.msoFileDialogSaveAs ?? app.Enum?.MsoFileDialogType?.msoFileDialogSaveAs;
      check(
        Number.isSafeInteger(kind) && typeof app.FileDialog === 'function',
        '缺少可靠的位置选择接口。',
      );
      const dialog = app.FileDialog!(kind!);
      check(
        dialog &&
          typeof dialog.Show === 'function' &&
          'Title' in dialog &&
          'ButtonName' in dialog &&
          'InitialFileName' in dialog,
        '位置选择窗口字段不可确认。',
      );
      dialog.Title = '独立打印副本导出 PDF：选择新文件位置';
      dialog.ButtonName = '选择位置';
      dialog.InitialFileName = plan.fileName;
      if (import.meta.env.DEV)
        nativeTraceEvent(nativeTrace, 'FileDialog.Show.before', () => ({ kind: kind! }));
      const result = dialog.Show!();
      if (import.meta.env.DEV)
        nativeTraceEvent(nativeTrace, 'FileDialog.Show.after', () => ({ result }));
      if (result === 0) {
        return receipt('cancelled', '已取消独立打印副本导出，未创建副本或 PDF。');
      }
      check(
        result === -1 &&
          dialog.SelectedItems?.Count === 1 &&
          typeof dialog.SelectedItems.Item === 'function',
        '位置选择结果无法核对。',
      );
      const selected = dialog.SelectedItems!.Item(1);
      check(typeof selected === 'string', '位置选择未返回明确路径。');
      target = context.absolutePath(selected);
    }
    check(
      target &&
        fileName(target).toLowerCase() === plan.fileName.toLowerCase() &&
        /\.pdf$/iu.test(target),
      '目标路径或文件名与预览不一致。',
    );
    check(!samePath(target!, source.fullName), 'PDF 目标与原稿相同。');
    check(context.directoryExists(fs!, parentPath(target!)), '目标目录不存在或无法核对。');
    check(!context.exists(fs!, target!), '目标 PDF 已存在；不会覆盖。');
    if (import.meta.env.DEV)
      nativeTraceEvent(nativeTrace, 'verifySelection.before', () => ({ phase }));
    await context.verifySelection();
    if (import.meta.env.DEV)
      nativeTraceEvent(nativeTrace, 'verifySelection.after', () => ({ phase }));
    sourceActive();
    const output = parentPath(target!);
    for (let attempt = 0; attempt < 8; attempt++) {
      const id = crypto.randomUUID();
      const work = output + 'OfficeHelper_工作副本_' + id + '.xlsx';
      const print = output + 'OfficeHelper_打印副本_' + id + '.xlsx';
      for (const path of [work, print]) {
        check(
          context.absolutePath(path) === path &&
            !samePath(path, source.fullName) &&
            !samePath(path, target!),
          '副本路径无效。',
        );
      }
      if (!context.exists(fs!, work) && !context.exists(fs!, print)) {
        workPath = work;
        printPath = print;
        break;
      }
    }
    check(workPath && printPath, '无法分配不重名的同目录副本路径。');
    phase = '创建工作副本';
    const saveSource = source.book;
    const saveCopy = saveSource.SaveCopyAs;
    check(typeof saveCopy === 'function', '原稿副本方法已改变。');
    requireNewPath(target!);
    requireNewPath(printPath!);
    requireNewPath(workPath!);
    sourceActive();
    copyAttempted = true;
    if (import.meta.env.DEV)
      nativeTraceEvent(nativeTrace, 'SaveCopyAs.before', () => ({ args: [workPath!] }));
    await Reflect.apply(saveCopy!, saveSource, [workPath!]);
    if (import.meta.env.DEV)
      nativeTraceEvent(nativeTrace, 'SaveCopyAs.after', () => ({ path: workPath! }));
    sourceActive();
    const workBytes = readCopy(workPath!);
    const work = await openCopy(workPath!, workBytes, false);
    check(typeof work.SaveCopyAs === 'function', '工作副本不支持另存打印副本。');
    phase = '适配副本';
    const copySheets = inspectSheets(app, work);
    compareSheets(copySheets, source.sheets, 'same');
    for (const sheet of copySheets) {
      for (let row = 0; row < sheet.rows; row++) {
        if (sheet.rowStates[row]!.hidden) continue;
        const rowIndex = sheet.firstRow + row;
        for (let column = 0; column < sheet.columns; column++) {
          if (sheet.hiddenColumns[column] || !sheet.cells[row]![column]!.text) continue;
          copyActive();
          check(sheet.sheet.Parent === work, '写入前副本工作表归属已变化。');
          const cell = rangeOf(sheet.sheet, `${columnName(sheet.firstColumn + column)}${rowIndex}`);
          check(
            cell.Row === rowIndex &&
              cell.Column === sheet.firstColumn + column &&
              cell.Rows?.Count === 1 &&
              cell.Columns?.Count === 1 &&
              !bool(cell.MergeCells) &&
              !bool(cell.EntireRow?.Hidden) &&
              !bool(cell.EntireColumn?.Hidden),
            '写入前的单个可见文本范围已变化。',
          );
          check(
            Object.is(scalar(cell.Value2), sheet.cells[row]![column]!.value) &&
              Object.is(scalar(cell.Formula), sheet.cells[row]![column]!.formula),
            '副本单元格在写入前发生变化。',
          );
          copyActive();
          cell.WrapText = true;
          if (import.meta.env.DEV)
            nativeTraceEvent(nativeTrace, 'WrapText.complete', () => ({
              sheet: sheet.name,
              row: rowIndex,
              column: sheet.firstColumn + column,
              value: true,
            }));
        }
        copyActive();
        const { rows, autoFit, verifyVisible } = boundedRow(
          sheet.sheet,
          rowIndex,
          sheet.firstColumn,
          sheet.columns,
        );
        copyActive();
        // No unrelated host getter between the final Rows check and invocation.
        // Reflect.apply also avoids reading a native function's own `call` property.
        verifyVisible();
        await Reflect.apply(autoFit, rows, []);
        if (import.meta.env.DEV)
          nativeTraceEvent(nativeTrace, 'AutoFit.complete', () => ({
            sheet: sheet.name,
            row: rowIndex,
          }));
      }
    }
    copyActive();
    sourceUnchanged();
    const layout = inspectSheets(app, work);
    compareSheets(layout, source.sheets, 'print');
    phase = '另存打印副本';
    const saveLayout = work.SaveCopyAs;
    check(typeof saveLayout === 'function', '打印副本另存方法已改变。');
    const checkWorkFile = () => {
      check(readCopy(workPath!) === workBytes, '工作副本磁盘字节发生变化。');
    };
    checkWorkFile();
    sourceUnchanged();
    compareSheets(inspectSheets(app, work), layout, 'same');
    requireNewPath(target!);
    requireNewPath(printPath!);
    copyActive();
    printAttempted = true;
    if (import.meta.env.DEV)
      nativeTraceEvent(nativeTrace, 'SaveCopyAs.before', () => ({ args: [printPath!] }));
    await Reflect.apply(saveLayout!, work, [printPath!]);
    if (import.meta.env.DEV)
      nativeTraceEvent(nativeTrace, 'SaveCopyAs.after', () => ({ path: printPath! }));
    copyActive();
    sourceUnchanged();
    const printBytes = readCopy(printPath!);
    checkWorkFile();
    compareSheets(inspectSheets(app, work), layout, 'same');
    await closeAndRestore();

    // Check what survived on disk, including exact AutoFit heights, before exporting.
    const print = await openCopy(printPath!, printBytes, true);
    const checkFiles = () => {
      checkWorkFile();
      check(readCopy(printPath!) === printBytes, '打印副本磁盘字节发生变化。');
    };
    phase = '核对打印副本';
    const beforeExport = inspectSheets(app, print);
    compareSheets(beforeExport, layout, 'same');
    checkFiles();
    copyActive();
    layoutVerified = true;
    if (import.meta.env.DEV)
      nativeTraceEvent(nativeTrace, 'copy.snapshot.before-export', () => ({
        sheets: nativeTraceSheets(beforeExport),
      }));
    phase = '导出 PDF';
    const exportCopy = print.ExportAsFixedFormat;
    check(typeof exportCopy === 'function', '副本导出方法已改变。');
    sourceUnchanged();
    compareSheets(inspectSheets(app, print), layout, 'same');
    checkFiles();
    requireNewPath(target!);
    copyActive();
    exportAttempted = true;
    if (import.meta.env.DEV)
      nativeTraceEvent(nativeTrace, 'ExportAsFixedFormat.before', () => ({
        args: [pdfEnum!, target!, null, null, true, null, null, false],
        undefinedPositions: [2, 3, 5, 6],
      }));
    await Reflect.apply(exportCopy!, print, [
      pdfEnum!,
      target!,
      undefined,
      undefined,
      true,
      undefined,
      undefined,
      false,
    ]);
    if (import.meta.env.DEV)
      nativeTraceEvent(nativeTrace, 'ExportAsFixedFormat.after', () => ({ target: target! }));
    copyActive();
    sourceUnchanged();
    compareSheets(inspectSheets(app, print), layout, 'same');
    checkFiles();
    check(context.exists(fs!, target!), 'PDF 文件尚不能确认存在。');
    const pdf = context.fileBytes(fs!, target!);
    check(
      pdf.startsWith('%PDF-') && /%%EOF\s*$/u.test(pdf.slice(-2048)),
      'PDF 文件未通过字节签名与 EOF 核验。',
    );
    const inspection = wpsSheetPdfClipWarning(pdf);
    if (inspection) {
      const warning = await inspection;
      copyActive();
      sourceUnchanged();
      compareSheets(inspectSheets(app, print), layout, 'same');
      check(context.fileBytes(fs!, target!) === pdf, '核对期间 PDF 已改变。');
      if (warning) throw new Error(warning);
    }
    await closeAndRestore();
    phase = '复核输出文件';
    checkFiles();
    check(context.fileBytes(fs!, target!) === pdf, '关闭副本后 PDF 已改变。');
    sourceActive();
    verifiedPdf = true;
  } catch (error) {
    issue = `${phase}：${error instanceof Error ? error.message : '原生接口未可靠返回。'}`;
    if (import.meta.env.DEV)
      nativeTraceEvent(nativeTrace, 'execution.issue', () => ({ phase, issue: issue! }));
  } finally {
    if (copy && !closeAttempted) {
      try {
        await closeAndRestore();
      } catch (error) {
        cleanupIssue = `${phase}：${error instanceof Error ? error.message : '原生接口未可靠返回。'}`;
        if (import.meta.env.DEV)
          nativeTraceEvent(nativeTrace, 'cleanup.issue', () => ({ phase, issue: cleanupIssue! }));
      }
    }
  }
  if (!issue && !cleanupIssue && verifiedPdf && layoutVerified && closed && restored)
    return receipt(
      'completed',
      `已导出“${target}”，已核对 PDF 文件头和结束标记。已保留工作副本“${workPath}”和打印副本“${printPath}”。打印副本已只读复开，换行和行高与适配结果一致。两个副本均已关闭，已返回原窗口。原稿内容、公式、列宽、行高及磁盘字节与执行前一致。请逐页核对分页、表头、正文和末行。页数相同也可能缺字。`,
    );
  const retained = [
    copyAttempted ? `请核对可能保留的工作副本“${workPath}”。` : '未请求创建副本或 PDF。',
    printAttempted
      ? `打印副本路径为“${printPath}”。${layoutVerified ? '复开时换行和行高与适配结果一致。' : '尚未确认排版已保存。'}`
      : '',
    openAttempted && !closed ? '副本未能可靠关闭，请在 WPS 中人工核对，勿覆盖原稿。' : '',
  ].join('');
  return receipt(
    'guidance',
    `独立打印副本导出未通过全部核验，不能视为完成。${issue ?? ''}${cleanupIssue ? ` ${cleanupIssue}` : ''}${exportAttempted ? ` PDF 目标可能已有文件：“${target}”，请先人工核对。请逐页核对分页、表头、正文和末行。页数相同也可能缺字。` : ''}${retained}`,
  );
}
