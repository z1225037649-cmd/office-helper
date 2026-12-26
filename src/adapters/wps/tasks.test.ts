import { afterEach, describe, expect, it, vi } from 'vitest';
import { createRuntime } from '../../app/runtime';
import type {
  CellValue,
  ChangeReceipt,
  ExtendedActionPlan,
  NoticeFields,
  SelectionReadOptions,
} from '../../core/contracts';
import { noticeText } from '../../core/extended-actions';
import { autofitColumns, emphasizeHeader } from '../../features/sheet-layout/feature';
import { WpsAdapter } from './adapter';
import { withWpsPrintPreview } from './print-preview';
import { etCells, etPdf } from './sheet-pdf-clipping.test-support';
import { readWpsPrintDiagnostic, WpsTasks } from './tasks';
import type {
  WpsApplication,
  WpsDocument,
  WpsFileSystem,
  WpsPageSetup,
  WpsRange,
  WpsSelection,
  WpsSheet,
  WpsSheetPdfSource,
  WpsSheetCell,
  WpsWorkbook,
  WpsWorksheet,
  WpsWriterPdfSelection,
} from './bridge';

function sheetFixture() {
  const state = {
    values: [
      ['项目', '金额'],
      ['甲', 12],
      ['乙', 7],
    ] as CellValue[][],
    widths: [10, 18],
    wraps: [
      [false, true],
      [true, false],
      [false, true],
    ],
    bold: [false, true],
    merged: false,
    writes: [] as string[],
    selected: [] as number[],
    ignoreWrap: false,
    failWrap: false,
    heights: [18, 24, 30],
    hidden: [false, false, false],
    autoHeight: false,
    ignoreHeight: false,
  };
  const book: WpsWorkbook = { Name: '费用.xlsx', FullName: 'C:\\work\\费用.xlsx', ReadOnly: false };
  const page: WpsPageSetup = {
    PrintArea: '$A$1:$F$20',
    Orientation: 1,
    Zoom: 75,
    FitToPagesWide: 2,
    FitToPagesTall: 3,
  };
  const sheet: WpsWorksheet = {
    Name: '费用',
    Parent: book,
    ProtectContents: false,
    PageSetup: page,
  };
  function cell(r: number, c: number): WpsSheetCell {
    return {
      get Value2() {
        return state.values[r - 1]![c - 1]!;
      },
      get ColumnWidth() {
        return state.widths[c - 1]!;
      },
      set ColumnWidth(value) {
        state.writes.push(`width:${c}`);
        state.widths[c - 1] = value!;
      },
      get MergeCells() {
        return state.merged;
      },
      get WrapText() {
        return state.wraps[r - 1]![c - 1]!;
      },
      set WrapText(value) {
        state.writes.push(`wrap:${r}:${c}`);
        if (!state.ignoreWrap) state.wraps[r - 1]![c - 1] = Boolean(value);
        if (state.autoHeight && !state.hidden[r - 1]) state.heights[r - 1] = 60;
        if (state.failWrap) throw new Error('partial write');
      },
      Font: {
        get Bold() {
          return state.bold[c - 1] ? -1 : 0;
        },
        set Bold(value: number | boolean | undefined) {
          state.writes.push(`bold:${r}:${c}`);
          state.bold[c - 1] = value === -1 || value === true;
        },
      },
      Select: vi.fn(() => {
        state.selected = [r, c];
        app.Selection = {
          Row: range.Row! + r - 1,
          Column: range.Column! + c - 1,
          Rows: { Count: 1 },
          Columns: { Count: 1 },
          Areas: { Count: 1 },
          Worksheet: sheet,
        };
      }),
    };
  }
  const range: WpsSelection = {
    Rows: { Count: 3 },
    Columns: {
      Count: 2,
      AutoFit: vi.fn(() => {
        state.writes.push('autofit');
        state.widths[0] = 20;
      }),
    },
    Areas: { Count: 1 },
    Row: 2,
    Column: 2,
    Address: '$B$2:$C$4',
    Worksheet: sheet,
    Cells: { Item: cell },
    get Value2() {
      return structuredClone(state.values);
    },
  };
  sheet.Range = vi.fn((address) => {
    const row = /^A(\d+)$/u.exec(address);
    if (row) {
      const r = Number(row[1]) - range.Row!;
      if (r < 0 || r >= state.heights.length) throw new Error(`Unexpected row ${address}`);
      return {
        get RowHeight() {
          return state.heights[r];
        },
        set RowHeight(value: number | null | undefined) {
          state.writes.push(`height:${r + 1}`);
          if (!state.ignoreHeight) state.heights[r] = value!;
        },
        EntireRow: {
          get Hidden() {
            return state.hidden[r];
          },
        },
      } as WpsSelection;
    }
    if (address !== '$B$2:$C$4') throw new Error(`Unexpected range ${address}`);
    return range;
  });
  const app: WpsApplication = {
    ActiveWorkbook: book,
    ActiveSheet: sheet,
    Selection: range,
    ActiveWindow: { Hwnd: 9 },
    Enum: {
      xlLandscape: 2,
      xlPortrait: 1,
      xlTypePDF: 0,
      wdExportFormatPDF: 17,
      msoFileDialogSaveAs: 2,
    },
    WorksheetFunction: { IsError: () => false },
  };
  const host = new WpsAdapter('sheet', () => app);
  const preview = () => host.readSelection({ includeSheetLayout: true });
  const printPreview = () =>
    host.readSelection({ includeSheetLayout: true, includePrintSettings: true });
  return { state, app, book, sheet, range, page, host, preview, printPreview };
}

function sheetTaskFixture() {
  const f = sheetFixture();
  const invalidateText = vi.fn();
  const documentId = (app: WpsApplication) =>
    app.ActiveWorkbook!.FullName || app.ActiveWorkbook!.Name;
  const readSelection = async (options?: SelectionReadOptions) => ({
    ...(await f.host.readSelection(options)),
    documentId: documentId(f.app),
  });
  const tasks = new WpsTasks({
    kind: 'sheet',
    application: () => f.app,
    documentId,
    readSelection,
    invalidateText,
  });
  const preview = () => readSelection({ includeSheetLayout: true });
  return { ...f, tasks, invalidateText, preview };
}

const wrapPreservationMessage =
  '当前 WPS 的行高模式无法可靠保留与恢复，助手未执行本次自动换行或恢复。请使用 WPS 原生自动换行或撤销，并核对行高。';

async function retainedWrapFixture() {
  const f = sheetTaskFixture();
  const before = await f.preview();
  const beforeRows = f.state.heights.map((height, r) => ({
    height,
    hidden: f.state.hidden[r]!,
  }));
  f.state.wraps = f.state.wraps.map((row) => row.map(() => true));
  f.state.heights = [60, 60, 60];
  const after = await f.preview();
  const receipt: ChangeReceipt = {
    token: 'wps-task:retained-wrap',
    message: '历史换行凭据',
    canUndo: true,
    outcome: 'completed',
  };
  // A receipt created by the old implementation can outlive a capability guard.
  // Construct its confirmed state without executing the unsafe WrapText setter.
  const change = {
    token: receipt.token,
    documentId: before.documentId,
    range: f.range,
    address: f.range.Address,
    values: structuredClone(before.values),
    before: before.sheetLayout,
    after: after.sheetLayout,
    type: 'sheet.wrap',
    beforeRows,
    afterRows: f.state.heights.map((height, r) => ({ height, hidden: f.state.hidden[r]! })),
  };
  Reflect.set(f.tasks, 'change', change);
  return { ...f, receipt, change };
}

function files(app: WpsApplication) {
  const data = new Map<string, string>([['C:\\work\\费用.xlsx', 'PK\u0003\u0004source']]);
  const folders = new Set(['C:\\out', 'C:\\work']);
  const fs = {
    Exists: vi.fn((path: string) => data.has(path) || folders.has(path)),
    readAsBinaryString: vi.fn((path: string) => data.get(path)),
    copyFileSync: vi.fn((source: string, target: string) => {
      data.set(target, data.get(source)!);
    }),
    readdirSync: vi.fn((path: string): unknown => {
      if (!folders.has(path)) throw new Error('not a directory');
      return [];
    }),
  };
  app.FileSystem = fs;
  const open = vi.fn();
  app.OAAssist = { ShellExecute: open };
  return { data, folders, fs, open };
}

function pdfFixture() {
  const f = sheetFixture();
  const v = files(f.app);
  // Deliberately nonstandard enum values prove that export never guesses them.
  f.app.Enum!.xlSheetVisible = 47;
  f.app.Enum!.xlTypePDF = 91;
  f.sheet.Visible = 47;
  f.app.ActiveWindow!.SelectedSheets = { Count: 1, Item: () => f.sheet };
  const sheets: WpsSheet[] = [
    f.sheet,
    { Name: '附表', Parent: f.book, Visible: 47 },
    { Name: '图表页', Parent: f.book, Visible: 47 },
  ];
  const item = vi.fn((index: number) => sheets[index - 1]!);
  f.book.Sheets = {
    get Count() {
      return sheets.length;
    },
    Item: item,
  };
  const exportPdf = vi.fn((_type: number, path: string) => {
    v.data.set(path, '%PDF-1.7\nwhole workbook\n%%EOF\n');
  });
  f.book.ExportAsFixedFormat = exportPdf;
  const show = vi.fn(() => -1);
  f.app.FileDialog = vi.fn(() => ({
    InitialFileName: '',
    Title: '',
    ButtonName: '',
    Show: show,
    SelectedItems: { Count: 1, Item: () => 'C:\\out\\输出.pdf' },
  }));
  return { ...f, ...v, sheets, item, exportPdf, show };
}

const fields: NoticeFields = {
  title: '活动通知',
  time: '明天上午九点',
  location: '会议室',
  body: '请准时参加。\n请携带材料。',
  contact: '办公室',
};

function textFixture() {
  let sourceText = '原始正文\r';
  let sourceWrites = 0;
  const source: WpsDocument = {
    Name: '原稿.docx',
    FullName: 'C:\\work\\原稿.docx',
    ReadOnly: false,
    ProtectionType: -1,
    Saved: true,
  };
  source.Content = {
    Document: source,
    get Text() {
      return sourceText;
    },
    set Text(value) {
      sourceWrites++;
      sourceText = value;
    },
  };
  const target: WpsDocument = { Name: '文档2', ReadOnly: false, ProtectionType: -1 };
  let targetText = '\r';
  target.Content = {
    Document: target,
    get Text() {
      return targetText;
    },
    set Text(value) {
      targetText = value + '\r';
    },
  };
  const app: WpsApplication = {
    ActiveDocument: source,
    ActiveWindow: { Hwnd: 8 },
    Enum: { wdExportFormatPDF: 17, wdMainTextStory: 41 },
    Selection: { Start: 0, End: 4, Text: '原始正文', Font: { Size: 12, Bold: 0 } },
  };
  const range: WpsRange = {
    Text: '原始正文',
    Start: 0,
    End: 4,
    StoryType: 41,
    Font: app.Selection!.Font as WpsRange['Font'],
    Document: source,
    get Duplicate() {
      return this;
    },
  };
  app.Selection!.Range = range;
  const add = vi.fn(() => {
    app.ActiveDocument = target;
    return target;
  });
  app.Documents = { Add: add };
  const host = new WpsAdapter('text', () => app);
  return { app, source, target, add, host, sourceWrites: () => sourceWrites };
}

describe('WPS 扩展格式和逐属性安全恢复', () => {
  it.each(['sheet.autofit', 'sheet.header', 'sheet.print'] as const)(
    '%s 同名工作表替换后不写入副本或在后台恢复原表',
    async (type) => {
      const f = sheetFixture();
      const copy = sheetFixture();
      const preview = type === 'sheet.print' ? f.printPreview : f.preview;
      const before = await preview();
      const activate = (source: typeof f) => {
        f.app.ActiveSheet = source.sheet;
        f.app.Selection = source.range;
      };
      const originalPage = { ...copy.page };
      activate(copy);
      await expect(f.host.apply({ type }, before)).rejects.toMatchObject({
        code: 'STALE_SELECTION',
      });
      expect(copy.state.writes).toEqual([]);
      expect(copy.page).toEqual(originalPage);
      activate(f);
      const receipt = await f.host.apply({ type }, before);
      const applied = { ...f.page };
      f.state.writes = [];
      activate(copy);
      await expect(f.host.undo(receipt)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
      expect(f.state.writes).toEqual([]);
      expect(f.page).toEqual(applied);
      activate(f);
      await f.host.undo(receipt);
      expect(await preview()).toEqual(before);
    },
  );

  it('读取固定范围时返回同名副本，首写之前拒绝', async () => {
    const f = sheetFixture();
    const copy = sheetFixture();
    const before = await f.preview();
    f.sheet.Range = () => copy.range;
    await expect(f.host.apply({ type: 'sheet.header' }, before)).rejects.toMatchObject({
      code: 'STALE_SELECTION',
    });
    expect(copy.state.writes).toEqual([]);
    expect(f.state.writes).toEqual([]);
  });

  it.each(['ActiveSheet', 'Worksheet', 'both'] as const)(
    '旧桥每次重新生成 %s 代理时，能核对并恢复原范围',
    async (proxy) => {
      const f = sheetFixture();
      if (proxy !== 'Worksheet')
        Object.defineProperty(f.app, 'ActiveSheet', { get: () => new Proxy(f.sheet, {}) });
      if (proxy !== 'ActiveSheet')
        Object.defineProperty(f.range, 'Worksheet', { get: () => new Proxy(f.sheet, {}) });
      const before = await f.preview();
      expect(!!before.sheetInstanceId).toBe(proxy !== 'both');
      const receipt = await f.host.apply({ type: 'sheet.header' }, before);
      await f.host.undo(receipt);
      expect(await f.preview()).toEqual(before);
    },
  );

  it('仅选区归属引用稳定时，同名副本不能接管写入或在后台撤回', async () => {
    const f = sheetFixture();
    const copy = sheetFixture();
    let active = f;
    Object.defineProperty(f.app, 'ActiveSheet', { get: () => new Proxy(active.sheet, {}) });
    Object.defineProperty(f.app, 'Selection', { get: () => active.range });
    const before = await f.preview();
    active = copy;
    await expect(f.host.apply({ type: 'sheet.header' }, before)).rejects.toMatchObject({
      code: 'STALE_SELECTION',
    });
    expect(copy.state.writes).toEqual([]);
    active = f;
    const receipt = await f.host.apply({ type: 'sheet.header' }, before);
    f.state.writes = [];
    active = copy;
    await expect(f.host.undo(receipt)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(f.state.writes).toEqual([]);
    active = f;
    await f.host.undo(receipt);
    expect(await f.preview()).toEqual(before);
  });

  afterEach(() => {
    vi.unstubAllEnvs();
  });

  it.each(['standard', 'mixed', 'hidden', 'all-hidden', 'already-wrapped'] as const)(
    '行高模式无法保持时 %s 选区在清凭据及首写前拒绝换行',
    async (mode) => {
      const f = sheetTaskFixture();
      if (mode === 'standard' || mode === 'already-wrapped') f.state.heights = [15, 15, 15];
      if (mode === 'hidden') {
        f.state.hidden[1] = true;
        f.state.heights[1] = 0;
      }
      if (mode === 'all-hidden') {
        f.state.hidden = [true, true, true];
        f.state.heights = [0, 0, 0];
      }
      if (mode === 'already-wrapped')
        f.state.wraps = f.state.wraps.map((row) => row.map(() => true));
      f.state.autoHeight = true;
      f.state.failWrap = true;
      const before = await f.preview();
      const heights = [...f.state.heights];
      const hidden = [...f.state.hidden];
      const clear = vi.spyOn(f.tasks, 'clear');
      await expect(f.tasks.apply({ type: 'sheet.wrap' }, before)).rejects.toMatchObject({
        code: 'UNAVAILABLE',
        message: wrapPreservationMessage,
      });
      expect(f.state.writes).toEqual([]);
      expect(clear).not.toHaveBeenCalled();
      expect(f.invalidateText).not.toHaveBeenCalled();
      expect(await f.preview()).toEqual(before);
      expect(f.state.heights).toEqual(heights);
      expect(f.state.hidden).toEqual(hidden);
      expect(f.range.Columns!.AutoFit).not.toHaveBeenCalled();
      expect(f.sheet.Range).not.toHaveBeenCalledWith(expect.stringMatching(/^A\d+$/u));
    },
  );

  it.each(['DEV', 'production'] as const)(
    '%s 换行拒绝使用固定文案且不泄露来源或内容',
    async (mode) => {
      vi.stubEnv('DEV', mode === 'DEV');
      const f = sheetTaskFixture();
      f.book.FullName = 'C:\\private\\SOURCE_SECRET.xlsx';
      f.state.values[1]![0] = 'CELL_SECRET';
      const failure = await f.tasks
        .apply({ type: 'sheet.wrap' }, await f.preview())
        .catch((error: unknown) => error);
      expect(failure).toMatchObject({ code: 'UNAVAILABLE', message: wrapPreservationMessage });
      expect(JSON.stringify(failure)).not.toMatch(/private|SOURCE_SECRET|CELL_SECRET/u);
      expect(f.state.writes).toEqual([]);
      expect(f.invalidateText).not.toHaveBeenCalled();
    },
  );

  it.each(['resized', 'same-numeric-height', 'hidden', 'all-hidden'] as const)(
    '匹配的历史换行凭据 %s 仍在恢复首写前拒绝并保留',
    async (mode) => {
      const f = await retainedWrapFixture();
      if (mode === 'same-numeric-height') {
        f.state.heights = f.change.beforeRows.map((row) => row.height);
        f.change.afterRows = structuredClone(f.change.beforeRows);
      }
      if (mode === 'hidden' || mode === 'all-hidden') {
        f.state.hidden = mode === 'all-hidden' ? [true, true, true] : [false, true, false];
        for (let r = 0; r < f.state.hidden.length; r++) {
          if (!f.state.hidden[r]) continue;
          f.state.heights[r] = 0;
          f.change.beforeRows[r] = { height: 0, hidden: true };
          f.change.afterRows[r] = { height: 0, hidden: true };
        }
      }
      const before = await f.preview();
      const heights = [...f.state.heights];
      const hidden = [...f.state.hidden];
      const clear = vi.spyOn(f.tasks, 'clear');
      for (let attempt = 0; attempt < 2; attempt++) {
        await expect(f.tasks.undo(f.receipt)).rejects.toMatchObject({
          code: 'UNAVAILABLE',
          message: wrapPreservationMessage,
        });
        expect(Reflect.get(f.tasks, 'change')).toBe(f.change);
      }
      expect(f.state.writes).toEqual([]);
      expect(clear).not.toHaveBeenCalled();
      expect(f.invalidateText).not.toHaveBeenCalled();
      expect(await f.preview()).toEqual(before);
      expect(f.state.heights).toEqual(heights);
      expect(f.state.hidden).toEqual(hidden);
      expect(f.sheet.Range).not.toHaveBeenCalledWith(expect.stringMatching(/^A\d+$/u));
    },
  );

  it.each(['token', 'document', 'ownership', 'sheet', 'values', 'address'] as const)(
    '历史换行凭据仍先核对 %s 并零写入',
    async (what) => {
      const f = await retainedWrapFixture();
      if (what === 'token') f.receipt.token = 'wps-task:another-receipt';
      if (what === 'document') f.book.FullName = 'C:\\work\\other.xlsx';
      if (what === 'ownership')
        f.sheet.Parent = { Name: 'other.xlsx', FullName: 'C:\\work\\other.xlsx' };
      if (what === 'sheet') f.app.ActiveSheet = { Name: '另一工作表' };
      if (what === 'values') f.state.values[1]![1] = 999;
      if (what === 'address') f.range.Address = '$F$2:$G$4';
      const clear = vi.spyOn(f.tasks, 'clear');
      await expect(f.tasks.undo(f.receipt)).rejects.toMatchObject({
        code: what === 'token' ? 'EXPIRED_TASK' : 'STALE_SELECTION',
      });
      expect(f.state.writes).toEqual([]);
      expect(clear).not.toHaveBeenCalled();
      expect(Reflect.get(f.tasks, 'change')).toBe(f.change);
    },
  );

  it('版式和打印状态只按需读取，原始混合格式逐列逐格保存', async () => {
    const { host, preview, printPreview } = sheetFixture();
    expect(await host.readSelection()).not.toHaveProperty('sheetLayout');
    expect(await host.readSelection()).not.toHaveProperty('printSettings');
    expect((await preview()).sheetLayout).toEqual({
      columnWidths: [10, 18],
      widthUnit: 'characters',
      wrapText: [
        [false, true],
        [true, false],
        [false, true],
      ],
      headerBold: [false, true],
      merged: false,
      protected: false,
      firstRow: 1,
      firstColumn: 1,
      sheetName: '费用',
    });
    expect((await printPreview()).printSettings).toMatchObject({
      available: true,
      zoom: 75,
      fitTall: 3,
    });
  });

  it.each([
    { address: '$B$3:$F$10', row: 3, column: 2, rows: 8, columns: 5 },
    { address: '$A$1', row: 1, column: 1, rows: 1, columns: 1 },
  ])('$address 布局转换为零基坐标，预览显示原工作表行列', async (geometry) => {
    const f = sheetFixture();
    const { address, row, column, rows, columns } = geometry;
    f.range.Address = address;
    f.range.Row = row;
    f.range.Column = column;
    f.range.Rows!.Count = rows;
    f.range.Columns!.Count = columns;
    f.state.values = Array.from({ length: rows }, (_, r) =>
      Array.from({ length: columns }, (_, c) => `${r + 1}:${c + 1}`),
    );
    f.state.widths = Array.from({ length: columns }, (_, c) => 10 + c);
    f.state.wraps = Array.from({ length: rows }, () =>
      Array.from({ length: columns }, () => false),
    );
    f.state.bold = Array.from({ length: columns }, () => false);
    const cells = vi.spyOn(f.range.Cells!, 'Item');

    const snapshot = await f.preview();
    expect(snapshot.sheetLayout).toMatchObject({
      firstRow: row - 1,
      firstColumn: column - 1,
    });
    expect(
      Array.from(autofitColumns.prepare(snapshot).summary.matchAll(/工作表第 (\d+) 列/g), (match) =>
        Number(match[1]),
      ),
    ).toEqual(Array.from({ length: columns }, (_, c) => column + c));
    expect(emphasizeHeader.prepare(snapshot).summary).toContain(`工作表第 ${row} 行`);
    expect(cells).toHaveBeenNthCalledWith(1, 1, 1);
    expect(cells).toHaveBeenLastCalledWith(rows, columns);
    expect(f.state.writes).toEqual([]);
  });

  it.each(['sheet.autofit', 'sheet.header'] as const)(
    '%s 执行并恢复原属性，保留其他属性后续修改',
    async (type) => {
      const f = sheetFixture();
      const before = await f.preview();
      const receipt = await f.host.apply({ type }, before);
      expect(receipt).toMatchObject({ outcome: 'completed', canUndo: true });
      if (type === 'sheet.autofit') f.state.bold[0] = true;
      else f.state.widths[0] = 29;
      f.app.Selection = { ...f.range, Address: '$F$2:$G$4', Column: 6 };
      await f.host.undo(receipt);
      if (type === 'sheet.autofit') {
        expect(f.state.widths).toEqual([10, 18]);
        expect(f.state.bold).toEqual([true, true]);
      } else {
        expect(f.state.widths).toEqual([29, 18]);
        expect(f.state.bold).toEqual(before.sheetLayout!.headerBold);
      }
      expect(f.state.values).toEqual(before.values);
      await expect(f.host.undo(receipt)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
    },
  );

  it.each(['sheet.autofit', 'sheet.header', 'sheet.print'] as const)(
    '%s 恢复时读取原值期间切换工作簿，必须在首写前拒绝且可回原簿重试',
    async (type) => {
      const f = sheetFixture();
      const before = type === 'sheet.print' ? await f.printPreview() : await f.preview();
      const receipt = await f.host.apply({ type }, before);
      const applied = { ...f.page };
      f.state.writes = [];
      vi.spyOn(f.range, 'Value2', 'get').mockImplementationOnce(() => {
        f.app.ActiveWorkbook = { ...f.book, FullName: 'C:\\other\\费用.xlsx' };
        return structuredClone(f.state.values);
      });
      const error = await f.host.undo(receipt).catch((cause: unknown) => cause);
      expect({ writes: f.state.writes, page: f.page }).toEqual({ writes: [], page: applied });
      expect(error).toMatchObject({ code: 'STALE_SELECTION' });
      f.app.ActiveWorkbook = f.book;
      await f.host.undo(receipt);
      expect(await (type === 'sheet.print' ? f.printPreview() : f.preview())).toEqual(before);
    },
  );

  it.each(['sheet', 'address', 'parent', 'rows', 'protected'] as const)(
    '恢复读取原值时 %s 发生变化，不写入原范围',
    async (what) => {
      const f = sheetFixture();
      const receipt = await f.host.apply({ type: 'sheet.header' }, await f.preview());
      f.state.writes = [];
      vi.spyOn(f.range, 'Value2', 'get').mockImplementationOnce(() => {
        if (what === 'sheet') f.app.ActiveSheet = { ...f.sheet, Name: '其他' };
        if (what === 'address') f.range.Address = '$F$2:$G$4';
        if (what === 'parent') f.range.Parent = { ...f.sheet, Name: '其他' };
        if (what === 'rows') f.range.Rows!.Count = 2;
        if (what === 'protected') f.sheet.ProtectContents = true;
        return structuredClone(f.state.values);
      });
      const error = await f.host.undo(receipt).catch((cause: unknown) => cause);
      expect(f.state.writes).toEqual([]);
      expect(error).toMatchObject({ code: 'STALE_SELECTION' });
    },
  );

  it('恢复读取页面设置时切换窗口，保留本次设置与可重试凭据', async () => {
    const f = sheetFixture();
    const before = await f.printPreview();
    const receipt = await f.host.apply({ type: 'sheet.print' }, before);
    const applied = { ...f.page };
    let tall = f.page.FitToPagesTall;
    Object.defineProperty(f.page, 'FitToPagesTall', {
      configurable: true,
      get() {
        f.app.ActiveWindow = { Hwnd: 12 };
        return tall;
      },
      set(value) {
        tall = value;
      },
    });
    const error = await f.host.undo(receipt).catch((cause: unknown) => cause);
    expect(f.page).toEqual(applied);
    expect(error).toMatchObject({ code: 'STALE_SELECTION' });
    Object.defineProperty(f.page, 'FitToPagesTall', { value: tall, writable: true });
    f.app.ActiveWindow = { Hwnd: 9 };
    await f.host.undo(receipt);
    expect(await f.printPreview()).toEqual(before);
  });

  it.each(['sheet', 'book', 'selection'] as const)(
    '执行前检查自适应能力时 %s 改变，拒绝写入',
    async (what) => {
      const f = sheetFixture();
      const before = await f.preview();
      const fit = f.range.Columns!.AutoFit;
      Object.defineProperty(f.range.Columns!, 'AutoFit', {
        get() {
          if (what === 'book')
            f.app.ActiveWorkbook = { ...f.book, FullName: 'C:\\other\\费用.xlsx' };
          if (what === 'sheet') f.app.ActiveSheet = { ...f.sheet, Name: '其他' };
          if (what === 'selection') f.app.Selection = { ...f.range, Address: '$F$2:$G$4' };
          return fit;
        },
      });
      const error = await f.host
        .apply({ type: 'sheet.autofit' }, before)
        .catch((cause: unknown) => cause);
      expect(f.state.writes).toEqual([]);
      expect(error).toMatchObject({ code: 'STALE_SELECTION' });
    },
  );

  it('列宽自适应只调用执行前核对过的列对象和方法', async () => {
    const f = sheetFixture();
    const before = await f.preview();
    const columns = f.range.Columns!;
    const fit = columns.AutoFit!;
    const other = { Count: 2, AutoFit: vi.fn() };
    const checked = vi.fn(function (this: typeof columns) {
      expect(this).toBe(columns);
      fit();
    });
    Object.defineProperty(columns, 'AutoFit', {
      get() {
        f.range.Columns = other;
        return checked;
      },
    });
    const receipt = await f.host.apply({ type: 'sheet.autofit' }, before);
    expect(other.AutoFit).not.toHaveBeenCalled();
    expect(checked).toHaveBeenCalledOnce();
    expect(f.state.widths).toEqual([20, 18]);
    await f.host.undo(receipt);
    expect(f.state.widths).toEqual([10, 18]);
  });

  it('恢复不写入本次原本未改变的列、单元格或表头', async () => {
    for (const type of ['sheet.autofit', 'sheet.header'] as const) {
      const f = sheetFixture();
      const receipt = await f.host.apply({ type }, await f.preview());
      if (type === 'sheet.autofit') f.state.widths[1] = 31;
      else f.state.bold[1] = false;
      f.state.writes = [];
      await f.host.undo(receipt);
      if (type === 'sheet.autofit') {
        expect(f.state.widths).toEqual([10, 31]);
        expect(f.state.writes).toEqual(['width:1']);
      } else {
        expect(f.state.bold).toEqual([false, false]);
        expect(f.state.writes).toEqual(['bold:1:1']);
      }
    }
  });

  it.each(['sheet.autofit', 'sheet.header'] as const)(
    '%s 恢复前发现目标属性冲突则零写入',
    async (type) => {
      const f = sheetFixture();
      const receipt = await f.host.apply({ type }, await f.preview());
      if (type === 'sheet.autofit') f.state.widths[0] = 25;
      else f.state.bold[0] = false;
      f.state.writes = [];
      await expect(f.host.undo(receipt)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
      expect(f.state.writes).toEqual([]);
    },
  );

  it.each(['values', 'layout', 'position', 'document'] as const)(
    '预览后 %s 改变拒绝写入',
    async (what) => {
      const f = sheetFixture();
      const before = await f.preview();
      if (what === 'values') f.state.values[1]![1] = 999;
      if (what === 'layout') f.state.widths[1] = 23;
      if (what === 'position') f.app.Selection = { ...f.range, Address: '$D$2:$E$4' };
      if (what === 'document') f.book.FullName = 'C:\\work\\other.xlsx';
      await expect(f.host.apply({ type: 'sheet.wrap' }, before)).rejects.toMatchObject({
        code: 'STALE_SELECTION',
      });
      expect(f.state.writes).toEqual([]);
    },
  );

  it.each([
    'merged',
    'protected',
    'readonly',
    'areas',
    'missing-cells',
    'missing-protection',
    'missing-autofit',
  ] as const)('拒绝 %s 并保持零写入', async (what) => {
    const f = sheetFixture();
    if (what === 'merged') f.state.merged = true;
    if (what === 'protected') f.sheet.ProtectContents = true;
    if (what === 'readonly') f.book.ReadOnly = true;
    if (what === 'areas') f.range.Areas!.Count = 2;
    if (what === 'missing-cells') f.range.Cells = undefined;
    if (what === 'missing-protection') f.sheet.ProtectContents = undefined;
    if (what === 'missing-autofit') f.range.Columns!.AutoFit = undefined;
    await expect(
      (async () => f.host.apply({ type: 'sheet.autofit' }, await f.preview()))(),
    ).rejects.toMatchObject({ code: 'UNAVAILABLE' });
    expect(f.state.writes).toEqual([]);
  });

  it('固定目标必须与原始选区匹配', async () => {
    const f = sheetFixture();
    const before = await f.preview();
    f.sheet.Range = () => ({ ...f.range, Address: '$D$2:$E$4' });
    await expect(f.host.apply({ type: 'sheet.header' }, before)).rejects.toMatchObject({
      code: 'STALE_SELECTION',
    });
    expect(f.state.writes).toEqual([]);
  });

  it.each(['partial', 'ignored'] as const)(
    '原生 %s 换行写入不会触发，拒绝后旧列宽凭证仍可恢复',
    async (mode) => {
      const f = sheetFixture();
      const old = await f.host.apply({ type: 'sheet.autofit' }, await f.preview());
      f.state.failWrap = mode === 'partial';
      f.state.ignoreWrap = mode === 'ignored';
      f.state.writes = [];
      await expect(f.host.apply({ type: 'sheet.wrap' }, await f.preview())).rejects.toMatchObject({
        code: 'UNAVAILABLE',
        message: wrapPreservationMessage,
      });
      expect(f.state.writes).toEqual([]);
      await f.host.undo(old);
      expect(f.state.widths).toEqual([10, 18]);
    },
  );

  it('普通读取保留非有限数值；格式写入另行拒绝', async () => {
    const f = sheetFixture();
    f.state.values[1]![1] = NaN;
    expect((await f.host.readSelection({ includeCellTypes: true })).cellTypes?.[1]?.[1]).toBe(
      'unknown',
    );
    await expect(f.host.apply({ type: 'sheet.wrap' }, await f.preview())).rejects.toMatchObject({
      code: 'UNAVAILABLE',
    });
    expect(f.state.writes).toEqual([]);
  });
});

describe('WPS 扩展边界补充', () => {
  it('null与NaN不能因JSON序列化相同而通过固定范围核验', async () => {
    const f = sheetFixture();
    f.state.values[1]![1] = null;
    const before = await f.preview();
    const readRange = f.sheet.Range!;
    f.sheet.Range = (address) => {
      const result = readRange(address);
      f.state.values[1]![1] = NaN;
      return result;
    };
    await expect(f.host.apply({ type: 'sheet.wrap' }, before)).rejects.toMatchObject({
      code: 'STALE_SELECTION',
    });
    expect(f.state.writes).toEqual([]);
  });

  it('结果文件夹只有经目录接口确认后才提供与执行打开动作', async () => {
    const f = sheetFixture();
    const v = files(f.app);
    f.book.SaveCopyAs = (path) => {
      v.data.set(path, 'PK\u0003\u0004copy');
    };
    const receipt = await f.host.apply(
      { type: 'document.saveCopy', fileName: '副本.xlsx', folder: 'C:\\out' },
      await f.host.readSelection(),
    );
    v.fs.readdirSync.mockReturnValue(undefined);
    await expect(f.host.openResult(receipt.actions![1]!.id)).rejects.toMatchObject({
      code: 'UNAVAILABLE',
    });
    expect(v.open).not.toHaveBeenCalled();
    f.app.FileSystem!.readdirSync = undefined;
    const next = await f.host.apply(
      { type: 'document.saveCopy', fileName: '另一副本.xlsx', folder: 'C:\\out' },
      await f.host.readSelection(),
    );
    expect(next.actions?.map((action) => action.label)).toEqual(['打开结果']);
  });

  it('通知正文兼容CRLF输入，不制造多余空行', async () => {
    const f = textFixture();
    await f.host.apply(
      { type: 'document.notice', fields: { ...fields, body: '第一行\r\n第二行' } },
      await f.host.readSelection(),
    );
    expect(f.target.Content!.Text).toContain('第一行\r第二行');
    expect(f.target.Content!.Text).not.toContain('第一行\r\r第二行');
  });

  it('原生Select被忽略时不报告定位成功', async () => {
    const f = sheetFixture();
    const before = await f.host.readSelection();
    const item = f.range.Cells!.Item;
    f.range.Cells = { Item: (row, column) => ({ ...item(row, column), Select: vi.fn() }) };
    await expect(f.host.locate(before, 1, 0)).rejects.toMatchObject({ code: 'UNAVAILABLE' });
  });
});

describe('WPS 页面设置与原生打印预览指引', () => {
  function nativeScaleFixture(automaticHeight: 0 | false | 1) {
    const f = sheetFixture();
    f.page.PrintArea = '$B$3:$D$6';
    f.page.Zoom = 85;
    const original = { ...f.page };
    const current: Partial<Record<keyof WpsPageSetup, unknown>> = { ...original };
    const writes: { property: keyof WpsPageSetup; value: unknown }[] = [];
    for (const property of [
      'PrintArea',
      'Orientation',
      'Zoom',
      'FitToPagesWide',
      'FitToPagesTall',
    ] as const)
      Object.defineProperty(f.page, property, {
        enumerable: true,
        configurable: true,
        get: () => current[property],
        set(value: unknown) {
          writes.push({ property, value });
          current[property] = value;
          // Model the observed false -> 1 bridge shape and linked scaling setters.
          if (property === 'FitToPagesTall')
            current.FitToPagesTall = value === false ? 1 : value === 0 ? automaticHeight : value;
          if ((property === 'Zoom' && value === false) || property === 'FitToPagesWide')
            current.FitToPagesTall = 1;
        },
      });
    return { ...f, original, current, writes };
  }

  it.each([0, false] as const)(
    '原生形态false写成1时仅写数字0，严格接受自动页高读回%s且数值Zoom最后恢复',
    async (automaticHeight) => {
      const f = nativeScaleFixture(automaticHeight);
      f.page.FitToPagesTall = false;
      expect(f.page.FitToPagesTall).toBe(1);
      f.current.FitToPagesTall = 3;
      f.writes.length = 0;
      const before = await f.printPreview();
      const receipt = await f.host.apply({ type: 'sheet.print' }, before);
      expect(receipt).toMatchObject({ outcome: 'completed', canUndo: true });
      expect(f.writes).toStrictEqual([
        { property: 'PrintArea', value: '$B$2:$C$4' },
        { property: 'Orientation', value: 2 },
        { property: 'Zoom', value: false },
        { property: 'FitToPagesWide', value: 1 },
        { property: 'FitToPagesTall', value: 0 },
      ]);
      expect(f.page.FitToPagesTall).toBe(automaticHeight);
      expect((await f.printPreview()).printSettings).toMatchObject({ fitTall: 0, zoom: false });
      f.writes.length = 0;
      await f.host.undo(receipt);
      expect(f.writes).toStrictEqual([
        { property: 'PrintArea', value: f.original.PrintArea },
        { property: 'Orientation', value: 1 },
        { property: 'Zoom', value: false },
        { property: 'FitToPagesWide', value: 2 },
        { property: 'FitToPagesTall', value: 3 },
        { property: 'Zoom', value: 85 },
      ]);
      expect({ ...f.page }).toStrictEqual(f.original);
      expect(await f.printPreview()).toStrictEqual(before);
    },
  );

  it('数字0仍被原生读成1时严格失败，不提供成功、恢复或打印预览入口', async () => {
    const f = nativeScaleFixture(1);
    const preview = vi.fn();
    const print = vi.fn();
    Object.assign(f.sheet, { PrintPreview: preview, PrintOut: print });
    const { runner } = createRuntime(withWpsPrintPreview(f.host, () => f.app));
    const task = await runner.prepare('sheet.print');
    const failure: unknown = await runner.execute(task.id).catch((error: unknown) => error);
    expect(failure).toMatchObject({ code: 'INVALID_PLAN' });
    expect(readWpsPrintDiagnostic(failure)).toMatchObject({
      stage: 'print-match',
      property: 'FitToPagesTall',
      writeStep: 5,
      desired: { FitToPagesTall: 0 },
      actual: { FitToPagesTall: 1 },
    });
    expect(runner.canUndo).toBe(false);
    expect(runner.history).toHaveLength(0);
    expect(f.writes).toHaveLength(5);
    expect(preview).not.toHaveBeenCalled();
    expect(print).not.toHaveBeenCalled();
  });

  it('恢复fit宽度时重申未改变页高的后续值，避免缩放联动覆盖独立编辑', async () => {
    const f = nativeScaleFixture(0);
    f.current.FitToPagesTall = false;
    const receipt = await f.host.apply({ type: 'sheet.print' }, await f.printPreview());
    f.current.FitToPagesTall = 5;
    f.writes.length = 0;
    await f.host.undo(receipt);
    expect(f.writes.slice(-4)).toStrictEqual([
      { property: 'Zoom', value: false },
      { property: 'FitToPagesWide', value: 2 },
      { property: 'FitToPagesTall', value: 5 },
      { property: 'Zoom', value: 85 },
    ]);
    expect(f.page.FitToPagesTall).toBe(5);
    expect(f.page.Zoom).toBe(85);
  });

  it('原有自动页宽用数字0恢复并按自动语义读回，不把1误当自动', async () => {
    const f = nativeScaleFixture(0);
    f.current.FitToPagesWide = false;
    const before = await f.printPreview();
    const receipt = await f.host.apply({ type: 'sheet.print' }, before);
    f.writes.length = 0;
    await f.host.undo(receipt);
    expect(f.writes).toContainEqual({ property: 'FitToPagesWide', value: 0 });
    expect(f.page.FitToPagesWide).toBe(0);
    expect(await f.printPreview()).toStrictEqual(before);
  });

  it('带原生预览入口的宿主可依次恢复打印设置、表头和列宽', async () => {
    const f = sheetFixture();
    const { runner } = createRuntime(withWpsPrintPreview(f.host, () => f.app));
    const before = await f.printPreview();
    const first = await runner.prepare('sheet.autofit');
    await runner.execute(first.id);
    await runner.execute((await runner.prepare('sheet.header')).id);
    await runner.execute((await runner.prepare('sheet.print')).id);
    expect(runner.undoHistory.map(({ featureId }) => featureId)).toEqual([
      'sheet.print',
      'sheet.header',
      'sheet.autofit',
    ]);
    await runner.undo(first.id);
    expect(await f.printPreview()).toEqual(before);
    expect(runner.canUndo).toBe(false);
  });

  it('真实注册feature只请求打印设置，runner仍能预览、设置并恢复', async () => {
    const f = sheetFixture();
    const { runner } = createRuntime(f.host);
    const original = { ...f.page };
    const before = await f.preview();
    const read = vi.spyOn(f.host, 'readSelection');
    const task = await runner.prepare('sheet.print');
    expect(read).toHaveBeenCalledWith({ includePrintSettings: true });
    expect(task.changesDocument).toBe(true);
    expect(f.page).toEqual(original);
    const result = await runner.execute(task.id);
    expect(result).toMatchObject({
      outcome: 'completed',
      canUndo: true,
      message: expect.stringContaining('Ctrl+P'),
    });
    expect(result.message).toContain('末字');
    expect(f.page).toEqual({
      PrintArea: '$B$2:$C$4',
      Orientation: 2,
      Zoom: false,
      FitToPagesWide: 1,
      FitToPagesTall: 0,
    });
    expect(runner.history).toHaveLength(1);
    await runner.undo();
    expect(f.page).toEqual(original);
    expect(await f.preview()).toEqual(before);
  });

  it.each([
    'cells',
    'areas',
    'wrap',
    'merge',
    'width',
    'bold',
    'position',
    'owner',
    'protection',
    'getter',
  ] as const)('打印缺少可靠布局%s时降级指引，显式布局读取仍拒绝', async (what) => {
    const f = sheetFixture();
    if (what === 'cells') f.range.Cells = undefined;
    if (what === 'areas') f.range.Areas = undefined;
    if (what === 'position') f.range.Row = undefined;
    if (what === 'owner') f.sheet.Parent = undefined;
    if (what === 'protection') f.sheet.ProtectContents = undefined;
    if (what === 'getter')
      Object.defineProperty(f.range, 'Cells', {
        get: () => {
          throw new Error('unsupported');
        },
      });
    if (what === 'wrap' || what === 'merge' || what === 'width' || what === 'bold') {
      const item = f.range.Cells!.Item;
      f.range.Cells!.Item = (row, column) => {
        const cell = item(row, column);
        Object.defineProperty(
          cell,
          { wrap: 'WrapText', merge: 'MergeCells', width: 'ColumnWidth', bold: 'Font' }[what]!,
          { value: undefined },
        );
        return cell;
      };
    }
    const original = { ...f.page };
    const snapshot = await f.host.readSelection({ includePrintSettings: true });
    expect(snapshot.printSettings).toMatchObject({ available: false, reason: expect.any(String) });
    expect(snapshot.sheetLayout).toBeUndefined();
    const explicit = expect(f.host.readSelection({ includeSheetLayout: true })).rejects;
    if (what === 'getter') await explicit.toThrow('unsupported');
    else await explicit.toMatchObject({ code: 'UNAVAILABLE' });
    await expect(
      f.host.readSelection({ includeSheetLayout: true, includePrintSettings: true }),
    ).rejects.toBeDefined();
    const { runner } = createRuntime(f.host);
    const task = await runner.prepare('sheet.print');
    expect(task.changesDocument).toBe(false);
    expect(await runner.execute(task.id)).toMatchObject({
      outcome: 'guidance',
      canUndo: false,
      message: expect.stringContaining('打印预览'),
    });
    expect(runner.history).toHaveLength(0);
    expect(f.page).toEqual(original);
    expect(f.state.writes).toEqual([]);
  });

  it('缺少固定范围接口时真实runner给出指引，不尝试写入', async () => {
    const f = sheetFixture();
    f.sheet.Range = undefined;
    const original = { ...f.page };
    const { runner } = createRuntime(f.host);
    const task = await runner.prepare('sheet.print');
    expect(task.changesDocument).toBe(false);
    expect(await runner.execute(task.id)).toMatchObject({ outcome: 'guidance', canUndo: false });
    expect(f.page).toEqual(original);
    expect(f.state.writes).toEqual([]);
  });

  it('打印预览后布局改变时真实runner拒绝过期设置', async () => {
    const f = sheetFixture();
    const { runner } = createRuntime(f.host);
    const task = await runner.prepare('sheet.print');
    f.state.widths[0] = 24;
    const original = { ...f.page };
    await expect(runner.execute(task.id)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(f.page).toEqual(original);
    expect(f.state.writes).toEqual([]);
  });

  it('当前选区、横向、宽一页高自动，完整读回并恢复原始设置', async () => {
    const f = sheetFixture();
    const original = { ...f.page };
    const receipt = await f.host.apply({ type: 'sheet.print' }, await f.printPreview());
    expect(f.page).toEqual({
      PrintArea: '$B$2:$C$4',
      Orientation: 2,
      Zoom: false,
      FitToPagesWide: 1,
      FitToPagesTall: 0,
    });
    expect(receipt.message).toContain('Ctrl+P');
    f.state.widths[0] = 28;
    await f.host.undo(receipt);
    expect(f.page).toEqual(original);
    expect(f.state.widths[0]).toBe(28);
  });

  it('自动页高的false与0语义等价，未改属性保留用户后续修改', async () => {
    const f = sheetFixture();
    f.page.FitToPagesTall = false;
    expect((await f.printPreview()).printSettings!.fitTall).toBe(0);
    const receipt = await f.host.apply({ type: 'sheet.print' }, await f.printPreview());
    f.page.FitToPagesTall = 5;
    await f.host.undo(receipt);
    expect(f.page.FitToPagesTall).toBe(5);
    expect(f.page.Zoom).toBe(75);
  });

  it('被本次修改的打印属性发生冲突时不恢复', async () => {
    const f = sheetFixture();
    const receipt = await f.host.apply({ type: 'sheet.print' }, await f.printPreview());
    f.page.Orientation = 1;
    const current = { ...f.page };
    await expect(f.host.undo(receipt)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(f.page).toEqual(current);
  });

  it.each(['setup', 'enum'] as const)('缺少 %s 则available:false，返回未更改指引', async (what) => {
    const f = sheetFixture();
    if (what === 'setup') f.sheet.PageSetup = undefined;
    else f.app.Enum = undefined;
    const before = await f.printPreview();
    expect(before.printSettings).toMatchObject({ available: false, reason: expect.any(String) });
    expect(await f.host.apply({ type: 'sheet.print' }, before)).toMatchObject({
      outcome: 'guidance',
      canUndo: false,
    });
    expect(f.page.Zoom).toBe(75);
    expect(f.state.writes).toEqual([]);
  });
});

describe('WPS 打印失败的有界脱敏诊断', () => {
  const properties = [
    'PrintArea',
    'Orientation',
    'Zoom',
    'FitToPagesWide',
    'FitToPagesTall',
  ] as const;
  type Property = (typeof properties)[number];
  const order = ['PrintArea', 'Orientation', 'Zoom', 'FitToPagesWide', 'FitToPagesTall'];
  const message =
    'WPS 可能已部分修改，但读回核对未通过。请检查原范围并使用 WPS 原生撤销；助手没有可用的恢复凭证。';
  const nativeSecret =
    'C:\\private\\source.xlsx https://invalid.test/?token=NATIVE_SECRET CELL_SECRET';
  const desired = {
    PrintArea: '$B$2:$C$4',
    Orientation: 2,
    Zoom: false,
    FitToPagesWide: 1,
    FitToPagesTall: 0,
  };

  function fixture() {
    const f = sheetFixture();
    const original = { ...f.page };
    const current: Record<Property, unknown> = { ...f.page } as Record<Property, unknown>;
    const writes: { property: Property; value: unknown }[] = [];
    const readsAfterWrite: Property[] = [];
    const behavior = {
      failAt: 0,
      ignore: undefined as Property | undefined,
      unreadable: [] as Property[],
      error: new Error(nativeSecret) as unknown,
      afterWrite: undefined as (() => void) | undefined,
    };
    for (const property of properties)
      Object.defineProperty(f.page, property, {
        enumerable: true,
        configurable: true,
        get() {
          if (writes.length) {
            readsAfterWrite.push(property);
            if (behavior.unreadable.includes(property)) throw behavior.error;
          }
          return current[property];
        },
        set(value: unknown) {
          writes.push({ property, value });
          if (writes.length === behavior.failAt) throw behavior.error;
          if (property !== behavior.ignore) current[property] = value;
          behavior.afterWrite?.();
        },
      });
    const preview = vi.fn();
    const print = vi.fn();
    for (const target of [f.app, f.book, f.sheet, f.range])
      Object.assign(target, { PrintPreview: preview, PrintOut: print });
    const noNativeOutput = () => {
      expect(preview).not.toHaveBeenCalled();
      expect(print).not.toHaveBeenCalled();
    };
    return { ...f, original, current, writes, readsAfterWrite, behavior, noNativeOutput };
  }

  it.each([1, 2, 3, 4, 5])(
    '第 %s 步 setter 抛错后立即停写，同一错误穿过真实 runner 和预览包装器且旧恢复作废',
    async (step) => {
      const f = fixture();
      f.behavior.failAt = step;
      f.behavior.error =
        step === 3
          ? new TypeError(nativeSecret)
          : step === 5
            ? new RangeError(nativeSecret)
            : new Error(nativeSecret);
      const apply = f.host.apply.bind(f.host);
      let adapterError: unknown;
      const receipts: Awaited<ReturnType<typeof apply>>[] = [];
      vi.spyOn(f.host, 'apply').mockImplementation(async (plan, expected) => {
        try {
          const receipt = await apply(plan, expected);
          receipts.push(receipt);
          return receipt;
        } catch (error) {
          adapterError = error;
          throw error;
        }
      });
      const { runner } = createRuntime(withWpsPrintPreview(f.host, () => f.app));
      const oldTask = await runner.prepare('sheet.autofit');
      await runner.execute(oldTask.id);
      expect(runner.canUndo).toBe(true);
      const history = runner.history;
      const task = await runner.prepare('sheet.print');
      const error: unknown = await runner.execute(task.id).catch((failure: unknown) => failure);
      expect(error).toBe(adapterError);
      expect(error).toMatchObject({ code: 'INVALID_PLAN', message });
      const diagnostic = readWpsPrintDiagnostic(error);
      expect(diagnostic).toStrictEqual({
        version: 1,
        stage: 'write',
        property: order[step - 1],
        writeStep: step,
        errorKind: step === 3 ? 'type-error' : step === 5 ? 'range-error' : 'host-error',
        before: f.original,
        desired,
        actual: { ...f.current },
      });
      expect(f.writes).toStrictEqual(
        [
          { property: 'PrintArea', value: desired.PrintArea },
          { property: 'Orientation', value: desired.Orientation },
          { property: 'Zoom', value: false },
          { property: 'FitToPagesWide', value: desired.FitToPagesWide },
          { property: 'FitToPagesTall', value: desired.FitToPagesTall },
        ].slice(0, step),
      );
      expect(f.readsAfterWrite).toStrictEqual(properties);
      expect(receipts).toHaveLength(1);
      expect(runner.history).toStrictEqual(history);
      expect(runner.canUndo).toBe(false);
      await expect(runner.undo()).rejects.toMatchObject({ code: 'UNAVAILABLE' });
      await expect(f.host.undo(receipts[0]!)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
      const log = JSON.stringify({ message: (error as Error).message, diagnostic });
      for (const secret of ['private', 'invalid.test', 'NATIVE_SECRET', 'CELL_SECRET', '费用.xlsx'])
        expect(log).not.toContain(secret);
      f.noNativeOutput();
    },
  );

  it.each(properties)('忽略 %s 赋值时指出首个读回差异，不产生成功或恢复凭证', async (property) => {
    const f = fixture();
    f.behavior.ignore = property;
    const { runner } = createRuntime(f.host);
    const task = await runner.prepare('sheet.print');
    const error: unknown = await runner.execute(task.id).catch((failure: unknown) => failure);
    expect(error).toMatchObject({ code: 'INVALID_PLAN', message });
    expect(readWpsPrintDiagnostic(error)).toStrictEqual({
      version: 1,
      stage: 'print-match',
      property,
      writeStep: 5,
      errorKind: 'stale-selection',
      before: f.original,
      desired,
      actual: { ...desired, [property]: f.original[property] },
    });
    expect(f.writes.map((entry) => entry.property)).toStrictEqual(order);
    expect(runner.history).toHaveLength(0);
    expect(runner.canUndo).toBe(false);
    f.noNativeOutput();
  });

  it('写后 getter 抛错时逐项继续读取诊断，失败属性各自为 unknown', async () => {
    const f = fixture();
    f.behavior.unreadable = ['Orientation', 'FitToPagesWide'];
    const error: unknown = await f.host
      .apply({ type: 'sheet.print' }, await f.printPreview())
      .catch((failure: unknown) => failure);
    expect(error).toMatchObject({ code: 'INVALID_PLAN', message });
    expect(readWpsPrintDiagnostic(error)).toStrictEqual({
      version: 1,
      stage: 'print-readback',
      property: 'Orientation',
      writeStep: 5,
      errorKind: 'host-error',
      before: f.original,
      desired,
      actual: { ...desired, Orientation: 'unknown', FitToPagesWide: 'unknown' },
    });
    expect(f.readsAfterWrite).toStrictEqual(['PrintArea', 'Orientation', ...properties]);
    expect(f.writes.map((entry) => entry.property)).toStrictEqual(order);
    f.noNativeOutput();
  });

  it.each(['FitToPagesWide', 'FitToPagesTall'] as const)(
    '%s 写后返回不合法值时指出该属性，保持原校验失败行为',
    async (property) => {
      const f = fixture();
      f.behavior.afterWrite = () => {
        if (f.writes.length === 5) f.current[property] = -1;
      };
      const { runner } = createRuntime(f.host);
      const task = await runner.prepare('sheet.print');
      const error: unknown = await runner.execute(task.id).catch((failure: unknown) => failure);
      expect(error).toMatchObject({ code: 'INVALID_PLAN', message });
      expect(readWpsPrintDiagnostic(error)).toStrictEqual({
        version: 1,
        stage: 'print-readback',
        property,
        writeStep: 5,
        errorKind: 'unavailable',
        before: f.original,
        desired,
        actual: { ...desired, [property]: -1 },
      });
      expect(f.writes.map((entry) => entry.property)).toStrictEqual(order);
      expect(runner.canUndo).toBe(false);
      expect(runner.history).toHaveLength(0);
      f.noNativeOutput();
    },
  );

  it.each([
    ['layout-readback', 'host-error'],
    ['dimensions-readback', 'host-error'],
    ['identity-check', 'stale-selection'],
    ['content-readback', 'stale-selection'],
    ['layout-match', 'stale-selection'],
  ] as const)('%s 失败保留具体阶段，不记录身份或内容', async (stage, errorKind) => {
    const f = fixture();
    if (stage === 'dimensions-readback') {
      let reads = 0;
      Object.defineProperty(f.range.Rows!, 'Count', {
        get() {
          if (f.writes.length === 5 && ++reads === 2) throw f.behavior.error;
          return 3;
        },
      });
    }
    f.behavior.afterWrite = () => {
      if (f.writes.length !== 5) return;
      if (stage === 'layout-readback')
        Object.defineProperty(f.range, 'Cells', {
          get() {
            throw f.behavior.error;
          },
        });
      if (stage === 'identity-check') f.book.FullName = 'C:\\private\\SENSITIVE_SOURCE.xlsx';
      if (stage === 'content-readback') f.state.values[1]![0] = 'SENSITIVE_CELL';
      if (stage === 'layout-match') f.state.widths[0] = 19;
    };
    const { runner } = createRuntime(f.host);
    const task = await runner.prepare('sheet.print');
    const error: unknown = await runner.execute(task.id).catch((failure: unknown) => failure);
    expect(error).toMatchObject({ code: 'INVALID_PLAN', message });
    const diagnostic = readWpsPrintDiagnostic(error);
    expect(diagnostic).toStrictEqual({
      version: 1,
      stage,
      property: 'none',
      writeStep: 5,
      errorKind,
      before: f.original,
      desired,
      actual: desired,
    });
    expect(JSON.stringify(diagnostic)).not.toMatch(/SENSITIVE|private|CELL_SECRET/u);
    expect(runner.history).toHaveLength(0);
    expect(runner.canUndo).toBe(false);
    expect(f.writes.map((entry) => entry.property)).toStrictEqual(order);
    f.noNativeOutput();
  });

  it('含工作簿身份的区域读回不匹配时仅记录 redacted 和有界 A1 目标', async () => {
    const f = fixture();
    f.current.PrintArea = "'[C:\\private\\source.xlsx]SECRET_SHEET'!$A$1:$F$20";
    f.behavior.ignore = 'PrintArea';
    const error: unknown = await f.host
      .apply({ type: 'sheet.print' }, await f.printPreview())
      .catch((failure: unknown) => failure);
    const diagnostic = readWpsPrintDiagnostic(error);
    expect(diagnostic).toStrictEqual({
      version: 1,
      stage: 'print-match',
      property: 'PrintArea',
      writeStep: 5,
      errorKind: 'stale-selection',
      before: { ...f.original, PrintArea: 'redacted' },
      desired,
      actual: { ...desired, PrintArea: 'redacted' },
    });
    expect(JSON.stringify(diagnostic)).not.toMatch(/private|source|SECRET_SHEET/u);
    f.noNativeOutput();
  });

  it('宿主异常对象、非有限数和越界数值均转为有限标记，绝不读取或序列化原始异常', async () => {
    const f = fixture();
    const text = vi.fn(() => nativeSecret);
    const serialize = vi.fn(() => ({ secret: nativeSecret }));
    const native = { toString: text, valueOf: text, toJSON: serialize };
    Object.defineProperties(native, {
      message: { get: text },
      stack: { get: text },
      cause: { get: text },
    });
    f.behavior.error = native;
    f.behavior.failAt = 3;
    f.behavior.afterWrite = () => {
      if (f.writes.length !== 2) return;
      Object.assign(f.current, {
        PrintArea: nativeSecret,
        Orientation: native,
        Zoom: Infinity,
        FitToPagesWide: 1_000_001,
        FitToPagesTall: native,
      });
    };
    const error: unknown = await f.host
      .apply({ type: 'sheet.print' }, await f.printPreview())
      .catch((failure: unknown) => failure);
    expect(error).toMatchObject({ code: 'INVALID_PLAN', message });
    const diagnostic = readWpsPrintDiagnostic(error);
    expect(diagnostic).toStrictEqual({
      version: 1,
      stage: 'write',
      property: 'Zoom',
      writeStep: 3,
      errorKind: 'unknown',
      before: f.original,
      desired,
      actual: {
        PrintArea: 'redacted',
        Orientation: 'unknown',
        Zoom: 'unknown',
        FitToPagesWide: 'unknown',
        FitToPagesTall: 'unknown',
      },
    });
    expect(JSON.stringify(diagnostic)).not.toContain(nativeSecret);
    expect(text).not.toHaveBeenCalled();
    expect(serialize).not.toHaveBeenCalled();
    expect(f.writes).toHaveLength(3);
    expect(f.readsAfterWrite).toStrictEqual(properties);
    f.noNativeOutput();
  });
});

describe('WPS 保存副本、PDF与opaque结果动作', () => {
  it.each(['应用', '文件系统', '工作簿'] as const)(
    '指定目录另存时%s返回新包装器，区分连接与选区变化并指引手动保存',
    async (connection) => {
      const f = sheetFixture();
      const v = files(f.app);
      const save = vi.fn();
      f.book.SaveCopyAs = save;
      const host = new WpsAdapter('sheet', () =>
        connection === '应用' ? new Proxy(f.app, {}) : f.app,
      );
      if (connection === '文件系统')
        Object.defineProperty(f.app, 'FileSystem', { get: () => new Proxy(v.fs, {}) });
      if (connection === '工作簿')
        Object.defineProperty(f.app, 'ActiveWorkbook', { get: () => new Proxy(f.book, {}) });
      const { runner } = createRuntime(host);
      const task = await runner.prepare('document.saveCopy', {
        fileName: '副本.xlsx',
        folder: 'C:\\out',
      });
      const error = await runner.execute(task.id).catch((reason: Error) => reason);
      expect(error).toMatchObject({
        code: 'STALE_SELECTION',
        message: expect.stringContaining(`核对保存位置前，无法确认${connection}连接`),
      });
      expect(error.message).toContain('另存为／保存副本');
      expect(error.message).not.toMatch(/费用|C:\\|范围或内容已改变/u);
      expect(v.fs.Exists).not.toHaveBeenCalled();
      expect(save).not.toHaveBeenCalled();
      expect(v.data.size).toBe(1);
      expect(runner.history).toHaveLength(0);
    },
  );

  it.each(['selection', 'activeSheet', 'document'] as const)(
    '导出 %s 时文件系统连接变化，提示核对对应的原生 PDF 范围',
    async (scope) => {
      const f = pdfFixture();
      const partial = vi.fn();
      f.sheet.ExportAsFixedFormat = partial;
      (f.range as WpsSelection & WpsSheetPdfSource).ExportAsFixedFormat = partial;
      Object.defineProperty(f.app, 'FileSystem', { get: () => new Proxy(f.fs, {}) });
      const plan = {
        type: 'document.exportPdf',
        fileName: '输出.pdf',
        folder: 'C:\\out',
        scope,
      } as const;
      const error = await f.host
        .apply(plan, await f.host.readSelection())
        .catch((reason: Error) => reason);
      expect(error).toMatchObject({ code: 'STALE_SELECTION' });
      expect(error.message).toContain('无法确认文件系统连接');
      expect(error.message).toContain('输出为 PDF');
      expect(error.message).toContain(
        { selection: '仅当前选区', activeSheet: '仅当前工作表', document: '整个工作簿' }[scope],
      );
      expect(f.show).not.toHaveBeenCalled();
      expect(f.exportPdf).not.toHaveBeenCalled();
      expect(partial).not.toHaveBeenCalled();
      expect(f.data.size).toBe(1);
    },
  );

  it('整簿 PDF 在取得导出对象时切簿，不能用当前原稿的检查结果放行另一工作簿', async () => {
    const f = pdfFixture();
    const expected = await f.host.readSelection();
    const other = pdfFixture();
    other.book.FullName = 'C:\\work\\另一份.xlsx';
    const tasks = new WpsTasks({
      kind: 'sheet',
      application: () => f.app,
      documentId: () => expected.documentId,
      readSelection: async () => expected,
      invalidateText: vi.fn(),
    });
    let first = true;
    Object.defineProperty(f.app, 'ActiveWorkbook', {
      get() {
        if (!first) return f.book;
        first = false;
        return other.book;
      },
    });
    await expect(
      tasks.apply({ type: 'document.exportPdf', fileName: '输出.pdf' }, expected),
    ).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(f.show).not.toHaveBeenCalled();
    expect(other.exportPdf).not.toHaveBeenCalled();
    expect(f.exportPdf).not.toHaveBeenCalled();
  });

  it('稳定原稿调用已捕获的方法和receiver，不访问函数自己的call属性', async () => {
    const f = sheetFixture();
    const v = files(f.app);
    const receivers: WpsWorkbook[] = [];
    const save = function (this: WpsWorkbook, path: string) {
      receivers.push(this);
      v.data.set(path, 'PK\u0003\u0004copy');
    };
    const ownCall = vi.fn(() => {
      throw new Error('do not inspect native function.call');
    });
    Object.defineProperty(save, 'call', { get: ownCall });
    f.book.SaveCopyAs = save;
    const receipt = await f.host.apply(
      { type: 'document.saveCopy', fileName: '副本.xlsx', folder: 'C:\\out' },
      await f.host.readSelection(),
    );
    expect(receipt.outcome).toBe('completed');
    expect(receivers).toEqual([f.book]);
    expect(ownCall).not.toHaveBeenCalled();
  });

  it('最后Exists期间活动工作簿被同路径对象替换时，不能调用替代SaveCopyAs或报告完成', async () => {
    const f = sheetFixture();
    const v = files(f.app);
    const originalSave = vi.fn();
    const replacementSave = vi.fn((path: string) => v.data.set(path, 'PK\u0003\u0004other'));
    f.book.SaveCopyAs = originalSave;
    const replacement: WpsWorkbook = { ...f.book, SaveCopyAs: replacementSave };
    const exists = v.fs.Exists.getMockImplementation()!;
    let targetChecks = 0;
    v.fs.Exists.mockImplementation((path) => {
      if (path === 'C:\\out\\副本.xlsx' && ++targetChecks === 2) f.app.ActiveWorkbook = replacement;
      return exists(path);
    });
    await expect(
      f.host.apply(
        { type: 'document.saveCopy', fileName: '副本.xlsx', folder: 'C:\\out' },
        await f.host.readSelection(),
      ),
    ).rejects.toMatchObject({
      code: 'STALE_SELECTION',
      message: expect.stringContaining('复查目标文件时，无法确认工作簿连接'),
    });
    expect(originalSave).not.toHaveBeenCalled();
    expect(replacementSave).not.toHaveBeenCalled();
    expect(v.data.has('C:\\out\\副本.xlsx')).toBe(false);
  });

  it('最后Exists期间文字原稿被同路径对象替换时，不能调用替代Export或报告完成', async () => {
    const f = textFixture();
    const v = files(f.app);
    const originalExport = vi.fn();
    const replacementExport = vi.fn((path: string) => v.data.set(path, '%PDF-1.7\nother\n%%EOF'));
    f.source.ExportAsFixedFormat = originalExport;
    const replacement: WpsDocument = { ...f.source, ExportAsFixedFormat: replacementExport };
    const exists = v.fs.Exists.getMockImplementation()!;
    let targetChecks = 0;
    v.fs.Exists.mockImplementation((path) => {
      if (path === 'C:\\out\\输出.pdf' && ++targetChecks === 2) f.app.ActiveDocument = replacement;
      return exists(path);
    });
    await expect(
      f.host.apply(
        { type: 'document.exportPdf', fileName: '输出.pdf', folder: 'C:\\out' },
        await f.host.readSelection(),
      ),
    ).rejects.toMatchObject({
      code: 'STALE_SELECTION',
      message: expect.stringContaining('复查目标文件时，无法确认文档连接'),
    });
    expect(originalExport).not.toHaveBeenCalled();
    expect(replacementExport).not.toHaveBeenCalled();
    expect(v.data.has('C:\\out\\输出.pdf')).toBe(false);
  });

  it('读取副本保存方法时目标文件出现，保留新文件并拒绝调用保存方法', async () => {
    const f = sheetFixture();
    const v = files(f.app);
    const target = 'C:\\out\\副本.xlsx';
    const save = vi.fn((path: string) => v.data.set(path, 'PK\u0003\u0004copy'));
    Object.defineProperty(f.book, 'SaveCopyAs', {
      get: () => {
        if (v.fs.Exists.mock.calls.some(([path]) => path === target))
          v.data.set(target, '已有文件');
        return save;
      },
    });
    await expect(
      f.host.apply(
        { type: 'document.saveCopy', fileName: '副本.xlsx', folder: 'C:\\out' },
        await f.host.readSelection(),
      ),
    ).rejects.toMatchObject({ code: 'INVALID_PLAN' });
    expect(save).not.toHaveBeenCalled();
    expect(v.data.get(target)).toBe('已有文件');
  });

  it('读取实际SaveCopyAs方法时同路径替换源对象，最终守卫必须先于方法调用', async () => {
    const f = sheetFixture();
    const v = files(f.app);
    const save = vi.fn((path: string) => v.data.set(path, 'PK\u0003\u0004copy'));
    const replacement: WpsWorkbook = { ...f.book, SaveCopyAs: save };
    let reads = 0;
    Object.defineProperty(f.book, 'SaveCopyAs', {
      get: () => {
        if (++reads === 2) f.app.ActiveWorkbook = replacement;
        return save;
      },
    });
    await expect(
      f.host.apply(
        { type: 'document.saveCopy', fileName: '副本.xlsx', folder: 'C:\\out' },
        await f.host.readSelection(),
      ),
    ).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(reads).toBe(2);
    expect(save).not.toHaveBeenCalled();
    expect(v.data.has('C:\\out\\副本.xlsx')).toBe(false);
  });

  it('原生保存后出现同路径替代原稿时保留残件指引，没有completed或结果动作', async () => {
    const f = sheetFixture();
    const v = files(f.app);
    const replacement: WpsWorkbook = { ...f.book };
    f.book.SaveCopyAs = vi.fn((path: string) => {
      v.data.set(path, 'PK\u0003\u0004copy');
      f.app.ActiveWorkbook = replacement;
    });
    const receipt = await f.host.apply(
      { type: 'document.saveCopy', fileName: '副本.xlsx', folder: 'C:\\out' },
      await f.host.readSelection(),
    );
    expect(f.book.SaveCopyAs).toHaveBeenCalledOnce();
    expect(receipt.outcome).toBe('guidance');
    expect(receipt.message).toContain('输出文件已出现');
    expect(receipt.actions).toBeUndefined();
    expect(v.data.has('C:\\out\\副本.xlsx')).toBe(true);
  });

  it.each(['filesystem', 'application'] as const)(
    '最后Exists期间%s连接被另一包装器替换，不能沿用相同方法引用放行保存',
    async (variant) => {
      const f = sheetFixture();
      const v = files(f.app);
      const save = vi.fn();
      f.book.SaveCopyAs = save;
      let currentApp = f.app;
      const expected = await f.host.readSelection();
      const tasks = new WpsTasks({
        kind: 'sheet',
        application: () => currentApp,
        documentId: () => expected.documentId,
        readSelection: async () => expected,
        invalidateText: vi.fn(),
      });
      const exists = v.fs.Exists.getMockImplementation()!;
      let targetChecks = 0;
      v.fs.Exists.mockImplementation((path) => {
        if (path === 'C:\\out\\副本.xlsx' && ++targetChecks === 2) {
          if (variant === 'filesystem') f.app.FileSystem = { ...v.fs };
          else currentApp = { ...f.app };
        }
        return exists(path);
      });
      await expect(
        tasks.apply(
          { type: 'document.saveCopy', fileName: '副本.xlsx', folder: 'C:\\out' },
          expected,
        ),
      ).rejects.toMatchObject({ code: 'STALE_SELECTION' });
      expect(save).not.toHaveBeenCalled();
      expect(v.data.has('C:\\out\\副本.xlsx')).toBe(false);
    },
  );

  it('同字段同方法fresh工作簿别名没有独立native见证时，在路径对话框之前拒绝', async () => {
    const f = sheetFixture();
    const v = files(f.app);
    const save = vi.fn();
    const show = vi.fn();
    f.book.SaveCopyAs = save;
    f.app.FileDialog = vi.fn(() => ({
      InitialFileName: '',
      Title: '',
      ButtonName: '',
      Show: show,
    }));
    const expected = await f.host.readSelection();
    Object.defineProperty(f.app, 'ActiveWorkbook', { get: () => ({ ...f.book }) });
    await expect(
      f.host.apply({ type: 'document.saveCopy', fileName: '副本.xlsx' }, expected),
    ).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(show).not.toHaveBeenCalled();
    expect(save).not.toHaveBeenCalled();
    expect(v.data.has('C:\\out\\副本.xlsx')).toBe(false);
  });
  it.each(['selection', 'activeSheet'] as const)(
    '%s 遇到工作表分组或未知单表状态时不弹保存窗口，不调用任何导出器',
    async (scope) => {
      for (const count of [undefined, 2]) {
        const f = pdfFixture();
        const partial = vi.fn();
        f.sheet.ExportAsFixedFormat = partial;
        (f.range as WpsSelection & WpsSheetPdfSource).ExportAsFixedFormat = partial;
        f.app.ActiveWindow!.SelectedSheets =
          count === undefined ? undefined : { Count: count, Item: () => f.sheet };
        const receipt = await f.host.apply(
          { type: 'document.exportPdf', fileName: '输出.pdf', scope },
          await f.host.readSelection(),
        );
        expect(receipt).toMatchObject({ outcome: 'guidance' });
        expect(partial).not.toHaveBeenCalled();
        expect(f.exportPdf).not.toHaveBeenCalled();
        expect(f.show).not.toHaveBeenCalled();
      }
    },
  );

  it('单表选择接口返回其它工作表或其它工作簿时拒绝导出', async () => {
    for (const selected of [
      { Name: '其它表', Parent: { Name: '费用.xlsx', FullName: 'C:\\work\\费用.xlsx' } },
      { Name: '费用', Parent: { Name: '其它.xlsx', FullName: 'C:\\work\\其它.xlsx' } },
    ]) {
      const f = pdfFixture();
      const partial = vi.fn();
      f.sheet.ExportAsFixedFormat = partial;
      f.app.ActiveWindow!.SelectedSheets = { Count: 1, Item: () => selected };
      expect(
        await f.host.apply(
          { type: 'document.exportPdf', fileName: '输出.pdf', scope: 'activeSheet' },
          await f.host.readSelection(),
        ),
      ).toMatchObject({ outcome: 'guidance' });
      expect(partial).not.toHaveBeenCalled();
      expect(f.show).not.toHaveBeenCalled();
    }
  });

  it('保存窗口期间工作表成组时停止导出，不取消分组', async () => {
    const f = pdfFixture();
    const partial = vi.fn();
    f.sheet.ExportAsFixedFormat = partial;
    f.show.mockImplementation(() => {
      f.app.ActiveWindow!.SelectedSheets!.Count = 2;
      return -1;
    });
    const receipt = await f.host.apply(
      { type: 'document.exportPdf', fileName: '输出.pdf', scope: 'activeSheet' },
      await f.host.readSelection(),
    );
    expect(receipt).toMatchObject({ outcome: 'guidance' });
    expect(partial).not.toHaveBeenCalled();
    expect(f.app.ActiveWindow!.SelectedSheets!.Count).toBe(2);
  });

  it.each(['document', 'activeSheet', 'selection'] as const)(
    '最后检查目标时 %s 导出范围改变，停止调用原生导出',
    async (scope) => {
      const f = pdfFixture();
      const partial = vi.fn();
      f.sheet.ExportAsFixedFormat = partial;
      (f.range as WpsSheetPdfSource).ExportAsFixedFormat = partial;
      const exists = f.fs.Exists.getMockImplementation()!;
      let probes = 0;
      f.fs.Exists.mockImplementation((path) => {
        if (path === 'C:\\out\\输出.pdf' && ++probes === 2) {
          if (scope === 'document') f.sheets[1]!.Visible = 48;
          else f.app.ActiveWindow!.SelectedSheets!.Count = 2;
        }
        return exists(path);
      });
      const receipt = await f.host.apply(
        { type: 'document.exportPdf', fileName: '输出.pdf', folder: 'C:\\out', scope },
        await f.host.readSelection(),
      );
      expect(probes).toBeGreaterThanOrEqual(2);
      expect(partial).not.toHaveBeenCalled();
      expect(f.exportPdf).not.toHaveBeenCalled();
      expect(receipt.outcome).toBe('guidance');
      expect(f.data.has('C:\\out\\输出.pdf')).toBe(false);
    },
  );

  it('导出期间工作表成组时提示核对残件，不报告成功', async () => {
    const f = pdfFixture();
    f.sheet.ExportAsFixedFormat = vi.fn((_type, path) => {
      f.data.set(path, '%PDF-1.7\nselected scope\n%%EOF');
      f.app.ActiveWindow!.SelectedSheets!.Count = 2;
    });
    const { runner } = createRuntime(f.host);
    const receipt = await runner.execute(
      (
        await runner.prepare('document.exportPdf', {
          fileName: '输出.pdf',
          folder: 'C:\\out',
          exportScope: 'activeSheet',
        })
      ).id,
    );
    expect(receipt).toMatchObject({
      outcome: 'guidance',
      message: expect.stringContaining('不要直接重复导出'),
    });
    expect(receipt.actions).toBeUndefined();
    expect(runner.history).toHaveLength(0);
  });

  it.each(['unknown-story', 'other-story', 'unknown-enum', 'foreign-range'] as const)(
    '文字选区PDF的%s不调用保存窗口或任何导出器',
    async (mode) => {
      const f = textFixture();
      const v = files(f.app);
      const selected = vi.fn();
      (f.app.Selection as WpsWriterPdfSelection).ExportAsFixedFormat = selected;
      f.source.ExportAsFixedFormat = vi.fn();
      if (mode === 'unknown-story') f.app.Selection!.Range!.StoryType = undefined;
      if (mode === 'other-story') f.app.Selection!.Range!.StoryType = 42;
      if (mode === 'unknown-enum') f.app.Enum!.wdMainTextStory = undefined;
      if (mode === 'foreign-range') f.app.Selection!.Range!.Document = { Name: '其它.docx' };
      expect(
        await f.host.apply(
          { type: 'document.exportPdf', fileName: '输出.pdf', scope: 'selection' },
          await f.host.readSelection(),
        ),
      ).toMatchObject({ outcome: 'guidance', message: expect.stringContaining('正文区域') });
      expect(selected).not.toHaveBeenCalled();
      expect(f.source.ExportAsFixedFormat).not.toHaveBeenCalled();
      expect(v.fs.Exists).not.toHaveBeenCalled();
    },
  );

  it('文字导出期间切换文字区域时提示残件，不把同位置同文字当完成', async () => {
    const f = textFixture();
    const v = files(f.app);
    (f.app.Selection as WpsWriterPdfSelection).ExportAsFixedFormat = vi.fn((path) => {
      v.data.set(path, '%PDF-1.7\nselection\n%%EOF');
      f.app.Selection!.Range!.StoryType = 42;
    });
    const { runner } = createRuntime(f.host);
    const receipt = await runner.execute(
      (
        await runner.prepare('document.exportPdf', {
          fileName: '输出.pdf',
          folder: 'C:\\out',
          exportScope: 'selection',
        })
      ).id,
    );
    expect(receipt).toMatchObject({
      outcome: 'guidance',
      message: expect.stringContaining('不要直接重复导出'),
    });
    expect(receipt.actions).toBeUndefined();
    expect(runner.history).toHaveLength(0);
  });

  it('范围PDF的保存对话框期间数据变化时停止，不写文件也不退回整份导出', async () => {
    const f = pdfFixture();
    const partial = vi.fn();
    (f.range as WpsSelection & WpsSheetPdfSource).ExportAsFixedFormat = partial;
    f.show.mockImplementation(() => {
      f.state.values[1]![0] = '后来编辑';
      return -1;
    });
    const { runner } = createRuntime(f.host);
    const task = await runner.prepare('document.exportPdf', {
      fileName: '输出.pdf',
      exportScope: 'selection',
    });
    await expect(runner.execute(task.id)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(partial).not.toHaveBeenCalled();
    expect(f.exportPdf).not.toHaveBeenCalled();
    expect(f.data.has('C:\\out\\输出.pdf')).toBe(false);
  });

  it.each(['selection', 'activeSheet'] as const)(
    '等待%s选区复核期间目标文件出现，拒绝导出并保留新文件',
    async (scope) => {
      const f = pdfFixture();
      const target = 'C:\\out\\输出.pdf';
      const partial = vi.fn((_type: number, path: string) =>
        f.data.set(path, '%PDF-1.7\nnew\n%%EOF'),
      );
      const receiver = scope === 'selection' ? (f.range as WpsSheetPdfSource) : f.sheet;
      receiver.ExportAsFixedFormat = partial;
      const expected = await f.host.readSelection();
      const read = f.host.readSelection.bind(f.host);
      vi.spyOn(f.host, 'readSelection').mockImplementation(async (options) => {
        const snapshot = await read(options);
        if (f.fs.Exists.mock.calls.some(([path]) => path === target) && !f.data.has(target))
          f.data.set(target, '已有文件');
        return snapshot;
      });
      await expect(
        f.host.apply(
          { type: 'document.exportPdf', fileName: '输出.pdf', folder: 'C:\\out', scope },
          expected,
        ),
      ).rejects.toMatchObject({ code: 'INVALID_PLAN' });
      expect(partial).not.toHaveBeenCalled();
      expect(f.exportPdf).not.toHaveBeenCalled();
      expect(f.data.get(target)).toBe('已有文件');
    },
  );

  it.each(['address', 'values', 'areas', 'same-name-owner', 'during'] as const)(
    '选区PDF实际导出范围变化（%s），当前选区未变也不能报告成功',
    async (mode) => {
      const f = pdfFixture();
      const captured = { ...f.range };
      const partial = vi.fn((_type: number, path: string) => {
        f.data.set(path, '%PDF-1.7\nwrong range\n%%EOF');
        if (mode === 'during') captured.Address = '$D$2:$E$4';
      });
      Object.assign(captured, { ExportAsFixedFormat: partial });
      const lookup = f.sheet.Range!;
      let dialogClosed = false;
      f.sheet.Range = (address) => (dialogClosed ? lookup(address) : captured);
      f.show.mockImplementation(() => {
        dialogClosed = true;
        if (mode === 'address') captured.Address = '$D$2:$E$4';
        if (mode === 'values')
          captured.Value2 = [
            ['a', 'b'],
            [1, 2],
            [3, 4],
          ];
        if (mode === 'areas') captured.Areas = { Count: 2 };
        if (mode === 'same-name-owner') captured.Worksheet = { ...f.sheet };
        return -1;
      });
      const { runner } = createRuntime(f.host);
      const task = await runner.prepare('document.exportPdf', {
        fileName: '输出.pdf',
        exportScope: 'selection',
      });
      if (mode === 'during') {
        const receipt = await runner.execute(task.id);
        expect(receipt.outcome).toBe('guidance');
        expect(receipt.actions).toBeUndefined();
        expect(partial).toHaveBeenCalledOnce();
      } else {
        await expect(runner.execute(task.id)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
        expect(partial).not.toHaveBeenCalled();
        expect(f.data.has('C:\\out\\输出.pdf')).toBe(false);
      }
      expect(f.exportPdf).not.toHaveBeenCalled();
      expect(runner.history).toHaveLength(0);
    },
  );

  it('范围PDF导出后数据变化保留残件提醒，不报告完成、不提供可打开的成功结果', async () => {
    const f = pdfFixture();
    (f.range as WpsSelection & WpsSheetPdfSource).ExportAsFixedFormat = vi.fn((_type, path) => {
      f.data.set(path, '%PDF-1.7\nselected scope\n%%EOF');
      f.state.values[1]![0] = '导出期间的编辑';
    });
    const { runner } = createRuntime(f.host);
    const receipt = await runner.execute(
      (
        await runner.prepare('document.exportPdf', {
          fileName: '输出.pdf',
          folder: 'C:\\out',
          exportScope: 'selection',
        })
      ).id,
    );
    expect(receipt).toMatchObject({
      outcome: 'guidance',
      message: expect.stringContaining('不要直接重复导出'),
    });
    expect(receipt.actions).toBeUndefined();
    expect(f.data.has('C:\\out\\输出.pdf')).toBe(true);
    expect(runner.history).toHaveLength(0);
  });

  it('文字选区接口缺失时不会调用整篇导出器', async () => {
    const f = textFixture();
    const v = files(f.app);
    f.source.ExportAsFixedFormat = vi.fn();
    expect(
      await f.host.apply(
        { type: 'document.exportPdf', fileName: '输出.pdf', folder: 'C:\\out', scope: 'selection' },
        await f.host.readSelection(),
      ),
    ).toMatchObject({ outcome: 'guidance', message: expect.stringContaining('仅当前选区') });
    expect(f.source.ExportAsFixedFormat).not.toHaveBeenCalled();
    expect(v.fs.Exists).not.toHaveBeenCalled();
  });

  it('整簿 PDF 首页末字风险时仍提示逐页核对并保留未完成状态', async () => {
    const f = pdfFixture();
    const edge =
      '\rq\r201.96 90.227 50.277 11.985 re\rW* n\r0.042 w\r2 M\r2 J\r2 j\r0 0 0 RG\rq\rBT\r0 0 0 rg\r/FT8 220 Tf\r/GS13 gs\r0.042 0 0 -0.042 203.532 99.875 Tm\r<253F>Tj 216 -0 TD<0E9B>Tj 216 -0 TD<3684>Tj 216 -0 TD<332B>Tj 216 -0 TD<1BE9>Tj 216 -0 TD<153F>Tj\nET\rQ\rQ';
    const raw = etPdf(edge, etCells([39, 39, 39, 39]));
    f.exportPdf.mockImplementation((_type, path) => {
      f.data.set(path, raw);
    });
    const { runner } = createRuntime(f.host);
    const task = await runner.prepare('document.exportPdf', {
      fileName: '输出.pdf',
      folder: 'C:\\out',
      exportScope: 'document',
    });
    const result = await runner.execute(task.id);
    expect(result).toMatchObject({
      outcome: 'guidance',
      message: expect.stringMatching(
        /第 1 页.*末字.*裁切.*逐页核对分页、表头、正文和末行。页数相同也可能缺字。.*不报告完成/u,
      ),
    });
    expect(result.actions).toBeUndefined();
    expect(runner.history).toHaveLength(0);
    expect(f.exportPdf).toHaveBeenCalledOnce();
    expect(f.data.get('C:\\out\\输出.pdf')).toBe(raw);
  });

  it('工作表第二页疑似裁字时保留首份 PDF，并提示核对整份 PDF，不重试或记成功', async () => {
    const f = pdfFixture();
    const raw = etPdf(etCells([39, 39, 39, 39]), etCells([7.8, 7.8, 7.8, 7.8]));
    const exportOnce = vi.fn((_type: number, path: string) => {
      f.data.set(path, raw);
    });
    f.sheet.ExportAsFixedFormat = exportOnce;
    const { runner } = createRuntime(f.host);
    const task = await runner.prepare('document.exportPdf', {
      fileName: '输出.pdf',
      folder: 'C:\\out',
      exportScope: 'activeSheet',
    });
    const result = await runner.execute(task.id);
    expect(result).toMatchObject({
      outcome: 'guidance',
      message: expect.stringMatching(
        /输出\.pdf.*第 2 页.*裁切.*保留首次导出件.*逐页核对分页、表头、正文和末行。页数相同也可能缺字。.*不报告完成/u,
      ),
    });
    expect(result.actions).toBeUndefined();
    expect(runner.history).toHaveLength(0);
    expect(exportOnce).toHaveBeenCalledOnce();
    expect(f.exportPdf).not.toHaveBeenCalled();
    expect(f.data.get('C:\\out\\输出.pdf')).toBe(raw);
  });

  it('异步检查时 PDF 被替换，即使替换件有完整文件头尾也不能报告成功', async () => {
    const f = pdfFixture();
    f.exportPdf.mockImplementation((_type, path) => {
      f.data.set(path, etPdf(etCells([39, 39, 39, 39])));
    });
    f.fs.readAsBinaryString.mockImplementationOnce((path) => {
      const raw = f.data.get(path);
      queueMicrotask(() => f.data.set(path, '%PDF-1.7\nother\n%%EOF'));
      return raw;
    });
    const result = await f.host.apply(
      { type: 'document.exportPdf', fileName: '输出.pdf', folder: 'C:\\out', scope: 'document' },
      await f.host.readSelection(),
    );
    expect(result).toMatchObject({
      outcome: 'guidance',
      message: expect.stringContaining('PDF 已改变'),
    });
    expect(f.exportPdf).toHaveBeenCalledOnce();
  });

  it.each(['selection', 'activeSheet'] as const)(
    '所选范围 %s 仅调用原范围的导出器，忽略旧打印区、不触碰其它工作表',
    async (scope) => {
      const f = pdfFixture();
      // A hidden other sheet does not prohibit exporting this single scope.
      f.sheets[1]!.Visible = 48;
      const partial = vi.fn((_type: number, path: string) => {
        f.data.set(path, '%PDF-1.7\nselected scope\n%%EOF');
      });
      if (scope === 'selection')
        (f.range as WpsSelection & WpsSheetPdfSource).ExportAsFixedFormat = partial;
      else f.sheet.ExportAsFixedFormat = partial;
      const before = await f.host.readSelection();
      const settings = { ...f.page };
      const { runner } = createRuntime(f.host);
      const receipt = await runner.execute(
        (
          await runner.prepare('document.exportPdf', {
            fileName: '输出.pdf',
            folder: 'C:\\out',
            exportScope: scope,
          })
        ).id,
      );
      expect(receipt).toMatchObject({
        outcome: 'completed',
        message: expect.stringContaining(scope === 'selection' ? '仅当前选区' : '仅当前工作表'),
      });
      expect(partial).toHaveBeenCalledExactlyOnceWith(
        91,
        'C:\\out\\输出.pdf',
        undefined,
        undefined,
        true,
        undefined,
        undefined,
        false,
      );
      expect(f.exportPdf).not.toHaveBeenCalled();
      expect(f.item).not.toHaveBeenCalled();
      expect(await f.host.readSelection()).toEqual(before);
      expect(f.page).toEqual(settings);
    },
  );

  it.each(['selection', 'activeSheet'] as const)(
    '%s 接口缺失时不退回整个工作簿，也不弹保存窗口',
    async (scope) => {
      const f = pdfFixture();
      const receipt = await f.host.apply(
        { type: 'document.exportPdf', fileName: '输出.pdf', scope },
        await f.host.readSelection(),
      );
      expect(receipt).toMatchObject({ outcome: 'guidance' });
      expect(receipt.message).toContain(scope === 'selection' ? '仅当前选区' : '仅当前工作表');
      expect(f.exportPdf).not.toHaveBeenCalled();
      expect(f.show).not.toHaveBeenCalled();
    },
  );

  it('文字选区PDF传ExportCurrentPage=false，不导出包含未选文字的整页或整篇', async () => {
    const f = textFixture();
    const v = files(f.app);
    const selected = vi.fn((path: string) => {
      v.data.set(path, '%PDF-1.7\nselection\n%%EOF');
    });
    (f.app.Selection as WpsWriterPdfSelection).ExportAsFixedFormat = selected;
    f.source.ExportAsFixedFormat = vi.fn();
    const before = await f.host.readSelection();
    const receipt = await f.host.apply(
      { type: 'document.exportPdf', fileName: '输出.pdf', folder: 'C:\\out', scope: 'selection' },
      before,
    );
    expect(receipt).toMatchObject({
      outcome: 'completed',
      message: expect.stringContaining('仅当前选区'),
    });
    expect(receipt.message).toContain('选区首尾、字体、字号和换行');
    expect(receipt.message).toContain('已核对 PDF 文件头和结束标记');
    expect(selected).toHaveBeenCalledExactlyOnceWith(
      'C:\\out\\输出.pdf',
      17,
      false,
      undefined,
      false,
    );
    expect(f.source.ExportAsFixedFormat).not.toHaveBeenCalled();
    expect(await f.host.readSelection()).toEqual(before);
    expect(f.sourceWrites()).toBe(0);
  });

  it.each(['folder', 'picker', 'grouped-enums'] as const)(
    '可靠Sheets目录含可见图表页时真实runner导出整个工作簿（%s），忽略打印区域、不限制页码',
    async (mode) => {
      const f = pdfFixture();
      if (mode === 'grouped-enums') {
        f.app.Enum!.xlSheetVisible = undefined;
        f.app.Enum!.XlSheetVisibility = { xlSheetVisible: 47 };
        f.app.Enum!.xlTypePDF = undefined;
        f.app.Enum!.XlFixedFormatType = { xlTypePDF: 91 };
      }
      const { runner } = createRuntime(f.host);
      const before = await f.host.readSelection();
      const page = { ...f.page };
      const visibility = f.sheets.map((sheet) => sheet.Visible);
      const result = await runner.execute(
        (
          await runner.prepare('document.exportPdf', {
            fileName: '输出.pdf',
            ...(mode === 'picker' ? {} : { folder: 'C:\\out' }),
          })
        ).id,
      );
      expect(result).toMatchObject({
        outcome: 'completed',
        canUndo: false,
        location: 'C:\\out\\输出.pdf',
        message: expect.stringContaining('所有工作表'),
      });
      expect(f.exportPdf).toHaveBeenCalledExactlyOnceWith(
        91,
        'C:\\out\\输出.pdf',
        undefined,
        undefined,
        true,
        undefined,
        undefined,
        false,
      );
      expect(f.item).toHaveBeenCalledWith(3);
      expect(f.show).toHaveBeenCalledTimes(mode === 'picker' ? 1 : 0);
      expect(f.fs.readdirSync).toHaveBeenCalledWith('C:\\out');
      expect(f.fs.readAsBinaryString).toHaveBeenCalledWith('C:\\out\\输出.pdf');
      expect(f.sheets.map((sheet) => sheet.Visible)).toEqual(visibility);
      expect(f.page).toEqual(page);
      expect(await f.host.readSelection()).toEqual(before);
      expect(f.state.writes).toEqual([]);
      expect(runner.history).toHaveLength(1);
    },
  );

  it.each([
    'missing-sheets',
    'missing-item',
    'item-throws',
    'empty',
    'fractional',
    'unbounded',
    'duplicate',
    'foreign',
    'owner',
    'hidden',
    'very-hidden',
    'unknown',
    'chart-hidden',
    'visible-enum',
    'enum-nan',
    'directory-reader',
    'count-drift',
  ] as const)('PDF范围或目录不可靠（%s）时前置指引，不调用picker/导出/文件读取', async (what) => {
    const f = pdfFixture();
    if (what === 'missing-sheets') f.book.Sheets = undefined;
    if (what === 'missing-item') f.item.mockReturnValue(undefined!);
    if (what === 'item-throws')
      f.item.mockImplementation(() => {
        throw new Error('bridge failure');
      });
    if (what === 'empty' || what === 'fractional' || what === 'unbounded')
      Object.defineProperty(f.book.Sheets!, 'Count', {
        get: () => ({ empty: 0, fractional: 1.5, unbounded: 1001 })[what],
      });
    if (what === 'duplicate') f.sheets[1]!.Name = f.sheet.Name;
    if (what === 'foreign') f.sheets[1]!.Parent = { Name: '另一工作簿.xlsx' };
    if (what === 'owner') f.sheets[1]!.Parent = undefined;
    if (what === 'hidden' || what === 'very-hidden')
      f.sheets[1]!.Visible = what === 'hidden' ? 48 : 49;
    if (what === 'unknown') f.sheets[1]!.Visible = undefined;
    if (what === 'chart-hidden') f.sheets[2]!.Visible = 48;
    if (what === 'visible-enum') f.app.Enum!.xlSheetVisible = undefined;
    if (what === 'enum-nan') f.app.Enum!.xlSheetVisible = NaN;
    if (what === 'directory-reader') f.app.FileSystem!.readdirSync = undefined;
    if (what === 'count-drift') {
      let reads = 0;
      Object.defineProperty(f.book.Sheets!, 'Count', { get: () => (++reads === 1 ? 3 : 4) });
    }
    const visibility = f.sheets.map((sheet) => sheet.Visible);
    const { runner } = createRuntime(f.host);
    const result = await runner.execute(
      (await runner.prepare('document.exportPdf', { fileName: '输出.pdf' })).id,
    );
    expect(result).toMatchObject({
      outcome: 'guidance',
      canUndo: false,
      message: expect.stringContaining('所有工作表'),
    });
    expect(result.location).toBeUndefined();
    expect(result.actions).toBeUndefined();
    expect(f.app.FileDialog).not.toHaveBeenCalled();
    expect(f.exportPdf).not.toHaveBeenCalled();
    expect(f.fs.Exists).not.toHaveBeenCalled();
    expect(f.fs.readAsBinaryString).not.toHaveBeenCalled();
    expect(f.sheets.map((sheet) => sheet.Visible)).toEqual(visibility);
    expect(runner.history).toHaveLength(0);
  });

  it('仅有Worksheets无法排除未枚举的图表页，必须前置指引', async () => {
    const f = pdfFixture();
    f.book.Sheets = undefined;
    f.book.Worksheets = { Item: vi.fn(() => f.sheet) };
    const { runner } = createRuntime(f.host);
    expect(
      await runner.execute(
        (await runner.prepare('document.exportPdf', { fileName: '输出.pdf' })).id,
      ),
    ).toMatchObject({ outcome: 'guidance' });
    expect(f.book.Worksheets.Item).not.toHaveBeenCalled();
    expect(f.show).not.toHaveBeenCalled();
    expect(f.exportPdf).not.toHaveBeenCalled();
  });

  it.each(['missing', 'file', 'throws'] as const)('目标目录%s时不导出', async (what) => {
    const f = pdfFixture();
    if (what === 'missing') f.folders.delete('C:\\out');
    if (what === 'file') {
      f.folders.delete('C:\\out');
      f.data.set('C:\\out', 'not a directory');
    }
    if (what === 'throws')
      f.fs.readdirSync.mockImplementation(() => {
        throw new Error('not readable');
      });
    const { runner } = createRuntime(f.host);
    const result = await runner.execute(
      (await runner.prepare('document.exportPdf', { fileName: '输出.pdf', folder: 'C:\\out' })).id,
    );
    expect(result).toMatchObject({ outcome: 'guidance', canUndo: false });
    expect(f.show).not.toHaveBeenCalled();
    expect(f.exportPdf).not.toHaveBeenCalled();
    expect(f.fs.readAsBinaryString).not.toHaveBeenCalled();
  });

  it.each(['hidden', 'added', 'renamed'] as const)(
    '路径对话框返回后%s时重核对所有表，导出前拒绝',
    async (what) => {
      const f = pdfFixture();
      f.show.mockImplementation(() => {
        if (what === 'hidden') f.sheets[1]!.Visible = 48;
        if (what === 'added') f.sheets.push({ Name: '新表', Parent: f.book, Visible: 47 });
        if (what === 'renamed') f.sheets[1]!.Name = '新表名';
        return -1;
      });
      const { runner } = createRuntime(f.host);
      expect(
        await runner.execute(
          (await runner.prepare('document.exportPdf', { fileName: '输出.pdf' })).id,
        ),
      ).toMatchObject({ outcome: 'guidance', canUndo: false });
      expect(f.show).toHaveBeenCalledOnce();
      expect(f.exportPdf).not.toHaveBeenCalled();
    },
  );

  it('导出返回后可见状态变化不报告完成或发结果动作', async () => {
    const f = pdfFixture();
    f.exportPdf.mockImplementation((_type, path) => {
      f.data.set(path, '%PDF-1.7\nbytes\n%%EOF');
      f.sheets[1]!.Visible = 48;
    });
    const { runner } = createRuntime(f.host);
    const result = await runner.execute(
      (await runner.prepare('document.exportPdf', { fileName: '输出.pdf', folder: 'C:\\out' })).id,
    );
    expect(result).toMatchObject({ outcome: 'guidance', canUndo: false });
    expect(result.location).toBeUndefined();
    expect(result.actions).toBeUndefined();
    expect(result.message).toContain('可能已生成文件');
    expect(runner.history).toHaveLength(0);
  });

  it('ET SaveCopyAs到用户绝对路径，存在性及字节读回通过才发成功凭证', async () => {
    const f = sheetFixture();
    const v = files(f.app);
    f.book.SaveCopyAs = vi.fn((path) => {
      v.data.set(path, 'PK\u0003\u0004current-data');
    });
    const receipt = await f.host.apply(
      { type: 'document.saveCopy', fileName: '副本.xlsx', folder: 'C:\\out' },
      await f.host.readSelection(),
    );
    expect(receipt).toMatchObject({
      outcome: 'completed',
      canUndo: false,
      location: 'C:\\out\\副本.xlsx',
    });
    expect(f.book.FullName).toBe('C:\\work\\费用.xlsx');
    expect(f.book.SaveCopyAs).toHaveBeenCalledWith('C:\\out\\副本.xlsx');
    expect(receipt.actions).toHaveLength(2);
    await f.host.openResult(receipt.actions![0]!.id);
    await f.host.openResult(receipt.actions![1]!.id);
    expect(v.open.mock.calls).toEqual([
      ['C:\\out\\副本.xlsx', ''],
      ['C:\\out', ''],
    ]);
    await expect(f.host.openResult('C:\\out\\副本.xlsx')).rejects.toMatchObject({
      code: 'EXPIRED_TASK',
    });
    v.data.set('C:\\out\\副本.xlsx', 'changed');
    await expect(f.host.openResult(receipt.actions![0]!.id)).rejects.toMatchObject({
      code: 'STALE_SELECTION',
    });
  });

  it('原生对话框仅提供路径，显式SaveCopyAs执行；不调用Execute/SaveAs', async () => {
    const f = sheetFixture();
    const v = files(f.app);
    const execute = vi.fn();
    f.book.SaveCopyAs = vi.fn((path) => {
      v.data.set(path, 'PK\u0003\u0004copy');
    });
    const dialog = {
      Title: '',
      ButtonName: '',
      InitialFileName: '',
      Show: vi.fn(() => -1),
      SelectedItems: { Count: 1, Item: () => 'C:\\out\\副本.xlsx' },
      Execute: execute,
    };
    f.app.FileDialog = vi.fn(() => dialog);
    const receipt = await f.host.apply(
      { type: 'document.saveCopy', fileName: '副本.xlsx' },
      await f.host.readSelection(),
    );
    expect(receipt.outcome).toBe('completed');
    expect(dialog.Show).toHaveBeenCalledOnce();
    expect(execute).not.toHaveBeenCalled();
  });

  it('取消原生路径对话框不创建文件', async () => {
    const f = sheetFixture();
    files(f.app);
    f.book.SaveCopyAs = vi.fn();
    f.app.FileDialog = () => ({ InitialFileName: '', Title: '', ButtonName: '', Show: () => 0 });
    expect(
      await f.host.apply(
        { type: 'document.saveCopy', fileName: '副本.xlsx' },
        await f.host.readSelection(),
      ),
    ).toMatchObject({ outcome: 'cancelled', canUndo: false });
    expect(f.book.SaveCopyAs).not.toHaveBeenCalled();
  });

  it.each(['same', 'existing', 'relative', 'traversal', 'different-extension'] as const)(
    '%s 目标不得写入',
    async (what) => {
      const f = sheetFixture();
      const v = files(f.app);
      const save = vi.fn();
      f.book.SaveCopyAs = save;
      const plan: ExtendedActionPlan = {
        type: 'document.saveCopy',
        fileName:
          what === 'same' ? '费用.xlsx' : what === 'different-extension' ? '副本.xls' : '副本.xlsx',
        folder:
          what === 'same'
            ? 'C:\\work'
            : what === 'relative'
              ? 'out'
              : what === 'traversal'
                ? 'C:\\out\\..\\work'
                : 'C:\\out',
      };
      if (what === 'existing') v.data.set('C:\\out\\副本.xlsx', 'do-not-overwrite');
      const result = f.host.apply(plan, await f.host.readSelection());
      if (what === 'same' || what === 'existing')
        await expect(result).rejects.toMatchObject({ code: 'INVALID_PLAN' });
      else expect(await result).toMatchObject({ outcome: 'guidance' });
      expect(save).not.toHaveBeenCalled();
    },
  );

  it.each([undefined, 'C:\\out'])(
    'ET PDF无法保证所有工作表范围时前置指引（目录%s），不选路径、不导出',
    async (folder) => {
      const f = sheetFixture();
      const v = files(f.app);
      const exportPdf = vi.fn((_type: number, path: string) => {
        v.data.set(path, '%PDF-1.7\nonly visible print areas\n%%EOF\n');
      });
      f.book.ExportAsFixedFormat = exportPdf;
      const show = vi.fn(() => -1);
      f.app.FileDialog = vi.fn(() => ({
        InitialFileName: '',
        Title: '',
        ButtonName: '',
        Show: show,
        SelectedItems: { Count: 1, Item: () => 'C:\\out\\输出.pdf' },
      }));
      const { runner } = createRuntime(f.host);
      const task = await runner.prepare('document.exportPdf', { fileName: '输出.pdf', folder });
      expect(task.summary).toContain('所有工作表');
      expect(await runner.execute(task.id)).toMatchObject({
        outcome: 'guidance',
        canUndo: false,
        message: expect.stringContaining('所有工作表'),
      });
      expect(runner.history).toHaveLength(0);
      expect(f.app.FileDialog).not.toHaveBeenCalled();
      expect(show).not.toHaveBeenCalled();
      expect(exportPdf).not.toHaveBeenCalled();
      expect(v.fs.Exists).not.toHaveBeenCalled();
      expect(v.fs.readAsBinaryString).not.toHaveBeenCalled();
      expect(v.data.has('C:\\out\\输出.pdf')).toBe(false);
      expect(f.page.PrintArea).toBe('$A$1:$F$20');
    },
  );

  it.each(['missing-file', 'empty', 'not-pdf', 'throw', 'missing-read'] as const)(
    '%s 不得谎报PDF完成，也不发结果动作',
    async (what) => {
      const f = textFixture();
      const v = files(f.app);
      const exportPdf = vi.fn((path: string) => {
        if (what === 'throw') throw new Error('host failure');
        if (what !== 'missing-file') v.data.set(path, what === 'empty' ? '' : 'not a PDF');
      });
      f.source.ExportAsFixedFormat = exportPdf;
      if (what === 'missing-read') f.app.FileSystem!.readAsBinaryString = undefined;
      const receipt = await f.host.apply(
        { type: 'document.exportPdf', fileName: '输出.pdf', folder: 'C:\\out' },
        await f.host.readSelection(),
      );
      expect(receipt).toMatchObject({ outcome: 'guidance', canUndo: false });
      expect(receipt.location).toBeUndefined();
      expect(receipt.actions).toBeUndefined();
      if (what === 'missing-read') expect(exportPdf).not.toHaveBeenCalled();
    },
  );

  it('WPS文字PDF使用Document.ExportAsFixedFormat并保留原文档', async () => {
    const f = textFixture();
    const v = files(f.app);
    f.source.ExportAsFixedFormat = vi.fn((path) => {
      v.data.set(path, '%PDF-1.5\ndata\n%%EOF');
    });
    const receipt = await f.host.apply(
      { type: 'document.exportPdf', fileName: '通知.pdf', folder: 'C:\\out' },
      await f.host.readSelection(),
    );
    expect(receipt.outcome).toBe('completed');
    expect(f.source.ExportAsFixedFormat).toHaveBeenCalledWith('C:\\out\\通知.pdf', 17, false);
    expect(f.sourceWrites()).toBe(0);
  });

  it('文字副本只在Saved=true时复制磁盘字节；未保存改动直接指引', async () => {
    for (const saved of [true, false]) {
      const f = textFixture();
      const v = files(f.app);
      f.source.Saved = saved;
      v.data.set('C:\\work\\原稿.docx', 'PK\u0003\u0004saved-document');
      const receipt = await f.host.apply(
        { type: 'document.saveCopy', fileName: '副本.docx', folder: 'C:\\out' },
        await f.host.readSelection(),
      );
      expect(receipt.outcome).toBe(saved ? 'completed' : 'guidance');
      expect(v.fs.copyFileSync).toHaveBeenCalledTimes(saved ? 1 : 0);
      expect(f.sourceWrites()).toBe(0);
      expect(f.source.FullName).toBe('C:\\work\\原稿.docx');
    }
  });

  it.each(['saved', 'content', 'disk'] as const)(
    '文字复制后原稿%s变化时不报告成功',
    async (what) => {
      const f = textFixture();
      const v = files(f.app);
      v.data.set('C:\\work\\原稿.docx', 'PK\u0003\u0004original');
      v.fs.copyFileSync.mockImplementation((source, target) => {
        v.data.set(target, v.data.get(source)!);
        if (what === 'saved') f.source.Saved = false;
        if (what === 'content') f.source.Content!.Text = '用户在复制期间修改的内容';
        if (what === 'disk') v.data.set(source, 'changed-on-disk');
      });
      const receipt = await f.host.apply(
        { type: 'document.saveCopy', fileName: '副本.docx', folder: 'C:\\out' },
        await f.host.readSelection(),
      );
      expect(receipt.outcome).toBe('guidance');
      expect(receipt.actions).toBeUndefined();
    },
  );

  it.each(['oversized-string', 'untrusted-proxy'] as const)(
    '%s读回立即降级，不继续转换或比较',
    async (representation) => {
      const f = sheetFixture();
      const v = files(f.app);
      f.book.SaveCopyAs = (path) => {
        v.data.set(path, 'PK\u0003\u0004placeholder');
      };
      const length = 128 * 1024 * 1024 + 1;
      const raw =
        representation === 'oversized-string'
          ? 'x'.repeat(length)
          : new Proxy(new Uint8Array(1), {
              get(target, property) {
                if (property === 'length') return length;
                throw new Error(
                  `Must not convert oversized data: ${String(property)} ${target.byteLength}`,
                );
              },
            });
      f.app.FileSystem!.readAsBinaryString = () => raw;
      const receipt = await f.host.apply(
        { type: 'document.saveCopy', fileName: '副本.xlsx', folder: 'C:\\out' },
        await f.host.readSelection(),
      );
      expect(receipt.outcome).toBe('guidance');
      expect(receipt.actions).toBeUndefined();
    },
  );
});

describe('WPS fileBytes DEV有界形状诊断', () => {
  afterEach(() => {
    vi.unstubAllEnvs();
  });

  function fixture(raw: unknown, reader: 'readAsBinaryString' | 'ReadFile' = 'readAsBinaryString') {
    const f = sheetFixture();
    const v = files(f.app);
    const fs = f.app.FileSystem!;
    const read = vi.fn(function (this: WpsFileSystem, _path: string) {
      expect(this).toBe(f.app.FileSystem);
      return raw;
    });
    fs.readAsBinaryString = reader === 'readAsBinaryString' ? read : undefined;
    if (reader === 'ReadFile') fs.ReadFile = read;
    f.book.SaveCopyAs = vi.fn((path) => v.data.set(path, 'PK\u0003\u0004created'));
    const apply = async () =>
      f.host.apply(
        { type: 'document.saveCopy', fileName: '副本.xlsx', folder: 'C:\\out' },
        await f.host.readSelection(),
      );
    return { ...f, ...v, fs, read, apply };
  }

  function diagnostic(message: string): Record<string, unknown> {
    const match = /\[WPS fileBytes DEV (\{[^\n]*\})\]/u.exec(message);
    expect(match).not.toBeNull();
    expect(match![0].length).toBeLessThan(512);
    return JSON.parse(match![1]!) as Record<string, unknown>;
  }

  const unknownMessage =
    '已请求保存副本，但未通过可靠核验：文件内容无法按字节读回核验。目标位置可能已生成文件，请人工检查；助手不报告完成。';

  it.each([
    ['undefined', undefined, { returnedType: 'undefined' }],
    ['null', null, { returnedType: 'object' }],
    ['number', 4, { returnedType: 'number' }],
    ['empty-string', '', { returnedType: 'string', stringLength: 0 }],
    ['unicode-string', 'SECRET秘', { returnedType: 'string', stringLength: 7 }],
    ['empty-uint8', new Uint8Array(0), { typedArrayLength: 0, typedArrayByteLength: 0 }],
    ['empty-buffer', new ArrayBuffer(0), { arrayBufferByteLength: 0 }],
    ['uint16', new Uint16Array(2), { typedArrayLength: 2, typedArrayByteLength: 4 }],
    ['data-view', new DataView(new ArrayBuffer(5)), { dataViewByteLength: 5 }],
    ['array', ['SECRET', 'C:\\private\\source.xlsx'], { arrayLength: 2 }],
    ['unknown-object', { path: 'C:\\private\\source.xlsx', token: 'SECRET' }, {}],
  ] as const)('DEV拒绝%s，仅报告准确容器形状且不发结果凭证', async (_name, raw, expected) => {
    vi.stubEnv('DEV', true);
    const f = fixture(raw);
    const receipt = await f.apply();
    expect(receipt.outcome).toBe('guidance');
    expect(receipt.actions).toBeUndefined();
    expect(f.read).toHaveBeenCalledExactlyOnceWith('C:\\out\\副本.xlsx');
    const shape = diagnostic(receipt.message);
    expect(shape).toStrictEqual({
      version: 2,
      readers: {
        readAsBinaryString: 'function',
        ReadFileAsArrayBuffer: 'missing',
        ReadFile: 'missing',
      },
      selectedReader: 'readAsBinaryString',
      returnedType: 'object',
      arrayBufferIsView: ArrayBuffer.isView(raw),
      ...expected,
    });
    for (const secret of ['SECRET', 'private', 'source.xlsx', '副本.xlsx', 'token'])
      expect(JSON.stringify(shape)).not.toContain(secret);
  });

  it('DEV不调用未知值的getter、then或toJSON，也不读取未选择的原生reader getter', async () => {
    vi.stubEnv('DEV', true);
    const forbidden = vi.fn(() => {
      throw new Error('C:\\private\\SECRET.xlsx?token=SECRET');
    });
    const raw = new Uint16Array(3);
    for (const key of ['length', 'byteLength', 'constructor', 'then', 'toJSON'])
      Object.defineProperty(raw, key, { get: forbidden });
    const f = fixture(raw);
    Object.defineProperty(f.fs, 'ReadFile', { get: forbidden });
    const receipt = await f.apply();
    expect(receipt.outcome).toBe('guidance');
    expect(diagnostic(receipt.message)).toStrictEqual({
      version: 2,
      readers: {
        readAsBinaryString: 'function',
        ReadFileAsArrayBuffer: 'missing',
        ReadFile: 'accessor-unread',
      },
      selectedReader: 'readAsBinaryString',
      returnedType: 'object',
      arrayBufferIsView: true,
      typedArrayLength: 3,
      typedArrayByteLength: 6,
    });
    expect(forbidden).not.toHaveBeenCalled();
    expect(receipt.message).not.toContain('SECRET');
    expect(receipt.message).not.toContain('private');
  });

  it('DEV记录实际选择的继承ReadFile，不调用另一个reader或探测then', async () => {
    vi.stubEnv('DEV', true);
    const then = vi.fn(() => {
      throw new Error('must not await or inspect this thenable');
    });
    const f = fixture({ then }, 'ReadFile');
    delete f.fs.ReadFile;
    Object.setPrototypeOf(f.fs, { ReadFile: f.read });
    const receipt = await f.apply();
    expect(receipt.outcome).toBe('guidance');
    expect(diagnostic(receipt.message)).toStrictEqual({
      version: 2,
      readers: {
        readAsBinaryString: 'undefined',
        ReadFileAsArrayBuffer: 'missing',
        ReadFile: 'function',
      },
      selectedReader: 'ReadFile',
      returnedType: 'object',
      arrayBufferIsView: false,
    });
    expect(f.read).toHaveBeenCalledExactlyOnceWith('C:\\out\\副本.xlsx');
    expect(then).not.toHaveBeenCalled();
  });

  it.each([false, true])(
    'DEV=%s时Latin1、Uint8Array、ArrayBuffer继续通过，首选reader不变',
    async (dev) => {
      vi.stubEnv('DEV', dev);
      const content = 'PK\u0003\u0004\u0000\u0080\u00ff';
      const bytes = Uint8Array.from(content, (character) => character.charCodeAt(0));
      for (const raw of [content, bytes, bytes.buffer]) {
        const f = fixture(raw);
        f.fs.ReadFile = vi.fn(() => {
          throw new Error('must not fall back');
        });
        const receipt = await f.apply();
        expect(receipt).toMatchObject({ outcome: 'completed', location: 'C:\\out\\副本.xlsx' });
        expect(receipt.actions).toHaveLength(2);
        expect(f.read).toHaveBeenCalledOnce();
        expect(f.fs.ReadFile).not.toHaveBeenCalled();
        expect(receipt.message).not.toContain('WPS fileBytes DEV');
      }
    },
  );

  it('ReadFile仅接受真实字节容器；看似Latin1的文本不能证明文件字节', async () => {
    vi.stubEnv('DEV', true);
    const content = 'PK\u0003\u0004\u00ff';
    const bytes = Uint8Array.from(content, (character) => character.charCodeAt(0));
    for (const raw of [content, bytes, bytes.buffer]) {
      const f = fixture(raw, 'ReadFile');
      const receipt = await f.apply();
      expect(receipt.outcome).toBe(typeof raw === 'string' ? 'guidance' : 'completed');
      if (typeof raw === 'string') {
        expect(receipt.actions).toBeUndefined();
        expect(receipt.location).toBeUndefined();
      }
      expect(f.read).toHaveBeenCalledOnce();
    }
  });

  it.each(['', 'SECRET秘', {}, new Uint8Array(0), new ArrayBuffer(0)])(
    '生产模式拒绝原有不支持值且错误文本不变（%s）',
    async (raw) => {
      vi.stubEnv('DEV', false);
      const f = fixture(raw);
      const descriptorInspection = vi.fn(() => {
        throw new Error('production must not inspect native reader descriptors');
      });
      f.app.FileSystem = new Proxy(f.fs, { getOwnPropertyDescriptor: descriptorInspection });
      const receipt = await f.apply();
      expect(receipt).toMatchObject({ outcome: 'guidance', message: unknownMessage });
      expect(receipt.actions).toBeUndefined();
      expect(descriptorInspection).not.toHaveBeenCalled();
    },
  );

  it.each([false, true])('DEV=%s时代理容器拒绝且不相信伪造的超限length', async (dev) => {
    vi.stubEnv('DEV', dev);
    const length = 128 * 1024 * 1024 + 1;
    const raw = new Proxy(new Uint8Array(1), {
      get(_target, property) {
        if (property === 'length') return length;
        throw new Error('must not read or convert container contents');
      },
    });
    const f = fixture(raw);
    const receipt = await f.apply();
    const reason = '文件内容无法按字节读回核验。';
    expect(receipt.outcome).toBe('guidance');
    expect(receipt.actions).toBeUndefined();
    if (dev)
      expect(diagnostic(receipt.message)).toStrictEqual({
        version: 2,
        readers: {
          readAsBinaryString: 'function',
          ReadFileAsArrayBuffer: 'missing',
          ReadFile: 'missing',
        },
        selectedReader: 'readAsBinaryString',
        returnedType: 'object',
        arrayBufferIsView: false,
      });
    else
      expect(receipt.message).toBe(
        `已请求保存副本，但未通过可靠核验：${reason}目标位置可能已生成文件，请人工检查；助手不报告完成。`,
      );
    expect(receipt.message).toContain(reason);
  });

  it('DEV描述符检查失败也保留原拒绝及有界形状', async () => {
    vi.stubEnv('DEV', true);
    const f = fixture(undefined);
    const descriptorInspection = vi.fn(() => {
      throw new Error('SECRET');
    });
    f.app.FileSystem = new Proxy(f.fs, { getOwnPropertyDescriptor: descriptorInspection });
    const receipt = await f.apply();
    expect(receipt.outcome).toBe('guidance');
    expect(receipt.message).toContain('文件内容无法按字节读回核验。');
    expect(diagnostic(receipt.message)).toMatchObject({
      readers: { ReadFile: 'inspection-unavailable' },
      returnedType: 'undefined',
    });
    expect(descriptorInspection).toHaveBeenCalledTimes(2);
    expect(receipt.message).not.toContain('SECRET');
  });
});

describe('WPS精确ReadFileAsArrayBuffer字节回退', () => {
  afterEach(() => {
    vi.unstubAllEnvs();
  });

  type BufferFileSystem = WpsFileSystem & {
    ReadFileAsArrayBuffer?: (path: string) => unknown;
  };
  const content =
    'PK\u0003\u0004' +
    // Synthetic byte corpus, not a native XLSX fixture: exercise every byte without decoding.
    Array.from({ length: 256 }, (_, index) => String.fromCharCode(index)).join('') +
    'tail';
  const byteArray = (value: string) =>
    Uint8Array.from(value, (character) => character.charCodeAt(0));

  function fixture(raw: unknown) {
    const f = sheetFixture();
    const v = files(f.app);
    const fs = f.app.FileSystem as BufferFileSystem;
    const preferred = vi.fn((_path: string): unknown => 'unsupported\u4e00');
    const fallback = vi.fn(function (this: BufferFileSystem, _path: string) {
      expect(this).toBe(f.app.FileSystem);
      return raw;
    });
    fs.readAsBinaryString = preferred;
    fs.ReadFileAsArrayBuffer = fallback;
    const forbiddenTextReader = vi.fn(() => {
      throw new Error('ReadFile must not be used to repair invalid binary reads');
    });
    Object.defineProperty(fs, 'ReadFile', { get: forbiddenTextReader, configurable: true });
    const save = vi.fn((path: string) => v.data.set(path, content));
    f.book.SaveCopyAs = save;
    const apply = async () =>
      f.host.apply(
        { type: 'document.saveCopy', fileName: '副本.xlsx', folder: 'C:\\out' },
        await f.host.readSelection(),
      );
    return { ...f, ...v, fs, preferred, fallback, forbiddenTextReader, save, apply };
  }

  it.each(['string', 'uint8', 'buffer'] as const)(
    '有效首选%s不会读取未选择的原生getter',
    async (representation) => {
      const f = fixture(undefined);
      const bytes = byteArray(content);
      f.preferred.mockReturnValue(
        representation === 'string' ? content : representation === 'uint8' ? bytes : bytes.buffer,
      );
      const unused = vi.fn(() => {
        throw new Error('unused reader getter');
      });
      Object.defineProperty(f.fs, 'ReadFileAsArrayBuffer', { get: unused });
      const receipt = await f.apply();
      expect(receipt.outcome).toBe('completed');
      expect(f.preferred).toHaveBeenCalledExactlyOnceWith('C:\\out\\副本.xlsx');
      expect(f.save).toHaveBeenCalledOnce();
      expect(unused).not.toHaveBeenCalled();
      expect(f.forbiddenTextReader).not.toHaveBeenCalled();
      expect(f.fallback).not.toHaveBeenCalled();
    },
  );

  it.each([
    ['undefined', undefined],
    ['empty-string', ''],
    ['same-length-unicode', '\u4e00'.repeat(content.length)],
    ['uint16', new Uint16Array(2)],
  ] as const)(
    '首选返回不支持值%s时只调用一次精确名称reader，不重复保存',
    async (_name, preferred) => {
      const f = fixture(byteArray(content).buffer);
      f.preferred.mockReturnValue(preferred);
      const receipt = await f.apply();
      expect(receipt).toMatchObject({ outcome: 'completed', location: 'C:\\out\\副本.xlsx' });
      expect(receipt.actions).toHaveLength(2);
      expect(f.preferred).toHaveBeenCalledExactlyOnceWith('C:\\out\\副本.xlsx');
      expect(f.fallback).toHaveBeenCalledExactlyOnceWith('C:\\out\\副本.xlsx');
      expect(f.forbiddenTextReader).not.toHaveBeenCalled();
      expect(f.save).toHaveBeenCalledOnce();
      expect(f.state.writes).toEqual([]);
      expect(f.book.FullName).toBe('C:\\work\\费用.xlsx');
    },
  );

  it('首选缺失时可独立使用精确reader，并以FileSystem作为this', async () => {
    const f = fixture(byteArray(content).buffer);
    f.fs.readAsBinaryString = undefined;
    const receipt = await f.apply();
    expect(receipt.outcome).toBe('completed');
    expect(f.preferred).not.toHaveBeenCalled();
    expect(f.fallback).toHaveBeenCalledExactlyOnceWith('C:\\out\\副本.xlsx');
    expect(f.forbiddenTextReader).not.toHaveBeenCalled();
    expect(f.save).toHaveBeenCalledOnce();
  });

  it('精确reader支持继承方法，但readAsArrayBuffer拼写不能替代它', async () => {
    const f = fixture(byteArray(content).buffer);
    delete f.fs.ReadFileAsArrayBuffer;
    const wrongSpelling = vi.fn(() => byteArray(content).buffer);
    Object.setPrototypeOf(f.fs, { readAsArrayBuffer: wrongSpelling });
    const blocked = await f.apply();
    expect(blocked.outcome).toBe('guidance');
    expect(blocked.actions).toBeUndefined();
    expect(wrongSpelling).not.toHaveBeenCalled();
    expect(f.forbiddenTextReader).not.toHaveBeenCalled();
    expect(f.save).toHaveBeenCalledOnce();

    const g = fixture(byteArray(content).buffer);
    delete g.fs.ReadFileAsArrayBuffer;
    Object.setPrototypeOf(g.fs, { ReadFileAsArrayBuffer: g.fallback });
    expect((await g.apply()).outcome).toBe('completed');
    expect(g.fallback).toHaveBeenCalledOnce();
  });

  it.each([
    ['undefined', undefined],
    ['null', null],
    ['empty-buffer', new ArrayBuffer(0)],
    ['empty-uint8', new Uint8Array(0)],
    ['latin1-string', content],
    // Deliberately synthetic five-byte prefix; the native probe did not retain its five characters.
    ['synthetic-five-byte-string', 'PK\u0003\u0004x'],
    ['unicode-string', '\u4e00'.repeat(content.length)],
    ['uint16', new Uint16Array(260)],
    ['signed-byte', new Int8Array(260)],
    ['clamped-byte', new Uint8ClampedArray(260)],
    ['data-view', new DataView(byteArray(content).buffer)],
    ['ordinary-array', [...byteArray(content)]],
    ['unknown-object', { byteLength: content.length, data: byteArray(content) }],
    ['shared-buffer', new SharedArrayBuffer(260)],
    ['shared-byte-view', new Uint8Array(new SharedArrayBuffer(260))],
    ['proxy-byte-view', new Proxy(byteArray(content), {})],
  ] as const)('精确reader的%s不能产生成功凭证或结果动作', async (_name, raw) => {
    const f = fixture(raw);
    const { runner } = createRuntime(f.host);
    const receipt = await runner.execute(
      (await runner.prepare('document.saveCopy', { fileName: '副本.xlsx', folder: 'C:\\out' })).id,
    );
    expect(receipt).toMatchObject({ outcome: 'guidance', canUndo: false });
    expect(receipt.location).toBeUndefined();
    expect(receipt.actions).toBeUndefined();
    expect(receipt.message).toContain('助手不报告完成');
    expect(f.fallback).toHaveBeenCalledExactlyOnceWith('C:\\out\\副本.xlsx');
    expect(f.forbiddenTextReader).not.toHaveBeenCalled();
    expect(f.save).toHaveBeenCalledOnce();
    expect(runner.history).toHaveLength(0);
    expect(f.state.writes).toEqual([]);
    expect(f.data.has('C:\\out\\副本.xlsx')).toBe(true);
    expect(f.open).not.toHaveBeenCalled();
  });

  it.each(['buffer', 'uint8'] as const)(
    '真实%s的shadow getter不参与转换；NUL、80和FF字节保持且打开前比较全部内容',
    async (representation) => {
      const backing = byteArray('outside-prefix' + content + 'outside-suffix');
      const view = new Uint8Array(backing.buffer, 14, content.length);
      const raw = representation === 'buffer' ? byteArray(content).buffer : view;
      const forbidden = vi.fn(() => {
        throw new Error('must not inspect returned object hooks');
      });
      for (const key of [
        'length',
        'byteLength',
        'buffer',
        'byteOffset',
        'subarray',
        'constructor',
        'then',
        'toJSON',
        Symbol.iterator,
        Symbol.toStringTag,
      ])
        Object.defineProperty(raw, key, { get: forbidden });
      const f = fixture(raw);
      const receipt = await f.apply();
      expect(receipt.outcome).toBe('completed');
      backing[0] = 0xff;
      backing[backing.length - 1] = 0;
      await f.host.openResult(receipt.actions![0]!.id);
      expect(f.open).toHaveBeenCalledExactlyOnceWith('C:\\out\\副本.xlsx', '');
      f.open.mockClear();
      // A same-length middle-byte change preserves the magic, tail and byte count.
      const changed = byteArray(content);
      changed[130] = changed[130]! ^ 1;
      f.fallback.mockReturnValue(changed);
      await expect(f.host.openResult(receipt.actions![0]!.id)).rejects.toMatchObject({
        code: 'STALE_SELECTION',
      });
      expect(f.open).not.toHaveBeenCalled();
      expect(f.forbiddenTextReader).not.toHaveBeenCalled();
      expect(forbidden).not.toHaveBeenCalled();
      expect(f.save).toHaveBeenCalledOnce();
    },
  );

  it('未知对象的length、then、toJSON及伪造toStringTag不能参与判定', async () => {
    const forbidden = vi.fn(() => {
      throw new Error('PRIVATE_TOKEN');
    });
    const raw = Object.create(null) as object;
    for (const key of [
      'length',
      'byteLength',
      'buffer',
      'constructor',
      'then',
      'toJSON',
      Symbol.toStringTag,
    ])
      Object.defineProperty(raw, key, { get: forbidden });
    const f = fixture(raw);
    const receipt = await f.apply();
    expect(receipt.outcome).toBe('guidance');
    expect(receipt.message).not.toContain('PRIVATE_TOKEN');
    expect(forbidden).not.toHaveBeenCalled();
    expect(f.forbiddenTextReader).not.toHaveBeenCalled();
  });

  it('首选抛异常立即停止，不调用备用reader或重复保存', async () => {
    const f = fixture(byteArray(content).buffer);
    f.preferred.mockImplementation(() => {
      throw new Error('PRIVATE_NATIVE_FAILURE');
    });
    const receipt = await f.apply();
    expect(receipt.outcome).toBe('guidance');
    expect(receipt.actions).toBeUndefined();
    expect(receipt.message).not.toContain('PRIVATE_NATIVE_FAILURE');
    expect(f.fallback).not.toHaveBeenCalled();
    expect(f.forbiddenTextReader).not.toHaveBeenCalled();
    expect(f.save).toHaveBeenCalledOnce();
  });

  it('精确reader抛异常立即停止，不再读取ReadFile或重做保存', async () => {
    const f = fixture(undefined);
    f.fallback.mockImplementation(() => {
      throw new Error('PRIVATE_NATIVE_FAILURE');
    });
    const receipt = await f.apply();
    expect(receipt.outcome).toBe('guidance');
    expect(receipt.actions).toBeUndefined();
    expect(receipt.message).not.toContain('PRIVATE_NATIVE_FAILURE');
    expect(f.fallback).toHaveBeenCalledOnce();
    expect(f.forbiddenTextReader).not.toHaveBeenCalled();
    expect(f.save).toHaveBeenCalledOnce();
  });

  it('真实超限ArrayBuffer在首选和精确reader均立即拒绝，不按影子长度转换', async () => {
    const oversized = new ArrayBuffer(128 * 1024 * 1024 + 1);
    const forbidden = vi.fn(() => {
      throw new Error('must use intrinsic length and stop before conversion');
    });
    Object.defineProperty(oversized, 'byteLength', { get: forbidden });
    for (const reader of ['preferred', 'fallback'] as const) {
      const f = fixture(oversized);
      if (reader === 'preferred') f.preferred.mockReturnValue(oversized);
      const receipt = await f.apply();
      expect(receipt.outcome).toBe('guidance');
      expect(receipt.actions).toBeUndefined();
      expect(receipt.message).toContain('文件超过 128 MiB');
      expect(f.fallback).toHaveBeenCalledTimes(reader === 'fallback' ? 1 : 0);
      expect(f.forbiddenTextReader).not.toHaveBeenCalled();
      expect(f.save).toHaveBeenCalledOnce();
    }
    expect(forbidden).not.toHaveBeenCalled();
  });

  it.each([false, true])('DEV=%s诊断仅记录精确reader的有界形状', async (dev) => {
    vi.stubEnv('DEV', dev);
    const f = fixture({ token: 'PRIVATE_TOKEN', path: 'C:\\private\\source.xlsx' });
    const receipt = await f.apply();
    expect(receipt.outcome).toBe('guidance');
    if (dev) {
      const match = /\[WPS fileBytes DEV (\{[^\n]*\})\]/u.exec(receipt.message);
      expect(match).not.toBeNull();
      expect(match![0].length).toBeLessThan(512);
      expect(JSON.parse(match![1]!)).toStrictEqual({
        version: 2,
        readers: {
          readAsBinaryString: 'function',
          ReadFileAsArrayBuffer: 'function',
          ReadFile: 'accessor-unread',
        },
        selectedReader: 'ReadFileAsArrayBuffer',
        returnedType: 'object',
        arrayBufferIsView: false,
      });
    } else expect(receipt.message).not.toContain('WPS fileBytes DEV');
    expect(receipt.message).not.toContain('PRIVATE_TOKEN');
    expect(receipt.message).not.toContain('private');
    expect(f.forbiddenTextReader).not.toHaveBeenCalled();
  });

  it('成功后精确reader变成undefined时打开结果失败，不退回文本reader', async () => {
    const f = fixture(byteArray(content).buffer);
    const receipt = await f.apply();
    expect(receipt.outcome).toBe('completed');
    f.fallback.mockReturnValue(undefined);
    await expect(f.host.openResult(receipt.actions![0]!.id)).rejects.toMatchObject({
      code: 'UNAVAILABLE',
    });
    expect(f.open).not.toHaveBeenCalled();
    expect(f.forbiddenTextReader).not.toHaveBeenCalled();
    expect(f.save).toHaveBeenCalledOnce();
  });

  it('首选是合法字节但文件签名错误时停止，不换reader掩盖内容核验失败', async () => {
    const f = fixture(byteArray(content).buffer);
    f.preferred.mockReturnValue('wrong-file-signature');
    const receipt = await f.apply();
    expect(receipt.outcome).toBe('guidance');
    expect(receipt.message).toContain('文件内容核验未通过');
    expect(receipt.actions).toBeUndefined();
    expect(f.fallback).not.toHaveBeenCalled();
    expect(f.forbiddenTextReader).not.toHaveBeenCalled();
    expect(f.save).toHaveBeenCalledOnce();
  });

  it.each(['valid', 'missing-header', 'missing-eof'] as const)(
    '精确字节读取后PDF仍执行头尾签名核验（%s）且不改变整工作簿范围',
    async (mode) => {
      const f = pdfFixture();
      const fs = f.app.FileSystem as BufferFileSystem;
      fs.readAsBinaryString = vi.fn(() => '\u4e00');
      const read = vi.fn((path: string) => {
        const value = f.data.get(path)!;
        return byteArray(
          mode === 'missing-header'
            ? value.replace('%PDF-', 'other')
            : mode === 'missing-eof'
              ? value.replace('%%EOF', 'other')
              : value,
        ).buffer;
      });
      fs.ReadFileAsArrayBuffer = read;
      const receipt = await f.host.apply(
        { type: 'document.exportPdf', fileName: '输出.pdf', folder: 'C:\\out' },
        await f.host.readSelection(),
      );
      expect(receipt.outcome).toBe(mode === 'valid' ? 'completed' : 'guidance');
      if (mode !== 'valid') expect(receipt.actions).toBeUndefined();
      expect(read).toHaveBeenCalledExactlyOnceWith('C:\\out\\输出.pdf');
      expect(f.exportPdf).toHaveBeenCalledExactlyOnceWith(
        91,
        'C:\\out\\输出.pdf',
        undefined,
        undefined,
        true,
        undefined,
        undefined,
        false,
      );
      expect(f.page.PrintArea).toBe('$A$1:$F$20');
      expect(f.state.writes).toEqual([]);
    },
  );

  it.each(['unchanged', 'target-middle-byte', 'source-middle-byte'] as const)(
    '文字副本的%s仍完整比较源、目标和保存后的源字节',
    async (mode) => {
      const f = textFixture();
      const v = files(f.app);
      const fs = f.app.FileSystem as BufferFileSystem;
      v.data.set('C:\\work\\原稿.docx', content);
      fs.readAsBinaryString = vi.fn(() => '\u4e00');
      const read = vi.fn((path: string) => byteArray(v.data.get(path)!).buffer);
      fs.ReadFileAsArrayBuffer = read;
      const different = content.slice(0, 130) + '\u00ff' + content.slice(131);
      if (mode !== 'unchanged')
        v.fs.copyFileSync.mockImplementation((source, target) => {
          v.data.set(target, mode === 'target-middle-byte' ? different : content);
          if (mode === 'source-middle-byte') v.data.set(source, different);
        });
      const receipt = await f.host.apply(
        { type: 'document.saveCopy', fileName: '副本.docx', folder: 'C:\\out' },
        await f.host.readSelection(),
      );
      expect(receipt.outcome).toBe(mode === 'unchanged' ? 'completed' : 'guidance');
      if (mode !== 'unchanged') expect(receipt.actions).toBeUndefined();
      expect(read.mock.calls.map(([path]) => path)).toEqual(
        mode === 'target-middle-byte'
          ? ['C:\\work\\原稿.docx', 'C:\\out\\副本.docx']
          : ['C:\\work\\原稿.docx', 'C:\\out\\副本.docx', 'C:\\work\\原稿.docx'],
      );
      expect(v.fs.copyFileSync).toHaveBeenCalledOnce();
      expect(f.source.FullName).toBe('C:\\work\\原稿.docx');
      expect(f.sourceWrites()).toBe(0);
    },
  );
});

describe('WPS新通知与原检查结果定位', () => {
  it.each(['documents', 'add', 'content'] as const)(
    '缺少新建通知接口%s时真实runner给出完整LF正文，并保留原稿恢复',
    async (what) => {
      const f = textFixture();
      const { runner } = createRuntime(f.host);
      const original = await f.host.readSelection();
      await runner.execute((await runner.prepare('text.enlarge')).id);
      if (what === 'documents') f.app.Documents = undefined;
      if (what === 'add') f.app.Documents = {} as NonNullable<WpsApplication['Documents']>;
      if (what === 'content') f.source.Content = undefined;
      const multiline = { ...fields, body: '第一段。\r\n第二段。\r第三段。\n末段。' };
      const result = await runner.execute(
        (await runner.prepare('document.notice', { notice: multiline })).id,
      );
      expect(result).toMatchObject({ outcome: 'guidance', canUndo: true });
      expect(result.message).toContain(noticeText(multiline).replace(/\r\n?/gu, '\n'));
      expect(result.message).not.toContain('\r');
      for (const value of [
        multiline.title,
        multiline.time,
        multiline.location,
        multiline.contact,
        '第一段。\n第二段。\n第三段。\n末段。',
      ])
        expect(result.message).toContain(value);
      expect(f.add).not.toHaveBeenCalled();
      expect(f.sourceWrites()).toBe(0);
      expect(runner.history).toHaveLength(1);
      await runner.undo();
      expect(await f.host.readSelection()).toEqual(original);
    },
  );

  it('真实runner原稿resize→notice→切回原稿→undo仍恢复原格式', async () => {
    const f = textFixture();
    const { runner } = createRuntime(f.host);
    const original = await f.host.readSelection();
    const selection = f.app.Selection;
    await runner.execute((await runner.prepare('text.enlarge')).id);
    expect((await f.host.readSelection()).fontSize).toBe(18);
    expect(
      await runner.execute((await runner.prepare('document.notice', { notice: fields })).id),
    ).toMatchObject({
      outcome: 'completed',
      canUndo: true,
    });
    expect(f.app.ActiveDocument).toBe(f.target);
    expect(runner.canUndo).toBe(true);
    const notification = f.target.Content!.Text;
    await expect(runner.undo()).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(runner.canUndo).toBe(true);
    f.app.ActiveDocument = f.source;
    f.app.Selection = selection;
    await runner.undo();
    expect(await f.host.readSelection()).toEqual(original);
    expect(runner.canUndo).toBe(false);
    expect(f.target.Content!.Text).toBe(notification);
    expect(f.sourceWrites()).toBe(0);
  });

  it('通知写入新建空白文档，原稿正文没有任何写入', async () => {
    const f = textFixture();
    const receipt = await f.host.apply(
      { type: 'document.notice', fields },
      await f.host.readSelection(),
    );
    expect(receipt).toMatchObject({ outcome: 'completed', canUndo: false });
    expect(receipt.message).toContain('未保存');
    expect(f.add).toHaveBeenCalledOnce();
    expect(f.target.Content!.Text.replace(/\r/gu, '\n').replace(/\n$/u, '')).toBe(
      noticeText(fields),
    );
    expect(f.sourceWrites()).toBe(0);
    expect(f.source.Content!.Text).toBe('原始正文\r');
  });

  it.each(['source', 'nonempty', 'wrong-owner'] as const)(
    '拒绝Add返回%s目标，不能写入原稿',
    async (what) => {
      const f = textFixture();
      if (what === 'source') f.app.Documents = { Add: () => f.source };
      if (what === 'nonempty') f.target.Content!.Text = '已有正文';
      if (what === 'wrong-owner') f.target.Content!.Document = f.source;
      await expect(
        f.host.apply({ type: 'document.notice', fields }, await f.host.readSelection()),
      ).rejects.toMatchObject({ code: 'INVALID_PLAN' });
      expect(f.sourceWrites()).toBe(0);
    },
  );

  it('Notice字段校验失败时不创建文档', async () => {
    const f = textFixture();
    await expect(
      f.host.apply(
        { type: 'document.notice', fields: { ...fields, title: '' } },
        await f.host.readSelection(),
      ),
    ).rejects.toMatchObject({ code: 'INVALID_PLAN' });
    expect(f.add).not.toHaveBeenCalled();
  });

  it.each(['before', 'range', 'select', 'readback'] as const)(
    '报告定位在 %s 阶段遇到同名同值副本时拒绝',
    async (step) => {
      const f = sheetFixture();
      const original = await f.host.readSelection({ includeCellTypes: true });
      const copy = { ...f.sheet };
      if (step === 'before') {
        f.app.ActiveSheet = copy;
        f.range.Worksheet = copy;
      }
      if (step === 'range') f.sheet.Range = () => ({ ...f.range, Worksheet: copy });
      if (step === 'select')
        f.app.WorksheetFunction!.IsError = () => {
          f.app.ActiveSheet = copy;
          return false;
        };
      if (step === 'readback') {
        const item = f.range.Cells!.Item;
        f.range.Cells!.Item = (r, c) => {
          const cell = item(r, c);
          const select = cell.Select!;
          cell.Select = () => {
            select();
            f.app.Selection!.Worksheet = copy;
          };
          return cell;
        };
      }
      await expect(f.host.locate(original, 1, 0)).rejects.toMatchObject({
        code: 'STALE_SELECTION',
      });
      if (step === 'before') expect(f.sheet.Range).not.toHaveBeenCalled();
      expect(f.state.selected).toEqual(step === 'readback' ? [2, 1] : []);
      expect(f.state.writes).toEqual([]);
    },
  );

  it('报告定位使用原区域内0-based坐标，移动选区后仍可定位且不写值', async () => {
    const f = sheetFixture();
    const original = await f.host.readSelection({ includeCellTypes: true });
    f.app.Selection = { ...f.range, Address: '$F$2:$G$4', Column: 6 };
    await f.host.locate(original, 2, 1);
    expect(f.state.selected).toEqual([3, 2]);
    expect(f.state.writes).toEqual([]);
    f.state.values[2]![1] = 999;
    await expect(f.host.locate(original, 1, 0)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(f.state.selected).toEqual([3, 2]);
  });

  it.each(['workbook', 'sheet', 'rename'] as const)(
    '逐格核对期间切换或重命名 %s，定位前拒绝',
    async (change) => {
      const f = sheetFixture();
      const original = await f.host.readSelection({ includeCellTypes: true });
      f.app.WorksheetFunction!.IsError = () => {
        if (change === 'workbook')
          f.app.ActiveWorkbook = { ...f.book, FullName: 'C:\\work\\另一份.xlsx' };
        if (change === 'sheet') f.app.ActiveSheet = { ...f.sheet, Name: '另一表' };
        if (change === 'rename') f.sheet.Name = '已改名';
        return false;
      };
      await expect(f.host.locate(original, 1, 0)).rejects.toMatchObject({
        code: 'STALE_SELECTION',
      });
      expect(f.state.selected).toEqual([]);
    },
  );

  it.each(['move', 'row', 'column', 'size', 'sheet', 'owner'] as const)(
    '逐格核对期间原区域发生 %s，即使值相同也不调用 Select',
    async (change) => {
      const f = sheetFixture();
      const original = await f.host.readSelection({ includeCellTypes: true });
      f.app.WorksheetFunction!.IsError = vi
        .fn(() => false)
        .mockImplementationOnce(() => {
          if (change === 'move') Object.assign(f.range, { Address: '$B$3:$C$5', Row: 3 });
          if (change === 'row') f.range.Row = 3;
          if (change === 'column') f.range.Column = 3;
          if (change === 'size') f.range.Rows!.Count = 4;
          if (change === 'sheet') f.range.Worksheet = { ...f.sheet, Name: '同值另一表' };
          if (change === 'owner') f.range.Worksheet = { ...f.sheet, Parent: { Name: '其他.xlsx' } };
          return false;
        });
      await expect(f.host.locate(original, 1, 0)).rejects.toMatchObject({
        code: 'STALE_SELECTION',
      });
      expect(f.state.selected).toEqual([]);
    },
  );

  it('取定位目标时原值变化，选择前拒绝', async () => {
    const f = sheetFixture();
    const original = await f.host.readSelection();
    const cells = f.range.Cells!;
    const item = cells.Item;
    cells.Item = (row, column) => {
      f.state.values[2]![1] = 888;
      return item(row, column);
    };
    await expect(f.host.locate(original, 1, 0)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(f.state.selected).toEqual([]);
  });

  it('定位后回读相同坐标但属于另一工作簿时不报告成功', async () => {
    const f = sheetFixture();
    const original = await f.host.readSelection();
    f.range.Cells!.Item = () => ({
      Select: () => {
        f.app.Selection = {
          Row: 3,
          Column: 2,
          Rows: { Count: 1 },
          Columns: { Count: 1 },
          Areas: { Count: 1 },
          Worksheet: { ...f.sheet, Parent: { Name: '同名表.xlsx' } },
        };
      },
    });
    await expect(f.host.locate(original, 1, 0)).rejects.toMatchObject({ code: 'UNAVAILABLE' });
  });

  it('工作表名含感叹号时按完整表名匹配，只将原地址传给 Range', async () => {
    const f = sheetFixture();
    f.sheet.Name = 'Sales!2025';
    const original = await f.host.readSelection({ includeCellTypes: true });
    f.sheet.Name = 'Sales';
    await expect(f.host.locate(original, 1, 0)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(f.sheet.Range).not.toHaveBeenCalled();
    expect(f.state.selected).toEqual([]);
    f.sheet.Name = 'Sales!2025';
    await f.host.locate(original, 1, 0);
    expect(f.sheet.Range).toHaveBeenCalledWith('$B$2:$C$4');
    expect(f.state.selected).toEqual([2, 1]);
  });

  it('区域标签本身含有表名时不向 Range 提交地址', async () => {
    const f = sheetFixture();
    f.range.Address = '别表!$B$2:$C$4';
    const original = await f.host.readSelection();
    await expect(f.host.locate(original, 1, 0)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(f.sheet.Range).not.toHaveBeenCalled();
    expect(f.state.selected).toEqual([]);
  });

  it.each([
    [-1, 0],
    [0, -1],
    [3, 0],
    [0, 2],
    [0.5, 0],
  ])('拒绝越界/非整数定位%s,%s', async (r, c) => {
    const f = sheetFixture();
    await expect(f.host.locate(await f.host.readSelection(), r, c)).rejects.toMatchObject({
      code: 'INVALID_PLAN',
    });
    expect(f.state.selected).toEqual([]);
  });

  it('dispose同时撤销恢复凭证与结果动作', async () => {
    const f = sheetFixture();
    const receipt = await f.host.apply({ type: 'sheet.header' }, await f.preview());
    f.host.dispose();
    await expect(f.host.undo(receipt)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
    await expect(f.host.openResult('opaque-id')).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
  });
});
