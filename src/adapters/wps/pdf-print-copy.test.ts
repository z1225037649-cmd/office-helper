import { afterEach, describe, expect, it, vi } from 'vitest';
import type { ExtendedActionPlan, SelectionSnapshot } from '../../core/contracts';
import type { WpsApplication, WpsSelection, WpsWindow, WpsWorkbook, WpsWorksheet } from './bridge';
import { exportPdfPrintCopy, type PdfPrintCopyContext } from './pdf-print-copy';
import { WpsTasks } from './tasks';
import { etCells, etPdf } from './sheet-pdf-clipping.test-support';

type Scalar = string | number | boolean | null;
type Point =
  | 'save'
  | 'open'
  | 'wrap'
  | 'fit'
  | 'saveLayout'
  | 'reopen'
  | 'export'
  | 'beforeClose'
  | 'afterClose'
  | 'activate';
interface TabState {
  values: Scalar[][];
  formulas: Scalar[][];
  wraps: boolean[][];
  heights: number[];
  hiddenRows: boolean[];
  hiddenColumns: boolean[];
  widths: number[];
}
const plan: Extract<ExtendedActionPlan, { type: 'document.exportPdf' }> = {
  type: 'document.exportPdf',
  mode: 'printCopy',
  scope: 'document',
  fileName: '结果.pdf',
  folder: 'C:\\out',
};
const snapshot: SelectionSnapshot = {
  documentId: 'source:9',
  documentName: '原稿.xlsx',
  kind: 'sheet',
  targetId: '明细!$A$1:$C$4',
  targetLabel: 'A1:C4',
  revision: 'v1',
  values: [['文本']],
};

function fixture(pdf = '%PDF-1.7\ncopy-content\n%%EOF\n') {
  const files = new Map<string, string>([['C:\\work\\原稿.xlsx', 'PK\u0003\u0004source-package']]);
  const calls: {
    target: 'source' | 'copy' | 'print' | 'global';
    action: string;
    address?: string;
  }[] = [];
  const hooks: Partial<Record<Point, () => unknown>> = {};
  let openedBooks: WpsWorkbook[] = [];
  const app: WpsApplication = {
    Enum: { xlSheetVisible: 47, xlTypePDF: 91, msoFileDialogSaveAs: 53 },
    WorksheetFunction: { IsError: () => false },
    FileSystem: {
      Exists: (path) =>
        files.has(path) || ['C:\\out', 'C:\\work'].includes(path.replace(/\\$/u, '')),
      readdirSync: () => [],
      readAsBinaryString: (path) => files.get(path),
    },
  };
  for (const key of [
    'Calculation',
    'CalculateBeforeSave',
    'AskToUpdateLinks',
    'AutomationSecurity',
    'DisplayAlerts',
  ])
    Object.defineProperty(app, key, {
      get: () => {
        throw new Error(`global read:${key}`);
      },
      set: () => {
        calls.push({ target: 'global', action: key });
        throw new Error(`global write:${key}`);
      },
    });
  const originalTabs: TabState[] = [0, 1].map((index) => {
    const values: Scalar[][] = [
      [`  前导空格与很长的合同编号_${'长'.repeat(80)}  `, 0, false],
      ['第二行需要换行的说明', 30, `另一张表${index}`],
      ['隐藏行文字不得换行', 9, null],
      ['', '正文最后一行', 909],
    ];
    const formulas = structuredClone(values);
    formulas[1]![1] = '=SUM(B1:B1)';
    return {
      values,
      formulas,
      wraps: values.map((row) => row.map(() => false)),
      heights: [20, 22, 24, 26],
      hiddenRows: [false, false, true, false],
      hiddenColumns: [false, false, false],
      widths: [12, 10, 8],
    };
  });
  const makeBook = (
    target: 'source' | 'copy' | 'print',
    fullName: string,
    tabs: TabState[],
    hwnd: number,
  ) => {
    const state = {
      fullName,
      name: fullName.slice(fullName.lastIndexOf('\\') + 1),
      saved: true,
      readOnly: target === 'print',
      windowCount: 1,
      closeNoEffect: false,
      visible: 47,
      protected: false,
      tabs,
      rangeParent: undefined as WpsWorksheet | undefined,
      formulaUnknown: false,
    };
    const book: WpsWorkbook = { Name: state.name };
    for (const [property, key] of [
      ['Name', 'name'],
      ['FullName', 'fullName'],
      ['Saved', 'saved'],
      ['ReadOnly', 'readOnly'],
    ] as const)
      Object.defineProperty(book, property, {
        configurable: true,
        get: () => state[key],
        set: () => {
          calls.push({ target, action: property });
          throw new Error(`forbidden book setter ${property}`);
        },
      });
    const sheets: WpsWorksheet[] = [];
    const window: WpsWindow = {
      Hwnd: hwnd,
      Activate: vi.fn(() => {
        calls.push({ target, action: 'Activate' });
        app.ActiveWorkbook = book;
        app.ActiveWindow = window;
        app.ActiveSheet = sheets[0];
        hooks.activate?.();
      }),
    };
    book.Windows = {
      get Count() {
        return state.windowCount;
      },
      Item: () => window,
    };
    for (let index = 0; index < tabs.length; index++) {
      const data = tabs[index]!;
      const sheet: WpsWorksheet = {
        Name: index ? '范围哨兵' : '明细',
        Parent: book,
        get Visible() {
          return state.visible;
        },
        get ProtectContents() {
          return state.protected;
        },
      };
      sheet.UsedRange = {
        Parent: sheet,
        Worksheet: sheet,
        Areas: { Count: 1 },
        Row: 1,
        Column: 1,
        Rows: { Count: data.values.length },
        Columns: { Count: data.widths.length },
      };
      sheet.Range = (address) => {
        const match = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/u.exec(address);
        if (!match) throw new Error(`unsupported test address ${address}`);
        const column = match[1]!.charCodeAt(0) - 65;
        const row = Number(match[2]) - 1;
        const lastColumn = match[3] ? match[3].charCodeAt(0) - 65 : column;
        const range: WpsSelection = {
          Parent: state.rangeParent ?? sheet,
          Worksheet: sheet,
          Areas: { Count: 1 },
          Row: row + 1,
          Column: column + 1,
          Rows: {
            Count: 1,
            Parent: sheet,
            Worksheet: sheet,
            Areas: { Count: 1 },
            Row: row + 1,
            Column: column + 1,
            Columns: { Count: lastColumn - column + 1 },
            EntireRow: {
              get Hidden() {
                return data.hiddenRows[row];
              },
            },
            AutoFit: vi.fn(() => {
              calls.push({ target, action: 'AutoFit', address: `${sheet.Name}!${address}` });
              if (target !== 'copy') throw new Error('AutoFit forbidden');
              data.heights[row] = 66;
              hooks.fit?.();
            }),
          },
          Columns: { Count: lastColumn - column + 1 },
          EntireRow: {
            get Hidden() {
              return data.hiddenRows[row];
            },
          },
          EntireColumn: {
            get Hidden() {
              return data.hiddenColumns[column];
            },
          },
          get RowHeight() {
            return data.heights[row];
          },
          get ColumnWidth() {
            return data.widths[column];
          },
          set ColumnWidth(_value) {
            calls.push({ target, action: 'ColumnWidth', address });
            throw new Error('column width setter forbidden');
          },
          get WrapText() {
            return data.wraps[row]![column];
          },
          set WrapText(value) {
            calls.push({ target, action: 'WrapText', address: `${sheet.Name}!${address}` });
            if (target !== 'copy') throw new Error('WrapText forbidden');
            data.wraps[row]![column] = value === true;
            hooks.wrap?.();
          },
          get Value2() {
            return data.values[row]![column];
          },
          set Value2(_value) {
            calls.push({ target, action: 'Value2', address });
            throw new Error('value setter forbidden');
          },
          get Formula() {
            return state.formulaUnknown ? undefined : data.formulas[row]![column];
          },
          set Formula(_value) {
            calls.push({ target, action: 'Formula', address });
            throw new Error('formula setter forbidden');
          },
          MergeCells: false,
        };
        return range;
      };
      sheets.push(sheet);
    }
    book.Sheets = { Count: sheets.length, Item: (index) => sheets[index - 1]! };
    book.Close = vi.fn((...args) => {
      calls.push({ target, action: 'Close' });
      expect(args).toEqual([false, undefined, false]);
      hooks.beforeClose?.();
      if (!state.closeNoEffect) {
        openedBooks = openedBooks.filter((item) => item !== book);
        app.ActiveWorkbook = original.book;
        app.ActiveWindow = original.window;
        app.ActiveSheet = original.sheets[0];
      }
      hooks.afterClose?.();
    });
    book.ExportAsFixedFormat = vi.fn((...args) => {
      calls.push({ target, action: 'Export' });
      expect(args).toEqual([
        91,
        'C:\\out\\结果.pdf',
        undefined,
        undefined,
        true,
        undefined,
        undefined,
        false,
      ]);
      hooks.export?.();
      files.set(args[1], pdf);
    });
    return { book, window, sheets, state };
  };
  const original = makeBook('source', 'C:\\work\\原稿.xlsx', originalTabs, 9);
  let copied: ReturnType<typeof makeBook> | undefined;
  let printed: ReturnType<typeof makeBook> | undefined;
  let savedLayout: TabState[] | undefined;
  app.ActiveWorkbook = original.book;
  app.ActiveWindow = original.window;
  app.ActiveSheet = original.sheets[0];
  openedBooks = [original.book];
  original.book.SaveCopyAs = vi.fn((path) => {
    calls.push({ target: 'source', action: 'SaveCopyAs' });
    hooks.save?.();
    files.set(path, 'PK\u0003\u0004copy-package');
  });
  const workbooks: NonNullable<WpsApplication['Workbooks']> = {
    get Count() {
      return openedBooks.length;
    },
    Item: (index) => openedBooks[index - 1]!,
    Open: vi.fn((path, updateLinks, readOnly) => {
      expect(updateLinks).toBe(0);
      if (readOnly) {
        expect(savedLayout).toBeDefined();
        printed = makeBook('print', path, structuredClone(savedLayout!), 20);
      } else {
        copied = makeBook('copy', path, structuredClone(originalTabs), 19);
        copied.book.SaveCopyAs = vi.fn(function (this: WpsWorkbook, dest) {
          expect(this).toBe(copied!.book);
          calls.push({ target: 'copy', action: 'SaveCopyAs' });
          savedLayout = structuredClone(copied!.state.tabs);
          files.set(dest, 'PK\u0003\u0004print-package');
          hooks.saveLayout?.();
        });
      }
      const active = readOnly ? printed! : copied!;
      openedBooks.push(active.book);
      app.ActiveWorkbook = active.book;
      app.ActiveWindow = active.window;
      app.ActiveSheet = active.sheets[0];
      return (hooks[readOnly ? 'reopen' : 'open']?.() as WpsWorkbook | undefined) ?? active.book;
    }),
  };
  app.Workbooks = workbooks;
  const dialog = {
    Title: '',
    ButtonName: '',
    InitialFileName: '',
    Show: vi.fn(() => -1),
    SelectedItems: { Count: 1, Item: () => 'C:\\out\\结果.pdf' },
  };
  app.FileDialog = vi.fn(() => dialog);
  const context: PdfPrintCopyContext = {
    application: () => app,
    verifySelection: vi.fn(async () => {
      if (app.ActiveWorkbook !== original.book || app.ActiveWindow !== original.window)
        throw new Error('source selection mismatch');
    }),
    absolutePath: (raw) =>
      /^[A-Z]:\\(?:[^\\/:<>?*|]+\\)*[^\\/:<>?*|]+$/u.test(raw) ? raw : undefined,
    exists: (fs, path) => fs.Exists!(path) === true,
    directoryExists: (_fs, path) => ['C:\\out', 'C:\\work'].includes(path.replace(/\\$/u, '')),
    fileBytes: (_fs, path) => {
      const bytes = files.get(path);
      if (!bytes) throw new Error('byte read failed');
      return bytes;
    },
  };
  const intervene = () => {
    const third = makeBook('copy', 'C:\\other\\第三文档.xlsx', structuredClone(originalTabs), 29);
    openedBooks.push(third.book);
    app.ActiveWorkbook = third.book;
    app.ActiveWindow = third.window;
    app.ActiveSheet = third.sheets[0];
  };
  return {
    app,
    context,
    files,
    calls,
    hooks,
    original,
    originalTabs,
    dialog,
    workbooks,
    get copied() {
      return copied!;
    },
    get printed() {
      return printed!;
    },
    get openedBooks() {
      return openedBooks;
    },
    intervene,
  };
}

afterEach(() => vi.restoreAllMocks());

describe('独立打印副本的所有权与生命周期', () => {
  it('副本 PDF 疑似裁字时仍关闭副本、返回原窗口和保留首份文件', async () => {
    const raw = etPdf(etCells([7.8, 7.8, 7.8, 7.8]));
    const f = fixture(raw);
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result).toMatchObject({
      outcome: 'guidance',
      message: expect.stringMatching(
        /第 1 页.*裁切.*结果\.pdf.*逐页核对分页、表头、正文和末行。页数相同也可能缺字。/u,
      ),
    });
    expect(f.printed.book.ExportAsFixedFormat).toHaveBeenCalledOnce();
    expect(f.copied.book.Close).toHaveBeenCalledOnce();
    expect(f.printed.book.Close).toHaveBeenCalledOnce();
    expect(f.original.window.Activate).toHaveBeenCalledTimes(2);
    expect(f.files.get('C:\\out\\结果.pdf')).toBe(raw);
    expect(f.openedBooks).toEqual([f.original.book]);
  });
  it('只在工作副本中处理可见文本，只读复开打印副本导出，原稿及隐藏行不写', async () => {
    const f = fixture();
    const before = structuredClone(f.originalTabs);
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('completed');
    expect(result.location).toBe('C:\\out\\结果.pdf');
    expect(f.originalTabs).toEqual(before);
    expect(f.calls.filter((call) => call.target === 'source')).toEqual([
      { target: 'source', action: 'SaveCopyAs' },
      { target: 'source', action: 'Activate' },
      { target: 'source', action: 'Activate' },
    ]);
    expect(
      f.calls.some(
        (call) =>
          ['Saved', 'Value2', 'Formula', 'ColumnWidth'].includes(call.action) ||
          call.target === 'global',
      ),
    ).toBe(false);
    expect(f.calls.filter((call) => call.action === 'WrapText')).toHaveLength(8);
    expect(f.calls.filter((call) => call.action === 'AutoFit')).toHaveLength(6);
    expect(
      f.calls
        .filter((call) => ['WrapText', 'AutoFit'].includes(call.action))
        .some((call) => /!.*3/u.test(call.address!)),
    ).toBe(false);
    expect(f.copied.state.tabs.map((tab) => tab.heights[2])).toEqual([24, 24]);
    expect(f.copied.state.tabs.map((tab) => tab.formulas)).toEqual(
      before.map((tab) => tab.formulas),
    );
    expect(f.copied.state.tabs.map((tab) => tab.widths)).toEqual(before.map((tab) => tab.widths));
    expect(f.original.book.Close).not.toHaveBeenCalled();
    expect(f.copied.book.Close).toHaveBeenCalledOnce();
    expect(f.copied.book.ExportAsFixedFormat).not.toHaveBeenCalled();
    expect(f.printed.book.ExportAsFixedFormat).toHaveBeenCalledOnce();
    expect(f.printed.book.Close).toHaveBeenCalledOnce();
    expect(f.printed.state.tabs).toEqual(f.copied.state.tabs);
    expect(f.original.window.Activate).toHaveBeenCalledTimes(2);
    expect(f.openedBooks).toEqual([f.original.book]);
    expect(f.files.size).toBe(4);
    expect(result.message).toContain(f.copied.state.fullName);
    expect(result.message).toContain(f.printed.state.fullName);
    expect(result.message).toContain('只读复开');
  });
  it('实际 SaveCopyAs getter 切到第三簿时，最终守卫在创建文件前拒绝', async () => {
    const f = fixture();
    const save = f.original.book.SaveCopyAs!;
    const beforeFiles = [...f.files.entries()];
    const beforeTabs = structuredClone(f.originalTabs);
    let reads = 0;
    Object.defineProperty(f.original.book, 'SaveCopyAs', {
      configurable: true,
      get: () => {
        if (++reads === 2) f.intervene();
        return save;
      },
    });
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(reads).toBe(2);
    expect(result.outcome).toBe('guidance');
    expect(save).not.toHaveBeenCalled();
    expect(f.workbooks.Open).not.toHaveBeenCalled();
    expect(f.original.book.ExportAsFixedFormat).not.toHaveBeenCalled();
    expect(f.original.book.Close).not.toHaveBeenCalled();
    expect(f.original.window.Activate).not.toHaveBeenCalled();
    expect(f.calls).toEqual([]);
    expect([...f.files.entries()]).toEqual(beforeFiles);
    expect(f.originalTabs).toEqual(beforeTabs);
  });
  it('位置窗口取消时不请求创建、打开、关闭或激活任何文件', async () => {
    const f = fixture();
    f.dialog.Show.mockReturnValue(0);
    const result = await exportPdfPrintCopy(f.context, { ...plan, folder: undefined });
    expect(result.outcome).toBe('cancelled');
    expect(f.files.size).toBe(1);
    expect(f.calls).toEqual([]);
    expect(f.workbooks.Open).not.toHaveBeenCalled();
  });
  it('原生目录返回不同的包装对象时，即使路径、句柄和内容都相同，也只提示手工导出', async () => {
    const f = fixture();
    f.workbooks.Item = () => new Proxy(f.original.book, {});
    f.original.book.Windows!.Item = () => new Proxy(f.original.window, {});
    const result = await exportPdfPrintCopy(f.context, { ...plan, folder: undefined });
    expect(result.outcome).toBe('guidance');
    expect(result.message).toContain('无法确认当前窗口和原稿');
    expect(f.dialog.Show).not.toHaveBeenCalled();
    expect(f.files.size).toBe(1);
    expect(f.calls).toEqual([]);
  });
  it.each(['工作簿', '窗口'] as const)('独立打印副本提示无法核对的%s，创建前停止', async (kind) => {
    const f = fixture();
    if (kind === '工作簿') f.workbooks.Item = () => new Proxy(f.original.book, {});
    else f.original.book.Windows!.Item = () => new Proxy(f.original.window, {});
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('guidance');
    expect(result.message).toContain(`无法核对当前${kind}的对象引用`);
    expect(result.message).toContain('手动另存工作簿');
    expect(result.message).toContain('未请求创建副本或 PDF');
    expect(f.files.size).toBe(1);
    expect(f.calls).toEqual([]);
  });
  it('已存在的 PDF 不覆盖，且不创建中间副本', async () => {
    const f = fixture();
    f.files.set('C:\\out\\结果.pdf', 'original');
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('guidance');
    expect(f.calls).toEqual([]);
    expect(f.files.get('C:\\out\\结果.pdf')).toBe('original');
  });
  it('副本只使用不重名的同目录路径，碰撞无法分配时零创建', async () => {
    const f = fixture();
    const uuid = '00000000-0000-4000-8000-000000000001';
    vi.spyOn(crypto, 'randomUUID').mockReturnValue(uuid);
    f.files.set(`C:\\out\\OfficeHelper_打印副本_${uuid}.xlsx`, 'existing');
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('guidance');
    expect(result.message).toContain('不重名');
    expect(f.calls).toEqual([]);
  });
  it('副本路径紧随 PDF 目录且不覆盖原稿，UpdateLinks 固定为 0', async () => {
    const f = fixture();
    await exportPdfPrintCopy(f.context, plan);
    const path = vi.mocked(f.original.book.SaveCopyAs!).mock.calls[0]![0];
    expect(path).toMatch(/^C:\\out\\OfficeHelper_工作副本_[\da-f-]+\.xlsx$/u);
    const printPath = path.replace('工作副本', '打印副本');
    expect(f.copied.book.SaveCopyAs).toHaveBeenCalledWith(printPath);
    expect(f.workbooks.Open).toHaveBeenNthCalledWith(1, path, 0, false);
    expect(f.workbooks.Open).toHaveBeenNthCalledWith(2, printPath, 0, true);
    expect(f.files.get('C:\\work\\原稿.xlsx')).toBe('PK\u0003\u0004source-package');
  });
  it.each(['occupied', 'changed-work', 'third', 'handle'] as const)(
    '读取工作副本另存方法时发生 %s，不能继续创建打印副本',
    async (change) => {
      const f = fixture();
      const save = vi.fn();
      f.hooks.fit = () => {
        Object.defineProperty(f.copied.book, 'SaveCopyAs', {
          get() {
            const path = f.copied.state.fullName;
            if (change === 'occupied') f.files.set(path.replace('工作副本', '打印副本'), 'other');
            if (change === 'changed-work') f.files.set(path, 'PK\u0003\u0004other');
            if (change === 'third') f.intervene();
            if (change === 'handle') f.copied.window.Hwnd = 99;
            return save;
          },
        });
        f.hooks.fit = undefined;
      };
      const result = await exportPdfPrintCopy(f.context, plan);
      expect(result.outcome).toBe('guidance');
      expect(save).not.toHaveBeenCalled();
      expect(f.workbooks.Open).toHaveBeenCalledOnce();
      expect(f.files.has('C:\\out\\结果.pdf')).toBe(false);
      if (change === 'occupied') expect([...f.files.values()]).toContain('other');
      if (change === 'third' || change === 'handle') {
        expect(f.copied.book.Close).not.toHaveBeenCalled();
        expect(f.original.window.Activate).not.toHaveBeenCalled();
      }
    },
  );
  it.each(['missing', 'corrupt', 'changed-before-reopen', 'copy-recalculated'] as const)(
    '打印副本另存后 %s 不复开或导出，告知可能残留的两个路径',
    async (change) => {
      const f = fixture();
      f.hooks.saveLayout = () => {
        const path = f.copied.state.fullName.replace('工作副本', '打印副本');
        if (change === 'missing') f.files.delete(path);
        if (change === 'corrupt') f.files.set(path, 'bad');
        if (change === 'changed-before-reopen')
          f.hooks.afterClose = () => f.files.set(path, 'PK\u0003\u0004other');
        if (change === 'copy-recalculated') f.copied.state.tabs[0]!.values[1]![1] = 31;
      };
      const result = await exportPdfPrintCopy(f.context, plan);
      expect(result.outcome).toBe('guidance');
      expect(result.message).toContain(f.copied.state.fullName);
      expect(result.message).toContain(f.copied.state.fullName.replace('工作副本', '打印副本'));
      expect(result.message).toContain('尚未确认排版已保存');
      expect(f.copied.book.Close).toHaveBeenCalledOnce();
      expect(f.workbooks.Open).toHaveBeenCalledOnce();
      expect(f.files.has('C:\\out\\结果.pdf')).toBe(false);
    },
  );
  it.each([
    'wrap',
    'height',
    'hidden',
    'width',
    'formula',
    'value',
    'changed-disk',
    'wrong-path',
    'writable',
    'reuse-work',
    'pdf-exists',
  ] as const)('只读复开打印副本后发现 %s，停止导出', async (change) => {
    const f = fixture();
    f.hooks.reopen = () => {
      const state = f.printed.state;
      const tab = state.tabs[1]!;
      if (change === 'wrap') tab.wraps[0]![0] = false;
      if (change === 'height') tab.heights[0] = 20;
      if (change === 'hidden') tab.hiddenRows[2] = false;
      if (change === 'width') tab.widths[1] = 9;
      if (change === 'formula') tab.formulas[1]![1] = '=30';
      if (change === 'value') tab.values[1]![1] = '30';
      if (change === 'changed-disk') f.files.set(state.fullName, 'PK\u0003\u0004changed');
      if (change === 'wrong-path') state.fullName = f.copied.state.fullName;
      if (change === 'writable') state.readOnly = false;
      if (change === 'reuse-work') return f.copied.book;
      if (change === 'pdf-exists') f.files.set('C:\\out\\结果.pdf', 'other');
    };
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('guidance');
    expect(f.copied.book.Close).toHaveBeenCalledOnce();
    expect(f.printed.book.ExportAsFixedFormat).not.toHaveBeenCalled();
    expect(f.files.get('C:\\out\\结果.pdf')).toBe(change === 'pdf-exists' ? 'other' : undefined);
    const owned = !['wrong-path', 'writable', 'reuse-work'].includes(change);
    expect(f.printed.book.Close).toHaveBeenCalledTimes(owned ? 1 : 0);
    if (owned) expect(f.openedBooks).toEqual([f.original.book]);
  });
  it.each(['close', 'selection', 'work', 'print', 'pdf'] as const)(
    '打印副本关闭阶段发生 %s 异常，不能再次关闭或报告完成',
    async (change) => {
      const f = fixture();
      f.hooks.export = () => {
        if (change === 'close')
          f.hooks.beforeClose = () => {
            throw new Error('close failed');
          };
        if (change === 'selection')
          f.context.verifySelection = async () => {
            throw new Error('selection changed');
          };
        f.hooks.afterClose = () => {
          if (change === 'work') f.files.set(f.copied.state.fullName, 'PK\u0003\u0004other');
          if (change === 'print') f.files.set(f.printed.state.fullName, 'PK\u0003\u0004other');
          if (change === 'pdf') f.files.set('C:\\out\\结果.pdf', '%PDF-other\n%%EOF');
        };
      };
      const result = await exportPdfPrintCopy(f.context, plan);
      expect(result.outcome).toBe('guidance');
      expect(result.message).toContain('结果.pdf');
      expect(f.printed.book.Close).toHaveBeenCalledOnce();
      expect(f.original.window.Activate).toHaveBeenCalledTimes(change === 'close' ? 1 : 2);
      expect(f.original.book.Close).not.toHaveBeenCalled();
    },
  );
  it.each([
    'missing-workbooks',
    'unsaved',
    'missing-windows',
    'hidden-sheet',
    'protected-sheet',
    'chart-sheet',
    'formula-unknown',
    'source-range-parent',
    'oversized-range',
  ])('%s 预检失配零产物', async (variant) => {
    const f = fixture();
    if (variant === 'missing-workbooks') f.app.Workbooks = undefined;
    if (variant === 'unsaved') f.original.state.saved = false;
    if (variant === 'missing-windows') f.original.book.Windows = undefined;
    if (variant === 'hidden-sheet') f.original.state.visible = 0;
    if (variant === 'protected-sheet') f.original.state.protected = true;
    if (variant === 'chart-sheet') f.original.sheets[1]!.Range = undefined;
    if (variant === 'formula-unknown') f.original.state.formulaUnknown = true;
    if (variant === 'source-range-parent') f.original.state.rangeParent = f.original.sheets[1];
    if (variant === 'oversized-range') f.original.sheets[0]!.UsedRange!.Rows!.Count = 5001;
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('guidance');
    expect(f.calls).toEqual([]);
    expect(f.files.size).toBe(1);
  });
  it('隐藏列中的文本不改换行', async () => {
    const f = fixture();
    f.originalTabs.forEach((tab) => {
      tab.hiddenColumns[0] = true;
    });
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('completed');
    expect(
      f.calls
        .filter((call) => call.action === 'WrapText')
        .some((call) => /!A/u.test(call.address!)),
    ).toBe(false);
  });
  it.each([
    'source-object',
    'wrong-path',
    'cross-range-parent',
    'multiple-windows',
    'same-hwnd',
    'formula-recalculated',
    'fresh-sheet-wrapper',
  ])('%s 不得导出或报告完成', async (variant) => {
    const f = fixture();
    f.hooks.open = () => {
      if (variant === 'source-object') return f.original.book;
      if (variant === 'wrong-path') f.copied.state.fullName = 'C:\\out\\冒名副本.xlsx';
      if (variant === 'cross-range-parent') f.copied.state.rangeParent = f.original.sheets[0];
      if (variant === 'multiple-windows') f.copied.state.windowCount = 2;
      if (variant === 'same-hwnd') f.copied.window.Hwnd = 9;
      if (variant === 'formula-recalculated') f.copied.state.tabs[0]!.values[1]![1] = 31;
      if (variant === 'fresh-sheet-wrapper')
        f.copied.book.Sheets!.Item = (index) => ({ ...f.copied.sheets[index - 1]! });
    };
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('guidance');
    expect(f.copied.book.ExportAsFixedFormat).not.toHaveBeenCalled();
    expect(
      f.calls.some(
        (call) => call.target === 'source' && !['SaveCopyAs', 'Activate'].includes(call.action),
      ),
    ).toBe(false);
  });
  it.each(['save', 'open', 'wrap', 'fit', 'saveLayout', 'reopen', 'export'] as const)(
    '%s 抛错仍明确保留状态，不报告完成',
    async (point) => {
      const f = fixture();
      f.hooks[point] = () => {
        throw new Error(`native failure ${point}`);
      };
      const result = await exportPdfPrintCopy(f.context, plan);
      expect(result.outcome).toBe('guidance');
      expect(result.message).toContain(`native failure ${point}`);
      expect(result.message).toContain('副本');
      if (['wrap', 'fit', 'saveLayout', 'reopen', 'export'].includes(point))
        expect(f.copied.book.Close).toHaveBeenCalledOnce();
      expect(f.original.book.Close).not.toHaveBeenCalled();
    },
  );
  it.each(['save', 'open', 'wrap', 'fit', 'saveLayout', 'reopen', 'export'] as const)(
    '%s 期间第三文档介入，不关闭或抢焦点',
    async (point) => {
      const f = fixture();
      f.hooks[point] = f.intervene;
      const result = await exportPdfPrintCopy(f.context, plan);
      expect(result.outcome).toBe('guidance');
      const second = point === 'reopen' || point === 'export';
      expect(f.original.window.Activate).toHaveBeenCalledTimes(second ? 1 : 0);
      if (second) expect(f.printed.book.Close).not.toHaveBeenCalled();
      expect(f.original.book.Close).not.toHaveBeenCalled();
      if (point !== 'save') expect(f.copied.book.Close).toHaveBeenCalledTimes(second ? 1 : 0);
    },
  );
  it('关闭无效果必须读回发现，不激活原窗口', async () => {
    const f = fixture();
    f.hooks.open = () => {
      f.copied.state.closeNoEffect = true;
    };
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('guidance');
    expect(result.message).toContain('关闭副本');
    expect(f.original.window.Activate).not.toHaveBeenCalled();
  });
  it('Close 抛错不写 Saved、不以未关闭副本报告完成', async () => {
    const f = fixture();
    f.hooks.beforeClose = () => {
      throw new Error('cannot close');
    };
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('guidance');
    expect(result.message).toContain('cannot close');
    expect(f.original.window.Activate).not.toHaveBeenCalled();
    expect(f.calls.some((call) => call.action === 'Saved')).toBe(false);
  });
  it('关闭后其他文档取得焦点，不调用原窗口 Activate', async () => {
    const f = fixture();
    f.hooks.afterClose = f.intervene;
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('guidance');
    expect(f.original.window.Activate).not.toHaveBeenCalled();
  });
  it('两次正常关闭后旧句柄均为空且已回原窗，直接核对选区，不激活窗口', async () => {
    const f = fixture();
    const activate = f.original.window.Activate;
    f.hooks.afterClose = () => {
      Object.defineProperty((f.printed ?? f.copied).window, 'Hwnd', { get: () => null });
      Object.defineProperty(f.original.window, 'Activate', {
        configurable: true,
        get: () => {
          throw new Error('已回原窗，无需获取激活方法');
        },
      });
    };
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('completed');
    expect(activate).not.toHaveBeenCalled();
    expect(f.context.verifySelection).toHaveBeenCalledTimes(3);
    expect(f.printed.book.ExportAsFixedFormat).toHaveBeenCalledOnce();
    expect(f.openedBooks).toEqual([f.original.book]);
  });
  it.each(['同簿异窗', '第三簿', '选区改变', '原稿字节变化', '旧句柄恢复'] as const)(
    '关闭后旧句柄为空但%s，不激活也不复开打印件',
    async (change) => {
      const f = fixture();
      const other: WpsWindow = { Hwnd: 10, Activate: vi.fn() };
      f.original.book.Windows = { Count: 2, Item: (i) => (i === 1 ? f.original.window : other) };
      f.hooks.afterClose = () => {
        let reads = 0;
        Object.defineProperty(f.copied.window, 'Hwnd', {
          get: () => (change === '旧句柄恢复' && reads++ > 0 ? 19 : null),
        });
        if (change === '同簿异窗') f.app.ActiveWindow = other;
        if (change === '第三簿') f.intervene();
        if (change === '原稿字节变化') f.files.set(f.original.state.fullName, 'changed');
        if (change === '选区改变')
          vi.mocked(f.context.verifySelection).mockRejectedValueOnce(new Error('选区改变'));
      };
      const result = await exportPdfPrintCopy(f.context, plan);
      expect(result.outcome).toBe('guidance');
      if (change === '选区改变') expect(result.message).toContain('选区改变');
      expect(f.original.window.Activate).not.toHaveBeenCalled();
      expect(other.Activate).not.toHaveBeenCalled();
      expect(f.workbooks.Open).toHaveBeenCalledOnce();
    },
  );
  it.each(['关闭前为空', '抛错', '未定义', '零'] as const)(
    '%s 仍拒绝副本句柄异常',
    async (change) => {
      const f = fixture();
      f.hooks[change === '关闭前为空' ? 'saveLayout' : 'afterClose'] = () => {
        Object.defineProperty(f.copied.window, 'Hwnd', {
          get: () => {
            if (change === '抛错') throw new Error('不可读');
            return change === '零' ? 0 : change === '未定义' ? undefined : null;
          },
        });
      };
      const result = await exportPdfPrintCopy(f.context, plan);
      expect(result.outcome).toBe('guidance');
      expect(result.message).toContain('句柄');
      expect(f.copied.book.Close).toHaveBeenCalledTimes(change === '关闭前为空' ? 0 : 1);
      expect(f.original.window.Activate).not.toHaveBeenCalled();
      expect(f.workbooks.Open).toHaveBeenCalledOnce();
    },
  );
  it('原窗口 Activate 失配不报告完成，且只尝试捕获的窗口一次', async () => {
    const f = fixture();
    f.hooks.activate = f.intervene;
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('guidance');
    expect(f.original.window.Activate).toHaveBeenCalledOnce();
  });
  it('PDF 字节无效时关闭副本并回源，但仍报告未通过', async () => {
    const f = fixture();
    const read = f.context.fileBytes;
    f.context.fileBytes = (fs, path) => (path.endsWith('.pdf') ? 'not a PDF' : read(fs, path));
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('guidance');
    expect(result.message).toContain('EOF');
    expect(f.copied.book.Close).toHaveBeenCalledOnce();
    expect(f.printed.book.Close).toHaveBeenCalledOnce();
    expect(f.original.window.Activate).toHaveBeenCalledTimes(2);
  });
  it('源内容或隐藏行在副本运行时变化，即使导出返回也不报完成', async () => {
    const f = fixture();
    f.hooks.wrap = () => {
      f.originalTabs[0]!.heights[2] = 100;
    };
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('guidance');
    expect(result.message).toContain('隐藏行');
    expect(f.copied.book.ExportAsFixedFormat).not.toHaveBeenCalled();
  });
  it('新入口通过 tasks 显式 mode 分派并使用原字节辅助函数', async () => {
    const f = fixture();
    const tasks = new WpsTasks({
      kind: 'sheet',
      application: () => f.app,
      documentId: () => snapshot.documentId,
      readSelection: async () => snapshot,
      invalidateText: vi.fn(),
    });
    const result = await tasks.apply(plan, snapshot);
    expect(result.outcome).toBe('completed');
    expect(f.workbooks.Open).toHaveBeenCalledTimes(2);
    expect(
      f.calls.filter((call) => call.target === 'source' && call.action === 'WrapText'),
    ).toEqual([]);
  });
  it('原稿有两个窗口时恢复捕获的那个窗口，不恢复第一个窗口', async () => {
    const f = fixture();
    const captured: WpsWindow = {
      Hwnd: 10,
      Activate: vi.fn(() => {
        f.app.ActiveWorkbook = f.original.book;
        f.app.ActiveWindow = captured;
      }),
    };
    f.original.book.Windows = {
      Count: 2,
      Item: (index) => (index === 1 ? f.original.window : captured),
    };
    f.app.ActiveWindow = captured;
    f.context.verifySelection = vi.fn(async () => {
      if (f.app.ActiveWorkbook !== f.original.book || f.app.ActiveWindow !== captured)
        throw new Error('captured window mismatch');
    });
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('completed');
    expect(captured.Activate).toHaveBeenCalledTimes(2);
    expect(f.original.window.Activate).not.toHaveBeenCalled();
  });
  it('已有第三文档在换行期间取得焦点，不激活原稿或关闭副本', async () => {
    const f = fixture();
    f.intervene();
    const thirdBook = f.app.ActiveWorkbook;
    const thirdWindow = f.app.ActiveWindow;
    f.app.ActiveWorkbook = f.original.book;
    f.app.ActiveWindow = f.original.window;
    f.app.ActiveSheet = f.original.sheets[0];
    f.hooks.wrap = () => {
      f.app.ActiveWorkbook = thirdBook;
      f.app.ActiveWindow = thirdWindow;
    };
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('guidance');
    expect(f.copied.book.Close).not.toHaveBeenCalled();
    expect(f.original.window.Activate).not.toHaveBeenCalled();
    expect(f.app.ActiveWindow).toBe(thirdWindow);
  });
  it('适配期间副本新增窗口，不能调用会忽略 SaveChanges 的 Close', async () => {
    const f = fixture();
    f.hooks.fit = () => {
      f.copied.state.windowCount = 2;
    };
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('guidance');
    expect(f.copied.book.Close).not.toHaveBeenCalled();
    expect(f.original.window.Activate).not.toHaveBeenCalled();
  });
  it('逐个写入前重新验证可见范围，刚被隐藏的后续行不写', async () => {
    const f = fixture();
    f.hooks.wrap = () => {
      f.copied.state.tabs[0]!.hiddenRows[1] = true;
    };
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('guidance');
    expect(
      f.calls.filter((call) => call.action === 'WrapText').map((call) => call.address),
    ).toEqual(['明细!A1']);
    expect(f.copied.book.ExportAsFixedFormat).not.toHaveBeenCalled();
  });
  it('目标在打开副本期间被占用，导出前再次检查而不覆盖', async () => {
    const f = fixture();
    f.hooks.open = () => {
      f.files.set('C:\\out\\结果.pdf', 'other-result');
    };
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('guidance');
    expect(f.copied.book.ExportAsFixedFormat).not.toHaveBeenCalled();
    expect(f.files.get('C:\\out\\结果.pdf')).toBe('other-result');
    expect(f.copied.book.Close).toHaveBeenCalledOnce();
  });
  it('返回原窗口后选区读回失败，不能报告完成', async () => {
    const f = fixture();
    f.context.verifySelection = vi
      .fn()
      .mockResolvedValueOnce(undefined)
      .mockRejectedValueOnce(new Error('selection readback mismatch'));
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('guidance');
    expect(result.message).toContain('selection readback mismatch');
    expect(f.original.window.Activate).toHaveBeenCalledOnce();
    expect(f.copied.book.Close).toHaveBeenCalledOnce();
  });
  it.each(['wrap', 'fit', 'export', 'afterClose', 'activate'] as const)(
    '%s 期间同一副本窗口的 Hwnd 漂移不能继续成功或做后续原生操作',
    async (point) => {
      const f = fixture();
      f.hooks[point] = () => {
        (point === 'export' ? f.printed : f.copied).window.Hwnd = 39;
      };
      const result = await exportPdfPrintCopy(f.context, plan);
      expect(result.outcome).toBe('guidance');
      expect(result.message).toContain('句柄');
      expect(f.copied.book.ExportAsFixedFormat).not.toHaveBeenCalled();
      if (point === 'export') {
        expect(f.printed.book.ExportAsFixedFormat).toHaveBeenCalledOnce();
        expect(f.printed.book.Close).not.toHaveBeenCalled();
      }
      expect(f.copied.book.Close).toHaveBeenCalledTimes(
        ['export', 'afterClose', 'activate'].includes(point) ? 1 : 0,
      );
      expect(f.original.window.Activate).toHaveBeenCalledTimes(
        ['export', 'activate'].includes(point) ? 1 : 0,
      );
      if (point === 'wrap') {
        expect(f.calls.filter((call) => call.action === 'WrapText')).toHaveLength(1);
        expect(f.calls.filter((call) => call.action === 'AutoFit')).toHaveLength(0);
      }
      if (point === 'fit') {
        expect(f.calls.filter((call) => call.action === 'WrapText')).toHaveLength(1);
        expect(f.calls.filter((call) => call.action === 'AutoFit')).toHaveLength(1);
      }
    },
  );
  it('读取下一个待写单元格的公式时句柄漂移，不能执行该次 WrapText', async () => {
    const f = fixture();
    f.hooks.fit = () => {
      const sheet = f.copied.sheets[0]!;
      const range = sheet.Range!.bind(sheet);
      sheet.Range = (address) => {
        const cell = range(address);
        if (address === 'A2')
          Object.defineProperty(cell, 'Formula', {
            get: () => {
              f.copied.window.Hwnd = 39;
              return f.copied.state.tabs[0]!.formulas[1]![0];
            },
          });
        return cell;
      };
      f.hooks.fit = undefined;
    };
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('guidance');
    expect(f.calls.filter((call) => call.action === 'WrapText')).toHaveLength(1);
    expect(f.copied.book.ExportAsFixedFormat).not.toHaveBeenCalled();
    expect(f.copied.book.Close).not.toHaveBeenCalled();
    expect(f.original.window.Activate).not.toHaveBeenCalled();
  });
  it('一旦读到漂移就锁定失败，下次句柄读回原值也不能关闭或激活', async () => {
    const f = fixture();
    f.hooks.wrap = () => {
      let reads = 0;
      Object.defineProperty(f.copied.window, 'Hwnd', {
        get: () => (++reads <= 2 ? 39 : 19),
      });
      f.hooks.wrap = undefined;
    };
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('guidance');
    expect(f.copied.book.Close).not.toHaveBeenCalled();
    expect(f.original.window.Activate).not.toHaveBeenCalled();
    expect(f.copied.book.ExportAsFixedFormat).not.toHaveBeenCalled();
    expect(f.calls.filter((call) => call.action === 'WrapText')).toHaveLength(1);
  });
  it.each(['changed', 'invalid', 'throws'] as const)(
    '窗口枚举中间一次 Hwnd %s 也必须锁存，不可被首尾正确读回掩盖',
    async (variant) => {
      const f = fixture();
      let reads = 0;
      f.hooks.wrap = () => {
        Object.defineProperty(f.copied.window, 'Hwnd', {
          get: () => {
            if (++reads === 2) {
              if (variant === 'throws') throw new Error('middle Hwnd read failed');
              return variant === 'invalid' ? 0 : 39;
            }
            return 19;
          },
        });
        f.hooks.wrap = undefined;
      };
      const result = await exportPdfPrintCopy(f.context, plan);
      expect(reads).toBe(2);
      expect(result.outcome).toBe('guidance');
      expect(result.message).toContain('句柄');
      expect(f.copied.book.ExportAsFixedFormat).not.toHaveBeenCalled();
      expect(f.copied.book.Close).not.toHaveBeenCalled();
      expect(f.original.window.Activate).not.toHaveBeenCalled();
      expect(f.calls.filter((call) => call.action === 'WrapText')).toHaveLength(1);
      expect(f.calls.filter((call) => call.action === 'AutoFit')).toHaveLength(0);
    },
  );
  it('认领副本保留窗口枚举已读到的句柄，不把之后漂移值作为新基准', async () => {
    const f = fixture();
    f.hooks.open = () => {
      let active = f.copied.window;
      let first = true;
      Object.defineProperty(f.app, 'ActiveWindow', {
        get: () => {
          if (first) {
            first = false;
            f.copied.window.Hwnd = 39;
          }
          return active;
        },
        set: (window: WpsWindow) => {
          active = window;
        },
      });
    };
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('guidance');
    expect(f.calls.filter((call) => call.action === 'WrapText')).toHaveLength(0);
    expect(f.copied.book.ExportAsFixedFormat).not.toHaveBeenCalled();
    expect(f.copied.book.Close).not.toHaveBeenCalled();
    expect(f.original.window.Activate).not.toHaveBeenCalled();
  });
  it('取得 AutoFit 的行对象期间句柄漂移，不能执行该次 AutoFit', async () => {
    const f = fixture();
    f.hooks.wrap = () => {
      const sheet = f.copied.sheets[0]!;
      const range = sheet.Range!.bind(sheet);
      sheet.Range = (address) => {
        const outer = range(address);
        if (address.includes(':')) {
          const rows = outer.Rows;
          Object.defineProperty(outer, 'Rows', {
            get: () => {
              f.copied.window.Hwnd = 39;
              return rows;
            },
          });
        }
        return outer;
      };
      f.hooks.wrap = undefined;
    };
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('guidance');
    expect(f.calls.filter((call) => call.action === 'AutoFit')).toHaveLength(0);
    expect(f.copied.book.ExportAsFixedFormat).not.toHaveBeenCalled();
    expect(f.copied.book.Close).not.toHaveBeenCalled();
    expect(f.original.window.Activate).not.toHaveBeenCalled();
  });
  it('最后一次目标存在检查令句柄漂移，不能执行 Export', async () => {
    const f = fixture();
    const exists = f.context.exists;
    f.context.exists = (fs, path) => {
      if (path.endsWith('.pdf') && f.printed) f.printed.window.Hwnd = 39;
      return exists(fs, path);
    };
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('guidance');
    expect(f.printed.book.ExportAsFixedFormat).not.toHaveBeenCalled();
    expect(f.printed.book.Close).not.toHaveBeenCalled();
    expect(f.original.window.Activate).toHaveBeenCalledOnce();
  });
  it('读取 Close 方法时句柄漂移，不能调用已取得的方法', async () => {
    const f = fixture();
    let close: WpsWorkbook['Close'];
    f.hooks.export = () => {
      close = f.printed.book.Close;
      Object.defineProperty(f.printed.book, 'Close', {
        get: () => {
          f.printed.window.Hwnd = 39;
          return close;
        },
      });
    };
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('guidance');
    expect(close).not.toHaveBeenCalled();
    expect(f.original.window.Activate).toHaveBeenCalledOnce();
  });
  it('关闭后读取原稿字节期间句柄漂移，不能抢回原窗口', async () => {
    const f = fixture();
    const bytes = f.context.fileBytes;
    let afterClose = false;
    f.hooks.afterClose = () => {
      afterClose = true;
    };
    f.context.fileBytes = (fs, path) => {
      if (afterClose) f.copied.window.Hwnd = 39;
      return bytes(fs, path);
    };
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('guidance');
    expect(f.copied.book.Close).toHaveBeenCalledOnce();
    expect(f.original.window.Activate).not.toHaveBeenCalled();
  });
  it.each([
    'parent',
    'worksheet',
    'areas',
    'row',
    'column',
    'columns',
    'count',
    'hidden',
    'unknown-hidden',
    'missing-metadata',
  ] as const)('实际 Rows 的 %s 不符时在 AutoFit 前拒绝，隐藏行保持零写入', async (variant) => {
    const f = fixture();
    const redirected = vi.fn(() => {
      f.copied.state.tabs[0]!.heights[2] = 77;
    });
    f.hooks.wrap = () => {
      const sheet = f.copied.sheets[0]!;
      const range = sheet.Range!.bind(sheet);
      sheet.Range = (address) => {
        const outer = range(address);
        if (address.includes(':')) {
          const rows = outer.Rows!;
          if (variant === 'parent') rows.Parent = f.original.sheets[0];
          if (variant === 'worksheet') rows.Worksheet = f.original.sheets[0];
          if (variant === 'areas') rows.Areas = { Count: 2 };
          if (variant === 'row') rows.Row = 3;
          if (variant === 'column') rows.Column = 2;
          if (variant === 'columns') rows.Columns = { Count: 16384 };
          if (variant === 'count') rows.Count = 2;
          if (variant === 'hidden') rows.EntireRow = { Hidden: true };
          if (variant === 'unknown-hidden') rows.EntireRow = { Hidden: null };
          if (variant === 'missing-metadata') rows.Worksheet = undefined;
          rows.AutoFit = redirected;
        }
        return outer;
      };
      f.hooks.wrap = undefined;
    };
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('guidance');
    expect(redirected).not.toHaveBeenCalled();
    expect(f.calls.filter((call) => call.action === 'AutoFit')).toHaveLength(0);
    expect(f.copied.state.tabs.map((tab) => tab.heights[2])).toEqual([24, 24]);
    expect(f.copied.book.ExportAsFixedFormat).not.toHaveBeenCalled();
  });
  it('原稿预检同样核验实际 Rows 元数据，缺失时零创建', async () => {
    const f = fixture();
    const sheet = f.original.sheets[0]!;
    const range = sheet.Range!.bind(sheet);
    sheet.Range = (address) => {
      const outer = range(address);
      if (address.includes(':')) outer.Rows!.Worksheet = undefined;
      return outer;
    };
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('guidance');
    expect(f.calls).toEqual([]);
    expect(f.files.size).toBe(1);
  });
  it('读行高导致实际 Rows 刚被隐藏时仍在该次 AutoFit 前拒绝', async () => {
    const f = fixture();
    const redirected = vi.fn(() => {
      f.copied.state.tabs[0]!.heights[2] = 77;
    });
    f.hooks.wrap = () => {
      const sheet = f.copied.sheets[0]!;
      const range = sheet.Range!.bind(sheet);
      sheet.Range = (address) => {
        const outer = range(address);
        if (address.includes(':')) {
          const actualRows = outer.Rows!;
          actualRows.AutoFit = redirected;
          let reads = 0;
          Object.defineProperty(outer, 'RowHeight', {
            get: () => {
              if (++reads === 2) actualRows.EntireRow = { Hidden: true };
              return 20;
            },
          });
        }
        return outer;
      };
      f.hooks.wrap = undefined;
    };
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('guidance');
    expect(redirected).not.toHaveBeenCalled();
    expect(f.copied.state.tabs.map((tab) => tab.heights[2])).toEqual([24, 24]);
    expect(f.copied.book.ExportAsFixedFormat).not.toHaveBeenCalled();
  });
  it('Rows 最终核验后直接适配可见行，无关 Hwnd getter 不得插入并重定向到隐藏行', async () => {
    const f = fixture();
    const fitted: { row: number | undefined; hidden: unknown }[] = [];
    f.hooks.wrap = () => {
      const sheet = f.copied.sheets[0]!;
      const range = sheet.Range!.bind(sheet);
      sheet.Range = (address) => {
        const outer = range(address);
        if (address === 'A1:C1') {
          const rows = outer.Rows!;
          rows.AutoFit = function () {
            fitted.push({ row: this.Row, hidden: this.EntireRow?.Hidden });
            f.copied.state.tabs[0]!.heights[this.Row! - 1] = 77;
            f.calls.push({ target: 'copy', action: 'AutoFit', address: '明细!A1:C1' });
          };
          let heightReads = 0;
          Object.defineProperty(outer, 'RowHeight', {
            get: () => {
              if (++heightReads === 2)
                Object.defineProperty(f.copied.window, 'Hwnd', {
                  configurable: true,
                  get: () => {
                    rows.Row = 3;
                    rows.EntireRow = { Hidden: true };
                    return 19;
                  },
                });
              return f.copied.state.tabs[0]!.heights[0];
            },
          });
        }
        return outer;
      };
      f.hooks.wrap = undefined;
    };
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('completed');
    expect(fitted).toEqual([{ row: 1, hidden: false }]);
    expect(f.copied.state.tabs.map((tab) => tab.heights[2])).toEqual([24, 24]);
  });
  it('直接调用捕获的 AutoFit，不读取函数自身可重定向 Rows 的 call getter', async () => {
    const f = fixture();
    const fitted: number[] = [];
    let callGetterReads = 0;
    f.hooks.wrap = () => {
      const sheet = f.copied.sheets[0]!;
      const range = sheet.Range!.bind(sheet);
      sheet.Range = (address) => {
        const outer = range(address);
        if (address === 'A1:C1') {
          const rows = outer.Rows!;
          const fit = function (this: NonNullable<WpsSelection['Rows']>) {
            fitted.push(this.Row!);
            f.copied.state.tabs[0]!.heights[this.Row! - 1] = 77;
            f.calls.push({ target: 'copy', action: 'AutoFit', address: '明细!A1:C1' });
          };
          Object.defineProperty(fit, 'call', {
            get: () => {
              callGetterReads++;
              rows.Row = 3;
              rows.EntireRow = { Hidden: true };
              return Function.prototype.call;
            },
          });
          rows.AutoFit = fit;
        }
        return outer;
      };
      f.hooks.wrap = undefined;
    };
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('completed');
    expect(callGetterReads).toBe(0);
    expect(fitted).toEqual([1]);
    expect(f.copied.state.tabs.map((tab) => tab.heights[2])).toEqual([24, 24]);
  });
  it('直接调用捕获的 Export，不读取函数自身可漂移副本句柄的 call getter', async () => {
    const f = fixture();
    const before = structuredClone(f.originalTabs);
    const receivers: WpsWorkbook[] = [];
    let exportCopy: WpsWorkbook['ExportAsFixedFormat'];
    let callGetterReads = 0;
    f.hooks.reopen = () => {
      exportCopy = f.printed.book.ExportAsFixedFormat;
      const captured = function (
        this: WpsWorkbook,
        ...args: Parameters<NonNullable<WpsWorkbook['ExportAsFixedFormat']>>
      ) {
        receivers.push(this);
        return Reflect.apply(exportCopy!, this, args);
      };
      Object.defineProperty(captured, 'call', {
        get: () => {
          callGetterReads++;
          f.printed.window.Hwnd = 39;
          return Function.prototype.call;
        },
      });
      f.printed.book.ExportAsFixedFormat = captured;
    };
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('completed');
    expect(callGetterReads).toBe(0);
    expect(receivers).toHaveLength(1);
    expect(receivers[0]).toBe(f.printed.book);
    expect(exportCopy).toHaveBeenCalledOnce();
    expect(f.originalTabs).toEqual(before);
    expect(f.printed.state.tabs.map((tab) => tab.heights[2])).toEqual([24, 24]);
  });
  it('直接调用捕获的 Close，不读取函数自身可漂移副本句柄的 call getter', async () => {
    const f = fixture();
    const before = structuredClone(f.originalTabs);
    const receivers: WpsWorkbook[] = [];
    let closeCopy: WpsWorkbook['Close'];
    let callGetterReads = 0;
    f.hooks.open = () => {
      closeCopy = f.copied.book.Close;
      const captured = function (
        this: WpsWorkbook,
        ...args: Parameters<NonNullable<WpsWorkbook['Close']>>
      ) {
        receivers.push(this);
        return Reflect.apply(closeCopy!, this, args);
      };
      Object.defineProperty(captured, 'call', {
        get: () => {
          callGetterReads++;
          f.copied.window.Hwnd = 39;
          return Function.prototype.call;
        },
      });
      f.copied.book.Close = captured;
    };
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('completed');
    expect(callGetterReads).toBe(0);
    expect(receivers).toHaveLength(1);
    expect(receivers[0]).toBe(f.copied.book);
    expect(closeCopy).toHaveBeenCalledOnce();
    expect(f.originalTabs).toEqual(before);
    expect(f.copied.state.tabs.map((tab) => tab.heights[2])).toEqual([24, 24]);
  });
  it('直接调用捕获的 Activate，不读取函数自身可切换到第三文档的 call getter', async () => {
    const f = fixture();
    const before = structuredClone(f.originalTabs);
    const receivers: WpsWindow[] = [];
    const activateSource = f.original.window.Activate;
    let callGetterReads = 0;
    const captured = function (this: WpsWindow) {
      receivers.push(this);
      return Reflect.apply(activateSource!, this, []);
    };
    Object.defineProperty(captured, 'call', {
      get: () => {
        callGetterReads++;
        f.intervene();
        return Function.prototype.call;
      },
    });
    f.original.window.Activate = captured;
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('completed');
    expect(callGetterReads).toBe(0);
    expect(receivers).toHaveLength(2);
    expect(receivers[1]).toBe(f.original.window);
    expect(receivers[0]).toBe(f.original.window);
    expect(activateSource).toHaveBeenCalledTimes(2);
    expect(f.originalTabs).toEqual(before);
    expect(f.copied.state.tabs.map((tab) => tab.heights[2])).toEqual([24, 24]);
    expect(f.openedBooks).toEqual([f.original.book]);
  });
  it('Rows getter 后续换对象时只调用已捕获且已校验的原对象', async () => {
    const f = fixture();
    const redirected = vi.fn(() => {
      f.copied.state.tabs[0]!.heights[2] = 77;
    });
    f.hooks.wrap = () => {
      for (const sheet of f.copied.sheets) {
        const range = sheet.Range!.bind(sheet);
        sheet.Range = (address) => {
          const outer = range(address);
          if (address.includes(':')) {
            const captured = outer.Rows!;
            const replacement = { ...captured, Row: 3, AutoFit: redirected };
            let reads = 0;
            Object.defineProperty(outer, 'Rows', {
              get: () => (++reads === 1 ? captured : replacement),
            });
          }
          return outer;
        };
      }
      f.hooks.wrap = undefined;
    };
    const result = await exportPdfPrintCopy(f.context, plan);
    expect(result.outcome).toBe('completed');
    expect(redirected).not.toHaveBeenCalled();
    expect(f.calls.filter((call) => call.action === 'AutoFit')).toHaveLength(6);
    expect(f.copied.state.tabs.map((tab) => tab.heights[2])).toEqual([24, 24]);
  });
  it('真实 tasks 分派接受 exact-only 原始字节方法并核对全部源、副本和 PDF 字节', async () => {
    const f = fixture();
    f.app.FileSystem!.readAsBinaryString = undefined;
    const read = vi.fn((path: string) => {
      const text = f.files.get(path);
      return text === undefined
        ? undefined
        : Uint8Array.from(text, (char) => char.charCodeAt(0)).buffer;
    });
    f.app.FileSystem!.ReadFileAsArrayBuffer = read;
    Object.defineProperty(f.app.FileSystem, 'ReadFile', {
      get: () => {
        throw new Error('unused legacy getter must remain unread');
      },
    });
    const tasks = new WpsTasks({
      kind: 'sheet',
      application: () => f.app,
      documentId: () => snapshot.documentId,
      readSelection: async () => snapshot,
      invalidateText: vi.fn(),
    });
    const result = await tasks.apply(plan, snapshot);
    expect(result.outcome).toBe('completed');
    expect(read.mock.calls.some(([path]) => path === 'C:\\work\\原稿.xlsx')).toBe(true);
    expect(read.mock.calls.some(([path]) => /OfficeHelper_打印副本_.*\.xlsx$/u.test(path))).toBe(
      true,
    );
    expect(read.mock.calls.some(([path]) => path === 'C:\\out\\结果.pdf')).toBe(true);
    expect(read.mock.calls.some(([path]) => path.includes('OfficeHelper_工作副本_'))).toBe(true);
    expect(f.printed.book.ExportAsFixedFormat).toHaveBeenCalledOnce();
    expect(f.printed.book.Close).toHaveBeenCalledOnce();
    expect(f.copied.book.Close).toHaveBeenCalledOnce();
    expect(f.original.window.Activate).toHaveBeenCalledTimes(2);
  });
});
