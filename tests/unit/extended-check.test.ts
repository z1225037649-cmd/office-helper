import { describe, expect, it, vi } from 'vitest';
import type {
  ActionPlan,
  ChangeReceipt,
  HostAdapter,
  SelectionReadOptions,
  SelectionSnapshot,
} from '../../src/core/contracts';
import { HelperError } from '../../src/core/errors';
import { noticeText } from '../../src/core/extended-actions';
import { MockAdapter } from '../../src/adapters/mock/adapter';
import { WpsAdapter } from '../../src/adapters/wps/adapter';
import { withWpsPrintPreview } from '../../src/adapters/wps/print-preview';
import type { WpsPrintDiagnostic } from '../../src/adapters/wps/tasks';
import {
  ExtendedUnsupported,
  assertNativeFixture,
  createExtendedObserver,
  type ExtendedNativeState,
} from '../../src/dev/extended-check-host';
import { ExtendedCheckSession } from '../../src/dev/extended-check-session';
import { runExtendedCoreCycle } from '../../src/dev/extended-check-batch';
import {
  assertExtendedConfig,
  assertExtendedSelection,
  assertSourcePath,
  expectedFindings,
  extendedRows,
  featureParameters,
  fixtureText,
  outputName,
  type ExtendedConfig,
} from '../../src/dev/extended-check-spec';

function config(kind: 'text' | 'sheet' = 'sheet', host: 'office' | 'wps' = 'wps'): ExtendedConfig {
  const run = 'a'.repeat(32);
  const matrix = `${host}-${kind}` as const;
  const base = `C:\\workspace\\output\\native\\extended\\${run}`;
  const fileName = `OfficeHelper-Extended-Test-${run}-${matrix}.${kind === 'text' ? 'docx' : 'xlsx'}`;
  return {
    schema: 1,
    run,
    matrix,
    host,
    kind,
    fileName,
    fixturePath: `${base}\\fixtures\\${matrix}\\${fileName}`,
    resultDirectory: `${base}\\results\\${matrix}`,
    text: fixtureText(run, matrix),
    values: structuredClone(extendedRows),
    notice: {
      title: `扩展诊断通知 ${run}`,
      time: '2026年11月28日 09:00（测试数据）',
      location: '隔离验收室（测试数据）',
      body: `OFFICE_HELPER_EXTENDED_TEST_V1\nRUN=${run}\nMATRIX=${matrix}`,
      contact: '测试联系人，不发送通知',
    },
  };
}

/** Unit double only; the real entry rejects this via createExtendedObserver. */
class UnitHost implements HostAdapter {
  readonly info;
  native: ExtendedNativeState;
  documentId = 'unit-source';
  moved = false;
  print = {
    available: true,
    printArea: 'ExtendedData!$B$3:$D$6',
    orientation: 'portrait',
    zoom: 85 as number | false,
    fitWide: 2,
    fitTall: 3,
  };
  saved?: { native: ExtendedNativeState; print: UnitHost['print']; after?: string };
  outcome: ChangeReceipt['outcome'] = 'completed';
  notice = '';
  apply = vi.fn(async (plan: Exclude<ActionPlan, { type: 'report' }>): Promise<ChangeReceipt> => {
    if (plan.type.startsWith('document.')) {
      if (plan.type === 'document.notice') this.notice = noticeText(plan.fields);
      return {
        token: 'external',
        message: 'unit-only',
        canUndo: false,
        outcome: this.outcome,
        ...('fileName' in plan ? { location: `${plan.folder}\\${plan.fileName}` } : {}),
      };
    }
    this.saved = { native: structuredClone(this.native), print: structuredClone(this.print) };
    if (plan.type === 'sheet.autofit') this.native.widths = [11, 20, 21, 22, 23, 24];
    if (plan.type === 'sheet.wrap')
      for (let r = 2; r <= 9; r++) {
        for (let c = 1; c <= 5; c++) this.native.wrap![r]![c] = true;
        if (!this.native.hidden![r]) this.native.rowHeights![r] = 45;
      }
    if (plan.type === 'sheet.header') for (let c = 1; c <= 5; c++) this.native.bold![2]![c] = true;
    if (plan.type === 'sheet.print') {
      this.print = {
        available: true,
        printArea: 'ExtendedData!$B$3:$F$10',
        orientation: 'landscape',
        zoom: false,
        fitWide: 1,
        fitTall: 0,
      };
      if (this.native.printRaw)
        this.native.printRaw = {
          orientation: 'Landscape',
          zoom: { horizontalFitToPages: 1, verticalFitToPages: 0 },
          printArea: 'ExtendedData!$B$3:$F$10',
        };
    }
    this.saved.after = JSON.stringify([this.native, this.print]);
    return { token: 'unit-change', message: 'unit-only', canUndo: true, outcome: this.outcome };
  });
  undo = vi.fn(async () => {
    if (!this.saved || JSON.stringify([this.native, this.print]) !== this.saved.after)
      throw new HelperError('STALE_SELECTION', 'unit conflict');
    this.native = structuredClone(this.saved.native);
    this.print = structuredClone(this.saved.print);
  });
  locate = vi.fn(async (_selection: SelectionSnapshot, row: number, column: number) => {
    this.moved = true;
    this.address = `${String.fromCharCode(66 + column)}${3 + row}`;
  });
  address = 'A2';
  constructor(
    readonly config: ExtendedConfig,
    includePrintRaw = false,
  ) {
    this.info = {
      id: config.host,
      kind: config.kind,
      label: 'unit-only',
      capabilities: [
        'selection.read',
        'sheet.autofit',
        'sheet.wrap',
        'sheet.header',
        'sheet.print',
        'selection.locate',
        'history.undo',
        'document.saveCopy',
        'document.exportPdf',
        'document.notice',
      ] as const,
    };
    if (config.kind === 'text') {
      this.native = { path: config.fixturePath, text: config.text };
      return;
    }
    const values: unknown[][] = Array.from({ length: 12 }, () => Array<unknown>(6).fill(''));
    values[0]!.splice(0, 3, 'OFFICE_HELPER_EXTENDED_TEST_V1', config.run, config.matrix);
    extendedRows.forEach((row, r) => values[r + 2]!.splice(1, 5, ...row));
    values[11]![1] = 'OFFICE_HELPER_EXTENDED_OUTSIDE';
    values[11]![5] = 909;
    const formulas = Array.from({ length: 12 }, () => Array<string | null>(6).fill(null));
    formulas[7]![5] = '=SUM(F4:F5)';
    this.native = {
      path: config.fixturePath,
      values,
      formulas,
      second: [['OFFICE_HELPER_EXTENDED_SECOND_SHEET', config.run, config.matrix]],
      catalogue: ['ExtendedData', 'ScopeSentinel'],
      widths: Array<number>(6).fill(11),
      bold: Array.from({ length: 12 }, () => Array<boolean>(6).fill(false)),
      wrap: Array.from({ length: 12 }, () => Array<boolean>(6).fill(false)),
      hidden: Array.from({ length: 12 }, (_, r) => r === 8),
      rowHeights: Array.from({ length: 12 }, (_, r) => (r === 8 ? 0 : 15)),
      ...(includePrintRaw
        ? {
            printRaw: {
              orientation: 'Portrait',
              zoom: { scale: 85, horizontalFitToPages: 2, verticalFitToPages: 3 },
              printArea: 'ExtendedData!$B$3:$D$6',
            },
          }
        : {}),
    };
    this.native.bold![2]![1] = true;
  }
  async readSelection(options?: SelectionReadOptions): Promise<SelectionSnapshot> {
    const base = {
      documentId: this.documentId,
      documentName: this.config.fileName,
      kind: this.config.kind,
      targetId: this.moved ? this.address : 'original',
      targetLabel: `ExtendedData!${this.moved ? this.address : '$B$3:$F$10'}`,
      revision: 'fixture',
    };
    if (this.config.kind === 'text')
      return { ...base, text: this.moved ? 'RUN' : this.config.text, fontSize: 12, bold: false };
    const values = this.moved ? [['']] : structuredClone(extendedRows);
    return {
      ...base,
      values,
      ...(options?.includeCellTypes
        ? {
            cellTypes: values.map((row) =>
              row.map((v) =>
                typeof v === 'string'
                  ? ('text' as const)
                  : typeof v === 'number'
                    ? ('number' as const)
                    : ('boolean' as const),
              ),
            ),
            rowScope: 'all' as const,
          }
        : {}),
      ...(options?.includeSheetLayout
        ? {
            sheetLayout: {
              columnWidths: this.native.widths!.slice(1),
              widthUnit: 'characters' as const,
              wrapText: this.native.wrap!.slice(2, 10).map((row) => row.slice(1)),
              headerBold: this.native.bold![2]!.slice(1),
              merged: false,
              protected: false,
              firstRow: 2,
              firstColumn: 1,
              sheetName: 'ExtendedData',
            },
          }
        : {}),
      ...(options?.includePrintSettings ? { printSettings: structuredClone(this.print) } : {}),
    };
  }
  dispose = vi.fn();
}
async function setup(
  kind: 'text' | 'sheet' = 'sheet',
  hostName: 'office' | 'wps' = 'wps',
  includePrintRaw = false,
) {
  const c = config(kind, hostName);
  const host = new UnitHost(c, includePrintRaw);
  const report = vi.fn(async (_stage: string, _details: Record<string, unknown>) => {});
  const local = vi.fn(async (_op: string) => ({ status: 'manual-required' }));
  const observer = {
    read: vi.fn(async () => structuredClone(host.native)),
    notice: vi.fn(async () => ({
      source: structuredClone(host.native),
      text: host.notice,
      independent: true,
    })),
  };
  const session = new ExtendedCheckSession(host, c, observer, report, local);
  await session.initialize();
  return { c, host, report, local, observer, session };
}

function deferred<T>() {
  let resolve!: (value: T | PromiseLike<T>) => void;
  const promise = new Promise<T>((done) => {
    resolve = done;
  });
  return { promise, resolve };
}

function sourceOperations(session: ExtendedCheckSession) {
  return [
    () => session.prepare('sheet.wrap'),
    () => session.cancel(),
    () => session.supersede(),
    () => session.stale(),
    () => session.confirm(),
    () => session.undo(),
    () => session.conflict(),
    () => session.locate('duplicate-2'),
    () => session.openResult('unit-open'),
  ];
}

function stubWpsNativeState(native: ExtendedNativeState) {
  const writes = vi.fn();
  const reads: string[] = [];
  const second = {
    UsedRange: { Row: 1, Column: 1, Rows: { Count: 1 }, Columns: { Count: 3 } },
    Range: () => ({
      Value2: native.second,
      Cells: { Item: () => ({ Formula: '' }) },
    }),
  };
  const sheet = {
    UsedRange: { Row: 1, Column: 1, Rows: { Count: 12 }, Columns: { Count: 6 } },
    Range: (address: string) => {
      if (address === 'A1:F12')
        return {
          Value2: native.values,
          Cells: {
            Item: (row: number, column: number) => ({
              Formula: native.formulas![row - 1]![column - 1] ?? '',
              ColumnWidth: native.widths![column - 1],
              Font: { Bold: native.bold![row - 1]![column - 1] },
              WrapText: native.wrap![row - 1]![column - 1],
            }),
          },
        };
      const match = /^A(\d+)$/u.exec(address);
      if (!match) throw new Error(`Unexpected range ${address}`);
      const r = Number(match[1]) - 1;
      reads.push(address);
      return {
        get RowHeight() {
          return native.rowHeights?.[r];
        },
        set RowHeight(value: unknown) {
          writes('RowHeight', address, value);
        },
        EntireRow: {
          get Hidden() {
            return native.hidden?.[r];
          },
          set Hidden(value: unknown) {
            writes('Hidden', address, value);
          },
        },
      };
    },
  };
  vi.stubGlobal('window', {
    Application: {
      ActiveWorkbook: {
        FullName: native.path,
        Sheets: { Count: 2, Item: (index: number) => ({ Name: native.catalogue![index - 1] }) },
        Worksheets: { Item: (name: string) => (name === 'ExtendedData' ? sheet : second) },
      },
    },
  });
  return { writes, reads };
}

describe('扩展专项门禁和原生只读证据', () => {
  it.each(['office', 'wps'] as const)('严格接受 %s 对应矩阵和路径', (host) => {
    for (const kind of ['text', 'sheet'] as const) {
      const c = config(kind, host);
      expect(() => assertExtendedConfig(c)).not.toThrow();
      expect(() => assertSourcePath(c.fixturePath, c)).not.toThrow();
      expect(() =>
        assertSourcePath(`file:///${c.fixturePath.replaceAll('\\', '/')}`, c),
      ).not.toThrow();
    }
  });
  it.each(['office', 'wps'] as const)('兼容已有 %s 轮次的精确旧文件名', (host) => {
    for (const kind of ['text', 'sheet'] as const) {
      const c = config(kind, host);
      const fileName = `OfficeHelper-Extended-Test.${kind === 'text' ? 'docx' : 'xlsx'}`;
      const legacy = { ...c, fileName, fixturePath: c.fixturePath.replace(c.fileName, fileName) };
      expect(() => assertExtendedConfig(legacy)).not.toThrow();
      expect(() => assertSourcePath(legacy.fixturePath, legacy)).not.toThrow();
    }
  });
  it.each(['run', 'short-run', 'matrix', 'extension', 'name', 'legacy-extension'] as const)(
    '路径与文件名同步修改仍拒绝错误的 %s',
    (mismatch) => {
      for (const kind of ['text', 'sheet'] as const) {
        const c = config(kind);
        const extension = kind === 'text' ? 'docx' : 'xlsx';
        const wrongExtension = kind === 'text' ? 'xlsx' : 'docx';
        const names = {
          run: c.fileName.replace(c.run, 'b'.repeat(32)),
          'short-run': c.fileName.replace(c.run, c.run.slice(0, 8)),
          matrix: c.fileName.replace(c.matrix, `office-${kind}`),
          extension: c.fileName.replace(`.${extension}`, `.${wrongExtension}`),
          name: `${c.fileName}.bak`,
          'legacy-extension': `OfficeHelper-Extended-Test.${wrongExtension}`,
        };
        const fileName = names[mismatch];
        expect(() =>
          assertExtendedConfig({
            ...c,
            fileName,
            fixturePath: c.fixturePath.replace(c.fileName, fileName),
          }),
        ).toThrow('配置');
      }
    },
  );
  it.each([
    'matrix',
    'fileName',
    'text',
    'values',
    'resultDirectory',
    'fixturePath',
    'notice',
    'run',
  ])('拒绝被修改的配置 %s', (key) => {
    const c = { ...config(), [key]: key === 'values' ? [[1]] : 'wrong' };
    expect(() => assertExtendedConfig(c as ExtendedConfig)).toThrow();
  });
  it.each([
    'C:\\other\\OfficeHelper-Extended-Test.xlsx',
    'https://example.com/test.xlsx',
    'C:\\workspace\\..\\test.xlsx',
    '\\\\server\\share\\test.xlsx',
  ])('拒绝同名错路径/远端/遍历 %s', (path) =>
    expect(() => assertSourcePath(path, config())).toThrow(),
  );
  it('正文不能仅含前缀；矩阵不能仅含部分匹配值', async () => {
    const { c, host } = await setup();
    const selection = await host.readSelection();
    expect(() =>
      assertExtendedSelection({ ...selection, documentName: 'other.xlsx' }, c),
    ).toThrow();
    expect(() => assertExtendedSelection({ ...selection, values: [[1]] }, c)).toThrow();
    const text = config('text');
    expect(() =>
      assertExtendedSelection(
        { ...selection, kind: 'text', documentName: text.fileName, text: `${text.text}\nextra` },
        text,
      ),
    ).toThrow();
  });
  it('真实入口拒绝单测替身，不因 host.info.id 而信任', () => {
    const c = config();
    expect(() => createExtendedObserver(new UnitHost(c), c)).toThrow('不接受 mock');
  });
  it('真实 WPS 表格适配器的打印预览包装可创建只读观察器', () => {
    const c = config();
    const native = new WpsAdapter('sheet');
    const wrapped = withWpsPrintPreview(native);
    vi.stubGlobal('window', { Application: {} });
    try {
      expect(createExtendedObserver(wrapped, c)).toEqual({
        read: expect.any(Function),
        readPeer: expect.any(Function),
        notice: expect.any(Function),
      });
    } finally {
      vi.unstubAllGlobals();
    }
  });
  it('不因受信包装接收伪造 WPS 自定义宿主，也不接收复制包装属性', () => {
    const c = config();
    expect(() => createExtendedObserver(withWpsPrintPreview(new UnitHost(c)), c)).toThrow(
      '不接受 mock',
    );
    const native = new WpsAdapter('sheet');
    const wrapped = withWpsPrintPreview(native);
    expect(() => createExtendedObserver({ ...wrapped, source: native } as HostAdapter, c)).toThrow(
      '不接受 mock',
    );
  });
  it('演示适配器及其打印包装不能进入真实专项', () => {
    const c = config();
    const mock = new MockAdapter('sheet');
    expect(() => createExtendedObserver(mock, c)).toThrow('不接受 mock');
    expect(() => createExtendedObserver(withWpsPrintPreview(mock), c)).toThrow('不接受 mock');
  });
  it.each(['formulas', 'second', 'catalogue', 'hidden', 'rowHeights'] as const)(
    '拒绝缺少原生 %s 证据',
    async (key) => {
      const { host, c } = await setup();
      delete host.native[key];
      expect(() => assertNativeFixture(host.native, c)).toThrow();
    },
  );
  it.each([
    'missing-row',
    'extra-row',
    'sparse',
    'null',
    'negative',
    'nan',
    'infinite',
    'visible-zero',
    'string',
  ])('拒绝不可靠逐行行高 %s', async (what) => {
    const { host, c } = await setup();
    if (what === 'missing-row') host.native.rowHeights!.pop();
    else if (what === 'extra-row') host.native.rowHeights!.push(15);
    else if (what === 'sparse') host.native.rowHeights = Array<number>(12);
    else
      host.native.rowHeights![2] = (
        {
          null: null,
          negative: -1,
          nan: NaN,
          infinite: Infinity,
          'visible-zero': 0,
          string: '15',
        } as Record<string, unknown>
      )[what] as number;
    expect(() => assertNativeFixture(host.native, c)).toThrow(ExtendedUnsupported);
  });
  it.each(['missing-row', 'sparse', 'unknown'])('拒绝不可靠逐行隐藏状态 %s', async (what) => {
    const { host, c } = await setup();
    if (what === 'missing-row') host.native.hidden!.pop();
    else if (what === 'sparse') host.native.hidden = Array<boolean>(12);
    else host.native.hidden![2] = null as unknown as boolean;
    expect(() => assertNativeFixture(host.native, c)).toThrow(ExtendedUnsupported);
  });
  it('WPS 观察器逐行读取十二行可观察高度和隐藏状态，且零写入', async () => {
    const { host, c } = await setup();
    const { writes, reads } = stubWpsNativeState(host.native);
    try {
      const observed = await createExtendedObserver(new WpsAdapter('sheet'), c).read();
      expect(observed.rowHeights).toEqual(host.native.rowHeights);
      expect(observed.hidden).toEqual(host.native.hidden);
      expect(reads).toEqual(Array.from({ length: 12 }, (_, r) => `A${r + 1}`));
      expect(() => assertNativeFixture(observed, c)).not.toThrow();
      expect(writes).not.toHaveBeenCalled();
    } finally {
      vi.unstubAllGlobals();
    }
  });
  it('WPS 观察器对缺失行高记不支持，不能仅凭隐藏标志声称通过', async () => {
    const { host, c } = await setup();
    delete host.native.rowHeights;
    const { writes } = stubWpsNativeState(host.native);
    try {
      await expect(createExtendedObserver(new WpsAdapter('sheet'), c).read()).rejects.toThrow(
        ExtendedUnsupported,
      );
      expect(writes).not.toHaveBeenCalled();
    } finally {
      vi.unstubAllGlobals();
    }
  });
  it('导出参数固定本轮目录和唯一名称，不能向文件选择器开放任意目录', () => {
    const c = config();
    expect(featureParameters('document.exportPdf', c)).toEqual({
      folder: c.resultDirectory,
      fileName: outputName('document.exportPdf', c),
    });
  });
});

describe('真实 runtime runner 编排单测（不是实机验收）', () => {
  it('打印确认允许原生 raw 打印属性按计划变化，其余原生状态保持不变', async () => {
    const { host, session } = await setup('sheet', 'office', true);
    const before = structuredClone(host.native);

    await session.prepare('sheet.print');
    await session.confirm();

    const expectedRaw = {
      orientation: 'Landscape',
      zoom: { horizontalFitToPages: 1, verticalFitToPages: 0 },
      printArea: 'ExtendedData!$B$3:$F$10',
    };
    expect(host.native.printRaw).not.toEqual(before.printRaw);
    expect(host.native).toStrictEqual({ ...before, printRaw: expectedRaw });
    expect(session.evidence).toContainEqual({ check: 'sheet.print.confirm', status: 'passed' });
    expect(session.state.undo).toBe('sheet.print');
  });
  it('打印恢复须精确还原原生 raw 缩放对象、方向、区域及公共快照', async () => {
    const { host, session, report } = await setup('sheet', 'office', true);
    const before = structuredClone(host.native);
    const beforePrint = structuredClone(host.print);
    expect(before.printRaw?.zoom).toStrictEqual({
      scale: 85,
      horizontalFitToPages: 2,
      verticalFitToPages: 3,
    });

    await session.prepare('sheet.print');
    await session.confirm();
    await session.undo();

    expect(host.native).toStrictEqual(before);
    expect(host.print).toStrictEqual(beforePrint);
    expect(session.state.undo).toBeUndefined();
    expect(session.evidence).toContainEqual({ check: 'sheet.print.undo', status: 'passed' });
    const undone = report.mock.calls.find(([, details]) => details.check === 'sheet.print.undo');
    expect(undone?.[1]).toMatchObject({
      status: 'passed',
      printRaw: before.printRaw,
      printSettings: beforePrint,
    });
  });
  it('公共打印快照恢复但原生 raw 未恢复时拒绝恢复通过并停止', async () => {
    const { host, session } = await setup('sheet', 'office', true);
    const before = structuredClone(host.native);
    const beforePrint = structuredClone(host.print);
    await session.prepare('sheet.print');
    await session.confirm();
    const confirmedRaw = structuredClone(host.native.printRaw);
    const restore = host.undo.getMockImplementation()!;
    host.undo.mockImplementation(async () => {
      await restore();
      host.native.printRaw = structuredClone(confirmedRaw);
    });

    await expect(session.action(() => session.undo())).rejects.toThrow('打印原值不一致');

    expect(host.print).toStrictEqual(beforePrint);
    expect(host.native).toStrictEqual({ ...before, printRaw: confirmedRaw });
    expect(host.native.printRaw).not.toEqual(before.printRaw);
    expect(session.evidence).not.toContainEqual({ check: 'sheet.print.undo', status: 'passed' });
    expect(session.evidence).toContainEqual({ check: 'operation', status: 'failed' });
    expect(session.state.stopped).toBe(true);
  });
  it('换行确认允许可见目标行自然增高，恢复须还原行高及隐藏状态并说明观察范围', async () => {
    const { host, session, report } = await setup();
    const before = structuredClone(host.native);
    await session.prepare('sheet.wrap');
    await session.confirm();
    expect(host.native.rowHeights![2]).toBe(45);
    expect(host.native.rowHeights![8]).toBe(0);
    expect(host.native.hidden![8]).toBe(true);
    const confirmed = report.mock.calls.find(
      ([, details]) => details.check === 'sheet.wrap.confirm',
    );
    expect(confirmed?.[1]).toMatchObject({
      status: 'passed',
      rows: {
        before: { rowHeights: before.rowHeights, hidden: before.hidden },
        after: { rowHeights: host.native.rowHeights, hidden: host.native.hidden },
        scope: expect.stringContaining('不验证隐藏行内部高度'),
      },
    });
    await session.undo();
    expect(host.native).toEqual(before);
    const undone = report.mock.calls.find(([, details]) => details.check === 'sheet.wrap.undo');
    expect(undone?.[1]).toMatchObject({
      status: 'passed',
      rows: {
        restored: { rowHeights: before.rowHeights, hidden: before.hidden },
        scope: expect.stringContaining('不验证隐藏行内部高度'),
      },
    });
  });
  it('拒绝旧假阳性：WrapText 已恢复但可见行高仍增大，绝不记录恢复通过', async () => {
    const { host, session } = await setup();
    const before = structuredClone(host.native);
    await session.prepare('sheet.wrap');
    await session.confirm();
    host.undo.mockImplementation(async () => {
      host.native.wrap = structuredClone(host.saved!.native.wrap);
    });
    await expect(session.action(() => session.undo())).rejects.toThrow('可观察行高');
    expect(host.native.wrap).toEqual(before.wrap);
    expect(host.native.rowHeights).not.toEqual(before.rowHeights);
    expect(session.evidence).not.toContainEqual({ check: 'sheet.wrap.undo', status: 'passed' });
    expect(session.evidence).toContainEqual({ check: 'operation', status: 'failed' });
    expect(session.state.stopped).toBe(true);
  });
  it('仅修改目标可见行行高也能验证恢复冲突，保留后续编辑', async () => {
    const { host, session } = await setup();
    await session.prepare('sheet.wrap');
    await session.confirm();
    host.native.rowHeights![3] = 99;
    const current = structuredClone(host.native);
    await session.conflict();
    expect(host.native).toEqual(current);
    expect(session.evidence).toContainEqual({
      check: 'sheet.wrap.undo-conflict',
      status: 'passed',
    });
  });
  it.each(['outside-height', 'hidden-height', 'unhide', 'header-height'] as const)(
    '确认不能放过超出允许范围的行变化 %s',
    async (what) => {
      const { host, session } = await setup();
      const apply = host.apply.getMockImplementation()!;
      host.apply.mockImplementation(async (plan) => {
        const result = await apply(plan);
        if (what === 'outside-height') host.native.rowHeights![0] = 99;
        else if (what === 'hidden-height') host.native.rowHeights![8] = 99;
        else if (what === 'unhide') {
          host.native.hidden![8] = false;
          host.native.rowHeights![8] = 15;
        } else host.native.rowHeights![2] = 99;
        return result;
      });
      const feature = what === 'header-height' ? 'sheet.header' : 'sheet.wrap';
      await session.prepare(feature);
      await expect(session.action(() => session.confirm())).rejects.toThrow();
      expect(session.evidence).not.toContainEqual({
        check: `${feature}.confirm`,
        status: 'passed',
      });
      expect(session.state.stopped).toBe(true);
    },
  );
  it('缺少行高证据时只记不支持，prepare 前零宿主写入', async () => {
    const { host, session } = await setup();
    delete host.native.rowHeights;
    await expect(session.action(() => session.prepare('sheet.wrap'))).rejects.toThrow(
      ExtendedUnsupported,
    );
    expect(host.apply).not.toHaveBeenCalled();
    expect(session.evidence).toContainEqual({ check: 'operation', status: 'unsupported' });
    expect(session.state.stopped).toBe(false);
  });
  it.each([
    'sheet.autofit',
    'sheet.wrap',
    'sheet.header',
    'sheet.print',
    'sheet.checkRecords',
    'document.saveCopy',
    'document.exportPdf',
  ] as const)('%s 取消与替换预览均不调用写入', async (feature) => {
    const { host, session } = await setup();
    await session.prepare(feature);
    await session.cancel();
    await session.prepare(feature);
    await session.supersede();
    expect(host.apply).not.toHaveBeenCalled();
    expect(session.evidence).toContainEqual({ check: `${feature}.expired`, status: 'passed' });
  });
  it.each(['sheet.autofit', 'sheet.wrap', 'sheet.header', 'sheet.print'] as const)(
    '%s 确认读回、移动选区拒绝旧预览、恢复及冲突',
    async (feature) => {
      const { host, session } = await setup();
      const before = structuredClone(host.native);
      await session.prepare(feature);
      host.moved = true;
      await session.stale();
      expect(host.apply).not.toHaveBeenCalled();
      host.moved = false;
      await session.prepare(feature);
      await session.confirm();
      await session.undo();
      expect(host.native).toEqual(before);
      await session.prepare(feature);
      await session.confirm();
      const knownAfter = structuredClone([host.native, host.print]);
      if (feature === 'sheet.print') host.print.orientation = 'portrait';
      else if (feature === 'sheet.autofit') host.native.widths![1] = 999;
      else if (feature === 'sheet.wrap') host.native.wrap![3]![2] = false;
      else host.native.bold![2]![2] = false;
      const conflictState = structuredClone([host.native, host.print]);
      await session.conflict();
      expect([host.native, host.print]).toEqual(conflictState);
      [host.native, host.print] = knownAfter as [ExtendedNativeState, typeof host.print];
      await session.undo();
      expect(host.native).toEqual(before);
    },
  );
  it('复用本地 claim，抢占失败前没有 runner 写入', async () => {
    const c = config();
    const host = new UnitHost(c);
    const session = new ExtendedCheckSession(
      host,
      c,
      { read: async () => host.native, notice: vi.fn() },
      async () => {
        throw new Error('409 claim');
      },
      vi.fn(),
    );
    await expect(session.initialize()).rejects.toThrow('409');
    await expect(session.action(() => session.prepare('sheet.wrap'))).rejects.toThrow('尚未核验');
    expect(host.apply).not.toHaveBeenCalled();
  });
  it('缺少接口只记 unsupported，guidance/download/cancelled 不记 passed', async () => {
    for (const outcome of ['guidance', 'download', 'cancelled'] as const) {
      const { host, session } = await setup();
      host.outcome = outcome;
      await session.prepare('document.exportPdf');
      await session.confirm();
      expect(session.evidence).toContainEqual({
        check: 'document.exportPdf.confirm',
        status: 'unsupported',
      });
      expect(session.evidence).not.toContainEqual({
        check: 'document.exportPdf.confirm',
        status: 'passed',
      });
    }
  });
  it('导出确认前 reserve，落盘只读核对后仍需要全范围/位置人工验证', async () => {
    const { host, session, local } = await setup();
    await session.prepare('document.saveCopy');
    await session.confirm();
    expect(local.mock.calls.map(([op]) => op)).toEqual(['reserve-copy', 'verify-copy']);
    expect(host.apply).toHaveBeenCalledOnce();
    expect(session.evidence).toContainEqual({
      check: 'document.saveCopy.confirm',
      status: 'manual-required',
    });
  });
  it('reserve 拒绝后不能执行任何宿主导出', async () => {
    const { host, session, local } = await setup();
    local.mockRejectedValueOnce(new Error('exists'));
    await session.prepare('document.exportPdf');
    await expect(session.action(() => session.confirm())).rejects.toThrow('exists');
    expect(host.apply).not.toHaveBeenCalled();
    expect(session.state.stopped).toBe(true);
  });
  it('查重包含隐藏行，逐个定位到原始偏移坐标', async () => {
    const { host, session } = await setup();
    await session.prepare('sheet.checkRecords');
    await session.confirm();
    expect(session.state.findings).toHaveLength(4);
    for (const finding of expectedFindings) {
      await session.locate(finding.id);
      expect(host.address).toBe(finding.address);
    }
    expect(host.apply).not.toHaveBeenCalled();
  });
  it('WPS 通知确认须读回独立未保存文档和全部正文；取消没有新建调用', async () => {
    const { host, session } = await setup('text');
    await session.prepare('document.notice');
    await session.cancel();
    expect(host.apply).not.toHaveBeenCalled();
    await session.prepare('document.notice');
    await session.confirm();
    expect(session.evidence).toContainEqual({ check: 'document.notice.confirm', status: 'passed' });
  });
  it('Office 通知即使接口 completed 也不能伪造新窗口读回通过', async () => {
    const { session } = await setup('text', 'office');
    await session.prepare('document.notice');
    await session.confirm();
    expect(session.evidence).toContainEqual({
      check: 'document.notice.confirm',
      status: 'manual-required',
    });
  });
  it('人工证据和总报告不会把 unsupported 提升为 passed', async () => {
    const { host, session, report } = await setup();
    host.outcome = 'guidance';
    await session.prepare('document.exportPdf');
    await session.confirm();
    await session.manual(
      'output-scope-location',
      'WPS 测试版本；已人工打开全工作簿，截图位于隔离证据目录。',
    );
    await session.summary();
    expect(session.evidence).toContainEqual({
      check: 'document.exportPdf.confirm',
      status: 'unsupported',
    });
    expect(report.mock.calls.at(-1)?.[1]).toMatchObject({ acceptance: 'incomplete' });
  });
  it('原稿或公式错误会在 prepare 前失败，不能调用宿主修改', async () => {
    const { host, session } = await setup();
    host.native.formulas![7]![5] = null;
    await expect(session.action(() => session.prepare('sheet.wrap'))).rejects.toThrow('公式');
    expect(host.apply).not.toHaveBeenCalled();
    expect(session.state.stopped).toBe(true);
  });
});

describe('打印失败的开发报告白名单', () => {
  const message =
    'WPS 可能已部分修改，但读回核对未通过。请检查原范围并使用 WPS 原生撤销；助手没有可用的恢复凭证。';
  function diagnostic(): WpsPrintDiagnostic {
    return {
      version: 1,
      stage: 'write',
      property: 'Orientation',
      writeStep: 2,
      errorKind: 'host-error',
      before: {
        PrintArea: '$A$1:$F$20',
        Orientation: 1,
        Zoom: 75,
        FitToPagesWide: 2,
        FitToPagesTall: 3,
      },
      desired: {
        PrintArea: '$B$3:$F$10',
        Orientation: 2,
        Zoom: false,
        FitToPagesWide: 1,
        FitToPagesTall: false,
      },
      actual: {
        PrintArea: '$B$3:$F$10',
        Orientation: 'unknown',
        Zoom: 75,
        FitToPagesWide: 2,
        FitToPagesTall: 3,
      },
    };
  }

  it('真实 runner 的失败 action 只复制合法结构化诊断，保持原文案、错误实例及停止语义', async () => {
    const { host, session, report } = await setup();
    const original = diagnostic();
    const error = Object.assign(new HelperError('INVALID_PLAN', message), {
      printDiagnostic: original,
    });
    const nativeText = vi.fn(() => 'C:\\private\\source.xlsx?token=RAW_TOKEN');
    const serialize = vi.fn(() => ({ secret: 'RAW_TOKEN' }));
    Object.defineProperties(error, {
      stack: { get: nativeText },
      cause: { get: nativeText },
      toJSON: { value: serialize },
    });
    host.apply.mockRejectedValueOnce(error);
    await session.prepare('sheet.print');
    await expect(session.action(() => session.confirm())).rejects.toBe(error);
    const failed = report.mock.calls.find(
      ([, details]) => details.check === 'operation' && details.status === 'failed',
    );
    expect(failed).toStrictEqual([
      'extended-case',
      {
        check: 'operation',
        status: 'failed',
        reason: message,
        code: 'INVALID_PLAN',
        printDiagnostic: original,
      },
    ]);
    const logged = failed![1].printDiagnostic as WpsPrintDiagnostic;
    expect(logged).not.toBe(original);
    for (const key of ['before', 'desired', 'actual'] as const) {
      expect(logged[key]).not.toBe(original[key]);
      expect(Object.getPrototypeOf(logged[key])).toBe(Object.prototype);
    }
    expect(JSON.stringify(failed)).not.toMatch(/RAW_TOKEN|private|source.xlsx/u);
    expect(nativeText).not.toHaveBeenCalled();
    expect(serialize).not.toHaveBeenCalled();
    expect(session.state.stopped).toBe(true);
    expect(session.state.undo).toBeUndefined();
    expect(session.state.result).toBeUndefined();
    expect(session.evidence).not.toContainEqual({ check: 'sheet.print.confirm', status: 'passed' });
    expect(host.undo).not.toHaveBeenCalled();
  });

  it.each([
    'accessor',
    'native-object',
    'extra-error-text',
    'extra-value-text',
    'nested-host-value',
    'unknown-stage',
    'unknown-property',
    'unknown-error-kind',
    'write-step',
    'schema-version',
    'nan',
    'infinity',
    'large-number',
    'numeric-string',
    'unsafe-area-path',
    'unsafe-area-url',
    'unsafe-area-sheet',
    'unsafe-area-book',
    'oversized-area',
    'outside-grid',
    'symbol',
    'toJSON',
    'throwing-proxy',
  ])('拒绝 %s，不读取 accessor、序列化宿主对象或将原始错误文本写入诊断', async (invalid) => {
    const { host, session, report } = await setup();
    const candidate = diagnostic() as unknown as Record<string, unknown>;
    const actual = candidate.actual as Record<string, unknown>;
    const unsafeText = 'C:\\private\\source.xlsx https://invalid.test/?token=RAW_TOKEN CELL_SECRET';
    const read = vi.fn(() => unsafeText);
    const serialize = vi.fn(() => ({ secret: unsafeText }));
    const native = { toString: read, valueOf: read, toJSON: serialize };
    let raw: unknown = candidate;
    if (invalid === 'accessor')
      Object.defineProperty(actual, 'Orientation', { enumerable: true, get: read });
    if (invalid === 'native-object')
      raw = Object.assign(Object.create(native) as object, candidate);
    if (invalid === 'extra-error-text') candidate.message = unsafeText;
    if (invalid === 'extra-value-text') actual.message = unsafeText;
    if (invalid === 'nested-host-value') actual.Zoom = native;
    if (invalid === 'unknown-stage') candidate.stage = unsafeText;
    if (invalid === 'unknown-property') candidate.property = unsafeText;
    if (invalid === 'unknown-error-kind') candidate.errorKind = unsafeText;
    if (invalid === 'write-step') candidate.writeStep = 7;
    if (invalid === 'schema-version') candidate.version = 2;
    if (invalid === 'nan') actual.Orientation = NaN;
    if (invalid === 'infinity') actual.Zoom = Infinity;
    if (invalid === 'large-number') actual.FitToPagesWide = 1_000_001;
    if (invalid === 'numeric-string') actual.Zoom = '75';
    if (invalid === 'unsafe-area-path') actual.PrintArea = 'C:\\private\\source.xlsx!$A$1';
    if (invalid === 'unsafe-area-url') actual.PrintArea = 'https://invalid.test/?token=RAW_TOKEN';
    if (invalid === 'unsafe-area-sheet') actual.PrintArea = 'SECRET_SHEET!$A$1:$F$20';
    if (invalid === 'unsafe-area-book') actual.PrintArea = '[source.xlsx]Sheet!$A$1';
    if (invalid === 'oversized-area') actual.PrintArea = 'A'.repeat(10000);
    if (invalid === 'outside-grid') actual.PrintArea = '$XFE$1048577';
    if (invalid === 'symbol')
      Object.defineProperty(candidate, Symbol('secret'), { value: unsafeText });
    if (invalid === 'toJSON') Object.defineProperty(candidate, 'toJSON', { value: serialize });
    if (invalid === 'throwing-proxy')
      raw = new Proxy(candidate, {
        getPrototypeOf() {
          throw native;
        },
      });
    const error = Object.assign(new HelperError('INVALID_PLAN', message), { printDiagnostic: raw });
    host.apply.mockRejectedValueOnce(error);
    await session.prepare('sheet.print');
    await expect(session.action(() => session.confirm())).rejects.toBe(error);
    const failed = report.mock.calls.find(
      ([, details]) => details.check === 'operation' && details.status === 'failed',
    );
    expect(failed).toStrictEqual([
      'extended-case',
      {
        check: 'operation',
        status: 'failed',
        reason: message,
        code: 'INVALID_PLAN',
      },
    ]);
    expect(read).not.toHaveBeenCalled();
    expect(serialize).not.toHaveBeenCalled();
    expect(JSON.stringify(failed)).not.toMatch(/RAW_TOKEN|CELL_SECRET|private|invalid.test/u);
    expect(session.state.stopped).toBe(true);
    expect(session.state.undo).toBeUndefined();
  });

  it('错误上的 printDiagnostic accessor 不会被开发报告读取', async () => {
    const { host, session, report } = await setup();
    const read = vi.fn(() => diagnostic());
    const error = new HelperError('INVALID_PLAN', message);
    Object.defineProperty(error, 'printDiagnostic', { get: read });
    host.apply.mockRejectedValueOnce(error);
    await session.prepare('sheet.print');
    await expect(session.action(() => session.confirm())).rejects.toBe(error);
    expect(read).not.toHaveBeenCalled();
    expect(report.mock.calls.at(-1)).toStrictEqual([
      'extended-case',
      {
        check: 'operation',
        status: 'failed',
        reason: message,
        code: 'INVALID_PLAN',
      },
    ]);
  });

  it('UNAVAILABLE 仍只报告 unsupported，不添加诊断或停止会话', async () => {
    const { host, session, report } = await setup();
    const error = Object.assign(new HelperError('UNAVAILABLE', '原生接口不可用'), {
      printDiagnostic: diagnostic(),
    });
    host.apply.mockRejectedValueOnce(error);
    await session.prepare('sheet.print');
    await expect(session.action(() => session.confirm())).rejects.toBe(error);
    expect(report.mock.calls.at(-1)).toStrictEqual([
      'extended-case',
      {
        check: 'operation',
        status: 'unsupported',
        reason: '原生接口不可用',
      },
    ]);
    expect(session.state.stopped).toBe(false);
  });
});

describe('终结性人工文件核验阶段', () => {
  it('活动原稿身份改变即停止，不能先向本地文件核对端点请求或借新阶段恢复', async () => {
    const { host, session, observer, local, report } = await setup();
    const original = structuredClone(host.native);
    host.documentId = 'reopened-source-with-same-path-and-content';
    await expect(session.action(() => session.verifyOutput(false))).rejects.toThrow(
      '原生文件身份已改变',
    );
    expect(host.native).toEqual(original);
    expect(local).not.toHaveBeenCalled();
    expect(session.state).toMatchObject({ phase: 'source', stopped: true });
    host.documentId = 'unit-source';
    const readCount = observer.read.mock.calls.length;
    const reportCount = report.mock.calls.length;
    for (const operation of [
      () => session.enterManualFiles(),
      () => session.initialize(),
      () => session.verifyOutput(false),
      () => session.verifyOutput(true),
      () => session.manual('output-scope-location', '不得用已停止的旧轮次补人工保存证据。'),
      () => session.summary(),
      ...sourceOperations(session),
    ])
      await expect(operation()).rejects.toThrow('停止');
    expect(observer.read).toHaveBeenCalledTimes(readCount);
    expect(report).toHaveBeenCalledTimes(reportCount);
    expect(local).not.toHaveBeenCalled();
    expect(host.dispose).not.toHaveBeenCalled();
  });

  it('尚未 claim 的会话不能进入、核对文件、补证或输出汇总', async () => {
    const c = config();
    const host = new UnitHost(c);
    const read = vi.fn(async () => host.native);
    const report = vi.fn(async () => {});
    const local = vi.fn(async () => ({}));
    const session = new ExtendedCheckSession(host, c, { read, notice: vi.fn() }, report, local);
    for (const operation of [
      () => session.enterManualFiles(),
      () => session.verifyOutput(false),
      () => session.manual('output-scope-location', '尚未领取的本轮不能补写人工证据。'),
      () => session.summary(),
      ...sourceOperations(session),
    ])
      await expect(operation()).rejects.toThrow('尚未核验');
    expect(read).not.toHaveBeenCalled();
    expect(report).not.toHaveBeenCalled();
    expect(local).not.toHaveBeenCalled();
  });

  it('待取消预览和待恢复修改均阻止转入，仍可继续取消和恢复', async () => {
    const { host, session, observer, report } = await setup();
    await session.prepare('sheet.wrap');
    let reads = observer.read.mock.calls.length;
    await expect(session.enterManualFiles()).rejects.toThrow('取消预览或完成本项恢复');
    expect(observer.read).toHaveBeenCalledTimes(reads);
    expect(session.state).toMatchObject({ stopped: false, phase: 'source', pending: 'sheet.wrap' });
    await session.cancel();
    await session.prepare('sheet.wrap');
    await session.confirm();
    reads = observer.read.mock.calls.length;
    await expect(session.enterManualFiles()).rejects.toThrow('取消预览或完成本项恢复');
    expect(observer.read).toHaveBeenCalledTimes(reads);
    expect(session.state).toMatchObject({ stopped: false, phase: 'source', undo: 'sheet.wrap' });
    expect(host.dispose).not.toHaveBeenCalled();
    expect(report.mock.calls.some(([, details]) => details.check === 'manual-files.enter')).toBe(
      false,
    );
    await session.undo();
    await session.enterManualFiles();
    expect(session.state.phase).toBe('manual-files');
  });

  it('已有 action 忙碌时不读取原稿、不停止；结束后可以转入', async () => {
    const { session, host, observer } = await setup();
    const gate = deferred<void>();
    const active = session.action(() => gate.promise);
    const reads = observer.read.mock.calls.length;
    await expect(session.enterManualFiles()).rejects.toThrow('仍有操作正在执行');
    expect(observer.read).toHaveBeenCalledTimes(reads);
    expect(host.dispose).not.toHaveBeenCalled();
    expect(session.state.stopped).toBe(false);
    gate.resolve();
    await active;
    await session.enterManualFiles();
    expect(session.state.phase).toBe('manual-files');
  });

  it('直接调用的 prepare 真正在途时也不能转入，完成后可取消并转入', async () => {
    const { session, host, observer } = await setup();
    const gate = deferred<ExtendedNativeState>();
    observer.read.mockReturnValueOnce(gate.promise);
    const preparing = session.prepare('sheet.wrap');
    await expect(session.enterManualFiles()).rejects.toThrow('原稿操作尚未结束');
    expect(session.state).toMatchObject({ pending: undefined, stopped: false, phase: 'source' });
    expect(host.dispose).not.toHaveBeenCalled();
    gate.resolve(structuredClone(host.native));
    await preparing;
    await session.cancel();
    await session.enterManualFiles();
    expect(session.state.phase).toBe('manual-files');
  });

  it('直接调用的 confirm 在宿主写入中时也不能转入，完成并恢复后才允许', async () => {
    const { session, host } = await setup();
    await session.prepare('sheet.wrap');
    const started = deferred<void>();
    const gate = deferred<void>();
    const apply = host.apply.getMockImplementation()!;
    host.apply.mockImplementationOnce(async (plan) => {
      started.resolve();
      await gate.promise;
      return apply(plan);
    });
    const confirming = session.confirm();
    await started.promise;
    expect(session.state.pending).toBeUndefined();
    await expect(session.enterManualFiles()).rejects.toThrow('原稿操作尚未结束');
    expect(session.state).toMatchObject({ stopped: false, phase: 'source' });
    expect(host.dispose).not.toHaveBeenCalled();
    gate.resolve();
    await confirming;
    await session.undo();
    await session.enterManualFiles();
    expect(session.state.phase).toBe('manual-files');
  });

  it('批量核心验收仍可套用现有 action，不自锁或遗留在途计数', async () => {
    const { session } = await setup();
    await session.action(() => runExtendedCoreCycle(session, 'sheet.wrap'));
    expect(session.state).toMatchObject({ stopped: false, pending: undefined, undo: undefined });
    await session.enterManualFiles();
    expect(session.state.phase).toBe('manual-files');
  });

  it.each(['identity', 'content', 'selection', 'unobservable'] as const)(
    '转入前严格 capture 拒绝 %s 并停止，不记录转换也不调用本地端点',
    async (what) => {
      const { session, host, local, report } = await setup();
      if (what === 'identity') host.documentId = 'changed-source';
      else if (what === 'content') host.native.formulas![7]![5] = null;
      else if (what === 'selection') host.moved = true;
      else delete host.native.rowHeights;
      await expect(session.enterManualFiles()).rejects.toThrow();
      expect(session.state).toMatchObject({ stopped: true, phase: 'source' });
      expect(host.dispose).not.toHaveBeenCalled();
      expect(local).not.toHaveBeenCalled();
      expect(report.mock.calls.some(([, details]) => details.check === 'manual-files.enter')).toBe(
        false,
      );
      await expect(session.enterManualFiles()).rejects.toThrow('停止');
      await expect(session.prepare('sheet.wrap')).rejects.toThrow('停止');
    },
  );

  it('转入 capture 挂起期间拒绝第二次转入、新 runner 操作和普通 action', async () => {
    const { session, host, observer, report } = await setup();
    const gate = deferred<ExtendedNativeState>();
    observer.read.mockReturnValueOnce(gate.promise);
    const entering = session.enterManualFiles();
    const reads = observer.read.mock.calls.length;
    await expect(session.enterManualFiles()).rejects.toThrow('正在结束原稿测试');
    for (const operation of sourceOperations(session))
      await expect(operation()).rejects.toThrow('正在结束原稿测试');
    await expect(session.verifyOutput(false)).rejects.toThrow('正在结束原稿测试');
    await expect(session.action(() => session.summary())).rejects.toThrow('仍有操作正在执行');
    expect(observer.read).toHaveBeenCalledTimes(reads);
    expect(host.apply).not.toHaveBeenCalled();
    expect(host.dispose).not.toHaveBeenCalled();
    gate.resolve(structuredClone(host.native));
    await entering;
    expect(host.dispose).toHaveBeenCalledOnce();
    expect(
      report.mock.calls.filter(([, details]) => details.check === 'manual-files.enter'),
    ).toHaveLength(1);
  });

  it('成功转换只记录一次且清理结果入口，转入后全部 runner 会话方法直接拒绝', async () => {
    const { session, host, observer, report, local } = await setup();
    await session.prepare('sheet.checkRecords');
    await session.confirm();
    expect(session.state.findings).toHaveLength(4);
    const readSelection = vi.spyOn(host, 'readSelection');
    const reads = observer.read.mock.calls.length;
    await session.enterManualFiles();
    expect(observer.read).toHaveBeenCalledTimes(reads + 1);
    expect(readSelection).toHaveBeenCalledExactlyOnceWith({ includePrintSettings: true });
    expect(host.dispose).toHaveBeenCalledOnce();
    expect(session.state).toMatchObject({ phase: 'manual-files', stopped: false });
    expect(session.state.findings).toBeUndefined();
    expect(session.state.result).toBeUndefined();
    expect(
      report.mock.calls.filter(([, details]) => details.check === 'manual-files.enter'),
    ).toEqual([
      [
        'extended-case',
        expect.objectContaining({
          check: 'manual-files.enter',
          status: 'manual-required',
          irreversible: true,
          sourceValidated: true,
          acceptance: 'incomplete',
        }),
      ],
    ]);
    host.documentId = 'some-output-window';
    observer.read.mockRejectedValue(new Error('manual phase must never read host'));
    readSelection.mockRejectedValue(new Error('manual phase must never read selection'));
    const reportCount = report.mock.calls.length;
    for (const operation of [...sourceOperations(session), () => session.enterManualFiles()])
      await expect(operation()).rejects.toThrow('已进入人工文件核验');
    await expect(session.initialize()).rejects.toThrow('已领取');
    expect(observer.read).toHaveBeenCalledTimes(reads + 1);
    expect(readSelection).toHaveBeenCalledOnce();
    expect(host.apply).not.toHaveBeenCalled();
    expect(host.undo).not.toHaveBeenCalled();
    expect(host.locate).not.toHaveBeenCalled();
    expect(report).toHaveBeenCalledTimes(reportCount);
    expect(local).not.toHaveBeenCalled();
    expect(session.state.stopped).toBe(false);
  });

  it('转换后仅本地只读核对与人工补证可继续，宿主已换身份也不读取且 unsupported 不升级', async () => {
    const { session, host, observer, report, local } = await setup();
    host.outcome = 'guidance';
    await session.prepare('document.exportPdf');
    await session.confirm();
    await session.enterManualFiles();
    const earlier = structuredClone(session.evidence);
    host.documentId = 'manual-output-opened-with-new-id';
    host.native = { path: 'C:\\other\\output.xlsx' };
    observer.read.mockClear().mockRejectedValue(new Error('host was disposed'));
    observer.notice.mockClear().mockRejectedValue(new Error('host was disposed'));
    const readSelection = vi.spyOn(host, 'readSelection').mockRejectedValue(new Error('disposed'));
    local.mockClear();
    await session.action(() => session.verifyOutput(false));
    await session.action(() => session.verifyOutput(true));
    await session.action(() =>
      session.manual(
        'output-scope-location',
        'WPS 测试版本；正常 UI 已打开本轮输出检查完整范围及实际位置，证据位于隔离目录。',
      ),
    );
    await session.action(() => session.summary());
    expect(local.mock.calls).toEqual([['verify-copy'], ['verify-pdf']]);
    expect(observer.read).not.toHaveBeenCalled();
    expect(observer.notice).not.toHaveBeenCalled();
    expect(readSelection).not.toHaveBeenCalled();
    expect(session.evidence.slice(0, earlier.length)).toEqual(earlier);
    expect(session.evidence).toContainEqual({
      check: 'document.exportPdf.confirm',
      status: 'unsupported',
    });
    expect(session.evidence).toContainEqual({
      check: 'manual.copy-file',
      status: 'manual-required',
    });
    expect(session.evidence).toContainEqual({
      check: 'manual.pdf-file',
      status: 'manual-required',
    });
    expect(report.mock.calls.at(-1)).toEqual([
      'extended-summary',
      expect.objectContaining({
        acceptance: 'incomplete',
        phase: 'manual-files',
        pending: null,
        undo: null,
      }),
    ]);
    expect(session.state).toMatchObject({ stopped: false, phase: 'manual-files' });
  });

  it.each(['generic', 'host-connection'] as const)(
    '转换报告 %s 失败仍封存并停止，不能重新领取或返回原稿操作',
    async (what) => {
      const { session, host, report, local } = await setup();
      report.mockImplementation(async (_stage, details) => {
        if (details.check === 'manual-files.enter')
          throw what === 'generic'
            ? new Error('transition report denied')
            : new HelperError('HOST_CONNECTION', 'transition report denied');
      });
      await expect(session.enterManualFiles()).rejects.toThrow('transition report denied');
      expect(session.state).toMatchObject({ phase: 'manual-files', stopped: true });
      expect(host.dispose).toHaveBeenCalledOnce();
      expect(session.evidence.some((item) => item.check === 'manual-files.enter')).toBe(false);
      for (const operation of [
        () => session.enterManualFiles(),
        () => session.initialize(),
        () => session.verifyOutput(false),
        () => session.summary(),
        ...sourceOperations(session),
      ])
        await expect(operation()).rejects.toThrow('停止');
      expect(local).not.toHaveBeenCalled();
    },
  );

  it('转换后文件核对失败仍停止，不允许继续补证、汇总、核对或重新转入', async () => {
    const { session, local, observer, report } = await setup();
    await session.enterManualFiles();
    observer.read.mockClear();
    local.mockRejectedValueOnce(new Error('原始样本磁盘内容已变'));
    await expect(session.action(() => session.verifyOutput(false))).rejects.toThrow('磁盘内容已变');
    expect(session.state).toMatchObject({ stopped: true, phase: 'manual-files' });
    const reportCount = report.mock.calls.length;
    for (const operation of [
      () => session.enterManualFiles(),
      () => session.verifyOutput(false),
      () => session.verifyOutput(true),
      () => session.manual('output-scope-location', '已停止轮次不得继续补写人工完成证据。'),
      () => session.summary(),
      ...sourceOperations(session),
    ])
      await expect(operation()).rejects.toThrow('停止');
    expect(local).toHaveBeenCalledExactlyOnceWith('verify-copy');
    expect(observer.read).not.toHaveBeenCalled();
    expect(report).toHaveBeenCalledTimes(reportCount);
  });
});
