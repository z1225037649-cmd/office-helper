import { afterEach, describe, expect, it, vi } from 'vitest';
import type { ExcelContextDiagnosticFailure } from '../../core/contracts';
import { OfficeAdapter } from './adapter';
import { captureExcelContextDiagnostic } from './excel-context-diagnostic';

function setup() {
  const document = { url: 'file:///isolated/probe-A.xlsx' };
  const selected = {
    address: "'Offset Data'!B3:G7",
    rowCount: 5,
    columnCount: 6,
    load: vi.fn(),
  };
  const sheet = { id: 'bound-sheet-id', name: 'Offset Data', load: vi.fn() };
  const activeCell = { address: 'Errors!G12', load: vi.fn() };
  const activeSheet = { id: 'active-sheet-id', name: 'Errors', load: vi.fn() };
  const activeWindow = {
    name: 'probe-B.xlsx',
    index: 1,
    activeCell,
    activeWorksheet: activeSheet,
    load: vi.fn(),
  };
  const getSelectedRange = vi.fn(() => selected);
  const getActiveWorksheet = vi.fn(() => sheet);
  const context = {
    workbook: {
      getSelectedRange,
      worksheets: { getActiveWorksheet },
      application: { activeWindow },
    },
    sync: vi.fn(async () => undefined),
  };
  const run = vi.fn(async (callback: (ctx: Excel.RequestContext) => Promise<unknown>) =>
    callback(context as unknown as Excel.RequestContext),
  );
  const isSetSupported = vi.fn(() => true);
  vi.stubEnv('DEV', true);
  vi.stubGlobal('Office', { context: { document, requirements: { isSetSupported } } });
  vi.stubGlobal('Excel', { run });
  const host = new OfficeAdapter('sheet');
  isSetSupported.mockClear();
  return {
    host,
    document,
    context,
    selected,
    sheet,
    activeWindow,
    activeCell,
    activeSheet,
    run,
    isSetSupported,
  };
}

afterEach(() => {
  vi.unstubAllGlobals();
  vi.unstubAllEnvs();
  vi.restoreAllMocks();
});

describe('DEV Excel 上下文单次元数据采集', () => {
  it('分别保留真实绑定元数据和activeWindow返回，不把窗口名称当身份证明', async () => {
    const { host, run, context, selected, sheet, activeWindow, activeCell, activeSheet } = setup();
    const readSelection = vi.spyOn(host, 'readSelection');
    const apply = vi.spyOn(host, 'apply');
    const undo = vi.spyOn(host, 'undo');
    const locate = vi.spyOn(host, 'locate');
    const capture = await host.captureExcelContextDiagnostic();
    expect(capture).toMatchObject({
      status: 'captured',
      reason: null,
      apiSet: { name: 'ExcelApiDesktop', version: '1.1', supported: true },
      bound: { documentName: 'probe-A.xlsx', officeDocumentUrl: 'file:///isolated/probe-A.xlsx' },
      boundSelection: {
        address: "'Offset Data'!B3:G7",
        worksheetId: 'bound-sheet-id',
        worksheetName: 'Offset Data',
        rowCount: 5,
        columnCount: 6,
      },
      applicationActiveWindow: {
        name: 'probe-B.xlsx',
        index: 1,
        activeCellAddress: 'Errors!G12',
        activeWorksheetId: 'active-sheet-id',
        activeWorksheetName: 'Errors',
      },
      globalActiveWorkbookIdentityVerified: false,
      countsAsStalePass: false,
    });
    expect(capture.bound!.documentId).toBe(
      `${capture.bound!.adapterSessionId}:${capture.bound!.officeDocumentUrl}`,
    );
    expect(Date.parse(capture.completedAt)).toBeGreaterThanOrEqual(Date.parse(capture.startedAt));
    expect(run).toHaveBeenCalledOnce();
    expect(context.sync).toHaveBeenCalledOnce();
    expect(selected.load).toHaveBeenCalledExactlyOnceWith(['address', 'rowCount', 'columnCount']);
    expect(sheet.load).toHaveBeenCalledExactlyOnceWith(['id', 'name']);
    expect(activeWindow.load).toHaveBeenCalledExactlyOnceWith(['name', 'index']);
    expect(activeCell.load).toHaveBeenCalledExactlyOnceWith('address');
    expect(activeSheet.load).toHaveBeenCalledExactlyOnceWith(['id', 'name']);
    for (const operation of [readSelection, apply, undo, locate])
      expect(operation).not.toHaveBeenCalled();
  });

  it('不读取业务值、公式、格式，也不枚举窗口或工作簿', async () => {
    const { host, context, selected } = setup();
    for (const name of ['values', 'valueTypes', 'formulas', 'format', 'select', 'track'])
      Object.defineProperty(selected, name, {
        get: () => {
          throw new Error(`Unexpected access: ${name}`);
        },
      });
    for (const name of ['windows', 'workbooks'])
      Object.defineProperty(context.workbook.application, name, {
        get: () => {
          throw new Error(`Unexpected access: ${name}`);
        },
      });
    expect((await host.captureExcelContextDiagnostic()).status).toBe('captured');
  });

  it('支持检查为false时在原生读取前返回unavailable，保留原始绑定URL', async () => {
    const { host, run, isSetSupported } = setup();
    isSetSupported.mockReturnValue(false);
    const capture = await host.captureExcelContextDiagnostic();
    expect(isSetSupported).toHaveBeenCalledExactlyOnceWith('ExcelApiDesktop', '1.1');
    expect(capture).toMatchObject({
      status: 'unavailable',
      reason: 'unsupported-api',
      apiSet: { supported: false },
      bound: { officeDocumentUrl: 'file:///isolated/probe-A.xlsx' },
      boundSelection: null,
      applicationActiveWindow: null,
      countsAsStalePass: false,
    });
    expect(run).not.toHaveBeenCalled();
  });

  it.each(['throws', 'non-boolean'] as const)('支持检查%s时不访问Excel.run', async (mode) => {
    const { host, run, isSetSupported } = setup();
    if (mode === 'throws')
      isSetSupported.mockImplementation(() => {
        throw new Error('private host failure');
      });
    else isSetSupported.mockReturnValue(undefined as unknown as boolean);
    const capture = await host.captureExcelContextDiagnostic();
    expect(capture).toMatchObject({
      status: 'unavailable',
      reason: 'api-support-unavailable',
      apiSet: { supported: null },
    });
    expect(run).not.toHaveBeenCalled();
    expect(JSON.stringify(capture)).not.toContain('private');
  });

  it('原生sync异常不会把错误内容或不完整观察记成成功', async () => {
    const { host, context } = setup();
    context.sync.mockRejectedValueOnce(new Error('private document content'));
    const capture = await host.captureExcelContextDiagnostic();
    expect(capture).toMatchObject({
      status: 'unavailable',
      reason: 'native-read-failed',
      boundSelection: null,
      applicationActiveWindow: null,
    });
    expect(JSON.stringify(capture)).not.toContain('private');
  });

  it('读取中绑定URL改变时舍弃跨时点的range/window观察', async () => {
    const { host, context, document } = setup();
    context.sync.mockImplementationOnce(async () => {
      document.url = 'file:///isolated/probe-C.xlsx';
    });
    expect(await host.captureExcelContextDiagnostic()).toMatchObject({
      status: 'unavailable',
      reason: 'bound-identity-changed',
      bound: { officeDocumentUrl: 'file:///isolated/probe-A.xlsx' },
      boundSelection: null,
      applicationActiveWindow: null,
    });
  });

  it.each(['name', 'index', 'cell', 'sheet', 'rows', 'columns'] as const)(
    '缺失或无效的%s原生字段不补默认值',
    async (field) => {
      const { host, activeWindow, activeCell, activeSheet, selected } = setup();
      if (field === 'name') activeWindow.name = '';
      if (field === 'index') activeWindow.index = NaN;
      if (field === 'cell') activeCell.address = '';
      if (field === 'sheet') activeSheet.id = '';
      if (field === 'rows') selected.rowCount = 0;
      if (field === 'columns') selected.columnCount = 1.5;
      expect(await host.captureExcelContextDiagnostic()).toMatchObject({
        status: 'unavailable',
        reason: 'invalid-native-return',
        boundSelection: null,
        applicationActiveWindow: null,
      });
    },
  );

  it('空URL按实际空串记录，不编造路径或全局身份', async () => {
    const { host, document } = setup();
    document.url = '';
    expect(await host.captureExcelContextDiagnostic()).toMatchObject({
      status: 'captured',
      bound: { documentName: '当前文档', officeDocumentUrl: '' },
      globalActiveWorkbookIdentityVerified: false,
    });
  });

  it('不能用调用方伪造的session/documentId组合完成绑定观察', async () => {
    const { run } = setup();
    expect(
      await captureExcelContextDiagnostic('session', () => ({
        documentId: 'forged-id',
        documentName: 'probe-A.xlsx',
      })),
    ).toMatchObject({ status: 'unavailable', reason: 'invalid-native-return', bound: null });
    expect(run).not.toHaveBeenCalled();
  });

  it.each(['production', 'word', 'other-host', 'disposed'] as const)(
    '%s条件在访问诊断API前拒绝',
    async (mode) => {
      const { host: excel, run, isSetSupported } = setup();
      const host = mode === 'word' ? new OfficeAdapter('text') : excel;
      if (mode === 'production') vi.stubEnv('DEV', false);
      if (mode === 'other-host') host.info.id = 'mock';
      if (mode === 'disposed') host.dispose();
      isSetSupported.mockClear();
      await expect(host.captureExcelContextDiagnostic()).rejects.toMatchObject({
        code: mode === 'disposed' ? 'EXPIRED_TASK' : 'UNAVAILABLE',
      });
      expect(run).not.toHaveBeenCalled();
      expect(isSetSupported).not.toHaveBeenCalled();
    },
  );
});

type DiagnosticFixture = ReturnType<typeof setup>;
type FailureStage = ExcelContextDiagnosticFailure['stage'];
const diagnosticIdentity = {
  documentId: 'diagnostic-session:file:///isolated/probe-A.xlsx',
  documentName: 'probe-A.xlsx',
};
const throwRead = (target: object, property: string, error: unknown) => {
  Object.defineProperty(target, property, {
    configurable: true,
    get: () => {
      throw error;
    },
  });
};
const throwCall = (error: unknown) => () => {
  throw error;
};

describe('固定阶段及脱敏错误诊断', () => {
  const nativeFailures = [
    { stage: 'excel-run', inject: (f, error) => f.run.mockRejectedValueOnce(error) },
    {
      stage: 'get-selected-range',
      inject: (f, error) =>
        f.context.workbook.getSelectedRange.mockImplementationOnce(throwCall(error)),
    },
    {
      stage: 'get-bound-worksheet',
      inject: (f, error) =>
        f.context.workbook.worksheets.getActiveWorksheet.mockImplementationOnce(throwCall(error)),
    },
    {
      stage: 'get-active-window',
      inject: (f, error) => throwRead(f.context.workbook.application, 'activeWindow', error),
    },
    {
      stage: 'get-active-cell',
      inject: (f, error) => throwRead(f.activeWindow, 'activeCell', error),
    },
    {
      stage: 'get-active-worksheet',
      inject: (f, error) => throwRead(f.activeWindow, 'activeWorksheet', error),
    },
    {
      stage: 'load-selected-range',
      inject: (f, error) => f.selected.load.mockImplementationOnce(throwCall(error)),
    },
    {
      stage: 'load-bound-worksheet',
      inject: (f, error) => f.sheet.load.mockImplementationOnce(throwCall(error)),
    },
    {
      stage: 'load-active-window',
      inject: (f, error) => f.activeWindow.load.mockImplementationOnce(throwCall(error)),
    },
    {
      stage: 'load-active-cell',
      inject: (f, error) => f.activeCell.load.mockImplementationOnce(throwCall(error)),
    },
    {
      stage: 'load-active-worksheet',
      inject: (f, error) => f.activeSheet.load.mockImplementationOnce(throwCall(error)),
    },
    { stage: 'sync', inject: (f, error) => f.context.sync.mockRejectedValueOnce(error) },
    {
      stage: 'read-selected-address',
      inject: (f, error) => throwRead(f.selected, 'address', error),
    },
    { stage: 'read-bound-worksheet-id', inject: (f, error) => throwRead(f.sheet, 'id', error) },
    { stage: 'read-bound-worksheet-name', inject: (f, error) => throwRead(f.sheet, 'name', error) },
    {
      stage: 'read-selected-row-count',
      inject: (f, error) => throwRead(f.selected, 'rowCount', error),
    },
    {
      stage: 'read-selected-column-count',
      inject: (f, error) => throwRead(f.selected, 'columnCount', error),
    },
    {
      stage: 'read-active-window-name',
      inject: (f, error) => throwRead(f.activeWindow, 'name', error),
    },
    {
      stage: 'read-active-window-index',
      inject: (f, error) => throwRead(f.activeWindow, 'index', error),
    },
    {
      stage: 'read-active-cell-address',
      inject: (f, error) => throwRead(f.activeCell, 'address', error),
    },
    {
      stage: 'read-active-worksheet-id',
      inject: (f, error) => throwRead(f.activeSheet, 'id', error),
    },
    {
      stage: 'read-active-worksheet-name',
      inject: (f, error) => throwRead(f.activeSheet, 'name', error),
    },
    {
      stage: 'excel-run-completion',
      inject: (f, error) =>
        f.run.mockImplementationOnce(async (callback) => {
          await callback(f.context as unknown as Excel.RequestContext);
          throw error;
        }),
    },
  ] satisfies {
    stage: FailureStage;
    inject: (fixture: DiagnosticFixture, error: unknown) => void;
  }[];

  it.each(nativeFailures)('$stage失败只增加固定诊断且保留失败关闭', async ({ stage, inject }) => {
    const fixture = setup();
    const error = Object.assign(new Error('private C:\\secret\\book.xlsx business value'), {
      name: 'RichApi.Error',
      code: 'InvalidObjectPath',
      debugInfo: { errorLocation: 'private worksheet path' },
    });
    inject(fixture, error);
    const capture = await captureExcelContextDiagnostic(
      'diagnostic-session',
      () => diagnosticIdentity,
    );
    expect(capture).toMatchObject({
      status: 'unavailable',
      reason: 'native-read-failed',
      failure: { stage, name: 'RichApi.Error', code: 'InvalidObjectPath' },
      boundSelection: null,
      applicationActiveWindow: null,
      globalActiveWorkbookIdentityVerified: false,
      countsAsStalePass: false,
    });
    expect(Object.keys(capture.failure!).sort()).toEqual(['code', 'name', 'stage']);
    expect(JSON.stringify(capture)).not.toContain('private');
  });

  it.each([
    ['binding-before-identity', 'api-support-unavailable'],
    ['binding-before-url', 'api-support-unavailable'],
    ['api-support-check', 'api-support-unavailable'],
    ['binding-after-identity', 'native-read-failed'],
    ['binding-after-url', 'native-read-failed'],
  ] as const)('%s与支持检查、读取后绑定复核相互区分', async (stage, reason) => {
    const fixture = setup();
    const error = Object.assign(new TypeError('private URL/document identity'), {
      code: 'PropertyNotLoaded',
    });
    const identity = vi.fn(() => diagnosticIdentity);
    if (stage === 'binding-before-identity') identity.mockImplementationOnce(throwCall(error));
    if (stage === 'binding-after-identity')
      identity.mockReturnValueOnce(diagnosticIdentity).mockImplementationOnce(throwCall(error));
    if (stage === 'api-support-check')
      fixture.isSetSupported.mockImplementationOnce(throwCall(error));
    if (stage === 'binding-before-url') throwRead(fixture.document, 'url', error);
    if (stage === 'binding-after-url') {
      let reads = 0;
      Object.defineProperty(fixture.document, 'url', {
        get: () => {
          if (++reads === 2) throw error;
          return 'file:///isolated/probe-A.xlsx';
        },
      });
    }
    const capture = await captureExcelContextDiagnostic('diagnostic-session', identity);
    expect(capture).toMatchObject({
      status: 'unavailable',
      reason,
      failure: { stage, name: 'TypeError', code: 'PropertyNotLoaded' },
      boundSelection: null,
      applicationActiveWindow: null,
      globalActiveWorkbookIdentityVerified: false,
      countsAsStalePass: false,
    });
    expect(JSON.stringify(capture)).not.toContain('private');
    if (stage.startsWith('binding-before') || stage === 'api-support-check')
      expect(fixture.run).not.toHaveBeenCalled();
  });

  it.each(['validate-binding', 'compare-bound-identity', 'validate-observation'] as const)(
    '%s异常不误标为已完成的URL读取失败',
    async (stage) => {
      const fixture = setup();
      const identity = vi.fn(() => diagnosticIdentity);
      if (stage === 'validate-binding' || stage === 'compare-bound-identity') {
        const invalid = { ...diagnosticIdentity };
        throwRead(invalid, 'documentId', new TypeError('private identity'));
        if (stage === 'validate-binding') identity.mockReturnValueOnce(invalid);
        else identity.mockReturnValueOnce(diagnosticIdentity).mockReturnValueOnce(invalid);
      } else fixture.run.mockResolvedValueOnce(undefined);
      const capture = await captureExcelContextDiagnostic('diagnostic-session', identity);
      expect(capture).toMatchObject({
        status: 'unavailable',
        reason: stage === 'validate-binding' ? 'api-support-unavailable' : 'native-read-failed',
        failure: { stage, name: 'TypeError', code: 'unknown' },
        boundSelection: null,
        applicationActiveWindow: null,
        countsAsStalePass: false,
      });
      expect(JSON.stringify(capture)).not.toContain('private');
    },
  );

  it.each([
    { error: 'private primitive error', name: 'unknown', code: 'unknown' },
    {
      error: { name: 'TypeError private', code: 'InvalidObjectPath private' },
      name: 'unknown',
      code: 'unknown',
    },
    {
      error: { name: { toString: throwCall(new Error('private')) }, code: 123 },
      name: 'unknown',
      code: 'unknown',
    },
    {
      error: { name: 'TypeError', code: 'PropertyNotLoaded' },
      name: 'TypeError',
      code: 'PropertyNotLoaded',
    },
  ])('name/code严格白名单，不保留原始错误值 %#', async ({ error, name, code }) => {
    const fixture = setup();
    fixture.run.mockRejectedValueOnce(error);
    const capture = await captureExcelContextDiagnostic(
      'diagnostic-session',
      () => diagnosticIdentity,
    );
    expect(capture.failure).toEqual({ stage: 'excel-run', name, code });
    expect(JSON.stringify(capture)).not.toContain('private');
  });

  it('仅保留固定InactiveWorkbook码，sync失败仍脱敏且不推断原因或STALE通过', async () => {
    const fixture = setup();
    const sensitiveRead = vi.fn(throwCall(new Error('private message/path/stack')));
    const error = { name: 'RichApi.Error', code: 'InactiveWorkbook' };
    for (const field of ['message', 'stack', 'debugInfo', 'traceMessages', 'toJSON'])
      Object.defineProperty(error, field, { get: sensitiveRead });
    fixture.context.sync.mockRejectedValueOnce(error);
    const capture = await captureExcelContextDiagnostic(
      'diagnostic-session',
      () => diagnosticIdentity,
    );
    expect(capture).toMatchObject({
      status: 'unavailable',
      reason: 'native-read-failed',
      failure: { stage: 'sync', name: 'RichApi.Error', code: 'InactiveWorkbook' },
      boundSelection: null,
      applicationActiveWindow: null,
      globalActiveWorkbookIdentityVerified: false,
      countsAsStalePass: false,
    });
    expect(Object.keys(capture.failure!).sort()).toEqual(['code', 'name', 'stage']);
    expect(JSON.stringify(capture)).not.toContain('private');
    expect(sensitiveRead).not.toHaveBeenCalled();

    fixture.context.sync.mockRejectedValueOnce({
      name: 'RichApi.Error',
      code: 'InactiveWorkbook private',
    });
    const unrecognized = await captureExcelContextDiagnostic(
      'diagnostic-session',
      () => diagnosticIdentity,
    );
    expect(unrecognized.failure).toEqual({ stage: 'sync', name: 'RichApi.Error', code: 'unknown' });
    expect(JSON.stringify(unrecognized)).not.toContain('private');
  });

  it('错误字段getter抛出时脱敏仍不失败，绝不读取message/stack/debugInfo/toJSON', async () => {
    const fixture = setup();
    const sensitiveRead = vi.fn(throwCall(new Error('private sensitive field')));
    const error = {};
    for (const field of [
      'name',
      'code',
      'message',
      'stack',
      'debugInfo',
      'traceMessages',
      'toJSON',
    ])
      Object.defineProperty(error, field, { get: sensitiveRead });
    fixture.run.mockRejectedValueOnce(error);
    const capture = await captureExcelContextDiagnostic(
      'diagnostic-session',
      () => diagnosticIdentity,
    );
    expect(capture.failure).toEqual({ stage: 'excel-run', name: 'unknown', code: 'unknown' });
    expect(sensitiveRead).toHaveBeenCalledTimes(2);
    expect(JSON.stringify(capture)).not.toContain('private');
    expect(sensitiveRead).toHaveBeenCalledTimes(2);
  });

  it('正常路径保留原有读取顺序、一次run和一次sync，不凭诊断建立身份', async () => {
    const f = setup();
    const reads: string[] = [];
    const observedRead = (target: object, property: string, label: string) => {
      const value = (target as Record<string, unknown>)[property];
      Object.defineProperty(target, property, {
        get: () => {
          reads.push(label);
          return value;
        },
      });
    };
    let identities = 0;
    const identity = () => {
      reads.push(++identities === 1 ? 'binding-before-identity' : 'binding-after-identity');
      return diagnosticIdentity;
    };
    let urls = 0;
    Object.defineProperty(f.document, 'url', {
      get: () => {
        reads.push(++urls === 1 ? 'binding-before-url' : 'binding-after-url');
        return 'file:///isolated/probe-A.xlsx';
      },
    });
    f.isSetSupported.mockImplementation(() => {
      reads.push('api-support-check');
      return true;
    });
    f.run.mockImplementation(async (callback) => {
      reads.push('excel-run');
      const result = await callback(f.context as unknown as Excel.RequestContext);
      reads.push('excel-run-completion');
      return result;
    });
    f.context.workbook.getSelectedRange.mockImplementation(() => {
      reads.push('get-selected-range');
      return f.selected;
    });
    f.context.workbook.worksheets.getActiveWorksheet.mockImplementation(() => {
      reads.push('get-bound-worksheet');
      return f.sheet;
    });
    observedRead(f.context.workbook.application, 'activeWindow', 'get-active-window');
    observedRead(f.activeWindow, 'activeCell', 'get-active-cell');
    observedRead(f.activeWindow, 'activeWorksheet', 'get-active-worksheet');
    for (const [target, stage] of [
      [f.selected, 'load-selected-range'],
      [f.sheet, 'load-bound-worksheet'],
      [f.activeWindow, 'load-active-window'],
      [f.activeCell, 'load-active-cell'],
      [f.activeSheet, 'load-active-worksheet'],
    ] as const)
      target.load.mockImplementation(() => reads.push(stage));
    f.context.sync.mockImplementation(async () => {
      reads.push('sync');
    });
    for (const [target, property, stage] of [
      [f.selected, 'address', 'read-selected-address'],
      [f.sheet, 'id', 'read-bound-worksheet-id'],
      [f.sheet, 'name', 'read-bound-worksheet-name'],
      [f.selected, 'rowCount', 'read-selected-row-count'],
      [f.selected, 'columnCount', 'read-selected-column-count'],
      [f.activeWindow, 'name', 'read-active-window-name'],
      [f.activeWindow, 'index', 'read-active-window-index'],
      [f.activeCell, 'address', 'read-active-cell-address'],
      [f.activeSheet, 'id', 'read-active-worksheet-id'],
      [f.activeSheet, 'name', 'read-active-worksheet-name'],
    ] as const)
      observedRead(target, property, stage);
    const capture = await captureExcelContextDiagnostic('diagnostic-session', identity);
    expect(reads).toEqual([
      'binding-before-identity',
      'binding-before-url',
      'api-support-check',
      'excel-run',
      'get-selected-range',
      'get-bound-worksheet',
      'get-active-window',
      'get-active-cell',
      'get-active-worksheet',
      'load-selected-range',
      'load-bound-worksheet',
      'load-active-window',
      'load-active-cell',
      'load-active-worksheet',
      'sync',
      'read-selected-address',
      'read-bound-worksheet-id',
      'read-bound-worksheet-name',
      'read-selected-row-count',
      'read-selected-column-count',
      'read-active-window-name',
      'read-active-window-index',
      'read-active-cell-address',
      'read-active-worksheet-id',
      'read-active-worksheet-name',
      'excel-run-completion',
      'binding-after-identity',
      'binding-after-url',
    ]);
    expect(f.run).toHaveBeenCalledOnce();
    expect(f.context.sync).toHaveBeenCalledOnce();
    expect(capture).toMatchObject({
      status: 'captured',
      reason: null,
      globalActiveWorkbookIdentityVerified: false,
      countsAsStalePass: false,
    });
    expect(capture).not.toHaveProperty('failure');
  });
});

describe('本地官方 Excel.ErrorCodes 固定字面量完整脱敏覆盖', () => {
  // @types/office-js 1.0.618, index.d.ts:70142–70177; not a runtime error-code source.
  const officialCodes = [
    'AccessDenied',
    'ApiNotFound',
    'Conflict',
    'DirtySupportingFormula',
    'EmptyChartSeries',
    'FilteredRangeConflict',
    'FormulaLengthExceedsLimit',
    'GeneralException',
    'InactiveWorkbook',
    'InsertDeleteConflict',
    'InvalidArgument',
    'InvalidBinding',
    'InvalidOperation',
    'InvalidReference',
    'InvalidSelection',
    'ItemAlreadyExists',
    'ItemNotFound',
    'MergedRangeConflict',
    'NonBlankCellOffSheet',
    'NotImplemented',
    'OpenWorkbookLinksBlocked',
    'OperationCellsExceedLimit',
    'PivotTableRangeConflict',
    'PowerQueryRefreshResourceChallenge',
    'RangeExceedsLimit',
    'RangeImageExceedsLimit',
    'RefreshWorkbookLinksBlocked',
    'RequestAborted',
    'ResponsePayloadSizeLimitExceeded',
    'UnsupportedFeature',
    'UnsupportedFillType',
    'UnsupportedOperation',
    'UnsupportedSheet',
    'InvalidOperationInCellEditMode',
  ] as const satisfies readonly ExcelContextDiagnosticFailure['code'][];
  const errorWithSensitiveGetters = (code: unknown) => {
    const error = { name: 'RichApi.Error', code };
    const sensitiveReads = ['message', 'stack', 'debugInfo', 'traceMessages', 'toJSON'].map(
      (field) => ({ field, read: vi.fn(throwCall(new Error('private sensitive error field'))) }),
    );
    for (const { field, read } of sensitiveReads)
      Object.defineProperty(error, field, { get: read });
    return { error, sensitiveReads };
  };

  it.each(officialCodes)('精确保留官方固定码 %s，敏感getter零读取', async (code) => {
    const fixture = setup();
    const { error, sensitiveReads } = errorWithSensitiveGetters(code);
    fixture.context.sync.mockRejectedValueOnce(error);
    const capture = await captureExcelContextDiagnostic(
      'diagnostic-session',
      () => diagnosticIdentity,
    );
    expect(capture).toMatchObject({
      status: 'unavailable',
      reason: 'native-read-failed',
      failure: { stage: 'sync', name: 'RichApi.Error', code },
      boundSelection: null,
      applicationActiveWindow: null,
      globalActiveWorkbookIdentityVerified: false,
      countsAsStalePass: false,
    });
    expect(Object.keys(capture.failure!).sort()).toEqual(['code', 'name', 'stage']);
    expect(JSON.stringify(capture)).not.toContain('private');
    for (const { read } of sensitiveReads) expect(read).not.toHaveBeenCalled();
    expect(fixture.run).toHaveBeenCalledOnce();
    expect(fixture.context.sync).toHaveBeenCalledOnce();
  });

  const unrecognizedCodes: { code: unknown }[] = [
    ...officialCodes.map((code) => ({ code: `${code} private C:\\secret\\book.xlsx` })),
    { code: 'ArbitraryCode private' },
    { code: 'privateInvalidArgument' },
    { code: 'invalidArgument' },
    { code: ' InvalidArgument' },
    { code: 'InvalidArgument ' },
    { code: 123 },
    { code: { toString: throwCall(new Error('private coercion')) } },
  ];
  it.each(unrecognizedCodes)('任意码或官方码敏感后缀仍为unknown %#', async ({ code }) => {
    const fixture = setup();
    const { error, sensitiveReads } = errorWithSensitiveGetters(code);
    fixture.context.sync.mockRejectedValueOnce(error);
    const capture = await captureExcelContextDiagnostic(
      'diagnostic-session',
      () => diagnosticIdentity,
    );
    expect(capture.failure).toEqual({ stage: 'sync', name: 'RichApi.Error', code: 'unknown' });
    expect(JSON.stringify(capture)).not.toContain('private');
    for (const { read } of sensitiveReads) expect(read).not.toHaveBeenCalled();
    expect(fixture.run).toHaveBeenCalledOnce();
    expect(fixture.context.sync).toHaveBeenCalledOnce();
  });
});
