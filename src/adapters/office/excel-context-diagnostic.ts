import type {
  ExcelContextDiagnosticCapture,
  ExcelContextDiagnosticFailure,
  SelectionSnapshot,
} from '../../core/contracts';

type Identity = Pick<SelectionSnapshot, 'documentId' | 'documentName'>;
const text = (value: unknown, maximum = 4096): value is string =>
  typeof value === 'string' && value.length > 0 && value.length <= maximum;

const errorNames = [
  'Error',
  'TypeError',
  'RangeError',
  'ReferenceError',
  'SyntaxError',
  'URIError',
  'EvalError',
  'AggregateError',
  'RichApi.Error',
  'OfficeExtension.Error',
] as const;
const errorCodes = [
  'InvalidArgument',
  'InvalidObjectPath',
  'InactiveWorkbook',
  'ItemNotFound',
  'PropertyNotLoaded',
  'AccessDenied',
  'GeneralException',
  'InvalidOperation',
  'ApiNotFound',
  'NotImplemented',
  'Conflict',
  'DirtySupportingFormula',
  'EmptyChartSeries',
  'FilteredRangeConflict',
  'FormulaLengthExceedsLimit',
  'InsertDeleteConflict',
  'InvalidBinding',
  'InvalidReference',
  'InvalidSelection',
  'ItemAlreadyExists',
  'MergedRangeConflict',
  'NonBlankCellOffSheet',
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
] as const;
function errorField(error: unknown, field: 'name' | 'code'): unknown {
  try {
    return typeof error === 'object' && error !== null
      ? (error as Record<string, unknown>)[field]
      : undefined;
  } catch {
    return undefined;
  }
}
function failure(
  stage: ExcelContextDiagnosticFailure['stage'],
  error: unknown,
): ExcelContextDiagnosticFailure {
  const name = errorField(error, 'name');
  const code = errorField(error, 'code');
  return {
    stage,
    name: errorNames.find((allowed) => allowed === name) ?? 'unknown',
    code: errorCodes.find((allowed) => allowed === code) ?? 'unknown',
  };
}

/** Metadata only. This does not establish which native workbook owns the active window. */
export async function captureExcelContextDiagnostic(
  adapterSessionId: string,
  identity: () => Identity,
): Promise<ExcelContextDiagnosticCapture> {
  const capture: ExcelContextDiagnosticCapture = {
    startedAt: new Date().toISOString(),
    completedAt: '',
    status: 'unavailable',
    reason: 'api-support-unavailable',
    apiSet: { name: 'ExcelApiDesktop', version: '1.1', supported: null },
    bound: null,
    boundSelection: null,
    applicationActiveWindow: null,
    globalActiveWorkbookIdentityVerified: false,
    countsAsStalePass: false,
  };
  const finish = (reason: ExcelContextDiagnosticCapture['reason']) => ({
    ...capture,
    completedAt: new Date().toISOString(),
    status: reason === null ? ('captured' as const) : ('unavailable' as const),
    reason,
  });
  let stage: ExcelContextDiagnosticFailure['stage'] = 'binding-before-identity';
  const at = <T>(next: ExcelContextDiagnosticFailure['stage'], read: () => T): T => {
    stage = next;
    return read();
  };
  try {
    const before = at('binding-before-identity', identity);
    const url: unknown = at('binding-before-url', () => Office.context.document.url);
    stage = 'validate-binding';
    if (
      !text(adapterSessionId, 128) ||
      !text(before.documentId, 33000) ||
      !text(before.documentName) ||
      typeof url !== 'string' ||
      url.length > 32768 ||
      before.documentId !== `${adapterSessionId}:${url}`
    )
      return finish('invalid-native-return');
    capture.bound = { ...before, adapterSessionId, officeDocumentUrl: url };
    const supported: unknown = at('api-support-check', () =>
      Office.context.requirements.isSetSupported('ExcelApiDesktop', '1.1'),
    );
    if (typeof supported !== 'boolean') return finish('api-support-unavailable');
    capture.apiSet.supported = supported;
    if (!supported) return finish('unsupported-api');

    try {
      stage = 'excel-run';
      const observed = await Excel.run(async (context) => {
        const selected = at('get-selected-range', () => context.workbook.getSelectedRange());
        const sheet = at('get-bound-worksheet', () =>
          context.workbook.worksheets.getActiveWorksheet(),
        );
        const active = at('get-active-window', () => context.workbook.application.activeWindow);
        const cell = at('get-active-cell', () => active.activeCell);
        const activeSheet = at('get-active-worksheet', () => active.activeWorksheet);
        at('load-selected-range', () => selected.load(['address', 'rowCount', 'columnCount']));
        at('load-bound-worksheet', () => sheet.load(['id', 'name']));
        at('load-active-window', () => active.load(['name', 'index']));
        at('load-active-cell', () => cell.load('address'));
        at('load-active-worksheet', () => activeSheet.load(['id', 'name']));
        stage = 'sync';
        await context.sync();
        const result = {
          boundSelection: {
            address: at('read-selected-address', () => selected.address),
            worksheetId: at('read-bound-worksheet-id', () => sheet.id),
            worksheetName: at('read-bound-worksheet-name', () => sheet.name),
            rowCount: at('read-selected-row-count', () => selected.rowCount),
            columnCount: at('read-selected-column-count', () => selected.columnCount),
          },
          applicationActiveWindow: {
            name: at('read-active-window-name', () => active.name),
            index: at('read-active-window-index', () => active.index),
            activeCellAddress: at('read-active-cell-address', () => cell.address),
            activeWorksheetId: at('read-active-worksheet-id', () => activeSheet.id),
            activeWorksheetName: at('read-active-worksheet-name', () => activeSheet.name),
          },
        };
        stage = 'excel-run-completion';
        return result;
      });
      const after = at('binding-after-identity', identity);
      stage = 'compare-bound-identity';
      if (
        before.documentId !== after.documentId ||
        before.documentName !== after.documentName ||
        at('binding-after-url', () => Office.context.document.url) !== url
      )
        return finish('bound-identity-changed');
      stage = 'validate-observation';
      const selection = observed.boundSelection;
      const window = observed.applicationActiveWindow;
      if (
        !text(selection.address) ||
        !text(selection.worksheetId) ||
        !text(selection.worksheetName) ||
        !Number.isInteger(selection.rowCount) ||
        selection.rowCount < 1 ||
        !Number.isInteger(selection.columnCount) ||
        selection.columnCount < 1 ||
        !text(window.name) ||
        !Number.isInteger(window.index) ||
        window.index < 0 ||
        !text(window.activeCellAddress) ||
        !text(window.activeWorksheetId) ||
        !text(window.activeWorksheetName)
      )
        return finish('invalid-native-return');
      capture.boundSelection = selection;
      capture.applicationActiveWindow = window;
      return finish(null);
    } catch (error) {
      capture.failure = failure(stage, error);
      return finish('native-read-failed');
    }
  } catch (error) {
    capture.failure = failure(stage, error);
    return finish('api-support-unavailable');
  }
}
