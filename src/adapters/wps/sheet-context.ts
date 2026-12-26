import { HelperError } from '../../core/errors';
import { MAX_SELECTION_CELLS } from '../../core/selection';
import type { WpsApplication, WpsSelection, WpsWorksheet } from './bridge';

// A bridge can recreate the application, ActiveSheet or individual range
// owners independently. Only compare handles repeatable across bridge reads.
const instances = new WeakMap<WpsWorksheet, string>();

function sheetReferences(sheet: WpsWorksheet | undefined, range?: WpsSelection) {
  return [sheet, range?.Worksheet, range?.Parent];
}

function stableInstance(first: ReturnType<typeof sheetReferences>, app: WpsApplication) {
  const next = sheetReferences(app.ActiveSheet, app.Selection);
  const stable = first.filter((ref, i) => ref && ref === next[i]);
  const sheet = stable[0];
  if (!sheet) return;
  if (stable.some((ref) => ref !== sheet)) throw changed();
  let id = instances.get(sheet);
  if (!id) {
    id = crypto.randomUUID();
    instances.set(sheet, id);
  }
  return id;
}

export function checkSheetInstance(
  expected: string | undefined,
  app: WpsApplication,
  getApplication: () => WpsApplication,
  range?: WpsSelection,
) {
  if (!expected) return;
  if (range) {
    for (const link of ['Worksheet', 'Parent'] as const) {
      const owner = range[link];
      if (owner && owner === range[link] && instances.get(owner) !== expected) throw changed();
    }
  }
  const refs = sheetReferences(app.ActiveSheet, app.Selection);
  if (stableInstance(refs, getApplication()) !== expected) throw changed();
}

function changed() {
  return new HelperError('STALE_SELECTION', '工作簿或选区已改变，请重新选择范围后再试。');
}

function dimensions(selection: WpsSelection) {
  const rows = selection.Rows?.Count;
  const columns = selection.Columns?.Count;
  if (!rows || !columns) throw new HelperError('EMPTY_SELECTION', '请选中表格里的单元格。');
  if (rows * columns > MAX_SELECTION_CELLS)
    throw new HelperError('SELECTION_TOO_LARGE', '请只选中要计算的部分，最多支持 5,000 个单元格。');
  return { rows, columns };
}

// Capture primitive identities before crossing the bridge again. Native handles
// can be recreated on each read, and their properties can change in place.
function activeSheetIdentity(app: WpsApplication) {
  const book = app.ActiveWorkbook;
  const documentName = book?.Name;
  const workbookId = book?.FullName || documentName;
  const windowId = app.ActiveWindow?.Hwnd;
  const sheet = app.ActiveSheet;
  const sheetName = sheet?.Name;
  return { documentName, workbookId, windowId, sheetName, sheet };
}

export function captureSheetContext(
  app: WpsApplication,
  getApplication: () => WpsApplication,
  withDimensions = false,
) {
  const { documentName, workbookId, windowId, sheetName, sheet } = activeSheetIdentity(app);
  const selection = app.Selection;
  if (!documentName || !workbookId || !selection)
    throw new HelperError('EMPTY_SELECTION', '请先打开文件，并选中要处理的内容。');
  const size = withDimensions ? dimensions(selection) : undefined;
  const nativeAddress = selection.Address;
  const address =
    typeof nativeAddress === 'function' ? nativeAddress.call(selection) : nativeAddress;
  if (!sheetName || typeof address !== 'string' || !address.trim())
    throw new HelperError('UNAVAILABLE', '未能确认选中的位置，请重新选择范围。');
  // Older bridges omit one or both owner links. Never ignore a conflict on a
  // link that is exposed, including same-named sheets in different workbooks.
  const refs = sheetReferences(sheet, selection);
  for (const owner of refs) {
    if (!owner) continue;
    const parent = owner.Parent;
    if (owner.Name !== sheetName || (parent && (parent.FullName || parent.Name) !== workbookId))
      throw changed();
  }
  const sheetInstanceId = stableInstance(refs, getApplication());
  return {
    documentName,
    workbookId,
    windowId,
    sheetName,
    sheetInstanceId,
    address,
    selection,
    size,
  };
}

export function checkSheetContext(
  before: ReturnType<typeof captureSheetContext>,
  getApplication: () => WpsApplication,
) {
  const after = captureSheetContext(getApplication(), getApplication, !!before.size);
  if (
    before.address !== after.address ||
    before.sheetInstanceId !== after.sheetInstanceId ||
    before.size?.rows !== after.size?.rows ||
    before.size?.columns !== after.size?.columns
  )
    throw changed();
  // Address and owner reads can themselves switch the active workbook. Fetch
  // the application again after those calls, without re-reading cell data.
  const app = getApplication();
  checkSheetInstance(before.sheetInstanceId, app, getApplication);
  for (const current of [after, activeSheetIdentity(app)]) {
    if (
      before.workbookId !== current.workbookId ||
      before.documentName !== current.documentName ||
      before.windowId !== current.windowId ||
      before.sheetName !== current.sheetName
    )
      throw changed();
  }
}
