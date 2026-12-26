import type {
  CellValue,
  ChangeReceipt,
  SelectionSnapshot,
  SheetFinanceActionPlan,
  SheetWriteSnapshot,
} from '../../core/contracts';
import { HelperError, UndoReadbackMismatch } from '../../core/errors';
import { assertSameSelection } from '../../core/selection';
import {
  amountNumberFormat,
  dateTextFormat,
  validateSheetFinancePlan,
} from '../../features/sheet-finance/model';
import { parseArea } from '../../features/sheet-tools/formulas';
import { UndoStack } from '../shared/undo-stack';
import type { WpsApplication, WpsSelection, WpsSheetCell } from './bridge';
import { captureSheetContext, checkSheetContext, checkSheetInstance } from './sheet-context';
import { readWpsValues } from './tasks';

const unavailable = () =>
  new HelperError(
    'UNAVAILABLE',
    'WPS 未提供完整的值、公式、数字格式、合并或保护状态，暂不能安全写入。',
  );
const stale = () =>
  new HelperError(
    'STALE_SELECTION',
    '原范围的值、公式、格式或列宽已变化，不能覆盖新修改，请重新预览。',
  );
const same = (left: unknown, right: unknown) => JSON.stringify(left) === JSON.stringify(right);
function bool(value: unknown) {
  if (value === true || value === -1) return true;
  if (value === false || value === 0) return false;
  throw unavailable();
}
function nativeAddress(range: WpsSelection): string {
  const address = range.Address;
  const text = typeof address === 'function' ? address.call(range) : address;
  if (typeof text !== 'string') throw unavailable();
  return text;
}
function cellAt(range: WpsSelection, row: number, column: number): WpsSheetCell {
  if (typeof range.Cells?.Item !== 'function') throw unavailable();
  const cell = range.Cells.Item(row + 1, column + 1);
  if (!cell) throw unavailable();
  return cell;
}

/** Called only by explicit cell-write reads. All returned fields are plain data. */
export function readWpsSheetWrite(
  app: WpsApplication,
  range: WpsSelection,
  values: CellValue[][],
): SheetWriteSnapshot {
  const rows = range.Rows?.Count;
  const columns = range.Columns?.Count;
  if (
    range.Areas?.Count !== 1 ||
    !rows ||
    !columns ||
    rows * columns > 5000 ||
    rows !== values.length ||
    values.some((row) => row.length !== columns)
  )
    throw unavailable();
  let area: ReturnType<typeof parseArea>;
  try {
    area = parseArea(nativeAddress(range).split('!').at(-1)!);
  } catch {
    throw unavailable();
  }
  if (
    area.e.r - area.s.r + 1 !== rows ||
    area.e.c - area.s.c + 1 !== columns ||
    (range.Row !== undefined && range.Row !== area.s.r + 1) ||
    (range.Column !== undefined && range.Column !== area.s.c + 1)
  )
    throw unavailable();
  const sheet = app.ActiveSheet;
  const book = app.ActiveWorkbook;
  if (!sheet || !book) throw unavailable();
  const protectedState = bool(sheet.ProtectContents);
  const readOnly = bool(book.ReadOnly);
  if (typeof app.WorksheetFunction?.IsError !== 'function') throw unavailable();
  for (const owner of [range.Worksheet, range.Parent]) {
    if (
      owner &&
      (owner.Name !== sheet.Name ||
        (owner.Parent &&
          (owner.Parent.FullName || owner.Parent.Name) !== (book.FullName || book.Name)))
    )
      throw stale();
  }
  const formulas: string[][] = [];
  const numberFormats: string[][] = [];
  const errors: boolean[][] = [];
  const columnWidths: number[] = [];
  let merged = false;
  for (let row = 0; row < rows; row++) {
    const formulaRow: string[] = [];
    const formatRow: string[] = [];
    const errorRow: boolean[] = [];
    for (let column = 0; column < columns; column++) {
      const cell = cellAt(range, row, column);
      if (!same(cell.Value2, values[row]![column])) throw stale();
      const formula = cell.Formula;
      if (
        formula === undefined ||
        (formula !== null && !['string', 'number', 'boolean'].includes(typeof formula))
      )
        throw unavailable();
      const format = cell.NumberFormat;
      if (typeof format !== 'string' || !format || format.length > 1000) throw unavailable();
      formulaRow.push(typeof formula === 'string' && formula.startsWith('=') ? formula : '');
      formatRow.push(format);
      errorRow.push(bool(app.WorksheetFunction.IsError(cell)));
      merged = bool(cell.MergeCells) || merged;
      if (row === 0) {
        const width = cell.ColumnWidth;
        if (typeof width !== 'number' || !Number.isFinite(width) || width < 0) throw unavailable();
        columnWidths.push(width);
      }
    }
    formulas.push(formulaRow);
    numberFormats.push(formatRow);
    errors.push(errorRow);
  }
  return {
    formulas,
    numberFormats,
    errors,
    columnWidths,
    merged,
    protected: protectedState,
    readOnly,
    firstRow: area.s.r,
    firstColumn: area.s.c,
    sheetName: sheet.Name,
  };
}

interface NativeState {
  values: CellValue[][];
  write: SheetWriteSnapshot;
}

function sameExceptFormulaCache(actual: NativeState, expected: NativeState) {
  const projected = structuredClone(expected);
  // WPS owns every formula's cached result, including formulas we leave untouched.
  // Keep formulas, formats, non-formula values and all range state strictly checked.
  for (let row = 0; row < projected.write.formulas.length; row++) {
    for (let column = 0; column < projected.write.formulas[row]!.length; column++) {
      if (!projected.write.formulas[row]![column]) continue;
      projected.values[row]![column] = actual.values[row]![column]!;
      projected.write.errors[row]![column] = actual.write.errors[row]![column]!;
    }
  }
  return same(actual, projected);
}

interface FinanceChange {
  token: string;
  documentId: string;
  context: ReturnType<typeof captureSheetContext>;
  range: WpsSelection;
  before: NativeState;
  after: NativeState;
  cells: { row: number; column: number }[];
  widthsChanged: boolean;
}

export class WpsSheetFinance {
  private readonly changes = new UndoStack<FinanceChange>();
  constructor(
    private readonly options: {
      application(): WpsApplication;
      documentId(app: WpsApplication): string;
      readSelection(): Promise<SelectionSnapshot>;
    },
  ) {}

  owns(receipt: Pick<ChangeReceipt, 'token'>) {
    return this.changes.some((change) => change.token === receipt.token);
  }
  retainUndo(tokens: readonly string[]) {
    return this.changes.retain(tokens);
  }
  clear() {
    this.changes.clear();
  }

  private guard(
    context: ReturnType<typeof captureSheetContext>,
    documentId: string,
    selected = false,
  ) {
    const app = this.options.application();
    const current = captureSheetContext(app, this.options.application);
    if (
      this.options.documentId(app) !== documentId ||
      current.workbookId !== context.workbookId ||
      current.windowId !== context.windowId ||
      current.sheetName !== context.sheetName ||
      current.sheetInstanceId !== context.sheetInstanceId
    )
      throw stale();
    if (bool(app.ActiveWorkbook?.ReadOnly) || bool(app.ActiveSheet?.ProtectContents))
      throw new HelperError('UNAVAILABLE', '工作簿只读或工作表已保护，无法写入或恢复。');
    if (selected) checkSheetContext(context, this.options.application);
  }

  private capture(range: WpsSelection): NativeState {
    const rows = range.Rows?.Count,
      columns = range.Columns?.Count;
    if (!rows || !columns) throw unavailable();
    const values = readWpsValues(range, rows, columns);
    return { values, write: readWpsSheetWrite(this.options.application(), range, values) };
  }

  async apply(plan: SheetFinanceActionPlan, expected: SelectionSnapshot): Promise<ChangeReceipt> {
    validateSheetFinancePlan(plan, expected);
    assertSameSelection(expected, await this.options.readSelection());
    const app = this.options.application();
    const context = captureSheetContext(app, this.options.application, true);
    if (
      context.sheetInstanceId !== expected.sheetInstanceId ||
      `${context.sheetName}!${context.address}` !== expected.targetId
    )
      throw stale();
    const range = app.ActiveSheet?.Range?.(context.address);
    if (!range) throw unavailable();
    checkSheetInstance(context.sheetInstanceId, app, this.options.application, range);
    const before = this.capture(range);
    if (!same(before.values, expected.values) || !same(before.write, expected.sheetWrite))
      throw stale();
    if (
      (plan.type === 'sheet.cleanValues' || plan.type === 'sheet.cleanDates') &&
      typeof range.Columns?.AutoFit !== 'function'
    )
      throw new HelperError('UNAVAILABLE', '当前 WPS 无法安全调整并恢复列宽，请使用原生功能。');
    this.guard(context, expected.documentId, true);
    // Re-read all cells after acquiring the retained native range and before the first setter.
    if (!same(before, this.capture(range))) throw stale();
    checkSheetInstance(context.sheetInstanceId, app, this.options.application, range);
    this.guard(context, expected.documentId, true);
    const cells = plan.type === 'sheet.writeFormula' ? [{ row: 0, column: 0 }] : plan.cells;
    try {
      if (plan.type === 'sheet.writeFormula') {
        const cell = cellAt(range, 0, 0);
        if (bool(cell.MergeCells)) throw unavailable();
        cell.Formula = plan.formula;
      } else if (plan.type === 'sheet.cleanDates') {
        for (const { row, column, value } of plan.cells) {
          this.guard(context, expected.documentId, true);
          const cell = cellAt(range, row, column);
          if (bool(cell.MergeCells)) throw unavailable();
          cell.NumberFormat = dateTextFormat;
          if (cell.NumberFormat !== dateTextFormat) throw unavailable();
          this.guard(context, expected.documentId, true);
          cell.Value2 = value;
        }
        this.guard(context, expected.documentId, true);
        range.Columns!.AutoFit!();
      } else {
        for (const { row, column, value } of plan.cells) {
          this.guard(context, expected.documentId, true);
          const cell = cellAt(range, row, column);
          if (bool(cell.MergeCells)) throw unavailable();
          cell.Value2 = value;
          this.guard(context, expected.documentId, true);
          cell.NumberFormat = amountNumberFormat;
        }
        this.guard(context, expected.documentId, true);
        range.Columns!.AutoFit!();
      }
      this.guard(context, expected.documentId, true);
      const after = this.capture(range);
      const projected = structuredClone(before);
      if (plan.type === 'sheet.writeFormula') {
        projected.write.formulas[0]![0] = plan.formula;
      } else {
        const format = plan.type === 'sheet.cleanDates' ? dateTextFormat : amountNumberFormat;
        for (const { row, column, value } of plan.cells) {
          projected.values[row]![column] = value;
          projected.write.numberFormats[row]![column] = format;
        }
        projected.write.columnWidths = after.write.columnWidths;
      }
      if (!sameExceptFormulaCache(after, projected))
        throw new Error('WPS cell write readback mismatch');
      this.guard(context, expected.documentId, true);
      const token = crypto.randomUUID();
      this.changes.push({
        token,
        documentId: expected.documentId,
        context,
        range,
        before,
        after,
        cells: cells.map(({ row, column }) => ({ row, column })),
        widthsChanged: plan.type !== 'sheet.writeFormula',
      });
      return {
        token,
        canUndo: true,
        message:
          plan.type === 'sheet.writeFormula'
            ? `已将 ${plan.formula} 写入 ${expected.targetLabel}，可撤回。`
            : plan.type === 'sheet.cleanDates'
              ? `已统一 ${plan.cells.length} 格日期为 YYYY-MM-DD 文本并自适应列宽，可撤回。`
              : `已清洗 ${plan.cells.length} 格金额，显示两位小数并自适应列宽，可撤回。`,
      };
    } catch {
      this.clear();
      throw new HelperError(
        'INVALID_PLAN',
        '写入结果未通过完整核对，可能已有部分修改。请检查表格并使用 WPS 撤销。',
      );
    }
  }

  async undo(receipt: ChangeReceipt): Promise<void> {
    const change = this.changes.current;
    if (!change || receipt.token !== change.token)
      throw new HelperError('EXPIRED_TASK', '这次金额或公式修改已无法恢复。');
    this.guard(change.context, change.documentId);
    if (!sameExceptFormulaCache(this.capture(change.range), change.after)) throw stale();
    checkSheetInstance(
      change.context.sheetInstanceId,
      this.options.application(),
      this.options.application,
      change.range,
    );
    this.guard(change.context, change.documentId);
    try {
      for (const { row, column } of change.cells) {
        this.guard(change.context, change.documentId);
        const cell = cellAt(change.range, row, column);
        if (bool(cell.MergeCells)) throw unavailable();
        const formula = change.before.write.formulas[row]![column];
        if (formula) cell.Formula = formula;
        else {
          const value = change.before.values[row]![column]!;
          if (typeof value === 'string') {
            // WPS reparses Value2 strings under numeric/General formats. Preserve
            // literal text first, including leading zeros and text starting with '='.
            cell.NumberFormat = '@';
            if (cell.NumberFormat !== '@') throw unavailable();
            this.guard(change.context, change.documentId);
          }
          cell.Value2 = value;
        }
        this.guard(change.context, change.documentId);
        cell.NumberFormat = change.before.write.numberFormats[row]![column];
      }
      if (change.widthsChanged)
        for (let column = 0; column < change.before.write.columnWidths.length; column++) {
          this.guard(change.context, change.documentId);
          cellAt(change.range, 0, column).ColumnWidth = change.before.write.columnWidths[column];
        }
      this.guard(change.context, change.documentId);
      const restored = this.capture(change.range);
      if (!sameExceptFormulaCache(restored, change.before))
        throw new Error('WPS undo readback mismatch');
    } catch {
      this.clear();
      throw new UndoReadbackMismatch('恢复结果未通过完整核对，请检查表格并使用 WPS 撤销。');
    }
    this.changes.pop();
  }
}
