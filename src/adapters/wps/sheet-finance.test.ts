import { describe, expect, it, vi } from 'vitest';
import type {
  CellValue,
  SelectionSnapshot,
  SheetFinanceActionPlan,
  SheetFormulaInput,
} from '../../core/contracts';
import { UndoReadbackMismatch } from '../../core/errors';
import { cleanValues, writeFormula } from '../../features/sheet-finance/feature';
import { amountNumberFormat } from '../../features/sheet-finance/model';
import { parseArea } from '../../features/sheet-tools/formulas';
import { WpsAdapter } from './adapter';
import type {
  WpsApplication,
  WpsSelection,
  WpsSheetCell,
  WpsWorkbook,
  WpsWorksheet,
} from './bridge';

function fixture(address = '$B$2:$B$6') {
  const state = {
    values: Array.from({ length: 10 }, () => Array<CellValue>(6).fill(null)),
    formulas: Array.from({ length: 10 }, () => Array<string>(6).fill('')),
    formats: Array.from({ length: 10 }, () => Array<string>(6).fill('General')),
    widths: [8, 14, 18, 22, 12, 16],
    merged: false,
    ignoreValue: false,
    ignoreFormat: false,
    ignoreFormula: false,
    ignoreWidth: false,
    writes: [] as string[],
    calculate: (_formula: string): CellValue => 3,
    afterWrite: undefined as (() => void) | undefined,
  };
  state.values[1]![1] = ' ￥ 1,234.50 ';
  state.values[2]![1] = '001234';
  state.values[3]![1] = '6222021234567890123';
  state.values[4]![1] = 3;
  state.formulas[4]![1] = '=SUM(1,2)';
  state.values[5]![1] = 46000;
  state.formats[5]![1] = 'yyyy-mm-dd';
  const book: WpsWorkbook = { Name: '金额.xlsx', FullName: 'C:\work\金额.xlsx', ReadOnly: false };
  const sheet: WpsWorksheet = { Name: '数据', Parent: book, ProtectContents: false };
  function cell(r: number, c: number): WpsSheetCell {
    return {
      get Value2() {
        return state.values[r]![c]!;
      },
      set Value2(value) {
        state.writes.push(`value:${r}:${c}`);
        if (!state.ignoreValue) {
          state.values[r]![c] = value!;
          state.formulas[r]![c] = '';
          // Native Value2 reparses strings unless the destination is formatted as text.
          if (typeof value === 'string' && state.formats[r]![c] !== '@') {
            const text = value.trim();
            if (text.startsWith('=')) {
              state.formulas[r]![c] = text;
              state.values[r]![c] = state.calculate(text);
            } else {
              const amount = text.replace(/[￥¥,]/gu, '').trim();
              if (/^[+-]?\d+(?:\.\d+)?$/u.test(amount)) state.values[r]![c] = Number(amount);
            }
          }
        }
        state.afterWrite?.();
      },
      get Formula() {
        return state.formulas[r]![c]!;
      },
      set Formula(value) {
        state.writes.push(`formula:${r}:${c}`);
        if (!state.ignoreFormula) {
          state.formulas[r]![c] = String(value);
          state.values[r]![c] = state.calculate(String(value));
        }
        state.afterWrite?.();
      },
      get NumberFormat() {
        return state.formats[r]![c]!;
      },
      set NumberFormat(value) {
        state.writes.push(`format:${r}:${c}`);
        if (!state.ignoreFormat) state.formats[r]![c] = value!;
        state.afterWrite?.();
      },
      get ColumnWidth() {
        return state.widths[c]!;
      },
      set ColumnWidth(value) {
        state.writes.push(`width:${c}`);
        if (!state.ignoreWidth) state.widths[c] = value!;
        state.afterWrite?.();
      },
      get MergeCells() {
        return state.merged;
      },
      WrapText: false,
      Font: { Bold: false },
    };
  }
  function range(address: string): WpsSelection {
    const area = parseArea(address);
    const rows = area.e.r - area.s.r + 1,
      columns = area.e.c - area.s.c + 1;
    return {
      Row: area.s.r + 1,
      Column: area.s.c + 1,
      Address: address,
      Areas: { Count: 1 },
      Rows: { Count: rows },
      Worksheet: sheet,
      Parent: sheet,
      Columns: {
        Count: columns,
        AutoFit: vi.fn(() => {
          state.writes.push('autofit');
          for (let c = area.s.c; c <= area.e.c; c++) state.widths[c] = 30 + c;
          state.afterWrite?.();
        }),
      },
      Cells: { Item: (row, column) => cell(area.s.r + row - 1, area.s.c + column - 1) },
      get Value2() {
        return state.values
          .slice(area.s.r, area.e.r + 1)
          .map((row) => row.slice(area.s.c, area.e.c + 1));
      },
    };
  }
  sheet.Range = vi.fn(range);
  const app: WpsApplication = {
    ActiveWorkbook: book,
    ActiveSheet: sheet,
    ActiveWindow: { Hwnd: 9 },
    Selection: range(address),
    WorksheetFunction: {
      IsError: (cell) => typeof cell.Value2 === 'string' && cell.Value2.startsWith('#'),
    },
  };
  const host = new WpsAdapter('sheet', () => app);
  const preview = () => host.readSelection({ includeSheetWriteState: true });
  const select = (address: string) => {
    app.Selection = range(address);
  };
  return { state, book, sheet, app, host, cell, range, preview, select };
}

async function formulaPlan(
  selection: SelectionSnapshot,
  input: SheetFormulaInput = { mode: 'aggregate', operation: 'SUM', range: 'B2:B5' },
) {
  return (await writeFormula.prepare(selection, { formula: input })).plan as SheetFinanceActionPlan;
}
async function cleanPlan(selection: SelectionSnapshot) {
  return (await cleanValues.prepare(selection, { cleanValues: { columns: [0], hasHeader: false } }))
    .plan as SheetFinanceActionPlan;
}

describe('WPS 原生财务写入', () => {
  it.each(['$D$2', '$B$2:$B$5'])(
    '同名表替换后阻止写入和撤回 %s，切回原表可重试',
    async (address) => {
      const f = fixture(address);
      const copy = fixture(address);
      const before = await f.preview();
      const plan = address === '$D$2' ? await formulaPlan(before) : await cleanPlan(before);
      const activate = (source: typeof f) => {
        f.app.ActiveSheet = source.sheet;
        f.app.Selection = source.range(address);
      };
      activate(copy);
      await expect(f.host.apply(plan, before)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
      expect(copy.state.writes).toEqual([]);
      activate(f);
      const receipt = await f.host.apply(plan, before);
      f.state.writes = [];
      activate(copy);
      await expect(f.host.undo(receipt)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
      expect(f.state.writes).toEqual([]);
      activate(f);
      await f.host.undo(receipt);
      expect(await f.preview()).toEqual(before);
    },
  );

  it('预览后原表返回同名副本的固定范围时不写入', async () => {
    const f = fixture();
    const copy = fixture();
    const before = await f.preview();
    f.sheet.Range = copy.range;
    await expect(f.host.apply(await cleanPlan(before), before)).rejects.toMatchObject({
      code: 'STALE_SELECTION',
    });
    expect(copy.state.writes).toEqual([]);
    expect(f.state.writes).toEqual([]);
  });

  it('读取完整矩阵且预览没有任何 setter', async () => {
    const f = fixture();
    const selection = await f.preview();
    expect(selection.sheetWrite).toEqual({
      formulas: [[''], [''], [''], ['=SUM(1,2)'], ['']],
      numberFormats: [['General'], ['General'], ['General'], ['General'], ['yyyy-mm-dd']],
      errors: [[false], [false], [false], [false], [false]],
      columnWidths: [14],
      merged: false,
      protected: false,
      readOnly: false,
      firstRow: 1,
      firstColumn: 1,
      sheetName: '数据',
    });
    const plan = await cleanPlan(selection);
    expect(plan).toMatchObject({
      type: 'sheet.cleanValues',
      cells: [{ row: 0, column: 0, value: 1234.5 }],
    });
    expect(f.state.writes).toEqual([]);
  });

  it('仅写安全金额、格式和整列宽，移动选区后仍精确撤回原范围', async () => {
    const f = fixture();
    const before = await f.preview();
    const receipt = await f.host.apply(await cleanPlan(before), before);
    expect((await f.preview()).values).toEqual([
      [1234.5],
      ['001234'],
      ['6222021234567890123'],
      [3],
      [46000],
    ]);
    expect(f.state.formats[1]![1]).toBe(amountNumberFormat);
    expect(f.state.widths[1]).toBe(31);
    expect(f.state.writes).toEqual(['value:1:1', 'format:1:1', 'autofit']);
    f.select('$D$2');
    await f.host.undo(receipt);
    f.select('$B$2:$B$6');
    expect(await f.preview()).toEqual(before);
    expect(f.app.Selection?.Address).toBe('$B$2:$B$6');
  });

  it('WPS 自动识别字符串时清洗 B2:B5 后仍撤回原金额文本、编号、公式和列宽', async () => {
    const f = fixture('$B$2:$B$5');
    const before = await f.preview();
    const receipt = await f.host.apply(await cleanPlan(before), before);
    expect(f.state.values[1]![1]).toBe(1234.5);
    expect(f.state.formats[1]![1]).toBe(amountNumberFormat);
    await f.host.undo(receipt);
    expect(f.state.values[1]![1]).toBe(' ￥ 1,234.50 ');
    expect(await f.preview()).toEqual(before);
  });

  it.each([
    ['数字形文本', '1234.50', '0.000'],
    ['前导零编号', '001234', 'General'],
    ['长编号', '6222021234567890123', 'General'],
    ['等号开头的字面文本', '=SUM(1,2)', 'General'],
    ['原文本格式', '001234', '@'],
  ] as const)('公式替换 %s 后撤回保留精确字符串类型及原数字格式', async (_kind, value, format) => {
    const f = fixture('$D$2');
    f.state.values[1]![3] = value;
    f.state.formats[1]![3] = format;
    const before = await f.preview();
    const receipt = await f.host.apply(await formulaPlan(before), before);
    expect(f.state.formulas[1]![3]).toBe('=SUM(B2:B5)');
    await f.host.undo(receipt);
    expect(f.state.values[1]![3]).toBe(value);
    expect(f.state.formulas[1]![3]).toBe('');
    expect(await f.preview()).toEqual(before);
  });

  it('临时文本格式被 WPS 忽略时不把原字面文本写成公式，并失效撤回凭据', async () => {
    const f = fixture('$D$2');
    f.state.values[1]![3] = '=SUM(1,2)';
    const before = await f.preview();
    const receipt = await f.host.apply(await formulaPlan(before), before);
    const writes = f.state.writes.length;
    f.state.ignoreFormat = true;
    await expect(f.host.undo(receipt)).rejects.toBeInstanceOf(UndoReadbackMismatch);
    expect(f.state.writes.slice(writes)).toEqual(['format:1:3']);
    expect(f.state.formulas[1]![3]).toBe('=SUM(B2:B5)');
    await expect(f.host.undo(receipt)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
  });

  it('原字符串恢复后数字格式未恢复时仍报告严格读回失败', async () => {
    const f = fixture();
    const before = await f.preview();
    const receipt = await f.host.apply(await cleanPlan(before), before);
    f.state.afterWrite = () => {
      if (typeof f.state.values[1]![1] === 'string') f.state.ignoreFormat = true;
    };
    await expect(f.host.undo(receipt)).rejects.toBeInstanceOf(UndoReadbackMismatch);
    expect(f.state.values[1]![1]).toBe(' ￥ 1,234.50 ');
    expect(f.state.formats[1]![1]).toBe('@');
    await expect(f.host.undo(receipt)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
  });

  it('临时文本格式设置后工作表切换时停止回写原字符串', async () => {
    const f = fixture();
    const before = await f.preview();
    const receipt = await f.host.apply(await cleanPlan(before), before);
    const writes = f.state.writes.length;
    f.state.afterWrite = () => {
      f.app.ActiveSheet = { Name: '其他', Parent: f.book, ProtectContents: false };
    };
    await expect(f.host.undo(receipt)).rejects.toBeInstanceOf(UndoReadbackMismatch);
    expect(f.state.writes.slice(writes)).toEqual(['format:1:1']);
    expect(f.state.values[1]![1]).toBe(1234.5);
  });

  it('清洗金额触发选区内依赖公式重算时保留公式并可撤回', async () => {
    const f = fixture('$B$2:$B$3');
    f.state.values[2]![1] = 0;
    f.state.formulas[2]![1] = '=SUM(B2)';
    const before = await f.preview();
    f.state.afterWrite = () => {
      const source = f.state.values[1]![1];
      f.state.values[2]![1] = typeof source === 'number' ? source : 0;
    };
    const receipt = await f.host.apply(await cleanPlan(before), before);
    expect((await f.preview()).values).toEqual([[1234.5], [1234.5]]);
    expect(f.state.formulas[2]![1]).toBe('=SUM(B2)');
    await f.host.undo(receipt);
    expect(await f.preview()).toEqual(before);
  });

  it('清洗后保留公式的缓存变化不阻止撤回，恢复时也接受新计算错误', async () => {
    const f = fixture();
    f.state.formulas[4]![1] = '=NOW()';
    const before = await f.preview();
    const receipt = await f.host.apply(await cleanPlan(before), before);
    f.state.values[4]![1] = 4;
    f.state.afterWrite = () => {
      f.state.values[4]![1] = '#N/A';
    };
    await f.host.undo(receipt);
    const restored = await f.preview();
    expect(restored.values?.[0]).toEqual(before.values?.[0]);
    expect(restored.sheetWrite?.numberFormats).toEqual(before.sheetWrite?.numberFormats);
    expect(restored.sheetWrite?.columnWidths).toEqual(before.sheetWrite?.columnWidths);
    expect(restored.sheetWrite?.formulas).toEqual(before.sheetWrite?.formulas);
    expect(restored.values?.[3]).toEqual(['#N/A']);
    expect(restored.sheetWrite?.errors[3]).toEqual([true]);
  });

  it.each(['formula', 'format', 'value'] as const)(
    '清洗读回允许公式缓存重算时仍拒绝 %s 冲突',
    async (change) => {
      const f = fixture();
      const before = await f.preview();
      f.state.afterWrite = () => {
        f.state.values[4]![1] = 4;
        if (change === 'formula') f.state.formulas[4]![1] = '=SUM(1,3)';
        if (change === 'format') f.state.formats[4]![1] = '0.00';
        if (change === 'value') f.state.values[2]![1] = '后续修改';
      };
      await expect(f.host.apply(await cleanPlan(before), before)).rejects.toMatchObject({
        code: 'INVALID_PLAN',
      });
    },
  );

  it.each(['formula', 'format', 'value'] as const)(
    '公式缓存变化时仍在撤回前拒绝 %s 冲突且不写入',
    async (change) => {
      const f = fixture();
      const before = await f.preview();
      const receipt = await f.host.apply(await cleanPlan(before), before);
      f.state.values[4]![1] = 4;
      if (change === 'formula') f.state.formulas[4]![1] = '=SUM(1,3)';
      if (change === 'format') f.state.formats[4]![1] = '0.00';
      if (change === 'value') f.state.values[2]![1] = '后续修改';
      const writes = f.state.writes.length;
      await expect(f.host.undo(receipt)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
      expect(f.state.writes).toHaveLength(writes);
    },
  );

  it.each([false, true])(
    '公式原内容为公式=%s，写入后由 WPS 计算，撤回恢复内容与数字格式',
    async (originalFormula) => {
      const f = fixture('$D$2');
      f.state.values[1]![3] = originalFormula ? 45 : '原值';
      f.state.formulas[1]![3] = originalFormula ? '=SUM(A1:A2)' : '';
      f.state.formats[1]![3] = '0.000';
      f.state.calculate = (formula) => (formula === '=SUM(A1:A2)' ? 45 : 1282.5);
      const before = await f.preview();
      const receipt = await f.host.apply(await formulaPlan(before), before);
      expect((await f.preview()).values).toEqual([[1282.5]]);
      expect(f.state.formulas[1]![3]).toBe('=SUM(B2:B5)');
      await f.host.undo(receipt);
      expect(await f.preview()).toEqual(before);
    },
  );

  it('恢复原公式时接受 WPS 自身重算的新缓存值，同时核对原公式和格式', async () => {
    const f = fixture('$D$2');
    f.state.formulas[1]![3] = '=NOW()';
    f.state.values[1]![3] = 46000;
    f.state.calculate = (formula) => (formula === '=NOW()' ? 46001 : 1282.5);
    const before = await f.preview();
    const receipt = await f.host.apply(await formulaPlan(before), before);
    await expect(f.host.undo(receipt)).resolves.toBeUndefined();
    expect((await f.preview()).sheetWrite?.formulas).toEqual([['=NOW()']]);
    expect(f.state.values[1]![3]).toBe(46001);
  });

  it.each([
    'value',
    'formula',
    'format',
    'width',
    'selection',
    'protected',
    'readOnly',
    'merged',
  ] as const)('预览后 %s 改变则拒绝所有 setter', async (change) => {
    const f = fixture();
    const before = await f.preview();
    const plan = await cleanPlan(before);
    if (change === 'value') f.state.values[1]![1] = '999';
    if (change === 'formula') f.state.formulas[1]![1] = '=SUM(A1:A2)';
    if (change === 'format') f.state.formats[1]![1] = '@';
    if (change === 'width') f.state.widths[1] = 40;
    if (change === 'selection') f.select('$C$2');
    if (change === 'protected') f.sheet.ProtectContents = true;
    if (change === 'readOnly') f.book.ReadOnly = true;
    if (change === 'merged') f.state.merged = true;
    await expect(f.host.apply(plan, before)).rejects.toThrow();
    expect(f.state.writes).toEqual([]);
  });

  it.each(['IsError', 'Formula', 'NumberFormat', 'ColumnWidth', 'MergeCells', 'AutoFit'] as const)(
    '缺少 %s 接口时拒绝写入',
    async (missing) => {
      const f = fixture();
      const before = await f.preview();
      const plan = await cleanPlan(before);
      if (missing === 'IsError') delete f.app.WorksheetFunction;
      else if (missing === 'AutoFit')
        f.sheet.Range = () => {
          const range = f.range('$B$2:$B$6');
          delete range.Columns!.AutoFit;
          return range;
        };
      else {
        const brokenRange = f.app.Selection!;
        const item = brokenRange.Cells!.Item!;
        brokenRange.Cells!.Item = (r, c) => {
          const cell = item(r, c);
          delete cell[missing];
          return cell;
        };
      }
      await expect(f.host.apply(plan, before)).rejects.toThrow();
      expect(f.state.writes).toEqual([]);
    },
  );

  it('不读取写入元数据的普通读取仍可在缺少 IsError 的版本使用', async () => {
    const f = fixture();
    delete f.app.WorksheetFunction;
    expect((await f.host.readSelection()).values).toHaveLength(5);
    await expect(f.preview()).rejects.toMatchObject({ code: 'UNAVAILABLE' });
  });

  it('范围所属工作簿冲突时拒绝保留的原生对象', async () => {
    const f = fixture();
    const before = await f.preview();
    f.sheet.Range = () => ({
      ...f.range('$B$2:$B$6'),
      Worksheet: { ...f.sheet, Parent: { Name: '其他.xlsx' } },
    });
    await expect(f.host.apply(await cleanPlan(before), before)).rejects.toMatchObject({
      code: 'STALE_SELECTION',
    });
    expect(f.state.writes).toEqual([]);
  });

  it.each(['value', 'format', 'formula'] as const)(
    '静默忽略 %s setter 会在读回阶段明确失败',
    async (setter) => {
      const f = fixture(setter === 'formula' ? '$D$2' : '$B$2:$B$6');
      const before = await f.preview();
      f.state.ignoreValue = setter === 'value';
      f.state.ignoreFormat = setter === 'format';
      f.state.ignoreFormula = setter === 'formula';
      const plan = setter === 'formula' ? await formulaPlan(before) : await cleanPlan(before);
      await expect(f.host.apply(plan, before)).rejects.toMatchObject({
        code: 'INVALID_PLAN',
        message: expect.stringContaining('WPS 撤销'),
      });
    },
  );

  it('任一 setter 后切换工作表会停止后续写入并报告部分修改', async () => {
    const f = fixture();
    const before = await f.preview();
    f.state.afterWrite = () => {
      f.app.ActiveSheet = { Name: '其他', Parent: f.book, ProtectContents: false };
    };
    await expect(f.host.apply(await cleanPlan(before), before)).rejects.toMatchObject({
      code: 'INVALID_PLAN',
    });
    expect(f.state.writes).toEqual(['value:1:1']);
  });

  it.each(['value', 'formula', 'format', 'width'] as const)(
    '后续 %s 修改阻止撤回，不覆盖用户新内容',
    async (change) => {
      const f = fixture();
      const before = await f.preview();
      const receipt = await f.host.apply(await cleanPlan(before), before);
      if (change === 'value') f.state.values[2]![1] = '后续修改';
      if (change === 'formula') f.state.formulas[2]![1] = '=SUM(A1:A2)';
      if (change === 'format') f.state.formats[2]![1] = '@';
      if (change === 'width') f.state.widths[1] = 40;
      const writes = f.state.writes.length;
      await expect(f.host.undo(receipt)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
      expect(f.state.writes).toHaveLength(writes);
    },
  );

  it('撤回 setter 被忽略时报告读回不一致，并失效撤回凭据', async () => {
    const f = fixture();
    const before = await f.preview();
    const receipt = await f.host.apply(await cleanPlan(before), before);
    f.state.ignoreWidth = true;
    await expect(f.host.undo(receipt)).rejects.toBeInstanceOf(UndoReadbackMismatch);
    await expect(f.host.undo(receipt)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
  });
});

describe('WPS 财务与版式的统一撤回顺序', () => {
  it.each([false, true])('金额在前=%s 时按最新到最旧恢复两类原生记录', async (financeFirst) => {
    const f = fixture();
    const before = await f.preview();
    const finance = async () => {
      const selection = await f.preview();
      return f.host.apply(await cleanPlan(selection), selection);
    };
    const layout = async () =>
      f.host.apply(
        { type: 'sheet.autofit' },
        await f.host.readSelection({ includeSheetLayout: true }),
      );
    const first = await (financeFirst ? finance() : layout());
    expect(f.host.retainUndo([first.token])).toBe(1);
    const second = await (financeFirst ? layout() : finance());
    expect(f.host.retainUndo([second.token, first.token])).toBe(2);
    await expect(f.host.undo(first)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
    await f.host.undo(second);
    await f.host.undo(first);
    expect(await f.preview()).toEqual(before);
  });

  it.each(['skip', 'reorder', 'unknown'] as const)(
    '不能通过 %s 保留历史来跳过最近一条记录',
    async (operation) => {
      const f = fixture();
      const before = await f.preview();
      const first = await f.host.apply(await cleanPlan(before), before);
      f.host.retainUndo([first.token]);
      const second = await f.host.apply(
        { type: 'sheet.autofit' },
        await f.host.readSelection({ includeSheetLayout: true }),
      );
      f.host.retainUndo([second.token, first.token]);
      const tokens =
        operation === 'skip'
          ? [first.token]
          : operation === 'reorder'
            ? [first.token, second.token]
            : ['unknown', second.token, first.token];
      expect(f.host.retainUndo(tokens)).toBe(0);
      await expect(f.host.undo(first)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
      await expect(f.host.undo(second)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
    },
  );

  it('直接调用没有显式保留时，跨类型写入保持单步撤回', async () => {
    const f = fixture();
    const before = await f.preview();
    const first = await f.host.apply(await cleanPlan(before), before);
    const second = await f.host.apply(
      { type: 'sheet.autofit' },
      await f.host.readSelection({ includeSheetLayout: true }),
    );
    await f.host.undo(second);
    await expect(f.host.undo(first)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
  });

  it('WPS 选区日期清洗先设文本格式再写 YYYY-MM-DD，并可精确撤回', async () => {
    const f = fixture('$B$2:$B$4');
    f.state.values[1]![1] = '2026.12.17';
    f.state.values[2]![1] = '20261201';
    f.state.values[3]![1] = '2026-02-30';
    f.state.formats[1]![1] = 'General';
    f.state.formats[2]![1] = '00000000';
    const before = await f.preview();
    const { cleanDates } = await import('../../features/sheet-finance/feature');
    const { plan } = cleanDates.prepare(before);
    expect(plan.type).toBe('sheet.cleanDates');
    if (plan.type !== 'sheet.cleanDates') return;
    const receipt = await f.host.apply(plan, before);
    expect(f.state.values[1]![1]).toBe('2026-12-17');
    expect(f.state.values[2]![1]).toBe('2026-12-01');
    expect(f.state.values[3]![1]).toBe('2026-02-30');
    expect(f.state.formats[1]![1]).toBe('@');
    expect(f.state.formats[2]![1]).toBe('@');
    await f.host.undo(receipt);
    expect(await f.preview()).toEqual(before);
  });
});
