import { describe, expect, it, vi } from 'vitest';
import type { CellValue, SelectionSnapshot, SheetFormulaInput } from '../../core/contracts';
import { MockAdapter } from '../../adapters/mock/adapter';
import { FeatureRegistry } from '../../core/registry';
import { TaskRunner } from '../../core/runner';
import { features } from '..';
import {
  amountNumberFormat,
  cleanAmountCells,
  cleanDateCells,
  dateTextFormat,
  formulaFromInput,
  validateSheetFinancePlan,
} from './model';
import { cleanDates, cleanValues, writeFormula } from './feature';

function fixture(values: CellValue[][] = [['old']]): SelectionSnapshot {
  return {
    documentId: 'book',
    documentName: '金额.xlsx',
    kind: 'sheet',
    targetId: '金额!A1',
    targetLabel: 'A1',
    revision: '1',
    values,
    sheetWrite: {
      formulas: values.map((row) => row.map(() => '')),
      numberFormats: values.map((row) => row.map(() => 'General')),
      errors: values.map((row) => row.map(() => false)),
      columnWidths: values[0]!.map(() => 12),
      merged: false,
      protected: false,
      readOnly: false,
      firstRow: 0,
      firstColumn: 0,
      sheetName: '金额',
    },
  };
}

describe('受控公式要求', () => {
  it.each<[SheetFormulaInput, string]>([
    [{ mode: 'aggregate', operation: 'SUM', range: '$B$2:B20' }, '=SUM($B$2:B20)'],
    [{ mode: 'aggregate', operation: 'AVERAGE', range: 'B2:B20' }, '=AVERAGE(B2:B20)'],
    [
      { mode: 'lookup', key: 'A2', searchRange: '名单!A2:A20', returnRange: '名单!C2:C20' },
      "=INDEX('名单'!C2:C20,MATCH(A2,'名单'!A2:A20,0))",
    ],
    [
      {
        mode: 'sumifs',
        sumRange: 'D2:D20',
        conditions: [
          { range: 'B2:B20', condition: '大于 80' },
          { range: 'C2:C20', condition: '等于 "Paid A"' },
        ],
      },
      '=SUMIFS(D2:D20,B2:B20,">80",C2:C20,"=Paid A")',
    ],
    [
      {
        mode: 'countifs',
        conditions: [
          { range: 'B2:B20', condition: '大于 80' },
          { range: 'C2:C20', condition: '非空' },
        ],
      },
      '=COUNTIFS(B2:B20,">80",C2:C20,"<>")',
    ],
    [{ mode: 'duplicate', range: '$A$2:$A$100', key: 'A2' }, '=COUNTIF($A$2:$A$100,A2)'],
    [{ mode: 'phrase', request: 'B2 乘以 C2' }, '=B2*C2'],
  ])('仅从完整参数生成受支持公式 %j', (input, expected) =>
    expect(formulaFromInput(input)).toBe(expected),
  );

  it.each([
    '=HYPERLINK("https://example.com")',
    '求和 B2:B20 然后删除 A1',
    '求和 [外部.xlsx]表!B2:B20',
    '求和 B2:B20;alert(1)',
  ])('拒绝原始代码和额外指令 %s', (request) => {
    expect(() => formulaFromInput({ mode: 'phrase', request })).toThrow();
  });
  it('不跳过未填写的条件，也不允许被篡改的公式', () => {
    expect(() =>
      formulaFromInput({
        mode: 'sumifs',
        sumRange: 'D2:D20',
        conditions: [{ range: 'B2:B20', condition: '' }],
      }),
    ).toThrow('完整条件');
    expect(() =>
      validateSheetFinancePlan(
        {
          type: 'sheet.writeFormula',
          input: { mode: 'phrase', request: '求和 B2:B20' },
          formula: '=SUM(C2:C20)',
        },
        fixture(),
      ),
    ).toThrow('不一致');
    expect(() =>
      writeFormula.prepare(fixture([[1], [2]]), {
        formula: { mode: 'phrase', request: '求和 B2:B20' },
      }),
    ).toThrow('一个单元格');
  });
  it.each(['merged', 'protected', 'readOnly'] as const)('不能写入 %s 目标', (flag) => {
    const selection = fixture();
    selection.sheetWrite![flag] = true;
    expect(() =>
      writeFormula.prepare(selection, { formula: { mode: 'phrase', request: '求和 B2:B20' } }),
    ).toThrow('不能写入');
  });
});

describe('金额清洗与保护', () => {
  it('转换货币、空白与千分位，保留公式、编号、日期、原生错误和不完整金额', () => {
    const selection = fixture([
      [' ￥ 1,234.50 '],
      ['1\u00a0234.50'],
      [25],
      ['001234'],
      ['6222021234567890123'],
      ['1,23.45'],
      [true],
      [null],
      [new Date('2026-01-02T00:00:00Z')],
      [46000],
      [2007],
      ['2.50'],
      [3],
    ]);
    selection.sheetWrite!.formulas[12]![0] = '=SUM(1,2)';
    selection.sheetWrite!.numberFormats[9]![0] = 'yyyy-mm-dd';
    selection.sheetWrite!.errors[10]![0] = true;
    const result = cleanAmountCells(selection, { columns: [0], hasHeader: false });
    expect(result.cells).toEqual([
      { row: 0, column: 0, value: 1234.5 },
      { row: 1, column: 0, value: 1234.5 },
      { row: 2, column: 0, value: 25 },
      { row: 11, column: 0, value: 2.5 },
    ]);
    expect(result.kept).toEqual({ formulas: 1, identifiers: 2, other: 5, blank: 1 });
  });
  it('只清洗明确选择的列并保留表头，完整变化清单不能增删', () => {
    const selection = fixture([
      ['100', '金额'],
      ['20', ' ￥ 30.50 '],
    ]);
    const options = { columns: [1], hasHeader: true };
    const { cells } = cleanAmountCells(selection, options);
    expect(cells).toEqual([{ row: 1, column: 1, value: 30.5 }]);
    expect(() =>
      validateSheetFinancePlan(
        { type: 'sheet.cleanValues', options, cells: [{ row: 1, column: 0, value: 20 }] },
        selection,
      ),
    ).toThrow('不一致');
    expect(() => cleanAmountCells(selection, { columns: [], hasHeader: true })).toThrow('至少一列');
  });
  it('已规范金额产生只读报告', () => {
    const selection = fixture([[123.45]]);
    selection.sheetWrite!.numberFormats[0]![0] = amountNumberFormat;
    expect(cleanValues.prepare(selection).plan.type).toBe('report');
  });
});

describe('选区日期清洗', () => {
  it('统一文本日期，保留公式、数字、空白与无效值并校验计划', () => {
    const selection = fixture([
      ['开票日期', '摘要'],
      [' 2026.12.17 ', '20261201'],
      ['2026年1月5日', '=TODAY()'],
      [46373, '不是日期'],
      [null, '2026-02-30'],
    ]);
    selection.sheetWrite!.formulas[2]![1] = '=TODAY()';
    const options = { columns: [0, 1], hasHeader: true };
    const { cells, kept } = cleanDateCells(selection, options);
    expect(cells).toEqual([
      { row: 1, column: 0, value: '2026-12-17' },
      { row: 1, column: 1, value: '2026-12-01' },
      { row: 2, column: 0, value: '2026-01-05' },
    ]);
    expect(kept).toEqual({ formulas: 1, other: 3, blank: 1 });
    expect(() =>
      validateSheetFinancePlan(
        { type: 'sheet.cleanDates', options, cells: [{ row: 1, column: 0, value: '2026-12-18' }] },
        selection,
      ),
    ).toThrow('不一致');
  });
  it('已规范日期产生只读报告', () => {
    const selection = fixture([['2026-12-17']]);
    selection.sheetWrite!.numberFormats[0]![0] = dateTextFormat;
    expect(cleanDates.prepare(selection).plan.type).toBe('report');
  });
});

describe('Mock 预览、确认与撤回', () => {
  function setup(selection: SelectionSnapshot) {
    const host = new MockAdapter('sheet');
    (host as unknown as { snapshot: SelectionSnapshot }).snapshot = structuredClone(selection);
    return { host, runner: new TaskRunner(host, new FeatureRegistry(features)) };
  }
  it('预览和取消不写入；确认后恢复值、公式、格式、列宽', async () => {
    const { host, runner } = setup(fixture([[' ￥ 1,234.50 '], ['001234']]));
    const original = await host.readSelection({ includeSheetWriteState: true });
    const apply = vi.spyOn(host, 'apply');
    const first = await runner.prepare('sheet.cleanValues');
    runner.cancel(first.id);
    expect(await host.readSelection({ includeSheetWriteState: true })).toEqual(original);
    expect(apply).not.toHaveBeenCalled();
    await runner.execute((await runner.prepare('sheet.cleanValues')).id);
    expect((await host.readSelection({ includeSheetWriteState: true })).values).toEqual([
      [1234.5],
      ['001234'],
    ]);
    expect(runner.canUndo).toBe(true);
    await runner.undo();
    expect(await host.readSelection({ includeSheetWriteState: true })).toEqual(original);
  });
  it('日期清洗预览、确认并撤回原文本与数字格式', async () => {
    const { host, runner } = setup(fixture([['2026.12.17'], ['20261201'], ['1234567890']]));
    const original = await host.readSelection({ includeSheetWriteState: true });
    await runner.execute((await runner.prepare('sheet.cleanDates')).id);
    expect(await host.readSelection({ includeSheetWriteState: true })).toMatchObject({
      values: [['2026-12-17'], ['2026-12-01'], ['1234567890']],
      sheetWrite: { numberFormats: [['@'], ['@'], ['General']] },
    });
    await runner.undo();
    expect(await host.readSelection({ includeSheetWriteState: true })).toEqual(original);
  });
  it('公式预览准确并能恢复原公式，演示模式不假装计算结果', async () => {
    const selection = fixture([[3]]);
    selection.sheetWrite!.formulas[0]![0] = '=1+2';
    const { host, runner } = setup(selection);
    const task = await runner.prepare('sheet.writeFormula', {
      formula: { mode: 'phrase', request: '求和 B2:B20' },
    });
    expect(task.summary).toContain('=SUM(B2:B20)');
    await runner.execute(task.id);
    expect(await host.readSelection({ includeSheetWriteState: true })).toMatchObject({
      values: [[null]],
      sheetWrite: { formulas: [['=SUM(B2:B20)']] },
    });
    await runner.undo();
    expect(await host.readSelection({ includeSheetWriteState: true })).toEqual(selection);
  });
  it.each(['formula', 'format', 'value', 'width', 'protected', 'target'] as const)(
    '预览后的 %s 改变阻止写入',
    async (field) => {
      const { host, runner } = setup(fixture([['1,234.50']]));
      const task = await runner.prepare('sheet.cleanValues');
      const state = (host as unknown as { snapshot: SelectionSnapshot }).snapshot;
      if (field === 'formula') state.sheetWrite!.formulas[0]![0] = '=1';
      if (field === 'format') state.sheetWrite!.numberFormats[0]![0] = '@';
      if (field === 'value') state.values![0]![0] = '200';
      if (field === 'width') state.sheetWrite!.columnWidths[0] = 80;
      if (field === 'protected') state.sheetWrite!.protected = true;
      if (field === 'target') state.targetId = '金额!B1';
      await expect(runner.execute(task.id)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    },
  );
  it('后续编辑阻止撤回，保留新内容', async () => {
    const { host, runner } = setup(fixture([['1,234.50']]));
    await runner.execute((await runner.prepare('sheet.cleanValues')).id);
    (host as unknown as { snapshot: SelectionSnapshot }).snapshot.values![0]![0] = 77;
    await expect(runner.undo()).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect((await host.readSelection()).values).toEqual([[77]]);
  });
});
