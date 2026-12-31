import { DOMParser } from '@xmldom/xmldom';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import {
  createSheetReconcilePlan,
  sheetReconcilePreviewRows,
  selectReconcileRows,
  type SheetReconcileOptions,
} from './reconcile';
import { readXlsxRange, serializeSheetBatchXlsx } from './xlsx';
import type { SheetBatchSource } from './types';

beforeEach(() => vi.stubGlobal('DOMParser', DOMParser));
afterEach(() => vi.unstubAllGlobals());

function source(
  sourceLabel: string,
  headers: string[],
  rows: (string | number | boolean | Date | null | undefined)[][],
  firstDataRow = 2,
): SheetBatchSource {
  return {
    sourceLabel,
    headers,
    rows,
    provenance: {
      sourceFile: sourceLabel,
      sheetName: '名单',
      selectedRange: `A1:${String.fromCharCode(64 + headers.length)}100`,
      firstDataRow,
    },
  };
}

const baseOptions: SheetReconcileOptions = {
  keyColumns: [{ left: '编号', right: 'id' }],
  compareColumns: [{ left: '金额', right: '合计' }],
  supplementColumns: ['部门'],
  trimKeyWhitespace: true,
  ignoreKeyCase: false,
};

describe('createSheetReconcilePlan', () => {
  it('matches values by typed key, compares paired fields, and records both original sources', () => {
    const left = source(
      '一月.xlsx',
      ['编号', '姓名', '金额'],
      [
        ['a-1', '小林', 16],
        ['a-2', '小陈', 28],
        [1, '数字编号', 31],
        ['A-3', '增加的人', 50],
      ],
      5,
    );
    const right = source(
      '二月.xlsx',
      ['id', '姓名', '合计', '部门'],
      [
        ['a-2', '小陈', 29, '人事部'],
        ['a-1', '小林', 16, '=SUM(A1:A2)'],
        ['1', '文字编号', 31, '办公室'],
        ['a-4', '新增', 40, '财务部'],
      ],
      8,
    );
    const plan = createSheetReconcilePlan(left, right, baseOptions);

    expect(plan.counts).toEqual({
      same: 1,
      different: 1,
      leftOnly: 2,
      rightOnly: 2,
      leftKeyMissing: 0,
      rightKeyMissing: 0,
      leftAmbiguous: 0,
      rightAmbiguous: 0,
    });
    const leftId = plan.outputColumns.indexOf('左侧 · 编号');
    const rightDepartment = plan.outputColumns.indexOf('右侧 · 部门');
    const rightFile = plan.outputColumns.indexOf('右侧来源文件');
    const rightRow = plan.outputColumns.indexOf('右侧原始行');
    const rightSupplement = plan.rows.find((row) => row[rightDepartment] === '=SUM(A1:A2)');
    expect(rightSupplement?.[0]).toBe('一致');
    expect(rightSupplement?.[leftId]).toBe('a-1');
    expect(rightSupplement?.[rightFile]).toBe('二月.xlsx');
    expect(rightSupplement?.[rightRow]).toBe(9);
    expect(plan.keyColumns).toEqual([{ left: '编号', right: 'id' }]);
    expect(sheetReconcilePreviewRows(plan)).toHaveLength(plan.rows.length);
  });

  it('does not pair blank keys or repeated keys on either side', () => {
    const left = source(
      '左表.csv',
      ['人员号', '姓名', '年龄'],
      [
        ['D1', '甲', 62],
        ['D1', '甲副本', 63],
        ['  ', '空白键', 64],
        ['U1', '正常', 65],
      ],
    );
    const right = source(
      '右表.csv',
      ['记录号', '姓名', '年龄'],
      [
        ['D1', '右侧唯一', 62],
        ['  ', '空白键', 64],
        ['U1', '正常', 65],
      ],
    );
    const plan = createSheetReconcilePlan(left, right, {
      ...baseOptions,
      keyColumns: [{ left: '人员号', right: '记录号' }],
      compareColumns: [{ left: '年龄', right: '年龄' }],
      supplementColumns: [],
    });

    expect(plan.counts).toMatchObject({
      same: 1,
      leftKeyMissing: 1,
      rightKeyMissing: 1,
      leftAmbiguous: 3,
      rightAmbiguous: 0,
    });
    expect(plan.rows.map((row) => row[0])).toEqual([
      '左侧关键字段重复，无法配对',
      '左侧关键字段重复，无法配对',
      '左侧关键字段缺失',
      '一致',
      '左侧关键字段重复，无法配对',
      '右侧关键字段缺失',
    ]);
  });

  it('keeps original right-side compound keys in preview and XLSX even for unpaired rows', () => {
    const left = source('左表.xlsx', ['编号', '组别', '金额'], [['a', 0, 4]]);
    const right = source(
      '右表.xlsx',
      ['id', '组', '合计'],
      [
        [' A ', 0, 4],
        ['007', false, 5],
        ['009', null, 6],
        ['D1', 2, 7],
        ['D1', 2, 8],
      ],
    );
    const plan = createSheetReconcilePlan(left, right, {
      ...baseOptions,
      keyColumns: [
        { left: '编号', right: 'id' },
        { left: '组别', right: '组' },
      ],
      ignoreKeyCase: true,
      supplementColumns: ['组'],
    });

    expect(plan.outputColumns.filter((column) => column === '右侧 · 组')).toHaveLength(1);
    const rightId = plan.outputColumns.indexOf('右侧 · id');
    const rightGroup = plan.outputColumns.indexOf('右侧 · 组');
    const bytes = serializeSheetBatchXlsx(plan.outputColumns, plan.rows);
    const range = `A1:${String.fromCharCode(64 + plan.outputColumns.length)}${plan.rows.length + 1}`;
    const imported = readXlsxRange(bytes, '对账结果.xlsx', '合并结果', range);
    expect(imported.sourceHeaders).toEqual(plan.outputColumns);
    for (const rows of [sheetReconcilePreviewRows(plan), imported.rows]) {
      expect(rows.map((row) => [row[0], row[rightId], row[rightGroup] ?? null])).toEqual([
        ['一致', ' A ', 0],
        ['仅右侧有', '007', false],
        ['右侧关键字段缺失', '009', null],
        ['右侧关键字段重复，无法配对', 'D1', 2],
        ['右侧关键字段重复，无法配对', 'D1', 2],
      ]);
    }
  });

  it('attributes a repeated right-side key to the right side when the left key is unique', () => {
    const left = source('左表.xlsx', ['人员号', '姓名'], [['D1', '甲']]);
    const right = source(
      '右表.xlsx',
      ['记录号', '姓名'],
      [
        ['D1', '甲'],
        ['D1', '甲的另一条记录'],
      ],
    );
    const plan = createSheetReconcilePlan(left, right, {
      ...baseOptions,
      keyColumns: [{ left: '人员号', right: '记录号' }],
      compareColumns: [{ left: '姓名', right: '姓名' }],
      supplementColumns: [],
    });

    expect(plan.counts).toMatchObject({ leftAmbiguous: 0, rightAmbiguous: 3 });
    expect(plan.rows.map((row) => row[0])).toEqual([
      '右侧关键字段重复，无法配对',
      '右侧关键字段重复，无法配对',
      '右侧关键字段重复，无法配对',
    ]);
  });

  it('round-trips difference fields, supplements, formula-like text, and source rows through XLSX', () => {
    const left = source('左表.xlsx', ['编号', '金额'], [['A1', 12]], 5);
    const right = source('右表.xlsx', ['id', '总额', '部门'], [['A1', '12', '=SUM(A1:A2)']], 8);
    const plan = createSheetReconcilePlan(left, right, {
      ...baseOptions,
      keyColumns: [{ left: '编号', right: 'id' }],
      compareColumns: [{ left: '金额', right: '总额' }],
      supplementColumns: ['部门'],
    });
    const bytes = serializeSheetBatchXlsx(plan.outputColumns, plan.rows);
    const range = `A1:${String.fromCharCode(64 + plan.outputColumns.length)}${plan.rows.length + 1}`;
    const imported = readXlsxRange(bytes, '对账结果.xlsx', '合并结果', range);

    expect(imported.sourceHeaders).toEqual(plan.outputColumns);
    expect(imported.rows).toEqual(plan.rows);
    const row = imported.rows[0]!;
    expect(row[plan.outputColumns.indexOf('匹配结果')]).toBe('内容不同');
    expect(row[plan.outputColumns.indexOf('差异字段')]).toBe('金额 ↔ 总额');
    expect(row[plan.outputColumns.indexOf('右侧 · 部门')]).toBe('=SUM(A1:A2)');
    expect(row[plan.outputColumns.indexOf('左侧原始行')]).toBe(5);
    expect(row[plan.outputColumns.indexOf('右侧原始行')]).toBe(8);
  });

  it('supports compound keys and explicit whitespace and case rules', () => {
    const left = source(
      '左表.xlsx',
      ['姓名', '部门', '电话', '记录'],
      [
        [' 李明 ', 'IT', '13800000000', '甲'],
        ['李明', '销售', '13800000000', '乙'],
      ],
    );
    const right = source(
      '右表.xlsx',
      ['姓名', '部门', '电话', '记录'],
      [
        ['李明', 'it', '13800000000', '甲'],
        ['李明', '销售', '13800000000', '乙'],
      ],
    );
    const plan = createSheetReconcilePlan(left, right, {
      ...baseOptions,
      keyColumns: [
        { left: '姓名', right: '姓名' },
        { left: '部门', right: '部门' },
        { left: '电话', right: '电话' },
      ],
      compareColumns: [{ left: '记录', right: '记录' }],
      supplementColumns: [],
      trimKeyWhitespace: true,
      ignoreKeyCase: true,
    });

    expect(plan.counts).toMatchObject({ same: 2, different: 0, leftOnly: 0, rightOnly: 0 });
    expect(() =>
      createSheetReconcilePlan(left, right, {
        ...baseOptions,
        keyColumns: [
          { left: '姓名', right: '姓名' },
          { left: '姓名', right: '部门' },
        ],
      }),
    ).toThrow('同一列不能重复选择');
  });

  it('rejects incomplete mappings, duplicate headers, identical inputs, and oversized results', () => {
    const left = source('左.xlsx', ['编号', '值'], [['A', 1]]);
    const right = source('右.xlsx', ['编码', '数值'], [['A', 1]]);

    expect(() =>
      createSheetReconcilePlan(left, right, {
        ...baseOptions,
        keyColumns: [{ left: '', right: '编码' }],
      }),
    ).toThrow('必须分别选择左右来源');
    expect(() => createSheetReconcilePlan(left, left, baseOptions)).toThrow('两个不同的数据范围');
    expect(() =>
      createSheetReconcilePlan({ ...left, headers: ['编号', '编号'] }, right, {
        ...baseOptions,
        keyColumns: [{ left: '编号', right: '编码' }],
        compareColumns: [{ left: '值', right: '数值' }],
      }),
    ).toThrow('重复列名');

    const manyLeft = source(
      'L.xlsx',
      ['id', 'left'],
      Array.from({ length: 50_001 }, (_, index) => [`L${index}`, index]),
    );
    const manyRight = source(
      'R.xlsx',
      ['id', 'right'],
      Array.from({ length: 50_001 }, (_, index) => [`R${index}`, index]),
    );
    expect(() =>
      createSheetReconcilePlan(manyLeft, manyRight, {
        ...baseOptions,
        keyColumns: [{ left: 'id', right: 'id' }],
        compareColumns: [{ left: 'left', right: 'right' }],
        supplementColumns: [],
      }),
    ).toThrow('超过本工具的行数或单元格安全上限');
  });
});
it('分开列出未匹配与内容不同，标明缺失字段、重复数量和来源行', () => {
  const left = source(
    '一.xlsx',
    ['编号', '金额'],
    [
      ['A', 1],
      ['B', 2],
      ['C', 3],
      ['', 4],
      ['D', 5],
      ['D', 6],
    ],
    12,
  );
  const right = source(
    '二.xlsx',
    ['id', '合计', '部门'],
    [
      ['A', 1],
      ['B', '2'],
      ['D', 5],
      ['E', 8],
      [null, 9],
    ],
    22,
  );
  const plan = createSheetReconcilePlan(left, right, baseOptions);
  const unmatched = selectReconcileRows(plan, 'unmatched');
  expect(unmatched.rows.map((row) => row[0])).toEqual([
    '仅左侧有',
    '左侧关键字段缺失',
    '左侧关键字段重复，无法配对',
    '左侧关键字段重复，无法配对',
    '左侧关键字段重复，无法配对',
    '仅右侧有',
    '右侧关键字段缺失',
  ]);
  const reason = plan.outputColumns.indexOf('差异说明');
  expect(unmatched.rows.every((row) => row[reason])).toBe(true);
  expect(unmatched.rows[1]![reason]).toContain('编号');
  expect(unmatched.rows[2]![reason]).toContain('左侧有 2 条、右侧有 1 条');
  expect(unmatched.rows.at(-1)![reason]).toContain('id');
  expect(unmatched.rows.at(-1)![plan.outputColumns.indexOf('右侧原始行')]).toBe(26);
  expect(unmatched.rows.at(-1)![plan.outputColumns.indexOf('左侧原始行')]).toBe('');
  expect(selectReconcileRows(plan, 'different').rows.map((row) => row[reason])).toEqual([
    '关键字段已配对，以下字段的值或类型不同：金额 ↔ 合计',
  ]);
  expect(selectReconcileRows(plan, 'review').rows).toHaveLength(8);
  expect(selectReconcileRows(plan, 'all').rows).toHaveLength(9);
});
