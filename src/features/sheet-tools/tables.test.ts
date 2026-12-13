import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it } from 'vitest';
import { SheetTools } from '../../ui/SheetTools';
import { createSheetBatchPlan } from '../sheet-batch/consolidate';
import type { SheetBatchSource, SheetCellValue } from '../sheet-batch/types';
import { correctContact } from './contacts';
import { checkField, cleanField, editFields, type CheckRule, type CleaningRule } from './fields';
import { chartPoints, summarize } from './statistics';
import { matchColumns, splitSheets } from './tables';

function columnPlan(values: SheetCellValue[]) {
  return createSheetBatchPlan([
    { sourceLabel: '甲', headers: ['原文'], rows: values.map((value) => [value]) },
  ]);
}

describe('跨表补列和拆表', () => {
  it('保持主表顺序、左右原始行号和原始值，对空、重复或类型不同的关键字段不猜测配对', () => {
    const left: SheetBatchSource = {
      sourceLabel: '甲',
      headers: ['编号', '匹配结果'],
      rows: [['01', '原文'], [2], ['2'], [3], [4], [4], [' ']],
      provenance: {
        sourceFile: 'a.xlsx',
        sheetName: '甲',
        firstDataRow: 9,
        selectedRange: 'C8:D15',
      },
    };
    const right: SheetBatchSource = {
      sourceLabel: '乙',
      headers: ['ID', '部门'],
      rows: [
        [2, '乙'],
        ['01', '甲'],
        [3, '丙'],
        [3, '丁'],
        [4, '戊'],
        [null, '己'],
      ],
      provenance: {
        sourceFile: 'b.xlsx',
        sheetName: '乙',
        firstDataRow: 15,
        selectedRange: 'A14:B20',
      },
    };
    const output = matchColumns(left, right, '编号', 'ID', ['部门', '部门']);
    const sheet = output.sheets[0]!;
    expect(new Set(sheet.columns).size).toBe(sheet.columns.length);
    expect(sheet.rows[0]).toEqual([
      '已补充',
      '甲',
      'b.xlsx',
      '乙',
      'A14:B20',
      16,
      '01',
      '原文',
      'a.xlsx',
      '甲',
      'C8:D15',
      9,
    ]);
    expect(sheet.rows.map((row) => row.slice(0, 2))).toEqual([
      ['已补充', '甲'],
      ['已补充', '乙'],
      ['未匹配', null],
      ['补充表关键字段重复', null],
      ['主表关键字段重复', null],
      ['主表关键字段重复', null],
      ['主表关键字段为空', null],
    ]);
    expect(left.rows[0]).toEqual(['01', '原文']);
    expect(() => matchColumns(left, right, '编号', 'ID', [])).toThrow('勾选');
  });

  it('拆表消歧非法、超长、大小写相同和显示相同的类别，保留原始值和行号', () => {
    const plan = columnPlan([
      'a/b',
      'A?B',
      'a/b',
      null,
      '',
      1,
      '1',
      '空白',
      '甲'.repeat(30) + '🙂',
      '__proto__',
      "'History'",
    ]);
    const { sheets } = splitSheets(plan, '原文');
    expect(sheets.map(({ name }) => name)).toEqual([
      'a_b',
      'A_B (2)',
      '空白',
      '1',
      '1 (2)',
      '空白 (2)',
      '甲'.repeat(30),
      '__proto__ (2)',
      'History (2)',
    ]);
    expect(sheets[0]?.rows[1]).toEqual(['a/b', '甲', '', '', 3]);
    expect(sheets[2]?.rows.map((row) => row[0])).toEqual([null, '']);
    expect(() => splitSheets(columnPlan(Array.from({ length: 101 }, (_, i) => i)), '原文')).toThrow(
      '100 张',
    );
  });
});

describe('清洗、检查和整理字段', () => {
  it.each<[CleaningRule, string, string]>([
    ['date', '２０２４年２月２９日', '2024-02-29'],
    ['date', '2024/8/8', '2024-08-08'],
    ['date', '20240907', '2024-09-07'],
    ['mobile', '+86 １３８-００００-００００', '13800000000'],
    ['amount', '－￥１，２３４．５元', '-1234.50'],
    ['amount', '9007199254740993.21', '9007199254740993.21'],
    ['half', 'ＡＢ　１３！', 'AB 13!'],
    ['full', 'ab09 !', 'ａｂ０９　！'],
    ['special', '中\u200b文！\t😀', '中文😀'],
  ])('%s 清洗 %s 后并列保存原文', (rule, before, expected) => {
    const row = cleanField(columnPlan([before]), '原文', rule, '！').sheets[0]!.rows[0]!;
    expect(row[0]).toBe(expected);
    expect(row[2]).toBe(before);
  });

  it.each<[CleaningRule, string]>([
    ['date', '2023/2/29'],
    ['date', '2024-02/01'],
    ['mobile', '010-88888888'],
    ['amount', '12,34.55'],
    ['amount', '12.999'],
  ])('%s 不猜测转换无效值 %s', (rule, before) => {
    expect(cleanField(columnPlan([before]), '原文', rule).sheets[0]!.rows[0]!.slice(0, 2)).toEqual([
      before,
      '无法转换，保留原值',
    ]);
  });

  it.each<[CheckRule, string, string, string]>([
    ['id', '11010519491231002X', '110105194912310021', ''],
    ['date', '2024.2.29', '2023.2.29', ''],
    ['mobile', '13800000000', '1380000000', ''],
    ['amount', '-1,000.01', '1,000.011', ''],
    ['contains', 'A.b', 'Axb', '.'],
    ['starts', 'AA1', 'BA1', 'AA'],
    ['length', '中🎂', '中🎂文', '2'],
    ['equals', 'A', 'a', 'A'],
  ])('%s 标出不符合规则和未填记录', (rule, valid, invalid, argument) => {
    const rows = checkField(columnPlan([valid, invalid, null]), '原文', rule, argument).sheets[0]!
      .rows;
    expect(rows.map((row) => row[0])).toEqual(['通过', '待核对', '待核对']);
    expect(rows[2]?.[1]).toBe('未填写');
  });

  it('金额范围按分精确比较，包含两端，拒绝上下限倒置', () => {
    const plan = columnPlan([
      '-0.01',
      0,
      '9007199254740993.21',
      '9007199254740993.22',
      '1.234',
      null,
    ]);
    const rows = checkField(plan, '原文', 'range', '-０.０１', '9007199254740993.21').sheets[0]!
      .rows;
    expect(rows.map((row) => row[0])).toEqual([
      '通过',
      '通过',
      '通过',
      '待核对',
      '待核对',
      '待核对',
    ]);
    expect(() => checkField(plan, '原文', 'range', '5', '4')).toThrow('下限不能大于上限');
    expect(() => checkField(plan, '原文', 'range', '0', '')).toThrow('金额上下限');
  });

  it('向下填充保留 0、false 并在不同来源间重置，可独立填固定值或编序号', () => {
    const plan = createSheetBatchPlan([
      { sourceLabel: '甲', headers: ['原文'], rows: [[0], [null], [false], ['  ']] },
      { sourceLabel: '乙', headers: ['原文'], rows: [[null], ['末尾']] },
    ]);
    const preview = (mode: 'fill' | 'constant' | 'sequence') =>
      editFields(plan, mode, '原文', '', '补').sheets[0]!.rows.map((row) => row[0]);
    expect(preview('fill')).toEqual([0, 0, false, false, null, '末尾']);
    expect(preview('constant')).toEqual([0, '补', false, '补', '补', '末尾']);
    expect(preview('sequence')).toEqual([1, 2, 3, 4, 5, 6]);
  });

  it('拆列保留空段和列对齐，合并时按所选字段及分隔符排放', () => {
    const plan = createSheetBatchPlan([
      {
        sourceLabel: '甲',
        headers: ['甲列', '乙列'],
        rows: [
          ['A||C', 0],
          ['D', 'E'],
        ],
      },
    ]);
    const split = editFields(plan, 'split', '甲列', '', '|').sheets[0]!;
    expect(split.rows[0]?.slice(0, 5)).toEqual(['A', '', 'C', 'A||C', 0]);
    expect(split.rows[1]?.slice(0, 5)).toEqual(['D', undefined, undefined, 'D', 'E']);
    expect(editFields(plan, 'join', '甲列', '乙列', '-').sheets[0]?.rows[0]?.[0]).toBe('A||C-0');
    expect(() => editFields(plan, 'split', '甲列', '', '')).toThrow('分隔符');
    expect(() => editFields(columnPlan(['A'.repeat(200)]), 'split', '原文', '', 'A')).toThrow(
      '200 列',
    );
  });

  it('按勾选顺序合并任意多列，保留数值零、布尔值及原字段', () => {
    const plan = createSheetBatchPlan([
      {
        sourceLabel: '名册',
        headers: ['省', '市', '街道', '序号', '启用'],
        rows: [
          ['福建', '福州', null, 0, false],
          ['四川', '成都', '春熙路', 12, true],
        ],
      },
    ]);
    const output = editFields(plan, 'join', '序号', ['省', '市', '街道', '启用'], '-');
    expect(output.sheets[0]!.rows.map((row) => row[0])).toEqual([
      '0-福建-福州-false',
      '12-四川-成都-春熙路-true',
    ]);
    expect(output.sheets[0]!.rows[0]!.slice(1, 6)).toEqual(plan.rows[0]!.values);
    expect(() => editFields(plan, 'join', '省', ['市', '省'], '')).toThrow('不同');
    expect(() => editFields(plan, 'join', '省', [], '')).toThrow('至少两个');
  });

  it.each([
    ['张华广东省深圳市南山区科苑路1号', '张华', '广东省深圳市南山区科苑路1号'],
    ['欧阳小明北京市朝阳区青年路3号', '欧阳小明', '北京市朝阳区青年路3号'],
    ['李小军成都市龙泉驿区龙都北路', '李小军', '成都市龙泉驿区龙都北路'],
    ['收货人：王敏，收货地址：山西省晋中市，育才街11号', '王敏', '山西省晋中市，育才街11号'],
    [
      '买买提·艾力 新疆维吾尔自治区乌鲁木齐市天山区',
      '买买提·艾力',
      '新疆维吾尔自治区乌鲁木齐市天山区',
    ],
    ['王方 | 中山路 32 号', '王方', '中山路 32 号'],
    ['收件地址：南京市玄武区龙蟠路1号，收件人：徐明', '徐明', '南京市玄武区龙蟠路1号'],
    ['施明，上海', '施明', '上海'],
  ])('识别姓名地址 %s，保留原文和来源', (raw, name, address) => {
    const sheet = editFields(columnPlan([raw]), 'contact', '原文', '', '').sheets[0]!;
    expect(sheet.rows[0]).toEqual([name, address, '自动拆分', raw, '甲', '', '', 1]);
  });

  it('分界不明时留空，允许逐行校正并保留来源和原值', () => {
    const raw = ['广东省广州市天河区', '张华', '刘中山路20号', '', '张三德胜门'];
    const plan = columnPlan(raw);
    const sheet = editFields(plan, 'contact', '原文', '', '').sheets[0]!;
    expect(sheet.rows.every((row) => row[0] === '' && row[1] === '' && row[2] === '待核对')).toBe(
      true,
    );
    const updated = correctContact(sheet, 4, ' 张三 ', '德胜门');
    expect(updated.sheets[0]!.rows[4]).toEqual([
      '张三',
      '德胜门',
      '已核对',
      raw[4],
      '甲',
      '',
      '',
      5,
    ]);
    expect(updated.summary).toContain('4 行待核对');
    expect(sheet.rows[4]![2]).toBe('待核对');
    expect(() => correctContact(sheet, 4, '张三', ' ')).toThrow('补全');
  });
});

describe('分类汇总、明细和图表', () => {
  const plan = createSheetBatchPlan([
    {
      sourceLabel: '甲',
      headers: ['分类', '值'],
      rows: [
        ['财务', 2],
        ['技术', '8'],
        ['财务', 4],
        ['技术', 6],
        ['财务', '=SUM(A2)'],
        ['技术', false],
      ],
    },
  ]);
  it('计算平均、极值、中位数和各类占比，按选择处理文本数字并保留追踪明细', () => {
    const output = summarize(plan, '分类', '值', false);
    expect(output.sheets[0]?.rows).toEqual([
      ['财务', 3, 50, 2, 1, 6, 3, 4, 2, 3, 50],
      ['技术', 3, 50, 1, 2, 6, 6, 6, 6, 6, 50],
    ]);
    expect(output.sheets[1]?.rows[3]).toEqual([6, 50, '技术', 6, '甲', '', '', 4]);
    expect(summarize(plan, '分类', '值', true).sheets[0]?.rows[1]).toEqual([
      '技术',
      3,
      50,
      2,
      1,
      14,
      7,
      8,
      6,
      7,
      70,
    ]);
    expect(
      summarize(columnPlan([-1, 1]), '', '原文', false).sheets[0]?.rows[0]?.[10],
    ).toBeUndefined();
  });
  it('图表能按记录数或按合计绘制，饼图拒绝负值和零合计', () => {
    expect(chartPoints(summarize(plan, '分类', '', false).sheets[0]!, '', 'line')).toEqual([
      { label: '财务', value: 3 },
      { label: '技术', value: 3 },
    ]);
    expect(chartPoints(summarize(plan, '分类', '值', true).sheets[0]!, '值', 'bar')[1]).toEqual({
      label: '技术',
      value: 14,
    });
    for (const value of [0, -1])
      expect(() =>
        chartPoints(summarize(columnPlan([value]), '', '原文', false).sheets[0]!, '原文', 'pie'),
      ).toThrow('饼图');
  });
  it('收支抵消后合计为零，明细和分类占比都留空，支持科学计数法数值', () => {
    const output = summarize(columnPlan([0.1, '0.20', -0.3, 1e-8, -1e-8]), '', '原文', true);
    expect(output.summary).toContain('合计为零');
    expect(output.sheets[0]!.rows[0]![5]).toBe(0);
    expect(output.sheets[0]!.rows[0]![10]).toBeUndefined();
    expect(output.sheets[1]!.rows.every((row) => row[1] === undefined)).toBe(true);
    const row = summarize(columnPlan([0.1, 0.2]), '', '原文', false).sheets[0]!.rows[0]!;
    expect(row[5]).toBe(0.3);
    expect(row[6]).toBe(0.15);
    expect(row[9]).toBe(0.15);
  });
  it('用户选择计入数字文本时，提示可能丢失分位的长金额，不把它按近似值汇总', () => {
    const data = columnPlan(['900719925474099.25', 8]);
    expect(() => summarize(data, '', '原文', true)).toThrow('精度');
    expect(summarize(data, '', '原文', false).sheets[0]!.rows[0]![5]).toBe(8);
    expect(() => summarize(columnPlan(['10000000000000000', 1]), '', '原文', true)).toThrow(
      '超出范围',
    );
    const zeroes = columnPlan(['-000.120000000000000000', '+000.12', '0.000']);
    expect(summarize(zeroes, '', '原文', true).sheets[0]!.rows[0]![5]).toBe(0);
  });
});

it('未导入时提供独立公式入口，导入后可直接选择分组和汇总字段', () => {
  const initial = renderToStaticMarkup(createElement(SheetTools, { busy: false }));
  expect(initial).toContain('想算什么');
  expect(initial).toContain('只统计可见行');
  const loaded = renderToStaticMarkup(
    createElement(SheetTools, { busy: false, plan: columnPlan(['甲']) }),
  );
  expect(loaded).toContain('分组字段');
  expect(loaded).toContain('统计哪个字段');
});
