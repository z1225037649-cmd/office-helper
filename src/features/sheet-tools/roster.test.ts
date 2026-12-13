import { read, utils } from '@e965/xlsx';
import { describe, expect, it } from 'vitest';
import { createSheetBatchPlan } from '../sheet-batch/consolidate';
import { compareRosters } from './roster';
import { serializeToolResult } from './workbooks';
import { sheetWorkflowKind } from './workflow';

const settings = { previous: '上月', currentKey: '编号', previousKey: '工号', department: '部门' };
const baseline = {
  sourceLabel: '上月',
  headers: ['工号', '姓名'],
  rows: [
    ['001', '甲'],
    ['999', '离开'],
  ],
};

describe('部门名单汇总和跨期核对', () => {
  it('识别完整的指令，保护否定和多余的操作', () => {
    const request =
      '把这12个部门交来的表格汇总起来，找出重复人员，再和上个月的名单对比，把新增和减少的人员单独列出来，最后按部门统计人数。';
    expect(sheetWorkflowKind(request)).toBe('roster');
    expect(
      sheetWorkflowKind('合并名单，查重，和上期名单比对，列出新增和减少人员，按部门统计人数并导出'),
    ).toBe('roster');
    expect(sheetWorkflowKind('不要' + request)).toBeUndefined();
    expect(sheetWorkflowKind(request + '删除重复行')).toBeUndefined();
    expect(sheetWorkflowKind(request.replace('找出', '删除'))).toBeUndefined();
    expect(sheetWorkflowKind('合并后检查、清洗金额，再按部门汇总并导出')).toBe('workflow');
  });
  it('上期单独参与核对，12 份本期名单按列名对齐，来源、前导零和部门人数可以从 XLSX 回读', () => {
    const current = Array.from({ length: 12 }, (_, i) => ({
      sourceLabel: `第${i + 1}份.csv`,
      headers: ['部门', '编号'],
      rows: [[`部门${i + 1}`, String(i + 1).padStart(3, '0')]],
    }));
    current[2]!.rows.push(['部门3', '003']);
    const output = compareRosters(createSheetBatchPlan([...current, baseline]), settings);
    const workbook = read(serializeToolResult(output), { type: 'array' });
    const rows = (name: string) =>
      utils.sheet_to_json(workbook.Sheets[name]!, { header: 1 }).slice(1);
    expect(workbook.SheetNames).toEqual([
      '部门人数',
      '新增人员',
      '减少人员',
      '重复及待核对',
      '本期合并名单',
    ]);
    expect(rows('部门人数')).toHaveLength(12);
    expect(rows('部门人数')[2]).toEqual(['部门3', 1]);
    expect(rows('新增人员')).toHaveLength(10);
    expect(rows('新增人员')[0]).toEqual(expect.arrayContaining(['002', '第2份.csv']));
    expect(rows('减少人员')).toEqual([expect.arrayContaining(['上期', '999', '离开', '上月'])]);
    expect(rows('重复及待核对')).toHaveLength(2);
    expect(rows('本期合并名单')).toHaveLength(13);
  });
  it('空白、跨部门冲突和对侧重复标识留待复核，数字与文字分别比较', () => {
    const plan = createSheetBatchPlan([
      { ...baseline, rows: [['1'], ['001'], ['001'], [' ']] },
      {
        sourceLabel: '本期',
        headers: ['部门', '编号'],
        rows: [
          ['甲', 1],
          ['甲', '001'],
          ['甲', '002'],
          ['乙', '002'],
          ['甲', ''],
        ],
      },
    ]);
    const { sheets } = compareRosters(plan, settings);
    expect(sheets[0]!.rows).toEqual([['甲', 2]]);
    expect(sheets[1]!.rows).toHaveLength(1);
    expect(sheets[1]!.rows[0]).toContain(1);
    expect(sheets[2]!.rows).toHaveLength(1);
    expect(sheets[2]!.rows[0]).toContain('1');
    expect(sheets[3]!.rows).toHaveLength(7);
    expect(sheets[3]!.rows.filter((row) => String(row[1]).includes('部门冲突'))).toHaveLength(2);
    expect(() => compareRosters(plan, { ...settings, previous: '错误' })).toThrow('指定');
    expect(() => compareRosters(plan, { ...settings, previousKey: '编号' })).toThrow('缺少');
    expect(() => compareRosters(plan, { ...settings, currentKey: '部门' })).toThrow('不同');
  });
});
