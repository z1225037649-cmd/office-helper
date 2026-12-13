import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it } from 'vitest';
import * as XLSX from '@e965/xlsx';
import { SheetTools } from '../../ui/SheetTools';
import { createSheetBatchPlan } from '../sheet-batch/consolidate';
import type { SheetBatchSource } from '../sheet-batch/types';
import { serializeToolResult } from './workbooks';
import {
  initialWorkflowSettings,
  parseSheetWorkflow,
  previewWorkflow,
  restoreWorkflow,
  serializeWorkflow,
  type WorkflowSettings,
} from './workflow';

const sources: SheetBatchSource[] = [
  {
    sourceLabel: '甲表',
    headers: ['编号', '部门', '金额'],
    rows: [
      ['甲1', '研发', '￥1,000.5'],
      ['甲2', '财务', '7'],
    ],
    provenance: {
      sourceFile: '本月.csv.xlsx',
      sheetName: '业务',
      selectedRange: 'C5:E7',
      firstDataRow: 6,
    },
  },
  {
    sourceLabel: '乙表',
    headers: ['部门', '编号', '金额'],
    rows: [
      ['研发', '甲1', '１２０'],
      ['', null, '=SUM(A2)'],
    ],
  },
];
const plan = createSheetBatchPlan(sources);
const settings: WorkflowSettings = {
  key: '编号',
  required: '部门',
  clean: '金额',
  rule: 'amount',
  group: '部门',
  measure: '金额',
  includeText: false,
};

describe('多步流程入口', () => {
  it.each([
    ['合并→检查（查重漏填）→清洗→按字段汇总→导出', '', '字段', ''],
    ['先合并，查重和漏填，清洗，再按类别汇总，最后导出', '', '类别', ''],
    [
      '请帮我合并这些表格，检查重复与漏填，清洗金额，再按部门汇总金额并导出',
      '金额',
      '部门',
      '金额',
    ],
    ['合并后检查、清洗金额，再按部门汇总并导出', '金额', '部门', ''],
    ['合并查重清洗汇总导出', '', '', ''],
  ])('解析 %s，只提示输入中指定的字段', (request, clean, group, measure) => {
    expect(parseSheetWorkflow(request)).toEqual({ clean, group, measure });
  });
  it.each([
    '不要合并查重清洗汇总导出',
    '合并→清洗→检查→汇总→导出',
    '合并后删除重复项再清洗按部门汇总导出',
    '合并检查清洗汇总导出并写回',
    '检查清洗按部门汇总导出',
    '合并查重清洗汇总',
    '合并检查清洗金额后跳过汇总导出',
  ])('跳过不完整、否定或额外操作 %s', (request) => {
    expect(parseSheetWorkflow(request)).toBeUndefined();
  });
  it('原句打开流程并预填存在的字段，仍需手选判重和必填字段并预览', () => {
    const workflow = '合并后检查、清洗金额，再按部门汇总总额并导出';
    expect(initialWorkflowSettings(workflow, plan.columns)).toEqual({
      ...settings,
      key: '',
      required: '',
      measure: '',
    });
    const html = renderToStaticMarkup(
      createElement(SheetTools, { busy: false, workflow, plan, sources }),
    );
    expect(html).toContain('open=""');
    expect(html).toContain('判重字段');
    expect(html).toContain('复用上次保存的流程参数');
    expect(html).not.toContain('确认流程并下载');
  });
});

describe('多步预览和参数复用', () => {
  it('跨来源查重漏填，按清洗后的金额汇总并保留两张表和原始行、原文', () => {
    const output = previewWorkflow(plan, settings);
    expect(output.summary).toContain('重复 1 行，跳过空键 1 行，漏填 1 行');
    expect(output.sheets[0]?.rows[0]?.slice(0, 6)).toEqual(['研发', 2, 50, 2, 0, 1120.5]);
    expect(output.sheets[1]?.rows[0]?.slice(-7)).toEqual([
      '甲1',
      '研发',
      '￥1,000.5',
      '本月.csv.xlsx',
      '业务',
      'C5:E7',
      6,
    ]);
    expect(output.sheets[1]?.rows[2]?.[0]).toContain('第 1 条重复');
    expect(output.sheets[1]?.rows[3]?.slice(0, 3)).toEqual(['空白，跳过判重', '漏填', undefined]);
    expect(plan.rows[0]?.values[2]).toBe('￥1,000.5');
    const book = XLSX.read(serializeToolResult(output), { type: 'array' });
    expect(book.SheetNames).toEqual(['分类汇总', '合并检查及清洗明细']);
    expect(book.Sheets['分类汇总']?.F2.v).toBe(1120.5);
    expect(book.Sheets['合并检查及清洗明细']?.I5).toMatchObject({ t: 's', v: '=SUM(A2)' });
  });

  it('按清洗后的值分组，完整标记 200 条以后的重复与漏填，保留原始类型差异', () => {
    const data = createSheetBatchPlan([
      {
        sourceLabel: '甲',
        headers: ['编号', '部门', '金额'],
        rows: [...Array.from({ length: 240 }, () => [1, ' 财务 ', null]), ['1', '财务', null]],
      },
    ]);
    const output = previewWorkflow(data, {
      ...settings,
      required: '金额',
      rule: 'trim',
      clean: '部门',
      measure: '',
    });
    expect(output.sheets[0]?.rows).toEqual([['财务', 241, 100]]);
    expect(output.sheets[1]?.rows[239]?.slice(0, 2)).toEqual(['与合并后第 1 条重复', '漏填']);
    expect(output.sheets[1]?.rows[240]?.[0]).toBe('首次出现');
  });

  it('只保存参数与结构，换数据可明确复用，换字段、映射、工作表范围或损坏的配置不得套用', () => {
    const saved = serializeWorkflow(plan, sources, settings);
    expect(saved).not.toMatch(/甲1|乙表|本月|￥1,000|研发|SUM/u);
    const changed = [{ ...sources[0]!, rows: [['新', '值', '100']] }, sources[1]!];
    expect(restoreWorkflow(createSheetBatchPlan(changed), changed, saved)).toEqual(settings);
    for (const source of [
      { ...sources[0]!, headers: ['编号', '分部', '金额'] },
      { ...sources[0]!, provenance: { ...sources[0]!.provenance!, selectedRange: 'A1:C9' } },
      { ...sources[0]!, provenance: { ...sources[0]!.provenance!, sheetName: '其他' } },
    ]) {
      const next = [source, sources[1]!];
      expect(() => restoreWorkflow(createSheetBatchPlan(next), next, saved)).toThrow('范围或表头');
    }
    expect(() => restoreWorkflow(plan, sources, '损坏')).toThrow('无法读取');
    expect(() => restoreWorkflow(plan, sources, saved.replace('"amount"', '"__proto__"'))).toThrow(
      '流程规则',
    );
    expect(() => previewWorkflow(plan, { ...settings, group: '未知' })).toThrow('有效');
  });
});
