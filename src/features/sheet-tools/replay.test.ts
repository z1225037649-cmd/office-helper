import * as XLSX from '@e965/xlsx';
import { DOMParser } from '@xmldom/xmldom';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { parseDelimitedText } from '../sheet-batch/delimited';
import { inspectXlsxWorkbook, readXlsxRange } from '../sheet-batch/xlsx';
import { mapXlsxRangeColumns } from '../sheet-batch/xlsx-mapping';
import {
  batchLibraryKey,
  batchTemplate,
  readBatches,
  replayBatch,
  type SavedBatch,
} from './replay';
import { serializeToolResult } from './workbooks';
import type { WorkflowSettings } from './workflow';

beforeEach(() => vi.stubGlobal('DOMParser', DOMParser));
afterEach(() => vi.unstubAllGlobals());

const settings: WorkflowSettings = {
  key: '编号',
  required: '部门',
  clean: '金额',
  rule: 'amount',
  group: '部门',
  measure: '金额',
  includeText: false,
};
const original = ['工号', '所属单位', '报销额'];
const mapped = ['编号', '部门', '金额'];
const training = [original, ['原始工号', '原始部门', '9,876.54'], ['原始工号2', '原始部门', 23]];
type Table = (string | number)[][];

function workbook(name: string, tables: Record<string, Table>) {
  const book = XLSX.utils.book_new();
  for (const [sheet, rows] of Object.entries(tables)) {
    XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet(rows), sheet);
  }
  const bytes: ArrayBuffer = XLSX.write(book, { type: 'array', bookType: 'xlsx' });
  return new File([bytes], name);
}

async function selection(
  file: File,
  fileId: string,
  sheet = '明细',
  range?: string,
  headers = mapped,
) {
  const bytes = await file.arrayBuffer();
  const usedRange = inspectXlsxWorkbook(bytes, file.name).find(
    ({ name }) => name === sheet,
  )!.usedRange;
  const preview = readXlsxRange(bytes, file.name, sheet, range ?? usedRange);
  return {
    source: mapXlsxRangeColumns(preview, headers),
    layout: { fileId, sourceHeaders: preview.sourceHeaders, usedRange },
  };
}

async function fullSheet() {
  const file = workbook('敏感来源.xlsx', { 明细: training });
  const { source, layout } = await selection(file, '文件选择器标识');
  return batchTemplate('  月度报销  ', [source], [layout], settings);
}

function restore(text: string | null) {
  return readBatches({ getItem: (key) => (key === batchLibraryKey ? text : null) });
}

describe('完整流程的文件和范围复用', () => {
  it('序列化只含配置，复用全表时随新数据行伸缩，回读工作簿核对三列映射和真实来源', async () => {
    const saved = JSON.stringify([await fullSheet()]);
    expect(saved).not.toMatch(/敏感来源|原始工号|原始部门|9,876|文件选择器标识|A1:C3/u);
    const template = restore(saved)[0]!;
    expect(template.name).toBe('月度报销');
    const data = [
      ['001', '研发', '1,200.50'],
      ['002', '财务', 100],
      ['001', '研发', 50],
    ];
    for (const count of [3, 1]) {
      const file = workbook('新报销.xlsx', { 明细: [original, ...data.slice(0, count)] });
      const output = await replayBatch(template, [[file]]);
      expect(output.sheets[1]?.rows).toHaveLength(count);
      expect(output.sheets[1]?.columns.slice(-7, -4)).toEqual(mapped);
      const book = XLSX.read(serializeToolResult(output), { type: 'array' });
      expect(book.Sheets['分类汇总']?.F2.v).toBe(count === 3 ? 1250.5 : 1200.5);
      const rows = XLSX.utils.sheet_to_json<unknown[]>(book.Sheets['合并检查及清洗明细']!, {
        header: 1,
      });
      expect(rows[1]?.slice(-7)).toEqual([
        '001',
        '研发',
        '1,200.50',
        '新报销.xlsx',
        '明细',
        `A1:C${count + 1}`,
        2,
      ]);
      if (count === 3) expect(rows[3]?.[0]).toBe('与合并后第 1 条重复');
    }
  });

  it('手选子区域保留表头位置和终点，排除标题、旁列、尾行', async () => {
    const rows = [
      ['自定义标题'],
      ['序号', ...original, '说明'],
      ['1', '001', '产品', 32, '摘要'],
      ['2', '002', '产品', 10],
    ];
    const { source, layout } = await selection(
      workbook('原.xlsx', { 明细: rows }),
      '一',
      '明细',
      'B2:D3',
    );
    const template = batchTemplate('局部流程', [source], [layout], settings);
    const output = await replayBatch(template, [
      [workbook('新.xlsx', { 明细: [...rows, ['3', '003', '产品', 40]] })],
    ]);
    expect(output.sheets[1]?.rows).toHaveLength(1);
    expect(output.sheets[1]?.rows[0]?.slice(-7)).toEqual([
      '001',
      '产品',
      32,
      '新.xlsx',
      '明细',
      'B2:D3',
      3,
    ]);
  });

  it.each([
    ['少列', ['工号', '所属单位']],
    ['交换列', ['报销额', '所属单位', '工号']],
    ['改名', ['工号', '单位', '报销额']],
    ['新增列', [...original, '未知']],
  ] as const)('同组中只有一份文件%s也阻止整个合并', async (_, fields) => {
    const template = await fullSheet();
    const good = workbook('甲.xlsx', { 明细: training });
    const changed = workbook('乙.xlsx', { 明细: [[...fields], fields.map(() => '值')] });
    await expect(replayBatch(template, [[good, changed]])).rejects.toThrow(
      /乙.xlsx.*表头或列顺序/u,
    );
    expect((await replayBatch(template, [[good]])).sheets[1]?.rows).toHaveLength(2);
  });

  it('同结构工作簿共享选择器，按选择顺序追加，重复来源、空组或多余分组均阻止执行', async () => {
    const a = await selection(workbook('东.xlsx', { 明细: training }), 'east');
    const b = await selection(workbook('南.xlsx', { 明细: [original, ['003', '南', 0]] }), 'south');
    const template = batchTemplate(
      '部门合并',
      [a.source, b.source],
      [a.layout, b.layout],
      settings,
    );
    expect(template.groups).toHaveLength(1);
    const files = ['丙', '甲', '乙'].map((name) =>
      workbook(`${name}.xlsx`, { 明细: [original, [name, '研发', 1]] }),
    );
    expect((await replayBatch(template, [files])).sheets[1]?.rows.map((row) => row.at(-7))).toEqual(
      ['丙', '甲', '乙'],
    );
    await expect(replayBatch(template, [[files[0]!, files[0]!]])).rejects.toThrow('重复');
    await expect(replayBatch(template, [[]])).rejects.toThrow('每组');
    await expect(replayBatch(template, [files, files])).rejects.toThrow('每组');
    await expect(
      replayBatch(template, [[workbook('新.xlsx', { 其他: training })]]),
    ).rejects.toThrow('缺少有效工作表');
  });

  it('A 第一表、B、A 第二表仅选两个文件，保持首次出现的原顺序和换文件后的数据', async () => {
    const file = workbook('A.xlsx', { 一: training, 二: training });
    const first = await selection(file, 'A', '一');
    const middle = await selection(workbook('B.xlsx', { 明细: training }), 'B');
    const last = await selection(file, 'A', '二');
    const inputs = [first, middle, last];
    const saved = batchTemplate(
      '交错顺序',
      inputs.map((input) => input.source),
      inputs.map((input) => input.layout),
      settings,
    );
    const template = restore(JSON.stringify([saved]))[0]!;
    expect(template.groups.map((group) => group.map((rule) => rule.sheet))).toEqual([
      ['一', '二'],
      ['明细'],
    ]);
    const newA = workbook('新甲.xlsx', {
      二: [original, ['重复号', '第三', 3]],
      一: [original, ['1', '第一', 1]],
    });
    const newB = workbook('新乙.xlsx', { 明细: [original, ['重复号', '第二', 2]] });
    const rows = (await replayBatch(template, [[newA], [newB]])).sheets[1]!.rows;
    expect(rows.map((row) => row.at(-6))).toEqual(['第一', '第二', '第三']);
    expect(rows[2]?.[0]).toBe('与合并后第 2 条重复');
    await expect(replayBatch(template, [[newB], [newA]])).rejects.toThrow('缺少有效工作表');
  });

  it('同表头的不同映射各自保留，换文件时用已保存的映射重建列', async () => {
    const first = await selection(workbook('甲.xlsx', { 明细: training }), 'a');
    const second = await selection(
      workbook('乙.xlsx', { 明细: training }),
      'b',
      '明细',
      undefined,
      ['部门', '编号', '金额'],
    );
    const template = batchTemplate(
      '不同映射',
      [first.source, second.source],
      [first.layout, second.layout],
      settings,
    );
    expect(template.groups).toHaveLength(2);
    const a = workbook('新甲.xlsx', { 明细: [original, ['原号', '杭州', 200]] });
    const b = workbook('新乙.xlsx', { 明细: [original, ['深圳', '原号', 250]] });
    const result = await replayBatch(template, [[a], [b]]);
    expect(result.sheets[1]?.rows[1]?.slice(-7, -4)).toEqual(['原号', '深圳', 250]);
    expect(result.sheets[1]?.rows[1]?.[0]).toBe('与合并后第 1 条重复');
  });
});

describe('复用名单与本机存储', () => {
  it('表头完全相同的名单保留上期角色，本期可多选 CSV / TSV，旧文件名与人员不会写入', async () => {
    const original = ['本期东.csv', '本期南.csv', '上期.csv'].map((name) =>
      parseDelimitedText('编号,部门\n保密,旧部门', name),
    );
    const roster = {
      previous: '上期.csv',
      currentKey: '编号',
      previousKey: '编号',
      department: '部门',
    };
    const template = batchTemplate(
      '人员对比',
      original,
      original.map(({ headers }, i) => ({ fileId: String(i), sourceHeaders: headers })),
      roster,
    );
    expect(JSON.stringify(template)).not.toMatch(/上期\.csv|本期东|保密|旧部门/u);
    expect(template.groups.map((group) => group[0]?.previous)).toEqual([false, true]);
    const files = [
      new File(['编号,部门\n001,研发'], '新甲.csv'),
      new File(['编号\t部门\n002\t销售'], '新乙.tsv'),
    ];
    const previous = new File(['编号,部门\n001,研发\n003,审计'], '比较期.csv');
    const output = await replayBatch(template, [files, [previous]]);
    expect(output.summary).toMatch(/上期“比较期.csv”共 2 行.*新增 1 人，减少 1 人/u);
    expect(output.sheets[0]?.rows).toEqual([
      ['研发', 1],
      ['销售', 1],
    ]);
    expect(output.sheets[1]?.rows[0]).toContain('002');
    expect(output.sheets[2]?.rows[0]).toContain('003');
    await expect(replayBatch(template, [files, files])).rejects.toThrow('一份上期名单');
    await expect(
      replayBatch(template, [files, [new File(['部门,编号\n研发,001'], '上期.csv')]]),
    ).rejects.toThrow('列顺序');
  });

  it('同一工作簿内的上期名单按表名定位，支持本期与上期不同标识', async () => {
    const file = workbook('旧原件.xlsx', { 当前: training, 基准: [['原编号'], ['201']] });
    const a = await selection(file, '同一个文件', '基准', undefined, ['上期工号']);
    const b = await selection(file, '同一个文件', '当前');
    const template = batchTemplate('两张名单', [a.source, b.source], [a.layout, b.layout], {
      previous: a.source.sourceLabel,
      currentKey: '编号',
      previousKey: '上期工号',
      department: '部门',
    });
    const next = workbook('新原件.xlsx', {
      当前: [original, ['001', '甲', 1], ['002', '乙', 2]],
      基准: [['原编号'], ['001'], ['003']],
    });
    expect(template.groups).toHaveLength(1);
    const output = await replayBatch(template, [[next]]);
    expect(output.summary).toContain('上期“新原件.xlsx · 基准!A1:A3”');
    expect(output.summary).toContain('新增 1 人，减少 1 人');
    await expect(replayBatch(template, [[next, file]])).rejects.toThrow('一份上期名单');
  });

  it('空库可正常使用，JSON 截断、损坏、重复名称或存储不可用均给出中文提示', async () => {
    expect(restore(null)).toEqual([]);
    const template = await fullSheet();
    for (const text of ['{', '[null]', '{}', JSON.stringify([template, template])]) {
      expect(() => restore(text)).toThrow('本机保存的表格流程无法读取');
    }
    expect(() =>
      readBatches({
        getItem: () => {
          throw new Error('storage unavailable');
        },
      }),
    ).toThrow('浏览器存储');
  });

  it('拒绝无效字段、映射、处理规则、顺序和上期身份，避免错误流程进入回放', async () => {
    const template = await fullSheet();
    const damaged = [
      { operation: { kind: 'workflow', settings: { ...settings, rule: 'invalid' } } },
      { operation: { kind: 'workflow', settings: { ...settings, key: '不存在' } } },
      {
        operation: {
          kind: 'roster',
          settings: { currentKey: '编号', previousKey: '编号', department: '部门' },
        },
      },
      ...[
        { mapped: ['编号', '编号', '金额'] },
        { mapped: ['编号'] },
        { previous: true },
        { order: 2 },
        { range: '无效' },
      ].map((change) => ({ groups: [[{ ...template.groups[0]![0]!, ...change }]] })),
    ];
    for (const change of damaged) {
      const invalid = { ...template, ...change } as SavedBatch;
      expect(() => restore(JSON.stringify([invalid]))).toThrow('无法读取');
      await expect(replayBatch(invalid, [[]])).rejects.toThrow('无法读取');
    }
  });
});
