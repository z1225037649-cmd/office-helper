import * as XLSX from '@e965/xlsx';
import JSZip from 'jszip';
import { DOMParser } from '@xmldom/xmldom';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createSheetBatchPlan } from '../sheet-batch/consolidate';
import { readXlsxRange } from '../sheet-batch/xlsx';
import { generateFormula, inspectFormula, parseArea } from './formulas';
import { splitSheets } from './tables';
import {
  auditFormulas,
  readInspectionBook,
  serializeSplitArchive,
  serializeToolResult,
  visibleStatistics,
} from './workbooks';

beforeEach(() => vi.stubGlobal('DOMParser', DOMParser));
afterEach(() => vi.unstubAllGlobals());

function sampleBook() {
  const workbook = XLSX.utils.book_new();
  const sheet = XLSX.utils.aoa_to_sheet([
    ['金额', '合计'],
    [2, 1],
    [4, 1],
    [8, 1],
    [10, 1],
    ['20', 1],
    [4, 100],
    [2],
    [3, 1],
    [3, 1],
  ]);
  for (let r = 2; r <= 5; r++) sheet[`B${r}`] = { t: 'n', f: `A${r}*$A$2`, v: 9 };
  sheet.B6 = { t: 'n', f: 'A5*$A$2', v: 9 };
  sheet.B9 = { t: 'e', f: '#REF!+2', v: 23 };
  sheet.B10 = { t: 'n', f: "'丢失的页'!A1", v: 10 };
  sheet.A8 = { t: 'n', f: 'A2*8', v: 16 };
  sheet['!rows'] = [{}, {}, { hidden: true }, {}, { hidden: true }];
  XLSX.utils.book_append_sheet(workbook, sheet, '原表');
  return readInspectionBook('明细.xlsx', XLSX.write(workbook, { type: 'array', bookType: 'xlsx' }));
}

describe('常用公式生成', () => {
  it.each([
    ['求和 B2:B20', '=SUM(B2:B20)'],
    ['请帮我计算 B2 到 B20 的平均值', '=AVERAGE(B2:B20)'],
    ['可见行求和 $b$1:b9', '=SUBTOTAL(109,$B$1:B9)'],
    ['A2 的空白计数', '=COUNTBLANK(A2)'],
    ['中位数 b2：d7', '=MEDIAN(B2:D7)'],
    ['A3占$C$3的比例', '=A3/$C$3'],
    ['B2 乘以 C2', '=B2*C2'],
    ['统计 B2:B20 大于等于 80 的人数', '=COUNTIF(B2:B20,">=80")'],
    ['A2 到 A20 非空的个数', '=COUNTIF(A2:A20,"<>")'],
    ['条件统计 A2:A20 为空', '=COUNTIF(A2:A20,"")'],
    ['统计B2:B20>=$D$4', '=COUNTIF(B2:B20,">="&$D$4)'],
    ['条件计数 B3:B6 包含“A *?~且B”', '=COUNTIF(B3:B6,"*A ~*~?~~且B*")'],
    ['统计 A1:A20是“技术部”并且B1:B20≠0 的数量', '=COUNTIFS(A1:A20,"=技术部",B1:B20,"<>0")'],
    ['条件求和 A2:A6=技术部，B2:B6', '=SUMIF(A2:A6,"=技术部",B2:B6)'],
    ['条件求和 B2:B20 > 0', '=SUMIF(B2:B20,">0")'],
    [
      '当 A2:A20 为“财务部”且 B2:B20 大于 0 时，求和 C2:C20',
      '=SUMIFS(C2:C20,A2:A20,"=财务部",B2:B20,">0")',
    ],
    [
      '在 名单!B2:B20 中查找 A2，返回 名单!D2:D20',
      "=INDEX('名单'!D2:D20,MATCH(A2,'名单'!B2:B20,0))",
    ],
    ['查找 $A2 在 d2:d40 中对应的 B2:B40', '=INDEX(B2:B40,MATCH($A2,D2:D40,0))'],
    [
      "查找匹配 A2，'人事 名单'!B2:B20，'人事 名单'!$D$2:$D$20",
      "=INDEX('人事 名单'!$D$2:$D$20,MATCH(A2,'人事 名单'!B2:B20,0))",
    ],
    [
      "在 'O''Brien'!$B$2:$B$20 中查找 A2，返回 C2:C20",
      "=INDEX(C2:C20,MATCH(A2,'O''Brien'!$B$2:$B$20,0))",
    ],
  ])('支持完整输入 %s', (input, formula) => expect(generateFormula(input)).toBe(formula));
  it.each([
    '不要合计A1:A2',
    '合计A1:A2并写回',
    '最大值A0',
    '求和 XFE2:XFE6',
    '合计A2:B1',
    '合计A1:A2)+SUM(D4',
    '合计A1:A1048577',
    '条件求和 A2:A5=技术部，B2:B6',
    '条件计数 A2:A20=1，B2:B20',
    '统计 A2:A10>=80 且 B2:B9=1',
    '统计A2:A20大于',
    '统计A2:A20为财务部并删除其余行',
    '条件计数A2:A20>0)+SUM(C2:C20',
    '查找 A2 在 B2:C10 中对应的 C2:C10',
    '查找 A2 在 B2:B10 中对应的 C2:C11',
    '查找 A2 在 B2:B10 中对应的 XFE2:XFE10',
    "在 '[外部.xlsx]表'!A1:A20 中查找 B1，返回 C1:C20",
    '不要在 名单!B2:B20 中查找 A2，返回 名单!D2:D20',
  ])('阻止无效范围或额外操作 %s', (input) => expect(() => generateFormula(input)).toThrow());
  it('区分绝对地址、工作表名、函数名和文字', () => {
    const inspected = inspectFormula(
      'IF(A4="A5#REF!",LOG10($B$5),\'原表\'!$C4)',
      4,
      new Set(['原表']),
    );
    expect(inspected.pattern).toBe('IF(A[0]="A5#REF!",LOG10($B$5),\'原表\'!$C[0])');
    expect(inspected.problems).toEqual([]);
    expect(parseArea('$XFD$1048576')).toEqual({
      s: { r: 1048575, c: 16383 },
      e: { r: 1048575, c: 16383 },
    });
  });
  it('识别未加引号的外部引用，包括与本地同名的工作表和 Excel 保存的工作簿序号', () => {
    const names = new Set(['原表', 'sheet1']);
    for (const source of ['[财务.xlsx]原表', '[1]Sheet1', "'[上期 1.xlsx]原表'"]) {
      const check = inspectFormula(`${source}!A4`, 4, names);
      expect(check.problems).toEqual(['引用外部工作簿，请核对']);
      expect(check.pattern).toBe(`${source}!A[0]`);
    }
    expect(inspectFormula('IF(A4="[1]Sheet1!A4",原表!A4,0)', 4, names).problems).toEqual([]);
  });
});

describe('XLSX 只读检查和独立导出', () => {
  it('按公式元数据定位相对引用偏移、缺式、常量和失效引用，结果中的原始公式以文字保存', () => {
    const audit = auditFormulas(sampleBook(), '原表', 'B2:B10');
    const rows = audit.sheets[0]!.rows;
    expect(rows[0]).toEqual(['B2', '未发现异常', '=A2*$A$2', '明细.xlsx', '原表', 'B2:B10']);
    expect(rows[4]?.[1]).toContain('相对引用');
    expect(rows[5]?.[1]).toContain('固定值');
    expect(rows[6]?.[1]).toContain('缺少公式');
    expect(rows[7]?.[1]).toContain('#REF!');
    expect(rows[7]?.[1]).toContain('Excel 错误值');
    expect(rows[8]?.[1]).toContain('找不到工作表');
    const workbook = XLSX.read(serializeToolResult(audit), { type: 'array' });
    expect(workbook.Sheets['公式检查']?.C2.v).toBe('=A2*$A$2');
    expect(workbook.Sheets['公式检查']?.C2.f).toBeUndefined();
  });

  it('只统计可见行，跳过公式缓存和文本数字，保留隐藏间隙后的原始行号', () => {
    const book = sampleBook();
    const output = visibleStatistics(book, '原表', 'A2:A8', false);
    expect(output.sheets[0]?.rows[0]?.slice(0, 6)).toEqual(['全部', 5, 100, 3, 2, 14]);
    expect(output.sheets[1]?.rows.map((row) => row.at(-1))).toEqual([2, 4, 6, 7, 8]);
    expect(output.sheets[1]?.rows[4]?.[2]).toBe('=A2*8');
    expect(visibleStatistics(book, '原表', 'A2:A8', true).sheets[0]?.rows[0]?.[5]).toBe(34);
    expect(() => visibleStatistics(book, '原表', 'B9', false)).toThrow('Excel 错误值');
    expect(() => visibleStatistics(book, '原表', 'A3', false)).toThrow('没有可见行');
  });

  it('回读 XLSX 时拒绝隐藏列，收支相抵后导出的合计为零且数值占比留空', () => {
    const workbook = XLSX.utils.book_new();
    const sheet = XLSX.utils.aoa_to_sheet([
      ['金额', '隐藏'],
      [0.1, 8],
      ['0.20', 9],
      [-0.3, 10],
    ]);
    sheet['!cols'] = [{}, { hidden: true }];
    XLSX.utils.book_append_sheet(workbook, sheet, '明细');
    const book = readInspectionBook(
      '金额.xlsx',
      XLSX.write(workbook, { type: 'array', bookType: 'xlsx', cellStyles: true }),
    );
    expect(() => visibleStatistics(book, '明细', 'B2:B4', true)).toThrow('已隐藏');
    const output = visibleStatistics(book, '明细', 'A2:A4', true);
    const saved = XLSX.read(serializeToolResult(output), { type: 'array' });
    expect(saved.Sheets['分类汇总']?.F2.v).toBe(0);
    expect(saved.Sheets['分类汇总']?.K2?.v).toBeUndefined();
    for (const address of ['B2', 'B3', 'B4'])
      expect(saved.Sheets['统计明细']?.[address]?.v).toBeUndefined();
  });

  it('拒绝错误文件、错误工作表、超范围、跨列和超限请求', () => {
    const book = sampleBook();
    expect(() => readInspectionBook('错误.xlsx', new Uint8Array([1, 2]).buffer)).toThrow('有效');
    expect(() => readInspectionBook('过大.xlsx', new ArrayBuffer(10485761))).toThrow('10 MB');
    expect(() => auditFormulas(book, '无', 'A2:A5')).toThrow('工作表');
    expect(() => auditFormulas(book, '原表', 'C2:C5')).toThrow('交集');
    expect(() => auditFormulas(book, '原表', 'A2:B5')).toThrow('一列');
    expect(() => auditFormulas(book, '原表', 'A2:A100002')).toThrow('上限');
  });

  it('拆表写入真实命名的多 Sheet 工作簿，保留日期毫秒、前导零、布尔值和公式样文本', () => {
    const timestamp = new Date('2024-02-29T12:34:56.123Z');
    const plan = createSheetBatchPlan([
      {
        sourceLabel: '明细表',
        headers: ['地区', '编号', '日期', '标记'],
        rows: [
          ['华东', '001', timestamp, false],
          ['华/南', '=A2', 42, true],
        ],
      },
    ]);
    const bytes = serializeToolResult(splitSheets(plan, '地区'));
    const workbook = XLSX.read(bytes, { type: 'array', cellFormula: true });
    expect(workbook.SheetNames).toEqual(['华东', '华_南']);
    expect(workbook.Sheets['华_南']?.B2.f).toBeUndefined();
    expect(readXlsxRange(bytes, '结果.xlsx', '华东', 'A1:H2').rows[0]).toEqual([
      '华东',
      '001',
      timestamp,
      false,
      '明细表',
      '',
      '',
      1,
    ]);
    expect(readXlsxRange(bytes, '结果.xlsx', '华_南', 'A1:H2').rows[0]).toEqual([
      '华/南',
      '=A2',
      42,
      true,
      '明细表',
      '',
      '',
      2,
    ]);
  });

  it('按预览结果将每组写入独立 XLSX，ZIP 文件名兼容 Windows 并消除重名', async () => {
    const date = new Date('2025-08-15T09:43:21.987Z');
    const source = createSheetBatchPlan([
      {
        sourceLabel: '上报表.xlsx',
        headers: ['地区', '编号', '时间', '启用'],
        rows: [
          ['华<东', '001', date, false],
          ['华>东', '=1+2', date, true],
          ['华<东', '003', date, true],
          ['CON', '004', date, false],
          ['../A', '005', date, true],
        ],
      },
    ]);
    const output = splitSheets(source, '地区');
    const zip = await JSZip.loadAsync(await serializeSplitArchive(output), { checkCRC32: true });
    const names = Object.keys(zip.files);
    expect(names).toEqual(['华_东.xlsx', '华_东 (2).xlsx', '_CON.xlsx', '.._A.xlsx']);
    for (const [index, name] of names.entries()) {
      const bytes = await zip.file(name)!.async('arraybuffer');
      const expected = output.sheets[index]!;
      const book = XLSX.read(bytes, { type: 'array' });
      expect(book.SheetNames).toEqual([expected.name]);
      expect(book.Sheets[expected.name]?.B2.f).toBeUndefined();
      const result = readXlsxRange(bytes, name, expected.name, `A1:H${expected.rows.length + 1}`);
      expect(result.rows).toEqual(expected.rows);
      expect(result.sourceHeaders).toEqual(expected.columns);
    }
  });
});
