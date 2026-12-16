import { describe, expect, it } from 'vitest';
import {
  previewSheetCleaning,
  serializeSheetCleaningChangeLog,
  serializeSheetCleaningCsv,
} from './cleaning';
import { createSheetBatchPlan } from './consolidate';
import {
  detectDelimiter,
  formulaLikeTextCells,
  parseDelimitedFile,
  parseDelimitedText,
  serializeSheetBatchCsv,
} from './delimited';
import { createSheetBatchExportTable } from './provenance';
import { analyzeSheetBatchRecords } from './records';

describe('CSV / TSV 批量导入与导出', () => {
  it('自动识别逗号和制表符，保留字符串、空字段与行顺序', () => {
    expect(parseDelimitedText('姓名,电话\r\n张三,123\r\n李四,', '名单.csv')).toEqual({
      sourceLabel: '名单.csv',
      headers: ['姓名', '电话'],
      rows: [
        ['张三', '123'],
        ['李四', ''],
      ],
      provenance: { sourceFile: '名单.csv' },
    });
    expect(detectDelimiter('名字\t备注\n张三\t已确认', '来源.txt')).toBe('\t');
    expect(parseDelimitedText('Name\tMemo\nAda\tpaid', '支出.tsv')).toMatchObject({
      rows: [['Ada', 'paid']],
      provenance: { sourceFile: '支出.tsv' },
    });
  });

  it('读取转义引号、字段分隔符和带换行的引用字段', () => {
    expect(
      parseDelimitedText('Name,Note\r\nAda,"paid, pending"\r\nLin,"said ""yes""\nnext"', 'x.csv'),
    ).toEqual({
      sourceLabel: 'x.csv',
      headers: ['Name', 'Note'],
      rows: [
        ['Ada', 'paid, pending'],
        ['Lin', 'said "yes"\nnext'],
      ],
      provenance: { sourceFile: 'x.csv' },
    });
  });

  it.each([
    { fileName: '原始,名单.csv', alias: '原始,名单 (2).csv', delimiter: ',' },
    { fileName: '入库 表格.tsv', alias: '入库 表格 (2).tsv', delimiter: '\t' },
  ])(
    '拒绝 $fileName 的同名来源并保留原批次，移除后允许重新加入',
    ({ fileName, alias, delimiter }) => {
      const original = parseDelimitedFile(
        new TextEncoder().encode(`Name${delimiter}Note\n Ada ${delimiter} first `).buffer,
        fileName,
      );
      const sources = [original, parseDelimitedText('Name,Note\nBob,ok', 'remaining.csv')];
      const plan = createSheetBatchPlan(sources);
      const preview = previewSheetCleaning(plan, ['trim-text-whitespace']);
      const before = structuredClone({ sources, plan, preview });
      const exported = createSheetBatchExportTable(plan);
      const replacement = {
        ...parseDelimitedFile(
          new TextEncoder().encode(`Name${delimiter}Note\nCara${delimiter}new`).buffer,
          fileName,
        ),
        sourceLabel: alias,
      };

      expect(original.provenance).toEqual({ sourceFile: fileName });
      expect(preview.changes).toHaveLength(2);
      expect(() => createSheetBatchPlan([...sources, replacement])).toThrow(
        '实际文件名、工作表和范围相同',
      );
      expect({ sources, plan, preview }).toEqual(before);
      expect(createSheetBatchPlan(sources)).toEqual(before.plan);
      expect(createSheetBatchExportTable(plan)).toEqual(exported);
      expect(previewSheetCleaning(plan, ['trim-text-whitespace'])).toEqual(before.preview);

      const remaining = sources.filter((source) => source !== original);
      expect(createSheetBatchExportTable(createSheetBatchPlan(remaining)).rows).toEqual([
        ['Bob', 'ok', 'remaining.csv', '', '', 1],
      ]);
      const readdedPlan = createSheetBatchPlan([...remaining, replacement]);
      expect(readdedPlan.sources.map(({ sourceLabel }) => sourceLabel)).toEqual([
        'remaining.csv',
        alias,
      ]);
      expect(createSheetBatchExportTable(readdedPlan).rows).toEqual([
        ['Bob', 'ok', 'remaining.csv', '', '', 1],
        ['Cara', 'new', fileName, '', '', 1],
      ]);
      expect(sources).toEqual(before.sources);
    },
  );

  it('合并、清洗、变更日志和判重报告保留真实文件名及带换行字段的逻辑记录号', () => {
    const csvFile = '原始,名单.csv';
    const tsvFile = '入库 表格.tsv';
    const sources = [
      {
        ...parseDelimitedText(
          'Name,Note\r\n Ada ," first\ncontinued "\r\n,\r\nAda, last ',
          csvFile,
        ),
        sourceLabel: '原始,名单 (2).csv',
      },
      {
        ...parseDelimitedFile(
          new TextEncoder().encode('\uFEFFName\tNote\r\nAda\t pending \r\nBob\t ok ').buffer,
          tsvFile,
        ),
        sourceLabel: '入库 表格 (2).tsv',
      },
    ];
    const before = structuredClone(sources);
    const plan = createSheetBatchPlan(sources);
    const exported = createSheetBatchExportTable(plan);

    expect(exported.columns).toEqual([
      'Name',
      'Note',
      '来源文件',
      '来源工作表',
      '来源范围',
      '原始记录号',
    ]);
    expect(exported.rows).toEqual([
      [' Ada ', ' first\ncontinued ', csvFile, '', '', 1],
      ['', '', csvFile, '', '', 2],
      ['Ada', ' last ', csvFile, '', '', 3],
      ['Ada', ' pending ', tsvFile, '', '', 1],
      ['Bob', ' ok ', tsvFile, '', '', 2],
    ]);

    const preview = previewSheetCleaning(plan, ['trim-text-whitespace']);
    expect(
      parseDelimitedText(serializeSheetCleaningCsv(plan, preview), 'cleaned.csv').rows,
    ).toEqual([
      ['Ada', 'first\ncontinued', csvFile, '', '', '1'],
      ['', '', csvFile, '', '', '2'],
      ['Ada', 'last', csvFile, '', '', '3'],
      ['Ada', 'pending', tsvFile, '', '', '1'],
      ['Bob', 'ok', tsvFile, '', '', '2'],
    ]);
    expect(
      parseDelimitedText(serializeSheetCleaningChangeLog(preview), 'changes.csv').rows,
    ).toEqual([
      [csvFile, '', '', '1', 'Name', ' Ada ', 'Ada', '去除文本首尾空格'],
      [csvFile, '', '', '1', 'Note', ' first\ncontinued ', 'first\ncontinued', '去除文本首尾空格'],
      [csvFile, '', '', '3', 'Note', ' last ', 'last', '去除文本首尾空格'],
      [tsvFile, '', '', '1', 'Note', ' pending ', 'pending', '去除文本首尾空格'],
      [tsvFile, '', '', '2', 'Note', ' ok ', 'ok', '去除文本首尾空格'],
    ]);

    const report = analyzeSheetBatchRecords(plan, {
      keyColumns: [0],
      requiredColumns: [],
      trimWhitespace: true,
      ignoreCase: false,
      hasHeader: true,
    });
    expect(report.findings.map(({ sourceLocation }) => sourceLocation)).toEqual([
      `${csvFile} · 原始逻辑记录 3 · 批次来源「原始,名单 (2).csv」`,
      `${tsvFile} · 原始逻辑记录 1 · 批次来源「入库 表格 (2).tsv」`,
    ]);
    expect(sources).toEqual(before);
    expect(createSheetBatchExportTable(plan)).toEqual(exported);
  });

  it('兼容 UTF-8 BOM、UTF-16 和无 BOM 的 GB18030 文本', () => {
    const encoded = new TextEncoder().encode('\uFEFF姓名,金额\n张三,12');
    expect(parseDelimitedFile(encoded.buffer, '中文.csv').rows[0]).toEqual(['张三', '12']);

    const utf16 = new Uint8Array([0xff, 0xfe, 0x4d, 0x00, 0x2c, 0x00, 0x31, 0x00]);
    expect(parseDelimitedFile(utf16.buffer, 'wide.csv').headers).toEqual(['M', '1']);

    const utf16be = new Uint8Array([0xfe, 0xff, 0x00, 0x41, 0x00, 0x2c, 0x00, 0x31]);
    expect(parseDelimitedFile(utf16be.buffer, 'wide-be.csv')).toMatchObject({
      headers: ['A', '1'],
      rows: [],
    });

    const gb = Uint8Array.from([0xd5, 0xc5, 0xc8, 0xfd, 0x2c, 0x31]);
    expect(parseDelimitedFile(gb.buffer, 'legacy.csv').headers[0]).toBe('张三');
  });

  it('拒绝未闭合、错位引号和多余列，并让批次合并器接收的表结构无歧义', () => {
    for (const text of ['A,B\n"bad,1', 'A,B\na"b,c', 'A,B\n"a"x,b'])
      expect(() => parseDelimitedText(text, 'bad.csv')).toThrow();
    expect(() => parseDelimitedText('A,B\n1,2,3', 'bad.csv')).toThrow('多出单元格');
    expect(() => parseDelimitedText('', 'empty.csv')).toThrow('没有内容');
    expect(() => parseDelimitedText('A,A\n1,2', 'duplicate.csv')).toThrow('duplicate header');
    expect(() => parseDelimitedText('A,B,A\n1,2,3', 'duplicate.csv')).toThrow(
      expect.objectContaining({
        userMessage: expect.stringContaining(
          '来源“duplicate.csv”第 1 列和第 3 列的表头重复，均为“A”',
        ),
      }),
    );
    expect(() => parseDelimitedText('A, ,C\n1,2,3', 'blank.csv')).toThrow(
      '来源“blank.csv”第 2 列的表头为空或无效',
    );
  });

  it('按记录编号处理带换行字段，并保留包含空值及尾部空字段的原始记录', () => {
    const source = parseDelimitedText('A,B\r\n"first\ncontinued",\r\n,tail\r\nlast,', 'rows.csv');
    expect(source.rows).toEqual([
      ['first\ncontinued', ''],
      ['', 'tail'],
      ['last', ''],
    ]);
  });

  it('解析时提前限制输入、数据记录、列数和含表头单元格总量', () => {
    expect(() => parseDelimitedText('A\n1\n2', 'rows.csv', { maximumRows: 1 })).toThrow(
      '记录数超过 1 条',
    );
    expect(() => parseDelimitedText('A,B\n1,2', 'columns.csv', { maximumColumns: 1 })).toThrow(
      '列数超过 1 列',
    );
    expect(() => parseDelimitedText('A,B\n1,2', 'cells.csv', { maximumCells: 3 })).toThrow(
      '单元格总数超过 3 格',
    );
    expect(() => parseDelimitedText('A\n12345', 'chars.csv', { maximumCharacters: 5 })).toThrow(
      '文字长度超过 5 个字符',
    );
    expect(() => parseDelimitedFile(new ArrayBuffer(4), 'bytes.csv', { maximumBytes: 3 })).toThrow(
      '超过 3 字节',
    );
    expect(() => parseDelimitedText('A\n1', 'invalid-limits.csv', { maximumRows: -1 })).toThrow(
      '必须是至少 0 的安全整数',
    );
  });

  it('拒绝 malformed UTF-16 字节且不以替换字符掩盖损坏', () => {
    const malformed = new Uint8Array([0xff, 0xfe, 0x41]);
    expect(() => parseDelimitedFile(malformed.buffer, 'malformed.csv')).toThrow();

    const undecodable = new Uint8Array([0x81, 0x30]);
    expect(() => parseDelimitedFile(undecodable.buffer, 'undecodable.csv')).toThrow('编码无法识别');
  });

  it('导出分隔符、引号和换行时遵循 CSV 转义，保留制表符并标记公式风险', () => {
    expect(
      serializeSheetBatchCsv(
        ['姓名', '备注', '制表符'],
        [
          ['张三', '含,逗号', '甲\t乙'],
          ['李四', '说"好"\n第二行', 'end'],
        ],
      ),
    ).toBe('\uFEFF姓名,备注,制表符\r\n张三,"含,逗号","甲\t乙"\r\n李四,"说""好""\n第二行",end\r\n');
    expect(
      formulaLikeTextCells({
        sourceLabel: 'safe.csv',
        headers: ['Name', '=HYPERLINK("x")'],
        rows: [
          ['-2', 2],
          ['-1.25', '+cmd'],
          ['-1e-3', '-1E+4'],
          ['-1-2', '-1.5+2'],
          ['-A1', '-SUM(A1)'],
          ['- note', 'plain'],
        ],
      }),
    ).toBe(7);
  });
});
