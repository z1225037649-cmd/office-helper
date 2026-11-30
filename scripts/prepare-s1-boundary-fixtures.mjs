import { createHash } from 'node:crypto';
import { mkdir, realpath, writeFile } from 'node:fs/promises';
import { dirname, isAbsolute, relative, resolve, sep } from 'node:path';
import { fileURLToPath } from 'node:url';
import * as XLSX from '@e965/xlsx';

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const fixtureRoot = resolve(root, 'docs/acceptance-fixtures/s1-v1');
const outputRoot = resolve(root, 'output');
const marker = 'OFFICE_HELPER_S1_BOUNDARY_R3_20261128';
const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');
const utf8 = (text) => Buffer.from(text, 'utf8');
const csv = (rows) =>
  '\uFEFF' +
  rows
    .map((row) =>
      row
        .map((value) => {
          const text = String(value);
          return /[",\r\n\t]/u.test(text) ? `"${text.replaceAll('"', '""')}"` : text;
        })
        .join(','),
    )
    .join('\r\n') +
  '\r\n';

function workbook(sheets) {
  const book = XLSX.utils.book_new();
  book.Props = {
    Title: marker,
    CreatedDate: new Date('2026-11-28T00:00:00.000Z'),
    ModifiedDate: new Date('2026-11-28T00:00:00.000Z'),
  };
  for (const [name, sheet] of sheets) XLSX.utils.book_append_sheet(book, sheet, name);
  return Buffer.from(
    XLSX.write(book, {
      bookType: 'xlsx',
      type: 'array',
      compression: true,
      cellDates: true,
    }),
  );
}

function offsetSheet(rows, origin) {
  const sheet = XLSX.utils.aoa_to_sheet([[marker], ['OUTSIDE_SELECTED_RANGE_KEEP']]);
  XLSX.utils.sheet_add_aoa(sheet, rows, { origin, cellDates: true, UTC: true });
  return sheet;
}

function utf16be(text) {
  const littleEndian = Buffer.from(text, 'utf16le');
  const bytes = Buffer.alloc(littleEndian.length + 2);
  bytes[0] = 0xfe;
  bytes[1] = 0xff;
  for (let index = 0; index < littleEndian.length; index += 2) {
    bytes[index + 2] = littleEndian[index + 1];
    bytes[index + 3] = littleEndian[index];
  }
  return bytes;
}

/** Fixed, manually specified answers; no production feature is used to derive them. */
export const boundaryOracle = {
  version: 1,
  marker,
  hostUiStatus: 'not-run',
  note: 'Generating and testing these files is not evidence of Excel or WPS UI acceptance.',
  offset: {
    file: 'boundary-offset.xlsx',
    selections: [
      {
        sheet: 'Offset Data',
        range: 'B3:G7',
        map: ['客户', '编号', '联系方式', '金额', '日期', '备注'],
        originalRows: [4, 5, 6, 7],
      },
      {
        sheet: 'Reordered',
        range: 'D5:J8',
        map: ['联系方式', '客户', '编号', '日期', '金额', '备注', '来源文件'],
        originalRows: [6, 7, 8],
      },
    ],
    columns: ['客户', '编号', '联系方式', '金额', '日期', '备注', '来源文件'],
    provenanceColumns: ['来源文件（工具生成）', '来源工作表', '来源范围', '原始记录号'],
    rows: [
      [' Alice ', '0001', '0013800000001', 0, '2024-02-29', ' first\nline ', null],
      ['alice', '0002', '0013800000001', false, '2024-02-30', '   ', null],
      ['Bob', '0003', '0013800000003', 12, ' 2026-11-28 ', 'N/A', null],
      ['', '0004', '', 5, '', 'keep', null],
      ['ALICE', '0005', '0013800000001', 30, '2026-12-01', 'quoted,comma', 'user-owned-1'],
      ['Bob', '0006', '0013800000003', 0, '2026-11-28', 'plain', 'user-owned-2'],
      ['Cara', '0007', '0013800000007', true, '2026-11-28', '', 'user-owned-3'],
    ],
    findingCount: 7,
    rowFindings: [
      { kind: 'surrounding-whitespace', sourceAddress: "'Offset Data'!B4", columnName: '客户' },
      { kind: 'invalid-date-like-value', sourceAddress: "'Offset Data'!F5", columnName: '日期' },
      { kind: 'surrounding-whitespace', sourceAddress: "'Offset Data'!F6", columnName: '日期' },
      { kind: 'surrounding-whitespace', sourceAddress: "'Offset Data'!G4", columnName: '备注' },
      { kind: 'surrounding-whitespace', sourceAddress: "'Offset Data'!G5", columnName: '备注' },
    ],
    mixedTypeAddresses: [
      ["'Offset Data'!E4", "'Offset Data'!E6", "'Offset Data'!E7", "'Offset Data'!E5"],
      ['Reordered!H6', 'Reordered!H7', 'Reordered!H8'],
    ],
    records: {
      keyColumns: ['客户', '联系方式'],
      requiredColumns: ['客户', '联系方式'],
      trimWhitespace: true,
      ignoreCase: true,
      hasHeader: true,
      scannedRows: 7,
      duplicateRows: 3,
      duplicateGroups: 2,
      missingCells: 2,
      missingRows: 1,
      skippedKeys: 1,
      findingSources: [
        { sheet: 'Offset Data', row: 5, kind: 'duplicate' },
        { sheet: 'Offset Data', row: 7, column: '客户', kind: 'missing' },
        { sheet: 'Offset Data', row: 7, column: '联系方式', kind: 'missing' },
        { sheet: 'Reordered', row: 6, kind: 'duplicate' },
        { sheet: 'Reordered', row: 7, kind: 'duplicate' },
      ],
    },
    cleaning: {
      trimOnlyChangeCount: 4,
      blankOnlyChangeCount: 1,
      bothChangeCount: 4,
      bothChanges: [
        {
          sheet: 'Offset Data',
          row: 4,
          column: '客户',
          before: ' Alice ',
          after: 'Alice',
          rule: 'trim-text-whitespace',
        },
        {
          sheet: 'Offset Data',
          row: 4,
          column: '备注',
          before: ' first\nline ',
          after: 'first\nline',
          rule: 'trim-text-whitespace',
        },
        {
          sheet: 'Offset Data',
          row: 5,
          column: '备注',
          before: '   ',
          after: '',
          rule: 'blank-text-to-empty',
        },
        {
          sheet: 'Offset Data',
          row: 6,
          column: '日期',
          before: ' 2026-11-28 ',
          after: '2026-11-28',
          rule: 'trim-text-whitespace',
        },
      ],
      unchanged: ['N/A', '2024-02-30', 0, false, true, '0001', '0013800000001'],
      resultRange: 'A1:K8',
      changeLogRange: 'A1:H5',
    },
    hiddenRowsIncluded: [{ sheet: 'Offset Data', row: 5 }],
    excludedSentinels: [marker, 'OUTSIDE_SELECTED_RANGE_KEEP', 'RIGHT_OF_SELECTION_KEEP'],
  },
  duplicateHeaders: {
    file: 'boundary-offset.xlsx',
    sheet: 'Duplicate Headers',
    range: 'B2:C4',
    sourceHeaders: ['Code', 'Code'],
    rejectedMap: ['Code', 'Code'],
    acceptedMap: ['Code', 'Other code'],
    rows: [
      ['0001', 'A'],
      ['0002', 'B'],
    ],
  },
  typed: {
    file: 'boundary-typed.xlsx',
    sheet: 'Typed Boundary',
    range: 'C4:H7',
    columns: ['ID', 'Phone', 'Count', 'Active', 'Created', 'Formula'],
    rows: [
      ['00042', '0013800000000', 0, false, { date: '2024-02-29T12:34:56.000Z' }, '=E5+1'],
      [
        '00043',
        '0013800000001',
        -2,
        true,
        { date: '2026-11-28T07:08:09.000Z' },
        '=HYPERLINK("https://example.invalid","literal")',
      ],
      ['00044', '0013800000002', 1, false, { date: '2024-03-01T00:00:00.000Z' }, '\t+SUM(E5:E7)'],
    ],
    formulaRiskTextCells: 3,
    outputRange: 'A1:J4',
    outputFormulaNodes: 0,
    hiddenRowsIncluded: [6],
    originalRows: [5, 6, 7],
  },
  delimited: {
    files: ['boundary-utf8.csv', 'boundary-utf16be.tsv', 'boundary-gb18030.csv'],
    encodings: ['UTF-8 BOM', 'UTF-16BE BOM', 'GB18030 without BOM'],
    columns: ['编号', '姓名', '备注', '来源文件', '来源文件（工具生成）', '部门'],
    provenanceColumns: ['来源文件（工具生成 2）', '来源工作表', '来源范围', '原始记录号'],
    rows: [
      ['0001', 'Alice', 'quoted,comma', 'business-a', 'business-b', null],
      ['0002', 'Lin', 'first\nsecond', '0', 'false', null],
      ['0003', 'Zhang', '甲\t乙', null, null, '财务'],
      ['0007', '张三', null, null, null, null],
    ],
    sourceLogicalRecords: [1, 2, 1, 1],
    outputRange: 'A1:J5',
  },
  schemaChange: {
    files: ['schema-first.csv', 'schema-second.csv'],
    selectedKey: 'Name',
    selectedRequired: 'Status',
    ignoreCase: true,
    initial: { columns: ['Legacy', 'Name', 'Status'], duplicates: 2, missing: 1 },
    afterRemovingFirst: {
      columns: ['Name', 'Status'],
      duplicates: 1,
      missing: 0,
      duplicateSourceRecord: 2,
    },
    afterRemovingSecond: { sources: 0, reportVisible: false },
  },
  truncation: {
    file: 'records-truncated.csv',
    key: 'Name',
    scannedRows: 202,
    duplicateRows: 201,
    returnedDetails: 200,
    uiDetails: 30,
  },
  rejection: [
    { file: 'duplicate-headers.csv', reason: 'duplicate header' },
    { file: 'unclosed-quote.csv', reason: '引号没有闭合' },
    { file: 'mislabelled.xlsx', reason: '不是有效的 XLSX' },
    { file: 'damaged.xlsx', reason: '文件可能已损坏' },
    {
      file: 'boundary-errors.xlsx',
      sheet: 'Errors',
      range: 'E7:F8',
      address: 'F8',
      reason: 'Excel 错误值',
    },
    { file: 'boundary-offset.xlsx', sheet: 'Missing Header', range: 'D2:E3', reason: '没有表头' },
    { file: 'limit-input-columns.csv', columns: 201, reason: '列数超过 200' },
    { file: 'limit-output-columns.csv', columns: 197, reason: '196 个业务列' },
    { file: 'limit-input-rows.csv', rows: 100001, reason: '记录数超过 100000' },
    {
      file: 'limit-output-cells.csv',
      columns: 11,
      rows: 66666,
      outputCellsIncludingHeader: 1000005,
      reason: '含表头',
    },
  ],
  rangeRejection: ['B3', 'G7:B3', 'A0:F3', 'A1:A100002', 'A1:GS2', 'A1:DX10001'],
  fileCount: {
    files: Array.from(
      { length: 11 },
      (_, index) => `file-count-${String(index + 1).padStart(2, '0')}.csv`,
    ),
    rejectedCount: 11,
  },
  cleaningLogLimit: {
    file: 'limit-cleaning-log.csv',
    rows: 50001,
    changes: 100002,
    xlsxLogAvailable: false,
    csvLogAvailable: true,
  },
  optionalLarge: {
    flag: '--large',
    oversize: { file: 'limit-file-size.csv', bytes: 10485761 },
    total: {
      files: Array.from({ length: 6 }, (_, index) => `limit-total-size-${index + 1}.csv`),
      bytesPerFile: 9437184,
      totalBytes: 56623104,
    },
  },
};

export function makeBoundaryFiles({ includeLargeFiles = false } = {}) {
  const first = offsetSheet(
    [
      ['姓名', '编号', '联系方式', '金额', '日期', '备注'],
      [' Alice ', '0001', '0013800000001', 0, '2024-02-29', ' first\nline '],
      ['alice', '0002', '0013800000001', false, '2024-02-30', '   '],
      ['Bob', '0003', '0013800000003', 12, ' 2026-11-28 ', 'N/A'],
      ['', '0004', '', 5, '', 'keep'],
    ],
    'B3',
  );
  XLSX.utils.sheet_add_aoa(first, [['RIGHT_OF_SELECTION_KEEP']], { origin: 'H4' });
  first['!rows'] = [];
  first['!rows'][4] = { hidden: true };
  const second = offsetSheet(
    [
      ['联系方式', '姓名', '编号', '日期', '金额', '备注', '来源文件'],
      ['0013800000001', 'ALICE', '0005', '2026-12-01', 30, 'quoted,comma', 'user-owned-1'],
      ['0013800000003', 'Bob', '0006', '2026-11-28', 0, 'plain', 'user-owned-2'],
      ['0013800000007', 'Cara', '0007', '2026-11-28', true, '', 'user-owned-3'],
    ],
    'D5',
  );
  const duplicate = offsetSheet(
    [
      ['Code', 'Code'],
      ['0001', 'A'],
      ['0002', 'B'],
    ],
    'B2',
  );
  const missing = offsetSheet(
    [
      ['Code', null],
      ['0001', 'value'],
    ],
    'D2',
  );
  const typed = offsetSheet(
    [
      ['ID', 'Phone', 'Count', 'Active', 'Created', 'Formula'],
      ['00042', '0013800000000', 0, false, null, null],
      [
        '00043',
        '0013800000001',
        -2,
        true,
        new Date('2026-11-28T07:08:09.000Z'),
        '=HYPERLINK("https://example.invalid","literal")',
      ],
      ['00044', '0013800000002', 1, false, null, '\t+SUM(E5:E7)'],
    ],
    'C4',
  );
  typed.G5 = { t: 'n', v: 45351 + 45296 / 86400, z: 'yyyy-mm-dd hh:mm:ss' };
  typed.G7 = { t: 'n', v: 45352, z: 'yyyy-mm-dd hh:mm:ss' };
  typed.H5 = { t: 'n', f: 'E5+1', v: 1 };
  typed['!rows'] = [];
  typed['!rows'][5] = { hidden: true };
  const errors = offsetSheet(
    [
      ['ID', 'Value'],
      ['0001', null],
    ],
    'E7',
  );
  errors.F8 = { t: 'e', v: 7, f: '1/0' };
  errors['!ref'] = 'A1:F8';

  const files = [
    [
      'boundary-offset.xlsx',
      workbook([
        ['Offset Data', first],
        ['Reordered', second],
        ['Duplicate Headers', duplicate],
        ['Missing Header', missing],
      ]),
    ],
    ['boundary-typed.xlsx', workbook([['Typed Boundary', typed]])],
    ['boundary-errors.xlsx', workbook([['Errors', errors]])],
    [
      'boundary-utf8.csv',
      utf8(
        csv([
          ['编号', '姓名', '备注', '来源文件', '来源文件（工具生成）'],
          ['0001', 'Alice', 'quoted,comma', 'business-a', 'business-b'],
          ['0002', 'Lin', 'first\nsecond', '0', 'false'],
        ]),
      ),
    ],
    ['boundary-utf16be.tsv', utf16be('备注\t姓名\t编号\t部门\r\n"甲\t乙"\tZhang\t0003\t财务\r\n')],
    ['boundary-gb18030.csv', Buffer.from('d0d5c3fb2cb1e0bac50d0ad5c5c8fd2c303030370d0a', 'hex')],
    [
      'schema-first.csv',
      utf8(
        csv([
          ['Legacy', 'Name'],
          ['old', 'Ada'],
        ]),
      ),
    ],
    [
      'schema-second.csv',
      utf8(
        csv([
          ['Name', 'Status'],
          ['Ada', '0'],
          ['ADA', 'false'],
        ]),
      ),
    ],
    ['records-truncated.csv', utf8('Name\r\n' + 'same\r\n'.repeat(202))],
    ['duplicate-headers.csv', utf8('Code,Code\r\n0001,A\r\n')],
    ['unclosed-quote.csv', utf8('Name,Note\r\nAda,"unclosed\r\n')],
    ['mislabelled.xlsx', utf8('Name,Amount\r\nAda,1\r\n')],
    ['damaged.xlsx', Buffer.from([0x50, 0x4b, 0x03, 0x04, 0])],
    [
      'limit-input-columns.csv',
      utf8(csv([Array.from({ length: 201 }, (_, index) => `C${index + 1}`)])),
    ],
    [
      'limit-output-columns.csv',
      utf8(csv([Array.from({ length: 197 }, (_, index) => `C${index + 1}`), Array(197).fill('0')])),
    ],
    ['limit-input-rows.csv', utf8('Value\n' + 'x\n'.repeat(100001))],
    [
      'limit-output-cells.csv',
      utf8(
        Array.from({ length: 11 }, (_, index) => `C${index + 1}`).join(',') +
          '\n' +
          ('0,'.repeat(10) + '0\n').repeat(66666),
      ),
    ],
    ['limit-cleaning-log.csv', utf8('Name,Note\n' + ' x , y \n'.repeat(50001))],
    ...boundaryOracle.fileCount.files.map((name) => [name, utf8('Name\nAda\n')]),
  ];
  if (includeLargeFiles) {
    const largeCsv = (size) => {
      const bytes = Buffer.alloc(size, 0x78);
      bytes.write('Value\n');
      bytes[size - 1] = 0x0a;
      return bytes;
    };
    files.push([
      boundaryOracle.optionalLarge.oversize.file,
      largeCsv(boundaryOracle.optionalLarge.oversize.bytes),
    ]);
    for (const name of boundaryOracle.optionalLarge.total.files)
      files.push([name, largeCsv(boundaryOracle.optionalLarge.total.bytesPerFile)]);
  }
  return files.map(([name, bytes]) => ({ name, bytes }));
}

const checklist = `# S1 R3 批量边界 UI 执行单

本目录只含人工固定答案和隔离输入；生成文件、单元测试或普通浏览器结果均不代表 Excel／WPS 原生验收通过。所有 UI 项初始状态为 not-run。使用已授权的专用测试工作簿承载加载项，每组先关闭并重开批量工具，避免混入上一组。不要打开工作文件。记录宿主／版本／入口／每步实见、下载文件名、字节数、SHA-256；每次下载改名留存，不覆盖旧证据。

## 1. 非 A1 范围、映射、来源和异常

选 boundary-offset.xlsx。Offset Data 改范围 B3:G7 后读取。先把前两列都映射“客户”，加入应拒绝且批次不增加；把第二列恢复“编号”，第一列保留“客户”，加入。再加 Reordered!D5:J8，将其“姓名”映射“客户”，其它列保持原名后加入。

应有 2 来源、7 行、7 业务列；顺序及逐格值见 oracle.json.offset.rows（null 表示缺失来源列）。输出 A1:K8，来源字段为“来源文件（工具生成）／来源工作表／来源范围／原始记录号”；原“来源文件”的 user-owned-* 不变。原始行号为 4,5,6,7,6,7,8；包含隐藏行 Offset Data!5；三个范围外哨兵不进入输出。7 条异常：5 条行级地址和2条金额混合类型，精确地址在 oracle。下载合并 XLSX 后独立打开核对并静态检查，0、false、true 保留类型，前导零文本、N/A 和非法日期不变。

另开一组读取 Duplicate Headers!B2:C4。默认 Code/Code 加入拒绝；显式改成 Code/Other code 后应为2列2记录。Missing Header!D2:E3 应缺表头拒绝。异常范围 oracle.rangeRejection 逐项拒绝，不应增加批次。

## 2. 批量 RECORDS 与来源变化

在第1组7行批次选“客户+联系方式”复合判重和这两列必填，开启忽略首尾空格及大小写，表头不参与。应扫描7行、重复3行/2组、漏填2格/1行、空键跳过1行；5条详情顺序和来源见 oracle.offset.records。0、false、true 不算漏填。源行能按文件名/工作表/行号人工核对；此工具当前没有直接打开源文件导航，勿将这项记为已实现。

另开一组一次选 schema-first.csv 和 schema-second.csv（按此顺序）。判重 Name、必填 Status、忽略大小写：先为重复2、漏填1。移除 schema-first.csv 后应保持 Name 判重和 Status 必填，变为重复1、漏填0，重复指向 schema-second.csv 逻辑记录2；不应换列或崩溃。移除另一个来源后无结果。再单独选 records-truncated.csv，Name 判重，应扫描202行、重复201、检查器200条详情、界面前30条，并显示完整总数。

## 3. 清洗规则、取消和独立输出

用第1组7行批次，只选纯空白清空应仅1变化（Offset Data!G5）。只选去首尾空格应4变化。两规则都选仍4变化，纯空白一条的规则名为“将仅含空格的文本清为空字符串”。先取消：规则/预览清除、没有下载；重新选两规则，确认前不应有清洗输出。确认后分别下载结果及变更记录 XLSX，亦可 CSV。独立打开两个 XLSX：结果 A1:K8，日志 A1:H5；4条精确前后值、原始行、列及规则见 oracle.offset.cleaning.bothChanges；输入和原合并数据不变，N/A/非法日期/数值/布尔/前导零不变。日志数量不以当前前30项预览替代。可另选 limit-cleaning-log.csv，两规则产生100002变化，提前说明日志 XLSX 的100000行限制、禁用该按钮，完整CSV仍可下载。

## 4. 类型化输出和公式文本

单独选 boundary-typed.xlsx，Typed Boundary!C4:H7，默认映射加入。应3行6业务列，含隐藏原始行6，CSV因3个公式风险单元格暂停，XLSX可下载。输出 A1:J4：三行原始行号5/6/7，ID和Phone必须为文字，Count为数字含0/-2，Active为布尔含false；日期精确为2024-02-29 12:34:56、2026-11-28 07:08:09、2024-03-01 00:00:00（本样本按UTC日历字段读取）。原E5+1公式导出文字“=E5+1”，另外两段风险文字逐字不变；输出所有工作表的公式节点为0。仅看到数值1或把它重新计算均不合格。boundary-errors.xlsx 的 Errors!E7:F8 应在F8具体报错并拒绝加入。

## 5. 真实 CSV/TSV 编码、列顺序和冲突

按 boundary-utf8.csv、boundary-utf16be.tsv、boundary-gb18030.csv 顺序导入。应3来源4记录6业务列，值见 oracle.delimited.rows；带换行字段占一条逻辑记录，逻辑记录号1/2/1/1；“甲\\t乙”保留实际制表符，中文完整。6业务列之后4来源列中，工具源文件列应是“来源文件（工具生成 2）”，两列业务同名内容保留。输出A1:J5，缺列为空且可回溯。CSV的0/false仍为文字。可下载CSV并用字节或解析器核对换行、引号和UTF-8 BOM；若宿主自动转换前导零，不能据此声称CSV保留原始类型。

## 6. 拒绝输入与限额

在空批次和已有小批次各核对拒绝后状态不增加：duplicate-headers.csv、unclosed-quote.csv、mislabelled.xlsx、damaged.xlsx；两种XLSX范围失败见第1/4组。limit-input-columns.csv 超过200输入列；limit-output-columns.csv 虽197业务列但追加来源后超过200总列；limit-input-rows.csv 为100001记录；limit-output-cells.csv 为66666记录11业务列，加来源和表头后1000005格。应给具体错误且已有批次不变。一次选11个 file-count-*.csv 应在读取前拒绝。

单文件/总字节限制需额外生成大文件（约64 MB，不在默认组内）：在项目根目录执行 node scripts/prepare-s1-boundary-fixtures.mjs output/s1-boundary-r3-limits-20261128 --large。该目录必须是全新目录。limit-file-size.csv 为10485761字节，单个应拒绝；6个 limit-total-size-*.csv 各9437184字节（低于单文件限额），合计56623104字节，应因50 MB总量拒绝。先读该目录 identities.json 核对精确身份。

## 记录规则

oracle.json 是固定预期，identities.json 是本次生成文件的字节身份。只有实际完成的宿主项才记录 passed；未做/失败/受入口阻塞分别记录 not-run/failed/blocked。直接导航原文件当前未实现，保留为功能限制。不要改写原有R1/R2样本、旧输出或旧记录，也不要据此更新既有0.2.3发布包的验收结论。
`;

export async function prepareS1BoundaryFixtures(directory, options = {}) {
  const target = resolve(root, directory);
  const insideOutput = relative(outputRoot, target);
  const fixtureName = relative(fixtureRoot, target);
  const allowedOutput =
    insideOutput !== '' &&
    insideOutput !== '..' &&
    !insideOutput.startsWith(`..${sep}`) &&
    !isAbsolute(insideOutput);
  const allowedFixture = /^native-r3-[a-z0-9-]+$/iu.test(fixtureName);
  if (!allowedOutput && !allowedFixture)
    throw new Error('仅可创建新的 native-r3-* 夹具目录或 output 下的隔离目录。');
  // Resolve the existing parent before writing; never traverse a parent link outside the allowed root.
  const parent = await realpath(dirname(target));
  const allowedParent = allowedFixture ? await realpath(fixtureRoot) : await realpath(outputRoot);
  const parentRelative = relative(allowedParent, parent);
  if (
    parentRelative === '..' ||
    parentRelative.startsWith(`..${sep}`) ||
    isAbsolute(parentRelative)
  )
    throw new Error('输出目录的父路径不在授权目录中。');

  const files = makeBoundaryFiles(options);
  files.push({ name: 'oracle.json', bytes: utf8(JSON.stringify(boundaryOracle, null, 2) + '\n') });
  files.push({ name: 'UI-CHECKLIST.md', bytes: utf8(checklist) });
  await mkdir(target, { recursive: false });
  for (const { name, bytes } of files)
    await writeFile(resolve(target, name), bytes, { flag: 'wx' });
  const identities = {
    generatedAtUtc: new Date().toISOString(),
    hostUiStatus: 'not-run',
    includeLargeFiles: !!options.includeLargeFiles,
    files: files.map(({ name, bytes }) => ({ name, bytes: bytes.length, sha256: sha256(bytes) })),
  };
  await writeFile(resolve(target, 'identities.json'), JSON.stringify(identities, null, 2) + '\n', {
    flag: 'wx',
  });
  return { directory: target, identities };
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const args = process.argv.slice(2);
  const includeLargeFiles = args.includes('--large');
  const directories = args.filter((argument) => argument !== '--large');
  if (
    directories.length > 1 ||
    args.filter((argument) => argument === '--large').length > 1 ||
    directories.some((argument) => argument.startsWith('-'))
  ) {
    throw new Error('用法：node scripts/prepare-s1-boundary-fixtures.mjs [全新目录] [--large]');
  }
  const directory = directories[0] ?? 'docs/acceptance-fixtures/s1-v1/native-r3-20261128-boundary';
  const result = await prepareS1BoundaryFixtures(directory, { includeLargeFiles });
  console.log(
    JSON.stringify({
      directory: result.directory,
      fileCount: result.identities.files.length,
      hostUiStatus: 'not-run',
    }),
  );
}
