import * as XLSX from '@e965/xlsx';
import { DOMParser } from '@xmldom/xmldom';
import JSZip from 'jszip';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import {
  analyzeSheetBatchRecords,
  analyzeSheetNormalization,
  createSheetBatchExportTable,
  createSheetBatchPlan,
  inspectXlsxWorkbook,
  mapXlsxRangeColumns,
  readXlsxRange,
  serializeSheetBatchXlsx,
} from './index';
import { prepareSheetBatchXlsx } from './xlsx';

vi.mock('@e965/xlsx', async (importOriginal) => ({
  ...(await importOriginal<typeof import('@e965/xlsx')>()),
}));

beforeEach(() => vi.stubGlobal('DOMParser', DOMParser));
afterEach(() => vi.unstubAllGlobals());

async function createWorkbookBytesWithSharedFormula(
  masterFormula: string,
  cachedValue = '',
  options: {
    masterRef?: string;
    masterIndex?: string;
    slaveIndex?: string;
    slaveType?: string;
    singleQuotedIndex?: boolean;
    independentFormula?: string;
    definedNames?: string[];
    transformSheet?: (xml: string) => string;
    transformRelationships?: (xml: string) => string;
  } = {},
): Promise<ArrayBuffer> {
  const workbook = XLSX.utils.book_new();
  const data = XLSX.utils.aoa_to_sheet([
    ['Formula', 'Control'],
    [null, 'B2'],
    [null, 'B3'],
    [null, 'B4'],
  ]);
  data.A4 = { t: 'n', f: options.independentFormula ?? 'IF(B3="B3",1,0)', v: 1 };
  XLSX.utils.book_append_sheet(workbook, data, 'Data');
  workbook.Workbook = {
    Names: options.definedNames?.map((name) => ({ Name: name, Ref: 'Data!$B$2' })),
  };
  const zip = await JSZip.loadAsync(XLSX.write(workbook, { type: 'array', bookType: 'xlsx' }));
  const part = 'xl/worksheets/sheet1.xml';
  const xml = await zip.file(part)!.async('string');
  const masterRef = options.masterRef ?? 'A2:A3';
  const masterIndex = options.masterIndex ?? '0';
  const slaveIndex = options.slaveIndex ?? '0';
  const slaveType = options.slaveType ?? 'n';
  const escapeXml = (value: string) =>
    value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');
  const master = `<c r="A2" t="n"><f t="shared" ref="${masterRef}" si="${masterIndex}">${escapeXml(masterFormula)}</f><v>1</v></c>`;
  const indexAttribute = options.singleQuotedIndex ? `si='${slaveIndex}'` : `si="${slaveIndex}"`;
  const slave = `<c r="A3" t="${slaveType}"><f t="shared" ${indexAttribute}/>${
    cachedValue ? `<v>${escapeXml(cachedValue)}</v>` : ''
  }</c>`;
  const sheetXml = xml
    .replace('<row r="2">', `<row r="2">${master}`)
    .replace('<row r="3">', `<row r="3">${slave}`);
  zip.file(part, options.transformSheet?.(sheetXml) ?? sheetXml);
  if (options.transformRelationships) {
    const relationshipPart = 'xl/_rels/workbook.xml.rels';
    zip.file(
      relationshipPart,
      options.transformRelationships(await zip.file(relationshipPart)!.async('string')),
    );
  }
  return zip.generateAsync({ type: 'arraybuffer' });
}

function createWorkbookBytes(): ArrayBuffer {
  const workbook = XLSX.utils.book_new();
  const data = XLSX.utils.aoa_to_sheet(
    [
      ['Name', 'ID', 'Count', 'Active', 'Created', 'Formula'],
      [' Ada ', '00042', 0, true, new Date('2024-02-29T12:34:56.000Z'), null],
      ['Lin', '00043', 4.5, false, new Date('2024-03-01T00:00:00.000Z'), null],
    ],
    { cellDates: true, UTC: true },
  );
  data.F2 = { t: 'n', f: 'C2+1', v: 1 };
  const second = XLSX.utils.aoa_to_sheet([
    ['Code', 'Value'],
    ['A', 10],
  ]);
  XLSX.utils.book_append_sheet(workbook, data, 'Data');
  XLSX.utils.book_append_sheet(workbook, second, 'Other');
  return XLSX.write(workbook, { bookType: 'xlsx', type: 'array' }) as ArrayBuffer;
}

function createWorkbookBytesWithErrorCell(formula?: string): ArrayBuffer {
  return createWorkbookBytesWithErrorCells([
    { address: 'B2', value: 7, ...(formula ? { formula } : {}) },
  ]);
}

function createWorkbookBytesWithErrorCells(
  errors: readonly { address: string; value: number; formula?: string }[],
): ArrayBuffer {
  const workbook = XLSX.utils.book_new();
  const data = XLSX.utils.aoa_to_sheet([
    ['Name', 'Value'],
    ['Ada', null],
    ['Lin', null],
  ]);
  for (const error of errors) {
    data[error.address] = {
      t: 'e',
      v: error.value,
      ...(error.formula ? { f: error.formula } : {}),
    };
  }
  const lastRow = errors.reduce(
    (maximum, error) => Math.max(maximum, XLSX.utils.decode_cell(error.address).r + 1),
    3,
  );
  data['!ref'] = `A1:B${lastRow}`;
  XLSX.utils.book_append_sheet(workbook, data, 'Data');
  return XLSX.write(workbook, { bookType: 'xlsx', type: 'array' }) as ArrayBuffer;
}

function createWorkbookBytesWithFormat(format: string): ArrayBuffer {
  const workbook = Object.assign(XLSX.utils.book_new(), { SSF: { 0: 'General', 60: format } });
  XLSX.utils.book_append_sheet(
    workbook,
    {
      A1: { t: 's', v: 'Created' },
      A2: { t: 'n', v: 45351.5, z: format },
      '!ref': 'A1:A2',
    },
    'Upload',
  );
  return XLSX.write(workbook, { bookType: 'xlsx', type: 'array' }) as ArrayBuffer;
}

function createStringWorkbookBytes(useSharedStrings: boolean): ArrayBuffer {
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    workbook,
    XLSX.utils.aoa_to_sheet([['Value'], ['placeholder']]),
    'Data',
  );
  return XLSX.write(workbook, {
    bookType: 'xlsx',
    type: 'array',
    ...(useSharedStrings ? { bookSST: true } : {}),
  }) as ArrayBuffer;
}

describe('XLSX workbook inspection and range import', () => {
  it.each([
    [5, 'portrait', true],
    [11, 'landscape', true],
    [24, 'landscape', false],
  ] as const)(
    'A4 打印 %i 列时保留全部表格值和样式，极宽的表不强制缩小',
    async (count, orientation, fit) => {
      const columns = Array.from({ length: count }, (_, i) => `字段${i}`);
      const rows = [
        ['=1+1', '一\n二', 0, false, ''],
        ['new', null, 30, true, '0001'],
      ];
      const ordinary = await JSZip.loadAsync(serializeSheetBatchXlsx(columns, rows));
      const output = await JSZip.loadAsync(
        serializeSheetBatchXlsx(columns, rows, { a4Print: true }),
        { checkCRC32: true },
      );
      expect(Object.keys(output.files)).toEqual(Object.keys(ordinary.files));
      const sheetPath = 'xl/worksheets/sheet1.xml';
      const bookPath = 'xl/workbook.xml';
      for (const name of Object.keys(ordinary.files)) {
        if (name === sheetPath || name === bookPath) continue;
        expect(await output.file(name)!.async('string')).toBe(
          await ordinary.file(name)!.async('string'),
        );
      }
      const parser = new DOMParser();
      const sheet = parser.parseFromString(await output.file(sheetPath)!.async('string'));
      const page = sheet.getElementsByTagName('pageSetup')[0]!;
      expect(page.getAttribute('orientation')).toBe(orientation);
      expect(page.getAttribute('paperSize')).toBe('9');
      expect(page.getAttribute('fitToWidth')).toBe(fit ? '1' : '');
      expect(page.getAttribute('fitToHeight')).toBe(fit ? '0' : '');
      expect(sheet.getElementsByTagName('pageSetUpPr')[0]?.getAttribute('fitToPage')).toBe(
        fit ? '1' : undefined,
      );
      const book = parser.parseFromString(await output.file(bookPath)!.async('string'));
      const title = book.getElementsByTagName('definedName')[0]!;
      expect(title.getAttribute('localSheetId')).toBe('0');
      expect(title.getAttribute('name')).toBe('_xlnm.Print_Titles');
      expect(title.textContent).toBe("'合并结果'!$1:$1");
      book.documentElement.removeChild(title.parentNode!);
      sheet.documentElement.removeChild(page);
      if (fit) sheet.documentElement.removeChild(sheet.getElementsByTagName('sheetPr')[0]!);
      expect(book.toString()).toBe(
        parser.parseFromString(await ordinary.file(bookPath)!.async('string')).toString(),
      );
      expect(sheet.toString()).toBe(
        parser.parseFromString(await ordinary.file(sheetPath)!.async('string')).toString(),
      );
    },
  );

  it('lists worksheets and reads a selected range with typed values and source rows', () => {
    const bytes = createWorkbookBytes();

    expect(inspectXlsxWorkbook(bytes, 'source.xlsx')).toEqual([
      { name: 'Data', usedRange: 'A1:F3' },
      { name: 'Other', usedRange: 'A1:B2' },
    ]);
    expect(readXlsxRange(bytes, 'source.xlsx', 'Data', '$a$1:$f$3')).toEqual({
      sourceLabel: 'source.xlsx · Data!A1:F3',
      sourceHeaders: ['Name', 'ID', 'Count', 'Active', 'Created', 'Formula'],
      rows: [
        [' Ada ', '00042', 0, true, new Date('2024-02-29T12:34:56.000Z'), '=C2+1'],
        ['Lin', '00043', 4.5, false, new Date('2024-03-01T00:00:00.000Z'), undefined],
      ],
      provenance: {
        sourceFile: 'source.xlsx',
        sheetName: 'Data',
        selectedRange: 'A1:F3',
        firstDataRow: 2,
      },
    });
  });

  it('round-trips XLSX output with native value types and formula-like text preserved as text', () => {
    const date = new Date('2026-11-28T07:08:09.000Z');
    const bytes = serializeSheetBatchXlsx(
      ['ID', 'Amount', 'Enabled', 'Created', 'Note'],
      [['00042', 0, false, date, '=1+1']],
    );

    expect(readXlsxRange(bytes, 'output.xlsx', '合并结果', 'A1:E2')).toMatchObject({
      sourceHeaders: ['ID', 'Amount', 'Enabled', 'Created', 'Note'],
      rows: [['00042', 0, false, date, '=1+1']],
    });
    const stored = XLSX.read(bytes, { type: 'array', cellDates: true, cellFormula: true }).Sheets[
      '合并结果'
    ]!;
    expect(stored.A2).toMatchObject({ t: 's', v: '00042' });
    expect(stored.B2).toMatchObject({ t: 'n', v: 0 });
    expect(stored.C2).toMatchObject({ t: 'b', v: false });
    expect(stored.D2).toMatchObject({ t: 'd', v: date });
    expect(stored.E2).toMatchObject({ t: 's', v: '=1+1' });
    expect(stored.E2?.f).toBeUndefined();
  });

  it('keeps named worksheet exports compatible with compact A4 output and quoted print titles', async () => {
    const name = "对账 O'Brien";
    const plain = serializeSheetBatchXlsx(['列'], [['_x0041_']], name);
    expect(inspectXlsxWorkbook(plain, 'named.xlsx').map(({ name }) => name)).toEqual([name]);
    expect(readXlsxRange(plain, 'named.xlsx', name, 'A1:A2').rows).toEqual([['_x0041_']]);
    const { bytes } = prepareSheetBatchXlsx(['列'], [['保留\r\n换行']], {
      sheetName: name,
      a4Print: 'compact',
    });
    const zip = await JSZip.loadAsync(bytes);
    const workbook = await zip.file('xl/workbook.xml')!.async('string');
    const document = new DOMParser().parseFromString(workbook, 'application/xml');
    expect(document.getElementsByTagName('definedName').item(0)?.textContent).toBe(
      "'对账 O''Brien'!$1:$1",
    );
    expect(readXlsxRange(bytes, 'named.xlsx', name, 'A1:A2').rows).toEqual([['保留\r\n换行']]);
  });

  it('preserves literal SpreadsheetML escape text and actual control characters', async () => {
    const values = [
      'literal _x0041_',
      'literal _x000D_',
      'literal _x005F_x0041_',
      'literal _X0041_',
      'actual carriage return\r and line feed\n',
      'actual CRLF\r\n remains exact',
      'literal XML entities &amp; &#65; &gt;',
    ];
    const bytes = serializeSheetBatchXlsx(
      ['Value'],
      values.map((value) => [value]),
    );
    const zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
    const worksheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('string');

    expect(worksheetXml).toContain('literal _x005F_x0041_');
    expect(worksheetXml).toContain('literal _x005F_x000D_');
    expect(worksheetXml).toContain('literal _x005F_x005F_x005F_x0041_');
    expect(worksheetXml).toContain('literal _x005F_X0041_');
    expect(worksheetXml).toContain('actual carriage return_x000d_ and line feed\n');
    expect(readXlsxRange(bytes, 'escaped.xlsx', '合并结果', 'A1:A8').rows).toEqual(
      values.map((value) => [value]),
    );
  });

  it.each([
    ['shared strings', true],
    ['inline strings', false],
  ])('preserves nested XML entity text in %s cells', async (_label, useSharedStrings) => {
    const zip = await JSZip.loadAsync(createStringWorkbookBytes(useSharedStrings));
    const value = 'example &amp; &#65; &gt;';
    if (useSharedStrings) {
      const sharedStrings = zip.file('xl/sharedStrings.xml');
      expect(sharedStrings).toBeTruthy();
      const xml = await sharedStrings!.async('string');
      expect(xml).toContain('placeholder');
      zip.file(
        'xl/sharedStrings.xml',
        xml.replace('placeholder', 'example &amp;amp; &amp;#65; &amp;gt;'),
      );
    } else {
      const worksheet = zip.file('xl/worksheets/sheet1.xml')!;
      const xml = await worksheet.async('string');
      const replaced = xml.replace(
        /<c r="A2"[^>]*>[\s\S]*?<\/c>/u,
        '<c r="A2" t="inlineStr"><is><t>example &amp;amp; &amp;#65; &amp;gt;</t></is></c>',
      );
      expect(replaced).not.toBe(xml);
      zip.file('xl/worksheets/sheet1.xml', replaced);
    }

    const bytes = await zip.generateAsync({ type: 'arraybuffer' });
    expect(readXlsxRange(bytes, 'literal.xlsx', 'Data', 'A1:A2').rows).toEqual([[value]]);
  });

  it('preserves literal spreadsheet escapes, entity text and control characters independently', async () => {
    const columns = ['列_x0041_', '来源文件', '数值'];
    const rows = [
      ['item_x0020_2', '汇总_x000D_&amp;.xlsx', 0],
      ['_x005F_x000A_', '_xD83D__xDE00_😀', false],
      ['_x0041_x0042_', ' &amp; &#65; &#x41; &lt; &quot; &apos; ', ''],
      ['_x000D_\r\n换行\r_XX_', '="_x0041_"&"<f>"', undefined],
      ['<![CDATA[样本]]>', `\t$& $' $\` <>&_x0001_\u0001 `, true],
      ['_x0041\r', '_X004B_混合_x00af_', 4],
    ];
    const bytes = serializeSheetBatchXlsx(columns, rows, { a4Print: 'compact' });
    const zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
    const sheet = new DOMParser().parseFromString(
      await zip.file('xl/worksheets/sheet1.xml')!.async('string'),
    );
    expect(sheet.getElementsByTagName('f')).toHaveLength(0);
    const cells = new Map(
      Array.from(sheet.getElementsByTagName('c'), (cell) => [cell.getAttribute('r'), cell]),
    );
    expect(cells.get('A2')!.getElementsByTagName('t')[0]?.textContent).toBe('item_x005F_x0020_2');
    expect(cells.get('A5')!.hasAttribute('s')).toBe(true);
    expect(cells.get('B4')!.getElementsByTagName('t')[0]?.getAttribute('xml:space')).toBe(
      'preserve',
    );
    expect(cells.has('C5')).toBe(false);
    const read = readXlsxRange(bytes, 'output.xlsx', '合并结果', 'A1:C7');
    expect(read.sourceHeaders).toEqual(columns);
    expect(read.rows).toStrictEqual(rows);
  });

  it('applies the Excel text length limit to the original value before escape expansion', () => {
    const value = '_x0020_'.padEnd(32_767, 'a');
    const { bytes, longTextCells } = prepareSheetBatchXlsx(['Name'], [[value]]);
    expect(longTextCells).toEqual([{ address: 'A2', text: value }]);
    expect(readXlsxRange(bytes, 'limit.xlsx', '合并结果', 'A1:A2').rows).toEqual([[value]]);
    expect(() => serializeSheetBatchXlsx(['Name'], [[value + 'b']])).toThrow(/32767/u);
  });

  it('keeps an escape-like prefix separate from a control when a host saves the text again', async () => {
    const rows = [['_x0041\r'], ['a_x0042\u0001b_x0043\r\nlast'], ['_x0041_'], ['<![CDATA[']];
    const bytes = serializeSheetBatchXlsx(['编号'], rows);
    const zip = await JSZip.loadAsync(bytes);
    const sheet = new DOMParser().parseFromString(
      await zip.file('xl/worksheets/sheet1.xml')!.async('string'),
    );
    const cells = Array.from(sheet.getElementsByTagName('c'));
    const parts = (index: number) =>
      Array.from(cells[index]!.getElementsByTagName('t'), (node) => node.textContent);
    expect(parts(1)).toEqual(['_x005F_x0041', '_x000D_']);
    expect(parts(2)).toEqual(['a_x005F_x0042', '_x0001_b_x005F_x0043', '_x000D_\nlast']);
    expect(parts(3)).toEqual(['_x005F_x0041_']);
    expect(readXlsxRange(bytes, 'sample.xlsx', '合并结果', 'A1:A5').rows).toEqual(rows);
  });

  it('reads escaped text once in all three storage forms on the selected worksheet', async () => {
    const cases = [
      ['a\r\nb\rc', 'a\nb\nc'],
      ['a_x000d_\nb', 'a\r\nb'],
      ['a&#013;&#10;b', 'a\r\nb'],
      ['a&#x0D;\nb', 'a\r\nb'],
      ['&amp;amp; &#x1F600;', '&amp; 😀'],
      ['_x005F_x0041_', '_x0041_'],
      ['_X0041_', '_X0041_'],
      ['_x0041_x000D_', 'Ax000D_'],
    ] as const;
    const workbook = XLSX.utils.book_new();
    const table = [['Shared', 'String', 'Inline'], ...cases.map((_, i) => [`s${i}`, 'b', 'c'])];
    for (const name of ['First', 'Second']) {
      XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet(table), name);
    }
    const zip = await JSZip.loadAsync(
      XLSX.write(workbook, { type: 'array', bookType: 'xlsx', bookSST: true }),
    );
    // Sheet names are in the opposite order to their worksheet part numbers.
    const rels = 'xl/_rels/workbook.xml.rels';
    zip.file(
      rels,
      (await zip.file(rels)!.async('string')).replace(
        /sheet([12])\.xml/gu,
        (_, number) => `sheet${3 - Number(number)}.xml`,
      ),
    );
    const strings = 'xl/sharedStrings.xml';
    const path = 'xl/worksheets/sheet1.xml';
    let shared = await zip.file(strings)!.async('string');
    let xml = await zip.file(path)!.async('string');
    cases.forEach(([raw], i) => {
      shared = shared.replace(`<t>s${i}</t>`, `<t>${raw}</t>`);
      xml = xml.replace(
        new RegExp(`<c r="B${i + 2}".*?</c><c r="C${i + 2}".*?</c>`, 'u'),
        `<c t="str" r="B${i + 2}"><v>${raw}</v></c><c r="C${i + 2}" t="inlineStr"><is><t>${raw}</t></is></c>`,
      );
    });
    zip.file(strings, shared);
    zip.file(
      path,
      xml.replace(
        '</sheetData>',
        '<row r="10"><c r="A10"/><c r="B10" t="str"><f>UPPER(A1)</f><v>_x000D_</v></c>' +
          '<c r="C10" t="inlineStr"><is><r><t>_x00</t></r><r><t>41_</t></r></is></c></row></sheetData>',
      ),
    );
    const bytes = await zip.generateAsync({ type: 'arraybuffer' });
    expect(readXlsxRange(bytes, 'reordered.xlsx', 'Second', 'A1:C10').rows).toStrictEqual([
      ...cases.map(([, value]) => [value, value, value]),
      [undefined, '=UPPER(A1)', '_x0041_'],
    ]);
    expect(readXlsxRange(bytes, 'reordered.xlsx', 'First', 'B1:C2').rows).toStrictEqual([
      ['b', 'c'],
    ]);
  });

  it('reads real shared-string boundaries, case and XML line endings after native Save As', async () => {
    const workbook = XLSX.utils.book_new();
    const rows = [['Code'], ['first'], ['second'], ['third'], ['fourth'], ['fifth'], ['sixth']];
    XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet(rows), 'Data');
    const zip = await JSZip.loadAsync(
      XLSX.write(workbook, { type: 'array', bookType: 'xlsx', bookSST: true }),
    );
    const path = 'xl/sharedStrings.xml';
    const original = await zip.file(path)!.async('string');
    zip.file(
      path,
      original
        .replace('<t>first</t>', '<t>_X004B_混合_x005F_x00af_ &amp;amp; _x0041_</t>')
        .replace(
          '<t>second</t>',
          '<r><t>_x0041</t></r><r><rPr><sz val="12"/><rFont val="Calibri"/></rPr><t>_x000D_</t></r>',
        )
        .replace('<t>third</t>', '<t xml:space="preserve">_x005f_x000D_&#13;&#10;换行&#13;_XX_</t>')
        .replace('<t>fourth</t>', '<t>_x005F_x000D__x000D_\r\n换行_x000D__XX_</t>')
        .replace('<t>fifth</t>', '<r><t>_x00</t></r><r><t>41_</t></r>')
        .replace('<t>sixth</t>', '<t>_x0041_x000D_</t>'),
    );
    const bytes = await zip.generateAsync({ type: 'arraybuffer' });
    expect(readXlsxRange(bytes, 'saved.xlsx', 'Data', 'A1:A7').rows).toStrictEqual([
      ['_X004B_混合_x00af_ &amp; A'],
      ['_x0041\r'],
      ['_x000D_\r\n换行\r_XX_'],
      ['_x000D_\r\n换行\r_XX_'],
      ['_x0041_'],
      ['Ax000D_'],
    ]);
  });

  it('keeps all runs at the cell font and size across repeated control boundaries', async () => {
    const value = 'a_x0042\u0001b_x0043\r\nlast';
    const bytes = serializeSheetBatchXlsx(['编号', '长文本'], [[value, value.padEnd(410, '甲')]], {
      a4Print: 'compact',
    });
    const zip = await JSZip.loadAsync(bytes);
    const sheet = new DOMParser().parseFromString(
      await zip.file('xl/worksheets/sheet1.xml')!.async('string'),
    );
    for (const [address, size] of [
      ['A2', '12'],
      ['B2', '9.5'],
    ] as const) {
      const cell = Array.from(sheet.getElementsByTagName('c')).find(
        (item) => item.getAttribute('r') === address,
      );
      const runs = Array.from(cell!.getElementsByTagName('r'));
      expect(runs).toHaveLength(3);
      for (const run of runs) {
        expect(run.getElementsByTagName('rFont')[0]?.getAttribute('val')).toBe('Calibri');
        expect(run.getElementsByTagName('sz')[0]?.getAttribute('val')).toBe(size);
      }
    }
  });

  it('distinguishes a shared empty string from an absent cell across import and fresh export', async () => {
    const workbook = XLSX.utils.book_new();
    const headers = ['Empty', 'Absent', 'Zero', 'Boolean', 'Literal'];
    const values = ['', undefined, 0, false, '=1+1'];
    XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet([headers, values]), 'Saved');
    const source = XLSX.write(workbook, {
      type: 'array',
      bookType: 'xlsx',
      bookSST: true,
    }) as ArrayBuffer;
    const inspect = async (bytes: ArrayBuffer) => {
      const zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
      const doc = new DOMParser().parseFromString(
        await zip.file('xl/worksheets/sheet1.xml')!.async('string'),
      );
      const cells = Array.from(doc.getElementsByTagName('c'));
      expect(cells.some((cell) => cell.getAttribute('r') === 'B2')).toBe(false);
      expect(doc.getElementsByTagName('f')).toHaveLength(0);
      return cells.find((cell) => cell.getAttribute('r') === 'A2')!.getAttribute('t');
    };
    expect(await inspect(source)).toBe('s');
    const read = readXlsxRange(source, 'saved.xlsx', 'Saved', 'A1:E2');
    expect(read.rows).toStrictEqual([values]);
    const fresh = serializeSheetBatchXlsx(read.sourceHeaders, read.rows);
    expect(['str', 'inlineStr']).toContain(await inspect(fresh));
    expect(readXlsxRange(fresh, 'fresh.xlsx', '合并结果', 'A1:E2').rows).toStrictEqual([values]);
  });

  it('isolates fresh output formats after reading a real uploaded workbook', async () => {
    const upload = createWorkbookBytesWithFormat('yyyy-mm-dd hh:mm:ss');
    expect(inspectXlsxWorkbook(upload, 'upload.xlsx')).toEqual([
      { name: 'Upload', usedRange: 'A1:A2' },
    ]);
    const imported = readXlsxRange(upload, 'upload.xlsx', 'Upload', 'A1:A2');
    const date = new Date('2024-02-29T12:00:00.000Z');
    expect(imported.rows).toEqual([[date]]);

    const bytes = serializeSheetBatchXlsx(imported.sourceHeaders, imported.rows);
    const zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
    const styles = new DOMParser().parseFromString(
      await zip.file('xl/styles.xml')!.async('string'),
    );
    const formats = Array.from(styles.getElementsByTagName('numFmt'));
    expect(formats.map((format) => format.getAttribute('formatCode'))).toEqual([
      'yyyy\\-mm\\-dd\\ hh:mm:ss',
    ]);
    expect(formats.map((format) => format.getAttribute('numFmtId'))).toEqual(['60']);
    expect(styles.getElementsByTagName('numFmts')[0]!.getAttribute('count')).toBe('1');
    const stored = XLSX.read(bytes, { type: 'array', cellDates: true, cellNF: true, UTC: true });
    expect(stored.Sheets['合并结果']!.A2).toMatchObject({
      t: 'd',
      v: date,
      z: 'yyyy\\-mm\\-dd\\ hh:mm:ss',
      w: '2024-02-29 12:00:00',
    });
    expect(new Uint8Array(upload)).toEqual(
      new Uint8Array(createWorkbookBytesWithFormat('yyyy-mm-dd hh:mm:ss')),
    );
  });

  it('keeps mixed second and millisecond output exact across different import orders', async () => {
    const uploads = [
      createWorkbookBytesWithFormat('yyyy-mm-dd hh:mm:ss'),
      createWorkbookBytesWithFormat('0.000" import history"'),
    ];
    const rows = [
      [new Date('2024-02-29T12:34:56.000Z'), '00042'],
      [new Date('2024-02-29T12:34:56.007Z'), '=1+1'],
      [new Date('2026-11-28T07:08:09.000Z'), '中文'],
    ];
    const columns = ['Created', 'ID'];
    const baseline = serializeSheetBatchXlsx(columns, rows);
    for (const order of [
      [0, 1],
      [1, 0],
      [0, 0, 1],
      [1, 1, 0],
    ]) {
      for (const index of order) readXlsxRange(uploads[index]!, 'upload.xlsx', 'Upload', 'A1:A2');
      const bytes = serializeSheetBatchXlsx(columns, rows);
      expect(new Uint8Array(bytes), `import order ${order}`).toEqual(new Uint8Array(baseline));
      expect(readXlsxRange(bytes, 'result.xlsx', '合并结果', 'A1:B4').rows).toEqual(rows);
    }
    const zip = await JSZip.loadAsync(baseline, { checkCRC32: true });
    const styles = new DOMParser().parseFromString(
      await zip.file('xl/styles.xml')!.async('string'),
    );
    expect(
      Array.from(styles.getElementsByTagName('numFmt')).map((format) => [
        format.getAttribute('numFmtId'),
        format.getAttribute('formatCode'),
      ]),
    ).toEqual([
      ['60', 'yyyy\\-mm\\-dd\\ hh:mm:ss'],
      ['61', 'yyyy\\-mm\\-dd\\ hh:mm:ss.000'],
    ]);
  });

  it('keeps scalar output free of imported date formats when no date is exported', async () => {
    const columns = ['Value'];
    const rows = [['00042'], [0], [false]];
    const baseline = serializeSheetBatchXlsx(columns, rows);
    const upload = createWorkbookBytesWithFormat('yyyy-mm-dd hh:mm:ss');
    readXlsxRange(upload, 'upload.xlsx', 'Upload', 'A1:A2');
    const bytes = serializeSheetBatchXlsx(columns, rows);
    expect(new Uint8Array(bytes)).toEqual(new Uint8Array(baseline));
    const zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
    const styles = await zip.file('xl/styles.xml')!.async('string');
    expect(styles).not.toContain('<numFmts');
    expect(styles).toContain('<cellXfs count="1">');
    expect(styles).toContain(
      '<fonts count="1"><font><sz val="12"/><color theme="1"/><name val="Calibri"/><family val="2"/></font></fonts>',
    );
    expect(styles).not.toContain('<scheme');
    expect(readXlsxRange(bytes, 'result.xlsx', '合并结果', 'A1:A4').rows).toEqual(rows);
  });

  it('removes only unused metadata declarations and the default-font theme binding from scalar output', async () => {
    const originalWrite = XLSX.write;
    let generatedBytes: ArrayBuffer | undefined;
    const writer = vi.spyOn(XLSX, 'write').mockImplementation((workbook, options) => {
      const bytes = originalWrite(workbook, options) as ArrayBuffer;
      generatedBytes = bytes;
      return bytes;
    });
    let bytes: ArrayBuffer;
    try {
      bytes = serializeSheetBatchXlsx(
        ['ID', 'Created', 'Value', 'Enabled', 'Note'],
        [['00042', new Date('2024-02-29T12:34:56.000Z'), 0, false, '=1+1']],
      );
    } finally {
      writer.mockRestore();
    }
    const before = await JSZip.loadAsync(generatedBytes!, { checkCRC32: true });
    const after = await JSZip.loadAsync(bytes, { checkCRC32: true });
    expect(before.file('xl/metadata.xml')).not.toBeNull();
    expect(after.file('xl/metadata.xml')).toBeNull();
    expect(Object.keys(after.files).sort()).toEqual(
      Object.keys(before.files)
        .filter((name) => name !== 'xl/metadata.xml')
        .sort(),
    );
    const parser = new DOMParser();
    for (const name of Object.keys(after.files)) {
      const original = await before.file(name)!.async('uint8array');
      const saved = await after.file(name)!.async('uint8array');
      if (name === 'xl/styles.xml') {
        const originalStyles = new TextDecoder().decode(original);
        expect(originalStyles.match(/<scheme val="minor"\/>/gu)).toHaveLength(1);
        expect(saved).toEqual(
          new TextEncoder().encode(originalStyles.replace('<scheme val="minor"/>', '')),
        );
        continue;
      }
      if (name !== 'xl/_rels/workbook.xml.rels' && name !== '[Content_Types].xml') {
        expect(saved, name).toEqual(original);
        continue;
      }
      const originalXml = parser.parseFromString(new TextDecoder().decode(original));
      const savedXml = parser.parseFromString(new TextDecoder().decode(saved));
      const metadataNodes = Array.from(originalXml.documentElement.childNodes).filter(
        (node) =>
          node.nodeType === 1 &&
          (node as Element).getAttribute(name.endsWith('.rels') ? 'Type' : 'ContentType') ===
            (name.endsWith('.rels')
              ? 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata'
              : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml'),
      );
      expect(metadataNodes).toHaveLength(1);
      originalXml.documentElement.removeChild(metadataNodes[0]!);
      expect(savedXml.toString()).toBe(originalXml.toString());
    }
    for (const [name, targetPrefix] of [
      ['_rels/.rels', ''],
      ['xl/_rels/workbook.xml.rels', 'xl/'],
    ]) {
      const document = parser.parseFromString(await after.file(name!)!.async('string'));
      for (const relationship of Array.from(document.getElementsByTagName('Relationship'))) {
        expect(after.file(`${targetPrefix}${relationship.getAttribute('Target')}`)).not.toBeNull();
      }
    }
    const types = parser.parseFromString(await after.file('[Content_Types].xml')!.async('string'));
    for (const override of Array.from(types.getElementsByTagName('Override'))) {
      expect(after.file(override.getAttribute('PartName')!.slice(1))).not.toBeNull();
    }
    expect(readXlsxRange(bytes, 'scalar.xlsx', '合并结果', 'A1:E2').rows).toEqual([
      ['00042', new Date('2024-02-29T12:34:56.000Z'), 0, false, '=1+1'],
    ]);
  });

  it('keeps every fresh scalar cell on explicit Calibri font0 without changing other font declarations', async () => {
    const bytes = serializeSheetBatchXlsx(
      ['ID', 'Name', 'Amount', 'Active', 'Created', 'Note', 'Text', 'Zero', 'Formula', 'Unicode'],
      [
        [
          '00042',
          'Ada',
          4.5,
          true,
          new Date('2024-02-29T12:34:56.000Z'),
          'line 1\nline 2',
          'plain',
          0,
          '=1+1',
          '中文 😀',
        ],
        [
          '00043',
          'Lin',
          -1,
          false,
          new Date('2026-11-28T07:08:09.000Z'),
          'fontId="9" <font/>',
          ' spaced ',
          0,
          '@SUM(A1)',
          '汉字',
        ],
        ['00044', 'Jo', 2, true, new Date('2024-02-29T12:34:56.007Z'), 'end', 'text', 0, '+2', 'é'],
      ],
    );
    const zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
    const stylesXml = await zip.file('xl/styles.xml')!.async('string');
    expect(stylesXml).toContain(
      '<fonts count="1"><font><sz val="12"/><color theme="1"/><name val="Calibri"/><family val="2"/></font></fonts>',
    );
    const parser = new DOMParser();
    const styles = parser.parseFromString(stylesXml);
    expect(styles.getElementsByTagName('font')).toHaveLength(1);
    expect(styles.getElementsByTagName('scheme')).toHaveLength(0);
    expect(styles.getElementsByTagName('charset')).toHaveLength(0);
    const xfs = Array.from(styles.getElementsByTagName('cellXfs')[0]!.childNodes).filter(
      (node): node is Element => node.nodeType === 1,
    );
    expect(xfs).toHaveLength(4);
    expect(xfs.map((xf) => xf.getAttribute('fontId'))).toEqual(['0', '0', '0', '0']);
    expect(xfs[3]!.getElementsByTagName('alignment')[0]!.getAttribute('wrapText')).toBe('1');
    const sheet = parser.parseFromString(
      await zip.file('xl/worksheets/sheet1.xml')!.async('string'),
    );
    const cells = Array.from(sheet.getElementsByTagName('c'));
    expect(cells).toHaveLength(40);
    for (const cell of cells) {
      expect(xfs[Number(cell.getAttribute('s') || 0)]?.getAttribute('fontId')).toBe('0');
    }
  });

  it('wraps the clipped formula-like text with a taller row while preserving scalar values and column widths', async () => {
    const literal = '=HYPERLINK("https://example.invalid","literal")';
    const date = new Date('2024-02-29T12:34:56.007Z');
    const rows = Object.freeze([
      Object.freeze(['short', 0, false, date, '00042', 'plain']),
      Object.freeze(['next', -1, true, date, '00043', literal]),
    ]);
    const bytes = serializeSheetBatchXlsx(
      ['Name', 'Amount', 'Active', 'Created', 'ID', 'Note'],
      rows,
    );
    const zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
    const parser = new DOMParser();
    const sheet = parser.parseFromString(
      await zip.file('xl/worksheets/sheet1.xml')!.async('string'),
    );
    const styles = parser.parseFromString(await zip.file('xl/styles.xml')!.async('string'));
    const cells = Array.from(sheet.getElementsByTagName('c'));
    const xfs = styles.getElementsByTagName('cellXfs')[0]!.getElementsByTagName('xf');
    const note = cells.find((cell) => cell.getAttribute('r') === 'F3')!;
    const wrapped = xfs[Number(note.getAttribute('s'))]!;
    expect(wrapped.getAttribute('fontId')).toBe('0');
    expect(wrapped.getAttribute('numFmtId')).toBe('0');
    expect(wrapped.getAttribute('applyAlignment')).toBe('1');
    expect(wrapped.getElementsByTagName('alignment')[0]!.getAttribute('wrapText')).toBe('1');
    expect(wrapped.getElementsByTagName('alignment')[0]!.getAttribute('vertical')).toBe('top');
    expect(
      Array.from(sheet.getElementsByTagName('row'))
        .find((r) => r.getAttribute('r') === '3')!
        .getAttribute('ht'),
    ).toBe('39');
    expect(
      Array.from(sheet.getElementsByTagName('row'))
        .find((r) => r.getAttribute('r') === '2')!
        .getAttribute('ht'),
    ).toBe('');
    expect(Array.from(sheet.getElementsByTagName('col')).at(-1)!.getAttribute('width')).toBe(
      '32.83203125',
    );
    for (const address of ['B3', 'C3', 'D3', 'E3']) {
      const cell = cells.find((entry) => entry.getAttribute('r') === address)!;
      expect(
        xfs[Number(cell.getAttribute('s') || 0)]!.getElementsByTagName('alignment'),
      ).toHaveLength(0);
    }
    expect(sheet.getElementsByTagName('f')).toHaveLength(0);
    expect(styles.getElementsByTagName('font')).toHaveLength(1);
    expect(styles.getElementsByTagName('charset')).toHaveLength(0);
    expect(styles.getElementsByTagName('scheme')).toHaveLength(0);
    for (const name of Object.keys(zip.files).filter((name) => name.endsWith('.rels'))) {
      expect(await zip.file(name)!.async('string')).not.toMatch(
        /TargetMode="External"|hyperlink/iu,
      );
    }
    expect(readXlsxRange(bytes, 'readable.xlsx', '合并结果', 'A1:F3').rows).toEqual(rows);
  });

  it.each([
    ['中文', '汉'.repeat(20), true, '39'],
    ['other wide capitals', 'ADGHNOQUV'.repeat(3) + 'ZZ', true, '39'],
    ['ordinary filename', 'amount-number.xlsx', false, ''],
    ['全宽', 'Ａ'.repeat(10), true, '39'],
    ['tab', 'a\tb'.repeat(4), true, '39'],
    ['CRLF/CR/LF with a trailing blank line', 'first\r\nsecond\rlast\n', true, '75'],
    ['ASCII fitting its width', 'x'.repeat(20), false, ''],
    ['combining marks', 'e\u0301'.repeat(10), false, ''],
  ])('estimates %s without changing any original text', async (_name, value, wrap, height) => {
    const bytes = serializeSheetBatchXlsx(['Value'], [[value]]);
    const zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
    const parser = new DOMParser();
    const sheet = parser.parseFromString(
      await zip.file('xl/worksheets/sheet1.xml')!.async('string'),
    );
    const styles = parser.parseFromString(await zip.file('xl/styles.xml')!.async('string'));
    const cell = Array.from(sheet.getElementsByTagName('c')).find(
      (c) => c.getAttribute('r') === 'A2',
    )!;
    const xf = styles.getElementsByTagName('cellXfs')[0]!.getElementsByTagName('xf')[
      Number(cell.getAttribute('s') || 0)
    ]!;
    expect(xf.getElementsByTagName('alignment').length).toBe(wrap ? 1 : 0);
    expect(
      Array.from(sheet.getElementsByTagName('row'))
        .find((r) => r.getAttribute('r') === '2')!
        .getAttribute('ht'),
    ).toBe(height);
    // Check storage separately so a matching reader bug cannot hide a rewrite.
    const storedText = cell
      .getElementsByTagName('v')[0]!
      .textContent!.replace(/_x([\da-fA-F]{4})_/gu, (_match, code: string) =>
        String.fromCharCode(Number.parseInt(code, 16)),
      );
    expect(storedText).toBe(value);
    expect(readXlsxRange(bytes, 'text.xlsx', '合并结果', 'A1:A2').rows).toEqual([[value]]);
  });

  it('wraps runs of wide letters beside populated cells without altering the text', async () => {
    const rows = [
      ['W'.repeat(30), 'RIGHT'],
      ['M'.repeat(26) + 'ENDM', 'SIDE'],
      ['0'.repeat(30), 'TAIL'],
    ];
    const { bytes, longTextCells } = prepareSheetBatchXlsx(['内容', '邻列'], rows, {
      a4Print: true,
    });
    expect(longTextCells).toEqual([]);
    expect(readXlsxRange(bytes, 'wide.xlsx', '合并结果', 'A1:B4').rows).toEqual(rows);
    const zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
    const sheet = new DOMParser().parseFromString(
      await zip.file('xl/worksheets/sheet1.xml')!.async('string'),
    );
    const cells = Array.from(sheet.getElementsByTagName('c'));
    expect(
      cells.filter((cell) => cell.hasAttribute('s')).map((cell) => cell.getAttribute('r')),
    ).toEqual(['A2', 'A3']);
    expect(
      Array.from(sheet.getElementsByTagName('row')).map((row) => row.getAttribute('ht')),
    ).toEqual(['', '39', '39', '']);
  });

  it('reports each cell that exceeds the row height cap, including headers and blank lines', async () => {
    const fits = Array(22).fill('一').join('\n');
    const exceeds = `${fits}\n`;
    const special = ' 文字🟢\t\n' + Array(30).fill('二').join('\n') + '\n末行END32 ';
    const headers = ['备注', exceeds];
    const rows = [
      [fits, '普通'],
      [special, exceeds],
      ['普通', '尾'],
    ];
    const { bytes, longTextCells } = prepareSheetBatchXlsx(headers, rows);
    expect(longTextCells).toEqual([
      { address: 'B1', text: exceeds },
      { address: 'A3', text: special },
      { address: 'B3', text: exceeds },
    ]);
    expect(readXlsxRange(bytes, 'long.xlsx', '合并结果', 'A1:B4')).toMatchObject({
      sourceHeaders: headers,
      rows,
    });
    const zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
    const sheet = new DOMParser().parseFromString(
      await zip.file('xl/worksheets/sheet1.xml')!.async('string'),
    );
    expect(
      Array.from(sheet.getElementsByTagName('row')).map((row) => row.getAttribute('ht')),
    ).toEqual(['409.5', '399', '409.5', '']);
  });

  it('keeps ordinary A4 identical and compacts only bounded long cells when requested', async () => {
    const lines = (n: number) => Array.from({ length: n }, (_, i) => `项目${i + 1}`).join('\n');
    const columns = ['原值', '新值', '日期', `${lines(22)}\n`];
    const date = new Date('2024-02-29T12:34:56.007Z');
    const rows = [
      ['00042', '', date, false],
      [` =1+1\n${lines(31)} `, `第一行\n\n${lines(21)}`, date, '邻列'],
      [lines(22), lines(33), date, 'x'.repeat(32_767)],
    ];
    const ordinary = prepareSheetBatchXlsx(columns, rows, { a4Print: true });
    const compact = prepareSheetBatchXlsx(columns, rows, { a4Print: 'compact' });
    expect(compact.longTextCells).toEqual(ordinary.longTextCells);
    expect(compact.longTextCells.map((cell) => cell.address)).toEqual([
      'D1',
      'A3',
      'B3',
      'B4',
      'D4',
    ]);
    expect(readXlsxRange(compact.bytes, 'compact.xlsx', '合并结果', 'A1:D4')).toMatchObject({
      sourceHeaders: columns,
      rows,
    });
    const parse = async (bytes: ArrayBuffer) => {
      const zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
      const parser = new DOMParser();
      return {
        sheet: parser.parseFromString(await zip.file('xl/worksheets/sheet1.xml')!.async('string')),
        styles: parser.parseFromString(await zip.file('xl/styles.xml')!.async('string')),
      };
    };
    const original = await parse(ordinary.bytes);
    expect(original.styles.getElementsByTagName('font')).toHaveLength(1);
    expect(original.sheet.getElementsByTagName('pageMargins')).toHaveLength(0);
    const { sheet, styles } = await parse(compact.bytes);
    expect(sheet.getElementsByTagName('f')).toHaveLength(0);
    expect(sheet.getElementsByTagName('pageMargins')[0]!.getAttribute('left')).toBe('0.25');
    expect(sheet.getElementsByTagName('pageSetup')[0]!.hasAttribute('fitToWidth')).toBe(false);
    expect(Array.from(sheet.getElementsByTagName('row'), (r) => r.getAttribute('ht'))).toEqual([
      '409.5',
      '18',
      '409.5',
      '409.5',
    ]);
    expect(Array.from(sheet.getElementsByTagName('col'), (c) => c.getAttribute('width'))).toEqual([
      '11',
      '11',
      '27',
      '33',
    ]);
    expect(Array.from(styles.getElementsByTagName('sz'), (s) => s.getAttribute('val'))).toEqual([
      '12',
      '9.5',
    ]);
    const xfs = styles.getElementsByTagName('cellXfs')[0]!.getElementsByTagName('xf');
    const smaller: string[] = [];
    for (const cell of Array.from(sheet.getElementsByTagName('c'))) {
      const xf = xfs[Number(cell.getAttribute('s') || 0)]!;
      if (xf.getAttribute('fontId') === '0') continue;
      expect(xf.getAttribute('fontId')).toBe('1');
      expect(xf.getAttribute('applyFont')).toBe('1');
      expect(xf.getElementsByTagName('alignment')[0]!.getAttribute('wrapText')).toBe('1');
      expect(xf.getElementsByTagName('alignment')[0]!.getAttribute('vertical')).toBe('top');
      smaller.push(cell.getAttribute('r')!);
    }
    expect(smaller).toEqual(['D1', 'A3', 'B3']);
    expect(compact.compactedCount).toBe(3);
    expect(() =>
      prepareSheetBatchXlsx(['X'], [['x'.repeat(32_768)]], { a4Print: 'compact' }),
    ).toThrow('32767');
  });

  it('sizes each multiline column by the widest printed line, keeping neighboring log columns on the page', async () => {
    const lines = Array(31).fill('项目01').concat('末行END32').join('\r\n');
    const columns = [
      '来源文件',
      '来源工作表',
      '来源范围',
      '原始记录号',
      '列名',
      '原值',
      '新值',
      '规则',
    ];
    const rows = [['wide.csv', '', '', 3, '内容', ` ${lines} `, lines, '去除文本首尾空格']];
    const result = prepareSheetBatchXlsx(columns, rows, { a4Print: 'compact' });
    expect(result.compactedCount).toBe(2);
    expect(result.longTextCells.map((cell) => cell.address)).toEqual(['F2', 'G2']);
    const zip = await JSZip.loadAsync(result.bytes, { checkCRC32: true });
    const xml = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    const sheet = new DOMParser().parseFromString(xml);
    expect(Array.from(sheet.getElementsByTagName('col'), (c) => c.getAttribute('width'))).toEqual([
      '11',
      '11',
      '11',
      '11',
      '11',
      '13',
      '12',
      '11',
    ]);
    expect(sheet.getElementsByTagName('pageSetup')[0]!.getAttribute('orientation')).toBe(
      'landscape',
    );
    expect(sheet.getElementsByTagName('pageSetup')[0]!.hasAttribute('fitToWidth')).toBe(false);
  });

  it('keeps a single font when fixed dimensions are requested without any compactable text', async () => {
    const bytes = serializeSheetBatchXlsx(
      ['编号', '内容'],
      [
        ['001', '甲\n乙'],
        ['002', ''],
      ],
      { a4Print: 'compact' },
    );
    const zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
    expect(await zip.file('xl/styles.xml')!.async('string')).toContain('<fonts count="1">');
    const xml = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    expect(xml).toContain('width="11"');
    expect(xml).toContain('ht="18"');
    expect(xml).toContain('ht="39"');
    expect(xml).toContain('fitToWidth="1"');
    expect(xml).toContain('<c r="B3" t="str"><v></v></c>');
  });

  it('wraps long headers and caps row height without truncating the maximum supported text', async () => {
    const header = '很长的表头'.repeat(10);
    const text = 'x'.repeat(32_767);
    const bytes = serializeSheetBatchXlsx([header], [[text]]);
    const zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
    const sheet = new DOMParser().parseFromString(
      await zip.file('xl/worksheets/sheet1.xml')!.async('string'),
    );
    const rowNodes = Array.from(sheet.getElementsByTagName('row'));
    expect(rowNodes[0]!.getAttribute('ht')).toBe('75');
    expect(rowNodes[1]!.getAttribute('ht')).toBe('409.5');
    const imported = readXlsxRange(bytes, 'long.xlsx', '合并结果', 'A1:A2');
    expect(imported.sourceHeaders).toEqual([header]);
    expect(imported.rows).toEqual([[text]]);
    expect(() => serializeSheetBatchXlsx(['Value'], [['x'.repeat(32_768)]])).toThrow('32767');
  });

  it.each([
    'missing cell',
    'duplicate cell',
    'changed cell type',
    'unexpected pre-existing alignment',
  ])('refuses text wrapping for unexpected fresh writer output: %s', (scenario) => {
    const originalWrite = XLSX.write;
    const writer = vi.spyOn(XLSX, 'write').mockImplementation((workbook, options) => {
      const raw = originalWrite(workbook, options);
      const zip = XLSX.CFB.read(new Uint8Array(raw), { type: 'buffer' });
      const part =
        scenario === 'unexpected pre-existing alignment'
          ? 'xl/styles.xml'
          : 'xl/worksheets/sheet1.xml';
      const entry = XLSX.CFB.find(zip, `/${part}`);
      const original = new TextDecoder().decode(entry.content);
      const changed =
        scenario === 'missing cell'
          ? original.replace(/<c r="A2"[^>]*>[\s\S]*?<\/c>/u, '')
          : scenario === 'duplicate cell'
            ? original.replace(/<c r="A2"[^>]*>[\s\S]*?<\/c>/u, '$&$&')
            : scenario === 'changed cell type'
              ? original.replace('<c r="A2" t="str">', '<c r="A2">')
              : original.replace(
                  /(<cellXfs count="\d+">)<xf([^>]*)\/>/u,
                  '$1<xf$2><alignment wrapText="1"/></xf>',
                );
      expect(changed).not.toBe(original);
      entry.content = new TextEncoder().encode(changed);
      entry.size = entry.content.byteLength;
      return XLSX.CFB.write(zip, { type: 'array', fileType: 'zip', compression: true });
    });
    try {
      expect(() => serializeSheetBatchXlsx(['Value'], [['x'.repeat(100)]])).toThrow(
        scenario === 'unexpected pre-existing alignment'
          ? 'XLSX 输出字体结构与预期不符'
          : 'XLSX 输出文本布局与预期不符',
      );
    } finally {
      writer.mockRestore();
    }
  });

  it.each([
    {
      name: 'missing font collection',
      part: 'xl/styles.xml',
      change: (xml: string) => xml.replace(/<fonts\b[^>]*>[\s\S]*?<\/fonts>/u, ''),
    },
    {
      name: 'duplicate font collection',
      part: 'xl/styles.xml',
      change: (xml: string) => xml.replace(/<fonts\b[^>]*>[\s\S]*?<\/fonts>/u, '$&$&'),
    },
    {
      name: 'incorrect font count',
      part: 'xl/styles.xml',
      change: (xml: string) => xml.replace('<fonts count="1">', '<fonts count="2">'),
    },
    {
      name: 'additional font',
      part: 'xl/styles.xml',
      change: (xml: string) =>
        xml
          .replace('<fonts count="1">', '<fonts count="2">')
          .replace('</fonts>', '<font/></fonts>'),
    },
    {
      name: 'unknown font attribute',
      part: 'xl/styles.xml',
      change: (xml: string) => xml.replace('<font>', '<font unknown="1">'),
    },
    {
      name: 'missing font size',
      part: 'xl/styles.xml',
      change: (xml: string) => xml.replace('<sz val="12"/>', ''),
    },
    {
      name: 'changed typeface',
      part: 'xl/styles.xml',
      change: (xml: string) => xml.replace('<name val="Calibri"/>', '<name val="Arial"/>'),
    },
    {
      name: 'changed theme scheme',
      part: 'xl/styles.xml',
      change: (xml: string) => xml.replace('<scheme val="minor"/>', '<scheme val="major"/>'),
    },
    {
      name: 'missing theme scheme',
      part: 'xl/styles.xml',
      change: (xml: string) => xml.replace('<scheme val="minor"/>', ''),
    },
    {
      name: 'duplicate theme scheme',
      part: 'xl/styles.xml',
      change: (xml: string) => xml.replace('<scheme val="minor"/>', '$&$&'),
    },
    {
      name: 'unknown font child',
      part: 'xl/styles.xml',
      change: (xml: string) => xml.replace('</font>', '<charset val="134"/></font>'),
    },
    {
      name: 'extra stylesheet declaration',
      part: 'xl/styles.xml',
      change: (xml: string) => xml.replace('</styleSheet>', '<extLst/></styleSheet>'),
    },
    {
      name: 'incorrect number format count',
      part: 'xl/styles.xml',
      change: (xml: string) => xml.replace(/<numFmts count="\d+">/u, '<numFmts count="999">'),
    },
    {
      name: 'unknown number format attribute',
      part: 'xl/styles.xml',
      change: (xml: string) => xml.replace('<numFmt numFmtId=', '<numFmt unknown="1" numFmtId='),
    },
    {
      name: 'duplicate number format identity with matching count',
      part: 'xl/styles.xml',
      change: (xml: string) =>
        xml
          .replace(
            /<numFmts count="(\d+)">/u,
            (_tag, count: string) => `<numFmts count="${Number(count) + 1}">`,
          )
          .replace(/<numFmt\b[^>]*\/>/u, '$&$&'),
    },
    {
      name: 'cell style font reference',
      part: 'xl/styles.xml',
      change: (xml: string) =>
        xml.replace(/(<cellXfs count="\d+"><xf[^>]*?)fontId="0"/u, '$1fontId="1"'),
    },
    {
      name: 'base style font reference',
      part: 'xl/styles.xml',
      change: (xml: string) =>
        xml.replace(/(<cellStyleXfs count="1"><xf[^>]*?)fontId="0"/u, '$1fontId="1"'),
    },
    {
      name: 'unknown cell style declaration',
      part: 'xl/styles.xml',
      change: (xml: string) => xml.replace(/(<cellXfs count="\d+"><xf) /u, '$1 applyFont="1" '),
    },
    {
      name: 'incorrect cell style count',
      part: 'xl/styles.xml',
      change: (xml: string) => xml.replace('<cellXfs count="2">', '<cellXfs count="3">'),
    },
    {
      name: 'missing cell styles',
      part: 'xl/styles.xml',
      change: (xml: string) => xml.replace(/<cellXfs\b[^>]*>[\s\S]*?<\/cellXfs>/u, ''),
    },
    {
      name: 'duplicate cell style identity with matching count',
      part: 'xl/styles.xml',
      change: (xml: string) =>
        xml
          .replace(
            /<cellXfs count="(\d+)">/u,
            (_tag, count: string) => `<cellXfs count="${Number(count) + 1}">`,
          )
          .replace(/(<cellXfs count="\d+">)(<xf\b[^>]*\/>)/u, '$1$2$2'),
    },
    {
      name: 'undeclared cell number format reference',
      part: 'xl/styles.xml',
      change: (xml: string) =>
        xml.replace(/<xf numFmtId="[1-9]\d*" fontId="0"/u, '<xf numFmtId="999" fontId="0"'),
    },
    {
      name: 'unknown cell style reference',
      part: 'xl/worksheets/sheet1.xml',
      change: (xml: string) => xml.replace('<c r="A2"', '<c r="A2" s="9"'),
    },
    {
      name: 'malformed cell style reference',
      part: 'xl/worksheets/sheet1.xml',
      change: (xml: string) => xml.replace('<c r="A2"', '<c r="A2" s="unknown"'),
    },
    {
      name: 'unexpected row style reference',
      part: 'xl/worksheets/sheet1.xml',
      change: (xml: string) => xml.replace('<row r="2">', '<row r="2" s="1">'),
    },
    {
      name: 'unexpected column style reference',
      part: 'xl/worksheets/sheet1.xml',
      change: (xml: string) => xml.replace('<col min=', '<col style="1" min='),
    },
    {
      name: 'prefixed cell declaration',
      part: 'xl/worksheets/sheet1.xml',
      change: (xml: string) => xml.replace('<c r="A2"', '<x:c r="A2"'),
    },
    {
      name: 'unknown worksheet font consumer',
      part: 'xl/worksheets/sheet1.xml',
      change: (xml: string) => xml.replace('</worksheet>', '<extLst/></worksheet>'),
    },
  ])('refuses default-font cleanup for unexpected writer output: $name', ({ part, change }) => {
    const originalWrite = XLSX.write;
    const writer = vi.spyOn(XLSX, 'write').mockImplementation((workbook, options) => {
      const raw = originalWrite(workbook, options);
      const zip = XLSX.CFB.read(new Uint8Array(raw), { type: 'buffer' });
      const entry = XLSX.CFB.find(zip, `/${part}`);
      const original = new TextDecoder().decode(entry.content);
      const changed = change(original);
      expect(changed).not.toBe(original);
      entry.content = new TextEncoder().encode(changed);
      entry.size = entry.content.byteLength;
      return XLSX.CFB.write(zip, { type: 'array', fileType: 'zip', compression: true });
    });
    try {
      expect(() =>
        serializeSheetBatchXlsx(
          ['Value', 'Created'],
          [['x', new Date('2024-02-29T12:34:56.000Z')]],
        ),
      ).toThrow('XLSX 输出字体结构与预期不符，无法安全移除默认字体的主题绑定');
    } finally {
      writer.mockRestore();
    }
  });

  it('refuses default-font cleanup when generated styles contain invalid UTF-8', () => {
    const originalWrite = XLSX.write;
    const writer = vi.spyOn(XLSX, 'write').mockImplementation((workbook, options) => {
      const raw = originalWrite(workbook, options);
      const zip = XLSX.CFB.read(new Uint8Array(raw), { type: 'buffer' });
      const entry = XLSX.CFB.find(zip, '/xl/styles.xml');
      entry.content = new Uint8Array([...entry.content, 0xc3, 0x28]);
      entry.size = entry.content.byteLength;
      return XLSX.CFB.write(zip, { type: 'array', fileType: 'zip', compression: true });
    });
    try {
      expect(() => serializeSheetBatchXlsx(['Value'], [['x']])).toThrow(TypeError);
    } finally {
      writer.mockRestore();
    }
  });

  it('writes matching local and central ZIP headers without inventing package timestamps', () => {
    const bytes = new Uint8Array(
      serializeSheetBatchXlsx(
        ['Created', 'Value'],
        [[new Date('2024-02-29T12:34:56.007Z'), '=1+1']],
      ),
    );
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const end = bytes.length - 22;
    expect(view.getUint32(end, true)).toBe(0x06054b50);
    expect(view.getUint16(end + 20, true)).toBe(0);
    const count = view.getUint16(end + 10, true);
    expect(count).toBe(9);
    let cursor = view.getUint32(end + 16, true);
    for (let index = 0; index < count; index++) {
      expect(view.getUint32(cursor, true)).toBe(0x02014b50);
      const local = view.getUint32(cursor + 42, true);
      expect(view.getUint32(local, true)).toBe(0x04034b50);
      // Version, flags, compression, timestamp, CRC and sizes must all agree.
      expect(bytes.slice(local + 4, local + 26)).toEqual(bytes.slice(cursor + 6, cursor + 28));
      expect(view.getUint32(local + 10, true)).toBe(0);
      expect(view.getUint32(cursor + 12, true)).toBe(0);
      const nameLength = view.getUint16(cursor + 28, true);
      expect(view.getUint16(local + 26, true)).toBe(nameLength);
      expect(bytes.slice(local + 30, local + 30 + nameLength)).toEqual(
        bytes.slice(cursor + 46, cursor + 46 + nameLength),
      );
      cursor +=
        46 + nameLength + view.getUint16(cursor + 30, true) + view.getUint16(cursor + 32, true);
    }
    expect(cursor).toBe(end);
  });

  it.each([
    'changed metadata',
    'cell metadata consumer',
    'value metadata consumer',
    'formula consumer',
    'unknown part',
    'missing metadata part',
    'changed metadata relationship',
    'duplicate metadata relationship',
    'duplicate metadata content type',
    'missing metadata content type',
  ])('refuses metadata cleanup for unexpected writer output: %s', (scenario) => {
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet([['Value'], ['x']]), '合并结果');
    const raw = XLSX.write(workbook, { bookType: 'xlsx', type: 'array', compression: true });
    const zip = XLSX.CFB.read(new Uint8Array(raw), { type: 'buffer' });
    const changeXml = (name: string, change: (value: string) => string) => {
      const entry = XLSX.CFB.find(zip, `/${name}`);
      const content = new TextEncoder().encode(change(new TextDecoder().decode(entry.content)));
      entry.content = content;
      entry.size = content.byteLength;
    };
    if (scenario === 'changed metadata') {
      changeXml('xl/metadata.xml', (value) => value.replace('fDynamic="1"', 'fDynamic="0"'));
    } else if (scenario === 'cell metadata consumer' || scenario === 'value metadata consumer') {
      changeXml('xl/worksheets/sheet1.xml', (value) =>
        value.replace('<c r="A2"', `<c r="A2" ${scenario.startsWith('cell') ? 'cm' : 'vm'}="1"`),
      );
    } else if (scenario === 'formula consumer') {
      changeXml('xl/worksheets/sheet1.xml', (value) =>
        value.replace('<v>x</v>', '<f>1+1</f><v>x</v>'),
      );
    } else if (scenario === 'unknown part') {
      XLSX.CFB.utils.cfb_add(zip, '/xl/unknown.xml', new TextEncoder().encode('<unknown/>'));
    } else if (scenario === 'missing metadata part') {
      expect(XLSX.CFB.utils.cfb_del(zip, '/xl/metadata.xml')).toBe(true);
    } else if (scenario === 'changed metadata relationship') {
      changeXml('xl/_rels/workbook.xml.rels', (value) =>
        value.replace('Target="metadata.xml"', 'Target="./metadata.xml"'),
      );
    } else if (scenario === 'duplicate metadata relationship') {
      changeXml('xl/_rels/workbook.xml.rels', (value) =>
        value.replace(
          '</Relationships>',
          '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/></Relationships>',
        ),
      );
    } else if (scenario === 'duplicate metadata content type') {
      changeXml('[Content_Types].xml', (value) =>
        value.replace(
          '</Types>',
          `${value.match(/<Override PartName="\/xl\/metadata\.xml"[^>]*\/>/u)![0]}</Types>`,
        ),
      );
    } else {
      changeXml('[Content_Types].xml', (value) =>
        value.replace(/<Override PartName="\/xl\/metadata\.xml"[^>]*\/>/u, ''),
      );
    }
    const unexpected = XLSX.CFB.write(zip, { type: 'array', fileType: 'zip', compression: true });
    const writer = vi.spyOn(XLSX, 'write').mockReturnValue(unexpected);
    try {
      expect(() => serializeSheetBatchXlsx(['Value'], [['x']])).toThrow(
        'XLSX 输出结构与预期不符，无法安全移除未使用的动态数组元数据',
      );
    } finally {
      writer.mockRestore();
    }
  });

  it.each([
    ['2026-11-28T07:08:09.000Z', '2026-11-28 07:08:09', 'yyyy\\-mm\\-dd\\ hh:mm:ss'],
    ['2024-03-01T00:00:00.000Z', '2024-03-01 00:00:00', 'yyyy\\-mm\\-dd\\ hh:mm:ss'],
    ['2024-02-29T12:34:56.007Z', '2024-02-29 12:34:56.007', 'yyyy\\-mm\\-dd\\ hh:mm:ss.000'],
    ['2024-02-29T23:59:59.999Z', '2024-02-29 23:59:59.999', 'yyyy\\-mm\\-dd\\ hh:mm:ss.000'],
    ['9999-12-31T00:00:00.000Z', '9999-12-31 00:00:00', 'yyyy\\-mm\\-dd\\ hh:mm:ss'],
  ])(
    'exports the full date-time display for %s without changing its value',
    (iso, display, format) => {
      const date = new Date(iso);
      const bytes = serializeSheetBatchXlsx(['Created'], [[date]]);
      const stored = XLSX.read(bytes, {
        type: 'array',
        cellDates: true,
        cellNF: true,
        UTC: true,
      }).Sheets['合并结果']!;

      expect(stored.A2).toMatchObject({ t: 'd', v: date, z: format, w: display });
      expect(readXlsxRange(bytes, 'output.xlsx', '合并结果', 'A1:A2').rows).toEqual([[date]]);
    },
  );

  it('stores native numeric dates with formats while preserving text, blanks, and source values', async () => {
    const dates = [
      new Date('2024-02-29T12:34:56.000Z'),
      new Date('2026-11-28T07:08:09.000Z'),
      new Date('2024-03-01T00:00:00.000Z'),
      new Date('2024-02-29T12:34:56.007Z'),
      new Date('2024-02-29T23:59:59.999Z'),
    ];
    const notes = ['=1+1', '+2', '-3', '@SUM(A1)', '\t=HYPERLINK("https://example.com")'];
    const rows = Object.freeze(
      dates.map((date, index) =>
        Object.freeze([date, '00042', 0, false, notes[index]!, '', null, undefined]),
      ),
    );
    const originalTimes = dates.map((date) => date.getTime());
    const bytes = serializeSheetBatchXlsx(
      ['Created', 'ID', 'Amount', 'Enabled', 'Note', 'Empty', 'Null', 'Missing'],
      rows,
    );
    const zip = await JSZip.loadAsync(bytes);
    const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    const stylesXml = await zip.file('xl/styles.xml')!.async('string');
    const parser = new DOMParser();
    const sheet = parser.parseFromString(sheetXml, 'application/xml');
    const styles = parser.parseFromString(stylesXml, 'application/xml');
    const cells = Array.from(sheet.getElementsByTagName('c'));
    const formats = Array.from(styles.getElementsByTagName('numFmt'));
    const cellFormats = styles.getElementsByTagName('cellXfs')[0]!.getElementsByTagName('xf');
    const numeric = XLSX.read(bytes, { type: 'array', cellDates: false }).Sheets['合并结果']!;

    dates.forEach((date, index) => {
      const address = `A${index + 2}`;
      const cell = cells.find((entry) => entry.getAttribute('r') === address)!;
      expect(['', 'n']).toContain(cell.getAttribute('t'));
      const rawValue = cell.getElementsByTagName('v')[0]!.textContent!;
      expect(Number.isFinite(Number(rawValue))).toBe(true);
      expect(rawValue).not.toContain('T');
      expect(numeric[address]).toMatchObject({ t: 'n', v: Number(rawValue) });
      const formatId = cellFormats[Number(cell.getAttribute('s'))]!.getAttribute('numFmtId');
      expect(
        formats
          .find((format) => format.getAttribute('numFmtId') === formatId)
          ?.getAttribute('formatCode'),
      ).toBe(
        date.getUTCMilliseconds() === 0
          ? 'yyyy\\-mm\\-dd\\ hh:mm:ss'
          : 'yyyy\\-mm\\-dd\\ hh:mm:ss.000',
      );
    });
    expect(sheet.getElementsByTagName('f').length).toBe(0);
    expect(cells.some((cell) => cell.getAttribute('r') === 'F2')).toBe(true);
    expect(cells.some((cell) => ['G2', 'H2'].includes(cell.getAttribute('r') ?? ''))).toBe(false);
    expect(readXlsxRange(bytes, 'output.xlsx', '合并结果', 'A1:H6').rows).toEqual(
      rows.map((row) => [...row.slice(0, 6), undefined, undefined]),
    );
    expect(dates.map((date) => date.getTime())).toEqual(originalTimes);
    expect(rows[0]!.slice(5)).toEqual(['', null, undefined]);
  });

  it('keeps the two native-save regression dates bit-exact at 15-digit persistence precision', () => {
    const dates = [new Date('2024-02-29T12:34:56.000Z'), new Date('2026-11-28T07:08:09.000Z')];
    const before = dates.map((date) => date.getTime());
    const bytes = serializeSheetBatchXlsx(
      ['Created'],
      dates.map((date) => [date]),
    );
    const numeric = XLSX.read(bytes, { type: 'array', cellDates: false, cellNF: true }).Sheets[
      '合并结果'
    ]!;
    const expected = [45351.5242592593, 46354.2973263889];

    dates.forEach((date, index) => {
      const cell = numeric[`A${index + 2}`]!;
      expect(cell.t).toBe('n');
      expect(cell.v).toBe(expected[index]);
      // Reproduce the observed native decimal persistence without accepting an
      // epsilon, a rounded millisecond, a text date or a changed format.
      expect(Object.is(Number(Number(cell.v).toPrecision(15)), cell.v)).toBe(true);
      expect(cell.z).toBe('yyyy\\-mm\\-dd\\ hh:mm:ss');
      expect(XLSX.SSF.format(cell.z!, Number(cell.v))).toBe(
        date.toISOString().slice(0, 19).replace('T', ' '),
      );
    });
    expect(readXlsxRange(bytes, 'precision.xlsx', '合并结果', 'A1:A3').rows).toEqual(
      dates.map((date) => [date]),
    );
    expect(dates.map((date) => date.getTime())).toEqual(before);
  });

  it('preserves every millisecond within a representative second at native save precision', () => {
    const start = Date.parse('2024-02-29T12:34:56.000Z');
    const dates = Array.from({ length: 1000 }, (_, milliseconds) => new Date(start + milliseconds));
    const bytes = serializeSheetBatchXlsx(
      ['Created'],
      dates.map((date) => [date]),
    );
    const cells = XLSX.read(bytes, { type: 'array', cellDates: false, cellNF: true }).Sheets[
      '合并结果'
    ]!;

    dates.forEach((date, index) => {
      const cell = cells[`A${index + 2}`]!;
      expect(Object.is(Number(Number(cell.v).toPrecision(15)), cell.v)).toBe(true);
      expect(XLSX.SSF.format(cell.z!, Number(cell.v))).toBe(
        date
          .toISOString()
          .slice(0, index === 0 ? 19 : 23)
          .replace('T', ' '),
      );
    });
    expect(readXlsxRange(bytes, 'milliseconds.xlsx', '合并结果', 'A1:A1001').rows).toEqual(
      dates.map((date) => [date]),
    );
  });

  it.each([
    '1900-01-01T00:00:00.000Z',
    '1900-02-28T00:00:00.000Z',
    '1900-02-28T23:59:59.999Z',
    '1900-03-01T00:00:00.000Z',
    '1969-12-31T23:59:59.999Z',
    '1970-01-01T00:00:00.001Z',
    '9999-12-31T00:00:00.000Z',
    '2024-03-10T09:59:59.007Z',
    '2024-11-03T09:00:00.001Z',
  ])(
    'round-trips %s to the exact millisecond without using the fictitious 1900 leap day',
    (iso) => {
      const date = new Date(iso);
      const bytes = serializeSheetBatchXlsx(['Created'], [[date]]);
      const numericWorkbook = XLSX.read(bytes, { type: 'array', cellDates: false, cellNF: true });
      const cell = numericWorkbook.Sheets['合并结果']!.A2!;
      expect(cell.t).toBe('n');
      expect(cell.v).toBeGreaterThanOrEqual(1);
      expect(Number(cell.v) >= 60 && Number(cell.v) < 61).toBe(false);
      expect(numericWorkbook.Workbook?.WBProps?.date1904).toBe(false);
      expect(
        XLSX.read(bytes, { type: 'array', cellDates: true, UTC: true }).Sheets['合并结果']!.A2,
      ).toMatchObject({ t: 'd', v: date });
      expect(readXlsxRange(bytes, 'output.xlsx', '合并结果', 'A1:A2').rows).toEqual([[date]]);
    },
  );

  it.each([
    [false, 45351.0000231481, 46354.297326388885],
    [true, 43889.0000231481, 44892.297326388885],
  ] as const)(
    'keeps external numeric dates exact through import and export (date1904=%s)',
    (date1904, first, second) => {
      const book = XLSX.utils.book_new();
      book.Workbook = { WBProps: { date1904 } };
      const z = 'yyyy-mm-dd hh:mm:ss.000';
      XLSX.utils.book_append_sheet(
        book,
        {
          '!ref': 'B3:D5',
          B3: { t: 's', v: 'Created' },
          C3: { t: 's', v: 'Amount' },
          D3: { t: 's', v: 'Formula' },
          B4: { t: 'n', v: first, z },
          B5: { t: 'n', v: second, z },
          C4: { t: 'n', v: first },
          C5: { t: 'n', v: second },
          D4: { t: 'n', v: first, z, f: 'B4' },
        },
        'Data',
      );
      const bytes = XLSX.write(book, { type: 'array', bookType: 'xlsx', bookSST: true });
      const input = readXlsxRange(bytes, 'external.xlsx', 'Data', 'B3:D5');
      const rows = [
        [new Date('2024-02-29T00:00:02.000Z'), first, '=B4'],
        [new Date('2026-11-28T07:08:09.000Z'), second, undefined],
      ];
      expect(input.rows).toStrictEqual(rows);
      const output = serializeSheetBatchXlsx(input.sourceHeaders, input.rows);
      const cells = XLSX.read(output, { type: 'array', cellDates: true, UTC: true }).Sheets[
        '合并结果'
      ]!;
      expect(cells.A2).toMatchObject({ t: 'd', v: rows[0]![0], w: '2024-02-29 00:00:02' });
      expect(cells.A3).toMatchObject({ t: 'd', v: rows[1]![0], w: '2026-11-28 07:08:09' });
      expect(cells.C2).toMatchObject({ t: 's', v: '=B4' });
    },
  );

  it('matches numeric and ISO dates across workbooks but keeps adjacent milliseconds distinct', async () => {
    const book = XLSX.utils.book_new();
    const z = 'yyyy-mm-dd hh:mm:ss.000';
    XLSX.utils.book_append_sheet(
      book,
      {
        '!ref': 'A1:A3',
        A1: { t: 's', v: 'When' },
        A2: { t: 'n', v: 45351.0000231481, z },
        A3: { t: 'n', v: 45351.9999999884, z },
      },
      'Data',
    );
    const bytes = XLSX.write(book, { type: 'array', bookType: 'xlsx' });
    const zip = await JSZip.loadAsync(bytes);
    const part = 'xl/worksheets/sheet1.xml';
    zip.file(
      part,
      (await zip.file(part)!.async('string'))
        .replace(/<c r="A2"[^>]*>.*?<\/c>/u, '<c r="A2" t="d"><v>2024-02-29T00:00:02.000Z</v></c>')
        .replace(/<c r="A3"[^>]*>.*?<\/c>/u, '<c r="A3" t="d"><v>2024-03-01T00:00:00.000Z</v></c>'),
    );
    const sources = [
      readXlsxRange(bytes, 'numeric.xlsx', 'Data', 'A1:A3'),
      readXlsxRange(await zip.generateAsync({ type: 'arraybuffer' }), 'iso.xlsx', 'Data', 'A1:A3'),
    ];
    const plan = createSheetBatchPlan(sources.map((entry) => mapXlsxRangeColumns(entry, ['When'])));
    const report = analyzeSheetBatchRecords(plan, {
      keyColumns: [0],
      requiredColumns: [],
      hasHeader: true,
      trimWhitespace: true,
      ignoreCase: false,
    });
    expect(report.findings).toMatchObject([
      {
        sourceLocation: 'iso.xlsx · Data!A1:A3 · 原始工作表行 2',
        firstSourceLocation: 'numeric.xlsx · Data!A1:A3 · 原始工作表行 2',
      },
    ]);
    expect(sources[0]!.rows[1]).toEqual([new Date('2024-02-29T23:59:59.999Z')]);
    expect(sources[1]!.rows[1]).toEqual([new Date('2024-03-01T00:00:00.000Z')]);
  });

  it.each([false, true])(
    'preserves early ISO dates alongside serials (date1904=%s)',
    (date1904) => {
      const book = XLSX.utils.book_new();
      book.Workbook = { WBProps: { date1904 } };
      const dates = ['1900-01-01', '1900-02-27', '1900-02-28', '1900-03-01'].map(
        (day) => new Date(`${day}T00:00:02.007Z`),
      );
      const sheet = XLSX.utils.aoa_to_sheet([['Date'], ...dates.map((date) => [date])], {
        cellDates: true,
        UTC: true,
      });
      sheet.A6 = { t: 'n', v: 60.5, z: 'yyyy-mm-dd hh:mm:ss' };
      sheet.B5 = { t: 's', v: 'Date' };
      sheet.B6 = { t: 'n', v: 59.999999999, z: 'yyyy-mm-dd hh:mm:ss.000' };
      sheet['!ref'] = 'A1:B6';
      XLSX.utils.book_append_sheet(book, sheet, 'Data');
      const bytes = XLSX.write(book, { type: 'array', bookType: 'xlsx', cellDates: true });
      const read = (range: string) => readXlsxRange(bytes, 'early.xlsx', 'Data', range).rows;
      expect(read('A1:A5')).toEqual(dates.map((date) => [date]));
      if (date1904) {
        expect(read('A5:B6')).toEqual([
          [new Date('1904-03-01T12:00:00.000Z'), new Date('1904-03-01T00:00:00.000Z')],
        ]);
      } else {
        expect(() => read('A5:A6')).toThrow('单元格 A6 的日期或时间序列无法还原');
        expect(() => read('B5:B6')).toThrow('单元格 B6 的日期或时间序列无法还原');
      }
    },
  );

  it('exports dates from a 1904 workbook in the 1900 system without shifting their instants', () => {
    const source = XLSX.utils.book_new();
    source.Workbook = { WBProps: { date1904: true } };
    XLSX.utils.book_append_sheet(
      source,
      {
        '!ref': 'A1:A3',
        A1: { t: 's', v: 'Created' },
        A2: { t: 'n', v: 0, z: 'yyyy-mm-dd hh:mm:ss' },
        A3: { t: 'n', v: 0.5, z: 'yyyy-mm-dd hh:mm:ss' },
      },
      'Data',
    );
    const bytes = XLSX.write(source, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
    const originalBytes = new Uint8Array(bytes).slice();
    const preview = readXlsxRange(bytes, '1904.xlsx', 'Data', 'A1:A3');
    const dates = [new Date('1904-01-01T00:00:00.000Z'), new Date('1904-01-01T12:00:00.000Z')];
    expect(preview.rows).toEqual(dates.map((date) => [date]));
    const output = serializeSheetBatchXlsx(preview.sourceHeaders, preview.rows);
    const stored = XLSX.read(output, { type: 'array', cellDates: false });
    expect(stored.Workbook?.WBProps?.date1904).toBe(false);
    expect(stored.Sheets['合并结果']!.A2).toMatchObject({ t: 'n', v: 1462 });
    expect(stored.Sheets['合并结果']!.A3).toMatchObject({ t: 'n', v: 1462.5 });
    expect(readXlsxRange(output, 'output.xlsx', '合并结果', 'A1:A3').rows).toEqual(preview.rows);
    expect(new Uint8Array(bytes)).toEqual(originalBytes);
  });

  it.each([
    '9999-12-31T00:00:00.001Z',
    '9999-12-31T12:00:00.000Z',
    '9999-12-31T23:59:59.999Z',
    '9999-12-30T23:59:59.999Z',
  ])(
    'rejects %s when a numeric date round-trip would hide an incorrect or empty display',
    (iso) => {
      const date = new Date(iso);
      const originalTime = date.getTime();
      const rows = Object.freeze([Object.freeze(['Ada', date])]);

      expect(() => serializeSheetBatchXlsx(['Name', 'Created'], rows)).toThrow(
        '第 2 行第 2 列的日期无法无损导出为 Excel 数值日期（日期时间显示与原值不一致）',
      );
      expect(date.getTime()).toBe(originalTime);
      expect(rows[0]).toEqual(['Ada', new Date(iso)]);
    },
  );

  it.each([
    new Date('1899-12-31T23:59:59.999Z'),
    new Date('+010000-01-01T00:00:00.000Z'),
    new Date(-8_640_000_000_000_000),
    new Date(8_640_000_000_000_000),
  ])('explicitly rejects dates outside lossless native XLSX support: %s', (date) => {
    expect(() => serializeSheetBatchXlsx(['Name', 'Created'], [['Ada', date]])).toThrow(
      '第 2 行第 2 列的日期无法无损导出为 Excel 数值日期',
    );
  });

  it('rejects an invalid Date with its output position', () => {
    expect(() =>
      serializeSheetBatchXlsx(['Name', 'Created'], [['Ada', new Date(Number.NaN)]]),
    ).toThrow('第 2 行第 2 列含无效日期');
  });

  it('keeps non-A1 worksheet addresses through mapping, analysis, and export provenance', () => {
    const workbook = XLSX.utils.book_new();
    const sheet: XLSX.WorkSheet = {};
    XLSX.utils.sheet_add_aoa(
      sheet,
      [
        ['Name', 'ID', 'Amount'],
        [' Ada ', '00042', 0],
        ['Lin', '00043', false],
      ],
      { origin: 'B3' },
    );
    XLSX.utils.book_append_sheet(workbook, sheet, "O'Brien Data");
    const bytes = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' }) as ArrayBuffer;
    const source = mapXlsxRangeColumns(
      readXlsxRange(bytes, 'offset.xlsx', "O'Brien Data", '$b$3:$d$5'),
      ['Customer', 'ID', 'Amount'],
    );
    const plan = createSheetBatchPlan([source]);
    const table = createSheetBatchExportTable(plan);

    expect(plan.columns).toEqual(['Customer', 'ID', 'Amount']);
    expect(plan.rows.map(({ values }) => values)).toEqual([
      [' Ada ', '00042', 0],
      ['Lin', '00043', false],
    ]);
    expect(analyzeSheetNormalization([source]).findings).toEqual(
      expect.arrayContaining([
        expect.objectContaining({ columnName: 'Customer', sourceAddress: "'O''Brien Data'!B4" }),
      ]),
    );
    expect(table.rows.map((row) => row.slice(-4))).toEqual([
      ['offset.xlsx', "O'Brien Data", 'B3:D5', 4],
      ['offset.xlsx', "O'Brien Data", 'B3:D5', 5],
    ]);
  });

  it('reads another worksheet and enforces explicit, unambiguous column mappings', () => {
    const bytes = createWorkbookBytes();
    const preview = readXlsxRange(bytes, 'source.xlsx', 'Other', 'A1:B2');

    expect(mapXlsxRangeColumns(preview, ['Item', 'Amount'])).toMatchObject({
      headers: ['Item', 'Amount'],
      rows: [['A', 10]],
      provenance: {
        sourceFile: 'source.xlsx',
        sheetName: 'Other',
        selectedRange: 'A1:B2',
        firstDataRow: 2,
      },
    });
    expect(() => mapXlsxRangeColumns(preview, ['Item', ' Item '])).toThrow('重复');
    expect(() => mapXlsxRangeColumns(preview, ['Item'])).toThrow('每个来源列');
    expect(() => readXlsxRange(bytes, 'source.xlsx', 'Missing', 'A1:B2')).toThrow('没有名为');
  });

  it.each([undefined, '1/0'])('rejects Excel error cells with their source address', (formula) => {
    const bytes = createWorkbookBytesWithErrorCell(formula);

    expect(() => readXlsxRange(bytes, 'errors.xlsx', 'Data', 'A1:B2')).toThrow(
      '文件“errors.xlsx · Data!A1:B2”的选定范围内发现 1 个 Excel 错误值，已拒绝导入。错误单元格：B2（#DIV/0!）。',
    );
  });

  it('does not reject an Excel error cell outside the selected range', () => {
    const bytes = createWorkbookBytesWithErrorCell();

    expect(readXlsxRange(bytes, 'errors.xlsx', 'Data', 'A1:A2')).toMatchObject({
      sourceHeaders: ['Name'],
      rows: [['Ada']],
      provenance: { selectedRange: 'A1:A2' },
    });
  });

  it('reports all Excel error cells in the selected range with their error values', () => {
    const bytes = createWorkbookBytesWithErrorCells([
      { address: 'B2', value: 7 },
      { address: 'A3', value: 42 },
      { address: 'B3', value: 15, formula: '1/0' },
    ]);

    expect(() => readXlsxRange(bytes, 'errors.xlsx', 'Data', 'A1:B3')).toThrow(
      '文件“errors.xlsx · Data!A1:B3”的选定范围内发现 3 个 Excel 错误值，已拒绝导入。错误单元格：B2（#DIV/0!）、A3（#N/A）、B3（#VALUE!）。',
    );
  });

  it('uses a readable label when an unrecognized Excel error value has no decoded code', async () => {
    const bytes = createWorkbookBytesWithErrorCell();
    const workbook = await JSZip.loadAsync(bytes);
    const worksheetPath = 'xl/worksheets/sheet1.xml';
    const worksheet = await workbook.file(worksheetPath)!.async('string');
    workbook.file(worksheetPath, worksheet.replace('<v>#DIV/0!</v>', '<v>#SPILL!</v>'), {
      createFolders: false,
    });
    const unknownCode = await workbook.generateAsync({ type: 'arraybuffer' });

    expect(() => readXlsxRange(unknownCode, 'errors.xlsx', 'Data', 'A1:B2')).toThrow(
      '错误单元格：B2（未知 Excel 错误）。',
    );
  });

  it('caps the displayed error list while reporting the full error count', () => {
    const errors = Array.from({ length: 22 }, (_, index) => ({
      address: `A${index + 2}`,
      value: 7,
    }));
    const bytes = createWorkbookBytesWithErrorCells(errors);

    expect(() => readXlsxRange(bytes, 'errors.xlsx', 'Data', 'A1:A23')).toThrow(
      '文件“errors.xlsx · Data!A1:A23”的选定范围内发现 22 个 Excel 错误值，已拒绝导入。错误单元格：A2（#DIV/0!）、A3（#DIV/0!）、A4（#DIV/0!）、A5（#DIV/0!）、A6（#DIV/0!）、A7（#DIV/0!）、A8（#DIV/0!）、A9（#DIV/0!）、A10（#DIV/0!）、A11（#DIV/0!）、A12（#DIV/0!）、A13（#DIV/0!）、A14（#DIV/0!）、A15（#DIV/0!）、A16（#DIV/0!）、A17（#DIV/0!）、A18（#DIV/0!）、A19（#DIV/0!）、A20（#DIV/0!）、A21（#DIV/0!）；另有 2 个未显示。',
    );
  });

  it('retains uncached expressions verbatim and refuses cached array dependents', async () => {
    const book = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(
      book,
      XLSX.utils.aoa_to_sheet([['Calculation'], [1], [2], [3], [4]]),
      'Data',
    );
    const zip = await JSZip.loadAsync(XLSX.write(book, { type: 'array', bookType: 'xlsx' }));
    const part = 'xl/worksheets/sheet1.xml';
    const xml = await zip.file(part)!.async('string');
    zip.file(
      part,
      xml
        .replace(/<c r="A2"[^>]*>.*?<\/c>/u, '<c r="A2" t="n"><f>1+1</f></c>')
        .replace(/<c r="A3"[^>]*>.*?<\/c>/u, '<c r="A3"><f>_xlfn.CONCAT(A2,A2)</f></c>')
        .replace(
          /<c r="A4"[^>]*>.*?<\/c>/u,
          '<c r="A4"><f t="array" ref="A4:A5">ROW(A4:A5)</f><v>4</v></c>',
        ),
    );
    const bytes = await zip.generateAsync({ type: 'arraybuffer' });
    const source = readXlsxRange(bytes, 'formulas.xlsx', 'Data', 'A1:A4');
    expect(source.rows).toEqual([['=1+1'], ['=_xlfn.CONCAT(A2,A2)'], ['=ROW(A4:A5)']]);
    const output = XLSX.read(serializeSheetBatchXlsx(source.sourceHeaders, source.rows), {
      type: 'array',
      cellFormula: true,
    }).Sheets['合并结果']!;
    expect(output.A2).toMatchObject({ t: 's', v: '=1+1' });
    expect(output.A3).toMatchObject({ t: 's', v: '=_xlfn.CONCAT(A2,A2)' });
    for (const cell of [output.A2, output.A3, output.A4]) expect(cell.f).toBeUndefined();
    expect(() => readXlsxRange(bytes, 'formulas.xlsx', 'Data', 'A1:A5')).toThrow(
      '单元格 A5 属于数组公式 A4:A5',
    );
  });

  it.each<{
    name: string;
    cachedValue: string;
    options?: Parameters<typeof createWorkbookBytesWithSharedFormula>[2];
  }>([
    { name: 'ordinary shared index with cached value', cachedValue: '0' },
    { name: 'no cached value', cachedValue: '' },
    {
      name: 'single-quoted index with leading zeroes',
      cachedValue: '',
      options: { slaveIndex: '00', singleQuotedIndex: true },
    },
    {
      name: 'omitted dependent address',
      cachedValue: '0',
      options: { transformSheet: (xml) => xml.replace('<c r="A3"', '<c') },
    },
    {
      name: 'omitted master and dependent addresses',
      cachedValue: '0',
      options: { transformSheet: (xml) => xml.replace(/<c r="A[23]"/gu, '<c') },
    },
    {
      name: 'omitted row numbers',
      cachedValue: '0',
      options: { transformSheet: (xml) => xml.replace(/<row r="[23]">/gu, '<row>') },
    },
    {
      name: 'single-quoted relationship target',
      cachedValue: '0',
      options: {
        transformRelationships: (xml) =>
          xml.replace('Target="worksheets/sheet1.xml"', "Target='worksheets/sheet1.xml'"),
      },
    },
    {
      name: 'legal relationship comment',
      cachedValue: '0',
      options: { transformRelationships: (xml) => xml + '<!--legal comment-->' },
    },
    {
      name: 'entity-encoded shared attribute',
      cachedValue: '0',
      options: { transformSheet: (xml) => xml.replaceAll('t="shared"', 't="sh&#97;red"') },
    },
    {
      name: 'prefixed formula nodes',
      cachedValue: '',
      options: {
        transformSheet: (xml) =>
          xml
            .replace(
              '<worksheet ',
              '<worksheet xmlns:s="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ',
            )
            .replaceAll('<f ', '<s:f ')
            .replaceAll('<f>', '<s:f>')
            .replaceAll('</f>', '</s:f>'),
      },
    },
    {
      name: 'paired empty dependent formula',
      cachedValue: '0',
      options: {
        transformSheet: (xml) => xml.replace('<f t="shared" si="0"/>', '<f t="shared" si="0"></f>'),
      },
    },
    {
      name: 'dependent formula text overridden by master',
      cachedValue: '0',
      options: {
        transformSheet: (xml) =>
          xml.replace('<f t="shared" si="0"/>', '<f t="shared" si="0">IF(B3="WRONG",1,0)</f>'),
      },
    },
    {
      name: 'XML unsigned integer whitespace and plus sign',
      cachedValue: '0',
      options: { masterIndex: ' +0 ', slaveIndex: ' 00 ' },
    },
  ])(
    'preserves shared formulas through duplicate checks and export with $name',
    async ({ cachedValue, options }) => {
      const bytes = await createWorkbookBytesWithSharedFormula(
        'IF(B2="B2",1,0)',
        cachedValue,
        options,
      );
      const preview = readXlsxRange(bytes, 'shared.xlsx', 'Data', 'A1:B4');
      expect(preview.rows).toEqual([
        ['=IF(B2="B2",1,0)', 'B2'],
        ['=IF(B3="B2",1,0)', 'B3'],
        ['=IF(B3="B3",1,0)', 'B4'],
      ]);
      const source = mapXlsxRangeColumns(preview, ['Formula', 'Control']);
      const plan = createSheetBatchPlan([source]);
      expect(
        analyzeSheetBatchRecords(plan, {
          keyColumns: [0],
          requiredColumns: [],
          hasHeader: true,
          trimWhitespace: true,
          ignoreCase: false,
        }).findings,
      ).toEqual([]);
      const table = createSheetBatchExportTable(plan);
      const output = XLSX.read(serializeSheetBatchXlsx(table.columns, table.rows), {
        type: 'array',
        cellFormula: true,
      }).Sheets['合并结果']!;
      expect(output.A3).toMatchObject({ t: 's', v: '=IF(B3="B2",1,0)' });
      expect(output.A4).toMatchObject({ t: 's', v: '=IF(B3="B3",1,0)' });
      expect(output.A3!.f).toBeUndefined();
      expect(output.A4!.f).toBeUndefined();
      expect(output.F3).toMatchObject({ t: 'n', v: 3 });
    },
  );

  it('translates shared relative references while retaining strings, sheet names and absolute markers', async () => {
    const bytes = await createWorkbookBytesWithSharedFormula(
      `IF(B2="B2""A2",'B2 O''Brien'!B2+$B2+B$2+$B$2+SUM(B2:C$3),LOG10(B2)+1.2E+3+"[B2]")`,
    );
    const source = readXlsxRange(bytes, 'shared.xlsx', 'Data', 'A1:B3');
    expect(source.rows[1]![0]).toBe(
      `=IF(B3="B2""A2",'B2 O''Brien'!B3+$B3+B$2+$B$2+SUM(B3:C$3),LOG10(B3)+1.2E+3+"[B2]")`,
    );
  });

  it('rejects unsupported shared formulas with their source address and prioritizes cached Excel errors', async () => {
    const unsupported = await createWorkbookBytesWithSharedFormula('IF(Table1[B2],1,0)');
    expect(() => readXlsxRange(unsupported, 'shared.xlsx', 'Data', 'A1:B3')).toThrow(
      '单元格 A3 的共享公式含有暂不支持的结构化或外部工作簿引用',
    );
    const missingIndex = await createWorkbookBytesWithSharedFormula('IF(B2="B2",1,0)', '', {
      slaveIndex: '',
    });
    expect(() => readXlsxRange(missingIndex, 'shared.xlsx', 'Data', 'A1:B3')).toThrow(
      '单元格 A3 的共享公式缺少有效的共享公式编号',
    );
    const errorValue = await createWorkbookBytesWithSharedFormula('IF(B2="B2",1,0)', '#REF!', {
      slaveType: 'e',
    });
    expect(() => readXlsxRange(errorValue, 'shared.xlsx', 'Data', 'A1:B3')).toThrow(
      '错误单元格：A3（#REF!）',
    );
  });

  it.each(['税率B2', 'ÅB2', 'a\u0301B2', 'ſ2', 'K2'])(
    'preserves the defined name %s while shifting adjacent references',
    async (name) => {
      const master = 'IF(' + name + '=B2,1,0)';
      const shiftedName = name.replace(/2$/u, '3');
      const control = 'IF(' + shiftedName + '=B3,1,0)';
      const bytes = await createWorkbookBytesWithSharedFormula(master, '0', {
        definedNames: [name, shiftedName],
        independentFormula: control,
      });
      const preview = readXlsxRange(bytes, 'names.xlsx', 'Data', 'A1:B4');
      expect(preview.rows[1]![0]).toBe('=IF(' + name + '=B3,1,0)');
      expect(preview.rows[2]![0]).toBe('=' + control);
      const plan = createSheetBatchPlan([mapXlsxRangeColumns(preview, ['Formula', 'Control'])]);
      expect(
        analyzeSheetBatchRecords(plan, {
          keyColumns: [0],
          requiredColumns: [],
          hasHeader: true,
          trimWhitespace: true,
          ignoreCase: false,
        }).findings,
      ).toEqual([]);
      const table = createSheetBatchExportTable(plan);
      const sheet = XLSX.read(serializeSheetBatchXlsx(table.columns, table.rows), {
        type: 'array',
        cellFormula: true,
      }).Sheets['合并结果']!;
      expect(sheet.A3).toMatchObject({ t: 's', v: '=IF(' + name + '=B3,1,0)' });
      expect(sheet.A3!.f).toBeUndefined();
      expect(sheet.A4!.v).toBe('=' + control);
    },
  );

  it('uses a master outside the selection and shifts both rows and columns with mixed absolute references', async () => {
    const bytes = await createWorkbookBytesWithSharedFormula('B2+$B2+B$2+$B$2+SUM(B2:C$3)', '0', {
      masterRef: 'A2:B3',
      transformSheet: (xml) =>
        xml.replace('<c r="A3"', '<c r="B3"').replace('<c r="B3" t="str"><v>B3</v></c>', ''),
    });
    const preview = readXlsxRange(bytes, 'outside.xlsx', 'Data', 'B1:B3');
    expect(preview.rows).toEqual([['B2'], ['=C3+$B3+C$2+$B$2+SUM(C3:D$3)']]);
    expect(preview.provenance.firstDataRow).toBe(2);
  });

  it.each([
    ['SUM(1 : 2)', '=SUM(2 : 3)'],
    ['SUM($1:2)+SUM(A:$B)', '=SUM($1:3)+SUM(A:$B)'],
    ['SUM(b2:C$3)+LOG10(B2)+1E3', '=SUM(b3:C$3)+LOG10(B3)+1E3'],
    ["SUM('销售B2'!B2)+销售B2!C2", "=SUM('销售B2'!B3)+销售B2!C3"],
  ])('translates the shared reference expression %s', async (expression, expected) => {
    const bytes = await createWorkbookBytesWithSharedFormula(expression, '0');
    expect(readXlsxRange(bytes, 'references.xlsx', 'Data', 'A1:B3').rows[1]![0]).toBe(expected);
  });

  it('shifts whole-column ranges when the dependent cell is in another column', async () => {
    const bytes = await createWorkbookBytesWithSharedFormula('SUM(A : B,$C:$D,1:2,$3:$4)', '0', {
      masterRef: 'A2:B3',
      transformSheet: (xml) =>
        xml.replace('<c r="A3"', '<c r="B3"').replace('<c r="B3" t="str"><v>B3</v></c>', ''),
    });
    expect(readXlsxRange(bytes, 'columns.xlsx', 'Data', 'B1:B3').rows[1]![0]).toBe(
      '=SUM(B : C,$C:$D,2:3,$3:$4)',
    );
  });

  it('allows the master inside its shared range and preserves ordinary formulas in that range', async () => {
    const bytes = await createWorkbookBytesWithSharedFormula('C2+$C2+C$2+$C$2', '0', {
      masterRef: 'A2:C3',
      transformSheet: (xml) =>
        xml
          .replace('<c r="A2"', '<c r="B2"')
          .replace('<c r="B2" t="str"><v>B2</v></c>', '')
          .replace('<row r="2">', '<row r="2"><c r="A2" t="n"><f>1+1</f><v>2</v></c>'),
    });
    const preview = readXlsxRange(bytes, 'inside.xlsx', 'Data', 'A1:A3');
    expect(preview.rows).toEqual([['=1+1'], ['=B3+$C3+B$2+$C$2']]);
  });

  it.each([
    ["'[1]Sheet1'!B2", '结构化或外部工作簿引用'],
    ["'Sheet1:Sheet2'!B2", '三维工作表引用'],
    ['Sheet1:Sheet2!B2', '三维工作表引用'],
    ['B1048576+1', '平移后超出工作表边界'],
    ['"unfinished', '未结束的字符串或工作表引用'],
  ])(
    'rejects an unsafe dependent translation for %s without falling back to its cache',
    async (expression, reason) => {
      const bytes = await createWorkbookBytesWithSharedFormula(expression, '0');
      const read = () => readXlsxRange(bytes, 'unsafe.xlsx', 'Data', 'A1:B3');
      expect(read).toThrow('文件“unsafe.xlsx · Data!A1:B3”单元格 A3 的共享公式');
      expect(read).toThrow(reason);
    },
  );

  it.each<{
    name: string;
    options: Parameters<typeof createWorkbookBytesWithSharedFormula>[2];
    reason: string;
  }>([
    {
      name: 'dependent outside range',
      options: { masterRef: 'A2:A2' },
      reason: '从属单元格超出主公式声明的共享区域',
    },
    { name: 'missing shared master', options: { slaveIndex: '1' }, reason: '没有唯一的主公式' },
    { name: 'invalid range', options: { masterRef: 'bad' }, reason: '缺少有效的共享区域' },
    {
      name: 'duplicate dependent formula',
      options: {
        transformSheet: (xml) =>
          xml.replace('<f t="shared" si="0"/>', '<f t="shared" si="0"/><f>1+1</f>'),
      },
      reason: '包含重复公式节点',
    },
    {
      name: 'duplicate dependent address',
      options: { transformSheet: (xml) => xml.replace('<c r="B3"', '<c r="A3"') },
      reason: '包含重复单元格地址',
    },
    {
      name: 'ambiguous master',
      options: { transformSheet: (xml) => xml.replace('<f>', '<f t="shared" ref="A4:A4" si="0">') },
      reason: '没有唯一的主公式',
    },
  ])('rejects $name in an imported shared group', async ({ options, reason }) => {
    const bytes = await createWorkbookBytesWithSharedFormula('IF(B2="B2",1,0)', '0', options);
    expect(() => readXlsxRange(bytes, 'invalid.xlsx', 'Data', 'A1:B3')).toThrow(reason);
  });

  it('ignores an unselected malformed shared group', async () => {
    const bytes = await createWorkbookBytesWithSharedFormula('B2', '0', { slaveIndex: '1' });
    expect(readXlsxRange(bytes, 'other.xlsx', 'Data', 'B1:B3').rows).toEqual([['B2'], ['B3']]);
  });

  it.each([60, 60.5])(
    'distinguishes a fictitious date serial %s from amounts and 1904 dates',
    (value) => {
      const book = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(
        book,
        {
          '!ref': 'A1:B2',
          A1: { t: 's', v: 'Date' },
          B1: { t: 's', v: 'Amount' },
          A2: { t: 'n', v: value, z: 'yyyy-mm-dd hh:mm:ss' },
          B2: { t: 'n', v: value },
        },
        'Data',
      );
      const bytes = XLSX.write(book, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
      expect(() => readXlsxRange(bytes, 'dates.xlsx', 'Data', 'A1:A2')).toThrow(
        '单元格 A2 的日期或时间序列无法还原',
      );
      expect(readXlsxRange(bytes, 'dates.xlsx', 'Data', 'B1:B2').rows).toEqual([[value]]);
      book.Workbook = { WBProps: { date1904: true } };
      const native1904 = XLSX.write(book, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
      expect(readXlsxRange(native1904, '1904.xlsx', 'Data', 'A1:A2').rows).toEqual([
        [new Date(Date.UTC(1904, 0, 1) + value * 86_400_000)],
      ]);
    },
  );

  it('rejects text, damaged ZIPs, and other workbook formats mislabeled as XLSX', () => {
    const text = new TextEncoder().encode('Name,Amount\nAda,1').buffer;
    expect(() => inspectXlsxWorkbook(text, 'mislabelled.xlsx')).toThrow('不是有效的 XLSX');
    expect(() => readXlsxRange(text, 'mislabelled.xlsx', 'Sheet1', 'A1:B2')).toThrow(
      '不是有效的 XLSX',
    );
    expect(() =>
      inspectXlsxWorkbook(new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0]).buffer, 'broken.xlsx'),
    ).toThrow('文件可能已损坏');

    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet([['Name'], ['Ada']]), 'Data');
    for (const bookType of ['xlsb', 'ods'] as const) {
      const bytes = XLSX.write(workbook, { bookType, type: 'array' }) as ArrayBuffer;
      expect(() => inspectXlsxWorkbook(bytes, `${bookType}.xlsx`)).toThrow('不是有效的 XLSX');
    }
  });

  it('rejects invalid ranges, missing headers, and ranges over configured limits', () => {
    const bytes = createWorkbookBytes();

    expect(() => readXlsxRange(bytes, 'source.xlsx', 'Data', 'A1')).toThrow('矩形范围');
    expect(() => readXlsxRange(bytes, 'source.xlsx', 'Data', 'B2:A1')).toThrow('范围格式无效');
    expect(() =>
      readXlsxRange(bytes, 'source.xlsx', 'Data', 'A1:B2', { maximumColumns: 1 }),
    ).toThrow('超过 1 列');
    expect(() => readXlsxRange(bytes, 'source.xlsx', 'Data', 'A1:B3', { maximumRows: 1 })).toThrow(
      '超过 1 条数据记录',
    );
    expect(() => readXlsxRange(bytes, 'source.xlsx', 'Data', 'A1:B2', { maximumCells: 3 })).toThrow(
      '超过 3 个单元格',
    );
    expect(() => inspectXlsxWorkbook(bytes, 'large.xlsx', { maximumBytes: 1 })).toThrow(
      '超过 1 字节',
    );
    expect(() =>
      readXlsxRange(bytes, 'source.xlsx', 'Data', 'A1:B2', { maximumCells: Number.NaN }),
    ).toThrow('正安全整数');

    const blankHeader = XLSX.utils.book_new();
    const sheet = XLSX.utils.aoa_to_sheet([
      ['Name', null],
      ['Ada', 1],
    ]);
    XLSX.utils.book_append_sheet(blankHeader, sheet, 'Data');
    const blankHeaderBytes = XLSX.write(blankHeader, {
      bookType: 'xlsx',
      type: 'array',
    }) as ArrayBuffer;
    expect(() => readXlsxRange(blankHeaderBytes, 'blank.xlsx', 'Data', 'A1:B2')).toThrow(
      '没有表头',
    );
  });
});
