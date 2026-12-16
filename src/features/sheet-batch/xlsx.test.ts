import * as XLSX from '@e965/xlsx';
import { DOMParser } from '@xmldom/xmldom';
import JSZip from 'jszip';
import { describe, expect, it, vi } from 'vitest';
import {
  analyzeSheetNormalization,
  createSheetBatchExportTable,
  createSheetBatchPlan,
  inspectXlsxWorkbook,
  mapXlsxRangeColumns,
  readXlsxRange,
  serializeSheetBatchXlsx,
} from './index';

vi.mock('@e965/xlsx', async (importOriginal) => ({
  ...(await importOriginal<typeof import('@e965/xlsx')>()),
}));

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

  it('preserves literal SpreadsheetML escape text and actual control characters', async () => {
    const values = [
      'literal _x0041_',
      'literal _x000D_',
      'literal _x005F_x0041_',
      'literal _X0041_',
      'actual carriage return\r and line feed\n',
      'actual CRLF\r\n normalizes to LF',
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
    expect(worksheetXml).toContain('literal _x005F_x005F_x0041_');
    expect(worksheetXml).toContain('literal _x005F_X0041_');
    expect(worksheetXml).toContain('actual carriage return_x000d_ and line feed\n');
    expect(readXlsxRange(bytes, 'escaped.xlsx', '合并结果', 'A1:A8').rows).toEqual([
      ...values.slice(0, 5).map((value) => [value]),
      ['actual CRLF\n normalizes to LF'],
      ['literal XML entities &amp; &#65; &gt;'],
    ]);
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
    // The library reader normalizes decoded CRLF to LF. Verify the actual
    // stored text independently so that reader behavior cannot hide a rewrite.
    const storedText = cell
      .getElementsByTagName('v')[0]!
      .textContent!.replace(/_x([\da-fA-F]{4})_/gu, (_match, code: string) =>
        String.fromCharCode(Number.parseInt(code, 16)),
      );
    expect(storedText).toBe(value);
    expect(readXlsxRange(bytes, 'text.xlsx', '合并结果', 'A1:A2').rows).toEqual([
      [value.replace(/\r\n/gu, '\n')],
    ]);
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
