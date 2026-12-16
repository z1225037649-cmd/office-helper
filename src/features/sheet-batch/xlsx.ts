import * as XLSX from '@e965/xlsx';
import { validateSheetBatchXlsxOutputSize } from './limits';
import type { SheetCellValue } from './types';

export interface XlsxWorksheetInfo {
  readonly name: string;
  readonly usedRange: string;
}

export interface XlsxRangePreview {
  readonly sourceLabel: string;
  readonly sourceHeaders: readonly string[];
  readonly rows: readonly (readonly SheetCellValue[])[];
  readonly provenance: {
    readonly sourceFile: string;
    readonly sheetName: string;
    readonly selectedRange: string;
    readonly firstDataRow: number;
  };
}

export interface XlsxParseLimits {
  readonly maximumBytes: number;
  readonly maximumRows: number;
  readonly maximumColumns: number;
  readonly maximumCells: number;
}

const defaultLimits: XlsxParseLimits = {
  maximumBytes: 10 * 1024 * 1024,
  maximumRows: 100_000,
  maximumColumns: 200,
  maximumCells: 1_000_000,
};

interface ParsedAddress {
  readonly row: number;
  readonly column: number;
}

interface ParsedRange {
  readonly start: ParsedAddress;
  readonly end: ParsedAddress;
  readonly canonical: string;
}

function columnNumberToLetters(column: number): string {
  let remaining = column;
  let letters = '';
  while (remaining > 0) {
    const digit = (remaining - 1) % 26;
    letters = String.fromCharCode(65 + digit) + letters;
    remaining = Math.floor((remaining - 1) / 26);
  }
  return letters;
}

function parseCellAddress(value: string): ParsedAddress | undefined {
  const match = /^\$?([A-Z]{1,3})\$?([1-9]\d*)$/iu.exec(value);
  if (!match) return undefined;
  let column = 0;
  for (const letter of match[1]!.toUpperCase()) {
    column = column * 26 + letter.charCodeAt(0) - 64;
  }
  const row = Number(match[2]);
  if (column > 16_384 || row > 1_048_576) return undefined;
  return { row, column };
}

function parseRange(value: string): ParsedRange {
  const parts = value.trim().split(':');
  if (parts.length !== 2) throw new TypeError('请输入一个矩形范围，例如 A1:F20。');
  const start = parseCellAddress(parts[0]!);
  const end = parseCellAddress(parts[1]!);
  if (!start || !end || end.row < start.row || end.column < start.column) {
    throw new TypeError('范围格式无效；请使用从左上到右下的单一矩形范围，例如 A1:F20。');
  }
  return {
    start,
    end,
    canonical: `${columnNumberToLetters(start.column)}${start.row}:${columnNumberToLetters(end.column)}${end.row}`,
  };
}

function resolveLimits(limits: Partial<XlsxParseLimits> = {}): XlsxParseLimits {
  const resolved = { ...defaultLimits, ...limits };
  for (const [name, value] of Object.entries(resolved)) {
    if (!Number.isSafeInteger(value) || value < 1) {
      throw new TypeError(`XLSX 解析限制 ${name} 必须是正安全整数。`);
    }
  }
  return resolved;
}

interface CompressedWorkbookPart {
  type: number;
  content: Uint8Array;
  size: number;
}

interface CompressedWorkbookZip {
  FullPaths: string[];
  FileIndex: CompressedWorkbookPart[];
}

interface ProtectedWorkbookText {
  readonly bytes: Uint8Array;
  readonly prefix?: string;
  readonly replacements: ReadonlyMap<string, string>;
}

/**
 * The XLSX dependency decodes string-cell `<v>` text twice. Protect literal
 * SpreadsheetML escapes and nested XML entities before parsing, then restore
 * their intended text values in the parsed cells.
 */
function protectLiteralSpreadsheetEscapes(bytes: Uint8Array): ProtectedWorkbookText {
  const zip = XLSX.CFB.read(bytes, { type: 'buffer' }) as CompressedWorkbookZip;
  const encoder = new TextEncoder();
  const decoder = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });
  const stringParts: { entry: CompressedWorkbookPart; path: string; xml: string }[] = [];

  zip.FullPaths.forEach((path, index) => {
    const isWorksheet = path.startsWith('Root Entry/xl/worksheets/') && path.endsWith('.xml');
    const isSharedStrings = path === 'Root Entry/xl/sharedStrings.xml';
    if (!isWorksheet && !isSharedStrings) return;
    const entry = zip.FileIndex[index];
    if (!entry || entry.type !== 2 || !(entry.content instanceof Uint8Array)) return;
    try {
      const xml = decoder.decode(entry.content);
      const encoded = encoder.encode(xml);
      if (
        encoded.length !== entry.content.length ||
        encoded.some((byte, byteIndex) => byte !== entry.content[byteIndex])
      )
        return;
      stringParts.push({ entry, path, xml });
    } catch {
      // The workbook parser remains responsible for unsupported XML encodings.
    }
  });

  let prefix = 'OfficeHelperXlsxLiteralEscape';
  while (stringParts.some(({ xml }) => xml.includes(prefix))) prefix = `_${prefix}`;

  const replacements = new Map<string, string>();
  let nextToken = 0;
  const literalEscape = /_x005F_([xX][0-9a-fA-F]{4}_)/giu;
  const valueElement = /<(?:[\w.-]+:)?v\b[^>]*>([\s\S]*?)<\/(?:[\w.-]+:)?v\s*>/giu;
  const textElement = /<(?:[\w.-]+:)?t\b[^>]*>([\s\S]*?)<\/(?:[\w.-]+:)?t\s*>/giu;
  const doubleDecodedEntity = /&amp;(?:amp|quot|apos|gt|lt|#x?[\da-fA-F]+);/giu;
  const cdataSection = /<!\[CDATA\[[\s\S]*?\]\]>/gu;
  const tokenFor = (intendedText: string) => {
    const token = `${prefix}${(nextToken++).toString(36)}Z`;
    replacements.set(token, intendedText);
    return token;
  };
  const replaceOutsideCdata = (text: string, pattern: RegExp, replace: (match: string) => string) =>
    text
      .split(cdataSection)
      .map((part) => (part.startsWith('<![CDATA[') ? part : part.replace(pattern, replace)))
      .join('');
  const protectNestedEntities = (element: string, content: string) =>
    element.replace(
      content,
      replaceOutsideCdata(content, doubleDecodedEntity, (entity) =>
        tokenFor(entity.replace(/^&amp;/iu, '&')),
      ),
    );

  for (const { entry, path, xml } of stringParts) {
    let protectedXml = xml.replace(valueElement, protectNestedEntities);
    protectedXml = protectedXml.replace(textElement, protectNestedEntities);
    if (path.startsWith('Root Entry/xl/worksheets/')) {
      protectedXml = protectedXml.replace(valueElement, (element, content: string) =>
        element.replace(
          content,
          replaceOutsideCdata(content, literalEscape, (match) => tokenFor(`_${match.slice(7)}`)),
        ),
      );
    }
    if (protectedXml === xml) continue;
    entry.content = encoder.encode(protectedXml);
    entry.size = entry.content.byteLength;
  }

  if (replacements.size === 0) return { bytes, replacements };
  const protectedBytes = arrayBufferFrom(
    XLSX.CFB.write(zip, { type: 'array', fileType: 'zip', compression: true }),
  );
  return { bytes: new Uint8Array(protectedBytes), prefix, replacements };
}

function restoreLiteralSpreadsheetEscapes(
  workbook: XLSX.WorkBook,
  protectedText: ProtectedWorkbookText,
): void {
  if (!protectedText.prefix || protectedText.replacements.size === 0) return;
  const tokenPattern = new RegExp(`${protectedText.prefix}([0-9a-z]+)Z`, 'gu');

  for (const worksheet of Object.values(workbook.Sheets)) {
    for (const [address, value] of Object.entries(worksheet)) {
      if (address.startsWith('!') || !value || value.t !== 's' || typeof value.v !== 'string')
        continue;
      const restored = value.v.replace(
        tokenPattern,
        (token: string) => protectedText.replacements.get(token) ?? token,
      );
      if (restored === value.v) continue;
      value.v = restored;
      delete value.h;
      delete value.w;
    }
  }
}

function encodeSpreadsheetLiteralEscapes(value: string): string {
  return value.replace(/_([xX])([0-9a-fA-F]{4})_/gu, '_x005F_$1$2_');
}

function readWorkbook(
  bytes: ArrayBuffer,
  sourceLabel: string,
  maximumBytes: number,
): XLSX.WorkBook {
  if (!(bytes instanceof ArrayBuffer)) throw new TypeError('XLSX 内容必须是 ArrayBuffer。');
  if (bytes.byteLength > maximumBytes) {
    throw new TypeError(`文件“${sourceLabel}”超过 ${maximumBytes} 字节。`);
  }
  const data = new Uint8Array(bytes);
  const invalidFormat = `文件“${sourceLabel}”不是有效的 XLSX 工作簿，请另存为 XLSX 后重试。`;
  if (data[0] !== 0x50 || data[1] !== 0x4b || data[2] !== 0x03 || data[3] !== 0x04) {
    throw new TypeError(invalidFormat);
  }
  let workbook: XLSX.WorkBook;
  try {
    const protectedText = protectLiteralSpreadsheetEscapes(data);
    workbook = XLSX.read(protectedText.bytes, {
      type: 'array',
      cellDates: true,
      UTC: true,
      cellFormula: true,
      cellNF: false,
      cellText: false,
      sheetStubs: true,
    });
    restoreLiteralSpreadsheetEscapes(workbook, protectedText);
  } catch (cause) {
    throw new TypeError(`无法读取工作簿“${sourceLabel}”；文件可能已损坏。请另存为 XLSX 后重试。`, {
      cause,
    });
  }
  if (workbook.bookType !== 'xlsx') throw new TypeError(invalidFormat);
  return workbook;
}

function getWorksheet(workbook: XLSX.WorkBook, sheetName: string): XLSX.WorkSheet {
  const worksheet = workbook.Sheets[sheetName];
  if (!worksheet) throw new TypeError(`工作簿中没有名为“${sheetName}”的工作表。`);
  return worksheet;
}

function worksheetUsedRange(worksheet: XLSX.WorkSheet): string | undefined {
  const reference = worksheet['!ref'];
  if (!reference) return undefined;
  const decoded = XLSX.utils.decode_range(reference);
  return `${columnNumberToLetters(decoded.s.c + 1)}${decoded.s.r + 1}:${columnNumberToLetters(decoded.e.c + 1)}${decoded.e.r + 1}`;
}

function excelErrorLabel(cell: XLSX.CellObject): string {
  return XLSX.utils.format_cell(cell) || '未知 Excel 错误';
}

function rejectExcelErrorsInRange(
  worksheet: XLSX.WorkSheet,
  range: ParsedRange,
  sourceLabel: string,
): void {
  const maximumDisplayedErrors = 20;
  const errors: string[] = [];
  let errorCount = 0;

  for (let row = range.start.row; row <= range.end.row; row += 1) {
    for (let column = range.start.column; column <= range.end.column; column += 1) {
      const cell = worksheet[XLSX.utils.encode_cell({ r: row - 1, c: column - 1 })];
      if (cell?.t !== 'e') continue;
      errorCount += 1;
      if (errors.length < maximumDisplayedErrors) {
        const address = `${columnNumberToLetters(column)}${row}`;
        errors.push(`${address}（${excelErrorLabel(cell)}）`);
      }
    }
  }

  if (errorCount === 0) return;
  const omittedCount = errorCount - errors.length;
  const omittedSummary = omittedCount > 0 ? `；另有 ${omittedCount} 个未显示` : '';
  throw new TypeError(
    `文件“${sourceLabel}”的选定范围内发现 ${errorCount} 个 Excel 错误值，已拒绝导入。错误单元格：${errors.join('、')}${omittedSummary}。`,
  );
}

function cellValue(
  worksheet: XLSX.WorkSheet,
  address: ParsedAddress,
  sourceLabel: string,
): SheetCellValue {
  const cell = worksheet[XLSX.utils.encode_cell({ r: address.row - 1, c: address.column - 1 })];
  if (!cell || cell.t === 'z') return undefined;
  if (cell.t === 'e') {
    throw new TypeError(
      `文件“${sourceLabel}”单元格 ${columnNumberToLetters(address.column)}${address.row} 含 Excel 错误值（${excelErrorLabel(cell)}），无法安全导入。请先检查原表后重试。`,
    );
  }
  if (cell.f !== undefined) return `=${cell.f}`;
  if (cell.t === 'd' || cell.v instanceof Date) {
    if (!(cell.v instanceof Date) || !Number.isFinite(cell.v.getTime())) {
      throw new TypeError(
        `文件“${sourceLabel}”单元格 ${columnNumberToLetters(address.column)}${address.row} 的日期无法读取。`,
      );
    }
    return cell.v;
  }
  if (cell.v === undefined || cell.v === null) return null;
  if (typeof cell.v === 'string' || typeof cell.v === 'number' || typeof cell.v === 'boolean')
    return cell.v;
  throw new TypeError(
    `文件“${sourceLabel}”单元格 ${columnNumberToLetters(address.column)}${address.row} 含不支持的值类型。`,
  );
}

function arrayBufferFrom(value: unknown): ArrayBuffer {
  if (value instanceof ArrayBuffer) return value;
  if (ArrayBuffer.isView(value)) {
    const view = new Uint8Array(value.buffer, value.byteOffset, value.byteLength);
    return view.slice().buffer;
  }
  throw new TypeError('XLSX 库没有返回可下载的工作簿内容。');
}

function outputColumnWidths(
  columns: readonly string[],
  rows: readonly (readonly SheetCellValue[])[],
): { wch: number }[] {
  return columns.map((header, columnIndex) => {
    const longest = rows.reduce(
      (width, row) => {
        const value = row[columnIndex];
        if (value === null || value === undefined) return width;
        const text = value instanceof Date ? value.toISOString() : String(value);
        return Math.max(width, [...text].length);
      },
      [...header].length,
    );
    // Keep exported sheets readable without allowing an unusually long note to
    // consume the whole window. Excel's width unit is approximately one glyph.
    return { wch: Math.min(32, Math.max(10, longest + 2)) };
  });
}

function outputTextLayout(
  matrix: readonly (readonly SheetCellValue[])[],
  widths: readonly { wch: number }[],
): { wrappedCells: ReadonlySet<string>; rowHeights: XLSX.RowInfo[] } {
  const wrappedCells = new Set<string>();
  const rowHeights: XLSX.RowInfo[] = [];
  matrix.forEach((row, rowIndex) => {
    let rowLines = 1;
    row.forEach((value, columnIndex) => {
      if (typeof value !== 'string') return;
      // This is a conservative layout estimate, not a font measurement. Count
      // CJK/full-width glyphs as two units and tabs as four; never alter the value.
      const lines = value.split(/\r\n|\r|\n/u);
      const capacity = Math.max(1, widths[columnIndex]!.wch - 2);
      const estimatedLines = lines.reduce((total, line) => {
        let width = 0;
        for (const character of line) {
          if (/\p{Mark}/u.test(character) || character === '\u200d') continue;
          width += character === '\t' ? 4 : character.codePointAt(0)! > 0xff ? 2 : 1;
        }
        return total + Math.max(1, Math.ceil(width / capacity));
      }, 0);
      if (estimatedLines < 2) return;
      wrappedCells.add(XLSX.utils.encode_cell({ r: rowIndex, c: columnIndex }));
      rowLines = Math.max(rowLines, estimatedLines);
    });
    if (rowLines > 1) {
      // Calibri 12 uses a generous 18 pt line box plus padding. Excel's 409.5 pt
      // row limit means arbitrarily long text still needs native/manual review.
      rowHeights[rowIndex] = { hpt: Math.min(409.5, rowLines * 18 + 3) };
    }
  });
  return { wrappedCells, rowHeights };
}

const excelDateEpoch = Date.UTC(1899, 11, 30);
const firstExcelDate = Date.UTC(1900, 0, 1);
const firstExcelMarchDate = Date.UTC(1900, 2, 1);
const lastExcelDate = Date.UTC(9999, 11, 31, 23, 59, 59, 999);

// Spell literal separators explicitly. WPS serializes these escapes on native
// save; using that equivalent format from the start keeps the format stable.
function xlsxDateFormat(value: Date): string {
  return value.getUTCMilliseconds() === 0
    ? 'yyyy\\-mm\\-dd\\ hh:mm:ss'
    : 'yyyy\\-mm\\-dd\\ hh:mm:ss.000';
}

function restoredDateTime(serial: number): number {
  // Match @e965/xlsx's numdate operation order, including its time clipping.
  return new Date(
    (serial > 60 ? serial : serial + 1) * 24 * 60 * 60 * 1000 + excelDateEpoch,
  ).getTime();
}

function portableDateSerial(
  serial: number,
  time: number,
  format: string,
  display: string,
): number | undefined {
  // The observed WPS save uses 15 significant decimal digits. Choose a value
  // in that representation only when BOTH the original millisecond and the
  // complete displayed date survive. The Date and its time are not rounded.
  const step = 10 ** (Math.floor(Math.log10(serial)) - 14);
  for (const offset of [0, -1, 1, -2, 2]) {
    const candidate = Number((serial + offset * step).toPrecision(15));
    if (
      candidate >= 1 &&
      !(candidate >= 60 && candidate < 61) &&
      restoredDateTime(candidate) === time &&
      XLSX.SSF.format(format, candidate) === display
    )
      return candidate;
  }
  return undefined;
}

function xlsxDateSerial(value: Date, rowNumber: number, columnNumber: number): number {
  const time = value.getTime();
  if (!Number.isFinite(time))
    throw new TypeError(`第 ${rowNumber} 行第 ${columnNumber} 列含无效日期。`);

  if (time >= firstExcelDate && time <= lastExcelDate) {
    // Excel's 1900 calendar includes a fictitious February 29; real February dates
    // must stay below serial 60, including times late on February 28.
    let serial = (time - excelDateEpoch) / 86_400_000 - (time < firstExcelMarchDate ? 1 : 0);
    const bits = new DataView(new ArrayBuffer(8));
    for (let adjustment = 0; adjustment <= 4; adjustment += 1) {
      if (serial >= 60 && serial < 61) break;
      // Match @e965/xlsx's numdate operation order: reassociating these products
      // can change its millisecond result. Test both the library and our reader.
      const restored = restoredDateTime(serial);
      if (restored === time) {
        // A Date round-trip can still hide an empty or inaccurate formatted cell,
        // particularly near year 9999. Keep numeric dates only when both agree.
        const hasMilliseconds = value.getUTCMilliseconds() !== 0;
        const format = xlsxDateFormat(value);
        const expectedDisplay = value
          .toISOString()
          .slice(0, hasMilliseconds ? 23 : 19)
          .replace('T', ' ');
        if (XLSX.SSF.format(format, serial) !== expectedDisplay) {
          throw new TypeError(
            `第 ${rowNumber} 行第 ${columnNumber} 列的日期无法无损导出为 Excel 数值日期（日期时间显示与原值不一致）。`,
          );
        }
        const portable = portableDateSerial(serial, time, format, expectedDisplay);
        if (portable === undefined)
          throw new TypeError(
            `第 ${rowNumber} 行第 ${columnNumber} 列的日期无法无损导出为 Excel 数值日期（保存精度无法保持原毫秒及显示）。`,
          );
        return portable;
      }
      if (adjustment === 4) break;
      // A nearby float may survive the reader's time clipping when division's
      // nearest float loses one millisecond. All supported serials are positive.
      bits.setFloat64(0, serial);
      bits.setBigUint64(0, bits.getBigUint64(0) + (restored < time ? 1n : -1n));
      serial = bits.getFloat64(0);
    }
  }
  throw new TypeError(
    `第 ${rowNumber} 行第 ${columnNumber} 列的日期无法无损导出为 Excel 数值日期（仅支持 1900-01-01 至 9999-12-31，且须精确读回毫秒）。`,
  );
}

const generatedMetadataXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r
<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xlrd="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">
  <metadataTypes count="1">
    <metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/>
  </metadataTypes>
  <futureMetadata name="XLDAPR" count="1">
    <bk>
      <extLst>
        <ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">
          <xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/>
        </ext>
      </extLst>
    </bk>
  </futureMetadata>
  <cellMetadata count="1">
    <bk>
      <rc t="1" v="0"/>
    </bk>
  </cellMetadata>
</metadata>`;
const generatedMetadataRelationship =
  '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/>';
const generatedMetadataContentType =
  '<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>';
const generatedDefaultFontsXml =
  '<fonts count="1"><font><sz val="12"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font></fonts>';
const generatedStylesPrefix =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">';
const generatedStylesBeforeCellXfs =
  '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
  '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
  '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>';
const generatedStylesSuffix =
  '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
  '<dxfs count="0"/>' +
  '<tableStyles count="0" defaultTableStyle="TableStyleMedium9" defaultPivotStyle="PivotStyleMedium4"/></styleSheet>';

function explicitScalarDefaultFont(stylesXml: string, worksheetXml: string): string {
  const invalidFontStructure = () =>
    new TypeError('XLSX 输出字体结构与预期不符，无法安全移除默认字体的主题绑定。');
  // Pin the complete fresh writer style structure, not an arbitrary font match.
  // Number-format declarations vary with exported dates; preserve their exact bytes.
  const formats = /<numFmts count="([1-9]\d*)">([\s\S]*?)<\/numFmts>/u.exec(stylesXml);
  const xfs = /<cellXfs count="([1-9]\d*)">([\s\S]*?)<\/cellXfs>/u.exec(stylesXml);
  if (
    !xfs ||
    stylesXml !==
      generatedStylesPrefix +
        (formats?.[0] ?? '') +
        generatedDefaultFontsXml +
        generatedStylesBeforeCellXfs +
        xfs[0] +
        generatedStylesSuffix
  )
    throw invalidFontStructure();

  const formatTags = Array.from(
    (formats?.[2] ?? '').matchAll(
      /<numFmt numFmtId="(0|[1-9]\d*)" formatCode="(?:[^\u0000-\u0008\u000b-\u001f\uFFFE\uFFFF<>&"']|&(?:amp|lt|gt|quot|apos);)*"\/>/gu,
    ),
  );
  const formatIds = formatTags.map((match) => Number(match[1]));
  const xfTags = Array.from(
    xfs[2]!.matchAll(
      /<xf numFmtId="(0|[1-9]\d*)" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"\/>/gu,
    ),
  );
  const xfFormatIds = xfTags.map((match) => Number(match[1]));
  if (
    (formats &&
      (Number(formats[1]) !== formatTags.length ||
        formats[2] !== formatTags.map((match) => match[0]).join(''))) ||
    new Set(formatIds).size !== formatIds.length ||
    formatIds.some((id) => !Number.isSafeInteger(id) || id < 1 || id > 392) ||
    Number(xfs[1]) !== xfTags.length ||
    xfs[2] !== xfTags.map((match) => match[0]).join('') ||
    xfFormatIds[0] !== 0 ||
    new Set(xfFormatIds).size !== xfFormatIds.length ||
    xfFormatIds.some((id) => id !== 0 && !formatIds.includes(id))
  )
    throw invalidFontStructure();

  // All scalar cell styles must resolve through the verified font0 XFs. The
  // fresh writer emits no row/column styles, rich text or prefixed cell tags.
  const scalarTags = new Set([
    'worksheet',
    'dimension',
    'sheetViews',
    'sheetView',
    'cols',
    'col',
    'sheetData',
    'row',
    'c',
    'v',
    'ignoredErrors',
    'ignoredError',
  ]);
  for (const match of worksheetXml.matchAll(/<([\w.:-]+)\b[^>]*>/gu)) {
    const tag = match[0];
    if (!scalarTags.has(match[1]!)) throw invalidFontStructure();
    if (match[1] === 'c') {
      const cell =
        /^<c r="[A-Z]+[1-9]\d*"(?: s="([1-9]\d*)")?(?: t="str"(?: xml:space="preserve")?| t="b")?>$/u.exec(
          tag,
        );
      if (!cell || Number(cell[1] ?? 0) >= xfTags.length) throw invalidFontStructure();
    } else if (/\s(?:[\w.-]+:)?(?:s|style|fontId)\s*=/u.test(tag)) throw invalidFontStructure();
  }
  return stylesXml.replace(
    generatedDefaultFontsXml,
    generatedDefaultFontsXml.replace('<scheme val="minor"/>', ''),
  );
}

function wrapScalarText(
  stylesXml: string,
  worksheetXml: string,
  wrappedCells: ReadonlySet<string>,
): { stylesXml: string; worksheetXml: string } {
  if (wrappedCells.size === 0) return { stylesXml, worksheetXml };
  const invalidLayout = () => new TypeError('XLSX 输出文本布局与预期不符，无法安全设置换行。');
  // Called only AFTER the complete original fresh-writer validation. @e965/xlsx
  // 0.20.3 ignores cell.s alignment on write, so append one controlled font0 XF.
  const xfs = /<cellXfs count="([1-9]\d*)">([\s\S]*?)<\/cellXfs>/u.exec(stylesXml)!;
  const wrappedStyle = Number(xfs[1]);
  const seen = new Set<string>();
  const wrappedWorksheet = worksheetXml.replace(/<c\b[^>]*>/gu, (tag) => {
    const address = /^<c r="([A-Z]+[1-9]\d*)"/u.exec(tag)![1]!;
    if (!wrappedCells.has(address)) return tag;
    if (seen.has(address) || /\ss=/u.test(tag) || !/\st="str"/u.test(tag)) throw invalidLayout();
    seen.add(address);
    return tag.replace(`r="${address}"`, `r="${address}" s="${wrappedStyle}"`);
  });
  if (seen.size !== wrappedCells.size) throw invalidLayout();
  const wrappedXf =
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1">' +
    '<alignment vertical="top" wrapText="1"/></xf>';
  return {
    stylesXml: stylesXml.replace(
      xfs[0],
      `<cellXfs count="${wrappedStyle + 1}">${xfs[2]}${wrappedXf}</cellXfs>`,
    ),
    worksheetXml: wrappedWorksheet,
  };
}

function serializeScalarWorkbook(
  workbook: XLSX.WorkBook,
  wrappedCells: ReadonlySet<string>,
): ArrayBuffer {
  const bytes = arrayBufferFrom(
    XLSX.write(workbook, {
      bookType: 'xlsx',
      type: 'array',
      cellDates: false,
      compression: true,
    }),
  );
  // @e965/xlsx 0.20.3 unconditionally writes this unused XLDAPR declaration.
  // This private boundary only accepts our freshly generated scalar workbook,
  // never an uploaded package. Refuse unexpected structures instead of deleting
  // metadata whose meaning or consumers are unknown.
  const invalidStructure = () =>
    new TypeError('XLSX 输出结构与预期不符，无法安全移除未使用的动态数组元数据。');
  const zip = XLSX.CFB.read(new Uint8Array(bytes), { type: 'buffer' }) as {
    FullPaths: string[];
    FileIndex: { type: number; content: Uint8Array; size: number; mt?: Date }[];
  };
  const expectedParts = new Set([
    'xl/_rels/workbook.xml.rels',
    'xl/theme/theme1.xml',
    'xl/styles.xml',
    'xl/worksheets/sheet1.xml',
    'xl/metadata.xml',
    'xl/workbook.xml',
    '_rels/.rels',
    'docProps/app.xml',
    'docProps/core.xml',
    '[Content_Types].xml',
  ]);
  const parts = new Map<string, (typeof zip.FileIndex)[number]>();
  if (zip.FullPaths.length !== zip.FileIndex.length) throw invalidStructure();
  zip.FullPaths.forEach((path, index) => {
    if (path === 'Root Entry/' || path === 'Root Entry/\u0001Sh33tJ5') return;
    const name = path.slice('Root Entry/'.length);
    const entry = zip.FileIndex[index]!;
    if (
      !path.startsWith('Root Entry/') ||
      !expectedParts.has(name) ||
      parts.has(name) ||
      entry.type !== 2 ||
      !(entry.content instanceof Uint8Array)
    )
      throw invalidStructure();
    parts.set(name, entry);
  });
  if (parts.size !== expectedParts.size) throw invalidStructure();
  const decoder = new TextDecoder('utf-8', { fatal: true });
  const text = (name: string) => decoder.decode(parts.get(name)!.content);
  const worksheetXml = text('xl/worksheets/sheet1.xml');
  const relationshipXml = text('xl/_rels/workbook.xml.rels');
  const contentTypesXml = text('[Content_Types].xml');
  const withoutRelationship = relationshipXml.replace(generatedMetadataRelationship, '');
  const withoutContentType = contentTypesXml.replace(generatedMetadataContentType, '');
  if (
    text('xl/metadata.xml') !== generatedMetadataXml ||
    withoutRelationship === relationshipXml ||
    withoutContentType === contentTypesXml ||
    /sheetMetadata|metadata\.xml/iu.test(
      withoutRelationship + withoutContentType + text('_rels/.rels'),
    ) ||
    /<(?:[\w.-]+:)?f(?:\s|\/?>)|<(?:[\w.-]+:)?c\b[^>]*\s(?:[\w.-]+:)?(?:cm|vm)\s*=/u.test(
      worksheetXml,
    )
  )
    throw invalidStructure();
  // A minor-scheme default was substituted on native WPS save in the controlled
  // sample. Remove only that binding; retain every other font/theme declaration.
  const explicitStyles = explicitScalarDefaultFont(text('xl/styles.xml'), worksheetXml);
  const readable = wrapScalarText(explicitStyles, worksheetXml, wrappedCells);
  const encoder = new TextEncoder();
  for (const [name, value] of [
    ['xl/_rels/workbook.xml.rels', withoutRelationship],
    ['[Content_Types].xml', withoutContentType],
    ['xl/styles.xml', readable.stylesXml],
    ['xl/worksheets/sheet1.xml', readable.worksheetXml],
  ] as const) {
    const entry = parts.get(name)!;
    entry.content = encoder.encode(value);
    entry.size = entry.content.byteLength;
  }
  if (!XLSX.CFB.utils.cfb_del(zip, '/xl/metadata.xml')) throw invalidStructure();
  // CFB reads the fresh writer's zero ZIP timestamps as a Date, but writes that
  // Date only into local headers while central headers stay zero. Restore the
  // original absent timestamps so both headers agree; member bytes stay intact.
  for (const entry of parts.values()) delete entry.mt;
  return arrayBufferFrom(
    XLSX.CFB.write(zip, { type: 'array', fileType: 'zip', compression: true }),
  );
}

/** Serialize one-sheet output with explicit cell types; text values are never formulas. */
export function serializeSheetBatchXlsx(
  columns: readonly string[],
  rows: readonly (readonly SheetCellValue[])[],
  sheetName = '合并结果',
): ArrayBuffer {
  validateSheetBatchXlsxOutputSize(rows.length, columns.length);

  // The writer otherwise copies its module-global SSF table, which reads of
  // uploaded workbooks can change. Keep this fresh scalar output independent of
  // import history; the writer allocates only its actually used date formats.
  const workbook = Object.assign(XLSX.utils.book_new(), { SSF: { 0: 'General' } });
  workbook.Workbook = { WBProps: { date1904: false } };
  const worksheet: XLSX.WorkSheet = {};
  const matrix: readonly (readonly SheetCellValue[])[] = [columns, ...rows];
  matrix.forEach((row, rowIndex) => {
    if (row.length > columns.length)
      throw new TypeError(`第 ${rowIndex + 1} 行的单元格数量超过列数。`);
    row.forEach((value, columnIndex) => {
      if (value === null || value === undefined) return;
      const address = XLSX.utils.encode_cell({ r: rowIndex, c: columnIndex });
      if (value instanceof Date) {
        worksheet[address] = {
          t: 'n',
          v: xlsxDateSerial(value, rowIndex + 1, columnIndex + 1),
          z: xlsxDateFormat(value),
        };
      } else if (typeof value === 'string') {
        worksheet[address] = { t: 's', v: encodeSpreadsheetLiteralEscapes(value) };
      } else if (typeof value === 'boolean') {
        worksheet[address] = { t: 'b', v: value };
      } else if (typeof value === 'number' && Number.isFinite(value)) {
        worksheet[address] = { t: 'n', v: value };
      } else {
        throw new TypeError(`第 ${rowIndex + 1} 行第 ${columnIndex + 1} 列含不支持的值。`);
      }
    });
  });
  worksheet['!ref'] = XLSX.utils.encode_range({
    s: { r: 0, c: 0 },
    e: { r: rows.length, c: columns.length - 1 },
  });
  const widths = outputColumnWidths(columns, rows);
  const layout = outputTextLayout(matrix, widths);
  worksheet['!cols'] = widths;
  if (layout.rowHeights.length > 0) worksheet['!rows'] = layout.rowHeights;
  XLSX.utils.book_append_sheet(workbook, worksheet, sheetName);
  return serializeScalarWorkbook(workbook, layout.wrappedCells);
}

function toHeader(value: SheetCellValue, index: number): string {
  if (value === null || value === undefined || String(value).trim() === '') {
    throw new TypeError(`选定范围的第 ${index + 1} 列没有表头，请选择包含完整表头的范围。`);
  }
  return String(value);
}

export function inspectXlsxWorkbook(
  bytes: ArrayBuffer,
  sourceLabel: string,
  limits: Partial<XlsxParseLimits> = {},
): readonly XlsxWorksheetInfo[] {
  const resolved = resolveLimits(limits);
  const workbook = readWorkbook(bytes, sourceLabel, resolved.maximumBytes);
  return workbook.SheetNames.map((name) => {
    const worksheet = workbook.Sheets[name]!;
    return { name, usedRange: worksheetUsedRange(worksheet) ?? '' };
  });
}

export function readXlsxRange(
  bytes: ArrayBuffer,
  sourceFile: string,
  sheetName: string,
  selectedRange: string,
  limits: Partial<XlsxParseLimits> = {},
): XlsxRangePreview {
  const resolved = resolveLimits(limits);
  const range = parseRange(selectedRange);
  const rowCount = range.end.row - range.start.row + 1;
  const columnCount = range.end.column - range.start.column + 1;
  const dataRowCount = rowCount - 1;
  const cellCount = rowCount * columnCount;
  if (columnCount > resolved.maximumColumns) {
    throw new TypeError(`选定范围超过 ${resolved.maximumColumns} 列。`);
  }
  if (dataRowCount > resolved.maximumRows) {
    throw new TypeError(`选定范围超过 ${resolved.maximumRows.toLocaleString()} 条数据记录。`);
  }
  if (cellCount > resolved.maximumCells) {
    throw new TypeError(`选定范围超过 ${resolved.maximumCells.toLocaleString()} 个单元格。`);
  }

  const workbook = readWorkbook(bytes, sourceFile, resolved.maximumBytes);
  const worksheet = getWorksheet(workbook, sheetName);
  const sourceLabel = `${sourceFile} · ${sheetName}!${range.canonical}`;
  rejectExcelErrorsInRange(worksheet, range, sourceLabel);
  const sourceHeaders = Array.from({ length: columnCount }, (_, index) =>
    toHeader(
      cellValue(
        worksheet,
        { row: range.start.row, column: range.start.column + index },
        sourceLabel,
      ),
      index,
    ),
  );
  const rows: SheetCellValue[][] = [];
  for (let row = range.start.row + 1; row <= range.end.row; row += 1) {
    rows.push(
      Array.from({ length: columnCount }, (_, index) =>
        cellValue(worksheet, { row, column: range.start.column + index }, sourceLabel),
      ),
    );
  }

  return {
    sourceLabel,
    sourceHeaders,
    rows,
    provenance: {
      sourceFile,
      sheetName,
      selectedRange: range.canonical,
      firstDataRow: range.start.row + 1,
    },
  };
}
