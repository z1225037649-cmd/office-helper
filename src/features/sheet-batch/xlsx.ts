import * as XLSX from '@e965/xlsx';
import { validateSheetBatchXlsxOutputSize } from './limits';
import {
  isSheetNumberFormat,
  type SheetCellValue,
  type SheetNumberFormat,
  type SheetNumberFormats,
} from './types';

export interface XlsxWorksheetInfo {
  readonly name: string;
  readonly usedRange: string;
}

export interface XlsxRangePreview {
  readonly sourceLabel: string;
  readonly sourceHeaders: readonly string[];
  readonly rows: readonly (readonly SheetCellValue[])[];
  readonly numberFormats?: SheetNumberFormats;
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
  const match = /^\$?([A-Za-z]{1,3})\$?([1-9]\d*)$/u.exec(value);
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

function readWorkbook(
  bytes: ArrayBuffer,
  sourceLabel: string,
  maximumBytes: number,
  sheetName?: string,
  cellDates = false,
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
    workbook = XLSX.read(data, {
      type: 'array',
      cellDates,
      UTC: true,
      cellFormula: true,
      xlfn: true,
      cellNF: true,
      cellText: false,
      sheetStubs: true,
      ...(sheetName === undefined ? {} : { sheets: sheetName, bookFiles: !cellDates }),
    });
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

function worksheetUsedRange(worksheet: XLSX.WorkSheet): string | undefined {
  const reference = worksheet['!ref'];
  if (!reference) return undefined;
  const decoded = XLSX.utils.decode_range(reference);
  return `${columnNumberToLetters(decoded.s.c + 1)}${decoded.s.r + 1}:${columnNumberToLetters(decoded.e.c + 1)}${decoded.e.r + 1}`;
}

// Normalize physical line endings BEFORE resolving XML character references.
// Decode each SpreadsheetML run once so an escaped CR next to LF survives and
// parts of a literal identifier in adjacent runs cannot become an escape.
function spreadsheetText(raw: unknown, value: string): string {
  if (typeof raw !== 'string' || !/[\r&_]/u.test(raw)) return value;
  const plain = /^<(t|v)(?: xml:space="preserve")?>([^<]*)<\/\1>$/u.exec(raw);
  const parts: string[] = [];
  if (plain) parts.push(plain[2]!);
  else {
    const run =
      /<r>(?:<rPr>(?:<[a-zA-Z]+(?: [\w:]+="[^"<>]*")*\/>)*<\/rPr>)?<t(?: xml:space="preserve")?>([^<]*)<\/t><\/r>/uy;
    while (run.lastIndex < raw.length) {
      const match = run.exec(raw);
      if (!match) return value;
      parts.push(match[1]!);
    }
  }
  const entities: Record<string, string> = { lt: '<', gt: '>', amp: '&', apos: "'", quot: '"' };
  return parts
    .map((part) =>
      part
        .replace(/\r\n?/gu, '\n')
        .replace(/&(lt|gt|amp|apos|quot|#\d+|#x[\da-fA-F]+);/gu, (entity, key: string) => {
          if (!key.startsWith('#')) return entities[key]!;
          const code = key.startsWith('#x')
            ? Number.parseInt(key.slice(2), 16)
            : Number(key.slice(1));
          return code <= 0x10ffff ? String.fromCodePoint(code) : entity;
        })
        .replace(/_x([\da-fA-F]{4})_/gu, (_, code: string) =>
          String.fromCharCode(Number.parseInt(code, 16)),
        ),
    )
    .join('');
}

// SheetJS keeps the original markup on shared strings only. For str and
// inlineStr use the selected tab's relationship, never its ordinal or sheetId.
// bookFiles and the relationship id are present at runtime in @e965/xlsx 0.20.3.
function parseSourceXml(xml: string, sourceLabel: string): Document {
  if (/<!DOCTYPE|<!ENTITY/iu.test(xml) || typeof DOMParser === 'undefined') {
    throw new TypeError('文件“' + sourceLabel + '”的原始 XML 无法安全解析。');
  }
  const document = new DOMParser().parseFromString(xml, 'application/xml');
  if (!document.documentElement || document.getElementsByTagName('parsererror').length) {
    throw new TypeError('文件“' + sourceLabel + '”的原始 XML 无法解析。');
  }
  return document;
}

function worksheetXml(workbook: XLSX.WorkBook, name: string, sourceLabel: string): string {
  const fail = (): never => {
    throw new TypeError('文件“' + sourceLabel + '”无法核对工作表的原始 XML 及公式。');
  };
  const tab = workbook.Workbook?.Sheets?.find((sheet) => sheet.name === name);
  if (!tab || !('id' in tab) || typeof tab.id !== 'string') return fail();
  const { files } = workbook as XLSX.WorkBook & {
    files?: Record<string, { content?: Uint8Array }>;
  };
  const decode = (path: string) => {
    const data = files?.[path]?.content;
    if (!(data instanceof Uint8Array)) return;
    try {
      return new TextDecoder('utf-8', { fatal: true }).decode(data);
    } catch {
      return undefined;
    }
  };
  const rels = decode('xl/_rels/workbook.xml.rels');
  if (!rels) return fail();
  const root = parseSourceXml(rels, sourceLabel).documentElement;
  if (
    root.localName !== 'Relationships' ||
    root.namespaceURI !== 'http://schemas.openxmlformats.org/package/2006/relationships'
  )
    return fail();
  const matches = directElements(root, 'Relationship', root.namespaceURI).filter(
    (relationship) => relationship.getAttribute('Id') === tab.id,
  );
  if (matches.length !== 1) return fail();
  const relationship = matches[0]!;
  if (
    !new Set([
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet',
      'http://purl.oclc.org/ooxml/officeDocument/relationships/worksheet',
    ]).has(relationship.getAttribute('Type') ?? '') ||
    relationship.getAttribute('TargetMode') === 'External'
  )
    return fail();
  const target = relationship.getAttribute('Target');
  if (!target) return fail();
  try {
    const url = new URL(target, 'https://xlsx.invalid/xl/workbook.xml');
    if (url.origin !== 'https://xlsx.invalid' || url.search || url.hash) return fail();
    const xml = decode(decodeURIComponent(url.pathname.slice(1)));
    if (xml !== undefined) return xml;
  } catch {
    return fail();
  }
  return fail();
}

interface SharedFormulaEntry {
  readonly address: ParsedAddress;
  readonly reference: string;
  readonly index: string | undefined;
  readonly rangeReference: string | null;
  readonly formulaCount: number;
  readonly expression: string;
  readonly hasError: boolean;
}

const spreadsheetNamespaces = new Set([
  'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
  'http://purl.oclc.org/ooxml/spreadsheetml/main',
]);

function directElements(parent: Element, name: string, namespace: string): Element[] {
  return Array.from(parent.childNodes).filter((node): node is Element => {
    const element = node as Element;
    return node.nodeType === 1 && element.localName === name && element.namespaceURI === namespace;
  });
}

function sharedFormulaIndex(value: string | null): string | undefined {
  if (value === null || !/^\+?\d+$/u.test(value.trim())) return;
  const index = Number(value.trim());
  if (!Number.isSafeInteger(index) || index > 0xffff_ffff) return;
  return index.toString();
}

function shiftSharedFormula(
  expression: string,
  rowOffset: number,
  columnOffset: number,
  sourceLabel: string,
  address: string,
): string {
  const fail = (reason: string): never => {
    throw new TypeError(
      `文件“${sourceLabel}”单元格 ${address} 的共享公式${reason}，无法安全导入。请先在工作簿副本中将该公式转为值。`,
    );
  };
  if (rowOffset === 0 && columnOffset === 0) return expression;
  const tokenizer =
    /"(?:[^"]|"")*"|'(?:[^']|'')*'!|\$?(?:[\p{L}_\\][\p{L}\p{N}\p{M}_.\\$]*|(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?)|\s+|./uy;
  const parts: string[] = [];
  while (tokenizer.lastIndex < expression.length) {
    const token = tokenizer.exec(expression)?.[0];
    if (token === undefined) return fail('含有无法识别的表达式');
    parts.push(token);
  }
  const tokens = parts
    .map((text, index) => ({ text, index }))
    .filter(({ text }) => !/^\s+$/u.test(text));
  const translatedColumn = (column: number, original: string) => {
    if (original.startsWith('$') || columnOffset === 0) return original;
    const shifted = column + (original.startsWith('$') ? 0 : columnOffset);
    if (shifted < 1 || shifted > 16_384) return fail('平移后超出工作表边界');
    const letters = columnNumberToLetters(shifted);
    return (
      (original.startsWith('$') ? '$' : '') +
      (/[a-z]/u.test(original) ? letters.toLowerCase() : letters)
    );
  };
  const translatedRow = (row: number, absolute: boolean) => {
    const shifted = row + (absolute ? 0 : rowOffset);
    if (shifted < 1 || shifted > 1_048_576) return fail('平移后超出工作表边界');
    return (absolute ? '$' : '') + shifted;
  };
  for (const [position, { text, index }] of tokens.entries()) {
    if (text.startsWith('"') && text.length > 1) continue;
    if (text.startsWith("'") && text.endsWith('!')) {
      if (/[\[\]]/u.test(text)) return fail('含有暂不支持的结构化或外部工作簿引用');
      if (text.includes(':')) return fail('含有暂不支持的三维工作表引用');
      continue;
    }
    if (text === '"' || text === "'") return fail('含有未结束的字符串或工作表引用');
    if (text === '[' || text === ']') return fail('含有暂不支持的结构化或外部工作簿引用');
    const previous = tokens[position - 1]?.text;
    const next = tokens[position + 1]?.text;
    if (text === ':' && tokens[position + 2]?.text === '!')
      return fail('含有暂不支持的三维工作表引用');
    if (next === '!' || next === '(') continue;
    const address = parseCellAddress(text);
    if (address) {
      const reference = /^(\$?[A-Za-z]{1,3})(\$?)([1-9]\d*)$/u.exec(text)!;
      parts[index] =
        translatedColumn(address.column, reference[1]!) +
        translatedRow(address.row, reference[2] === '$');
      continue;
    }
    const peer =
      next === ':'
        ? tokens[position + 2]?.text
        : previous === ':'
          ? tokens[position - 2]?.text
          : undefined;
    if (peer && /^\$?[A-Za-z]{1,3}$/u.test(text) && /^\$?[A-Za-z]{1,3}$/u.test(peer)) {
      const column = parseCellAddress(text + '1')?.column;
      if (column === undefined) return fail('含有超出工作表边界的整列引用');
      parts[index] = translatedColumn(column, text);
    } else if (peer && /^\$?[1-9]\d*$/u.test(text) && /^\$?[1-9]\d*$/u.test(peer)) {
      const row = Number(text.replace('$', ''));
      if (row > 1_048_576) return fail('含有超出工作表边界的整行引用');
      parts[index] = translatedRow(row, text.startsWith('$'));
    }
  }
  return parts.join('');
}

function readSharedFormulas(
  xml: string,
  worksheet: XLSX.WorkSheet,
  range: ParsedRange,
  sourceLabel: string,
): ReadonlyMap<string, string> {
  if (!/<(?:[^\s<>/:]+:)?f(?=[\s/>])/u.test(xml)) return new Map();
  const fail = (reference: string, reason: string): never => {
    throw new TypeError(
      `文件“${sourceLabel}”单元格 ${reference} 的共享公式${reason}，无法安全导入。请先在工作簿副本中将该公式转为值。`,
    );
  };
  const document = parseSourceXml(xml, sourceLabel);
  const root = document.documentElement;
  const namespace = root?.namespaceURI ?? '';
  if (
    !root ||
    root.localName !== 'worksheet' ||
    !spreadsheetNamespaces.has(namespace) ||
    document.getElementsByTagName('parsererror').length
  )
    fail(range.canonical, '所在工作表 XML 无法解析');
  const sheetData = directElements(root, 'sheetData', namespace);
  if (sheetData.length !== 1) fail(range.canonical, '所在工作表 XML 结构无效');

  const contains = (area: ParsedRange, address: ParsedAddress) =>
    address.row >= area.start.row &&
    address.row <= area.end.row &&
    address.column >= area.start.column &&
    address.column <= area.end.column;
  const selected: SharedFormulaEntry[] = [];
  const masters = new Map<string, SharedFormulaEntry | null>();
  const occurrences = new Map<string, number>();
  let rowNumber = 0;
  for (const row of directElements(sheetData[0]!, 'row', namespace)) {
    const declaredRow = row.getAttribute('r');
    rowNumber = declaredRow ? Number(declaredRow) : rowNumber + 1;
    if (
      !Number.isInteger(rowNumber) ||
      rowNumber < 1 ||
      rowNumber > 1_048_576 ||
      (declaredRow && !/^\d+$/u.test(declaredRow))
    )
      return fail(range.canonical, '所在工作表含有无效行号');
    let columnNumber = 0;
    for (const cell of directElements(row, 'c', namespace)) {
      const declaredAddress = cell.getAttribute('r');
      const address = declaredAddress
        ? parseCellAddress(declaredAddress)
        : { row: rowNumber, column: columnNumber + 1 };
      if (!address || address.row !== rowNumber || address.column > 16_384)
        return fail(declaredAddress || range.canonical, '所在工作表含有无效单元格地址');
      columnNumber = address.column;
      const reference = columnNumberToLetters(address.column) + address.row;
      occurrences.set(reference, (occurrences.get(reference) ?? 0) + 1);
      const formula = directElements(cell, 'f', namespace);
      const node = formula.find((candidate) => candidate.getAttribute('t') === 'shared');
      if (!node) continue;
      const entry: SharedFormulaEntry = {
        address,
        reference,
        index: sharedFormulaIndex(node.getAttribute('si')),
        rangeReference: node.hasAttribute('ref') ? node.getAttribute('ref') : null,
        formulaCount: formula.length,
        expression: node.textContent ?? '',
        hasError: cell.getAttribute('t') === 'e',
      };
      if (contains(range, address)) selected.push(entry);
      if (entry.index !== undefined && entry.rangeReference !== null) {
        masters.set(entry.index, masters.has(entry.index) ? null : entry);
      }
    }
  }
  const imported = new Map<string, string>();
  const prepared = new Map<string, ParsedRange>();
  for (const entry of selected) {
    const cell = worksheet[entry.reference];
    if (entry.hasError || cell?.t === 'e') {
      throw new TypeError(
        `文件“${sourceLabel}”单元格 ${entry.reference} 含 Excel 错误值，无法安全导入。请先检查原表后重试。`,
      );
    }
    if (entry.formulaCount !== 1) return fail(entry.reference, '包含重复公式节点');
    if (occurrences.get(entry.reference) !== 1) return fail(entry.reference, '包含重复单元格地址');
    const index = entry.index;
    if (index === undefined) return fail(entry.reference, '缺少有效的共享公式编号');
    const master = masters.get(index);
    if (!master) return fail(entry.reference, '没有唯一的主公式');
    if (!prepared.has(index)) {
      if (master.formulaCount !== 1) return fail(entry.reference, '包含重复公式节点');
      if (occurrences.get(master.reference) !== 1)
        return fail(master.reference, '包含重复单元格地址');
      const rangeReference = master.rangeReference;
      if (!rangeReference || !master.expression.trim())
        return fail(entry.reference, '缺少有效的主公式或共享区域');
      let sharedRange: ParsedRange;
      try {
        sharedRange = parseRange(
          rangeReference.includes(':') ? rangeReference : rangeReference + ':' + rangeReference,
        );
      } catch {
        return fail(entry.reference, '缺少有效的共享区域');
      }
      if (!contains(sharedRange, master.address))
        return fail(entry.reference, '主公式不在声明的共享区域内');
      prepared.set(index, sharedRange);
    }
    if (!contains(prepared.get(index)!, entry.address))
      return fail(entry.reference, '从属单元格超出主公式声明的共享区域');
    const expression = shiftSharedFormula(
      master.expression,
      entry.address.row - master.address.row,
      entry.address.column - master.address.column,
      sourceLabel,
      entry.reference,
    );
    imported.set(entry.reference, expression);
  }
  return imported;
}

function recoverSheetText(
  xml: string | undefined,
  worksheet: XLSX.WorkSheet,
  range: ParsedRange,
): void {
  if (!xml || !/\st="(?:str|inlineStr)"/u.test(xml)) return;
  const start = xml.indexOf('<sheetData>');
  const end = xml.indexOf('</sheetData>', start);
  if (start < 0 || end < 0) return;
  const data = xml.slice(start, end);
  // Only handle ordinary scalar cells. Never interpret embedded markup,
  // cached formula values, phonetics or unsupported extensions as plain text.
  if (data.includes('<!') || data.includes('<?')) return;
  const cells = /<c\s[^<>]*>/gu;
  let match;
  while ((match = cells.exec(data))) {
    const tag = match[0];
    const type = /\st="(str|inlineStr)"/u.exec(tag)?.[1];
    if (!type || tag.endsWith('/>')) continue;
    const close = data.indexOf('</c>', cells.lastIndex);
    if (close < 0) break;
    const body = data.slice(cells.lastIndex, close).trim();
    cells.lastIndex = close + 4;
    if (!/[\r&_]/u.test(body)) continue;
    const ref = /\sr="([A-Z]{1,3}[1-9]\d*)"/u.exec(tag)?.[1];
    if (!ref) continue;
    const address = parseCellAddress(ref);
    if (
      !address ||
      address.row < range.start.row ||
      address.row > range.end.row ||
      address.column < range.start.column ||
      address.column > range.end.column
    )
      continue;
    const cell = worksheet[ref];
    if (
      cell?.t !== 's' ||
      cell.f !== undefined ||
      cell.F !== undefined ||
      cell.r !== undefined ||
      typeof cell.v !== 'string'
    )
      continue;
    if (type === 'str' && body.startsWith('<v')) cell.v = spreadsheetText(body, cell.v);
    if (type === 'inlineStr' && body.startsWith('<is>') && body.endsWith('</is>')) {
      cell.v = spreadsheetText(body.slice(4, -5), cell.v);
    }
  }
}

interface SheetInput {
  readonly worksheet: XLSX.WorkSheet;
  readonly date1904: boolean;
  readonly typedSheet?: XLSX.WorkSheet;
  readonly sharedFormulas?: ReadonlyMap<string, string>;
}

const millisecondsPerDay = 86_400_000;
const excelDateEpoch = Date.UTC(1899, 11, 30);

function numericDate(serial: number, date1904: boolean, typed?: XLSX.CellObject): Date | undefined {
  // Round the fractional day before adding the epoch. SheetJS's conversion
  // to Date clips sub-millisecond error even on a whole second saved by Excel.
  const whole = Math.floor(serial);
  const milliseconds = Math.round((serial - whole) * millisecondsPerDay);
  const day = whole + (date1904 ? 1462 : 0);
  // Only a real ISO date (1900-02-28) can have a typed Date at serial 60.
  // A numeric value on the fictitious day, or rounding into it, is ambiguous.
  if (day === 60) return typed?.v instanceof Date ? typed.v : undefined;
  if (day === 59 && milliseconds === millisecondsPerDay) return;
  return new Date(excelDateEpoch + (day < 60 ? day + 1 : day) * millisecondsPerDay + milliseconds);
}

function cellValue(input: SheetInput, address: ParsedAddress, sourceLabel: string): SheetCellValue {
  const ref = XLSX.utils.encode_cell({ r: address.row - 1, c: address.column - 1 });
  const cell = input.worksheet[ref];
  if (cell?.t === 'e') {
    throw new TypeError(
      `文件“${sourceLabel}”单元格 ${ref} 含 Excel 错误值，无法安全导入。请先检查原表后重试。`,
    );
  }
  // SheetJS can expose a formula without a cached value as a stub (t = 'z').
  const sharedFormula = input.sharedFormulas?.get(ref);
  if (sharedFormula !== undefined) return `=${sharedFormula}`;
  if (!cell) return undefined;
  if (cell.f !== undefined) return `=${cell.f}`;
  if (cell.F !== undefined) {
    throw new TypeError(
      `文件“${sourceLabel}”单元格 ${ref} 属于数组公式 ${cell.F}，没有独立公式，无法按表达式导入。请调整范围或在工作簿副本中转为值。`,
    );
  }
  if (cell.t === 'z') return undefined;
  if (cell.t === 'n' && typeof cell.v === 'number') {
    const typed = input.typedSheet?.[ref];
    if (typed?.t === 'd' || (typeof cell.z === 'string' && XLSX.SSF.is_date(cell.z))) {
      const date = numericDate(cell.v, input.date1904, typed);
      if (date === undefined) {
        throw new TypeError(
          `文件“${sourceLabel}”单元格 ${ref} 的日期或时间序列无法还原，请检查原表。`,
        );
      }
      if (Number.isFinite(date.getTime())) return date;
      throw new TypeError(`文件“${sourceLabel}”单元格 ${ref} 的日期无法读取。`);
    }
  }
  if (cell.v === undefined || cell.v === null) return null;
  if (typeof cell.v === 'string') return spreadsheetText(cell.r, cell.v);
  if ((typeof cell.v === 'number' && Number.isFinite(cell.v)) || typeof cell.v === 'boolean')
    return cell.v;
  throw new TypeError(`文件“${sourceLabel}”单元格 ${ref} 含不支持的值类型。`);
}

function arrayBufferFrom(value: unknown): ArrayBuffer {
  if (value instanceof ArrayBuffer) return value;
  if (ArrayBuffer.isView(value)) {
    const view = new Uint8Array(value.buffer, value.byteOffset, value.byteLength);
    return view.slice().buffer;
  }
  throw new TypeError('XLSX 库没有返回可下载的工作簿内容。');
}

// In an Excel Calibri 12 printout, runs of wide Latin letters overrun the
// width that fits 30 digits. Allow isolated wide letters a unit of padding.
function printedLineWidth(line: string): number {
  let width = 0;
  let latinExtra = 0;
  for (const character of line) {
    if (/\p{Mark}/u.test(character) || character === '\u200d') continue;
    if (character === '\t') width += 4;
    else if (character.codePointAt(0)! > 0xff) width += 2;
    else {
      width += 1;
      if (/[MW@]/u.test(character)) latinExtra += 1;
      else if (/[mw%]/u.test(character)) latinExtra += 0.5;
      else if (/[DGHNOQU]/u.test(character)) latinExtra += 0.375;
      else if (/[AV]/u.test(character)) latinExtra += 0.125;
    }
  }
  return width + Math.max(0, latinExtra - 1);
}

function outputColumnWidths(
  columns: readonly string[],
  rows: readonly (readonly SheetCellValue[])[],
  compact: boolean,
): { wch: number }[] {
  function contentWidth(text: string) {
    if (!compact || !/[\r\n]/u.test(text)) return [...text].length;
    // Hard breaks add height, not width. Counting all lines as one can push
    // the adjacent change-log columns onto another printed page.
    return text
      .split(/\r\n|\r|\n/u)
      .reduce((width, line) => Math.max(width, Math.ceil(printedLineWidth(line))), 0);
  }
  return columns.map((header, columnIndex) => {
    const longest = rows.reduce((width, row) => {
      const value = row[columnIndex];
      if (value === null || value === undefined) return width;
      const text = value instanceof Date ? value.toISOString() : String(value);
      return Math.max(width, contentWidth(text));
    }, contentWidth(header));
    // Keep exported sheets readable without allowing an unusually long note to
    // consume the whole window. Excel's width unit is approximately one glyph.
    return { wch: Math.min(32, Math.max(10, longest + 2)) };
  });
}

export interface XlsxLongTextCell {
  readonly address: string;
  readonly text: string;
}

export type XlsxA4Print = boolean | 'compact';

const maximumRowHeight = 409.5;

function textRowHeight(lines: number): number {
  return lines * 18 + 3;
}

function outputTextLayout(
  matrix: readonly (readonly SheetCellValue[])[],
  widths: readonly { wch: number }[],
  compact: boolean,
) {
  const wrappedCells = new Set<string>();
  const compactCells = new Set<string>();
  const rowHeights: XLSX.RowInfo[] = [];
  const longTextCells: XlsxLongTextCell[] = [];
  matrix.forEach((row, rowIndex) => {
    let rowLines = 1;
    row.forEach((value, columnIndex) => {
      if (typeof value !== 'string') return;
      const lines = value.split(/\r\n|\r|\n/u);
      const capacity = Math.max(1, widths[columnIndex]!.wch - 2);
      const estimatedLines = lines.reduce(
        (total, line) => total + Math.max(1, Math.ceil(printedLineWidth(line) / capacity)),
        0,
      );
      if (estimatedLines < 2) return;
      const address = XLSX.utils.encode_cell({ r: rowIndex, c: columnIndex });
      wrappedCells.add(address);
      if (textRowHeight(estimatedLines) > maximumRowHeight) {
        longTextCells.push({ address, text: value });
        // Calibri 9.5 prints at about 12.5 pt per line in desktop Excel.
        // Keep the warning even when the estimate fits, as fonts can vary.
        if (compact && estimatedLines * 12.5 + 3 <= maximumRowHeight) compactCells.add(address);
      }
      rowLines = Math.max(rowLines, estimatedLines);
    });
    if (compact && rowLines === 1) {
      rowHeights[rowIndex] = { hpt: 18 };
    } else if (rowLines > 1) {
      // Calibri 12 uses a generous 18 pt line box plus padding. Excel's 409.5 pt
      // row limit means arbitrarily long text still needs native/manual review.
      rowHeights[rowIndex] = { hpt: Math.min(maximumRowHeight, textRowHeight(rowLines)) };
    }
  });
  return { wrappedCells, compactCells, rowHeights, longTextCells };
}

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
      numericDate(candidate, false)?.getTime() === time &&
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
    let serial =
      (time - excelDateEpoch) / millisecondsPerDay - (time < firstExcelMarchDate ? 1 : 0);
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
  compactCells: ReadonlySet<string>,
): { stylesXml: string; worksheetXml: string } {
  if (wrappedCells.size === 0) return { stylesXml, worksheetXml };
  const invalidLayout = () => new TypeError('XLSX 输出文本布局与预期不符，无法安全设置换行。');
  // Called only AFTER the complete original fresh-writer validation. @e965/xlsx
  // 0.20.3 ignores cell.s alignment on write. Add our own wrapped styles only
  // to the verified text cells and leave all date/number XFs in place.
  const xfs = /<cellXfs count="([1-9]\d*)">([\s\S]*?)<\/cellXfs>/u.exec(stylesXml)!;
  const wrappedStyle = Number(xfs[1]);
  const seen = new Set<string>();
  const wrappedWorksheet = worksheetXml.replace(/<c\b[^>]*>/gu, (tag) => {
    const address = /^<c r="([A-Z]+[1-9]\d*)"/u.exec(tag)![1]!;
    if (!wrappedCells.has(address)) return tag;
    if (seen.has(address) || /\ss=/u.test(tag) || !/\st="str"/u.test(tag)) throw invalidLayout();
    seen.add(address);
    const style = compactCells.has(address) ? wrappedStyle + 1 : wrappedStyle;
    return tag.replace(`r="${address}"`, `r="${address}" s="${style}"`);
  });
  if (seen.size !== wrappedCells.size) throw invalidLayout();
  let wrappedXf =
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1">' +
    '<alignment vertical="top" wrapText="1"/></xf>';
  let count = wrappedStyle + 1;
  if (compactCells.size) {
    const fonts = generatedDefaultFontsXml.replace('<scheme val="minor"/>', '');
    const compactFont =
      '<font><sz val="9.5"/><color theme="1"/><name val="Calibri"/><family val="2"/></font>';
    stylesXml = stylesXml.replace(
      fonts,
      fonts.replace('count="1"', 'count="2"').replace('</fonts>', `${compactFont}</fonts>`),
    );
    wrappedXf += wrappedXf.replace('fontId="0"', 'fontId="1" applyFont="1"');
    count++;
  }
  return {
    stylesXml: stylesXml.replace(
      xfs[0],
      `<cellXfs count="${count}">${xfs[2]}${wrappedXf}</cellXfs>`,
    ),
    worksheetXml: wrappedWorksheet,
  };
}

// A4 with Excel's usual margins leaves about 495 pt portrait or 740 pt landscape.
// The measured Calibri 12 sample uses about 6 pt per width unit including padding.
// Above ~155 units the one-page setting would shrink 12 pt below about 9.5 pt.
function a4Worksheet(xml: string, width: number, compact: boolean, reducedFont: boolean): string {
  const portrait = width <= 80;
  // Do not shrink 9.5 pt cells a second time to fit an entire wide sheet.
  const fit = !reducedFont && width <= 155;
  if (
    !xml.includes('<dimension ') ||
    !xml.includes('</sheetData>') ||
    /<(?:sheetPr|pageSetup|pageMargins)\b/u.test(xml)
  )
    throw new TypeError('无法为此工作表设置 A4 打印排版。');
  const settings = fit ? ' fitToWidth="1" fitToHeight="0"' : '';
  const orientation = portrait ? 'portrait' : 'landscape';
  const margins = compact
    ? '<pageMargins left="0.25" right="0.25" top="0.5" bottom="0.5" header="0.25" footer="0.25"/>'
    : '';
  const page = `${margins}<pageSetup paperSize="9" orientation="${orientation}"${settings}/>`;
  const sheet = fit
    ? xml.replace('<dimension ', '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><dimension ')
    : xml;
  return sheet.replace('</sheetData>', `</sheetData>${page}`);
}

// The writer uses t="str", which @e965/xlsx decodes twice. A literal entity or
// CDATA opener can consequently be interpreted on the second pass. In addition,
// SpreadsheetML itself decodes _xHHHH_ once, including when an escaped control
// character supplies the final underscore. Protect only ambiguous text cells.
const ambiguousText =
  /_x[\da-f]{4}[_\u0000-\u0008\u000b-\u001f\ufffe\uffff]|&(?:quot|apos|gt|lt|amp|#x?[\da-f]+);|<!\[CDATA\[/iu;

function literalString(original: string, compact: boolean): string {
  // Escape literal underscores before encoding actual controls. Two escapes
  // can share an underscore. Keep the length check and layout on the raw value.
  const protectedText = original.replace(
    /_(?=x[\da-f]{4}[_\u0000-\u0008\u000b-\u001f\ufffe\uffff])/giu,
    '_x005F_',
  );
  const text = (part: string) =>
    '<t xml:space="preserve">' +
    part
      .replace(/&/gu, '&amp;')
      .replace(/</gu, '&lt;')
      .replace(/>/gu, '&gt;')
      .replace(
        /[\u0000-\u0008\u000b-\u001f\ufffe\uffff]/gu,
        (ch) => `_x${ch.charCodeAt(0).toString(16).padStart(4, '0').toUpperCase()}_`,
      ) +
    '</t>';
  // On Save As, Excel joins a partial escape and the next control into
  // e.g. _x0041_x000D_. A run boundary with an explicit matching font keeps
  // the control distinct even after Excel removes the protective _x005F_.
  const parts: string[] = [];
  let start = 0;
  for (const match of protectedText.matchAll(
    /_x[\da-f]{4}(?=[\u0000-\u0008\u000b-\u001f\ufffe\uffff])/giu,
  )) {
    const end = match.index + match[0].length;
    parts.push(protectedText.slice(start, end));
    start = end;
  }
  if (!parts.length) return text(protectedText);
  parts.push(protectedText.slice(start));
  // Later runs without rPr fall back to the host default (e.g. SimSun 10),
  // even when the cell itself has the compact font.
  const font = `<rPr><rFont val="Calibri"/><sz val="${compact ? 9.5 : 12}"/></rPr>`;
  return parts.map((part) => `<r>${font}${text(part)}</r>`).join('');
}

function inlineLiteralCells(
  xml: string,
  literals: ReadonlyMap<string, string>,
  compactCells: ReadonlySet<string>,
): string {
  if (!literals.size) return xml;
  const invalid = () => new TypeError('XLSX 输出的文本单元格与预期不符，无法安全保留原文。');
  const seen = new Set<string>();
  const result = xml.replace(
    /<c r="([A-Z]+[1-9]\d*)"( s="[1-9]\d*")? t="str"(?: xml:space="preserve")?><v(?: xml:space="preserve")?>[^<]*<\/v><\/c>/gu,
    (cell, address: string, style: string | undefined) => {
      const original = literals.get(address);
      if (original === undefined) return cell;
      if (seen.has(address)) throw invalid();
      seen.add(address);
      const text = literalString(original, compactCells.has(address));
      return `<c r="${address}"${style ?? ''} t="inlineStr"><is>${text}</is></c>`;
    },
  );
  if (seen.size !== literals.size) throw invalid();
  return result;
}

function serializeScalarWorkbook(
  workbook: XLSX.WorkBook,
  layout: ReturnType<typeof outputTextLayout>,
  literals: ReadonlyMap<string, string>,
  print?: { width: number; compact: boolean },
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
  const readable = wrapScalarText(
    explicitStyles,
    worksheetXml,
    layout.wrappedCells,
    layout.compactCells,
  );
  const literalSheet = inlineLiteralCells(readable.worksheetXml, literals, layout.compactCells);
  const outputSheet = print
    ? a4Worksheet(literalSheet, print.width, print.compact, layout.compactCells.size > 0)
    : literalSheet;
  const encoder = new TextEncoder();
  for (const [name, value] of [
    ['xl/_rels/workbook.xml.rels', withoutRelationship],
    ['[Content_Types].xml', withoutContentType],
    ['xl/styles.xml', readable.stylesXml],
    ['xl/worksheets/sheet1.xml', outputSheet],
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

export interface XlsxOutputOptions {
  readonly a4Print?: XlsxA4Print;
  readonly sheetName?: string;
  readonly numberFormats?: SheetNumberFormats;
}

/** Serialize one-sheet output with explicit cell types; text values are never formulas. */
export function serializeSheetBatchXlsx(
  columns: readonly string[],
  rows: readonly (readonly SheetCellValue[])[],
  optionsOrName?: string | XlsxOutputOptions,
): ArrayBuffer {
  const options = typeof optionsOrName === 'string' ? { sheetName: optionsOrName } : optionsOrName;
  return prepareSheetBatchXlsx(columns, rows, options).bytes;
}

/** Keep any print limitations bound to the exact matrix used for this download. */
export function prepareSheetBatchXlsx(
  columns: readonly string[],
  rows: readonly (readonly SheetCellValue[])[],
  options?: XlsxOutputOptions,
): { bytes: ArrayBuffer; longTextCells: readonly XlsxLongTextCell[]; compactedCount: number } {
  validateSheetBatchXlsxOutputSize(rows.length, columns.length);

  // The writer otherwise copies its module-global SSF table, which reads of
  // uploaded workbooks can change. Keep this fresh scalar output independent of
  // import history; the writer allocates only its actually used date formats.
  const workbook = Object.assign(XLSX.utils.book_new(), { SSF: { 0: 'General' } });
  workbook.Workbook = { WBProps: { date1904: false } };
  const worksheet: XLSX.WorkSheet = {};
  const literals = new Map<string, string>();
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
        worksheet[address] = { t: 's', v: value };
        if (ambiguousText.test(value)) literals.set(address, value);
      } else if (typeof value === 'boolean') {
        worksheet[address] = { t: 'b', v: value };
      } else if (typeof value === 'number' && Number.isFinite(value)) {
        const format =
          rowIndex > 0 ? options?.numberFormats?.[rowIndex - 1]?.[columnIndex] : undefined;
        if (format !== undefined && !isSheetNumberFormat(format))
          throw new TypeError('XLSX 数值格式仅支持明确列出的两位小数格式。');
        worksheet[address] = { t: 'n', v: value, ...(format ? { z: format } : {}) };
      } else {
        throw new TypeError(`第 ${rowIndex + 1} 行第 ${columnIndex + 1} 列含不支持的值。`);
      }
    });
  });
  worksheet['!ref'] = XLSX.utils.encode_range({
    s: { r: 0, c: 0 },
    e: { r: rows.length, c: columns.length - 1 },
  });
  const compact = options?.a4Print === 'compact';
  const widths = outputColumnWidths(columns, rows, compact);
  const layout = outputTextLayout(matrix, widths, compact);
  // Whole Excel width units include padding and avoid a host-specific rounding
  // of the library's fractional wch conversion on a subsequent native save.
  worksheet['!cols'] = compact ? widths.map(({ wch }) => ({ width: wch + 1 })) : widths;
  if (layout.rowHeights.length > 0) worksheet['!rows'] = layout.rowHeights;
  const sheetName = options?.sheetName ?? '合并结果';
  XLSX.utils.book_append_sheet(workbook, worksheet, sheetName);
  let print: { width: number; compact: boolean } | undefined;
  if (options?.a4Print) {
    print = { width: widths.reduce((total, column) => total + column.wch + 1, 0), compact };
    workbook.Workbook.Names = [
      {
        Name: '_xlnm.Print_Titles',
        Sheet: 0,
        Ref: "'" + sheetName.replaceAll("'", "''") + "'!$1:$1",
      },
    ];
  }
  return {
    bytes: serializeScalarWorkbook(workbook, layout, literals, print),
    longTextCells: layout.longTextCells,
    compactedCount: layout.compactCells.size,
  };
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

  const workbook = readWorkbook(bytes, sourceFile, resolved.maximumBytes, sheetName);
  const worksheet = getWorksheet(workbook, sheetName);
  const sourceLabel = `${sourceFile} · ${sheetName}!${range.canonical}`;
  rejectExcelErrorsInRange(worksheet, range, sourceLabel);
  const xml = worksheetXml(workbook, sheetName, sourceLabel);
  const sharedFormulas = readSharedFormulas(xml, worksheet, range, sourceLabel);
  recoverSheetText(xml, worksheet, range);
  // Numeric mode preserves serials but erases the type of ISO (t="d") cells
  // without a date style. Ask SheetJS for types only on sheets that may use it.
  const input: SheetInput = {
    worksheet,
    date1904: workbook.Workbook?.WBProps?.date1904 === true,
    sharedFormulas,
    ...(!xml || /\st\s*=\s*["']d["']/u.test(xml)
      ? {
          typedSheet: getWorksheet(
            readWorkbook(bytes, sourceFile, resolved.maximumBytes, sheetName, true),
            sheetName,
          ),
        }
      : {}),
  };
  const sourceHeaders = Array.from({ length: columnCount }, (_, index) =>
    toHeader(
      cellValue(input, { row: range.start.row, column: range.start.column + index }, sourceLabel),
      index,
    ),
  );
  const rows: SheetCellValue[][] = [];
  for (let row = range.start.row + 1; row <= range.end.row; row += 1) {
    rows.push(
      Array.from({ length: columnCount }, (_, index) =>
        cellValue(input, { row, column: range.start.column + index }, sourceLabel),
      ),
    );
  }

  const numberFormats: (SheetNumberFormat | undefined)[][] = rows.map((row, rowIndex) =>
    row.map((value, columnIndex) => {
      if (typeof value !== 'number') return undefined;
      const address = XLSX.utils.encode_cell({
        r: range.start.row + rowIndex,
        c: range.start.column + columnIndex - 1,
      });
      const format = worksheet[address]?.z;
      return isSheetNumberFormat(format) ? format : undefined;
    }),
  );
  return {
    sourceLabel,
    sourceHeaders,
    rows,
    ...(numberFormats.some((row) => row.some(Boolean)) ? { numberFormats } : {}),
    provenance: {
      sourceFile,
      sheetName,
      selectedRange: range.canonical,
      firstDataRow: range.start.row + 1,
    },
  };
}
