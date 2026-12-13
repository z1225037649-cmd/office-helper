import { lineRange, type InspectionItem, type SourceLine } from './model';

// Parse decimal strings without passing currency through binary floating point.
function decimal(value: string, places: number): bigint | undefined {
  const match = /^(\d{1,16}|\d{1,3}(?:,\d{3}){1,5})(?:\.(\d+))?$/u.exec(value);
  if (!match || (match[2]?.length ?? 0) > places) return undefined;
  return BigInt(match[1]!.replaceAll(',', '') + (match[2] ?? '').padEnd(places, '0'));
}

export function money(value: string): bigint | undefined {
  const text = value.trimStart();
  const amount = /^(?:人民币\s*)?¥?\s*(\d+(?:,\d+)*(?:\.\d+)?)(?:\s*([万亿]))?(?:\s*元)?/u.exec(
    text,
  );
  if (!amount) return undefined;
  // A number followed by an unknown unit must never be treated as a bare yuan amount.
  const next = text.slice(amount[0].length).trimStart();
  if (
    !/^(?:$|,(?!\d)|[;。!、)]|\((?:大写|小写|含税|不含税)|数量|单价|合计|总价|总金额|小计|大写|小写)/u.test(
      next,
    )
  )
    return undefined;
  const places = amount[2] === '亿' ? 10 : amount[2] === '万' ? 6 : 2;
  return decimal(amount[1]!, places);
}

export function yuan(cents: bigint): string {
  return `${cents / 100n}.${String(cents % 100n).padStart(2, '0')} 元`;
}

type PriceField = 'quantity' | 'unit' | 'total';
type PriceRow = Partial<Record<PriceField, string>>;

const fieldPattern =
  /采购数量|数量|工程量|(?:含税|不含税|综合)?单价|总金额|合计|总价|小计|合价|金额/gu;
function fieldName(name: string): PriceField {
  if (name.endsWith('量')) return 'quantity';
  return name.endsWith('单价') ? 'unit' : 'total';
}

function difference(expected: bigint, stated: bigint) {
  if (expected === stated) return '两者一致。';
  return `两者不一致，所列金额${stated > expected ? '多' : '少'} ${yuan(stated > expected ? stated - expected : expected - stated)}。`;
}

function checkRow(
  original: SourceLine,
  row: PriceRow,
  items: InspectionItem[],
  related?: SourceLine,
) {
  const count = (row.quantity ?? '').replace(
    /\s*(?:件|个|台|套|项|份|箱|次|吨|米|平方米|人|天|月|年)$/u,
    '',
  );
  const quantity = decimal(count, 6);
  const price = money(row.unit ?? '');
  const stated = money(row.total ?? '');
  if (quantity === undefined || price === undefined || stated === undefined) {
    items.push({
      category: 'amount',
      original,
      related,
      attention: true,
      reason: '数量、单价或合计的单位、精度或格式无法核对，请手工复算。',
    });
    return;
  }
  const expected = (quantity * price + 500000n) / 1000000n;
  items.push({
    category: 'amount',
    original,
    related,
    attention: expected !== stated,
    reason: `数量 × 单价按分四舍五入为 ${yuan(expected)}，所列合计为 ${yuan(stated)}，${difference(expected, stated)}`,
  });
  return { expected, stated };
}

function splitCells(text: string, delimiter: string) {
  if (delimiter === '|') text = text.trim().replace(/^\||\|$/gu, '');
  return (delimiter === ' ' ? text.trim().split(/\s+/u) : text.split(delimiter)).map((cell) =>
    cell.trim(),
  );
}

function priceHeader(text: string) {
  if (!/(?:数量|工程量)/u.test(text) || !text.includes('单价')) return;
  const delimiter = ['\t', '|', ','].find((character) => text.includes(character)) ?? ' ';
  const headings = splitCells(text, delimiter);
  const columns: Partial<Record<PriceField, number>> = {};
  for (const [index, heading] of headings.entries()) {
    const name = heading.replace(/\s/gu, '').replace(/(?:\(.*\)|\/.*)$/u, '');
    if (
      !/^(?:采购数量|数量|工程量|(?:含税|不含税|综合|投标)?(?:单价|总价|金额|合价)|总金额|合计|小计|价税合计)$/u.test(
        name,
      )
    )
      continue;
    const field = fieldName(name);
    if (columns[field] !== undefined) return;
    columns[field] = index;
  }
  const { quantity, unit, total } = columns;
  if (quantity === undefined || unit === undefined || total === undefined) return;
  return { delimiter, headings, quantity, unit, total };
}

function withCurrency(value: string, heading: string) {
  const suffix = /(?:\(|\/)([^)/]+)/u.exec(heading.replace(/\s/gu, ''))?.[1];
  if (!suffix || /^(?:含税|不含税)$/u.test(suffix)) return value;
  if (!/^(?:人民币)?[万亿]?元$/u.test(suffix)) return '';
  return /\d$/u.test(value) ? value + suffix.replace('人民币', '') : value;
}

function checkTable(
  lines: SourceLine[],
  start: number,
  header: NonNullable<ReturnType<typeof priceHeader>>,
  items: InspectionItem[],
) {
  const { headings, delimiter, quantity, unit, total } = header;
  const related = lines[start]!;
  let expected = 0n;
  let stated = 0n;
  let incomplete = false;
  let count = 0;
  let index = start + 1;
  for (; index < lines.length; index++) {
    const original = lines[index]!;
    if (original.line !== lines[index - 1]!.line + 1) break;
    const text = original.text.normalize('NFKC');
    if (delimiter === '|' && /^[\s|:-]+$/u.test(text)) continue;
    const cells = splitCells(text, delimiter);
    const summary =
      /^\s*(?:[|\s]*)(?:总计|合计|小计|价税合计|投标总报价|总报价)\s*[:=]?\s*[|,]?\s*/u.exec(text);
    if (count && summary) {
      const field =
        cells[total] || text.slice(summary[0].length).replace(/^[\s|,]+|[\s|,]+$/gu, '');
      const amount = money(withCurrency(field, headings[total]!));
      const valid = !incomplete && amount !== undefined;
      items.push({
        category: 'amount',
        original,
        related,
        attention: !valid || amount !== stated || amount !== expected,
        reason: valid
          ? `${count} 行所列金额之和为 ${yuan(stated)}，逐行复算之和为 ${yuan(expected)}，表中合计为 ${yuan(amount)}，${difference(expected, amount)}${stated !== amount ? '所列明细之和与表中合计不一致。' : ''}`
          : '明细或合计含缺失、无法识别的金额，请手工核对整表合计。',
      });
      return index;
    }
    if (!cells.some((cell) => /\d/u.test(cell)) || !text.includes(delimiter) || priceHeader(text))
      break;
    if (cells.length !== headings.length && !/^\d/u.test(cells[quantity] ?? '')) break;
    const row =
      cells.length === headings.length
        ? {
            quantity: cells[quantity],
            unit: withCurrency(cells[unit]!, headings[unit]!),
            total: withCurrency(cells[total]!, headings[total]!),
          }
        : {};
    const values = checkRow(original, row, items, related);
    count++;
    if (!values) incomplete = true;
    else {
      expected += values.expected;
      stated += values.stated;
    }
  }
  return index - 1;
}

function labelledPrices(text: string) {
  const labels = Array.from(text.matchAll(fieldPattern));
  const fields: PriceRow = {};
  for (const [index, match] of labels.entries()) {
    const field = fieldName(match[0]);
    if (field in fields) return;
    const value = text
      .slice(match.index! + match[0].length, labels[index + 1]?.index)
      .replace(/^\s*[:=]?\s*/u, '')
      .replace(/[\s,;。]+$/u, '');
    if (!value) return;
    fields[field] = value;
  }
  if (labels.length) return fields;
}

export function checkPrices(lines: SourceLine[], items: InspectionItem[]) {
  let pending: { original: SourceLine; row: PriceRow } | undefined;
  for (let index = 0; index < lines.length; index++) {
    const original = lines[index]!;
    const text = original.text.normalize('NFKC');
    const header = priceHeader(text);
    if (header) {
      pending = undefined;
      index = checkTable(lines, index, header, items);
      continue;
    }
    const fields = labelledPrices(text);
    if (!fields) {
      pending = undefined;
      continue;
    }
    if (
      pending &&
      !pending.row.total &&
      lines[index - 1]!.line + 1 === original.line &&
      !Object.keys(fields).some((name) => name in pending!.row) &&
      /^(?:采购数量|数量|工程量|(?:含税|不含税|综合)?单价|总金额|合计|总价|小计|合价|金额)/u.test(
        text.trimStart(),
      )
    ) {
      pending = {
        original: lineRange(pending.original, original),
        row: { ...pending.row, ...fields },
      };
    } else pending = { original, row: fields };
    const { row } = pending;
    if (row.quantity && row.unit && row.total) {
      checkRow(pending.original, row, items);
      pending = undefined;
    }
  }
}
