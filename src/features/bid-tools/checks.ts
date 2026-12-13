import type { InspectionItem, SourceLine } from './model';

// Parse decimal strings without passing currency through binary floating point.
function decimal(value: string, places: number): bigint | undefined {
  const match = /^(\d{1,16}|\d{1,3}(?:,\d{3}){1,5})(?:\.(\d+))?$/u.exec(value);
  if (!match || (match[2]?.length ?? 0) > places) return undefined;
  return BigInt(match[1]!.replaceAll(',', '') + (match[2] ?? '').padEnd(places, '0'));
}

function money(value: string): bigint | undefined {
  const amount = value.normalize('NFKC').replace(/\s|人民币|¥|元/gu, '');
  return amount.endsWith('万') ? decimal(amount.slice(0, -1), 6) : decimal(amount, 2);
}

function yuan(cents: bigint): string {
  return `${cents / 100n}.${String(cents % 100n).padStart(2, '0')} 元`;
}

const digits = '零壹贰叁肆伍陆柒捌玖';

function financialGroup(value: string): number | undefined {
  let lastUnit = 10000;
  let result = 0;
  let pending: number | undefined;
  for (const char of value) {
    const digit = digits.indexOf(char);
    if (digit >= 0) {
      if (pending !== undefined) return undefined;
      if (digit) pending = digit;
      continue;
    }
    const unit = 10 ** ('拾佰仟'.indexOf(char) + 1);
    if (unit === 1 || unit >= lastUnit || (pending === undefined && !(unit === 10 && result === 0)))
      return undefined;
    result += (pending ?? 1) * unit;
    pending = undefined;
    lastUnit = unit;
  }
  return result + (pending ?? 0);
}

export function financialMoney(value: string): bigint | undefined {
  const normalized = value
    .replace(/\s|人民币/gu, '')
    .replaceAll('圆', '元')
    .replaceAll('貳', '贰')
    .replaceAll('萬', '万')
    .replaceAll('億', '亿');
  const match =
    /^(?:([^亿]+)亿)?(?:([^万亿]+)万)?([^万元亿]*)元(?:([零壹贰叁肆伍陆柒捌玖])角)?(?:零?([零壹贰叁肆伍陆柒捌玖])分)?[整正]?$/u.exec(
      normalized,
    );
  if (!match || !(match[1] || match[2] || match[3])) return undefined;
  const groups = match.slice(1, 4).map((group) => financialGroup(group ?? ''));
  if (groups.some((group) => group === undefined)) return undefined;
  const whole = groups.reduce<bigint>((sum, group) => sum * 10000n + BigInt(group!), 0n);
  return (
    whole * 100n + BigInt(digits.indexOf(match[4] ?? '零') * 10 + digits.indexOf(match[5] ?? '零'))
  );
}

const datePattern = /(?<!\d)(\d{4})[年./-](\d{1,2})[月./-](\d{1,2})日?(?!\d)/gu;

function calendarDay(value: string): number | undefined {
  const match = Array.from(value.matchAll(datePattern))[0];
  if (!match) return undefined;
  const [year, month, day] = match.slice(1).map(Number) as [number, number, number];
  const date = new Date(Date.UTC(year, month - 1, day));
  if (
    date.getUTCFullYear() !== year ||
    date.getUTCMonth() + 1 !== month ||
    date.getUTCDate() !== day
  )
    return undefined;
  return date.getTime() / 86_400_000;
}

function certificateCheck(
  original: SourceLine,
  reference: string,
  day: number,
): InspectionItem | undefined {
  const text = original.text.normalize('NFKC').replace(/\s/gu, '');
  const marker = /(?:有效期(?:限)?(?:至|到|截止)?|有效至|到期(?:日|时间)?|失效日|截止有效期)/u.exec(
    text,
  );
  if (!marker || /投标有效期|报价有效期|合同有效期|响应有效期/u.test(text)) return;
  const tail = text.slice(marker.index + marker[0].length);
  const dates = Array.from(tail.matchAll(datePattern));
  const last = dates.at(-1)?.[0];
  if (!last && !/证书|资质|许可|执照|认证|年|\d{4}/u.test(text)) return;
  if (!last && /永久|长期/u.test(tail)) return;
  const end = last && calendarDay(last);
  if (typeof end !== 'number' || (dates.length === 1 && /^(?:自|:自)/u.test(tail))) {
    return {
      category: 'expiry',
      original,
      attention: true,
      reason: '有效期限缺少可识别的到期日，请查证原件。',
    };
  }
  const days = end - day;
  const remaining =
    days < 0
      ? `已过期 ${-days} 天`
      : days === 0
        ? '当天到期'
        : `${days <= 30 ? '即将到期，' : ''}还剩 ${days} 天`;
  return {
    category: 'expiry',
    original,
    attention: days <= 30,
    reason: `按 ${reference} 核对，有效期至 ${last}，${remaining}。`,
  };
}

type Field = { original: SourceLine; value: string; normalized: string };

const fieldPattern =
  /(采购项目名称|项目名称|项目编号|招标编号|采购编号|投标人名称|投标单位名称|投标单位|公司名称|供应商名称|投标人|投标日期|签署日期|开标日期|投标截止日期|日期|投标总报价|投标总价|报价总额|投标报价|总报价|报价合计|报价)\s*(?:\(小写\))?\s*[:=]\s*/gu;

function fieldName(label: string): string {
  if (/投标人|投标单位|供应商名称/u.test(label)) return '公司名称';
  if (/报价|投标总价/u.test(label)) return '报价';
  if (label === '采购项目名称') return '项目名称';
  return label;
}

function checkFields(original: SourceLine, fields: Map<string, Field>, items: InspectionItem[]) {
  const text = original.text.normalize('NFKC');
  const labels = Array.from(text.matchAll(fieldPattern));
  labels.forEach((match, index) => {
    const name = fieldName(match[1]!);
    const field = text
      .slice(match.index! + match[0].length, labels[index + 1]?.index)
      .split(/[;。!\t]/u)[0]!
      .trim();
    let value = field.split(/,(?!\d)/u)[0]!.trim();
    let normalized = value.replace(/\s/gu, '').toLowerCase();
    if (name === '报价') {
      value = /^(?:人民币\s*)?¥?\s*[\d,.]+\s*万?元?/u.exec(value)?.[0].trim() ?? '';
      const amount = money(value);
      if (amount === undefined) return;
      normalized = String(amount);
    } else if (name.endsWith('日期')) {
      const day = calendarDay(value);
      if (day === undefined) return;
      normalized = String(day);
    }
    if (!normalized || /^[_—-]+$/u.test(normalized)) return;
    const previous = fields.get(name);
    if (!previous) fields.set(name, { original, value, normalized });
    else if (previous.normalized !== normalized) {
      items.push({
        category: name === '报价' ? 'amount' : 'consistency',
        original,
        related: previous.original,
        attention: true,
        reason: `${name}前后不同，首次为“${previous.value}”，此处为“${value}”。请核对是否属于同一项目及口径。`,
      });
    }
  });
}

function compareTotals(original: SourceLine, items: InspectionItem[]) {
  const text = original.text.normalize('NFKC').replace(/\s/gu, '');
  const count = /数量[:=]?([\d,.]+)/u.exec(text)?.[1];
  const unit = /单价[:=]?(?:人民币)?¥?([\d,.]+万?元?)/u.exec(text)?.[1];
  const total = /(?:合计|总价|总金额|小计)[:=]?(?:人民币)?¥?([\d,.]+万?元?)/u.exec(text)?.[1];
  if (!count || !unit || !total) return;
  const quantity = decimal(count.replace(/,$/u, ''), 6);
  const price = money(unit.replace(/,$/u, ''));
  const stated = money(total.replace(/,$/u, ''));
  if (quantity === undefined || price === undefined || stated === undefined) {
    items.push({
      category: 'amount',
      original,
      attention: true,
      reason: '数量、单价或合计精度或格式无法核对，请手工复算。',
    });
    return;
  }
  const expected = (quantity * price + 500000n) / 1000000n;
  items.push({
    category: 'amount',
    original,
    attention: expected !== stated,
    reason: `数量 × 单价按分四舍五入为 ${yuan(expected)}，所列合计为 ${yuan(stated)}，两者${expected === stated ? '一致' : '不一致'}。`,
  });
}

type CurrencyPart = { original: SourceLine; amount: bigint | undefined };

function checkCurrency(lines: SourceLine[], items: InspectionItem[]) {
  let upper: CurrencyPart | undefined;
  let lower: CurrencyPart | undefined;
  for (const original of lines) {
    compareTotals(original, items);
    const text = original.text.normalize('NFKC').replace(/\s/gu, '');
    const financial =
      /[零壹贰貳叁肆伍陆柒捌玖拾][零壹贰貳叁肆伍陆柒捌玖拾佰仟万萬亿億]{0,31}[元圆][零壹贰貳叁肆伍陆柒捌玖角分整正]*/u.exec(
        text,
      )?.[0];
    const numeric =
      /(?:小写\)?[:=]?|(?:投标)?(?:总报价|报价|总价|金额)[:=]|¥)(?:人民币)?¥?([\d,.]+万?元?)/u.exec(
        text,
      )?.[1];
    if (upper && original.line - upper.original.line > 1) upper = undefined;
    if (lower && original.line - lower.original.line > 1) lower = undefined;
    if (financial) upper = { original, amount: financialMoney(financial) };
    if (numeric) lower = { original, amount: money(numeric.replace(/,$/u, '')) };
    if (!upper || !lower) continue;
    const related = upper.original === original ? lower.original : upper.original;
    const a = upper.amount;
    const b = lower.amount;
    const reason =
      a === undefined || b === undefined
        ? '金额含无法解析的大写或小写格式，请手工核对。'
        : `人民币大写折合 ${yuan(a)}，小写为 ${yuan(b)}，两者${a === b ? '一致' : '不一致'}。`;
    items.push({
      category: 'amount',
      original,
      related: related === original ? undefined : related,
      attention: a === undefined || b === undefined || a !== b,
      reason,
    });
    upper = undefined;
    lower = undefined;
  }
}

export function inspectDetails(
  tender: SourceLine[],
  response: SourceLine[],
  materials: SourceLine[][],
  reference: string,
): InspectionItem[] {
  const day = calendarDay(reference);
  if (day === undefined) throw new TypeError('请选择有效的证书核对日期。');
  const fields = new Map<string, Field>();
  const items: InspectionItem[] = [];
  for (const lines of [tender, response]) {
    for (const line of lines) checkFields(line, fields, items);
    checkCurrency(lines, items);
  }
  for (const lines of [response, ...materials]) {
    for (const line of lines) {
      const expiry = certificateCheck(line, reference, day);
      if (expiry) items.push(expiry);
    }
  }
  return items;
}
