const operations = new Map([
  ['求和', 'SUM'],
  ['合计', 'SUM'],
  ['总和', 'SUM'],
  ['加总', 'SUM'],
  ['平均', 'AVERAGE'],
  ['平均数', 'AVERAGE'],
  ['平均值', 'AVERAGE'],
  ['求平均值', 'AVERAGE'],
  ['最大值', 'MAX'],
  ['最小值', 'MIN'],
  ['中位数', 'MEDIAN'],
  ['计数', 'COUNT'],
  ['数字个数', 'COUNT'],
  ['非空计数', 'COUNTA'],
  ['空白计数', 'COUNTBLANK'],
  ['可见行求和', 'SUBTOTAL(109,'],
  ['可见行合计', 'SUBTOTAL(109,'],
  ['可见行平均值', 'SUBTOTAL(101,'],
]);

function addressParts(address: string) {
  const match = /^\$?([A-Z]{1,3})\$?([1-9]\d{0,6})$/iu.exec(address);
  if (!match) throw new TypeError('请填写单元格地址或连续范围，例如 B2:B20。');
  let column = 0;
  for (const letter of match[1]!.toUpperCase()) column = column * 26 + letter.charCodeAt(0) - 64;
  const row = Number(match[2]);
  if (column > 16384 || row > 1048576) throw new TypeError('所填地址超出 Excel 工作表范围。');
  return { r: row - 1, c: column - 1 };
}

export function parseArea(value: string) {
  const parts = value.trim().split(':');
  if (parts.length > 2) throw new TypeError('请填写一个连续的矩形范围。');
  const s = addressParts(parts[0]!);
  const e = addressParts(parts[1] ?? parts[0]!);
  if (e.r < s.r || e.c < s.c) throw new TypeError('范围应从左上角写到右下角。');
  return { s, e };
}

const cellPattern = String.raw`\$?[A-Za-z]{1,3}\$?\d{1,7}`;
const sheetPattern = String.raw`(?:'(?:[^']|'')+'|[\p{L}\p{N}_.]{1,31})!`;
const cellReference = `(?:${sheetPattern})?${cellPattern}`;
const rangeReference = `${cellReference}(?:[:：到至]${cellPattern})?`;
const referenceParts = new RegExp(
  `^(${sheetPattern})?(${cellPattern})(?:[:：到至](${cellPattern}))?$`,
  'u',
);

function reference(text: string) {
  const match = referenceParts.exec(text);
  if (!match) throw new TypeError('请填写单元格或连续范围，例如 名单!B2:B20。');
  const area = match.slice(2).filter(Boolean).join(':').toUpperCase();
  const { s, e } = parseArea(area);
  let sheet = match[1]?.slice(0, -1) ?? '';
  if (sheet.startsWith("'")) sheet = sheet.slice(1, -1).replaceAll("''", "'");
  if (sheet.length > 31 || /[\p{Cc}\\/?*\[\]:]|^'|'$/u.test(sheet))
    throw new TypeError('请检查工作表名称，仅支持当前工作簿内的工作表。');
  const prefix = sheet ? `'${sheet.replaceAll("'", "''")}'!` : '';
  return { value: prefix + area, rows: e.r - s.r + 1, columns: e.c - s.c + 1 };
}

const lookup = new RegExp(
  `^(?:查找匹配|查找|匹配|根据|按|用)(${cellReference})(?:在|,)(${rangeReference})(?:中|里)?(?:查找|匹配)?(?:,?(?:返回|取出|对应的?|查到)|,)(${rangeReference})$`,
  'u',
);
const reversedLookup = new RegExp(
  `^在(${rangeReference})(?:中|里)?(?:查找|匹配)(${cellReference}),?(?:返回|取出|对应的?)(${rangeReference})$`,
  'u',
);

function lookupFormula(input: string) {
  const forward = lookup.exec(input);
  const match = forward ?? reversedLookup.exec(input);
  if (!match) return;
  const key = reference(match[forward ? 1 : 2]!);
  const search = reference(match[forward ? 2 : 1]!);
  const target = reference(match[3]!);
  if (search.columns !== 1 || target.columns !== 1 || search.rows !== target.rows)
    throw new TypeError('查找范围和返回范围应各选一列，且行数相同。');
  return `=INDEX(${target.value},MATCH(${key.value},${search.value},0))`;
}

const comparisons = new Map([
  ['大于等于', '>='],
  ['小于等于', '<='],
  ['不小于', '>='],
  ['不少于', '>='],
  ['不超过', '<='],
  ['不大于', '<='],
  ['超过', '>'],
  ['大于', '>'],
  ['小于', '<'],
  ['不等于', '<>'],
  ['等于', '='],
  ['为', '='],
  ['是', '='],
  ['≥', '>='],
  ['≤', '<='],
  ['≠', '<>'],
  ['!=', '<>'],
  ['包含', '包含'],
  ['不含', '不含'],
]);
const conditionPattern = new RegExp(
  `^(${rangeReference})(?:中|里)?(为空$|非空$|${[...comparisons.keys()].join('|')}|>=|<=|<>|=|<|>)(.*)$`,
  'u',
);

function condition(text: string) {
  const match = conditionPattern.exec(text);
  if (!match) throw new TypeError('请按“B2:B20 大于 80”填写条件，多个条件用“且”连接。');
  const range = reference(match[1]!);
  const operator = comparisons.get(match[2]!) ?? match[2]!;
  const right = match[3]!;
  if (!right && (operator === '为空' || operator === '非空'))
    return { range, criterion: operator === '为空' ? '""' : '"<>"' };
  const contains = operator === '包含' || operator === '不含';
  if (!contains && referenceParts.test(right)) {
    const compared = reference(right);
    if (
      compared.rows !== 1 ||
      compared.columns !== 1 ||
      /[:：到至]/u.test(right.split('!').at(-1)!)
    )
      throw new TypeError('比较值只能引用一个单元格。');
    return {
      range,
      criterion: operator === '=' ? compared.value : `"${operator}"&${compared.value}`,
    };
  }
  const quoted = /^“([^”]*)”$|^"((?:[^"]|"")*)"$/u.exec(right);
  const decimal = /^[+-]?(?:\d+(?:\.\d+)?|\.\d+)%?$/u.test(right);
  const word =
    /^[\p{L}][\p{L}\p{N}_.-]*$/u.test(right) && !/并|然后|再|或|不要|删除|写回|取消/u.test(right);
  if (!quoted && !decimal && !word)
    throw new TypeError('请输入数值、单元格或带双引号的文字作为条件。');
  const raw = quoted ? (quoted[1] ?? quoted[2]!.replaceAll('""', '"')) : right;
  if (contains && !raw) throw new TypeError('请填写要查找的文字。');
  const escaped = raw.replace(/[~*?]/gu, '~$&').replaceAll('"', '""');
  const criterion = contains
    ? `${operator === '不含' ? '<>' : ''}*${escaped}*`
    : `${operator}${escaped}`;
  if (criterion.length > 255) throw new TypeError('条件文字过长，请缩短后重试。');
  return { range, criterion: `"${criterion}"` };
}

const sumTarget = new RegExp(
  `^(.*?)(?:时)?(?:,|则)?(?:对)?(?:求和|合计|汇总)(${rangeReference})$`,
  'u',
);
const sumLast = new RegExp(`^(.+?)(?:时,?对?|,|对应的?)(${rangeReference})(?:求和|合计)?$`, 'u');

function conditions(text: string) {
  const filters = [];
  let start = 0;
  // The quoted text and sheet names may contain the same conjunctions as the command.
  for (const token of text.matchAll(/"(?:[^"]|"")*"|“[^”]*”|'(?:[^']|'')+'!|并且|且|并满足/gu)) {
    if (/^[“"']/u.test(token[0])) continue;
    filters.push(condition(text.slice(start, token.index)));
    start = token.index + token[0].length;
  }
  filters.push(condition(text.slice(start)));
  return filters;
}

function conditionalFormula(input: string) {
  const sumCommand = /^(?:条件求和|条件合计|按条件求和)/u;
  const countCommand = /^(?:条件统计|条件计数|按条件计数|统计|计数)/u;
  const countEnd = /(?:的)?(?:个数|数量|条数|行数|人数|有多少个|有几条|有几个)$/u;
  const body = input
    .replace(sumCommand, '')
    .replace(countCommand, '')
    .replace(/^(?:当|如果)/u, '');
  const explicitSum = sumCommand.test(input);
  const target =
    sumTarget.exec(body) ?? (explicitSum || /求和$|合计$/u.test(body) ? sumLast.exec(body) : null);
  if (target && /^(?:条件计数|按条件计数|计数)/u.test(input))
    throw new TypeError('请分别填写计数和求和要求。');
  const sum = Boolean(target) || explicitSum;
  if (!sum && !countCommand.test(input) && !countEnd.test(body)) return;
  const filters = conditions(target?.[1] ?? body.replace(countEnd, ''));
  const first = filters[0]!;
  const measure = target ? reference(target[2]!) : first.range;
  if (filters.some(({ range }) => range.rows !== measure.rows || range.columns !== measure.columns))
    throw new TypeError('条件范围和统计范围的行数、列数应分别相同。');
  const args = filters.flatMap(({ range, criterion }) => [range.value, criterion]);
  if (filters.length === 1) {
    if (sum && target) args.push(measure.value);
    return `=${sum ? 'SUMIF' : 'COUNTIF'}(${args.join(',')})`;
  }
  if (sum) args.unshift(measure.value);
  return `=${sum ? 'SUMIFS' : 'COUNTIFS'}(${args.join(',')})`;
}

/** Accept complete local phrases only. Never forward arbitrary text into a formula. */
export function generateFormula(request: string) {
  if (request.length > 512) throw new TypeError('请将一个公式要求控制在 512 个字符以内。');
  const phrase = request
    .trim()
    .replace(/'(?:[^']|'')+'!|“[^”]*”|"(?:[^"]|"")*"|\s+|[，＞＜＝]/gu, (part) =>
      part.length === 1 ? part.trim().normalize('NFKC') : part.trim(),
    )
    .replace(/[。！]$/u, '');
  const cleaned = phrase.replace(/^(?:请)?(?:帮我)?(?:把|计算一下|算一下|计算)?/u, '');
  const input = cleaned.replace(/：|到|至/gu, ':');
  const area = /\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?/iu.exec(input);
  if (area && (area.index === 0 || area.index + area[0].length === input.length)) {
    const operation = input.replace(area[0], '').replace(/^的|的$/gu, '');
    const fn = operations.get(operation);
    if (fn) {
      const argument = area[0].toUpperCase();
      parseArea(argument);
      return `=${fn.includes('(') ? fn : `${fn}(`}${argument})`;
    }
  }
  const pair =
    /^(\$?[A-Z]{1,3}\$?\d+)(乘以|乘|加|减|除以|占)(\$?[A-Z]{1,3}\$?\d+)(的比例|的占比)?$/iu.exec(
      input,
    );
  if (pair && (!pair[4] || pair[2] === '占')) {
    const left = pair[1]!.toUpperCase();
    const right = pair[3]!.toUpperCase();
    addressParts(left);
    addressParts(right);
    const symbol = new Map([
      ['乘以', '*'],
      ['乘', '*'],
      ['加', '+'],
      ['减', '-'],
      ['除以', '/'],
      ['占', '/'],
    ]).get(pair[2]!);
    return `=${left}${symbol}${right}`;
  }
  const advanced = lookupFormula(cleaned) ?? conditionalFormula(cleaned);
  if (advanced) return advanced;
  throw new TypeError('请写一个计算要求和范围，例如“求和 B2:B20”或“B2 乘以 C2”。');
}

/** Compare formulas down a single column, preserving absolute row references and literals. */
export function inspectFormula(formula: string, rowNumber: number, sheets: ReadonlySet<string>) {
  const problems = new Set<string>();
  const pattern = formula.replace(
    /"(?:[^"]|"")*"|'(?:[^']|'')*'!|(?:\[[^[\]\r\n]+\])?[\p{L}\p{N}_.]+!|#REF!|(?<![\p{L}\p{N}_.])(\$?[A-Z]{1,3})(\$?)([1-9]\d{0,6})(?![\p{L}\p{N}_.(])/giu,
    (token, column: string | undefined, absolute: string | undefined, row: string | undefined) => {
      if (token.startsWith('"')) return token;
      if (token.toUpperCase() === '#REF!') {
        problems.add('引用已失效（#REF!）');
        return token;
      }
      if (token.endsWith('!')) {
        const name = token.startsWith("'")
          ? token.slice(1, -2).replaceAll("''", "'")
          : token.slice(0, -1);
        if (name.includes('[')) problems.add('引用外部工作簿，请核对');
        else if (!sheets.has(name.toLowerCase())) problems.add(`找不到工作表“${name}”`);
        return token;
      }
      return absolute ? token : `${column}[${Number(row) - rowNumber}]`;
    },
  );
  return { pattern, problems: [...problems] };
}
