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

/** Accept complete local phrases only. Never forward arbitrary text into a formula. */
export function generateFormula(request: string) {
  const text = request
    .trim()
    .replace(/\s+/gu, '')
    .replace(/：|到|至/gu, ':')
    .replace(/[。！]$/u, '');
  const input = text.replace(/^(?:请)?(?:帮我)?(?:把|计算一下|算一下|计算)?/u, '');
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
