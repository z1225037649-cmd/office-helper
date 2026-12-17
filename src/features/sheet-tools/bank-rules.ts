import {
  formulaLikeTextCells,
  parseDelimitedText,
  serializeSheetBatchCsv,
} from '../sheet-batch/delimited';
import type { SheetBatchPlan, SheetCellValue } from '../sheet-batch/types';
import { parseSheetAmount } from './fields';
import { display, fieldIndex, withResults, type ToolTable } from './tables';

export interface BankRule {
  readonly id: string;
  /** Higher numbers win; different accounts at the same highest priority conflict. */
  readonly priority: number;
  readonly field: 'summary' | 'counterparty' | 'either';
  readonly mode: 'keyword' | 'regex';
  readonly pattern: string;
  readonly direction: 'any' | 'income' | 'expense';
  readonly account: string;
}
export interface BankColumnMapping {
  readonly summary?: string;
  readonly counterparty?: string;
  readonly direction?: string;
  /** Used only without a direction column: positive=in, negative=out. */
  readonly signedAmount?: string;
}
export interface BankClassificationRow {
  readonly rowIndex: number;
  readonly status: 'matched' | 'conflict' | 'unmatched';
  readonly account: string;
  readonly matchedRuleIds: readonly string[];
  readonly reason: string;
}
export interface BankClassificationPreview {
  readonly rows: readonly BankClassificationRow[];
  readonly table: ToolTable;
  readonly counts: Readonly<Record<BankClassificationRow['status'], number>>;
}

export const bankRuleLimits = {
  rules: 100,
  fileCharacters: 256_000,
  pattern: 128,
  text: 500,
  work: 20_000_000,
} as const;
const csvHeaders = ['id', 'priority', 'field', 'mode', 'pattern', 'direction', 'account'] as const;
export const bankRulesStorageKey = 'office-helper.bank-rules.v1';
const storageKey = bankRulesStorageKey;
interface RegexToken {
  test: RegExp;
  repetition: '' | '?' | '*' | '+';
}

/** Bounded linear matcher: grouping, alternation and backreferences are refused. */
function compilePattern(pattern: string) {
  let cursor = 0;
  const start = pattern.startsWith('^');
  if (start) cursor++;
  let end = false;
  const tokens: RegexToken[] = [];
  while (cursor < pattern.length) {
    if (pattern[cursor] === '$' && cursor === pattern.length - 1) {
      end = true;
      cursor++;
      break;
    }
    const begin = cursor;
    const character = pattern[cursor++]!;
    if ('()|{}^$*+?'.includes(character))
      throw new TypeError(
        '正则仅支持文字、字符类、.、^、$ 和单个 * + ?；不支持分组、或、回溯引用及花括号。',
      );
    if (character === '\\') {
      const escaped = pattern[cursor++];
      if (!escaped || !'dDsSwW.\\[]()+*?^$|{}-'.includes(escaped))
        throw new TypeError('正则转义仅支持字符类及转义标点。');
    } else if (character === '[') {
      let closed = false;
      while (cursor < pattern.length) {
        const item = pattern[cursor++]!;
        if (item === '\\') {
          const escaped = pattern[cursor++];
          if (!escaped || /[0-9pPkK]/u.test(escaped))
            throw new TypeError('字符类中不支持回溯引用或 Unicode 属性转义。');
        } else if (item === ']') {
          closed = true;
          break;
        }
      }
      if (!closed) throw new TypeError('正则字符类没有闭合。');
    }
    const atom = pattern.slice(begin, cursor);
    let test: RegExp;
    try {
      test = new RegExp('^(?:' + atom + ')$', 'iu');
    } catch {
      throw new TypeError('正则字符类或转义无效。');
    }
    const repetition = '*+?'.includes(pattern[cursor] ?? '\u0000')
      ? (pattern[cursor++]! as RegexToken['repetition'])
      : '';
    tokens.push({ test, repetition });
    if (tokens.length > 64) throw new TypeError('正则最多包含 64 个匹配单元。');
  }
  if (!tokens.length) throw new TypeError('正则必须包含要匹配的文字或字符类。');
  return {
    cost: tokens.length,
    test(text: string) {
      const characters = Array.from(text);
      let previous = Array.from({ length: characters.length + 1 }, (_, i) => !start || i === 0);
      for (const token of tokens) {
        const next = new Array<boolean>(previous.length).fill(false);
        const optional = token.repetition === '*' || token.repetition === '?';
        const repeated = token.repetition === '*' || token.repetition === '+';
        next[0] = optional && previous[0]!;
        for (let i = 1; i < next.length; i++) {
          next[i] =
            (optional && previous[i]!) ||
            (token.test.test(characters[i - 1]!) &&
              (previous[i - 1]! || (repeated && next[i - 1]!)));
        }
        previous = next;
      }
      return end ? previous.at(-1)! : previous.some(Boolean);
    },
  };
}

function record(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

export function validateBankRules(value: unknown): readonly BankRule[] {
  if (!Array.isArray(value) || value.length > bankRuleLimits.rules)
    throw new TypeError('规则表必须是数组，最多 100 条。');
  const ids = new Set<string>();
  return value.map((item, index) => {
    if (
      !record(item) ||
      Object.keys(item).length !== csvHeaders.length ||
      !csvHeaders.every((key) => Object.hasOwn(item, key))
    )
      throw new TypeError('第 ' + (index + 1) + ' 条规则字段不完整。');
    if (typeof item.id !== 'string' || !/^[\p{L}\p{N}_-]{1,64}$/u.test(item.id) || ids.has(item.id))
      throw new TypeError('规则 id 必须唯一，使用 1–64 位文字、数字、_ 或 -。');
    ids.add(item.id);
    if (
      !Number.isSafeInteger(item.priority) ||
      Number(item.priority) < 0 ||
      Number(item.priority) > 10000
    )
      throw new TypeError('规则优先级必须是 0–10000 的整数，数字越大越优先。');
    if (
      typeof item.field !== 'string' ||
      !['summary', 'counterparty', 'either'].includes(item.field) ||
      typeof item.mode !== 'string' ||
      !['keyword', 'regex'].includes(item.mode) ||
      typeof item.direction !== 'string' ||
      !['any', 'income', 'expense'].includes(item.direction)
    )
      throw new TypeError('规则字段、匹配方式或收支方向无效。');
    if (
      typeof item.pattern !== 'string' ||
      !item.pattern.trim() ||
      item.pattern.length > bankRuleLimits.pattern ||
      /[\p{Cc}]/u.test(item.pattern)
    )
      throw new TypeError('规则内容须为 1–128 个可见字符。');
    if (
      typeof item.account !== 'string' ||
      !item.account.trim() ||
      item.account.length > 100 ||
      /[\p{Cc}]/u.test(item.account)
    )
      throw new TypeError('会计科目须为 1–100 个可见字符。');
    if (item.mode === 'regex') compilePattern(item.pattern);
    return { ...item, account: item.account.trim() } as unknown as BankRule;
  });
}

export function importBankRules(text: string, format: 'json' | 'csv'): readonly BankRule[] {
  if (text.length > bankRuleLimits.fileCharacters)
    throw new TypeError('规则文件最多 256000 个字符。');
  if (format === 'json') {
    let parsed: unknown;
    try {
      parsed = JSON.parse(text.replace(/^\uFEFF/u, ''));
    } catch {
      throw new TypeError('规则 JSON 无法读取。');
    }
    return validateBankRules(parsed);
  }
  const table = parseDelimitedText(text, 'bank-rules.csv', {
    maximumRows: 100,
    maximumColumns: 7,
    maximumCells: 707,
    maximumCharacters: bankRuleLimits.fileCharacters,
  });
  if (
    table.headers.length !== csvHeaders.length ||
    !csvHeaders.every((header) => table.headers.includes(header))
  )
    throw new TypeError('CSV 表头必须为 ' + csvHeaders.join(',') + '。');
  return validateBankRules(
    table.rows.map((row) =>
      Object.fromEntries(
        csvHeaders.map((header) => {
          const value = row[table.headers.indexOf(header)];
          return [
            header,
            header === 'priority' && /^\d+$/u.test(String(value)) ? Number(value) : value,
          ];
        }),
      ),
    ),
  );
}

export function exportBankRules(rules: readonly BankRule[], format: 'json' | 'csv'): string {
  const validated = validateBankRules(rules);
  if (format === 'json') return JSON.stringify(validated, null, 2);
  const rows = validated.map((rule) => csvHeaders.map((header) => rule[header]));
  if (formulaLikeTextCells({ sourceLabel: 'bank-rules.csv', headers: csvHeaders, rows }))
    throw new TypeError('规则含公式风险文字，CSV 导出已暂停，请使用 JSON。');
  return serializeSheetBatchCsv(csvHeaders, rows);
}
export function readBankRules(storage: Pick<Storage, 'getItem'>): readonly BankRule[] {
  const saved = storage.getItem(storageKey);
  return saved === null ? [] : importBankRules(saved, 'json');
}
export function saveBankRules(storage: Pick<Storage, 'setItem'>, rules: readonly BankRule[]): void {
  storage.setItem(storageKey, exportBankRules(rules, 'json'));
}

function directionOf(value: SheetCellValue): BankRule['direction'] {
  const text = display(value).trim();
  if (/^(?:收入|收|收款|入|入账|进账|income|in|credit)$/iu.test(text)) return 'income';
  if (/^(?:支出|支|付款|出|出账|expense|out|debit)$/iu.test(text)) return 'expense';
  return 'any';
}

export function classifyBankTransactions(
  plan: SheetBatchPlan,
  rules: readonly BankRule[],
  mapping: BankColumnMapping,
): BankClassificationPreview {
  const validated = validateBankRules(rules);
  if (!validated.length) throw new TypeError('请先添加或导入至少一条规则。');
  const index = (name?: string) => (name ? fieldIndex(plan.columns, name) : undefined);
  const summary = index(mapping.summary),
    counterparty = index(mapping.counterparty),
    direction = index(mapping.direction),
    amount = index(mapping.signedAmount);
  if (summary === undefined && counterparty === undefined)
    throw new TypeError('请选择摘要或对方户名列。');
  if (validated.some((rule) => rule.field === 'summary') && summary === undefined)
    throw new TypeError('规则使用摘要，请选择摘要列。');
  if (validated.some((rule) => rule.field === 'counterparty') && counterparty === undefined)
    throw new TypeError('规则使用对方户名，请选择对方户名列。');
  const compiled = validated.map((rule) => ({
    rule,
    matcher:
      rule.mode === 'regex'
        ? compilePattern(rule.pattern)
        : {
            cost: rule.pattern.length,
            test: (text: string) => text.toLowerCase().includes(rule.pattern.toLowerCase()),
          },
  }));
  let work = 0;
  const counts = { matched: 0, conflict: 0, unmatched: 0 };
  const rows: BankClassificationRow[] = plan.rows.map((row, rowIndex) => {
    const texts = {
      summary: summary === undefined ? '' : display(row.values[summary]),
      counterparty: counterparty === undefined ? '' : display(row.values[counterparty]),
    };
    if (
      texts.summary.length > bankRuleLimits.text ||
      texts.counterparty.length > bankRuleLimits.text
    )
      throw new TypeError('摘要或对方户名超过 500 字，请缩小或清理字段后分类。');
    let flow = direction === undefined ? 'any' : directionOf(row.values[direction]);
    if (direction === undefined && amount !== undefined) {
      const value = parseSheetAmount(row.values[amount]);
      if (value) flow = value.cents > 0n ? 'income' : value.cents < 0n ? 'expense' : 'any';
    }
    const matches = compiled
      .filter(({ rule, matcher }) => {
        if (rule.direction !== 'any' && rule.direction !== flow) return false;
        const selected =
          rule.field === 'either' ? [texts.summary, texts.counterparty] : [texts[rule.field]];
        return selected.some((text) => {
          work += (text.length + 1) * matcher.cost;
          if (work > bankRuleLimits.work)
            throw new TypeError('本次规则匹配超过计算上限，请减少数据行、规则或正则长度。');
          return matcher.test(text);
        });
      })
      .map(({ rule }) => rule)
      .sort((a, b) => b.priority - a.priority || (a.id < b.id ? -1 : a.id > b.id ? 1 : 0));
    const top = matches.filter((rule) => rule.priority === matches[0]?.priority);
    const accounts = new Set(top.map((rule) => rule.account));
    const status = accounts.size > 1 ? 'conflict' : accounts.size === 1 ? 'matched' : 'unmatched';
    counts[status]++;
    return {
      rowIndex,
      status,
      account: status === 'matched' ? top[0]!.account : '',
      matchedRuleIds: matches.map((rule) => rule.id),
      reason:
        status === 'conflict'
          ? '最高优先级规则对应多个科目，未自动选择。'
          : status === 'unmatched'
            ? flow === 'any'
              ? '没有规则命中；收支方向未知或为零，请复核。'
              : '没有规则命中，请补充规则或人工分类。'
            : '采用最高优先级 ' + top[0]!.priority + '；低优先级匹配保留在规则列表中。',
    };
  });
  const labels = { matched: '已分类', conflict: '规则冲突', unmatched: '未命中' };
  const table = withResults(
    plan,
    '银行流水分类',
    ['会计科目', '分类状态', '匹配规则', '分类说明'],
    (_, i) => {
      const row = rows[i]!;
      return [row.account, labels[row.status], row.matchedRuleIds.join('、'), row.reason];
    },
  );
  return { rows, counts, table };
}
