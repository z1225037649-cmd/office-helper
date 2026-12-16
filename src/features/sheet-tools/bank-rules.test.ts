import * as XLSX from '@e965/xlsx';
import { describe, expect, it } from 'vitest';
import { createSheetBatchPlan } from '../sheet-batch/consolidate';
import { prepareSheetBatchXlsx } from '../sheet-batch/xlsx';
import {
  bankRuleLimits,
  classifyBankTransactions,
  exportBankRules,
  importBankRules,
  readBankRules,
  saveBankRules,
  validateBankRules,
  type BankRule,
} from './bank-rules';

const rule = (overrides: Partial<BankRule> = {}): BankRule => ({
  id: 'rule-1',
  priority: 100,
  field: 'summary',
  mode: 'keyword',
  pattern: '工资',
  direction: 'income',
  account: '应付职工薪酬',
  ...overrides,
});
const plan = (values: readonly (readonly (string | number)[])[]) =>
  createSheetBatchPlan([
    {
      sourceLabel: 'bank.xlsx',
      headers: ['摘要', '对方户名', '收支', '金额'],
      rows: values,
      provenance: {
        sourceFile: 'bank.xlsx',
        sheetName: '流水',
        selectedRange: 'A5:D9',
        firstDataRow: 6,
      },
    },
  ]);

describe('local bank rule classifier', () => {
  it('applies direction and descending priority, keeps ties visible and preserves originals', () => {
    const data = plan([
      ['工资发放', '甲公司', '收入', '1,000.00'],
      ['工资发放', '乙公司', '支出', '-10'],
      ['手续费', '银行', '支出', '-2'],
      ['未知', '某人', '', '0'],
    ]);
    const before = structuredClone(data);
    const result = classifyBankTransactions(
      data,
      [
        rule(),
        rule({ id: 'low', priority: 1, direction: 'any', account: '其他' }),
        rule({ id: 'fee-a', pattern: '手续费', direction: 'expense', account: '财务费用' }),
        rule({ id: 'fee-b', pattern: '手续费', direction: 'expense', account: '银行费用' }),
      ],
      { summary: '摘要', counterparty: '对方户名', direction: '收支' },
    );
    expect(result.counts).toEqual({ matched: 2, conflict: 1, unmatched: 1 });
    expect(result.rows[0]).toMatchObject({
      account: '应付职工薪酬',
      matchedRuleIds: ['rule-1', 'low'],
    });
    expect(result.rows[1]?.account).toBe('其他');
    expect(result.rows[2]).toMatchObject({
      status: 'conflict',
      account: '',
      matchedRuleIds: ['fee-a', 'fee-b'],
    });
    expect(result.table.rows[0]?.slice(-4)).toEqual(['bank.xlsx', '流水', 'A5:D9', 6]);
    expect(data).toEqual(before);
  });

  it('uses a signed amount only when no direction column was selected', () => {
    const data = plan([
      ['工资', '', '未知', '￥ 1,000.00'],
      ['工资', '', '', '-10'],
      ['工资', '', '', '00123'],
    ]);
    const result = classifyBankTransactions(
      data,
      [rule(), rule({ id: 'out', direction: 'expense', account: '工资支出' })],
      { summary: '摘要', signedAmount: '金额' },
    );
    expect(result.rows.map((row) => row.account)).toEqual(['应付职工薪酬', '工资支出', '']);
    expect(
      classifyBankTransactions(data, [rule()], {
        summary: '摘要',
        signedAmount: '金额',
        direction: '收支',
      }).counts.matched,
    ).toBe(0);
  });

  it('matches either field, case-insensitive keywords and identical top accounts', () => {
    const result = classifyBankTransactions(
      plan([['', 'ACME LTD', '收入', 1]]),
      [
        rule({ field: 'either', pattern: 'acme' }),
        rule({ id: 'same', field: 'counterparty', pattern: 'LTD' }),
      ],
      { counterparty: '对方户名', direction: '收支' },
    );
    expect(result.rows[0]).toMatchObject({ status: 'matched', matchedRuleIds: ['rule-1', 'same'] });
    expect(() =>
      classifyBankTransactions(plan([]), [rule()], { counterparty: '对方户名' }),
    ).toThrow('摘要');
  });

  it.each(['^工资.*$', '[0-9]+', '\\d+', 'ab?c', 'a*a*a*b', 'a\\+b', '[^x]+'])(
    'handles the supported regular expression semantics: %s',
    (pattern) => {
      const texts = ['工资', '工资发放', 'abc', 'ac', '123', 'no', 'aaaaaab', 'a+b', 'x'];
      const expected = texts.map((text) => new RegExp(pattern, 'iu').test(text));
      const result = classifyBankTransactions(
        plan(texts.map((text) => [text, '', '', 1])),
        [rule({ mode: 'regex', pattern, direction: 'any' })],
        { summary: '摘要' },
      );
      expect(result.rows.map((row) => row.status === 'matched')).toEqual(expected);
    },
  );

  it.each(['(a+)+$', 'a|b', 'a{2}', '(?=x)', '\\1', '[', 'a**', '^$', 'a'.repeat(65)])(
    'rejects unsupported or unbounded regex syntax: %s',
    (pattern) => {
      expect(() => validateBankRules([rule({ mode: 'regex', pattern })])).toThrow();
    },
  );

  it('bounds text size and matching work before exporting a result', () => {
    expect(() =>
      classifyBankTransactions(plan([['a'.repeat(501), '', '', 1]]), [rule()], { summary: '摘要' }),
    ).toThrow('500');
    const expensive = Array.from({ length: 100 }, (_, i) =>
      rule({ id: 'r' + i, mode: 'regex', pattern: 'a'.repeat(64), direction: 'any' }),
    );
    expect(() =>
      classifyBankTransactions(
        plan(Array.from({ length: 10 }, () => ['x'.repeat(500), '', '', 1])),
        expensive,
        { summary: '摘要' },
      ),
    ).toThrow('计算上限');
    expect(() =>
      validateBankRules(Array.from({ length: bankRuleLimits.rules + 1 }, () => rule())),
    ).toThrow('100');
  });

  it('round-trips JSON/CSV with quoting and saves only rules to local storage', () => {
    const rules = [rule({ pattern: '工资,奖金"补贴', account: '管理费用' })];
    expect(importBankRules(exportBankRules(rules, 'csv'), 'csv')).toEqual(rules);
    expect(importBankRules(exportBankRules(rules, 'json'), 'json')).toEqual(rules);
    const saved = new Map<string, string>();
    saveBankRules({ setItem: (key, text) => saved.set(key, text) }, rules);
    expect(readBankRules({ getItem: (key) => saved.get(key) ?? null })).toEqual(rules);
    expect(() => importBankRules('[', 'json')).toThrow('JSON');
    expect(() => importBankRules('id,account\nr,x', 'csv')).toThrow('表头');
    expect(() => validateBankRules([rule(), rule()])).toThrow('唯一');
    expect(() => validateBankRules([{ ...rule(), field: { toString: () => 'summary' } }])).toThrow(
      '无效',
    );
    expect(() => importBankRules('x'.repeat(bankRuleLimits.fileCharacters + 1), 'json')).toThrow(
      '256000',
    );
  });

  it('keeps formula-like account text in XLSX and refuses risky CSV export', () => {
    const rules = [rule({ account: '=1+1' })];
    expect(() => exportBankRules(rules, 'csv')).toThrow('JSON');
    expect(importBankRules(exportBankRules(rules, 'json'), 'json')).toEqual(rules);
    const result = classifyBankTransactions(
      plan([['工资', '00123456789012345678', '收入', 1]]),
      rules,
      { summary: '摘要', direction: '收支' },
    );
    const output = prepareSheetBatchXlsx(result.table.columns, result.table.rows);
    const workbook = XLSX.read(output.bytes, { type: 'array' });
    const sheet = workbook.Sheets[workbook.SheetNames[0]!]!;
    expect(sheet.A2).toMatchObject({ t: 's', v: '=1+1' });
    expect(sheet.A2.f).toBeUndefined();
    const idColumn = result.table.columns.indexOf('对方户名');
    expect(sheet[XLSX.utils.encode_cell({ r: 1, c: idColumn })]).toMatchObject({
      t: 's',
      v: '00123456789012345678',
    });
  });
});
