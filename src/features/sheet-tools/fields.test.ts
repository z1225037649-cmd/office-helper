import { describe, expect, it } from 'vitest';
import { parseSheetAmount, parseSheetDate } from './fields';

describe('shared strict financial field parsers', () => {
  it.each([
    [' ￥ １，２３４．５ 元 ', '1234.50', 123450n],
    ['-¥\u00a01,234.50', '-1234.50', -123450n],
    ['12\u202f345.67', '12345.67', 1234567n],
    ['-0.00', '0.00', 0n],
    [12.5, '12.50', 1250n],
  ] as const)('parses only explicit and cent-safe money: %s', (input, normalized, cents) => {
    expect(parseSheetAmount(input)).toEqual({ normalized, cents, value: Number(normalized) });
  });

  it.each([
    '000123',
    '01.25',
    '00123456789012345678',
    '12345678901234567890',
    '9007199254740993.21',
    '90071992547409.91',
    '12,34.55',
    '1,000,00',
    '1e3',
    '1.234',
    '¥-12',
    '12元元',
    '=12',
    '',
    '1\n2',
    Infinity,
    NaN,
    true,
    null,
    new Date(),
  ])('does not guess IDs or unsafe/invalid money: %s', (input) => {
    expect(parseSheetAmount(input)).toBeUndefined();
  });

  it.each([
    ['２０２４ 年 ２ 月 ２９ 日', '2024-02-29'],
    ['2026 / 12 / 6', '2026-12-06'],
    ['20261216', '2026-12-16'],
    [new Date('2026-12-16T12:30:00Z'), '2026-12-16'],
  ] as const)('normalizes explicit calendar dates: %s', (input, expected) => {
    expect(parseSheetDate(input)).toBe(expected);
  });

  it.each([
    '2025-02-29',
    '2024/2-29',
    '2026-13-01',
    '202612160000',
    '12/16/2026',
    '2026-12-16 extra',
    20261216,
    46000,
    new Date(NaN),
  ])('does not guess serials or invalid dates: %s', (input) => {
    expect(parseSheetDate(input)).toBeUndefined();
  });
});
