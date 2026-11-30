import { describe, expect, it } from 'vitest';
import { validateSheetBatchExportSize, validateSheetBatchXlsxOutputSize } from './limits';

describe('batch export budgets', () => {
  it('reserves four provenance columns before accepting the business schema', () => {
    expect(() => validateSheetBatchExportSize(1, 196)).not.toThrow();
    expect(() => validateSheetBatchExportSize(1, 197)).toThrow('196 个业务列');
  });

  it('counts the header and provenance cells at the exact output boundary', () => {
    // 196 business columns plus four provenance columns, 4,999 records and a header.
    expect(() => validateSheetBatchExportSize(4_999, 196)).not.toThrow();
    expect(() => validateSheetBatchExportSize(5_000, 196)).toThrow('含表头');
    expect(() => validateSheetBatchExportSize(66_665, 11)).not.toThrow();
    expect(() => validateSheetBatchExportSize(66_666, 11)).toThrow('含表头');
  });

  it('keeps the data-row cap even when the output cell budget would fit', () => {
    expect(() => validateSheetBatchExportSize(100_000, 1)).not.toThrow();
    expect(() => validateSheetBatchExportSize(100_001, 1)).toThrow('行数');
  });

  it('also applies the same budget to an independent cleaning change log', () => {
    expect(() => validateSheetBatchXlsxOutputSize(100_000, 8)).not.toThrow();
    expect(() => validateSheetBatchXlsxOutputSize(100_001, 8)).toThrow('行数');
    expect(() => validateSheetBatchXlsxOutputSize(0, 0)).toThrow('输出列数');
  });
});
