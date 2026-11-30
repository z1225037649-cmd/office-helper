/** XLSX budgets include the header row and every exported column. */
export const sheetBatchOutputLimits = {
  maximumRows: 100_000,
  maximumColumns: 200,
  maximumCells: 1_000_000,
} as const;

export const sheetBatchProvenanceColumnCount = 4;

export function validateSheetBatchXlsxOutputSize(rowCount: number, columnCount: number): void {
  if (
    !Number.isSafeInteger(columnCount) ||
    columnCount < 1 ||
    columnCount > sheetBatchOutputLimits.maximumColumns
  ) {
    throw new TypeError(`XLSX 输出列数必须在 1 到 ${sheetBatchOutputLimits.maximumColumns} 之间。`);
  }
  if (
    !Number.isSafeInteger(rowCount) ||
    rowCount < 0 ||
    rowCount > sheetBatchOutputLimits.maximumRows ||
    (rowCount + 1) * columnCount > sheetBatchOutputLimits.maximumCells
  ) {
    throw new TypeError('XLSX 输出超过本工具的行数或单元格安全上限（含表头）。');
  }
}

/** Reserve provenance columns before committing a source to the batch. */
export function validateSheetBatchExportSize(rowCount: number, businessColumnCount: number): void {
  if (
    businessColumnCount + sheetBatchProvenanceColumnCount >
    sheetBatchOutputLimits.maximumColumns
  ) {
    throw new TypeError(
      `合并后的输出列数含 ${sheetBatchProvenanceColumnCount} 个来源追踪列，最多允许 ${sheetBatchOutputLimits.maximumColumns - sheetBatchProvenanceColumnCount} 个业务列。请缩小范围或核对列映射。`,
    );
  }
  validateSheetBatchXlsxOutputSize(rowCount, businessColumnCount + sheetBatchProvenanceColumnCount);
}
