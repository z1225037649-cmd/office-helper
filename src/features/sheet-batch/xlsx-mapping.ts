import type { SheetBatchSource } from './types';
import type { XlsxRangePreview } from './xlsx';
import { validateSources } from './validate';

export function mapXlsxRangeColumns(
  preview: XlsxRangePreview,
  mappedHeaders: readonly string[],
): SheetBatchSource {
  if (mappedHeaders.length !== preview.sourceHeaders.length) {
    throw new TypeError('每个来源列都必须有对应的输出列名。');
  }
  const headers = mappedHeaders.map((header) => header.trim());
  const seen = new Set<string>();
  for (const header of headers) {
    if (!header) throw new TypeError('输出列名不能为空。');
    if (seen.has(header)) throw new TypeError(`输出列名重复，无法明确映射：“${header}”。`);
    seen.add(header);
  }
  const source: SheetBatchSource = {
    sourceLabel: preview.sourceLabel,
    headers,
    rows: preview.rows,
    ...(preview.numberFormats ? { numberFormats: preview.numberFormats } : {}),
    provenance: preview.provenance,
  };
  validateSources([source]);
  return source;
}
