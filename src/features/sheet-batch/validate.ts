import type { SheetBatchSource } from './types';

export class DuplicateHeaderError extends TypeError {
  readonly userMessage: string;

  constructor(source: string, header: string, first: number, second: number) {
    super(`Source "${source}" has a duplicate header: ${header}`);
    this.userMessage = `来源“${source}”第 ${first} 列和第 ${second} 列的表头重复，均为“${header}”。请为这两列设置不同的名称。`;
  }
}

/** Validate the structural information needed to map values by exact header name. */
export function validateSources(sources: readonly SheetBatchSource[]): void {
  if (!Array.isArray(sources) || sources.length === 0) {
    throw new TypeError('Provide at least one sheet or file.');
  }

  const labels = new Set<string>();
  const origins = new Map<string, string>();
  for (const source of sources) {
    if (!source || typeof source.sourceLabel !== 'string' || source.sourceLabel.trim() === '') {
      throw new TypeError('Each source must have a non-blank label.');
    }
    if (labels.has(source.sourceLabel)) {
      throw new TypeError(`Source labels must be unique: ${source.sourceLabel}`);
    }
    labels.add(source.sourceLabel);

    if (source.provenance) {
      const { sourceFile, sheetName, selectedRange } = source.provenance;
      const origin = JSON.stringify([sourceFile, sheetName ?? '', selectedRange ?? '']);
      const previousLabel = origins.get(origin);
      if (previousLabel !== undefined) {
        throw new TypeError(
          `来源“${source.sourceLabel}”与“${previousLabel}”的实际文件名、工作表和范围相同，无法区分导出来源。若为重复导入，请移除重复范围；若为不同的同名文件，请将文件另存为不同文件名后重新选择。`,
        );
      }
      origins.set(origin, source.sourceLabel);
    }

    if (!Array.isArray(source.headers) || source.headers.length === 0) {
      throw new TypeError(`来源“${source.sourceLabel}”缺少表头。`);
    }
    const headers = new Map<string, number>();
    for (const [index, header] of source.headers.entries()) {
      if (typeof header !== 'string' || header.trim() === '') {
        throw new TypeError(`来源“${source.sourceLabel}”第 ${index + 1} 列的表头为空或无效。`);
      }
      const firstColumn = headers.get(header);
      if (firstColumn !== undefined) {
        throw new DuplicateHeaderError(source.sourceLabel, header, firstColumn, index + 1);
      }
      headers.set(header, index + 1);
    }

    if (!Array.isArray(source.rows)) {
      throw new TypeError(`Source "${source.sourceLabel}" must have a rows array.`);
    }
    for (let rowIndex = 0; rowIndex < source.rows.length; rowIndex += 1) {
      const row = source.rows[rowIndex];
      if (!Array.isArray(row)) {
        throw new TypeError(`Row ${rowIndex} in source "${source.sourceLabel}" is invalid.`);
      }
      if (row.length > source.headers.length) {
        throw new TypeError(
          `Row ${rowIndex} in source "${source.sourceLabel}" has more cells than headers.`,
        );
      }
    }
  }
}
