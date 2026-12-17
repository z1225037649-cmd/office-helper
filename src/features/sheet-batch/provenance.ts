import type { SheetBatchPlan, SheetBatchSource, SheetCellValue, SheetNumberFormats } from './types';

export interface SheetBatchExportTable {
  readonly columns: readonly string[];
  readonly rows: readonly (readonly SheetCellValue[])[];
  readonly numberFormats?: SheetNumberFormats;
  readonly source: SheetBatchSource;
}

export interface ProvenanceColumnNames {
  readonly sourceFile: string;
  readonly sheetName: string;
  readonly selectedRange: string;
  readonly originalRecordNumber: string;
}

function allocateColumn(base: string, used: Set<string>): string {
  let candidate = base;
  let suffix = 1;
  while (used.has(candidate)) {
    suffix += 1;
    candidate = `${base}（工具生成${suffix === 2 ? '' : ` ${suffix - 1}`}）`;
  }
  used.add(candidate);
  return candidate;
}

export function createProvenanceColumnNames(columns: readonly string[]): ProvenanceColumnNames {
  const used = new Set(columns);
  return {
    sourceFile: allocateColumn('来源文件', used),
    sheetName: allocateColumn('来源工作表', used),
    selectedRange: allocateColumn('来源范围', used),
    originalRecordNumber: allocateColumn('原始记录号', used),
  };
}

export function createSheetBatchExportTable(plan: SheetBatchPlan): SheetBatchExportTable {
  const provenanceColumns = createProvenanceColumnNames(plan.columns);
  const columns = [
    ...plan.columns,
    provenanceColumns.sourceFile,
    provenanceColumns.sheetName,
    provenanceColumns.selectedRange,
    provenanceColumns.originalRecordNumber,
  ];
  const rows = plan.rows.map((row) => {
    const provenance = row.provenance;
    const recordNumber = provenance?.firstDataRow
      ? provenance.firstDataRow + row.originalRowIndex
      : row.originalRowIndex + 1;
    return [
      ...row.values,
      provenance?.sourceFile ?? row.sourceLabel,
      provenance?.sheetName ?? '',
      provenance?.selectedRange ?? '',
      recordNumber,
    ];
  });
  const formats = plan.rows.some((row) => row.numberFormats)
    ? { numberFormats: plan.rows.map((row) => row.numberFormats ?? []) }
    : {};
  return {
    columns,
    rows,
    ...formats,
    source: { sourceLabel: 'merged.csv', headers: columns, rows, ...formats },
  };
}
