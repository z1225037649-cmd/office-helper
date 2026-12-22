/** Primitive values accepted from a table reader. A missing cell is represented as undefined. */
export type SheetCellValue = string | number | boolean | Date | null | undefined;

/** The numeric display formats retained by scalar table tools. */
export const supportedSheetNumberFormats = [
  '0.00',
  '#,##0.00',
  '#,##0.00;(#,##0.00)',
  '"¥"#,##0.00',
] as const;
export type SheetNumberFormat = (typeof supportedSheetNumberFormats)[number];

export function isSheetNumberFormat(value: unknown): value is SheetNumberFormat {
  return (supportedSheetNumberFormats as readonly unknown[]).includes(value);
}
/** Data rows only, aligned by row/column index; never changes the underlying value. */
export type SheetNumberFormats = readonly (readonly (SheetNumberFormat | undefined)[])[];

export interface SheetBatchSourceProvenance {
  readonly sourceFile: string;
  readonly sheetName?: string;
  readonly selectedRange?: string;
  /** One-based worksheet row of the first data row, after the selected header row. */
  readonly firstDataRow?: number;
}

/** A named, header-based table. Row indexes in reports are zero-based within `rows`. */
export interface SheetBatchSource {
  readonly sourceLabel: string;
  readonly headers: readonly string[];
  readonly rows: readonly (readonly SheetCellValue[])[];
  readonly numberFormats?: SheetNumberFormats;
  readonly provenance?: SheetBatchSourceProvenance;
}

export interface SheetBatchSourceSummary {
  readonly sourceLabel: string;
  readonly rowCount: number;
  /** Columns from the union schema that this source does not provide. */
  readonly missingColumns: readonly string[];
  /** Columns this source has that are not present in the first source's header. */
  readonly extraColumns: readonly string[];
}

export interface SheetBatchPreviewRow {
  /** Values aligned with the plan's `columns`; absent source cells are undefined. */
  readonly values: readonly SheetCellValue[];
  readonly numberFormats?: readonly (SheetNumberFormat | undefined)[];
  readonly sourceLabel: string;
  /**
   * Zero-based logical data-record index in the source's `rows` array; the header
   * is excluded, blank records count, and embedded newlines remain within one record.
   */
  readonly originalRowIndex: number;
  readonly provenance?: SheetBatchSourceProvenance;
}

export interface SheetBatchPlan {
  /** Exact header names, in first-seen order across the sources. */
  readonly columns: readonly string[];
  readonly sources: readonly SheetBatchSourceSummary[];
  readonly rowCountSummary: {
    readonly sourceCount: number;
    readonly inputRowCount: number;
    readonly plannedRowCount: number;
  };
  /** Appended in source order, preserving row order within each source. */
  readonly rows: readonly SheetBatchPreviewRow[];
}

export type NormalizationFindingKind =
  | 'surrounding-whitespace'
  | 'blank-representation'
  | 'invalid-date-like-value'
  | 'mixed-date-like-values'
  | 'mixed-value-types'
  | 'non-finite-number';

export type BlankRepresentation = 'empty-string' | 'whitespace-string' | 'null' | 'undefined';
export type ObservedValueType = 'text' | 'number' | 'boolean' | 'date' | 'other';

/** A review-only observation. Suggested actions never contain replacement values. */
export interface NormalizationFinding {
  readonly kind: NormalizationFindingKind;
  /** Present only for an additional mismatch between sources of the same output column. */
  readonly scope?: 'cross-source';
  readonly sourceLabel: string;
  readonly columnName: string;
  /** Zero-based data row index; null means the finding describes the column as a whole. */
  readonly rowIndex: number | null;
  readonly relatedRowIndexes?: readonly number[];
  /** Single-source XLSX addresses, or file-qualified positions for cross-source findings. */
  readonly relatedSourceAddresses?: readonly string[];
  /** Bounded original positions; row indexes remain relative to each named source. */
  readonly relatedSourceCells?: readonly {
    readonly sourceLabel: string;
    readonly rowIndex: number;
    readonly sourceAddress?: string;
    readonly provenance?: SheetBatchSourceProvenance;
  }[];
  /** Absolute worksheet address for a row-level finding when the source is XLSX. */
  readonly sourceAddress?: string;
  /** Full number of related rows when the display sample is capped. */
  readonly relatedRowIndexCount?: number;
  readonly blankRepresentations?: readonly BlankRepresentation[];
  readonly observedTypes?: readonly ObservedValueType[];
  readonly suggestion: string;
}

export interface NormalizationAnalysis {
  readonly findings: readonly NormalizationFinding[];
  /** Total findings, including those omitted from the bounded preview array. */
  readonly findingCount: number;
}
