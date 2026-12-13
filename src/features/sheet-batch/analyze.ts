import type {
  BlankRepresentation,
  NormalizationAnalysis,
  NormalizationFinding,
  ObservedValueType,
  SheetBatchSource,
  SheetCellValue,
} from './types';
import { validateSources } from './validate';

const WHITESPACE_SUGGESTION = '请核对值前后的空白字符，原始值未更改。';
const BLANK_SUGGESTION = '请核对这些空值的表示方式是否需要统一。';
const DATE_SUGGESTION = '请人工核对预期日期，原始值未更改。';
const MIXED_SUGGESTION = '请核对此列的预期格式，未进行值转换。';
const maximumStoredFindings = 500;
const maximumRelatedRows = 200;

interface SourceColumnTypes {
  readonly source: SheetBatchSource;
  readonly columnIndex: number;
  readonly types: ReadonlyMap<ObservedValueType, readonly number[]>;
  readonly rowCount: number;
}

function sampledRows(groups: Iterable<readonly number[]>): {
  relatedRowIndexes: number[];
  relatedRowIndexCount: number;
} {
  const relatedRowIndexes: number[] = [];
  let relatedRowIndexCount = 0;
  for (const group of groups) {
    for (const rowIndex of group) {
      relatedRowIndexCount += 1;
      if (relatedRowIndexes.length < maximumRelatedRows) relatedRowIndexes.push(rowIndex);
    }
  }
  return { relatedRowIndexes, relatedRowIndexCount };
}

function blankRepresentation(value: SheetCellValue): BlankRepresentation | undefined {
  if (value === undefined) return 'undefined';
  if (value === null) return 'null';
  if (typeof value === 'string') {
    if (value === '') return 'empty-string';
    if (value.trim() === '') return 'whitespace-string';
  }
  return undefined;
}

function valueType(value: SheetCellValue): ObservedValueType {
  if (value instanceof Date) return 'date';
  if (typeof value === 'string') return 'text';
  if (typeof value === 'number') return 'number';
  if (typeof value === 'boolean') return 'boolean';
  return 'other';
}

function isValidIsoDate(value: string): boolean {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/u.exec(value);
  if (!match) return false;
  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  if (year < 1 || month < 1 || month > 12) return false;
  const leapYear = year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0);
  const daysInMonth = [31, leapYear ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
  return day >= 1 && day <= daysInMonth[month - 1]!;
}

function hasIsoDateShape(value: string): boolean {
  return (
    /^\d{4}-\d{2}-\d{2}$/u.test(value) ||
    /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d+)?(?:Z|[+-]\d{2}:\d{2})$/iu.test(value)
  );
}

function isValidIsoDateTime(value: string): boolean {
  const match =
    /^(\d{4}-\d{2}-\d{2})T(\d{2}):(\d{2}):(\d{2})(?:\.\d+)?(Z|([+-])(\d{2}):(\d{2}))$/iu.exec(
      value,
    );
  if (!match || !isValidIsoDate(match[1]!)) return false;
  const hour = Number(match[2]);
  const minute = Number(match[3]);
  const second = Number(match[4]);
  const offsetHour = Number(match[8] ?? 0);
  const offsetMinute = Number(match[9] ?? 0);
  return (
    hour <= 23 &&
    minute <= 59 &&
    second <= 59 &&
    offsetHour <= 14 &&
    offsetMinute <= 59 &&
    (offsetHour < 14 || offsetMinute === 0) &&
    Number.isFinite(Date.parse(value))
  );
}

function columnLettersToNumber(value: string): number | undefined {
  if (!/^[A-Z]{1,3}$/iu.test(value)) return undefined;
  let column = 0;
  for (const letter of value.toUpperCase()) column = column * 26 + letter.charCodeAt(0) - 64;
  return column;
}

function columnNumberToLetters(column: number): string {
  let remaining = column;
  let letters = '';
  while (remaining > 0) {
    const digit = (remaining - 1) % 26;
    letters = String.fromCharCode(65 + digit) + letters;
    remaining = Math.floor((remaining - 1) / 26);
  }
  return letters;
}

function sourceAddress(
  source: SheetBatchSource,
  columnIndex: number,
  rowIndex: number,
): string | undefined {
  const provenance = source.provenance;
  const start = provenance?.selectedRange?.split(':')[0];
  const match = start ? /^\$?([A-Z]{1,3})\$?\d+$/iu.exec(start) : undefined;
  const firstColumn = match ? columnLettersToNumber(match[1]!) : undefined;
  const worksheetRow = provenance?.firstDataRow;
  if (!provenance?.sheetName || !firstColumn || !worksheetRow) return undefined;
  const sheetName = /^[A-Za-z_][A-Za-z0-9_.]*$/u.test(provenance.sheetName)
    ? provenance.sheetName
    : `'${provenance.sheetName.replaceAll("'", "''")}'`;
  return `${sheetName}!${columnNumberToLetters(firstColumn + columnIndex)}${worksheetRow + rowIndex}`;
}

function sourceAddressFields(
  source: SheetBatchSource,
  columnIndex: number,
  rowIndex: number | null,
  relatedRowIndexes?: readonly number[],
): Pick<NormalizationFinding, 'sourceAddress' | 'relatedSourceAddresses'> {
  if (rowIndex !== null) {
    const address = sourceAddress(source, columnIndex, rowIndex);
    return address ? { sourceAddress: address } : {};
  }
  if (!relatedRowIndexes) return {};
  const addresses = relatedRowIndexes
    .map((index) => sourceAddress(source, columnIndex, index))
    .filter((value): value is string => value !== undefined);
  return addresses.length ? { relatedSourceAddresses: addresses } : {};
}

/** Add only type pairs not already described by a within-source finding. */
function crossSourceTypeFinding(
  columnName: string,
  columns: readonly SourceColumnTypes[],
): NormalizationFinding | undefined {
  if (columns.length < 2) return undefined;
  const observedTypes = [...new Set(columns.flatMap((column) => [...column.types.keys()]))];
  const hasUnreportedPair = observedTypes.some((first, index) =>
    observedTypes
      .slice(index + 1)
      .some((second) =>
        columns.every((column) => !column.types.has(first) || !column.types.has(second)),
      ),
  );
  if (!hasUnreportedPair) return undefined;

  // Interleave types and sources before sampling rows. A large first source must
  // not consume the whole preview and hide the other side of the mismatch.
  const groupsByType = observedTypes.map((type) =>
    columns.flatMap((column) => {
      const rows = column.types.get(type);
      return rows ? [{ column, rows }] : [];
    }),
  );
  const groups: { column: SourceColumnTypes; rows: readonly number[] }[] = [];
  for (let index = 0; index < columns.length; index += 1) {
    for (const typeGroups of groupsByType) {
      const group = typeGroups[index];
      if (group) groups.push(group);
    }
  }
  const relatedSourceCells: NonNullable<NormalizationFinding['relatedSourceCells']>[number][] = [];
  for (let offset = 0; offset < maximumRelatedRows; offset += 1) {
    let foundRow = false;
    for (const { column, rows } of groups) {
      const rowIndex = rows[offset];
      if (rowIndex === undefined) continue;
      foundRow = true;
      const { source, columnIndex } = column;
      const address = sourceAddress(source, columnIndex, rowIndex);
      relatedSourceCells.push({
        sourceLabel: source.sourceLabel,
        rowIndex,
        ...(address ? { sourceAddress: address } : {}),
        ...(source.provenance ? { provenance: { ...source.provenance } } : {}),
      });
      if (relatedSourceCells.length === maximumRelatedRows) break;
    }
    if (!foundRow || relatedSourceCells.length === maximumRelatedRows) break;
  }

  return {
    kind: 'mixed-value-types',
    scope: 'cross-source',
    sourceLabel: '合并结果（跨来源）',
    columnName,
    rowIndex: null,
    observedTypes,
    relatedRowIndexCount: columns.reduce((count, column) => count + column.rowCount, 0),
    relatedSourceCells,
    relatedSourceAddresses: relatedSourceCells.map((cell) => {
      const file = cell.provenance?.sourceFile ?? cell.sourceLabel;
      return `${file} · ${cell.sourceAddress ?? `逻辑记录 ${cell.rowIndex + 1}`}`;
    }),
    suggestion: `此输出列在不同来源之间存在类型混用。${MIXED_SUGGESTION}`,
  };
}

/**
 * Inspect string whitespace, inconsistent blank representations, strict ISO date values,
 * and mixed or non-finite values. Exact mapped output headers also identify new
 * cross-source type pairs. This function never replaces values or changes inputs.
 */
export function analyzeSheetNormalization(
  sources: readonly SheetBatchSource[],
): NormalizationAnalysis {
  validateSources(sources);
  const findings: NormalizationFinding[] = [];
  let findingCount = 0;
  const addFinding = (finding: NormalizationFinding) => {
    findingCount += 1;
    if (findings.length < maximumStoredFindings) findings.push(finding);
  };
  const outputColumnTypes = new Map<string, SourceColumnTypes[]>();

  for (const source of sources) {
    for (let columnIndex = 0; columnIndex < source.headers.length; columnIndex += 1) {
      const columnName = source.headers[columnIndex]!;
      const blanks = new Map<BlankRepresentation, number[]>();
      const valueTypes = new Map<ObservedValueType, number[]>();
      const dateRows: number[] = [];
      const otherNonblankRows: number[] = [];

      for (let rowIndex = 0; rowIndex < source.rows.length; rowIndex += 1) {
        const value = source.rows[rowIndex]![columnIndex];
        const blankKind = blankRepresentation(value);
        if (blankKind) {
          const indexes = blanks.get(blankKind) ?? [];
          indexes.push(rowIndex);
          blanks.set(blankKind, indexes);
          if (typeof value === 'string' && value.trim() !== value) {
            addFinding({
              kind: 'surrounding-whitespace',
              sourceLabel: source.sourceLabel,
              columnName,
              rowIndex,
              ...sourceAddressFields(source, columnIndex, rowIndex),
              suggestion: WHITESPACE_SUGGESTION,
            });
          }
          continue;
        }

        const type = valueType(value!);
        const typeIndexes = valueTypes.get(type) ?? [];
        typeIndexes.push(rowIndex);
        valueTypes.set(type, typeIndexes);

        if (value instanceof Date) {
          if (Number.isFinite(value.getTime())) dateRows.push(rowIndex);
          else
            addFinding({
              kind: 'invalid-date-like-value',
              sourceLabel: source.sourceLabel,
              columnName,
              rowIndex,
              ...sourceAddressFields(source, columnIndex, rowIndex),
              suggestion: DATE_SUGGESTION,
            });
        }
        if (typeof value === 'number' && !Number.isFinite(value)) {
          addFinding({
            kind: 'non-finite-number',
            sourceLabel: source.sourceLabel,
            columnName,
            rowIndex,
            ...sourceAddressFields(source, columnIndex, rowIndex),
            suggestion: '请核对此数值：它不是有限数值，原始值未更改。',
          });
        }
        if (typeof value === 'string') {
          if (value.trim() !== value) {
            addFinding({
              kind: 'surrounding-whitespace',
              sourceLabel: source.sourceLabel,
              columnName,
              rowIndex,
              ...sourceAddressFields(source, columnIndex, rowIndex),
              suggestion: WHITESPACE_SUGGESTION,
            });
          }
          const trimmedValue = value.trim();
          if (hasIsoDateShape(trimmedValue)) {
            const validDate = /t/iu.test(trimmedValue)
              ? isValidIsoDateTime(trimmedValue)
              : isValidIsoDate(trimmedValue);
            if (!validDate) {
              addFinding({
                kind: 'invalid-date-like-value',
                sourceLabel: source.sourceLabel,
                columnName,
                rowIndex,
                ...sourceAddressFields(source, columnIndex, rowIndex),
                suggestion: DATE_SUGGESTION,
              });
            } else {
              dateRows.push(rowIndex);
            }
          } else {
            otherNonblankRows.push(rowIndex);
          }
        } else if (!(value instanceof Date)) {
          otherNonblankRows.push(rowIndex);
        }
      }

      if (blanks.size > 1) {
        const related = sampledRows(blanks.values());
        addFinding({
          kind: 'blank-representation',
          sourceLabel: source.sourceLabel,
          columnName,
          rowIndex: null,
          ...related,
          ...sourceAddressFields(source, columnIndex, null, related.relatedRowIndexes),
          blankRepresentations: [...blanks.keys()],
          suggestion: BLANK_SUGGESTION,
        });
      }

      if (valueTypes.size > 1) {
        const related = sampledRows(valueTypes.values());
        addFinding({
          kind: 'mixed-value-types',
          sourceLabel: source.sourceLabel,
          columnName,
          rowIndex: null,
          ...related,
          ...sourceAddressFields(source, columnIndex, null, related.relatedRowIndexes),
          observedTypes: [...valueTypes.keys()],
          suggestion: MIXED_SUGGESTION,
        });
      }

      if (dateRows.length > 0 && otherNonblankRows.length > 0) {
        const related = sampledRows([dateRows, otherNonblankRows]);
        addFinding({
          kind: 'mixed-date-like-values',
          sourceLabel: source.sourceLabel,
          columnName,
          rowIndex: null,
          ...related,
          ...sourceAddressFields(source, columnIndex, null, related.relatedRowIndexes),
          suggestion: DATE_SUGGESTION,
        });
      }

      if (valueTypes.size > 0) {
        const columns = outputColumnTypes.get(columnName) ?? [];
        columns.push({
          source,
          columnIndex,
          types: new Map(
            [...valueTypes].map(([type, rows]) => [type, rows.slice(0, maximumRelatedRows)]),
          ),
          rowCount: [...valueTypes.values()].reduce((count, rows) => count + rows.length, 0),
        });
        outputColumnTypes.set(columnName, columns);
      }
    }
  }

  for (const [columnName, columns] of outputColumnTypes) {
    const finding = crossSourceTypeFinding(columnName, columns);
    if (finding) addFinding(finding);
  }

  return { findings, findingCount };
}
