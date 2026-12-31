import { validateSheetBatchXlsxOutputSize } from './limits';
import type {
  SheetBatchSource,
  SheetCellValue,
  SheetNumberFormat,
  SheetNumberFormats,
} from './types';

export interface ReconcileColumnPair {
  readonly left: string;
  readonly right: string;
}

export interface SheetReconcileOptions {
  /** Column names are resolved independently on each side. At least one is required. */
  readonly keyColumns: readonly ReconcileColumnPair[];
  /** Matched records are compared by these paired columns. At least one is required. */
  readonly compareColumns: readonly ReconcileColumnPair[];
  /** Extra right side columns to copy into the separate result. */
  readonly supplementColumns: readonly string[];
  readonly trimKeyWhitespace: boolean;
  readonly ignoreKeyCase: boolean;
}

export type SheetReconcileRowStatus =
  | 'same'
  | 'different'
  | 'left-only'
  | 'right-only'
  | 'left-key-missing'
  | 'right-key-missing'
  | 'left-ambiguous'
  | 'right-ambiguous';

export interface SheetReconcileCounts {
  readonly same: number;
  readonly different: number;
  readonly leftOnly: number;
  readonly rightOnly: number;
  readonly leftKeyMissing: number;
  readonly rightKeyMissing: number;
  readonly leftAmbiguous: number;
  readonly rightAmbiguous: number;
}

export interface SheetReconcilePlan {
  readonly leftSourceLabel: string;
  readonly rightSourceLabel: string;
  readonly keyColumns: readonly ReconcileColumnPair[];
  readonly compareColumns: readonly ReconcileColumnPair[];
  readonly outputColumns: readonly string[];
  /** Complete set of output rows. Use the bounded view for UI rendering. */
  readonly rows: readonly (readonly SheetCellValue[])[];
  readonly numberFormats?: SheetNumberFormats;
  readonly statuses: readonly SheetReconcileRowStatus[];
  readonly counts: SheetReconcileCounts;
}

interface PreparedSource {
  readonly source: SheetBatchSource;
  readonly columns: ReadonlyMap<string, number>;
}

interface SourceRecord {
  readonly values: readonly SheetCellValue[];
  readonly rowIndex: number;
  readonly originalRecordNumber: number;
}

const maximumSideRows = 100_000;
const displayLimit = 8;

function prepareSource(source: SheetBatchSource, sideName: string): PreparedSource {
  if (!source || typeof source.sourceLabel !== 'string' || !source.sourceLabel.trim()) {
    throw new TypeError(`${sideName}来源没有有效的名称。`);
  }
  if (!Array.isArray(source.headers) || source.headers.length === 0) {
    throw new TypeError(`${sideName}来源没有可用的表头。`);
  }
  if (!Array.isArray(source.rows)) throw new TypeError(`${sideName}来源记录无效。`);
  if (source.rows.length > maximumSideRows) {
    throw new TypeError(
      `${sideName}来源超过 ${maximumSideRows.toLocaleString()} 条记录的对账上限。`,
    );
  }
  const columns = new Map<string, number>();
  source.headers.forEach((header, index) => {
    if (typeof header !== 'string' || !header.trim()) {
      throw new TypeError(`${sideName}来源第 ${index + 1} 列没有可用的列名。`);
    }
    if (columns.has(header)) {
      throw new TypeError(`${sideName}来源含有重复列名“${header}”，无法安全选择对应列。`);
    }
    columns.set(header, index);
  });
  source.rows.forEach((row, rowIndex) => {
    if (!Array.isArray(row) || row.length > source.headers.length) {
      throw new TypeError(`${sideName}来源第 ${rowIndex + 1} 条记录列数无效。`);
    }
    row.forEach((value, columnIndex) => {
      if (
        value !== null &&
        value !== undefined &&
        typeof value !== 'string' &&
        typeof value !== 'boolean' &&
        !(value instanceof Date && Number.isFinite(value.getTime())) &&
        !(typeof value === 'number' && Number.isFinite(value))
      ) {
        throw new TypeError(
          `${sideName}来源第 ${rowIndex + 1} 条记录第 ${columnIndex + 1} 列含无法安全处理的值。`,
        );
      }
    });
  });
  return { source, columns };
}

function requirePairs(
  pairs: readonly ReconcileColumnPair[] | undefined,
  left: PreparedSource,
  right: PreparedSource,
  field: 'keyColumns' | 'compareColumns',
  userLabel: string,
): readonly { left: number; right: number; names: ReconcileColumnPair }[] {
  if (!Array.isArray(pairs) || pairs.length === 0) {
    throw new TypeError(`请至少选择一组${userLabel}。`);
  }
  const usedLeft = new Set<number>();
  const usedRight = new Set<number>();
  return pairs.map((pair, index) => {
    const leftIndex = left.columns.get(pair?.left);
    const rightIndex = right.columns.get(pair?.right);
    if (leftIndex === undefined || rightIndex === undefined) {
      throw new TypeError(`第 ${index + 1} 组${userLabel}必须分别选择左右来源中的有效列。`);
    }
    if (field === 'keyColumns' && (usedLeft.has(leftIndex) || usedRight.has(rightIndex))) {
      throw new TypeError('复合键中的同一列不能重复选择。');
    }
    usedLeft.add(leftIndex);
    usedRight.add(rightIndex);
    return { left: leftIndex, right: rightIndex, names: { left: pair.left, right: pair.right } };
  });
}

function isMissingKey(value: SheetCellValue): boolean {
  return (
    value === null || value === undefined || (typeof value === 'string' && value.trim() === '')
  );
}

function keyValue(value: SheetCellValue, trimWhitespace: boolean, ignoreCase: boolean): unknown[] {
  if (value instanceof Date) {
    const milliseconds = value.getTime();
    if (!Number.isFinite(milliseconds)) throw new TypeError('日期键包含无效日期，已停止对账。');
    return ['date', milliseconds];
  }
  if (typeof value === 'string') {
    let normalized = trimWhitespace ? value.trim() : value;
    if (ignoreCase) normalized = normalized.toLowerCase();
    return ['text', normalized];
  }
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) throw new TypeError('数值键包含无效数字，已停止对账。');
    return ['number', value];
  }
  if (typeof value === 'boolean') return ['boolean', value];
  return ['blank', null];
}

function readKey(
  record: SourceRecord,
  keyColumns: readonly { left: number; right: number }[],
  side: 'left' | 'right',
  options: SheetReconcileOptions,
): string | undefined {
  const values = keyColumns.map(({ left, right }) => record.values[side === 'left' ? left : right]);
  if (values.some(isMissingKey)) return undefined;
  return JSON.stringify(
    values.map((value) => keyValue(value, options.trimKeyWhitespace, options.ignoreKeyCase)),
  );
}

function originalRecordNumber(source: SheetBatchSource, rowIndex: number): number {
  return source.provenance?.firstDataRow ? source.provenance.firstDataRow + rowIndex : rowIndex + 1;
}

function allocateColumn(base: string, used: Set<string>): string {
  let candidate = base;
  let suffix = 1;
  while (used.has(candidate)) {
    suffix += 1;
    candidate = `${base} (${suffix})`;
  }
  used.add(candidate);
  return candidate;
}

function columnsForOutput(
  left: SheetBatchSource,
  right: SheetBatchSource,
  pairedColumns: readonly { left: number; right: number }[],
  supplements: readonly number[],
): {
  readonly columns: readonly string[];
  readonly rightIndexes: readonly number[];
} {
  const used = new Set<string>();
  const columns: string[] = [];
  const add = (base: string) => {
    const column = allocateColumn(base, used);
    columns.push(column);
  };
  add('匹配结果');
  add('差异字段');
  left.headers.forEach((header) => add(`左侧 · ${header}`));
  const rightIndexes = [...new Set([...pairedColumns.map(({ right }) => right), ...supplements])];
  rightIndexes.forEach((index) => add(`右侧 · ${right.headers[index]!}`));
  for (const sideName of ['左侧', '右侧']) {
    add(`${sideName}来源文件`);
    add(`${sideName}工作表`);
    add(`${sideName}范围`);
    add(`${sideName}原始行`);
  }
  add('差异说明');
  return { columns, rightIndexes };
}

function sameTypedValue(left: SheetCellValue, right: SheetCellValue): boolean {
  if ((left === null || left === undefined) && (right === null || right === undefined)) return true;
  if (left instanceof Date || right instanceof Date) {
    return (
      left instanceof Date &&
      right instanceof Date &&
      Number.isFinite(left.getTime()) &&
      left.getTime() === right.getTime()
    );
  }
  return typeof left === typeof right && left === right;
}

function statusLabel(status: SheetReconcileRowStatus): string {
  switch (status) {
    case 'same':
      return '一致';
    case 'different':
      return '内容不同';
    case 'left-only':
      return '仅左侧有';
    case 'right-only':
      return '仅右侧有';
    case 'left-key-missing':
      return '左侧关键字段缺失';
    case 'right-key-missing':
      return '右侧关键字段缺失';
    case 'left-ambiguous':
      return '左侧关键字段重复，无法配对';
    case 'right-ambiguous':
      return '右侧关键字段重复，无法配对';
  }
}

/** Match rows by explicitly selected, typed keys without guessing duplicate or blank keys. */
export function createSheetReconcilePlan(
  leftSource: SheetBatchSource,
  rightSource: SheetBatchSource,
  options: SheetReconcileOptions,
): SheetReconcilePlan {
  const left = prepareSource(leftSource, '左侧');
  const right = prepareSource(rightSource, '右侧');
  if (left.source === right.source || left.source.sourceLabel === right.source.sourceLabel) {
    throw new TypeError('左右来源必须是两个不同的数据范围。');
  }
  const keys = requirePairs(options?.keyColumns, left, right, 'keyColumns', '关键字段');
  const comparisons = requirePairs(
    options?.compareColumns,
    left,
    right,
    'compareColumns',
    '需要比较的字段',
  );
  if (!options || !Array.isArray(options.supplementColumns)) {
    throw new TypeError('补充字段选择无效，请重新选择。');
  }
  const supplementIndexes = options.supplementColumns.map((name) => {
    const column = right.columns.get(name);
    if (column === undefined) throw new TypeError(`右侧来源没有名为“${name}”的补充字段。`);
    return column;
  });
  if (new Set(supplementIndexes).size !== supplementIndexes.length) {
    throw new TypeError('同一右侧补充字段不能重复选择。');
  }
  if (
    typeof options.trimKeyWhitespace !== 'boolean' ||
    typeof options.ignoreKeyCase !== 'boolean'
  ) {
    throw new TypeError('关键字段的空格或大小写设置无效。');
  }
  const leftRecords: SourceRecord[] = left.source.rows.map((values, rowIndex) => ({
    values,
    rowIndex,
    originalRecordNumber: originalRecordNumber(left.source, rowIndex),
  }));
  const rightRecords: SourceRecord[] = right.source.rows.map((values, rowIndex) => ({
    values,
    rowIndex,
    originalRecordNumber: originalRecordNumber(right.source, rowIndex),
  }));
  const leftByKey = new Map<string, SourceRecord[]>();
  const rightByKey = new Map<string, SourceRecord[]>();
  const leftKeys = leftRecords.map((record) => readKey(record, keys, 'left', options));
  const rightKeys = rightRecords.map((record) => readKey(record, keys, 'right', options));
  for (const [records, rowKeys, lookup] of [
    [leftRecords, leftKeys, leftByKey],
    [rightRecords, rightKeys, rightByKey],
  ] as const) {
    records.forEach((record, index) => {
      const key = rowKeys[index];
      if (key === undefined) return;
      const group = lookup.get(key);
      if (group) group.push(record);
      else lookup.set(key, [record]);
    });
  }

  const outputRowCount =
    leftKeys.filter((key) => key === undefined).length +
    rightKeys.filter((key) => key === undefined).length +
    Array.from(new Set([...leftByKey.keys(), ...rightByKey.keys()])).reduce((count, key) => {
      const leftCount = leftByKey.get(key)?.length ?? 0;
      const rightCount = rightByKey.get(key)?.length ?? 0;
      return count + (leftCount > 1 || rightCount > 1 ? leftCount + rightCount : 1);
    }, 0);
  const output = columnsForOutput(
    left.source,
    right.source,
    [...keys, ...comparisons],
    supplementIndexes,
  );
  validateSheetBatchXlsxOutputSize(outputRowCount, output.columns.length);

  const counts: {
    same: number;
    different: number;
    leftOnly: number;
    rightOnly: number;
    leftKeyMissing: number;
    rightKeyMissing: number;
    leftAmbiguous: number;
    rightAmbiguous: number;
  } = {
    same: 0,
    different: 0,
    leftOnly: 0,
    rightOnly: 0,
    leftKeyMissing: 0,
    rightKeyMissing: 0,
    leftAmbiguous: 0,
    rightAmbiguous: 0,
  };
  const statuses: SheetReconcileRowStatus[] = [];
  const resultRows: (readonly SheetCellValue[])[] = [];
  const numberFormats: (SheetNumberFormat | undefined)[][] = [];
  const addRecord = (
    status: SheetReconcileRowStatus,
    leftRecord?: SourceRecord,
    rightRecord?: SourceRecord,
  ) => {
    counts[
      status === 'left-only'
        ? 'leftOnly'
        : status === 'right-only'
          ? 'rightOnly'
          : status === 'left-key-missing'
            ? 'leftKeyMissing'
            : status === 'right-key-missing'
              ? 'rightKeyMissing'
              : status === 'left-ambiguous'
                ? 'leftAmbiguous'
                : status === 'right-ambiguous'
                  ? 'rightAmbiguous'
                  : status
    ] += 1;
    const values: SheetCellValue[] = Array.from({ length: output.columns.length }, () => null);
    const formats: (SheetNumberFormat | undefined)[] = [];
    values[0] = statusLabel(status);
    if (leftRecord && rightRecord && status === 'different') {
      values[1] = comparisons
        .filter(
          ({ left: leftColumn, right: rightColumn }) =>
            !sameTypedValue(leftRecord.values[leftColumn], rightRecord.values[rightColumn]),
        )
        .map(({ names }) => `${names.left} ↔ ${names.right}`)
        .join('、');
    }
    if (leftRecord) {
      leftRecord.values.forEach((value, index) => {
        values[2 + index] = value ?? null;
        formats[2 + index] = left.source.numberFormats?.[leftRecord.rowIndex]?.[index];
      });
    }
    const rightStart = 2 + left.source.headers.length;
    if (rightRecord) {
      output.rightIndexes.forEach((sourceIndex, outputIndex) => {
        values[rightStart + outputIndex] = rightRecord.values[sourceIndex] ?? null;
        formats[rightStart + outputIndex] =
          right.source.numberFormats?.[rightRecord.rowIndex]?.[sourceIndex];
      });
    }
    const provenanceStart = rightStart + output.rightIndexes.length;
    const appendProvenance = (source: SheetBatchSource, record: SourceRecord | undefined) => {
      const provenance = source.provenance;
      values[provenanceStart + (source === left.source ? 0 : 4)] =
        provenance?.sourceFile ?? source.sourceLabel;
      values[provenanceStart + (source === left.source ? 1 : 5)] = provenance?.sheetName ?? '';
      values[provenanceStart + (source === left.source ? 2 : 6)] = provenance?.selectedRange ?? '';
      values[provenanceStart + (source === left.source ? 3 : 7)] =
        record?.originalRecordNumber ?? '';
    };
    appendProvenance(left.source, leftRecord);
    appendProvenance(right.source, rightRecord);
    const explain = () => {
      switch (status) {
        case 'same':
          return '';
        case 'different':
          return '关键字段已配对，以下字段的值或类型不同：' + values[1];
        case 'left-only':
          return '右侧未找到相同的关键字段组合，请检查是否漏记或键值类型不同。';
        case 'right-only':
          return '左侧未找到相同的关键字段组合，请检查是否漏记或键值类型不同。';
        case 'left-key-missing':
        case 'right-key-missing': {
          const side = leftRecord ? 'left' : 'right';
          const record = leftRecord ?? rightRecord!;
          const missing = keys
            .filter((pair) => isMissingKey(record.values[pair[side]]))
            .map((pair) => pair.names[side]);
          return '缺少关键字段：' + missing.join('、') + '，未参与匹配。';
        }
        case 'left-ambiguous':
        case 'right-ambiguous': {
          const key = leftRecord
            ? leftKeys[leftRecord.rowIndex]!
            : rightKeys[rightRecord!.rowIndex]!;
          return `相同关键字段在左侧有 ${leftByKey.get(key)?.length ?? 0} 条、右侧有 ${rightByKey.get(key)?.length ?? 0} 条，存在重复，未自动配对。`;
        }
      }
    };
    values[values.length - 1] = explain();
    statuses.push(status);
    resultRows.push(values);
    numberFormats.push(formats);
  };

  const pairedRightKeys = new Set<string>();
  leftRecords.forEach((leftRecord, index) => {
    const key = leftKeys[index];
    if (key === undefined) {
      addRecord('left-key-missing', leftRecord);
      return;
    }
    const leftGroup = leftByKey.get(key)!;
    const rightGroup = rightByKey.get(key);
    if (leftGroup.length > 1) {
      addRecord('left-ambiguous', leftRecord);
      return;
    }
    if (rightGroup && rightGroup.length > 1) {
      addRecord('right-ambiguous', leftRecord);
      return;
    }
    if (!rightGroup) {
      addRecord('left-only', leftRecord);
      return;
    }
    const rightRecord = rightGroup[0]!;
    pairedRightKeys.add(key);
    const equal = comparisons.every(({ left: leftColumn, right: rightColumn }) =>
      sameTypedValue(leftRecord.values[leftColumn], rightRecord.values[rightColumn]),
    );
    addRecord(equal ? 'same' : 'different', leftRecord, rightRecord);
  });

  rightRecords.forEach((rightRecord, index) => {
    const key = rightKeys[index];
    if (key === undefined) {
      addRecord('right-key-missing', undefined, rightRecord);
      return;
    }
    if (pairedRightKeys.has(key)) return;
    const rightGroup = rightByKey.get(key)!;
    if (rightGroup.length > 1) {
      addRecord('right-ambiguous', undefined, rightRecord);
      return;
    }
    if (leftByKey.has(key)) {
      // The key appears only in an ambiguous left group. It cannot be paired safely.
      addRecord('left-ambiguous', undefined, rightRecord);
      return;
    }
    addRecord('right-only', undefined, rightRecord);
  });

  return {
    leftSourceLabel: left.source.sourceLabel,
    rightSourceLabel: right.source.sourceLabel,
    keyColumns: keys.map(({ names }) => names),
    compareColumns: comparisons.map(({ names }) => names),
    outputColumns: output.columns,
    rows: resultRows,
    statuses,
    ...(numberFormats.some((row) => row.some(Boolean)) ? { numberFormats } : {}),
    counts,
  };
}

export type ReconcileScope = 'all' | 'review' | 'unmatched' | 'different';

export function selectReconcileRows(plan: SheetReconcilePlan, scope: ReconcileScope) {
  if (scope === 'all') return { rows: plan.rows, numberFormats: plan.numberFormats };
  const rows: (readonly SheetCellValue[])[] = [];
  const formats: (readonly (SheetNumberFormat | undefined)[])[] = [];
  plan.statuses.forEach((status, index) => {
    if (
      status === 'same' ||
      (scope === 'different' && status !== 'different') ||
      (scope === 'unmatched' && status === 'different')
    )
      return;
    rows.push(plan.rows[index]!);
    if (plan.numberFormats) formats.push(plan.numberFormats[index] ?? []);
  });
  return { rows, numberFormats: plan.numberFormats ? formats : undefined };
}

export function sheetReconcilePreviewRows(
  plan: Pick<SheetReconcilePlan, 'rows'>,
  page = 0,
): readonly (readonly SheetCellValue[])[] {
  return plan.rows.slice(page * displayLimit, (page + 1) * displayLimit);
}

export const sheetReconcileDisplayLimit = displayLimit;
