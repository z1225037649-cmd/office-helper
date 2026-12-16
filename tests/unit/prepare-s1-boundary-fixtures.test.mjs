import { afterAll, afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { DOMParser } from '@xmldom/xmldom';
import { createHash } from 'node:crypto';
import { mkdir, mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import { basename, dirname, isAbsolute, relative, resolve, sep } from 'node:path';
import * as XLSX from '@e965/xlsx';
import {
  boundaryOracle,
  makeBoundaryFiles,
  prepareS1BoundaryFixtures,
} from '../../scripts/prepare-s1-boundary-fixtures.mjs';
import {
  analyzeSheetBatchRecords,
  analyzeSheetNormalization,
  createSheetBatchExportTable,
  createSheetBatchPlan,
  formulaLikeTextCells,
  inspectXlsxWorkbook,
  mapSheetBatchRecordOptions,
  mapXlsxRangeColumns,
  parseDelimitedFile,
  previewSheetCleaning,
  readXlsxRange,
  serializeSheetBatchXlsx,
} from '../../src/features/sheet-batch/index';
import { validateSheetBatchExportSize } from '../../src/features/sheet-batch/limits';

beforeEach(() => vi.stubGlobal('DOMParser', DOMParser));
afterEach(() => vi.unstubAllGlobals());

const outputRoot = resolve('output');
const temporary = [];
const inputFiles = new Map(makeBoundaryFiles().map(({ name, bytes }) => [name, bytes]));
const bytes = (name) => {
  const file = inputFiles.get(name);
  return file.buffer.slice(file.byteOffset, file.byteOffset + file.byteLength);
};
const comparable = (value) =>
  value instanceof Date ? { date: value.toISOString() } : (value ?? null);
const comparableRows = (rows) => rows.map((row) => row.map(comparable));

function offsetSources() {
  return boundaryOracle.offset.selections.map((selection) =>
    mapXlsxRangeColumns(
      readXlsxRange(
        bytes(boundaryOracle.offset.file),
        boundaryOracle.offset.file,
        selection.sheet,
        selection.range,
      ),
      selection.map,
    ),
  );
}

afterAll(async () => {
  for (const path of temporary) {
    const relativePath = relative(outputRoot, path);
    if (
      !basename(path).startsWith('s1-boundary-fixture-test-') ||
      dirname(path) !== outputRoot ||
      relativePath === '..' ||
      relativePath.startsWith(`..${sep}`) ||
      isAbsolute(relativePath)
    ) {
      throw new Error('Unsafe boundary-fixture test cleanup');
    }
    await rm(path, { recursive: true, force: true });
  }
});

describe('S1 R3 boundary fixtures (file and pure-function evidence, no native host)', () => {
  it('matches the fixed non-A1 oracle, explicit mappings, source addresses and collision-safe output', () => {
    const sources = offsetSources();
    const plan = createSheetBatchPlan(sources);
    const exported = createSheetBatchExportTable(plan);
    const analysis = analyzeSheetNormalization(sources);

    expect(plan.columns).toEqual(boundaryOracle.offset.columns);
    expect(comparableRows(plan.rows.map((row) => row.values))).toEqual(boundaryOracle.offset.rows);
    expect(exported.columns).toEqual([
      ...boundaryOracle.offset.columns,
      ...boundaryOracle.offset.provenanceColumns,
    ]);
    expect(exported.rows.map((row) => row.at(-1))).toEqual([4, 5, 6, 7, 6, 7, 8]);
    expect(analysis.findingCount).toBe(boundaryOracle.offset.findingCount);
    expect(
      analysis.findings
        .filter((finding) => finding.rowIndex !== null)
        .map(({ kind, sourceAddress, columnName }) => ({ kind, sourceAddress, columnName })),
    ).toEqual(boundaryOracle.offset.rowFindings);
    expect(
      analysis.findings
        .filter((finding) => finding.kind === 'mixed-value-types')
        .map((finding) => finding.relatedSourceAddresses),
    ).toEqual(boundaryOracle.offset.mixedTypeAddresses);

    const output = XLSX.read(serializeSheetBatchXlsx(exported.columns, exported.rows), {
      type: 'array',
      cellFormula: true,
    });
    expect(output.Sheets['合并结果']['!ref']).toBe(boundaryOracle.offset.cleaning.resultRange);
    const outputValues = Object.entries(output.Sheets['合并结果'])
      .filter(([address]) => !address.startsWith('!'))
      .map(([, cell]) => cell.v);
    for (const sentinel of boundaryOracle.offset.excludedSentinels)
      expect(outputValues).not.toContain(sentinel);
    expect(
      Object.values(output.Sheets['合并结果']).filter(
        (cell) => typeof cell === 'object' && cell.f !== undefined,
      ),
    ).toHaveLength(0);

    const duplicate = boundaryOracle.duplicateHeaders;
    const preview = readXlsxRange(
      bytes(duplicate.file),
      duplicate.file,
      duplicate.sheet,
      duplicate.range,
    );
    expect(preview.sourceHeaders).toEqual(duplicate.sourceHeaders);
    expect(() => mapXlsxRangeColumns(preview, duplicate.rejectedMap)).toThrow('重复');
    expect(mapXlsxRangeColumns(preview, duplicate.acceptedMap).rows).toEqual(duplicate.rows);
  });

  it('matches composite RECORDS sources and the independent selected-rule change log', () => {
    const plan = createSheetBatchPlan(offsetSources());
    const report = analyzeSheetBatchRecords(
      plan,
      mapSheetBatchRecordOptions(plan.columns, boundaryOracle.offset.records),
    );
    expect(report.message).toContain('已扫描 7 行数据');
    expect(report.message).toContain('疑似重复 3 行');
    expect(report.message).toContain('共 2 组');
    expect(report.message).toContain('疑似漏填 2 格（涉及 1 行）');
    expect(report.message).toContain('因判断列空白跳过判重 1 行');
    expect(report.findings.map((finding) => finding.sourceLocation)).toEqual([
      'boundary-offset.xlsx · Offset Data!B3:G7 · 原始工作表行 5',
      'boundary-offset.xlsx · Offset Data!B3:G7 · 原始工作表行 7',
      'boundary-offset.xlsx · Offset Data!B3:G7 · 原始工作表行 7',
      'boundary-offset.xlsx · Reordered!D5:J8 · 原始工作表行 6',
      'boundary-offset.xlsx · Reordered!D5:J8 · 原始工作表行 7',
    ]);
    expect(report.findings.map((finding) => finding.firstSourceLocation)).toEqual([
      'boundary-offset.xlsx · Offset Data!B3:G7 · 原始工作表行 4',
      undefined,
      undefined,
      'boundary-offset.xlsx · Offset Data!B3:G7 · 原始工作表行 4',
      'boundary-offset.xlsx · Offset Data!B3:G7 · 原始工作表行 6',
    ]);
    expect(previewSheetCleaning(plan, []).changes).toEqual([]);
    expect(previewSheetCleaning(plan, ['trim-text-whitespace']).changes).toHaveLength(
      boundaryOracle.offset.cleaning.trimOnlyChangeCount,
    );
    expect(previewSheetCleaning(plan, ['blank-text-to-empty']).changes).toHaveLength(
      boundaryOracle.offset.cleaning.blankOnlyChangeCount,
    );
    const both = previewSheetCleaning(plan, ['trim-text-whitespace', 'blank-text-to-empty']);
    expect(
      both.changes.map((change) => ({
        sheet: change.sheetName,
        row: change.originalRecordNumber,
        column: change.columnName,
        before: change.oldValue,
        after: change.newValue,
        rule: change.rule,
      })),
    ).toEqual(boundaryOracle.offset.cleaning.bothChanges);
    expect(comparableRows(plan.rows.map((row) => row.values))).toEqual(boundaryOracle.offset.rows);
  });

  it('preserves date calendars, 0, false, leading-zero text and literal formula expressions in typed output', () => {
    const oracle = boundaryOracle.typed;
    const source = mapXlsxRangeColumns(
      readXlsxRange(bytes(oracle.file), oracle.file, oracle.sheet, oracle.range),
      oracle.columns,
    );
    expect(comparableRows(source.rows)).toEqual(oracle.rows);
    const table = createSheetBatchExportTable(createSheetBatchPlan([source]));
    expect(formulaLikeTextCells(table.source)).toBe(oracle.formulaRiskTextCells);
    const stored = XLSX.read(serializeSheetBatchXlsx(table.columns, table.rows), {
      type: 'array',
      cellDates: true,
      cellFormula: true,
    }).Sheets['合并结果'];
    expect(stored['!ref']).toBe(oracle.outputRange);
    expect(stored.A2).toMatchObject({ t: 's', v: '00042' });
    expect(stored.B2).toMatchObject({ t: 's', v: '0013800000000' });
    expect(stored.C2).toMatchObject({ t: 'n', v: 0 });
    expect(stored.D2).toMatchObject({ t: 'b', v: false });
    expect(stored.E2).toMatchObject({ t: 'd', v: new Date('2024-02-29T12:34:56.000Z') });
    expect(stored.F2).toMatchObject({ t: 's', v: '=E5+1' });
    expect(stored.F2.f).toBeUndefined();
    expect(
      Object.values(stored).filter((cell) => typeof cell === 'object' && cell.f !== undefined),
    ).toHaveLength(oracle.outputFormulaNodes);
    expect(table.rows.map((row) => row.at(-1))).toEqual(oracle.originalRows);
  });

  it('merges real UTF-8, UTF-16BE and GB18030 files with quoted newlines, reordered/missing columns and provenance collisions', () => {
    const sources = boundaryOracle.delimited.files.map((file) =>
      parseDelimitedFile(bytes(file), file),
    );
    const plan = createSheetBatchPlan(sources);
    const table = createSheetBatchExportTable(plan);

    expect(plan.columns).toEqual(boundaryOracle.delimited.columns);
    expect(comparableRows(plan.rows.map((row) => row.values))).toEqual(
      boundaryOracle.delimited.rows,
    );
    expect(table.columns).toEqual([
      ...boundaryOracle.delimited.columns,
      ...boundaryOracle.delimited.provenanceColumns,
    ]);
    expect(table.rows.map((row) => row.at(-1))).toEqual(
      boundaryOracle.delimited.sourceLogicalRecords,
    );
    expect(sources[0].rows[1][2]).toBe('first\nsecond');
    expect(sources[1].rows[0][0]).toBe('甲\t乙');
    expect(sources[2].rows[0]).toEqual(['张三', '0007']);
  });

  it('keeps named RECORDS choices when the union changes and reports complete truncated totals', () => {
    const sources = boundaryOracle.schemaChange.files.map((file) =>
      parseDelimitedFile(bytes(file), file),
    );
    const selected = {
      keyColumns: ['Name'],
      requiredColumns: ['Status'],
      hasHeader: true,
      trimWhitespace: true,
      ignoreCase: true,
    };
    const before = createSheetBatchPlan(sources);
    const first = analyzeSheetBatchRecords(
      before,
      mapSheetBatchRecordOptions(before.columns, selected),
    );
    expect(first.message).toContain('疑似重复 2 行');
    expect(first.message).toContain('疑似漏填 1 格');
    const after = createSheetBatchPlan([sources[1]]);
    const second = analyzeSheetBatchRecords(
      after,
      mapSheetBatchRecordOptions(after.columns, selected),
    );
    expect(second.message).toContain('疑似重复 1 行');
    expect(second.message).toContain('疑似漏填 0 格');
    expect(second.findings[0].columnName).toBe('Name');
    expect(second.findings[0].sourceLocation).toBe('schema-second.csv · 原始逻辑记录 2');
    expect(second.findings[0].firstSourceLocation).toBe('schema-second.csv · 原始逻辑记录 1');

    const truncated = createSheetBatchPlan([
      parseDelimitedFile(bytes(boundaryOracle.truncation.file), boundaryOracle.truncation.file),
    ]);
    const result = analyzeSheetBatchRecords(truncated, {
      ...selected,
      keyColumns: [0],
      requiredColumns: [],
    });
    expect(result.returnedFindingCount).toBe(boundaryOracle.truncation.returnedDetails);
    expect(result.message).toContain('疑似重复 201 行');
    expect(result.message).toContain('共 201 条结果，仅显示前 200 条');
  });

  it('rejects the fixed malformed/over-limit inputs and reserves output cells before accepting a batch', () => {
    for (const item of boundaryOracle.rejection) {
      const action = () => {
        if (item.sheet) return readXlsxRange(bytes(item.file), item.file, item.sheet, item.range);
        if (item.file.endsWith('.xlsx')) return inspectXlsxWorkbook(bytes(item.file), item.file);
        const source = parseDelimitedFile(bytes(item.file), item.file);
        validateSheetBatchExportSize(source.rows.length, source.headers.length);
      };
      expect(action, item.file).toThrow(item.reason);
    }
    for (const range of boundaryOracle.rangeRejection) {
      expect(
        () =>
          readXlsxRange(
            bytes(boundaryOracle.offset.file),
            boundaryOracle.offset.file,
            'Offset Data',
            range,
          ),
        range,
      ).toThrow();
    }
  });

  it('creates a fresh directory and byte identities, refuses overwrite, and keeps native status not-run', async () => {
    await mkdir(outputRoot, { recursive: true });
    const parent = await mkdtemp(resolve(outputRoot, 's1-boundary-fixture-test-'));
    temporary.push(parent);
    const directory = resolve(parent, 'fresh');
    const result = await prepareS1BoundaryFixtures(directory);
    const identities = JSON.parse(await readFile(resolve(directory, 'identities.json'), 'utf8'));
    expect(result.identities).toEqual(identities);
    expect(identities.hostUiStatus).toBe('not-run');
    expect(identities.files).toHaveLength(inputFiles.size + 2);
    for (const item of identities.files) {
      const content = await readFile(resolve(directory, item.name));
      expect(content.length, item.name).toBe(item.bytes);
      expect(createHash('sha256').update(content).digest('hex'), item.name).toBe(item.sha256);
    }
    const checklist = await readFile(resolve(directory, 'UI-CHECKLIST.md'), 'utf8');
    expect(checklist).toContain('not-run');
    expect(checklist).toContain('当前没有直接打开源文件导航');
    expect(checklist).toContain('10485761');
    await writeFile(resolve(directory, 'sentinel.txt'), 'keep');
    const originalNames = (await readdir(directory)).sort();
    await expect(prepareS1BoundaryFixtures(directory)).rejects.toMatchObject({ code: 'EEXIST' });
    expect((await readdir(directory)).sort()).toEqual(originalNames);
    expect(await readFile(resolve(directory, 'sentinel.txt'), 'utf8')).toBe('keep');
    await expect(prepareS1BoundaryFixtures(resolve('..', 'outside-boundary-test'))).rejects.toThrow(
      '仅可创建',
    );
  });

  it('makes exact-size optional byte-limit inputs without writing them by default', () => {
    const large = new Map(
      makeBoundaryFiles({ includeLargeFiles: true }).map((file) => [file.name, file.bytes]),
    );
    const oracle = boundaryOracle.optionalLarge;
    expect(large.get(oracle.oversize.file).length).toBe(oracle.oversize.bytes);
    expect(oracle.total.files.reduce((sum, file) => sum + large.get(file).length, 0)).toBe(
      oracle.total.totalBytes,
    );
    for (const file of oracle.total.files)
      expect(large.get(file).length).toBe(oracle.total.bytesPerFile);
    expect(inputFiles.has(oracle.oversize.file)).toBe(false);
  });
});
