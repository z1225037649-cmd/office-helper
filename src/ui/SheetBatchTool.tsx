import { useLayoutEffect, useMemo, useRef, useState } from 'react';
import { RetryablePanel } from './RetryablePanel';
import { Download, FileSpreadsheet, Trash2, X } from 'lucide-react';
import { analyzeSheetNormalization } from '../features/sheet-batch/analyze';
import {
  previewSheetCleaning,
  serializeSheetCleaningChangeLog,
  serializeSheetCleaningCsv,
  sheetCleaningRuleLabels,
  type SheetCleaningPreview,
  type SheetCleaningRule,
  type SheetCleaningFields,
  type SheetCleaningFieldType,
} from '../features/sheet-batch/cleaning';
import { createSheetBatchPlan } from '../features/sheet-batch/consolidate';
import {
  formulaLikeTextCells,
  parseDelimitedFile,
  serializeSheetBatchCsv,
} from '../features/sheet-batch/delimited';
import { createSheetBatchExportTable } from '../features/sheet-batch/provenance';
import {
  analyzeSheetBatchRecords,
  findMissingSheetBatchRecordColumns,
  mapSheetBatchRecordOptions,
  type SheetBatchRecordOptions,
} from '../features/sheet-batch/records';
import {
  deleteSheetBatchPreset,
  maximumSheetBatchPresetNameLength,
  readSheetBatchPresets,
  saveSheetBatchPreset,
  type SheetBatchPreset,
  type SheetBatchPresetMapping,
  type SheetBatchPresetSettings,
} from '../features/sheet-batch/presets';
import {
  validateSheetBatchExportSize,
  validateSheetBatchXlsxOutputSize,
} from '../features/sheet-batch/limits';
import type {
  NormalizationFinding,
  SheetBatchSource,
  SheetCellValue,
  SheetNumberFormats,
} from '../features/sheet-batch/types';
import type {
  XlsxA4Print,
  XlsxLongTextCell,
  XlsxRangePreview,
  XlsxWorksheetInfo,
} from '../features/sheet-batch/xlsx';
import { mapXlsxRangeColumns } from '../features/sheet-batch/xlsx-mapping';
import { DuplicateHeaderError, validateSources } from '../features/sheet-batch/validate';
import { SheetReconcileTool } from './SheetReconcileTool';
import { BankRulesTool } from './BankRulesTool';
import { InvoiceImportTool } from './InvoiceImportTool';
import { backupFiles, downloadFile, rememberFile } from '../services/local-files';

interface BatchInput {
  id: string;
  source: SheetBatchSource;
  size: number;
  kind: 'csv' | 'xlsx' | 'invoice';
  fileCount?: number;
  workbookId?: string;
  selectionId?: string;
}

interface XlsxSelectionDraft {
  id: string;
  sheetName: string;
  range: string;
  preview?: XlsxRangePreview;
  mappedHeaders: string[];
  inputId?: string;
  loading?: boolean;
  error?: string;
}

interface XlsxWorkbookDraft {
  id: string;
  file: File;
  size: number;
  worksheets: readonly XlsxWorksheetInfo[];
  selections: XlsxSelectionDraft[];
}

const maximumFiles = 20;
const maximumFileBytes = 10 * 1024 * 1024;
const maximumTotalBytes = 50 * 1024 * 1024;

function uniqueLabel(
  label: string,
  inputs: readonly BatchInput[],
  excludedInputId?: string,
): string {
  const labels = new Set(
    inputs.filter(({ id }) => id !== excludedInputId).map(({ source }) => source.sourceLabel),
  );
  if (!labels.has(label)) return label;
  const dot = label.lastIndexOf('.');
  const stem = dot > 0 ? label.slice(0, dot) : label;
  const extension = dot > 0 ? label.slice(dot) : '';
  for (let index = 2; ; index += 1) {
    const candidate = `${stem} (${index})${extension}`;
    if (!labels.has(candidate)) return candidate;
  }
}

function findingLocation(finding: NormalizationFinding): string {
  const location =
    finding.rowIndex === null
      ? `整列「${finding.columnName}」`
      : `第 ${finding.rowIndex + 1} 条记录「${finding.columnName}」`;
  if (finding.sourceAddress) return `${location} · ${finding.sourceAddress}`;
  if (finding.relatedSourceAddresses?.length) {
    const shown = finding.relatedSourceAddresses.slice(0, 3).join('、');
    const more = finding.relatedSourceAddresses.length > 3 ? '等' : '';
    return `${location} · 示例位置 ${shown}${more}`;
  }
  return location;
}

function displayValue(value: unknown): string {
  if (value === undefined) return '—';
  if (value === null) return '空值';
  if (value instanceof Date)
    return Number.isFinite(value.getTime()) ? value.toISOString() : '无效日期';
  return String(value);
}

function cleaningValue(value: SheetCellValue): string {
  return typeof value === 'string' ? JSON.stringify(value) : displayValue(value);
}

function checkBatchLimits(inputs: readonly BatchInput[]): void {
  const sources = inputs.map(({ source }) => source);
  if (sources.length) validateSources(sources);
  const rowCount = sources.reduce((sum, source) => sum + source.rows.length, 0);
  const columnCount = new Set(sources.flatMap((source) => source.headers)).size;
  validateSheetBatchExportSize(rowCount, columnCount);
}

function xlsxOutputSizeError(rowCount: number, columnCount: number): string {
  try {
    validateSheetBatchXlsxOutputSize(rowCount, columnCount);
    return '';
  } catch (cause) {
    return cause instanceof Error ? cause.message : '输出超过 XLSX 安全上限。';
  }
}

function requestDownload(fileName: string, url: string): void {
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = fileName;
  anchor.click();
}

function triggerDownload(fileName: string, content: string | Blob | ArrayBuffer): void {
  const type = fileName.toLowerCase().endsWith('.xlsx')
    ? 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    : 'text/csv;charset=utf-8';
  downloadFile(fileName, content instanceof Blob ? content : new Blob([content], { type }));
}

interface XlsxDownload {
  location: 'merge' | 'cleaning';
  fileName: string;
  file: Blob;
  url: string;
  cells: readonly XlsxLongTextCell[];
  compactedCount: number;
}

function XlsxDownloadReview({ fileName, file, url, cells, compactedCount }: XlsxDownload) {
  const notice = useRef<HTMLDivElement>(null);
  const picker = useRef<HTMLInputElement>(null);
  const attempt = useRef(0);
  const [result, setResult] = useState('');
  useLayoutEffect(() => {
    notice.current?.scrollIntoView({ block: 'nearest' });
    return () => {
      attempt.current++;
    };
  }, []);

  async function verify(selected: File) {
    const id = ++attempt.current;
    setResult('正在核对文件…');
    try {
      let same = selected.size === file.size;
      const chunk = 1024 * 1024;
      for (let offset = 0; same && offset < file.size; offset += chunk) {
        const [original, copy] = await Promise.all([
          file.slice(offset, offset + chunk).arrayBuffer(),
          selected.slice(offset, offset + chunk).arrayBuffer(),
        ]);
        if (id !== attempt.current) return;
        const bytes = new Uint8Array(copy);
        same =
          original.byteLength === bytes.length &&
          new Uint8Array(original).every((byte, i) => byte === bytes[i]);
      }
      setResult(
        same
          ? `「${selected.name}」与本次生成的文件完全一致。`
          : `「${selected.name}」与本次生成的文件不一致。请选择本次下载、未经另存的原件。`,
      );
    } catch {
      if (id === attempt.current) setResult('无法读取所选文件，请重新选择下载的原件。');
    }
  }

  return (
    <div
      ref={notice}
      className={cells.length ? 'sheet-download sheet-long-text' : 'sheet-download'}
    >
      <p className="sheet-batch-status" role="status">
        {fileName} 已交给浏览器下载。
        {cells.length > 0 && `预计有 ${cells.length} 个单元格超过行高上限，打印时可能显示不全。`}
        {compactedCount > 0 && `其中 ${compactedCount} 个已改用 9.5 磅，请在打印预览中核对末行。`}
      </p>
      {cells.length > 0 && <LongTextReview fileName={fileName} cells={cells} />}
      <div className="preview-buttons">
        <a href={url} download={fileName}>
          重新下载这份 XLSX
        </a>
        <button
          type="button"
          className="secondary-button"
          onClick={() => {
            attempt.current++;
            setResult('');
            picker.current?.click();
          }}
        >
          选择已下载的文件核对
        </button>
        <input
          hidden
          ref={picker}
          type="file"
          accept=".xlsx"
          aria-label="核对已下载的 XLSX 原件"
          onChange={(event) => {
            const selected = event.currentTarget.files?.[0];
            event.currentTarget.value = '';
            if (selected) void verify(selected);
          }}
        />
      </div>
      <p aria-live="polite">{result || '仅在本机核对原件，文件名可以不同。'}</p>
    </div>
  );
}

function LongTextReview({ fileName, cells }: Pick<XlsxDownload, 'fileName' | 'cells'>) {
  const [index, setIndex] = useState(0);
  const cell = cells[index]!;
  const leading = cell.text.length - cell.text.trimStart().length;
  const trailing = cell.text.length - cell.text.trimEnd().length;

  function downloadText() {
    const parts = ['\uFEFF', fileName, '\r\n'];
    for (const item of cells) parts.push(`\r\n【${item.address}】\r\n`, item.text, '\r\n');
    triggerDownload(
      fileName.replace(/\.xlsx$/iu, '-超长内容.txt'),
      new Blob(parts, { type: 'text/plain;charset=utf-8' }),
    );
  }

  return (
    <details>
      <summary>查看超长内容</summary>
      <p aria-live="polite">
        {cell.address} · 第 {index + 1} 个，共 {cells.length} 个
        {(leading > 0 || trailing > 0) && (
          <span className="sheet-edge-space">
            {leading === cell.text.length
              ? `全部为 ${leading} 个空白字符`
              : `开头有 ${leading} 个空白字符，末尾有 ${trailing} 个`}
          </span>
        )}
      </p>
      <pre key={cell.address} tabIndex={0} aria-label={`${cell.address} 完整内容`}>
        {cell.text}
      </pre>
      <div className="preview-buttons">
        {cells.length > 1 && (
          <>
            <button
              type="button"
              className="secondary-button"
              disabled={index === 0}
              onClick={() => setIndex(index - 1)}
            >
              上一个
            </button>
            <button
              type="button"
              className="secondary-button"
              disabled={index === cells.length - 1}
              onClick={() => setIndex(index + 1)}
            >
              下一个
            </button>
          </>
        )}
        <button type="button" className="secondary-button" onClick={downloadText}>
          下载全部超长内容 TXT
        </button>
      </div>
    </details>
  );
}

function recordNumber(source: SheetBatchSource, rowIndex: number): number {
  return source.provenance?.firstDataRow ? source.provenance.firstDataRow + rowIndex : rowIndex + 1;
}

const importSheetTools = async () => ({ default: (await import('./SheetTools')).SheetTools });

export function SheetBatchTool({
  busy,
  onClose,
  workflow,
}: {
  busy: boolean;
  onClose: () => void;
  workflow?: string;
}) {
  const inputRef = useRef<HTMLInputElement>(null);
  const [inputs, setInputs] = useState<BatchInput[]>([]);
  const [workbooks, setWorkbooks] = useState<XlsxWorkbookDraft[]>([]);
  const [loading, setLoading] = useState(false);
  const [a4Print, setA4Print] = useState<XlsxA4Print>(false);
  const [error, setError] = useState('');
  const [needsReconfirmation, setNeedsReconfirmation] = useState(false);
  const [status, updateStatus] = useState<string | XlsxDownload>('');
  const downloadRequest = useRef(0);
  function setStatus(next: string | XlsxDownload) {
    downloadRequest.current++;
    updateStatus(next);
  }
  const downloadUrl = typeof status === 'object' ? status.url : undefined;
  useLayoutEffect(() => {
    if (downloadUrl) return () => URL.revokeObjectURL(downloadUrl);
  }, [downloadUrl]);
  const [recordOptions, setRecordOptions] = useState<SheetBatchRecordOptions>({
    keyColumns: [],
    requiredColumns: [],
    trimWhitespace: true,
    ignoreCase: false,
    hasHeader: true,
  });
  const [selectedCleaningRules, setSelectedCleaningRules] = useState<SheetCleaningRule[]>([]);
  const [cleaningFields, setCleaningFields] = useState<SheetCleaningFields>({});
  useLayoutEffect(() => {
    setCleaningFields({});
  }, [inputs]);
  const [confirmedCleaning, setConfirmedCleaning] = useState<SheetCleaningPreview>();
  const [initialPresets] = useState(() => {
    try {
      return { presets: readSheetBatchPresets(localStorage), error: '' };
    } catch (cause) {
      return {
        presets: [] as readonly SheetBatchPreset[],
        error: cause instanceof Error ? cause.message : '无法读取本地方案。',
      };
    }
  });
  const [presets, setPresets] = useState<readonly SheetBatchPreset[]>(initialPresets.presets);
  const [selectedPresetId, setSelectedPresetId] = useState('');
  const [appliedPresetId, setAppliedPresetId] = useState<string>();
  const [presetName, setPresetName] = useState('');
  const [presetError, setPresetError] = useState(initialPresets.error);
  const [presetNotice, setPresetNotice] = useState('');

  const plan = useMemo(
    () => (inputs.length ? createSheetBatchPlan(inputs.map(({ source }) => source)) : undefined),
    [inputs],
  );
  const analysis = useMemo(
    () =>
      inputs.length ? analyzeSheetNormalization(inputs.map(({ source }) => source)) : undefined,
    [inputs],
  );
  const exportTable = useMemo(() => (plan ? createSheetBatchExportTable(plan) : undefined), [plan]);
  const unsafeCells = useMemo(
    () => (exportTable ? formulaLikeTextCells(exportTable.source) : 0),
    [exportTable],
  );
  const previewRows = plan?.rows.slice(0, 8) ?? [];
  const previewFindings = analysis?.findings.slice(0, 30) ?? [];
  const missingRecordColumns = useMemo(
    () =>
      plan
        ? findMissingSheetBatchRecordColumns(plan.columns, recordOptions)
        : { keyColumns: [], requiredColumns: [] },
    [plan, recordOptions],
  );
  const hasMissingRecordColumns =
    missingRecordColumns.keyColumns.length > 0 || missingRecordColumns.requiredColumns.length > 0;
  const missingRecordColumnLabels = [
    ...missingRecordColumns.keyColumns.map((column) => `判重列「${column}」`),
    ...missingRecordColumns.requiredColumns.map((column) => `必填列「${column}」`),
  ].join('、');
  const recordsReport = useMemo(() => {
    if (!plan || hasMissingRecordColumns) return undefined;
    const mappedOptions = mapSheetBatchRecordOptions(plan.columns, recordOptions);
    return mappedOptions.keyColumns.length || mappedOptions.requiredColumns.length
      ? analyzeSheetBatchRecords(plan, mappedOptions)
      : undefined;
  }, [plan, recordOptions, hasMissingRecordColumns]);
  const missingColumns = [
    ...new Set([...missingRecordColumns.keyColumns, ...missingRecordColumns.requiredColumns]),
  ];
  const cleaningPreview = useMemo(
    () => (plan ? previewSheetCleaning(plan, selectedCleaningRules, cleaningFields) : undefined),
    [plan, selectedCleaningRules, cleaningFields],
  );
  const cleaningExportSources = useMemo(() => {
    if (!plan || !exportTable || !cleaningPreview?.changes.length) return undefined;
    const rows = cleaningPreview.rows.map((values, index) => [
      ...values,
      ...exportTable.rows[index]!.slice(plan.columns.length),
    ]);
    const logRows = cleaningPreview.changes.map((change) => [
      change.sourceFile,
      change.sheetName,
      change.selectedRange,
      change.originalRecordNumber,
      change.columnName,
      change.oldValue,
      change.newValue,
      sheetCleaningRuleLabels[change.rule],
    ]);
    return {
      result: {
        sourceLabel: 'cleaned.csv',
        headers: exportTable.columns,
        rows,
        numberFormats: cleaningPreview.numberFormats,
      },
      log: {
        sourceLabel: 'cleaning-changes.csv',
        headers: [
          '来源文件',
          '来源工作表',
          '来源范围',
          '原始记录号',
          '列名',
          '原值',
          '新值',
          '规则',
        ],
        rows: logRows,
        numberFormats: cleaningPreview.changes.map((change) =>
          change.rule === 'normalize-amount'
            ? ([
                undefined,
                undefined,
                undefined,
                undefined,
                undefined,
                '#,##0.00',
                '#,##0.00',
              ] as const)
            : [],
        ),
      },
    };
  }, [plan, exportTable, cleaningPreview]);
  const cleaningUnsafeCells = useMemo(
    () =>
      cleaningExportSources
        ? formulaLikeTextCells(cleaningExportSources.result) +
          formulaLikeTextCells(cleaningExportSources.log)
        : 0,
    [cleaningExportSources],
  );
  const cleaningLogXlsxError = cleaningExportSources
    ? xlsxOutputSizeError(
        cleaningExportSources.log.rows.length,
        cleaningExportSources.log.headers.length,
      )
    : '';
  const nonWorkbookInputs = inputs.filter(({ kind }) => kind !== 'xlsx');
  const fileCount =
    nonWorkbookInputs.reduce((sum, input) => sum + (input.fileCount ?? 1), 0) + workbooks.length;
  const totalBytes =
    nonWorkbookInputs.reduce((sum, item) => sum + item.size, 0) +
    workbooks.reduce((sum, item) => sum + item.size, 0);

  // The XLSX module may still be loading when the user closes the tool or changes the batch.
  const activeBatch = useRef<typeof plan>(undefined);
  const activeCleaning = useRef<SheetCleaningPreview | undefined>(undefined);
  const activePrint = useRef(a4Print);
  useLayoutEffect(() => {
    activeBatch.current = busy || loading ? undefined : plan;
    activeCleaning.current = confirmedCleaning;
    activePrint.current = a4Print;
    return () => {
      activeBatch.current = undefined;
      activeCleaning.current = undefined;
    };
  }, [plan, confirmedCleaning, busy, loading, a4Print]);

  function clearConfirmedResult() {
    setConfirmedCleaning(undefined);
    setAppliedPresetId(undefined);
    setPresetNotice('');
    setNeedsReconfirmation(false);
    setStatus('');
  }

  function addInvoiceSource(source: SheetBatchSource, files: readonly File[]) {
    if (busy || loading) throw new TypeError('当前批次正在处理，请稍后重试。');
    if (fileCount + files.length > maximumFiles)
      throw new TypeError('所有来源合计最多 20 个文件，请减少来源后重试。');
    const size = files.reduce((sum, file) => sum + file.size, 0);
    if (totalBytes + size > maximumTotalBytes)
      throw new TypeError('所有来源文件合计不能超过 50 MB。');
    const sourceLabel = uniqueLabel(source.sourceLabel, inputs);
    const input: BatchInput = {
      id: crypto.randomUUID(),
      source: { ...source, sourceLabel, provenance: { sourceFile: sourceLabel } },
      size,
      fileCount: files.length,
      kind: 'invoice',
    };
    const next = [...inputs, input];
    checkBatchLimits(next);
    backupFiles([...files]);
    setInputs(next);
    setCleaningFields({});
    clearConfirmedResult();
  }

  function presetMappings(): SheetBatchPresetMapping[] {
    return workbooks.flatMap((workbook) =>
      workbook.selections.flatMap((selection) => {
        const preview = selection.preview;
        if (!preview || !selection.mappedHeaders.length) return [];
        return [
          {
            sourceFile: preview.provenance.sourceFile,
            sheetName: preview.provenance.sheetName,
            selectedRange: preview.provenance.selectedRange,
            sourceHeaders: [...preview.sourceHeaders],
            mappedHeaders: [...selection.mappedHeaders],
          },
        ];
      }),
    );
  }

  function saveCurrentPreset() {
    setPresetError('');
    setPresetNotice('');
    try {
      const settings: SheetBatchPresetSettings = {
        mappings: presetMappings(),
        recordOptions,
        cleaningRules: selectedCleaningRules,
      };
      const id = crypto.randomUUID();
      const next = saveSheetBatchPreset(localStorage, presetName, settings, id);
      setPresets(next);
      setSelectedPresetId(id);
      setPresetName('');
      setPresetNotice('已保存方案。方案只包含列映射和检查、清洗设置，不包含表格内容。');
    } catch (cause) {
      setPresetError(cause instanceof Error ? cause.message : '无法保存方案。');
    }
  }

  function applySelectedPreset() {
    const preset = presets.find(({ id }) => id === selectedPresetId);
    if (!preset || !plan) return;
    setPresetError('');
    setPresetNotice('');

    try {
      let matchedMappings = 0;
      let ambiguousMappings = 0;
      let nextInputs = [...inputs];
      const nextWorkbooks = workbooks.map((workbook) => ({
        ...workbook,
        selections: workbook.selections.map((selection) => {
          const preview = selection.preview;
          if (!preview) return selection;
          const matches = preset.mappings.filter(
            (mapping) =>
              mapping.sourceFile === preview.provenance.sourceFile &&
              mapping.sheetName === preview.provenance.sheetName &&
              mapping.selectedRange === preview.provenance.selectedRange &&
              mapping.sourceHeaders.length === preview.sourceHeaders.length &&
              mapping.sourceHeaders.every(
                (header, index) => header === preview.sourceHeaders[index],
              ),
          );
          if (matches.length !== 1) {
            if (matches.length > 1) ambiguousMappings += 1;
            return selection;
          }

          const mappedHeaders = [...matches[0]!.mappedHeaders];
          matchedMappings += 1;
          if (selection.inputId) {
            const currentInput = nextInputs.find(({ id }) => id === selection.inputId);
            if (currentInput) {
              const source = mapXlsxRangeColumns(
                { ...preview, sourceLabel: currentInput.source.sourceLabel },
                mappedHeaders,
              );
              nextInputs = nextInputs.map((input) =>
                input.id === currentInput.id ? { ...input, source } : input,
              );
            }
          }
          return { ...selection, mappedHeaders };
        }),
      }));

      checkBatchLimits(nextInputs);
      const appliedPreset: SheetBatchRecordOptions = {
        ...preset.recordOptions,
        keyColumns: [...preset.recordOptions.keyColumns],
        requiredColumns: [...preset.recordOptions.requiredColumns],
      };

      setInputs(nextInputs);
      setWorkbooks(nextWorkbooks);
      setRecordOptions(appliedPreset);
      setSelectedCleaningRules([...preset.cleaningRules]);
      setConfirmedCleaning(undefined);
      setAppliedPresetId(preset.id);
      const notes = [
        `已应用「${preset.name}」`,
        `匹配到 ${matchedMappings} 个工作表范围映射`,
        ambiguousMappings ? `${ambiguousMappings} 个重复来源映射未应用` : '',
      ].filter(Boolean);
      setPresetNotice(`${notes.join('。')}。请检查映射与预览后继续。`);
      setStatus('');
    } catch (cause) {
      setPresetError(cause instanceof Error ? cause.message : '无法应用方案。');
    }
  }

  function deleteSelectedPreset() {
    if (!selectedPresetId) return;
    setPresetError('');
    setPresetNotice('');
    try {
      const next = deleteSheetBatchPreset(localStorage, selectedPresetId);
      setPresets(next);
      setSelectedPresetId('');
      if (appliedPresetId === selectedPresetId) setAppliedPresetId(undefined);
      setPresetNotice('已删除所选方案。');
    } catch (cause) {
      setPresetError(cause instanceof Error ? cause.message : '无法删除方案。');
    }
  }

  async function downloadXlsxOutput(
    fileName: string,
    columns: readonly string[],
    rows: readonly (readonly SheetCellValue[])[],
    cleaning?: SheetCleaningPreview,
    numberFormats?: SheetNumberFormats,
  ) {
    setError('');
    setNeedsReconfirmation(false);
    setStatus('');
    const request = downloadRequest.current;
    const isCurrent = () =>
      request === downloadRequest.current &&
      !!plan &&
      activeBatch.current === plan &&
      activePrint.current === a4Print &&
      (!cleaning || activeCleaning.current === cleaning);
    try {
      const { prepareSheetBatchXlsx } = await import('../features/sheet-batch/xlsx');
      if (!isCurrent()) return;
      const { bytes, longTextCells, compactedCount } = prepareSheetBatchXlsx(columns, rows, {
        a4Print,
        numberFormats,
      });
      const file = new Blob([bytes], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const url = URL.createObjectURL(file);
      try {
        requestDownload(fileName, url);
        rememberFile(fileName, file);
      } catch (cause) {
        URL.revokeObjectURL(url);
        throw cause;
      }
      setStatus({
        location: cleaning ? 'cleaning' : 'merge',
        fileName,
        file,
        url,
        cells: longTextCells,
        compactedCount,
      });
    } catch (cause) {
      if (!isCurrent()) return;
      setError(cause instanceof Error ? `无法生成 XLSX：${cause.message}` : '无法生成 XLSX 文件。');
    }
  }

  async function addFiles(fileList: FileList | null) {
    if (!fileList?.length) return;
    const incoming = Array.from(fileList);
    let reading: File | undefined;
    setLoading(true);
    setError('');
    clearConfirmedResult();
    try {
      if (fileCount + incoming.length > maximumFiles)
        throw new TypeError(`一次最多处理 ${maximumFiles} 个文件。`);
      const unsupported = incoming.find((file) => !/\.(?:csv|tsv|xlsx)$/iu.test(file.name));
      if (unsupported)
        throw new TypeError(`不支持“${unsupported.name}”。请选择 CSV、TSV 或 XLSX 工作簿文件。`);
      const oversized = incoming.find((file) => file.size > maximumFileBytes);
      if (oversized) throw new TypeError(`“${oversized.name}”过大。单个文件不能超过 10 MB。`);
      if (totalBytes + incoming.reduce((sum, file) => sum + file.size, 0) > maximumTotalBytes)
        throw new TypeError('所有文件合计不能超过 50 MB。');

      backupFiles(incoming);
      const parsed: BatchInput[] = [];
      const addedWorkbooks: XlsxWorkbookDraft[] = [];
      let labels = [...inputs];
      for (const file of incoming) {
        reading = file;
        if (/\.xlsx$/iu.test(file.name)) {
          const { inspectXlsxWorkbook } = await import('../features/sheet-batch/xlsx');
          const worksheets = inspectXlsxWorkbook(await file.arrayBuffer(), file.name);
          if (!worksheets.length) throw new TypeError(`工作簿“${file.name}”没有工作表。`);
          const workbookId = crypto.randomUUID();
          const initialSheet = worksheets[0]!;
          addedWorkbooks.push({
            id: workbookId,
            file,
            size: file.size,
            worksheets,
            selections: [
              {
                id: crypto.randomUUID(),
                sheetName: initialSheet.name,
                range: initialSheet.usedRange,
                mappedHeaders: [],
              },
            ],
          });
          continue;
        }

        const label = uniqueLabel(file.name, labels);
        const source = {
          ...parseDelimitedFile(await file.arrayBuffer(), file.name),
          sourceLabel: label,
        };
        const input: BatchInput = {
          id: crypto.randomUUID(),
          source,
          size: file.size,
          kind: 'csv',
        };
        parsed.push(input);
        labels = [...labels, input];
      }

      reading = undefined;
      const next = [...inputs, ...parsed];
      checkBatchLimits(next);
      setInputs(next);
      setWorkbooks((current) => [...current, ...addedWorkbooks]);
      if (parsed.length || addedWorkbooks.length) {
        setAppliedPresetId(undefined);
        setPresetNotice('');
      }
      const notice = [`本次收到 ${incoming.length} 个文件。`];
      if (parsed.length) notice.push(`已加入 ${parsed.length} 个 CSV／TSV 文件。`);
      if (addedWorkbooks.length)
        notice.push(
          `已读取 ${addedWorkbooks.length} 个工作簿。请选择工作表和范围、检查列映射，再加入批次。`,
        );
      if (incoming.length > 1) notice.push(incoming.map((file) => file.name).join('、'));
      setStatus(notice.join(''));
    } catch (reason) {
      const message =
        reason instanceof DuplicateHeaderError
          ? reason.userMessage
          : reason instanceof Error
            ? reason.message
            : '文件读取失败，请检查文件格式后重试。';
      const file = reading && !message.includes(reading.name) ? `“${reading.name}”读取失败。` : '';
      const outcome =
        incoming.length === 1
          ? '本次未导入文件。'
          : `本次选择的 ${incoming.length} 个文件均未导入。`;
      setError(`${file}${message}${outcome}`);
      setNeedsReconfirmation(!!confirmedCleaning);
    } finally {
      setLoading(false);
      if (inputRef.current) inputRef.current.value = '';
    }
  }

  function updateSelection(
    workbookId: string,
    selectionId: string,
    update: (selection: XlsxSelectionDraft) => XlsxSelectionDraft,
  ) {
    const currentWorkbook = workbooks.find((workbook) => workbook.id === workbookId);
    const currentSelection = currentWorkbook?.selections.find(({ id }) => id === selectionId);
    if (currentSelection?.inputId) {
      setInputs((current) => current.filter(({ id }) => id !== currentSelection.inputId));
    }
    clearConfirmedResult();
    setWorkbooks((current) =>
      current.map((workbook) =>
        workbook.id !== workbookId
          ? workbook
          : {
              ...workbook,
              selections: workbook.selections.map((selection) =>
                selection.id === selectionId ? update(selection) : selection,
              ),
            },
      ),
    );
  }

  function editSelection(
    workbookId: string,
    selectionId: string,
    changes: Partial<Pick<XlsxSelectionDraft, 'sheetName' | 'range' | 'mappedHeaders'>>,
    clearRangePreview: boolean,
  ) {
    updateSelection(workbookId, selectionId, (selection) => ({
      ...selection,
      ...changes,
      inputId: undefined,
      error: undefined,
      ...(clearRangePreview ? { preview: undefined, mappedHeaders: [] } : {}),
    }));
  }

  async function loadSelectionRange(workbook: XlsxWorkbookDraft, selection: XlsxSelectionDraft) {
    updateSelection(workbook.id, selection.id, (current) => ({
      ...current,
      loading: true,
      error: undefined,
      inputId: undefined,
      preview: undefined,
      mappedHeaders: [],
    }));
    try {
      const { readXlsxRange } = await import('../features/sheet-batch/xlsx');
      const preview = readXlsxRange(
        await workbook.file.arrayBuffer(),
        workbook.file.name,
        selection.sheetName,
        selection.range,
      );
      setWorkbooks((current) =>
        current.map((item) =>
          item.id !== workbook.id
            ? item
            : {
                ...item,
                selections: item.selections.map((entry) =>
                  entry.id !== selection.id
                    ? entry
                    : {
                        ...entry,
                        preview,
                        mappedHeaders: [...preview.sourceHeaders],
                        loading: false,
                        error: undefined,
                      },
                ),
              },
        ),
      );
    } catch (reason) {
      const message = reason instanceof Error ? reason.message : '无法读取所选工作表范围。';
      setWorkbooks((current) =>
        current.map((item) =>
          item.id !== workbook.id
            ? item
            : {
                ...item,
                selections: item.selections.map((entry) =>
                  entry.id === selection.id ? { ...entry, loading: false, error: message } : entry,
                ),
              },
        ),
      );
    }
  }

  function addSelectionToBatch(workbook: XlsxWorkbookDraft, selection: XlsxSelectionDraft) {
    if (!selection.preview) return;
    try {
      const sourceLabel = uniqueLabel(selection.preview.sourceLabel, inputs, selection.inputId);
      const source = mapXlsxRangeColumns(
        { ...selection.preview, sourceLabel },
        selection.mappedHeaders,
      );
      const input: BatchInput = {
        id: selection.inputId ?? crypto.randomUUID(),
        source,
        size: workbook.size,
        kind: 'xlsx',
        workbookId: workbook.id,
        selectionId: selection.id,
      };
      const next = [...inputs.filter(({ id }) => id !== selection.inputId), input];
      checkBatchLimits(next);
      setInputs(next);
      setWorkbooks((current) =>
        current.map((item) =>
          item.id !== workbook.id
            ? item
            : {
                ...item,
                selections: item.selections.map((entry) =>
                  entry.id === selection.id
                    ? { ...entry, inputId: input.id, error: undefined }
                    : entry,
                ),
              },
        ),
      );
      setError('');
      setStatus('所选工作表范围已加入批次。');
      setConfirmedCleaning(undefined);
      setAppliedPresetId(undefined);
      setPresetNotice('');
    } catch (reason) {
      const message = reason instanceof Error ? reason.message : '无法加入所选工作表范围。';
      setWorkbooks((current) =>
        current.map((item) =>
          item.id !== workbook.id
            ? item
            : {
                ...item,
                selections: item.selections.map((entry) =>
                  entry.id === selection.id ? { ...entry, error: message } : entry,
                ),
              },
        ),
      );
    }
  }

  function addAnotherRange(workbook: XlsxWorkbookDraft) {
    const sheet = workbook.worksheets[0];
    if (!sheet) return;
    setWorkbooks((current) =>
      current.map((item) =>
        item.id !== workbook.id
          ? item
          : {
              ...item,
              selections: [
                ...item.selections,
                {
                  id: crypto.randomUUID(),
                  sheetName: sheet.name,
                  range: sheet.usedRange,
                  mappedHeaders: [],
                },
              ],
            },
      ),
    );
    setAppliedPresetId(undefined);
    setPresetNotice('');
  }

  function removeWorkbook(workbookId: string) {
    setWorkbooks((current) => current.filter(({ id }) => id !== workbookId));
    setInputs((current) => current.filter(({ workbookId: id }) => id !== workbookId));
    clearConfirmedResult();
  }

  function removeBatchInput(input: BatchInput) {
    setInputs((current) => current.filter(({ id }) => id !== input.id));
    if (input.kind === 'xlsx' && input.workbookId && input.selectionId) {
      setWorkbooks((current) =>
        current.map((workbook) =>
          workbook.id !== input.workbookId
            ? workbook
            : {
                ...workbook,
                selections: workbook.selections.map((selection) =>
                  selection.id === input.selectionId
                    ? { ...selection, inputId: undefined }
                    : selection,
                ),
              },
        ),
      );
    }
    clearConfirmedResult();
  }

  function downloadMerged() {
    if (!exportTable || busy || loading) return;
    void downloadXlsxOutput(
      '合并结果.xlsx',
      exportTable.columns,
      exportTable.rows,
      undefined,
      exportTable.numberFormats,
    );
  }

  function downloadMergedCsv() {
    if (!exportTable || unsafeCells > 0 || busy || loading) return;
    triggerDownload('合并结果.csv', serializeSheetBatchCsv(exportTable.columns, exportTable.rows));
    setStatus('已交给浏览器下载，请在下载列表中核对文件名和内容。');
  }

  function toggleCleaningRule(rule: SheetCleaningRule, checked: boolean) {
    setSelectedCleaningRules((current) =>
      checked
        ? current.includes(rule)
          ? current
          : [...current, rule]
        : current.filter((candidate) => candidate !== rule),
    );
    clearConfirmedResult();
  }

  function toggleRecordColumn(key: 'keyColumns' | 'requiredColumns', column: string) {
    setRecordOptions((current) => ({
      ...current,
      [key]: current[key].includes(column)
        ? current[key].filter((candidate) => candidate !== column)
        : [...current[key], column],
    }));
    setAppliedPresetId(undefined);
    setPresetNotice('');
  }

  function discardMissingColumns() {
    const missing = new Set(missingColumns);
    setRecordOptions((current) => ({
      ...current,
      keyColumns: current.keyColumns.filter((column) => !missing.has(column)),
      requiredColumns: current.requiredColumns.filter((column) => !missing.has(column)),
    }));
  }

  function cancelCleaning() {
    setSelectedCleaningRules([]);
    setCleaningFields({});
    setConfirmedCleaning(undefined);
    setAppliedPresetId(undefined);
    setPresetNotice('');
    setNeedsReconfirmation(false);
    setStatus(
      confirmedCleaning
        ? '已清除清洗预览和下载选项。已下载的文件不受影响。'
        : '已取消清洗。本次未生成清洗文件。',
    );
  }

  function confirmCleaning() {
    if (!cleaningPreview || !cleaningPreview.changes.length) return;
    setConfirmedCleaning(cleaningPreview);
    setNeedsReconfirmation(false);
    setStatus('已确认规则。清洗结果和逐项变更记录可分别下载为新文件。');
  }

  function downloadCleaningResult() {
    if (!plan || !confirmedCleaning || cleaningUnsafeCells > 0 || busy || loading) return;
    triggerDownload('批量清洗结果.csv', serializeSheetCleaningCsv(plan, confirmedCleaning));
    setStatus('已交给浏览器下载，请在下载列表中核对文件名和内容。');
  }

  function downloadCleaningLog() {
    if (!confirmedCleaning || cleaningUnsafeCells > 0 || busy || loading) return;
    triggerDownload('批量清洗变更记录.csv', serializeSheetCleaningChangeLog(confirmedCleaning));
    setStatus('已交给浏览器下载，请在下载列表中核对文件名和内容。');
  }

  function downloadCleaningResultXlsx() {
    if (!cleaningExportSources || !confirmedCleaning || busy || loading) return;
    void downloadXlsxOutput(
      '批量清洗结果.xlsx',
      cleaningExportSources.result.headers,
      cleaningExportSources.result.rows,
      confirmedCleaning,
      cleaningExportSources.result.numberFormats,
    );
  }

  function downloadCleaningLogXlsx() {
    if (!cleaningExportSources || !confirmedCleaning || cleaningLogXlsxError || busy || loading)
      return;
    void downloadXlsxOutput(
      '批量清洗变更记录.xlsx',
      cleaningExportSources.log.headers,
      cleaningExportSources.log.rows,
      confirmedCleaning,
      cleaningExportSources.log.numberFormats,
    );
  }

  return (
    <section className="sheet-batch-tool" aria-label="表格批量合并与检查">
      <div className="sheet-batch-heading">
        <span className="assistant-symbol">
          <FileSpreadsheet size={18} />
        </span>
        <div>
          <h2>批量合并与数据检查</h2>
          <p>导入多个文件，按映射后的列名对齐，预览来源和结果后下载。</p>
        </div>
        <button type="button" className="icon-button" aria-label="关闭批量工具" onClick={onClose}>
          <X size={18} />
        </button>
      </div>

      <p className="sheet-batch-note">
        支持 CSV、TSV 与 XLSX，最多 {maximumFiles} 个文件、每个 10 MB、合计 50 MB。XLSX
        输出保留数字、布尔、日期及文本类型；公式只保留表达式文本，不会计算。CSV
        不保存单元格类型；合并结果、清洗结果和变更记录若需保留前导零、日期类型或单元格内换行，建议下载
        XLSX。Excel 旧版文本导入向导可能将 CSV 字段内换行拆成多行并造成错列。CSV
        输出遇到公式风险文字时会暂停。所有清洗均在确认后生成独立文件，不修改原文件或当前工作簿。
      </p>
      <input
        ref={inputRef}
        className="visually-hidden-input"
        type="file"
        accept=".csv,.tsv,.xlsx,text/csv,text/tab-separated-values,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        multiple
        aria-label="选择 CSV、TSV 或 XLSX 文件"
        disabled={busy || loading || fileCount >= maximumFiles}
        onChange={(event) => void addFiles(event.currentTarget.files)}
      />
      <InvoiceImportTool
        busy={busy || loading}
        remainingFiles={maximumFiles - fileCount}
        remainingBytes={maximumTotalBytes - totalBytes}
        onAddSource={addInvoiceSource}
      />
      {plan && (
        <div className="sheet-batch-note">
          <label>
            <input
              type="checkbox"
              checked={!!a4Print}
              disabled={busy || loading}
              onChange={(event) => {
                setA4Print(event.currentTarget.checked);
                setStatus('');
              }}
            />
            XLSX 使用 A4 打印排版
          </label>
          {a4Print && (
            <>
              <p>
                合并、清洗和变更记录均会重复打印表头。宽表自动横向排版，特别宽的表会分多页打印。请在打印预览中核对分页。
              </p>
              <label>
                <input
                  type="checkbox"
                  checked={a4Print === 'compact'}
                  disabled={busy || loading}
                  onChange={(event) => {
                    setA4Print(event.currentTarget.checked ? 'compact' : true);
                    setStatus('');
                  }}
                />
                固定行高列宽，紧凑打印长文本
              </label>
              {a4Print === 'compact' && (
                <p>
                  使用窄页边距。预计超过行高上限且缩小后能放下的文字改用 9.5 磅，其余保留 12
                  磅。含缩小文字的宽表可能分更多页。
                </p>
              )}
            </>
          )}
        </div>
      )}
      <div className="preview-buttons">
        <button
          type="button"
          className="primary-button"
          disabled={busy || loading || fileCount >= maximumFiles}
          onClick={() => inputRef.current?.click()}
        >
          {loading ? '正在读取…' : '选择 CSV／TSV／XLSX 文件'}
        </button>
        {plan && (
          <>
            <button
              type="button"
              className="secondary-button"
              disabled={busy || loading}
              onClick={downloadMerged}
            >
              <Download size={16} />
              下载合并结果 XLSX
            </button>
            <button
              type="button"
              className="secondary-button"
              disabled={busy || loading || unsafeCells > 0}
              title={unsafeCells ? '公式风险文字可能被表格软件执行，CSV 下载已暂停。' : undefined}
              onClick={downloadMergedCsv}
            >
              <Download size={16} /> 下载合并结果 CSV
            </button>
          </>
        )}
      </div>

      {error && (
        <p className="sheet-batch-error" role="alert">
          {error}
          {needsReconfirmation && '清洗需要重新确认。'}
        </p>
      )}
      {typeof status === 'object' && status.location === 'merge' && (
        <XlsxDownloadReview key={status.url} {...status} />
      )}
      {typeof status === 'string' && status && (
        <p className="sheet-batch-status" role="status">
          {status}
        </p>
      )}

      <RetryablePanel
        load={importSheetTools}
        loadingLabel="正在加载表格工具…"
        focusOnMount={false}
        focusSelector=".sheet-tools > summary"
        panelProps={{
          busy: busy || loading,
          plan,
          sources: inputs.map((item) => item.source),
          layouts: inputs.map((input) => {
            if (input.kind === 'csv')
              return { fileId: input.id, sourceHeaders: input.source.headers };
            const workbook = workbooks.find(({ id }) => id === input.workbookId);
            const selection = workbook?.selections.find(({ inputId }) => inputId === input.id);
            return {
              fileId: input.workbookId!,
              sourceHeaders: selection?.preview?.sourceHeaders ?? [],
              usedRange: workbook?.worksheets.find(({ name }) => name === selection?.sheetName)
                ?.usedRange,
            };
          }),
          workflow,
        }}
      />
      <section className="sheet-batch-presets" aria-label="表格处理方案">
        <h3>处理方案</h3>
        <p>方案保存在此浏览器中，只包含列映射、检查选项和清洗规则。</p>
        <div className="sheet-batch-preset-controls">
          <label>
            已保存方案
            <select
              value={selectedPresetId}
              disabled={busy || loading}
              onChange={(event) => setSelectedPresetId(event.currentTarget.value)}
            >
              <option value="">选择方案</option>
              {presets.map((preset) => (
                <option key={preset.id} value={preset.id}>
                  {preset.name}
                </option>
              ))}
            </select>
          </label>
          <label>
            方案名称
            <input
              type="text"
              value={presetName}
              maxLength={maximumSheetBatchPresetNameLength}
              disabled={busy || loading}
              onChange={(event) => setPresetName(event.currentTarget.value)}
            />
          </label>
        </div>
        <div className="preview-buttons">
          <button
            type="button"
            className="secondary-button"
            disabled={busy || loading || !selectedPresetId || !plan}
            onClick={applySelectedPreset}
          >
            应用方案
          </button>
          <button
            type="button"
            className="secondary-button"
            disabled={busy || loading || !plan}
            onClick={saveCurrentPreset}
          >
            保存当前方案
          </button>
          <button
            type="button"
            className="secondary-button"
            disabled={busy || loading || !selectedPresetId}
            onClick={deleteSelectedPreset}
          >
            删除所选方案
          </button>
        </div>
        {appliedPresetId && (
          <p className="sheet-batch-preset-applied">
            当前已应用：{presets.find(({ id }) => id === appliedPresetId)?.name ?? '已删除方案'}
          </p>
        )}
        {presetError && (
          <p className="sheet-batch-error" role="alert">
            {presetError}
          </p>
        )}
        {presetNotice && (
          <p className="sheet-batch-status" role="status">
            {presetNotice}
          </p>
        )}
      </section>

      {!!workbooks.length && (
        <section className="sheet-batch-sources" aria-label="XLSX 工作簿范围选择">
          {workbooks.map((workbook) => (
            <article key={workbook.id}>
              <p>
                <strong>{workbook.file.name}</strong> · {workbook.worksheets.length} 个工作表
                <button
                  type="button"
                  className="icon-button"
                  aria-label={`移除工作簿 ${workbook.file.name}`}
                  disabled={busy || loading}
                  onClick={() => removeWorkbook(workbook.id)}
                >
                  <Trash2 size={16} />
                </button>
              </p>
              {workbook.selections.map((selection, selectionIndex) => (
                <fieldset key={selection.id} disabled={busy || loading || selection.loading}>
                  <legend>
                    范围 {selectionIndex + 1}
                    {selection.inputId ? ' · 已加入批次' : ''}
                  </legend>
                  <label className="form-field">
                    工作表
                    <select
                      value={selection.sheetName}
                      onChange={(event) =>
                        editSelection(
                          workbook.id,
                          selection.id,
                          {
                            sheetName: event.currentTarget.value,
                            range:
                              workbook.worksheets.find(
                                ({ name }) => name === event.currentTarget.value,
                              )?.usedRange ?? '',
                          },
                          true,
                        )
                      }
                    >
                      {workbook.worksheets.map((sheet) => (
                        <option key={sheet.name} value={sheet.name}>
                          {sheet.name}
                          {sheet.usedRange ? ` · ${sheet.usedRange}` : ' · 空工作表'}
                        </option>
                      ))}
                    </select>
                  </label>
                  <label className="form-field">
                    范围（含首行表头）
                    <input
                      type="text"
                      value={selection.range}
                      placeholder="A1:F20"
                      onChange={(event) =>
                        editSelection(
                          workbook.id,
                          selection.id,
                          { range: event.currentTarget.value },
                          true,
                        )
                      }
                    />
                  </label>
                  <button
                    type="button"
                    className="secondary-button"
                    disabled={!selection.range.trim()}
                    onClick={() => void loadSelectionRange(workbook, selection)}
                  >
                    {selection.loading ? '正在读取范围…' : '读取所选范围'}
                  </button>
                  {selection.error && (
                    <p className="sheet-batch-error" role="alert">
                      {selection.error}
                    </p>
                  )}
                  {selection.preview && (
                    <>
                      <p>
                        {selection.preview.provenance.sheetName}!
                        {selection.preview.provenance.selectedRange} ·{' '}
                        {selection.preview.rows.length.toLocaleString()} 条数据记录 ·{' '}
                        {selection.preview.sourceHeaders.length} 列
                      </p>
                      <p>将来源列映射到输出列，同名的输出列会跨范围合并。</p>
                      <div className="sheet-batch-column-mapping">
                        {selection.preview.sourceHeaders.map((header, headerIndex) => (
                          <label key={headerIndex} className="form-field">
                            <span>{`${headerIndex + 1}. ${header || '未命名'}`}</span>
                            <input
                              type="text"
                              value={selection.mappedHeaders[headerIndex] ?? ''}
                              aria-label={`将第 ${headerIndex + 1} 列“${header || '未命名'}”映射到输出列`}
                              onChange={(event) => {
                                const mappedHeaders = [...selection.mappedHeaders];
                                mappedHeaders[headerIndex] = event.currentTarget.value;
                                editSelection(workbook.id, selection.id, { mappedHeaders }, false);
                              }}
                            />
                          </label>
                        ))}
                      </div>
                      <button
                        type="button"
                        className="secondary-button"
                        onClick={() => addSelectionToBatch(workbook, selection)}
                      >
                        {selection.inputId ? '更新批次映射' : '加入批次'}
                      </button>
                    </>
                  )}
                </fieldset>
              ))}
              <button
                type="button"
                className="secondary-button"
                disabled={busy || loading}
                onClick={() => addAnotherRange(workbook)}
              >
                添加另一个工作表范围
              </button>
            </article>
          ))}
        </section>
      )}

      {!!inputs.length && (
        <ul className="sheet-batch-files" aria-label="已加入批次的数据范围">
          {inputs.map((input) => (
            <li key={input.id}>
              <span>
                {input.source.sourceLabel} · {input.source.rows.length.toLocaleString()} 行 ·{' '}
                {input.size < 1024 ? `${input.size} 字节` : `${(input.size / 1024).toFixed(0)} KB`}
              </span>
              <button
                type="button"
                className="icon-button"
                aria-label={`移除 ${input.source.sourceLabel}`}
                disabled={busy || loading}
                onClick={() => removeBatchInput(input)}
              >
                <Trash2 size={16} />
              </button>
            </li>
          ))}
        </ul>
      )}

      {inputs.length >= 2 && (
        <SheetReconcileTool
          key={inputs.map(({ id }) => id).join(',')}
          sources={inputs.map(({ source }) => source)}
          busy={busy || loading}
        />
      )}

      {plan && (
        <BankRulesTool
          key={'bank-' + inputs.map(({ id }) => id).join(',')}
          plan={plan}
          busy={busy || loading}
        />
      )}

      {plan && analysis && exportTable && (
        <>
          <div className="sheet-batch-summary" role="status">
            <strong>
              {plan.rowCountSummary.sourceCount} 个来源范围 ·{' '}
              {plan.rowCountSummary.plannedRowCount.toLocaleString()} 行 · {plan.columns.length} 列
            </strong>
            <span>
              {analysis.findingCount.toLocaleString()} 条数据异常候选，仅供核对；没有自动清洗。
            </span>
            {unsafeCells > 0 && (
              <span>
                发现 {unsafeCells} 个公式风险单元格，CSV 下载已暂停；XLSX 输出保留文本类型。
              </span>
            )}
          </div>

          <div className="sheet-batch-sources">
            {plan.sources.map((source) => (
              <p key={source.sourceLabel}>
                <strong>{source.sourceLabel}</strong>：{source.rowCount.toLocaleString()} 行
                {source.missingColumns.length > 0 && `；缺少列 ${source.missingColumns.join('、')}`}
                {source.extraColumns.length > 0 && `；新增列 ${source.extraColumns.join('、')}`}
              </p>
            ))}
          </div>

          <div
            className="sheet-batch-table-wrap"
            role="region"
            aria-label="合并结果前八行预览"
            tabIndex={0}
          >
            <table>
              <thead>
                <tr>
                  {plan.columns.map((column) => (
                    <th key={column}>{column}</th>
                  ))}
                  {exportTable.columns.slice(plan.columns.length).map((column) => (
                    <th key={`provenance-${column}`}>{column}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {previewRows.map((row) => {
                  const source = inputs.find(
                    (item) => item.source.sourceLabel === row.sourceLabel,
                  )?.source;
                  return (
                    <tr key={`${row.sourceLabel}-${row.originalRowIndex}`}>
                      {row.values.map((value, columnIndex) => (
                        <td key={columnIndex}>{displayValue(value)}</td>
                      ))}
                      <td className="sheet-batch-provenance">
                        {row.provenance?.sourceFile ?? row.sourceLabel}
                      </td>
                      <td className="sheet-batch-provenance">{row.provenance?.sheetName ?? ''}</td>
                      <td className="sheet-batch-provenance">
                        {row.provenance?.selectedRange ?? ''}
                      </td>
                      <td className="sheet-batch-provenance">
                        {source
                          ? recordNumber(source, row.originalRowIndex)
                          : row.originalRowIndex + 1}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
          <p className="sheet-batch-provenance-note">
            预览显示前 8 条记录；来源字段使用不冲突的列名。CSV／TSV 记录号按逻辑记录计数；XLSX
            记录号为原工作表行号，范围首行是表头。
          </p>

          <section className="sheet-batch-findings" aria-label="数据异常候选">
            <h3>数据检查候选（前 30 条）</h3>
            {!analysis.findingCount ? (
              <p>当前检查规则没有发现候选异常。</p>
            ) : (
              <ul>
                {previewFindings.map((finding, index) => (
                  <li
                    key={`${finding.sourceLabel}-${finding.columnName}-${finding.rowIndex}-${finding.kind}-${index}`}
                  >
                    <strong>
                      {finding.sourceLabel} · {findingLocation(finding)}
                    </strong>
                    <span>{finding.suggestion}</span>
                  </li>
                ))}
              </ul>
            )}
            {analysis.findingCount > previewFindings.length && (
              <p>
                共 {analysis.findingCount.toLocaleString()} 条，当前仅显示前{' '}
                {previewFindings.length} 条。
              </p>
            )}
          </section>

          <section className="sheet-batch-findings" aria-label="重复与漏填检查">
            <h3>重复与漏填检查</h3>
            <p>
              只检查合并后的业务列；来源追踪字段不参与判重或必填检查。结果只读，不会修改或删除原始数据。
              请按结果中的来源文件、工作表和原始行号到原表核对；原文件已移动或不可用时，请重新选择文件。
            </p>
            {hasMissingRecordColumns && (
              <p className="sheet-batch-error" role="alert">
                当前批次缺少已选的{missingRecordColumnLabels}。记录检查已暂停。
                请恢复包含这些列的来源，或取消缺失选择后重新选择当前批次的检查列。
              </p>
            )}
            <fieldset>
              <legend>判重列（可组合为复合键）</legend>
              {plan.columns.map((column, columnIndex) => (
                <label key={`key-${columnIndex}`}>
                  <input
                    type="checkbox"
                    checked={recordOptions.keyColumns.includes(column)}
                    disabled={busy || loading}
                    onChange={() => toggleRecordColumn('keyColumns', column)}
                  />
                  {column}
                </label>
              ))}
              {missingRecordColumns.keyColumns.map((column) => (
                <label key={`missing-key-${column}`}>
                  <input
                    type="checkbox"
                    checked
                    disabled={busy || loading}
                    onChange={() => toggleRecordColumn('keyColumns', column)}
                  />
                  {column}（已选，当前批次缺失）
                </label>
              ))}
            </fieldset>
            <fieldset>
              <legend>必填列</legend>
              {plan.columns.map((column, columnIndex) => (
                <label key={`required-${columnIndex}`}>
                  <input
                    type="checkbox"
                    checked={recordOptions.requiredColumns.includes(column)}
                    disabled={busy || loading}
                    onChange={() => toggleRecordColumn('requiredColumns', column)}
                  />
                  {column}
                </label>
              ))}
              {missingRecordColumns.requiredColumns.map((column) => (
                <label key={`missing-required-${column}`}>
                  <input
                    type="checkbox"
                    checked
                    disabled={busy || loading}
                    onChange={() => toggleRecordColumn('requiredColumns', column)}
                  />
                  {column}（已选，当前批次缺失）
                </label>
              ))}
            </fieldset>
            <div>
              <label>
                <input
                  type="checkbox"
                  checked={recordOptions.hasHeader}
                  disabled={busy || loading}
                  onChange={(event) => {
                    const checked = event.currentTarget.checked;
                    setRecordOptions((current) => ({ ...current, hasHeader: checked }));
                    setAppliedPresetId(undefined);
                    setPresetNotice('');
                  }}
                />
                合并结果的列名行作为表头（不参与检查）
              </label>
              <label>
                <input
                  type="checkbox"
                  checked={recordOptions.trimWhitespace}
                  disabled={busy || loading}
                  onChange={(event) => {
                    const checked = event.currentTarget.checked;
                    setRecordOptions((current) => ({ ...current, trimWhitespace: checked }));
                    setAppliedPresetId(undefined);
                    setPresetNotice('');
                  }}
                />
                判重时忽略文本首尾空格
              </label>
              <label>
                <input
                  type="checkbox"
                  checked={recordOptions.ignoreCase}
                  disabled={busy || loading}
                  onChange={(event) => {
                    const checked = event.currentTarget.checked;
                    setRecordOptions((current) => ({ ...current, ignoreCase: checked }));
                    setAppliedPresetId(undefined);
                    setPresetNotice('');
                  }}
                />
                判重时忽略英文大小写
              </label>
            </div>
            {missingColumns.length > 0 ? (
              <>
                <button
                  type="button"
                  className="secondary-button"
                  disabled={busy || loading}
                  onClick={discardMissingColumns}
                >
                  取消选择缺失的列
                </button>
              </>
            ) : !recordsReport ? (
              <p>选择至少一个判重列或必填列后，即可查看检查结果。</p>
            ) : (
              <>
                <p>{recordsReport.message}</p>
                {recordsReport.findings.length > 0 && (
                  <ul>
                    {recordsReport.findings.slice(0, 30).map((finding) => (
                      <li key={finding.id}>
                        <strong>{finding.label}</strong>
                        <span>{finding.sourceLocation}</span>
                        {finding.firstSourceLocation && (
                          <span>首次出现于 {finding.firstSourceLocation}</span>
                        )}
                        <span>{finding.description}</span>
                      </li>
                    ))}
                  </ul>
                )}
                {recordsReport.returnedFindingCount > 30 && (
                  <p>
                    列表显示前 30 条；检查器最多返回 {recordsReport.displayLimit}{' '}
                    条详细结果，完整数量见上方汇总。
                  </p>
                )}
              </>
            )}
          </section>

          <section className="sheet-batch-findings" aria-label="选择清洗规则">
            <h3>清洗规则与预览</h3>
            {(['trim-text-whitespace', 'blank-text-to-empty'] as const).map((rule) => (
              <label key={rule}>
                <input
                  type="checkbox"
                  checked={selectedCleaningRules.includes(rule)}
                  disabled={busy || loading}
                  onChange={(event) => toggleCleaningRule(rule, event.currentTarget.checked)}
                />
                {sheetCleaningRuleLabels[rule]}
              </label>
            ))}
            <fieldset disabled={busy || loading}>
              <legend>逐列指定金额、日期或编号</legend>
              <p>
                只转换明确选择的列。编号文本保留原字样；长数字和前导零不会被猜作金额，Excel
                日期序列号不会被猜作日期。列类型每批次重新选择，不保存到旧清洗方案。
              </p>
              {plan.columns.map((column) => (
                <label key={column}>
                  {column}
                  <select
                    aria-label={column + ' 清洗字段类型'}
                    value={cleaningFields[column] ?? ''}
                    onChange={(event) => {
                      const value = event.currentTarget.value as SheetCleaningFieldType | '';
                      setCleaningFields((current) => ({
                        ...current,
                        [column]: value || undefined,
                      }));
                      clearConfirmedResult();
                    }}
                  >
                    <option value="">不转换类型</option>
                    <option value="amount">金额 → 数值</option>
                    <option value="date">日期 → 年-月-日文本</option>
                    <option value="identifier">编号 → 文本</option>
                  </select>
                </label>
              ))}
            </fieldset>
            {cleaningPreview && (
              <>
                {selectedCleaningRules.length === 0 &&
                !Object.values(cleaningFields).some(Boolean) ? (
                  <p>尚未选择清洗规则。</p>
                ) : (
                  <p>
                    预览 {cleaningPreview.changes.length.toLocaleString()}{' '}
                    项变化；原始输入保持不变。
                  </p>
                )}
                {cleaningPreview.issues.length > 0 && (
                  <>
                    <p role="alert">
                      {cleaningPreview.issues.length} 项无法安全转换，已保留原值。请核对以下前 30
                      项。
                    </p>
                    <ul>
                      {cleaningPreview.issues.slice(0, 30).map((issue, index) => (
                        <li key={index}>
                          <strong>
                            {issue.sourceLabel} · 原记录 {issue.originalRecordNumber} ·{' '}
                            {issue.columnName}
                          </strong>
                          <span>{issue.message}</span>
                        </li>
                      ))}
                    </ul>
                  </>
                )}
                {cleaningPreview.changes.length > 0 && (
                  <ul>
                    {cleaningPreview.changes.slice(0, 30).map((change, index) => (
                      <li
                        key={`${change.sourceFile}-${change.originalRecordNumber}-${change.columnName}-${index}`}
                      >
                        <strong>
                          {change.sourceFile}
                          {change.sheetName ? ` · ${change.sheetName}!${change.selectedRange}` : ''}
                          {' · '}
                          {change.sheetName ? '原始工作表行' : '原始逻辑记录'}{' '}
                          {change.originalRecordNumber} · {change.columnName}
                        </strong>
                        <span>
                          <code>
                            {cleaningValue(change.oldValue)} → {cleaningValue(change.newValue)}
                          </code>{' '}
                          · {sheetCleaningRuleLabels[change.rule]}
                        </span>
                      </li>
                    ))}
                  </ul>
                )}
                {cleaningPreview.changes.length > 30 && (
                  <p>
                    仅显示前 30 项。
                    {!cleaningLogXlsxError
                      ? '确认后可下载完整的 XLSX 变更记录。'
                      : cleaningUnsafeCells === 0
                        ? '确认后可下载完整的 CSV 变更记录。'
                        : '请减少批次后再下载完整变更记录。'}
                  </p>
                )}
                {cleaningUnsafeCells > 0 && (
                  <p role="alert">
                    清洗结果或变更记录含公式风险文字，CSV 下载已暂停；XLSX 输出保留文本类型。
                  </p>
                )}
                {cleaningPreview.changes.length === 0 && <p>所选规则当前没有产生变化。</p>}
                {cleaningLogXlsxError && (
                  <p role="alert">
                    变更记录 XLSX 暂停下载：{cleaningLogXlsxError}
                    请减少批次后再试。
                  </p>
                )}
                <div className="preview-buttons">
                  {!confirmedCleaning ? (
                    <button
                      type="button"
                      className="primary-button"
                      disabled={busy || loading || cleaningPreview.changes.length === 0}
                      onClick={confirmCleaning}
                    >
                      确认清洗并生成下载
                    </button>
                  ) : (
                    <>
                      <button
                        type="button"
                        className="secondary-button"
                        disabled={busy || loading || !cleaningExportSources}
                        onClick={downloadCleaningResultXlsx}
                      >
                        <Download size={16} /> 下载清洗结果 XLSX
                      </button>
                      <button
                        type="button"
                        className="secondary-button"
                        disabled={
                          busy || loading || cleaningUnsafeCells > 0 || !cleaningExportSources
                        }
                        onClick={downloadCleaningResult}
                      >
                        <Download size={16} /> 下载清洗结果 CSV
                      </button>
                      <button
                        type="button"
                        className="secondary-button"
                        disabled={
                          busy || loading || !cleaningExportSources || !!cleaningLogXlsxError
                        }
                        onClick={downloadCleaningLogXlsx}
                      >
                        <Download size={16} /> 下载变更记录 XLSX
                      </button>
                      <button
                        type="button"
                        className="secondary-button"
                        disabled={
                          busy || loading || cleaningUnsafeCells > 0 || !cleaningExportSources
                        }
                        onClick={downloadCleaningLog}
                      >
                        <Download size={16} /> 下载变更记录 CSV
                      </button>
                    </>
                  )}
                  <button
                    type="button"
                    className="secondary-button"
                    disabled={busy || loading}
                    onClick={cancelCleaning}
                  >
                    取消清洗
                  </button>
                </div>
                {typeof status === 'object' && status.location === 'cleaning' && (
                  <XlsxDownloadReview key={status.url} {...status} />
                )}
              </>
            )}
          </section>
        </>
      )}
    </section>
  );
}
