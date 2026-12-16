import { lazy, Suspense, useMemo, useRef, useState } from 'react';
import { Download, FileSpreadsheet, Trash2, X } from 'lucide-react';
import { analyzeSheetNormalization } from '../features/sheet-batch/analyze';
import {
  previewSheetCleaning,
  serializeSheetCleaningChangeLog,
  serializeSheetCleaningCsv,
  sheetCleaningRuleLabels,
  type SheetCleaningPreview,
  type SheetCleaningRule,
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
} from '../features/sheet-batch/types';
import type { XlsxRangePreview, XlsxWorksheetInfo } from '../features/sheet-batch/xlsx';
import { mapXlsxRangeColumns } from '../features/sheet-batch/xlsx-mapping';
import { validateSources } from '../features/sheet-batch/validate';
import { SheetReconcileTool } from './SheetReconcileTool';
import { backupFiles, downloadFile } from '../services/local-files';

interface BatchInput {
  id: string;
  source: SheetBatchSource;
  size: number;
  kind: 'csv' | 'xlsx';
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

function triggerDownload(fileName: string, content: string | ArrayBuffer): void {
  const type = fileName.toLowerCase().endsWith('.xlsx')
    ? 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    : 'text/csv;charset=utf-8';
  downloadFile(fileName, new Blob([content], { type }));
}

function recordNumber(source: SheetBatchSource, rowIndex: number): number {
  return source.provenance?.firstDataRow ? source.provenance.firstDataRow + rowIndex : rowIndex + 1;
}

const SheetTools = lazy(async () => ({ default: (await import('./SheetTools')).SheetTools }));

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
  const [error, setError] = useState('');
  const [status, setStatus] = useState('');
  const [recordOptions, setRecordOptions] = useState<SheetBatchRecordOptions>({
    keyColumns: [],
    requiredColumns: [],
    trimWhitespace: true,
    ignoreCase: false,
    hasHeader: true,
  });
  const [selectedCleaningRules, setSelectedCleaningRules] = useState<SheetCleaningRule[]>([]);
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
  const unsafeCells = exportTable ? formulaLikeTextCells(exportTable.source) : 0;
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
  const cleaningPreview = useMemo(
    () => (plan ? previewSheetCleaning(plan, selectedCleaningRules) : undefined),
    [plan, selectedCleaningRules],
  );
  const cleaningCsv = useMemo(
    () => (plan && cleaningPreview ? serializeSheetCleaningCsv(plan, cleaningPreview) : undefined),
    [plan, cleaningPreview],
  );
  const cleaningLogCsv = useMemo(
    () => (cleaningPreview ? serializeSheetCleaningChangeLog(cleaningPreview) : undefined),
    [cleaningPreview],
  );
  const cleaningExportSources = useMemo(() => {
    if (!plan || !exportTable || !cleaningPreview) return undefined;
    const provenanceWidth = exportTable.columns.length - plan.columns.length;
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
      },
      provenanceWidth,
    };
  }, [plan, exportTable, cleaningPreview]);
  const cleaningUnsafeCells = cleaningExportSources
    ? formulaLikeTextCells(cleaningExportSources.result) +
      formulaLikeTextCells(cleaningExportSources.log)
    : 0;
  const cleaningLogXlsxError = cleaningExportSources
    ? xlsxOutputSizeError(
        cleaningExportSources.log.rows.length,
        cleaningExportSources.log.headers.length,
      )
    : '';
  const csvCount = inputs.filter(({ kind }) => kind === 'csv').length;
  const fileCount = csvCount + workbooks.length;
  const totalBytes =
    inputs.filter(({ kind }) => kind === 'csv').reduce((sum, item) => sum + item.size, 0) +
    workbooks.reduce((sum, item) => sum + item.size, 0);

  function clearConfirmedResult() {
    setConfirmedCleaning(undefined);
    setAppliedPresetId(undefined);
    setPresetNotice('');
    setStatus('');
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
  ) {
    setError('');
    try {
      const { serializeSheetBatchXlsx } = await import('../features/sheet-batch/xlsx');
      triggerDownload(fileName, serializeSheetBatchXlsx(columns, rows));
      setStatus('已交给浏览器下载，请在下载列表中核对文件名和内容。');
    } catch (cause) {
      setError(cause instanceof Error ? `无法生成 XLSX：${cause.message}` : '无法生成 XLSX 文件。');
    }
  }

  async function addFiles(fileList: FileList | null) {
    if (!fileList?.length) return;
    setLoading(true);
    setError('');
    setStatus('');
    setConfirmedCleaning(undefined);
    try {
      const incoming = Array.from(fileList);
      if (fileCount + incoming.length > maximumFiles)
        throw new TypeError(`一次最多处理 ${maximumFiles} 个文件。`);
      if (incoming.some((file) => !/\.(?:csv|tsv|xlsx)$/iu.test(file.name)))
        throw new TypeError('请选择 CSV、TSV 或 XLSX 工作簿文件。');
      if (incoming.some((file) => file.size > maximumFileBytes))
        throw new TypeError('单个文件不能超过 10 MB。');
      if (totalBytes + incoming.reduce((sum, file) => sum + file.size, 0) > maximumTotalBytes)
        throw new TypeError('所有文件合计不能超过 50 MB。');

      backupFiles(incoming);
      const parsed: BatchInput[] = [];
      const addedWorkbooks: XlsxWorkbookDraft[] = [];
      let labels = [...inputs];
      for (const file of incoming) {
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

      const next = [...inputs, ...parsed];
      checkBatchLimits(next);
      setInputs(next);
      setWorkbooks((current) => [...current, ...addedWorkbooks]);
      if (parsed.length || addedWorkbooks.length) {
        setAppliedPresetId(undefined);
        setPresetNotice('');
      }
      if (incoming.some((file) => /\.xlsx$/iu.test(file.name))) {
        setStatus('工作簿已读取。请选择工作表和范围、检查列映射，再加入批次。');
      }
    } catch (reason) {
      setError(reason instanceof Error ? reason.message : '文件读取失败，请检查文件格式后重试。');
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
    }));
    setInputs((current) => current.filter(({ id }) => id !== selection.inputId));
    clearConfirmedResult();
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
    void downloadXlsxOutput('合并结果.xlsx', exportTable.columns, exportTable.rows);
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
    setConfirmedCleaning(undefined);
    setAppliedPresetId(undefined);
    setPresetNotice('');
    setStatus('');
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

  function cancelCleaning() {
    setSelectedCleaningRules([]);
    setConfirmedCleaning(undefined);
    setAppliedPresetId(undefined);
    setPresetNotice('');
    setStatus('已取消清洗；没有生成清洗文件。');
  }

  function confirmCleaning() {
    if (!cleaningPreview || !cleaningPreview.changes.length) return;
    setConfirmedCleaning(cleaningPreview);
    setStatus('已确认规则。清洗结果和逐项变更记录可分别下载为新文件。');
  }

  function downloadCleaningResult() {
    if (!plan || !confirmedCleaning || cleaningUnsafeCells > 0 || busy || loading) return;
    triggerDownload('批量清洗结果.csv', serializeSheetCleaningCsv(plan, confirmedCleaning));
  }

  function downloadCleaningLog() {
    if (!confirmedCleaning || cleaningUnsafeCells > 0 || busy || loading) return;
    triggerDownload('批量清洗变更记录.csv', serializeSheetCleaningChangeLog(confirmedCleaning));
  }

  function downloadCleaningResultXlsx() {
    if (!cleaningExportSources || !confirmedCleaning || busy || loading) return;
    void downloadXlsxOutput(
      '批量清洗结果.xlsx',
      cleaningExportSources.result.headers,
      cleaningExportSources.result.rows,
    );
  }

  function downloadCleaningLogXlsx() {
    if (!cleaningExportSources || !confirmedCleaning || cleaningLogXlsxError || busy || loading)
      return;
    void downloadXlsxOutput(
      '批量清洗变更记录.xlsx',
      cleaningExportSources.log.headers,
      cleaningExportSources.log.rows,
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
        </p>
      )}
      {status && (
        <p className="sheet-batch-status" role="status">
          {status}
        </p>
      )}

      <Suspense fallback={<p>正在加载表格工具…</p>}>
        <SheetTools
          busy={busy || loading}
          plan={plan}
          sources={inputs.map((item) => item.source)}
          layouts={inputs.map((input) => {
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
          })}
          workflow={workflow}
        />
      </Suspense>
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
                  <label>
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
                  <label>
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
                      <div className="sheet-batch-column-mapping">
                        {selection.preview.sourceHeaders.map((header, headerIndex) => (
                          <label key={headerIndex}>
                            {`来源列：${header || `第 ${headerIndex + 1} 列`}`}
                            <input
                              type="text"
                              value={selection.mappedHeaders[headerIndex] ?? ''}
                              aria-label={`映射 ${header || `第 ${headerIndex + 1} 列`} 到输出列`}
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
                {(input.size / 1024).toFixed(0)} KB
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
            {!recordsReport ? (
              <p>选择至少一个判重列或必填列后，即可查看检查结果。</p>
            ) : (
              <>
                <p>{recordsReport.message}</p>
                {recordsReport.findings.length > 0 && (
                  <ul>
                    {recordsReport.findings.slice(0, 30).map((finding) => (
                      <li key={finding.id}>
                        <strong>{finding.label}</strong>
                        <span>
                          {finding.sourceLocation} · {finding.description}
                        </span>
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
            {(Object.keys(sheetCleaningRuleLabels) as SheetCleaningRule[]).map((rule) => (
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
            {cleaningPreview && (
              <>
                {selectedCleaningRules.length === 0 ? (
                  <p>尚未选择清洗规则。</p>
                ) : (
                  <p>
                    预览 {cleaningPreview.changes.length.toLocaleString()}{' '}
                    项变化；原始输入保持不变。
                  </p>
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
                          {' · '}第 {change.originalRecordNumber} 行 · {change.columnName}
                        </strong>
                        <span>
                          {displayValue(change.oldValue)} → {displayValue(change.newValue)} ·{' '}
                          {sheetCleaningRuleLabels[change.rule]}
                        </span>
                      </li>
                    ))}
                  </ul>
                )}
                {cleaningPreview.changes.length > 30 && (
                  <p>仅显示前 30 项；确认后变更记录 CSV 包含全部变化。</p>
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
                    请减少批次；无公式风险时仍可下载完整 CSV 记录。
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
                        disabled={busy || loading || cleaningUnsafeCells > 0 || !cleaningCsv}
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
                        disabled={busy || loading || cleaningUnsafeCells > 0 || !cleaningLogCsv}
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
              </>
            )}
          </section>
        </>
      )}
    </section>
  );
}
