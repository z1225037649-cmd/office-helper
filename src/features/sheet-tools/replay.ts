import { createSheetBatchPlan } from '../sheet-batch/consolidate';
import { parseDelimitedFile } from '../sheet-batch/delimited';
import { validateSheetBatchExportSize } from '../sheet-batch/limits';
import type { SheetBatchSource } from '../sheet-batch/types';
import { mapXlsxRangeColumns } from '../sheet-batch/xlsx-mapping';
import { cleaningLabels } from './fields';
import { compareRosters, type RosterSettings } from './roster';
import { previewWorkflow, type WorkflowSettings } from './workflow';

export interface InputLayout {
  fileId: string;
  sourceHeaders: readonly string[];
  usedRange?: string;
}

interface RangeRule {
  sheet: string;
  range: string;
  original: readonly string[];
  mapped: readonly string[];
  previous: boolean;
  order?: number;
}

type Operation =
  | { kind: 'workflow'; settings: WorkflowSettings }
  | { kind: 'roster'; settings: Omit<RosterSettings, 'previous'> };

export interface SavedBatch {
  name: string;
  groups: RangeRule[][];
  operation: Operation;
}

export const batchLibraryKey = 'office-helper.batch-library.v1';

export function batchTemplate(
  name: string,
  sources: readonly SheetBatchSource[],
  layouts: readonly InputLayout[],
  settings: WorkflowSettings | RosterSettings,
): SavedBatch {
  if (!name.trim()) throw new TypeError('请填写流程名称。');
  const byFile = new Map<string, RangeRule[]>();
  const roster = 'previous' in settings;
  sources.forEach(({ sourceLabel, headers, provenance }, index) => {
    const layout = layouts[index];
    if (!layout?.fileId || layout.sourceHeaders.length !== headers.length)
      throw new TypeError('请重新读取工作表范围并加入批次。');
    const group = byFile.get(layout.fileId) ?? [];
    byFile.set(layout.fileId, group);
    const range = provenance?.selectedRange ?? '';
    // A full-sheet selection follows the new extent. A manually cropped table stays cropped.
    group.push({
      sheet: provenance?.sheetName ?? '',
      range: layout.usedRange === range ? '' : range,
      original: [...layout.sourceHeaders],
      mapped: [...headers],
      previous: roster && settings.previous === sourceLabel,
      order: index,
    });
  });
  let operation: Operation;
  if (roster) {
    const { currentKey, previousKey, department } = settings;
    operation = { kind: 'roster', settings: { currentKey, previousKey, department } };
  } else {
    const { key, required, clean, rule, group, measure, includeText } = settings;
    operation = {
      kind: 'workflow',
      settings: { key, required, clean, rule, group, measure, includeText },
    };
  }
  const groups = [...byFile.values()];
  // Interleaved ranges need their original order for first-occurrence checks. Otherwise,
  // adjacent department files with identical layouts share a multi-file picker.
  const rules = groups.flat();
  if (rules.every((rule, index) => rule.order === index)) {
    for (const rule of rules) delete rule.order;
  }
  const template = {
    name: name.trim(),
    operation,
    groups: groups.filter(
      (group, index) => JSON.stringify(group) !== JSON.stringify(groups[index - 1]),
    ),
  };
  if (!validBatch(template)) throw new TypeError('请核对工作表范围、列映射和流程字段。');
  return template;
}

function validColumns(value: unknown): value is string[] {
  return (
    Array.isArray(value) &&
    value.length > 0 &&
    value.every((name) => typeof name === 'string' && name.trim())
  );
}

function validRule(rule: RangeRule) {
  if (
    typeof rule?.sheet !== 'string' ||
    typeof rule.range !== 'string' ||
    typeof rule.previous !== 'boolean' ||
    !validColumns(rule.original) ||
    !validColumns(rule.mapped) ||
    rule.original.length !== rule.mapped.length ||
    new Set(rule.mapped).size !== rule.mapped.length
  )
    return false;
  if (!rule.sheet)
    return !rule.range && rule.original.every((name, index) => name === rule.mapped[index]);
  return (
    (!rule.range || /^[A-Z]{1,3}[1-9]\d{0,6}:[A-Z]{1,3}[1-9]\d{0,6}$/u.test(rule.range)) &&
    rule.mapped.every((name) => name === name.trim())
  );
}

function validBatch(item: SavedBatch): boolean {
  if (
    typeof item?.name !== 'string' ||
    !item.name.trim() ||
    !item.operation?.settings ||
    !Array.isArray(item.groups) ||
    !item.groups.length ||
    !item.groups.every(
      (group) =>
        Array.isArray(group) &&
        group.length > 0 &&
        group.every(validRule) &&
        (group.length === 1 || group.every((rule) => rule.sheet)),
    )
  )
    return false;
  const rules = item.groups.flat();
  if (rules.some((rule) => rule.order !== undefined)) {
    const order = new Set(rules.map((rule) => rule.order));
    if (!rules.every((_, index) => order.has(index))) return false;
  }
  const previous = rules.filter((rule) => rule.previous);
  if (item.operation.kind === 'roster') {
    const { currentKey, previousKey, department } = item.operation.settings;
    return (
      previous.length === 1 &&
      rules.length > 1 &&
      currentKey !== department &&
      rules.every((rule) =>
        rule.previous
          ? rule.mapped.includes(previousKey)
          : rule.mapped.includes(currentKey) && rule.mapped.includes(department),
      )
    );
  }
  if (item.operation.kind !== 'workflow' || previous.length) return false;
  const { key, required, clean, rule, group, measure, includeText } = item.operation.settings;
  const columns = new Set(rules.flatMap((entry) => entry.mapped));
  return (
    typeof rule === 'string' &&
    Object.hasOwn(cleaningLabels, rule) &&
    typeof includeText === 'boolean' &&
    [key, required, clean, group].every((field) => columns.has(field)) &&
    (measure === '' || columns.has(measure))
  );
}

export function readBatches(storage: Pick<Storage, 'getItem'>): SavedBatch[] {
  let items: SavedBatch[];
  try {
    items = JSON.parse(storage.getItem(batchLibraryKey) ?? '[]');
  } catch {
    throw new TypeError('本机保存的表格流程无法读取，请检查浏览器存储。');
  }
  if (
    !Array.isArray(items) ||
    !items.every(validBatch) ||
    new Set(items.map((item) => item.name)).size !== items.length
  )
    throw new TypeError('本机保存的表格流程无法读取，请检查流程名称、字段和列映射。');
  return items;
}

function checkHeaders(actual: readonly string[], rule: RangeRule, label: string) {
  if (JSON.stringify(actual) !== JSON.stringify(rule.original))
    throw new TypeError(`“${label}”的表头或列顺序已变化，请重新核对列映射。`);
}

export async function replayBatch(template: SavedBatch, picked: readonly File[][]) {
  if (!validBatch(template)) throw new TypeError('本机保存的表格流程无法读取，请重新核对。');
  if (picked.length !== template.groups.length) throw new TypeError('请为每组选择新文件。');
  const files = picked.flat();
  if (
    files.length > 20 ||
    files.some((file) => file.size > 10 * 1024 * 1024) ||
    files.reduce((sum, file) => sum + file.size, 0) > 50 * 1024 * 1024
  )
    throw new TypeError('最多选择 20 个文件，单份不超过 10 MB，合计不超过 50 MB。');
  const ordered: { source: SheetBatchSource; order: number }[] = [];
  const labels = new Set<string>();
  const columns = new Set<string>();
  let rows = 0;
  let previous = '';
  function add(source: SheetBatchSource, rule: RangeRule) {
    if (labels.has(source.sourceLabel))
      throw new TypeError(`来源“${source.sourceLabel}”重复，请核对所选文件和工作表范围。`);
    labels.add(source.sourceLabel);
    if (rule.previous) {
      previous = source.sourceLabel;
    }
    source.headers.forEach((header) => columns.add(header));
    rows += source.rows.length;
    validateSheetBatchExportSize(rows, columns.size);
    ordered.push({ source, order: rule.order ?? ordered.length });
  }
  for (const [index, group] of template.groups.entries()) {
    const inputs = picked[index];
    if (!inputs?.length) throw new TypeError('请为每组选择新文件。');
    if (inputs.length > 1 && group.some((rule) => rule.previous))
      throw new TypeError('请选择一份上期名单。');
    for (const file of inputs) {
      const bytes = await file.arrayBuffer();
      if (!group[0]!.sheet) {
        if (!/\.(csv|tsv)$/iu.test(file.name)) throw new TypeError('此组需要 CSV 或 TSV 文件。');
        const source = parseDelimitedFile(bytes, file.name);
        checkHeaders(source.headers, group[0]!, file.name);
        add(source, group[0]!);
        continue;
      }
      if (!/\.xlsx$/iu.test(file.name)) throw new TypeError('此组需要 XLSX 工作簿。');
      const { inspectXlsxWorkbook, readXlsxRange } = await import('../sheet-batch/xlsx');
      const sheets = inspectXlsxWorkbook(bytes, file.name);
      for (const rule of group) {
        const sheet = sheets.find(({ name }) => name === rule.sheet);
        if (!sheet?.usedRange) throw new TypeError(`“${file.name}”缺少有效工作表“${rule.sheet}”。`);
        const preview = readXlsxRange(bytes, file.name, sheet.name, rule.range || sheet.usedRange);
        checkHeaders(preview.sourceHeaders, rule, preview.sourceLabel);
        add(mapXlsxRangeColumns(preview, rule.mapped), rule);
      }
    }
  }
  const plan = createSheetBatchPlan(
    ordered.sort((a, b) => a.order - b.order).map(({ source }) => source),
  );
  const { operation } = template;
  return operation.kind === 'workflow'
    ? previewWorkflow(plan, operation.settings)
    : compareRosters(plan, { ...operation.settings, previous });
}
