import { validateSheetBatchXlsxOutputSize } from '../sheet-batch/limits';
import type { SheetBatchPlan, SheetBatchSource } from '../sheet-batch/types';
import { prepareFieldCleaning, cleaningLabels, type CleaningRule } from './fields';
import { summarize } from './statistics';
import { blank, distinctColumns, fieldIndex, result, valueKey } from './tables';

export interface WorkflowSettings {
  key: string;
  required: string;
  clean: string;
  rule: CleaningRule;
  group: string;
  measure: string;
  includeText: boolean;
}

export function sheetWorkflowKind(request: string) {
  if (request.length > 500) return;
  if (parseSheetWorkflow(request)) return 'workflow';
  const text = request.normalize('NFKC').replace(/[\s,。;、！!]/gu, '');
  const merge =
    /^(?:请)?(?:帮我)?(?:先)?(?:把|将)?(?:这?(?:\d+|[一二三四五六七八九十两]+|各|多)个?部门(?:交来|提交|报送)?的?)?(?:表格|名单|表)?(?:汇总|合并)(?:起来|表格|名单)?/u.exec(
      text,
    );
  if (!merge) return;
  const compare =
    /^(?:找出重复(?:的)?人员|检查重复人员|查重)(?:然后|再)?(?:跟|和|与)(?:上个月|上月|上期)的?名单(?:进行)?(?:比对|对比|核对)/u.exec(
      text.slice(merge[0].length),
    );
  if (!compare) return;
  const ending = text.slice(merge[0].length + compare[0].length);
  if (
    /^(?:把|将)?(?:列出|找出)?新增(?:和|与|及)减少的?人员(?:单独)?(?:列出来|列出)?(?:最后|再)?按部门统计人数(?:并导出)?$/u.test(
      ending,
    )
  )
    return 'roster';
}

/** Recognize one complete, ordered request. Column hints still require an explicit preview. */
export function parseSheetWorkflow(request: string) {
  const text = request.replace(/\s+|->|→|[，,。；;、（）：:()]/gu, '');
  if (
    request.length > 500 ||
    /不要|禁止|取消|删除|去重|覆盖|写回|跳过|不必|不需要|(?:^|再|并|后|请|清洗|汇总)别|不做/u.test(
      text,
    )
  )
    return undefined;
  const merge =
    /^(?:请)?(?:帮我)?(?:先)?(?:把|将)?(?:这些|多张|多个)?(?:工作表|表格|表|文件)?合并(?:这些|多张|多个)?(?:工作表|表格|表|文件)?/u.exec(
      text,
    );
  if (!merge) return undefined;
  const check =
    /^(?:后|然后|再)?(?:检查|核对|查重)(?:查重|重复)?(?:和|与|及)?(?:查漏|漏填)?(?:再|然后|接着)?清洗/u.exec(
      text.slice(merge[0].length),
    );
  if (!check) return undefined;
  const body = text.slice(merge[0].length + check[0].length);
  const summary =
    /^([\p{L}\d_%-]{0,64}?)(?:后|然后|再|接着)?(?:按([\p{L}\d_%-]{1,64}?))?(?:分类)?汇总/u.exec(
      body,
    );
  if (!summary) return undefined;
  const ending =
    /^([\p{L}\d_%-]{0,64}?)(?:并|再|后|最后|然后|并且)?导出(?:为)?(?:独立)?(?:xlsx|表格|结果|文件)?$/iu.exec(
      body.slice(summary[0].length),
    );
  if (!ending) return undefined;
  const [, clean = '', group = ''] = summary;
  const measure = ending[1] ?? '';
  if (
    [clean, group, measure].some((name) =>
      /清洗|合并|检查|导出|查重|汇总|漏填|然后|再按/u.test(name),
    )
  )
    return undefined;
  return { clean, group, measure };
}

export function initialWorkflowSettings(
  request: string,
  columns: readonly string[],
): WorkflowSettings {
  const hints = parseSheetWorkflow(request);
  const field = (hint?: string) => (hint && columns.includes(hint) ? hint : '');
  const clean = field(hints?.clean);
  let rule: CleaningRule = 'trim';
  if (clean.includes('金额')) rule = 'amount';
  else if (clean.includes('手机')) rule = 'mobile';
  else if (clean.includes('日期')) rule = 'date';
  return {
    key: '',
    required: '',
    clean,
    group: field(hints?.group),
    measure: field(hints?.measure),
    rule,
    includeText: false,
  };
}

function validate(plan: SheetBatchPlan, settings: WorkflowSettings) {
  if (
    !settings ||
    typeof settings.rule !== 'string' ||
    !Object.hasOwn(cleaningLabels, settings.rule) ||
    typeof settings.includeText !== 'boolean'
  ) {
    throw new TypeError('流程规则无效，请重新选择。');
  }
  const { key, required, clean, group, measure } = settings;
  for (const name of [key, required, clean, group]) fieldIndex(plan.columns, name);
  if (measure !== '') fieldIndex(plan.columns, measure);
}

function schema(plan: SheetBatchPlan, sources: readonly SheetBatchSource[]) {
  // The mapping and selected worksheet range are configuration. Never persist data records.
  const origins = new Map(
    plan.rows.map(({ sourceLabel, provenance }) => [sourceLabel, provenance]),
  );
  const inputs = new Map(sources.map((source) => [source.sourceLabel, source]));
  return JSON.stringify([
    plan.columns,
    plan.sources.map(({ sourceLabel, missingColumns }) => {
      const source = inputs.get(sourceLabel);
      const origin = source?.provenance ?? origins.get(sourceLabel);
      return [
        source?.headers ?? plan.columns.filter((name) => !missingColumns.includes(name)),
        origin?.sheetName,
        origin?.selectedRange,
        origin?.firstDataRow,
      ];
    }),
  ]);
}

export const workflowStorageKey = 'office-helper.sheet-workflow.v1';

export function serializeWorkflow(
  plan: SheetBatchPlan,
  sources: readonly SheetBatchSource[],
  settings: WorkflowSettings,
) {
  validate(plan, settings);
  const { key, required, clean, rule, group, measure, includeText } = settings;
  return JSON.stringify({
    schema: schema(plan, sources),
    settings: { key, required, clean, rule, group, measure, includeText },
  });
}

export function restoreWorkflow(
  plan: SheetBatchPlan,
  sources: readonly SheetBatchSource[],
  saved: string | null,
): WorkflowSettings {
  if (!saved) throw new TypeError('还没有保存过流程参数，请先选择字段并预览。');
  let stored: { schema: string; settings: WorkflowSettings };
  try {
    stored = JSON.parse(saved);
  } catch {
    throw new TypeError('保存的流程数据无法读取，请重新设置。');
  }
  if (stored?.schema !== schema(plan, sources))
    throw new TypeError('数据范围或表头已变化，请重新选择流程字段。');
  validate(plan, stored.settings);
  return stored.settings;
}

export function previewWorkflow(plan: SheetBatchPlan, settings: WorkflowSettings) {
  validate(plan, settings);
  const { key, required, clean, rule, group, measure, includeText } = settings;
  const keyIndex = fieldIndex(plan.columns, key);
  const requiredIndex = fieldIndex(plan.columns, required);
  const cleanIndex = fieldIndex(plan.columns, clean);
  const extra = [`查重 · ${key}`, `漏填 · ${required}`];
  if (measure) extra.push(`计入数值 · ${measure}`, '占总数值（%）');
  validateSheetBatchXlsxOutputSize(plan.rows.length, plan.columns.length + 6 + extra.length);

  // The ordinary checker returns at most 200 findings. Annotate every source row here so
  // repeated or missing values beyond its display window also reach the exported workbook.
  const first = new Map<string, number>();
  let duplicates = 0;
  let missing = 0;
  let skipped = 0;
  const checks = plan.rows.map(({ values }, index) => {
    const value = values[keyIndex];
    const id = valueKey(value);
    const previous = first.get(id);
    let status = '首次出现';
    if (blank(value)) {
      skipped++;
      status = '空白，跳过判重';
    } else if (previous !== undefined) {
      duplicates++;
      status = `与合并后第 ${previous + 1} 条重复`;
    } else first.set(id, index);
    const empty = blank(values[requiredIndex]);
    if (empty) missing++;
    return [status, empty ? '漏填' : '已填'];
  });

  const cleaning = prepareFieldCleaning(plan, clean, rule);
  const detail = cleaning.sheet;
  const countingAmounts = clean === measure && rule === 'amount';
  const cleanedPlan = {
    ...plan,
    rows: plan.rows.map((row, index) => {
      const values = [...row.values];
      values[cleanIndex] =
        countingAmounts && cleaning.invalid.has(index) ? undefined : detail.rows[index]![0];
      return { ...row, values };
    }),
  };
  const stats = summarize(cleanedPlan, group, measure, includeText || countingAmounts);
  const [summary, numbers] = stats.sheets;
  const rows = detail.rows.map((row, index) => [
    ...checks[index]!,
    ...(measure ? numbers!.rows[index]!.slice(0, 2) : []),
    ...row,
  ]);
  const columns = [...distinctColumns(detail.columns, extra), ...detail.columns];
  const report = `合并 ${plan.sources.length} 个来源，共 ${plan.rows.length} 行。重复 ${duplicates} 行，跳过空键 ${skipped} 行，漏填 ${missing} 行。${cleaning.summary}按“${group}”汇总，保留重复行。${stats.summary}`;
  return result(report, [summary!, { name: '合并检查及清洗明细', columns, rows }]);
}
