import { useEffect, useRef, useState } from 'react';
import { backupFiles, downloadFile } from '../services/local-files';
import { Copy, Download } from 'lucide-react';
import type { SheetBatchPlan, SheetBatchSource } from '../features/sheet-batch/types';
import { drawGroupChart, type GroupChart } from '../features/sheet-tools/chart';
import { correctContact } from '../features/sheet-tools/contacts';
import {
  checkField,
  checkLabels,
  cleanField,
  cleaningLabels,
  editFields,
  operationLabels,
  type CheckRule,
  type CleaningRule,
  type FieldOperation,
} from '../features/sheet-tools/fields';
import { generateFormula } from '../features/sheet-tools/formulas';
import { compareRosters, type RosterSettings } from '../features/sheet-tools/roster';
import {
  batchLibraryKey,
  batchTemplate,
  readBatches,
  replayBatch,
  type InputLayout,
  type SavedBatch,
} from '../features/sheet-tools/replay';
import { chartPoints, summarize, type ChartKind } from '../features/sheet-tools/statistics';
import {
  display,
  matchColumns,
  splitSheets,
  type ToolResult,
  type ToolTable,
} from '../features/sheet-tools/tables';
import type { InspectionBook } from '../features/sheet-tools/workbooks';
import {
  initialWorkflowSettings,
  sheetWorkflowKind,
  previewWorkflow,
  restoreWorkflow,
  serializeWorkflow,
  workflowStorageKey,
  type WorkflowSettings,
} from '../features/sheet-tools/workflow';
import './sheet-tools.css';

const tasks = {
  workflow: '合并、查重漏填、清洗并汇总导出',
  roster: '合并名单、查重、比对上期并统计部门人数',
  match: '跨表匹配补列',
  summary: '分类汇总',
  split: '按字段拆成多张工作表或独立文件',
  clean: '清洗日期、手机、金额和字符',
  check: '检查身份证、手机、金额、日期和自定义规则',
  formula: '用文字生成公式',
  audit: '检查缺式、错式和引用异常',
  chart: '生成分组统计图',
  stats: '统计最大值、最小值、中位数和占比',
  visible: '只统计可见行',
  edit: '编序号、填空白、合并多列或拆分姓名地址',
};
type Task = keyof typeof tasks;

interface SheetToolsProps {
  busy: boolean;
  plan?: SheetBatchPlan;
  sources?: readonly SheetBatchSource[];
  layouts?: readonly InputLayout[];
  workflow?: string;
}

const identities = new WeakMap<object, number>();
let nextIdentity = 1;
function identity(item: object) {
  if (!identities.has(item)) identities.set(item, nextIdentity++);
  return identities.get(item);
}

function download(blob: Blob, name: string) {
  downloadFile(name, blob);
}

function Field({
  name,
  label,
  columns,
  optional,
}: {
  name: string;
  label: string;
  columns: readonly string[];
  optional?: string;
}) {
  return (
    <label>
      {label}
      <select name={name} defaultValue="" required={!optional}>
        <option value="">{optional ?? '选择字段'}</option>
        {columns.map((column) => (
          <option key={column} value={column}>
            {column}
          </option>
        ))}
      </select>
    </label>
  );
}

function RuleSelector<T extends string>({
  label,
  choices,
  value,
  change,
}: {
  label: string;
  choices: Record<T, string>;
  value: T;
  change: (item: T) => void;
}) {
  return (
    <label>
      {label}
      <select value={value} onChange={(event) => change(event.currentTarget.value as T)}>
        {(Object.keys(choices) as T[]).map((key) => (
          <option key={key} value={key}>
            {choices[key]}
          </option>
        ))}
      </select>
    </label>
  );
}

function MatchInputs({ sources }: { sources: readonly SheetBatchSource[] }) {
  const [left, setLeft] = useState(0);
  const [right, setRight] = useState(1);
  function chooseLeft(index: number) {
    if (right === index) setRight(left);
    setLeft(index);
  }
  return (
    <>
      <label>
        主表
        <select
          name="left"
          value={left}
          onChange={(event) => chooseLeft(Number(event.currentTarget.value))}
        >
          {sources.map((source, i) => (
            <option key={i} value={i}>
              {source.sourceLabel}
            </option>
          ))}
        </select>
      </label>
      <Field
        key={`left-${left}`}
        label="主表关键字段"
        name="leftKey"
        columns={sources[left]!.headers}
      />
      <label>
        补充表
        <select
          name="right"
          value={right}
          onChange={(event) => setRight(Number(event.currentTarget.value))}
        >
          {sources.map(
            (source, i) =>
              i !== left && (
                <option key={i} value={i}>
                  {source.sourceLabel}
                </option>
              ),
          )}
        </select>
      </label>
      <Field
        key={`right-${right}`}
        label="补充表关键字段"
        name="rightKey"
        columns={sources[right]!.headers}
      />
      <fieldset key={right} className="sheet-tools-checklist">
        <legend>需要补充的字段</legend>
        {sources[right]!.headers.map((field) => (
          <label className="sheet-tools-check" key={field}>
            <input type="checkbox" name="supplement" value={field} />
            {field}
          </label>
        ))}
      </fieldset>
      <p>按原值和类型逐行匹配，空白或重复的关键字段留待核对。</p>
    </>
  );
}

function JoinInputs({ columns }: { columns: readonly string[] }) {
  const [selected, setSelected] = useState<string[]>([]);
  return (
    <>
      <fieldset className="sheet-tools-checklist">
        <legend>依次勾选要合并的字段</legend>
        {columns.map((column) => (
          <label className="sheet-tools-check" key={column}>
            <input
              type="checkbox"
              checked={selected.includes(column)}
              onChange={(event) =>
                setSelected(
                  event.target.checked
                    ? [...selected, column]
                    : selected.filter((value) => value !== column),
                )
              }
            />
            {column}
          </label>
        ))}
      </fieldset>
      {selected.map((column) => (
        <input key={column} type="hidden" name="joinField" value={column} />
      ))}
      <p>
        {selected.length < 2 ? '至少选择两列。' : `合并顺序为 ${selected.join(' → ')}。`}
        空白项会跳过。
      </p>
    </>
  );
}

function RosterInputs({
  sources,
  request,
}: {
  sources: readonly SheetBatchSource[];
  request: string;
}) {
  const [previous, setPrevious] = useState('');
  const last = sources.find((item) => item.sourceLabel === previous);
  const current = sources.filter((item) => item !== last);
  const shared = current[0]!.headers.filter((name) =>
    current.every((item) => item.headers.includes(name)),
  );
  return (
    <>
      {request && <p>原指令「{request}」</p>}
      <label>
        上期名单
        <select
          name="previous"
          value={previous}
          required
          onChange={(e) => setPrevious(e.currentTarget.value)}
        >
          <option value="">选择上期名单</option>
          {sources.map((source) => (
            <option key={source.sourceLabel} value={source.sourceLabel}>
              {source.sourceLabel}
            </option>
          ))}
        </select>
      </label>
      {last && (
        <div key={previous} className="sheet-tools-fields">
          <p>
            其余 {current.length}{' '}
            个来源合并为本期名单。请用工号或其他唯一标识核对两期人员，文字和数字按原类型区分。
          </p>
          {shared.length < 2 ? (
            <p role="alert">本期来源需有共同的人员标识和部门列，请核对列映射。</p>
          ) : (
            <>
              <Field label="本期人员标识" name="currentKey" columns={shared} />
              <Field label="上期人员标识" name="previousKey" columns={last.headers} />
              <Field label="本期部门" name="department" columns={shared} />
              <p>
                空白和重复标识列入待核对，暂缓判断增减。同部门重复人员计一次，部门缺失或冲突的人员暂缓计入人数。
              </p>
            </>
          )}
        </div>
      )}
    </>
  );
}

function ChartPreview({ chart }: { chart: GroupChart }) {
  const canvas = useRef<HTMLCanvasElement>(null);
  const [error, setError] = useState('');
  useEffect(() => {
    try {
      drawGroupChart(canvas.current!, chart);
      setError('');
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : '当前窗口无法绘制图表。');
    }
  }, [chart]);
  return (
    <>
      <div className="sheet-tools-graph" role="region" aria-label="统计图，可横向查看" tabIndex={0}>
        <canvas ref={canvas} role="img" aria-label={chart.title} />
      </div>
      {error ? (
        <p className="sheet-batch-error" role="alert">
          {error}
        </p>
      ) : (
        <button
          type="button"
          className="secondary-button"
          onClick={() =>
            canvas.current?.toBlob((blob) => {
              if (blob) download(blob, '分组统计图.png');
              else setError('图表图片生成失败。');
            })
          }
        >
          <Download size={16} />
          下载图表 PNG
        </button>
      )}
    </>
  );
}

function Output({ output }: { output: ToolResult }) {
  const [index, setIndex] = useState(0);
  const sheet = output.sheets[index]!;
  return (
    <>
      <p role="status" className="sheet-batch-status">
        {output.summary}
      </p>
      {output.sheets.length > 1 && (
        <label>
          预览工作表
          <select value={index} onChange={(e) => setIndex(Number(e.currentTarget.value))}>
            {output.sheets.map(({ name, rows }, i) => (
              <option value={i} key={name}>
                {name}（{rows.length} 行）
              </option>
            ))}
          </select>
        </label>
      )}
      <p>
        {sheet.name}共 {sheet.rows.length} 行{sheet.rows.length > 10 ? '，预览前 10 行' : ''}
        。下载文件包含完整结果，公式按文本保留。
      </p>
      <div
        className="sheet-batch-table-wrap"
        role="region"
        aria-label={`${sheet.name}预览`}
        tabIndex={0}
      >
        <table>
          <thead>
            <tr>
              {sheet.columns.map((column) => (
                <th key={column}>{column}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {sheet.rows.slice(0, 10).map((row, i) => (
              <tr key={i}>
                {row.map((value, j) => (
                  <td key={j}>{display(value) || '—'}</td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </>
  );
}

function ContactReview({
  sheet,
  field,
  save,
  dirty,
  setDirty,
}: {
  sheet: ToolTable;
  field: string;
  save: (output: ToolResult) => void;
  dirty: boolean;
  setDirty: (value: boolean) => void;
}) {
  const [index, setIndex] = useState(() =>
    Math.max(
      0,
      sheet.rows.findIndex((row) => row[2] === '待核对'),
    ),
  );
  const [error, setError] = useState('');
  const row = sheet.rows[index];
  if (!row) return null;
  const pending = sheet.rows.findIndex((item) => item[2] === '待核对');
  return (
    <details className="sheet-tools" open={pending >= 0 || dirty}>
      <summary>逐行核对姓名和地址</summary>
      <div className="sheet-tools-body">
        <label>
          查看第几条记录（共 {sheet.rows.length} 条）
          <input
            type="number"
            min={1}
            max={sheet.rows.length}
            disabled={dirty}
            value={index + 1}
            onChange={(event) => {
              const value = event.target.valueAsNumber - 1;
              if (sheet.rows[value]) setIndex(value);
            }}
          />
        </label>
        {pending >= 0 && pending !== index && (
          <button className="secondary-button" disabled={dirty} onClick={() => setIndex(pending)}>
            跳到待核对的第 {pending + 1} 条
          </button>
        )}
        <p>
          原文为“{display(row[sheet.columns.indexOf(field)])}”（{display(row[2])}）
        </p>
        <form
          key={index}
          className="sheet-tools-fields"
          onChange={() => setDirty(true)}
          onReset={() => {
            setDirty(false);
            setError('');
          }}
          onSubmit={(event) => {
            event.preventDefault();
            const data = new FormData(event.currentTarget);
            try {
              const corrected = correctContact(
                sheet,
                index,
                String(data.get('name')),
                String(data.get('address')),
              );
              save(corrected);
              setDirty(false);
              setError('');
              const next = corrected.sheets[0]!.rows.findIndex((item) => item[2] === '待核对');
              if (next >= 0) setIndex(next);
            } catch (cause) {
              setError(cause instanceof Error ? cause.message : '请核对姓名和地址。');
            }
          }}
        >
          <label>
            姓名
            <input name="name" required maxLength={32767} defaultValue={display(row[0])} />
          </label>
          <label>
            地址
            <textarea name="address" required maxLength={32767} defaultValue={display(row[1])} />
          </label>
          {error && (
            <p role="alert" className="sheet-batch-error">
              {error}
            </p>
          )}
          <button type="submit" className="primary-button">
            确认并更新预览
          </button>
          {dirty && (
            <button type="reset" className="secondary-button">
              放弃本条修改
            </button>
          )}
        </form>
      </div>
    </details>
  );
}

function WorkflowFields({
  plan,
  request,
  settings,
  change,
}: {
  plan: SheetBatchPlan;
  request: string;
  settings: WorkflowSettings;
  change: (next: WorkflowSettings) => void;
}) {
  const amount =
    settings.rule === 'amount' && Boolean(settings.measure) && settings.clean === settings.measure;
  function select(name: 'key' | 'required' | 'clean' | 'group' | 'measure', label: string) {
    return (
      <label>
        {label}
        <select
          value={settings[name]}
          required={name !== 'measure'}
          onChange={(event) => change({ ...settings, [name]: event.currentTarget.value })}
        >
          <option value="">{name === 'measure' ? '只统计记录数' : '选择字段'}</option>
          {plan.columns.map((column) => (
            <option key={column} value={column}>
              {column}
            </option>
          ))}
        </select>
      </label>
    );
  }
  return (
    <>
      {request && <p>原指令「{request}」</p>}
      <p>
        合并范围共 {plan.sources.length} 个，{plan.rows.length}{' '}
        行。先用原值和类型查重、检查必填项，再按清洗结果汇总。重复行会标记并参与统计。
      </p>
      {select('key', '判重字段')}
      {select('required', '必填字段')}
      {select('clean', '清洗字段')}
      <RuleSelector
        label="清洗规则"
        choices={cleaningLabels}
        value={settings.rule}
        change={(rule) => change({ ...settings, rule })}
      />
      {select('group', '按哪个字段分组？')}
      {select('measure', '统计哪个字段？')}
      {settings.measure && (
        <label className="sheet-tools-check">
          <input
            type="checkbox"
            checked={amount || settings.includeText}
            disabled={amount}
            onChange={(e) => change({ ...settings, includeText: e.currentTarget.checked })}
          />
          {amount ? '计入清洗成功的金额文本' : '计入十进制数字文本'}
        </label>
      )}
    </>
  );
}

function ReplayPanel({
  item,
  busy,
  remove,
}: {
  item: SavedBatch;
  busy: boolean;
  remove: () => void;
}) {
  const [output, setOutput] = useState<ToolResult>();
  const [error, setError] = useState('');
  const [running, setRunning] = useState(false);
  const inputs = useRef<(HTMLInputElement | null)[]>([]);
  const alive = useRef(false);
  useEffect(() => {
    alive.current = true;
    return () => {
      alive.current = false;
    };
  }, []);
  async function execute() {
    setError('');
    setOutput(undefined);
    setRunning(true);
    try {
      const files = inputs.current.map((input) => Array.from(input?.files ?? []));
      const result = await replayBatch(item, files);
      const { serializeToolResult } = await import('../features/sheet-tools/workbooks');
      if (!alive.current) return;
      backupFiles(files.flat());
      setOutput(result);
      download(
        new Blob([serializeToolResult(result)], {
          type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        }),
        `${item.name}.xlsx`,
      );
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : '请核对新文件和流程设置。');
    } finally {
      setRunning(false);
    }
  }
  const action = item.operation;
  return (
    <details className="sheet-tools">
      <summary>换文件复用 · {item.name}</summary>
      <div className="sheet-tools-body">
        <p>
          {action.kind === 'workflow'
            ? `按${action.settings.key}查重，检查${action.settings.required}，清洗${action.settings.clean}，按${action.settings.group}汇总${action.settings.measure || '记录数'}。`
            : `按${action.settings.currentKey}和上期${action.settings.previousKey}比对，按${action.settings.department}统计人数。`}
        </p>
        <form
          onSubmit={(event) => {
            event.preventDefault();
            void execute();
          }}
          onChange={() => {
            setOutput(undefined);
            setError('');
          }}
        >
          <fieldset className="sheet-tools-fields" disabled={busy || running}>
            {item.groups.map((group, index) => {
              const previous = group.some((rule) => rule.previous);
              return (
                <label key={index}>
                  {previous
                    ? '含上期名单的文件'
                    : action.kind === 'roster'
                      ? '本期名单（可多选）'
                      : '新文件（可多选）'}
                  {group.map((rule, i) => (
                    <small key={i}>
                      {action.kind === 'roster' && (rule.previous ? '上期 · ' : '本期 · ')}
                      {rule.sheet
                        ? `${rule.sheet} · ${rule.range || '全部数据行'}`
                        : 'CSV / TSV'} ·{' '}
                      {rule.original
                        .map((name, column) =>
                          name === rule.mapped[column] ? name : `${name} → ${rule.mapped[column]}`,
                        )
                        .join('、')}
                    </small>
                  ))}
                  <input
                    type="file"
                    required
                    ref={(input) => {
                      inputs.current[index] = input;
                    }}
                    multiple={!previous}
                    accept={group[0]!.sheet ? '.xlsx' : '.csv,.tsv'}
                  />
                </label>
              );
            })}
            <button type="submit" className="secondary-button">
              {running ? '正在处理…' : '执行完整流程并下载 XLSX'}
            </button>
            <button type="button" className="secondary-button" onClick={remove}>
              删除已保存的表格流程
            </button>
          </fieldset>
        </form>
        {error && (
          <p role="alert" className="sheet-batch-error">
            {error}
          </p>
        )}
        {output && <Output output={output} />}
      </div>
    </details>
  );
}

function TaskForm({
  task,
  busy,
  plan,
  sources = [],
  layouts,
  saveBatch,
  workflow = '',
}: SheetToolsProps & { task: Task; saveBatch: (template: SavedBatch) => void }) {
  const [batchName, setBatchName] = useState('');
  const [rosterSettings, setRosterSettings] = useState<RosterSettings>();
  const [settings, setSettings] = useState(() =>
    initialWorkflowSettings(workflow, plan?.columns ?? []),
  );
  const [cleaning, setCleaning] = useState<CleaningRule>('date');
  const [checking, setChecking] = useState<CheckRule>('id');
  const [operation, setOperation] = useState<FieldOperation>('sequence');
  const [contactField, setContactField] = useState('');
  const [contactDirty, setContactDirty] = useState(false);
  const [chartKind, setChartKind] = useState<ChartKind>('bar');
  const [book, setBook] = useState<InspectionBook>();
  const [sheetName, setSheetName] = useState('');
  const [output, setOutput] = useState<ToolResult>();
  const [chart, setChart] = useState<GroupChart>();
  const [formula, setFormula] = useState('');
  const [pending, setPending] = useState(false);
  const [error, setError] = useState('');
  const [status, setStatus] = useState('');
  const mounted = useRef(false);
  useEffect(() => {
    mounted.current = true;
    return () => {
      mounted.current = false;
    };
  }, []);

  function clear() {
    setOutput(undefined);
    setContactField('');
    setContactDirty(false);
    setChart(undefined);
    setFormula('');
    setStatus('');
    setError('');
  }
  async function run(action: () => Promise<void>) {
    if (busy || pending) return;
    setPending(true);
    setError('');
    setStatus('');
    try {
      await action();
    } catch (cause) {
      if (mounted.current)
        setError(cause instanceof Error ? cause.message : '请核对所选文件和规则后重试。');
    } finally {
      if (mounted.current) setPending(false);
    }
  }
  async function load(file: File | undefined) {
    setBook(undefined);
    setSheetName('');
    if (!file) return;
    if (file.size > 10 * 1024 * 1024) throw new TypeError('请选用 10 MB 以内的 XLSX 工作簿。');
    const { readInspectionBook } = await import('../features/sheet-tools/workbooks');
    const next = readInspectionBook(file.name, await file.arrayBuffer());
    if (!mounted.current) return;
    setBook(next);
    setSheetName(next.workbook.SheetNames[0]!);
  }
  async function preview(data: FormData) {
    clear();
    const text = (name: string) => String(data.get(name) ?? '');
    const includeText = data.has('includeText');
    const field = text('field');
    const argument = text('argument');
    if (task === 'formula') return setFormula(generateFormula(text('request')));
    if (task === 'audit' || task === 'visible') {
      if (!book) throw new TypeError('请先选择 XLSX 工作簿。');
      const { auditFormulas, visibleStatistics } =
        await import('../features/sheet-tools/workbooks');
      if (!mounted.current) return;
      return setOutput(
        task === 'audit'
          ? auditFormulas(book, sheetName, text('range'))
          : visibleStatistics(book, sheetName, text('range'), includeText),
      );
    }
    if (task === 'match')
      return setOutput(
        matchColumns(
          sources[Number(text('left'))]!,
          sources[Number(text('right'))]!,
          text('leftKey'),
          text('rightKey'),
          data.getAll('supplement').map(String),
        ),
      );
    if (!plan) throw new TypeError('请先添加数据范围。');
    switch (task) {
      case 'roster': {
        const roster = {
          previous: text('previous'),
          currentKey: text('currentKey'),
          previousKey: text('previousKey'),
          department: text('department'),
        };
        setRosterSettings(roster);
        return setOutput(compareRosters(plan, roster));
      }
      case 'workflow':
        return setOutput(previewWorkflow(plan, settings));
      case 'split':
        return setOutput(splitSheets(plan, field));
      case 'clean':
        return setOutput(cleanField(plan, field, cleaning, argument));
      case 'check':
        return setOutput(checkField(plan, field, checking, argument, text('maximum')));
      case 'edit':
        if (operation === 'contact') setContactField(field);
        if (operation === 'join') {
          const [first, ...others] = data.getAll('joinField').map(String);
          return setOutput(editFields(plan, operation, first ?? '', others, argument));
        }
        return setOutput(editFields(plan, operation, field, '', argument));
      case 'summary':
      case 'chart':
      case 'stats': {
        const measure = text('measure');
        const stats = summarize(plan, field, measure, includeText);
        if (task === 'chart')
          setChart({
            title: `按${field}统计${measure ? `${measure}合计` : '记录数'}`,
            kind: chartKind,
            points: chartPoints(stats.sheets[0]!, measure, chartKind),
          });
        return setOutput(stats);
      }
    }
  }
  async function downloadResult(separateFiles = false) {
    if (!output) return;
    const { serializeToolResult, serializeSplitArchive } =
      await import('../features/sheet-tools/workbooks');
    if (!mounted.current) return;
    const bytes = separateFiles ? await serializeSplitArchive(output) : serializeToolResult(output);
    if (!mounted.current) return;
    const type = separateFiles
      ? 'application/zip'
      : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    download(new Blob([bytes], { type }), separateFiles ? '分组工作簿.zip' : `${tasks[task]}.xlsx`);
    setStatus('已交给浏览器下载，请在下载目录核对结果。');
  }
  const inspection = task === 'audit' || task === 'visible';
  const stats = task === 'summary' || task === 'chart' || task === 'stats';
  const custom = ['contains', 'starts', 'equals', 'length'].includes(checking);
  if (task === 'match' && sources.length < 2) return <p>请先在上方添加主表和补充表两个来源。</p>;
  if (task === 'roster' && sources.length < 2)
    return <p>请在上方添加本期各部门的名单，以及一份用于比对的上期名单。</p>;
  if (task !== 'match' && task !== 'formula' && !inspection && !plan)
    return <p>请先在上方添加 CSV、TSV 文件或 XLSX 工作表范围。</p>;
  const columns = plan?.columns ?? [];
  return (
    <>
      <form
        onChange={clear}
        onSubmit={(event) => {
          event.preventDefault();
          const data = new FormData(event.currentTarget);
          void run(() => preview(data));
        }}
      >
        <fieldset className="sheet-tools-fields" disabled={busy || pending}>
          {task === 'workflow' && plan && (
            <>
              <button
                type="button"
                className="secondary-button"
                onClick={() =>
                  void run(async () => {
                    const restored = restoreWorkflow(
                      plan,
                      sources,
                      localStorage.getItem(workflowStorageKey),
                    );
                    clear();
                    setSettings(restored);
                    setStatus('已载入本机保存的参数，请核对字段后重新预览。');
                  })
                }
              >
                复用上次保存的流程参数
              </button>
              <WorkflowFields
                plan={plan}
                request={workflow}
                settings={settings}
                change={setSettings}
              />
            </>
          )}
          {task === 'match' && <MatchInputs sources={sources} />}
          {task === 'roster' && <RosterInputs sources={sources} request={workflow} />}
          {task === 'formula' && (
            <>
              <label>
                想算什么？
                <input name="request" required placeholder="例如，求和 B2:B20" maxLength={512} />
              </label>
              <p>
                可以写“B2 到 B20 的平均值”“可见行求和 B2:B20”“B2 乘以
                C2”，也支持最大值、最小值、中位数、计数、非空计数和空白计数。
              </p>
              <details>
                <summary>条件计数、条件求和与跨表查找示例</summary>
                <p>统计 B2:B20 大于等于 80 的人数</p>
                <p>当 A2:A20 为“财务部”且 B2:B20 大于 0 时，求和 C2:C20</p>
                <p>在 名单!B2:B20 中查找 A2，返回 名单!D2:D20</p>
                <p>跨表查找取第一个匹配项。表名含空格时加单引号，如 '入职 名单'!D2:D20。</p>
              </details>
            </>
          )}
          {inspection && (
            <>
              <label>
                选择要检查的 XLSX 工作簿
                <input
                  type="file"
                  accept=".xlsx"
                  onChange={(e) => {
                    const file = e.currentTarget.files?.[0];
                    if (file) backupFiles([file]);
                    e.currentTarget.value = '';
                    void run(() => load(file));
                  }}
                />
              </label>
              {book && (
                <>
                  <p>
                    {book.fileName} · 已用范围 {book.workbook.Sheets[sheetName]?.['!ref'] ?? '空表'}
                  </p>
                  <label>
                    工作表
                    <select
                      value={sheetName}
                      onChange={(event) => setSheetName(event.currentTarget.value)}
                    >
                      {book.workbook.SheetNames.map((name) => (
                        <option value={name} key={name}>
                          {name}
                        </option>
                      ))}
                    </select>
                  </label>
                  <label>
                    单列数据范围，去掉表头
                    <input key={sheetName} name="range" required placeholder="例如 D2:D60" />
                  </label>
                </>
              )}
              <p>
                {task === 'audit'
                  ? '请选择应逐行填写公式的区域。检查原文件中保存的公式、错误值、工作表引用和多数公式的相对引用规律。'
                  : '请选择可见列。按工作簿保存的隐藏行标记统计可见数值，跳过公式和数组公式。'}
              </p>
            </>
          )}
          {task === 'edit' && (
            <RuleSelector
              label="整理方法"
              choices={operationLabels}
              value={operation}
              change={setOperation}
            />
          )}
          {task === 'clean' && (
            <RuleSelector
              label="清洗规则"
              choices={cleaningLabels}
              value={cleaning}
              change={setCleaning}
            />
          )}
          {task === 'check' && (
            <RuleSelector
              label="检查规则"
              choices={checkLabels}
              value={checking}
              change={setChecking}
            />
          )}
          {(task === 'split' ||
            task === 'clean' ||
            task === 'check' ||
            (task === 'edit' && operation !== 'sequence' && operation !== 'join')) && (
            <Field
              name="field"
              label={task === 'split' ? '按哪个字段拆表？' : '要处理的字段'}
              columns={columns}
            />
          )}
          {task === 'edit' && operation === 'join' && <JoinInputs columns={columns} />}
          {task === 'edit' && operation === 'contact' && (
            <p>
              可识别“张华广东省深圳市南山区…”或带姓名、地址标签的记录。分界不明确时留空，预览后可逐行修正。
            </p>
          )}
          {task === 'edit' && ['join', 'split', 'constant'].includes(operation) && (
            <label>
              {operation === 'constant' ? '填入的文字' : '分隔符'}
              <input
                key={operation}
                name="argument"
                required={operation !== 'join'}
                defaultValue={operation === 'constant' ? '' : '，'}
              />
            </label>
          )}
          {task === 'clean' && cleaning === 'special' && (
            <label>
              另要删除的字符（可留空）
              <input name="argument" />
            </label>
          )}
          {task === 'check' && custom && (
            <label>
              {checking === 'length' ? '应有字符数' : '要核对的文字'}
              <input key={checking} name="argument" required />
            </label>
          )}
          {task === 'check' && checking === 'range' && (
            <>
              <label>
                金额下限（元）
                <input name="argument" inputMode="decimal" required />
              </label>
              <label>
                金额上限（元）
                <input name="maximum" inputMode="decimal" required />
              </label>
            </>
          )}
          {task === 'check' && checking === 'id' && (
            <p>本地检查位数、出生日期、顺序码和校验码，身份真实性需另行核对。</p>
          )}
          {(task === 'summary' || task === 'chart') && (
            <Field name="field" label="分组字段" columns={columns} />
          )}
          {stats && (
            <Field
              name="measure"
              label="统计哪个字段？"
              columns={columns}
              optional={task === 'stats' ? undefined : '只统计记录数'}
            />
          )}
          {(stats || task === 'visible') && (
            <label className="sheet-tools-check">
              <input type="checkbox" name="includeText" />
              计入十进制数字文本
            </label>
          )}
          {stats && <p>统计当前导入范围的全部行，跳过公式文本。按行数和数值分别计算占比。</p>}
          {task === 'chart' && (
            <RuleSelector
              label="图表类型"
              choices={{ bar: '柱状图', line: '折线图', pie: '饼图' }}
              value={chartKind}
              change={setChartKind}
            />
          )}
          <button type="submit" className="primary-button" disabled={inspection && !book}>
            {task === 'formula' ? '生成公式' : '预览结果'}
          </button>
        </fieldset>
      </form>
      {pending && <p role="status">正在处理…</p>}
      {formula && (
        <>
          <label>
            生成的公式
            <input readOnly value={formula} onFocus={(e) => e.currentTarget.select()} />
          </label>
          <button
            type="button"
            className="secondary-button"
            disabled={busy || pending}
            onClick={() =>
              void run(async () => {
                try {
                  await navigator.clipboard.writeText(formula);
                  setStatus('已复制，请粘贴到结果单元格。');
                } catch {
                  setError('请选中上方公式并按 Ctrl+C 复制。');
                }
              })
            }
          >
            <Copy size={16} />
            复制公式
          </button>
        </>
      )}
      {chart && <ChartPreview chart={chart} />}
      {output && (
        <>
          <Output key={identity(output)} output={output} />
          {layouts && (task === 'workflow' || (task === 'roster' && rosterSettings)) && (
            <>
              <label>
                表格流程名称
                <input
                  disabled={busy || pending}
                  maxLength={64}
                  value={batchName}
                  onChange={(event) => setBatchName(event.currentTarget.value)}
                  placeholder="例如，每月部门人员统计"
                />
              </label>
              <button
                type="button"
                className="secondary-button"
                disabled={busy || pending || !batchName.trim()}
                onClick={() =>
                  void run(async () => {
                    saveBatch(
                      batchTemplate(
                        batchName,
                        sources,
                        layouts,
                        task === 'roster' ? rosterSettings! : settings,
                      ),
                    );
                    setStatus(
                      '已保存范围、列映射和处理参数。下次在“换文件复用”选择新文件即可执行。',
                    );
                    setBatchName('');
                  })
                }
              >
                保存完整流程以便换文件复用
              </button>
            </>
          )}
          {contactField && (
            <ContactReview
              sheet={output.sheets[0]!}
              field={contactField}
              save={setOutput}
              dirty={contactDirty}
              setDirty={setContactDirty}
            />
          )}
          {task === 'workflow' && plan && (
            <>
              <button
                type="button"
                className="secondary-button"
                disabled={busy || pending}
                onClick={() =>
                  void run(async () => {
                    localStorage.setItem(
                      workflowStorageKey,
                      serializeWorkflow(plan, sources, settings),
                    );
                    setStatus('已在本机保存本次流程的表头、范围和处理参数。下次可复用。');
                  })
                }
              >
                保存这套流程参数到本机
              </button>
            </>
          )}
          <button
            type="button"
            className="secondary-button"
            disabled={busy || pending || contactDirty}
            onClick={() => void run(() => downloadResult())}
          >
            <Download size={16} />
            {task === 'split'
              ? '下载一个含全部工作表的 XLSX'
              : task === 'workflow' || task === 'roster'
                ? '确认流程并下载完整 XLSX 结果'
                : '下载完整 XLSX 结果'}
          </button>
          {task === 'split' && (
            <button
              type="button"
              className="secondary-button"
              disabled={busy || pending}
              onClick={() => void run(() => downloadResult(true))}
            >
              <Download size={16} />
              打包下载 {output.sheets.length} 个独立 XLSX 文件（ZIP）
            </button>
          )}
        </>
      )}
      {error && (
        <p role="alert" className="sheet-batch-error">
          {error}
        </p>
      )}
      {status && (
        <p role="status" className="sheet-batch-status">
          {status}
        </p>
      )}
    </>
  );
}

function ToolsPanel({ busy, plan, sources = [], workflow, layouts }: SheetToolsProps) {
  const [batches, setBatches] = useState<SavedBatch[]>([]);
  const [notice, setNotice] = useState('');
  useEffect(() => {
    function refresh() {
      try {
        setBatches(readBatches(localStorage));
        setNotice('');
      } catch {
        setNotice('无法读取本机表格流程，请检查浏览器存储。');
      }
    }
    refresh();
    window.addEventListener('storage', refresh);
    return () => window.removeEventListener('storage', refresh);
  }, []);
  function saveBatch(template: SavedBatch) {
    const items = readBatches(localStorage);
    if (items.some((item) => item.name === template.name))
      throw new TypeError('已有同名表格流程，请换一个名称。');
    const next = [...items, template];
    localStorage.setItem(batchLibraryKey, JSON.stringify(next));
    setBatches(next);
  }
  function removeBatch(template: SavedBatch) {
    try {
      const next = readBatches(localStorage).filter(
        (item) => JSON.stringify(item) !== JSON.stringify(template),
      );
      localStorage.setItem(batchLibraryKey, JSON.stringify(next));
      setBatches(next);
    } catch {
      setNotice('无法删除表格流程，请检查浏览器存储。');
    }
  }
  const [selected, setSelected] = useState<Task>();
  const task = selected ?? sheetWorkflowKind(workflow ?? '') ?? (plan ? 'summary' : 'formula');
  const independent = task === 'formula' || task === 'visible' || task === 'audit';
  const inputKey = independent
    ? task
    : `${task}-${plan ? identity(plan) : ''}-${sources.map(identity).join(',')}`;
  return (
    <>
      {notice && <p role="alert">{notice}</p>}
      {batches.map((item) => (
        <ReplayPanel
          key={JSON.stringify(item)}
          item={item}
          busy={busy}
          remove={() => removeBatch(item)}
        />
      ))}
      <details className="sheet-tools" open={Boolean(workflow)}>
        <summary>更多表格工具 · 汇总、清洗、公式与图表</summary>
        <div className="sheet-tools-body">
          <RuleSelector label="要做什么？" choices={tasks} value={task} change={setSelected} />
          <TaskForm
            key={inputKey}
            task={task}
            plan={plan}
            sources={sources}
            layouts={layouts}
            saveBatch={saveBatch}
            busy={busy}
            workflow={workflow}
          />
        </div>
      </details>
    </>
  );
}

export function SheetTools(props: SheetToolsProps) {
  const request = props.workflow && sheetWorkflowKind(props.workflow) ? props.workflow : undefined;
  return <ToolsPanel key={request} {...props} workflow={request} />;
}
