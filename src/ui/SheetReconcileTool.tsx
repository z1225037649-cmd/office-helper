import { useEffect, useMemo, useRef, useState } from 'react';
import { downloadFile } from '../services/local-files';
import { Download, Plus, Trash2 } from 'lucide-react';
import {
  createSheetReconcilePlan,
  selectReconcileRows,
  type ReconcileScope,
  sheetReconcilePreviewRows,
  sheetReconcileDisplayLimit,
  type ReconcileColumnPair,
  type SheetReconcileOptions,
  type SheetReconcilePlan,
} from '../features/sheet-batch/reconcile';
import type { SheetBatchSource, SheetCellValue } from '../features/sheet-batch/types';
import './sheet-reconcile.css';

interface ReconcileConfiguration {
  readonly sourceToken: string;
  readonly leftSourceLabel: string;
  readonly rightSourceLabel: string;
  readonly keyColumns: readonly ReconcileColumnPair[];
  readonly compareColumns: readonly ReconcileColumnPair[];
  readonly supplementColumns: readonly string[];
  readonly trimKeyWhitespace: boolean;
  readonly ignoreKeyCase: boolean;
}

const scopes = {
  all: { label: '完整对账结果', name: '跨表对账结果' },
  review: { label: '全部待核对', name: '对账待核对清单' },
  unmatched: { label: '仅未匹配', name: '未匹配待核对清单' },
  different: { label: '仅内容不同', name: '对账内容差异' },
} as const;
interface CompletedPlan {
  readonly sourceToken: string;
  readonly configurationToken: string;
  readonly plan: SheetReconcilePlan;
}

const sourceIdentity = new WeakMap<SheetBatchSource, number>();
let nextSourceIdentity = 1;

function identityFor(source: SheetBatchSource): number {
  const previous = sourceIdentity.get(source);
  if (previous !== undefined) return previous;
  const next = nextSourceIdentity++;
  sourceIdentity.set(source, next);
  return next;
}

function sourceTokenFor(sources: readonly SheetBatchSource[]): string {
  return JSON.stringify(
    sources.map((source) => [
      identityFor(source),
      source.sourceLabel,
      source.headers,
      source.rows.length,
      source.provenance ?? null,
    ]),
  );
}

function initialConfiguration(
  sources: readonly SheetBatchSource[],
  sourceToken: string,
): ReconcileConfiguration {
  return {
    sourceToken,
    leftSourceLabel: sources[0]?.sourceLabel ?? '',
    rightSourceLabel:
      sources.find(({ sourceLabel }) => sourceLabel !== sources[0]?.sourceLabel)?.sourceLabel ?? '',
    keyColumns: [{ left: '', right: '' }],
    compareColumns: [{ left: '', right: '' }],
    supplementColumns: [],
    trimKeyWhitespace: true,
    ignoreKeyCase: false,
  };
}

function displayValue(value: SheetCellValue): string {
  if (value === null || value === undefined) return '—';
  if (value instanceof Date)
    return Number.isFinite(value.getTime()) ? value.toISOString() : '无效日期';
  return String(value);
}

function statusSummary(plan: SheetReconcilePlan): string {
  const { counts } = plan;
  return [
    `一致 ${counts.same}`,
    `内容不同 ${counts.different}`,
    `仅左侧有 ${counts.leftOnly}`,
    `仅右侧有 ${counts.rightOnly}`,
    `缺少关键字段 ${counts.leftKeyMissing + counts.rightKeyMissing}`,
    `关键字段重复、无法配对 ${counts.leftAmbiguous + counts.rightAmbiguous}`,
  ].join('；');
}

function appendDownload(fileName: string, bytes: ArrayBuffer): void {
  downloadFile(
    fileName,
    new Blob([bytes], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    }),
  );
}

/** Compare two explicitly selected batch ranges and create a safe, separate XLSX result. */
export function SheetReconcileTool({
  sources,
  busy,
}: {
  sources: readonly SheetBatchSource[];
  busy: boolean;
}) {
  const sourceToken = useMemo(() => sourceTokenFor(sources), [sources]);
  const [storedConfiguration, setStoredConfiguration] = useState(() =>
    initialConfiguration(sources, sourceToken),
  );
  const configuration =
    storedConfiguration.sourceToken === sourceToken
      ? storedConfiguration
      : initialConfiguration(sources, sourceToken);
  const [completedPlan, setCompletedPlan] = useState<CompletedPlan>();
  const [scope, setScope] = useState<ReconcileScope>('all');
  const [page, setPage] = useState(0);
  const [exporting, setExporting] = useState(false);
  const [error, setError] = useState('');
  const [status, setStatus] = useState('');
  const mountedRef = useRef(false);
  const activeStateTokenRef = useRef('');

  useEffect(() => {
    mountedRef.current = true;
    return () => {
      mountedRef.current = false;
    };
  }, []);

  useEffect(() => {
    if (storedConfiguration.sourceToken === sourceToken) return;
    setStoredConfiguration(initialConfiguration(sources, sourceToken));
    setCompletedPlan(undefined);
    setError('');
    setStatus('来源范围已变化，请重新选择字段并生成对账结果。');
  }, [sourceToken, sources, storedConfiguration.sourceToken]);

  const leftSource = sources.find(
    ({ sourceLabel }) => sourceLabel === configuration.leftSourceLabel,
  );
  const rightSource = sources.find(
    ({ sourceLabel }) => sourceLabel === configuration.rightSourceLabel,
  );
  const options: SheetReconcileOptions = {
    keyColumns: configuration.keyColumns,
    compareColumns: configuration.compareColumns,
    supplementColumns: configuration.supplementColumns,
    trimKeyWhitespace: configuration.trimKeyWhitespace,
    ignoreKeyCase: configuration.ignoreKeyCase,
  };
  const configurationToken = JSON.stringify([
    configuration.leftSourceLabel,
    configuration.rightSourceLabel,
    options,
  ]);
  activeStateTokenRef.current = JSON.stringify([sourceToken, configurationToken, scope]);
  const plan =
    completedPlan?.sourceToken === sourceToken &&
    completedPlan.configurationToken === configurationToken
      ? completedPlan.plan
      : undefined;
  const selected = useMemo(
    () => (plan ? selectReconcileRows(plan, scope) : undefined),
    [plan, scope],
  );
  const previewRows = selected ? sheetReconcilePreviewRows(selected, page) : [];
  const pages = Math.ceil((selected?.rows.length ?? 0) / sheetReconcileDisplayLimit);
  const currentScope = scopes[scope];
  const previewColumns = useMemo(() => {
    if (!plan) return [];
    const priority = [
      '匹配结果',
      '差异说明',
      '左侧工作表',
      '左侧原始行',
      '右侧工作表',
      '右侧原始行',
    ];
    return [
      ...new Set([
        ...priority.map((column) => plan.outputColumns.indexOf(column)),
        ...plan.outputColumns.keys(),
      ]),
    ];
  }, [plan]);
  const sourceChoicesUnique =
    new Set(sources.map(({ sourceLabel }) => sourceLabel)).size === sources.length;

  function updateConfiguration(update: Partial<ReconcileConfiguration>) {
    setStoredConfiguration({ ...configuration, ...update });
    setCompletedPlan(undefined);
    setError('');
    setStatus('');
  }

  function changeSide(side: 'left' | 'right', sourceLabel: string) {
    const otherLabel =
      side === 'left' ? configuration.rightSourceLabel : configuration.leftSourceLabel;
    const nextLeft = side === 'left' ? sourceLabel : configuration.leftSourceLabel;
    const nextRight = side === 'right' ? sourceLabel : configuration.rightSourceLabel;
    const changedLabel = otherLabel === sourceLabel;
    const fallback =
      sources.find(({ sourceLabel: label }) => label !== sourceLabel)?.sourceLabel ?? '';
    const actualLeft = changedLabel && side === 'left' ? sourceLabel : nextLeft;
    const actualRight = changedLabel && side === 'left' ? fallback : nextRight;
    const safeLeft = changedLabel && side === 'right' ? fallback : actualLeft;
    const safeRight = changedLabel && side === 'right' ? sourceLabel : actualRight;
    updateConfiguration({
      leftSourceLabel: safeLeft,
      rightSourceLabel: safeRight,
      keyColumns: [{ left: '', right: '' }],
      compareColumns: [{ left: '', right: '' }],
      supplementColumns: [],
    });
  }

  function changePair(
    kind: 'keyColumns' | 'compareColumns',
    index: number,
    side: 'left' | 'right',
    value: string,
  ) {
    const columns = [...configuration[kind]];
    const pair = { ...columns[index]! };
    pair[side] = value;
    const otherSource = side === 'left' ? rightSource : leftSource;
    const otherSide = side === 'left' ? 'right' : 'left';
    if (value && !pair[otherSide] && otherSource?.headers.includes(value)) {
      pair[otherSide] = value;
    }
    columns[index] = pair;
    updateConfiguration({ [kind]: columns });
  }

  function removePair(kind: 'keyColumns' | 'compareColumns', index: number) {
    updateConfiguration({
      [kind]: configuration[kind].filter((_, pairIndex) => pairIndex !== index),
    });
  }

  function addPair(kind: 'keyColumns' | 'compareColumns') {
    updateConfiguration({
      [kind]: [...configuration[kind], { left: '', right: '' }],
    });
  }

  function toggleSupplement(column: string, checked: boolean) {
    const selected = new Set(configuration.supplementColumns);
    if (checked) selected.add(column);
    else selected.delete(column);
    updateConfiguration({ supplementColumns: [...selected] });
  }

  function generateResult() {
    if (!leftSource || !rightSource) {
      setError('请选择两个不同的数据范围。');
      return;
    }
    try {
      const next = createSheetReconcilePlan(leftSource, rightSource, options);
      setPage(0);
      setScope('all');
      setCompletedPlan({ sourceToken, configurationToken, plan: next });
      setError('');
      setStatus(`对账完成，共 ${next.rows.length.toLocaleString()} 条记录。${statusSummary(next)}`);
    } catch (cause) {
      setCompletedPlan(undefined);
      setError(cause instanceof Error ? cause.message : '无法生成对账结果，请核对所选列。');
      setStatus('');
    }
  }

  async function downloadResult() {
    if (!plan || !selected?.rows.length || busy || exporting) return;
    const expectedStateToken = JSON.stringify([sourceToken, configurationToken, scope]);
    setExporting(true);
    setError('');
    try {
      const { serializeSheetBatchXlsx } = await import('../features/sheet-batch/xlsx');
      const bytes = serializeSheetBatchXlsx(plan.outputColumns, selected.rows, {
        sheetName: currentScope.name,
        numberFormats: selected.numberFormats,
      });
      if (!mountedRef.current || activeStateTokenRef.current !== expectedStateToken) {
        if (mountedRef.current) setStatus('所选来源或规则已变化，请重新生成对账结果后下载。');
        return;
      }
      appendDownload(currentScope.name + '.xlsx', bytes);
      setStatus(
        `已提交下载：${currentScope.name}.xlsx，共 ${selected.rows.length} 条。请保留原始文件。`,
      );
    } catch (cause) {
      if (mountedRef.current && activeStateTokenRef.current === expectedStateToken) {
        setError(
          cause instanceof Error ? `无法生成结果文件：${cause.message}` : '无法生成结果文件。',
        );
      }
    } finally {
      if (mountedRef.current) setExporting(false);
    }
  }

  if (sources.length < 2) return null;

  return (
    <section className="sheet-reconcile" aria-label="两表对账与匹配补充">
      <header className="sheet-reconcile-heading">
        <div>
          <h3>两张表对账与补充</h3>
          <p>按你选择的字段匹配记录，只在独立结果中填入右侧资料。</p>
        </div>
      </header>

      {!sourceChoicesUnique ? (
        <p className="sheet-reconcile-error" role="alert">
          来源名称重复，请移除并重新添加范围后再对账。
        </p>
      ) : (
        <>
          <div className="sheet-reconcile-sides">
            <label>
              左侧数据范围
              <select
                value={leftSource?.sourceLabel ?? ''}
                disabled={busy || exporting}
                onChange={(event) => changeSide('left', event.currentTarget.value)}
              >
                {sources.map((source) => (
                  <option key={source.sourceLabel} value={source.sourceLabel}>
                    {source.sourceLabel}
                  </option>
                ))}
              </select>
            </label>
            <label>
              右侧数据范围
              <select
                value={rightSource?.sourceLabel ?? ''}
                disabled={busy || exporting}
                onChange={(event) => changeSide('right', event.currentTarget.value)}
              >
                {sources
                  .filter(({ sourceLabel }) => sourceLabel !== configuration.leftSourceLabel)
                  .map((source) => (
                    <option key={source.sourceLabel} value={source.sourceLabel}>
                      {source.sourceLabel}
                    </option>
                  ))}
              </select>
            </label>
          </div>

          {leftSource && rightSource && (
            <>
              <section className="sheet-reconcile-section" aria-label="选择关键字段">
                <div className="sheet-reconcile-section-heading">
                  <h4>用哪些字段认出同一条记录？</h4>
                  <button
                    type="button"
                    className="sheet-reconcile-icon-button"
                    aria-label="添加一组关键字段"
                    title="添加一组关键字段"
                    disabled={busy || exporting}
                    onClick={() => addPair('keyColumns')}
                  >
                    <Plus size={16} />
                  </button>
                </div>
                {configuration.keyColumns.map((pair, index) => (
                  <div className="sheet-reconcile-pair" key={`key-${index}`}>
                    <label>
                      {`左侧字段 ${index + 1}`}
                      <select
                        value={pair.left}
                        disabled={busy || exporting}
                        onChange={(event) =>
                          changePair('keyColumns', index, 'left', event.currentTarget.value)
                        }
                      >
                        <option value="">选择字段</option>
                        {leftSource.headers.map((header) => (
                          <option key={header} value={header}>
                            {header}
                          </option>
                        ))}
                      </select>
                    </label>
                    <label>
                      {`右侧对应字段 ${index + 1}`}
                      <select
                        value={pair.right}
                        disabled={busy || exporting}
                        onChange={(event) =>
                          changePair('keyColumns', index, 'right', event.currentTarget.value)
                        }
                      >
                        <option value="">选择字段</option>
                        {rightSource.headers.map((header) => (
                          <option key={header} value={header}>
                            {header}
                          </option>
                        ))}
                      </select>
                    </label>
                    <button
                      type="button"
                      className="sheet-reconcile-icon-button"
                      aria-label={`移除第 ${index + 1} 组关键字段`}
                      disabled={busy || exporting}
                      onClick={() => removePair('keyColumns', index)}
                    >
                      <Trash2 size={15} />
                    </button>
                  </div>
                ))}
                <p className="sheet-reconcile-help">
                  可以组合多个字段作为复合关键字。空白或重复关键字段会单独列出，系统不会猜测配对。
                </p>
              </section>

              <section className="sheet-reconcile-section" aria-label="选择需要比对的字段">
                <div className="sheet-reconcile-section-heading">
                  <h4>匹配后还要比较哪些内容？</h4>
                  <button
                    type="button"
                    className="sheet-reconcile-icon-button"
                    aria-label="添加一组比较字段"
                    title="添加一组比较字段"
                    disabled={busy || exporting}
                    onClick={() => addPair('compareColumns')}
                  >
                    <Plus size={16} />
                  </button>
                </div>
                {configuration.compareColumns.map((pair, index) => (
                  <div className="sheet-reconcile-pair" key={`compare-${index}`}>
                    <label>
                      {`比较左侧字段 ${index + 1}`}
                      <select
                        value={pair.left}
                        disabled={busy || exporting}
                        onChange={(event) =>
                          changePair('compareColumns', index, 'left', event.currentTarget.value)
                        }
                      >
                        <option value="">选择字段</option>
                        {leftSource.headers.map((header) => (
                          <option key={header} value={header}>
                            {header}
                          </option>
                        ))}
                      </select>
                    </label>
                    <label>
                      {`对应右侧字段 ${index + 1}`}
                      <select
                        value={pair.right}
                        disabled={busy || exporting}
                        onChange={(event) =>
                          changePair('compareColumns', index, 'right', event.currentTarget.value)
                        }
                      >
                        <option value="">选择字段</option>
                        {rightSource.headers.map((header) => (
                          <option key={header} value={header}>
                            {header}
                          </option>
                        ))}
                      </select>
                    </label>
                    <button
                      type="button"
                      className="sheet-reconcile-icon-button"
                      aria-label={`移除第 ${index + 1} 组比较字段`}
                      disabled={busy || exporting}
                      onClick={() => removePair('compareColumns', index)}
                    >
                      <Trash2 size={15} />
                    </button>
                  </div>
                ))}
                <p className="sheet-reconcile-help">
                  内容按原值和类型精确比较。数值 12 与文字“12”、含首尾空格的内容会标为不同。
                </p>
              </section>

              <fieldset className="sheet-reconcile-section sheet-reconcile-supplements">
                <legend>从右侧表格补充到独立结果的其他字段</legend>
                {rightSource.headers.map((header) => (
                  <label key={header}>
                    <input
                      type="checkbox"
                      checked={configuration.supplementColumns.includes(header)}
                      disabled={busy || exporting}
                      onChange={(event) => toggleSupplement(header, event.currentTarget.checked)}
                    />
                    {header}
                  </label>
                ))}
                {!configuration.supplementColumns.length && (
                  <p className="sheet-reconcile-help">可以不选。对账结果仍会保留两边的比较字段。</p>
                )}
              </fieldset>

              <div className="sheet-reconcile-rules">
                <label>
                  <input
                    type="checkbox"
                    checked={configuration.trimKeyWhitespace}
                    disabled={busy || exporting}
                    onChange={(event) =>
                      updateConfiguration({ trimKeyWhitespace: event.currentTarget.checked })
                    }
                  />
                  对关键字段忽略首尾空格
                </label>
                <label>
                  <input
                    type="checkbox"
                    checked={configuration.ignoreKeyCase}
                    disabled={busy || exporting}
                    onChange={(event) =>
                      updateConfiguration({ ignoreKeyCase: event.currentTarget.checked })
                    }
                  />
                  对关键字段忽略英文大小写
                </label>
              </div>

              <button
                type="button"
                className="primary-button sheet-reconcile-generate"
                disabled={
                  busy ||
                  exporting ||
                  !configuration.keyColumns.some(({ left, right }) => left && right) ||
                  !configuration.compareColumns.some(({ left, right }) => left && right)
                }
                onClick={generateResult}
              >
                生成对账结果
              </button>
            </>
          )}
        </>
      )}

      {plan && selected && (
        <section className="sheet-reconcile-result" aria-label="完整对账结果">
          <h4>对账统计</h4>
          <p>{statusSummary(plan)}</p>
          <label>
            预览和导出范围
            <select
              aria-label="预览和导出范围"
              disabled={busy || exporting}
              value={scope}
              onChange={(event) => {
                setScope(event.currentTarget.value as ReconcileScope);
                setPage(0);
                setStatus('');
                setError('');
              }}
            >
              <option value="all">
                {scopes.all.label}（{plan.rows.length}）
              </option>
              <option value="review">
                {scopes.review.label}（{plan.rows.length - plan.counts.same}）
              </option>
              <option value="unmatched">
                {scopes.unmatched.label}（
                {plan.rows.length - plan.counts.same - plan.counts.different}）
              </option>
              <option value="different">
                {scopes.different.label}（{plan.counts.different}）
              </option>
            </select>
          </label>
          <p>未匹配包括单侧记录、缺键和重复键相关记录。全部待核对还包括已配对但内容不同的记录。</p>
          {plan.counts.leftKeyMissing + plan.counts.rightKeyMissing > 0 && (
            <p>缺少关键字段的记录没有参与匹配，请先回到来源表核对。</p>
          )}
          {plan.counts.leftAmbiguous + plan.counts.rightAmbiguous > 0 && (
            <p>重复关键字段相关记录没有配对，也没有自动补充资料，请先消除歧义后重新对账。</p>
          )}
          {pages > 1 && (
            <div className="preview-buttons">
              <button
                type="button"
                className="secondary-button"
                disabled={!page || exporting || busy}
                onClick={() => setPage(page - 1)}
              >
                上一页
              </button>
              <span>
                第 {page + 1} / {pages} 页
              </span>
              <button
                type="button"
                className="secondary-button"
                disabled={page + 1 >= pages || exporting || busy}
                onClick={() => setPage(page + 1)}
              >
                下一页
              </button>
            </div>
          )}
          {!previewRows.length ? (
            <p>当前范围没有记录，无需导出。</p>
          ) : (
            <div
              key={scope + page}
              className="sheet-reconcile-table-wrap"
              role="region"
              aria-label="对账结果分页预览"
              tabIndex={0}
            >
              <table>
                <thead>
                  <tr>
                    {previewColumns.map((column) => (
                      <th key={column}>{plan.outputColumns[column]}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {previewRows.map((row, rowIndex) => (
                    <tr key={rowIndex}>
                      {previewColumns.map((columnIndex) => (
                        <td key={columnIndex}>{displayValue(row[columnIndex])}</td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
          <p className="sheet-reconcile-help">
            导出当前范围的全部 {selected.rows.length}{' '}
            条，非仅本页。按来源文件、工作表和原始行定位；无工作表时按不含表头的数据记录从 1
            编号。原始行留空表示该侧没有配对记录。仅生成副本，不改原表。
          </p>
          <button
            type="button"
            className="secondary-button"
            disabled={busy || exporting || !selected.rows.length}
            onClick={() => void downloadResult()}
          >
            <Download size={16} />{' '}
            {exporting
              ? '正在准备文件…'
              : scope === 'all'
                ? '下载完整 XLSX 结果'
                : '下载' + currentScope.name + '.xlsx'}
          </button>
        </section>
      )}

      {error && (
        <p className="sheet-reconcile-error" role="alert">
          {error}
        </p>
      )}
      {status && (
        <p className="sheet-reconcile-status" role="status">
          {status}
        </p>
      )}
    </section>
  );
}
