import { useCallback, useEffect, useRef, useState } from 'react';
import {
  ArrowRight,
  Check,
  CircleHelp,
  FileText,
  History,
  Leaf,
  LoaderCircle,
  ShieldCheck,
  Sparkles,
  Table2,
  Type,
  Undo2,
  X,
} from 'lucide-react';
import type { AppRuntime } from '../app/runtime';
import type {
  DocumentKind,
  FeatureParameters,
  PreparedTask,
  ReportFinding,
  SelectionSnapshot,
  SelectionSummary,
  TaskResult,
} from '../core/contracts';
import { userMessage } from '../core/errors';
import { selectionKey } from '../core/selection';
import { reopenBidDraft } from '../features/bid-checklist/draft';
import { DemoDocument } from './DemoDocument';
import { FeatureBrowser } from './FeatureBrowser';
import { FeatureForms, type FeatureFormContext } from './FeatureForms';
import { MockAdapter } from '../adapters/mock/adapter';
import { SheetBatchTool } from './SheetBatchTool';
import { WordBodyDiagnostic } from './WordBodyDiagnostic';
import { WpsHeadingDiagnostic } from './WpsHeadingDiagnostic';
import { WordTemplateDiagnostic } from './WordTemplateDiagnostic';
import { ExcelContextDiagnostic } from './ExcelContextDiagnostic';
import { ExcelRunnerAcceptance } from './ExcelRunnerAcceptance';
import { DocumentTemplateTool } from './DocumentTemplateTool';
import { BidBoundaryAcceptance } from './BidBoundaryAcceptance';
import {
  BID_BOUNDARY_FEATURE,
  captureBidBoundaryToken,
  readBidBoundarySelection,
  recordBidBoundaryBusiness,
} from '../dev/bid-boundary';

export function App({
  runtime,
  onDemoSwitch,
}: {
  runtime: AppRuntime;
  onDemoSwitch: (kind: DocumentKind) => void;
}) {
  const { host, registry, runner, intent } = runtime;
  const [selection, setSelection] = useState<SelectionSnapshot>();
  const [selectionSummary, setSelectionSummary] = useState<SelectionSummary>();
  const [selectionError, setSelectionError] = useState('');
  const [refreshing, setRefreshing] = useState(false);
  const selectionRequest = useRef(0);
  const summaryReadInFlight = useRef(false);
  const panelRef = useRef<HTMLElement>(null);
  const [preview, setPreview] = useState<PreparedTask>();
  const [result, setResult] = useState<TaskResult>();
  const [formContext, setFormContext] = useState<FeatureFormContext>();
  const [formReview, setFormReview] = useState<{
    context: FeatureFormContext;
    parameters: FeatureParameters;
  }>();
  const [error, setError] = useState('');
  const [input, setInput] = useState('');
  const [busy, setBusy] = useState(false);
  const [large, setLarge] = useState(false);
  const [batchToolOpen, setBatchToolOpen] = useState(false);
  const [hint, setHint] = useState('');
  const [findingFeedback, setFindingFeedback] = useState<{
    finding: ReportFinding;
    status: 'locating' | 'located';
  }>();
  const previewRef = useRef<HTMLHeadingElement>(null);
  const previewCardRef = useRef<HTMLElement>(null);
  const hintRef = useRef<HTMLParagraphElement>(null);
  const resultRef = useRef<HTMLDivElement>(null);
  const errorRef = useRef<HTMLDivElement>(null);
  const formRef = useRef<HTMLDivElement>(null);
  const isDemo = host.info.id === 'mock';
  const wpsSheet = host.info.id === 'wps' && host.info.kind === 'sheet';
  const displayedSelection = wpsSheet ? selectionSummary : selection;
  const visibleFeatures = registry
    .list()
    .filter((feature) => feature.kinds.includes(host.info.kind));

  // The pane can outlive a workbook. A newer summary read supersedes the
  // initial read without replacing the snapshot attached to a form or task.
  const refreshSelection = useCallback(
    async (source: 'initial' | 'manual' | 'task' | 'auto' = 'task') => {
      if (source === 'auto' && summaryReadInFlight.current) return;
      const request = ++selectionRequest.current;
      summaryReadInFlight.current = source !== 'initial';
      if (source === 'manual') setRefreshing(true);
      try {
        if (wpsSheet && host.readSelectionSummary) {
          const summary = await host.readSelectionSummary();
          if (request !== selectionRequest.current) return;
          setSelectionSummary((previous) =>
            previous?.documentName === summary.documentName &&
            previous.targetId === summary.targetId
              ? previous
              : summary,
          );
        } else {
          const value = await host.readSelection(
            isDemo ? { includeSheetLayout: true, includePrintSettings: true } : undefined,
          );
          if (request !== selectionRequest.current) return;
          setSelection(value);
          if (wpsSheet) setSelectionSummary(value);
        }
        setSelectionError('');
      } catch (reason) {
        if (request !== selectionRequest.current) return;
        if (wpsSheet) {
          setSelectionSummary(undefined);
          setSelectionError(userMessage(reason));
        }
        if (source === 'task') throw reason;
        if (!wpsSheet) setError(userMessage(reason));
      } finally {
        if (request === selectionRequest.current) {
          summaryReadInFlight.current = false;
          setRefreshing(false);
        }
      }
    },
    [host, isDemo, wpsSheet],
  );

  useEffect(() => {
    void refreshSelection('initial');
    return () => {
      selectionRequest.current++;
    };
  }, [refreshSelection]);

  useEffect(() => {
    if (!wpsSheet || !host.readSelectionSummary || busy || refreshing) return;
    let timer: number | undefined;
    const refreshSummary = () => {
      window.clearTimeout(timer);
      if (document.visibilityState === 'visible') void refreshSelection('auto');
    };
    const schedule = () => {
      if (timer !== undefined) window.clearTimeout(timer);
      timer = window.setTimeout(refreshSummary, 250);
    };
    const onVisibility = () => {
      if (document.visibilityState === 'visible') schedule();
    };
    window.addEventListener('focus', schedule);
    const panel = panelRef.current;
    panel?.addEventListener('pointerenter', schedule);
    document.addEventListener('visibilitychange', onVisibility);
    // WPS may keep the pane mounted while the user changes workbooks in the main window.
    // Poll only workbook, worksheet and address metadata while visible, never cell values.
    const interval = window.setInterval(refreshSummary, 3000);
    return () => {
      if (timer !== undefined) window.clearTimeout(timer);
      window.clearInterval(interval);
      window.removeEventListener('focus', schedule);
      panel?.removeEventListener('pointerenter', schedule);
      document.removeEventListener('visibilitychange', onVisibility);
    };
  }, [busy, host, refreshing, refreshSelection, wpsSheet]);

  useEffect(() => {
    if (busy) return;
    // Keep the current row in view when stepping through a long report.
    if (!error && findingFeedback && result?.findings?.includes(findingFeedback.finding)) return;
    const feedback = error
      ? errorRef.current
      : preview
        ? previewCardRef.current
        : formContext
          ? formRef.current
          : hint
            ? hintRef.current
            : result
              ? resultRef.current
              : null;
    if (preview && !error) previewRef.current?.focus({ preventScroll: true });
    if (formContext && !preview && !error)
      formRef.current?.querySelector<HTMLInputElement>('input')?.focus({ preventScroll: true });
    feedback?.scrollIntoView({ block: 'nearest' });
  }, [busy, error, findingFeedback, formContext, hint, preview, result]);

  async function openForm(id: string) {
    const feature = registry.get(id);
    const bidBoundaryToken =
      import.meta.env.DEV && id === BID_BOUNDARY_FEATURE
        ? captureBidBoundaryToken(host, id)
        : undefined;
    const current = await readBidBoundarySelection(host, id, 'form-entry', feature.readOptions);
    setFormContext({
      feature,
      selection: current,
      ...(bidBoundaryToken ? { bidBoundaryToken } : {}),
    });
    await refreshSelection();
  }

  function beginAction() {
    setError('');
    setHint('');
    setFindingFeedback(undefined);
    setBusy(true);
  }

  async function perform(action: () => Promise<void>) {
    beginAction();
    try {
      await action();
    } catch (reason) {
      setFindingFeedback(undefined);
      setError(userMessage(reason));
    } finally {
      setBusy(false);
    }
  }

  function locateFinding(finding: ReportFinding) {
    return perform(async () => {
      setFindingFeedback({ finding, status: 'locating' });
      await runner.locate(finding.id);
      await refreshSelection();
      setFindingFeedback({ finding, status: 'located' });
    });
  }

  function undo() {
    return perform(async () => {
      setResult(undefined);
      try {
        await runner.undo();
      } catch (reason) {
        setError(`恢复未完成。${userMessage(reason)}`);
        return;
      }
      setPreview(undefined);
      setFormContext(undefined);
      setFormReview(undefined);
      try {
        await refreshSelection();
        setResult({ message: '已经恢复到上一次修改之前。', canUndo: false });
      } catch {
        setSelection(undefined);
        setHint('已恢复上一次修改。当前选区信息未能刷新，请重新选择要处理的内容。');
      }
    });
  }

  function prepare(id: string) {
    return perform(async () => {
      setBatchToolOpen(false);
      if (preview) runner.cancel(preview.id);
      setPreview(undefined);
      setResult(undefined);
      setFormContext(undefined);
      setFormReview(undefined);
      const feature = registry.get(id);
      if (feature.form) {
        await openForm(id);
        return;
      }
      const prompt = feature.inputPrompt;
      if (prompt) {
        setInput(prompt.prefix);
        setHint(prompt.message);
        document.getElementById('request')?.focus();
        return;
      }
      const next = await runner.prepare(id);
      setPreview(next);
      await refreshSelection();
    });
  }

  function confirm() {
    if (!preview) return;
    const id = preview.id;
    setPreview(undefined);
    void perform(async () => {
      const outcome = await runner.execute(id);
      setFormReview(undefined);
      setResult(outcome);
      await refreshSelection();
    });
  }

  function reopenFailedForm() {
    if (!formReview) return;
    const draft = formReview;
    void perform(async () => {
      const bidBoundaryToken =
        import.meta.env.DEV && draft.context.feature.id === BID_BOUNDARY_FEATURE
          ? captureBidBoundaryToken(host, draft.context.feature.id)
          : undefined;
      const current = await readBidBoundarySelection(
        host,
        draft.context.feature.id,
        'form-entry',
        draft.context.feature.readOptions,
      );
      const changed = selectionKey(current) !== selectionKey(draft.context.selection);
      const isBid = draft.context.feature.form === 'bid-associations';
      const parameters = isBid
        ? reopenBidDraft(draft.context.selection, current, draft.parameters)
        : structuredClone(draft.parameters);
      if (changed && parameters.duplicates) {
        parameters.duplicates.keyColumns = [];
        parameters.duplicates.requiredColumns = [];
      }
      const context = {
        feature: draft.context.feature,
        selection: current,
        ...(bidBoundaryToken ? { bidBoundaryToken } : {}),
      };
      setFormReview({ context, parameters });
      setFormContext(context);
      await refreshSelection();
      if (changed)
        setHint(
          isBid
            ? '正文已变化，已保留原材料和仍匹配的核对记录。请复核有变化的要求后重新预览。'
            : parameters.duplicates
              ? '当前文件或范围已改变，请重新选择判重列和必填列，再核对预览。'
              : '已保留填写内容，请核对当前文件和范围后重新预览。',
        );
    });
  }

  async function submitIntent() {
    await perform(async () => {
      if (preview) runner.cancel(preview.id);
      setPreview(undefined);
      setResult(undefined);
      setFormContext(undefined);
      setFormReview(undefined);
      const available = visibleFeatures.filter(
        (feature) => !registry.unavailableReason(feature, host.info),
      );
      const response = await intent.resolve(input, available);
      if (response.type === 'match') {
        if (registry.get(response.featureId).form) {
          await openForm(response.featureId);
          return;
        }
        setPreview(await runner.prepare(response.featureId, response.parameters));
        await refreshSelection();
      } else if (response.type === 'choices') {
        setHint('我们一步一步来，请一次只说一项要求，并保留具体数值，例如“行距设为1.5倍”。');
      } else if (response.type === 'clarify') {
        setHint(response.message);
      } else {
        setHint('这件事暂时还不会做。你可以先试试下面的功能。');
      }
    });
  }

  function submitForm(parameters: FeatureParameters) {
    if (!formContext) return;
    const context = formContext;
    void perform(async () => {
      if (context.bidBoundaryToken)
        recordBidBoundaryBusiness(host, context.feature.id, context.selection.documentName, {
          sessionToken: context.bidBoundaryToken,
          stage: 'form-submit',
          parameters,
          readSnapshot: context.selection,
          historyCount: runner.history.length,
          canUndo: runner.canUndo,
        });
      const next = await runner.prepare(context.feature.id, parameters, context.selection);
      setFormReview({ context, parameters: structuredClone(parameters) });
      setFormContext(undefined);
      setPreview(next);
      await refreshSelection();
    });
  }

  return (
    <div className={`app ${isDemo ? 'demo-mode' : 'native-mode'} ${large ? 'large-text' : ''}`}>
      {isDemo && (
        <header className="site-header">
          <a className="brand" href="/">
            <span className="brand-icon">
              <Leaf size={24} />
            </span>
            <span>
              小帮手<small>办公，轻松一点。</small>
            </span>
          </a>
          <div className="demo-badge">
            <span />
            交互演示 · 不修改真实文件
          </div>
        </header>
      )}
      <main className="app-layout">
        {isDemo && (
          <DemoDocument
            selection={selection}
            kind={host.info.kind}
            disabled={busy}
            onSwitch={onDemoSwitch}
            generatedNotice={host instanceof MockAdapter ? host.createdDocuments.at(-1) : undefined}
            locatedCell={host instanceof MockAdapter ? host.locatedCell : undefined}
          />
        )}
        <aside className="assistant-panel" aria-label="办公小帮手" ref={panelRef}>
          <div className="assistant-top">
            <div>
              <span className="assistant-symbol">
                <Sparkles size={18} />
              </span>
              <strong>小帮手</strong>
              <span className="online-dot" />
            </div>
            <button
              className="icon-button text-size-button"
              aria-label={large ? '恢复界面字号' : '放大界面字号'}
              aria-pressed={large}
              onClick={() => setLarge(!large)}
            >
              <Type size={16} />
              <span>{large ? '标准字号' : '大字号'}</span>
            </button>
          </div>
          <div className="assistant-body">
            <div className="welcome">
              <h1>{host.info.kind === 'text' ? '文字工具' : '表格工具'}</h1>
              <p>选中内容，选择功能或输入一句话。</p>
            </div>
            <div className="file-context">
              {host.info.kind === 'text' ? <FileText size={18} /> : <Table2 size={18} />}
              <div aria-live={wpsSheet ? 'polite' : undefined}>
                <strong>
                  {displayedSelection?.documentName ??
                    (selectionError || hint || error ? '选区信息不可用' : '正在读取文件…')}
                </strong>
                <span>
                  {wpsSheet && displayedSelection && '已连接 · 上次读取 '}
                  {selectionError ||
                    (wpsSheet ? displayedSelection?.targetId : selection?.targetLabel) ||
                    host.info.label}
                </span>
              </div>
              {wpsSheet ? (
                <button
                  type="button"
                  className="refresh-selection"
                  disabled={busy || refreshing}
                  aria-busy={refreshing}
                  onClick={() => void refreshSelection('manual')}
                >
                  刷新选区
                </button>
              ) : (
                <span className="context-label">{isDemo ? '示例' : '已连接'}</span>
              )}
            </div>
            {!isDemo && host.info.notice && <p className="host-notice">{host.info.notice}</p>}
            {import.meta.env.DEV &&
              host.info.kind === 'text' &&
              (host.info.id === 'office' || host.info.id === 'wps') && (
                <BidBoundaryAcceptance
                  host={host}
                  documentName={displayedSelection?.documentName}
                  busy={busy}
                  onBusyChange={setBusy}
                />
              )}
            {import.meta.env.DEV && host.info.id === 'office' && host.info.kind === 'text' && (
              <WordBodyDiagnostic host={host} busy={busy} onBusyChange={setBusy} />
            )}
            {import.meta.env.DEV && host.info.id === 'wps' && host.info.kind === 'text' && (
              <WpsHeadingDiagnostic host={host} busy={busy} onBusyChange={setBusy} />
            )}
            {import.meta.env.DEV && host.info.id === 'office' && host.info.kind === 'text' && (
              <WordTemplateDiagnostic host={host} busy={busy} onBusyChange={setBusy} />
            )}
            {import.meta.env.DEV && host.info.id === 'office' && host.info.kind === 'sheet' && (
              <ExcelContextDiagnostic host={host} busy={busy} onBusyChange={setBusy} />
            )}
            {host.info.id === 'office' && host.info.kind === 'sheet' && (
              <ExcelRunnerAcceptance
                host={host}
                runner={runner}
                preview={preview}
                findings={result?.findings}
                busy={busy}
                onBusyChange={(active) => (active ? beginAction() : setBusy(false))}
                onConsumePreview={() => setPreview(undefined)}
                onExecuted={(outcome) => {
                  setFormReview(undefined);
                  setResult(outcome);
                }}
                onLocated={() => {
                  setError('');
                  setHint('延时调用已定位，请在 Excel 名称框核对实际工作簿和位置。');
                }}
                onUndone={() => {
                  setPreview(undefined);
                  setFormContext(undefined);
                  setFormReview(undefined);
                  setResult({ message: '已经恢复到上一次修改之前。', canUndo: false });
                }}
                onFailure={(reason) => {
                  setHint('');
                  setError(userMessage(reason));
                }}
              />
            )}
            <form
              className="request-form"
              onSubmit={(event) => {
                event.preventDefault();
                void submitIntent();
              }}
            >
              <label htmlFor="request">想怎么处理？</label>
              <div className="request-input">
                <input
                  id="request"
                  value={input}
                  disabled={busy}
                  onChange={(event) => setInput(event.target.value)}
                  placeholder={
                    host.info.kind === 'text' ? '例如：把字放大一点' : '例如：算一下合计'
                  }
                  maxLength={300}
                  autoComplete="off"
                />
                <button type="submit" disabled={busy || !input.trim()} aria-label="理解这句话">
                  <ArrowRight size={18} />
                </button>
              </div>
            </form>
            {hint && (
              <p className="info-message" role="status" ref={hintRef}>
                <CircleHelp size={18} />
                {hint}
              </p>
            )}
            {busy && findingFeedback?.status !== 'locating' && (
              <div className="working" role="status">
                <LoaderCircle className="spin" size={19} />
                正在处理，请稍等…
              </div>
            )}
            {formContext && (
              <div ref={formRef}>
                <FeatureForms
                  key={`${formContext.feature.id}-${formContext.selection.revision}`}
                  context={formContext}
                  hostId={host.info.id}
                  initialParameters={formReview?.parameters}
                  busy={busy}
                  onSubmit={submitForm}
                  onBidDiagnostic={
                    import.meta.env.DEV && formContext.bidBoundaryToken
                      ? (event) =>
                          recordBidBoundaryBusiness(
                            host,
                            formContext.feature.id,
                            formContext.selection.documentName,
                            {
                              ...event,
                              sessionToken: formContext.bidBoundaryToken,
                              readSnapshot: formContext.selection,
                              historyCount: runner.history.length,
                              canUndo: runner.canUndo,
                            },
                          )
                      : undefined
                  }
                  onCancel={() => {
                    setFormContext(undefined);
                    setFormReview(undefined);
                  }}
                />
              </div>
            )}
            {preview && (
              <section className="preview-card" aria-label="操作预览" ref={previewCardRef}>
                <span className="eyebrow">先看一眼，再继续</span>
                <h2 tabIndex={-1} ref={previewRef}>
                  {preview.title}
                </h2>
                <p className="preview-target">{preview.target}</p>
                <p>{preview.summary}</p>
                {!!preview.previewDetails?.length && (
                  <details className="preview-detail-list">
                    <summary>
                      {preview.changesDocument ? '查看逐段变更' : '查看逐段建议'}（
                      {preview.previewDetails.length}）
                    </summary>
                    <ol>
                      {preview.previewDetails.map((detail) => (
                        <li key={detail.id}>
                          <strong>{detail.label}</strong>
                          <span>{detail.description}</span>
                        </li>
                      ))}
                    </ol>
                  </details>
                )}
                <div className="preview-buttons">
                  <button className="primary-button" disabled={busy} onClick={confirm}>
                    {preview.confirmLabel ?? (preview.changesDocument ? '确认修改' : '查看结果')}
                    <ArrowRight size={17} />
                  </button>
                  <button
                    className="secondary-button"
                    disabled={busy}
                    onClick={() => {
                      runner.cancel(preview.id, 'defer');
                      setPreview(undefined);
                      setFormReview(undefined);
                    }}
                  >
                    先不做
                  </button>
                  {formReview && (
                    <button
                      className="secondary-button"
                      disabled={busy}
                      onClick={() => {
                        runner.cancel(preview.id, 'return-edit');
                        if (formReview.context.bidBoundaryToken)
                          recordBidBoundaryBusiness(
                            host,
                            formReview.context.feature.id,
                            formReview.context.selection.documentName,
                            {
                              stage: 'return-edit',
                              sessionToken: formReview.context.bidBoundaryToken,
                              taskId: preview.id,
                              parameters: formReview.parameters,
                              readSnapshot: formReview.context.selection,
                              historyCount: runner.history.length,
                              canUndo: runner.canUndo,
                            },
                          );
                        setPreview(undefined);
                        setFormContext(formReview.context);
                      }}
                    >
                      返回修改
                    </button>
                  )}
                </div>
              </section>
            )}
            {result && (
              <div className="result-card" role="status" ref={resultRef}>
                <Check size={22} />
                <div>
                  <strong>
                    {result.outcome === 'guidance'
                      ? '请在原软件继续操作'
                      : result.outcome === 'cancelled'
                        ? '已取消'
                        : result.outcome === 'download'
                          ? '已交给浏览器下载'
                          : '完成了'}
                  </strong>
                  <p>{result.message}</p>
                  {result.location && <p>结果：{result.location}</p>}
                  {!!result.actions?.length && (
                    <div className="preview-buttons">
                      {result.actions.map((action) => (
                        <button
                          className="secondary-button"
                          type="button"
                          key={action.id}
                          disabled={busy}
                          onClick={() => void perform(() => runner.openResult(action.id))}
                        >
                          {action.label}
                        </button>
                      ))}
                    </div>
                  )}
                  {!!result.findings?.length && (
                    <ol className="finding-list">
                      {result.findings.map((finding) => (
                        <li key={finding.id}>
                          <span>
                            <strong>{finding.label}</strong>
                            {finding.sourceExcerpt && <q>{finding.sourceExcerpt}</q>}
                            <span>{finding.description}</span>
                          </span>
                          {host.locate && host.info.capabilities.includes('selection.locate') && (
                            <button
                              type="button"
                              className="secondary-button"
                              aria-current={
                                findingFeedback?.finding === finding &&
                                findingFeedback.status === 'located'
                                  ? 'true'
                                  : undefined
                              }
                              aria-disabled={busy}
                              onClick={() => {
                                if (!busy) void locateFinding(finding);
                              }}
                            >
                              {findingFeedback?.finding === finding
                                ? findingFeedback.status === 'located'
                                  ? '已定位'
                                  : '定位中'
                                : '定位'}
                              <span className="sr-only">{finding.label}</span>
                            </button>
                          )}
                        </li>
                      ))}
                    </ol>
                  )}
                </div>
                <button
                  className="icon-button"
                  aria-label="收起结果"
                  disabled={busy}
                  onClick={() => {
                    setFindingFeedback(undefined);
                    setResult(undefined);
                  }}
                >
                  <X size={16} />
                </button>
              </div>
            )}
            {error && (
              <div className="error-card" role="alert" ref={errorRef}>
                <CircleHelp size={20} />
                <div>
                  <p>{error}</p>
                  {formReview && !formContext && !preview && (
                    <button
                      type="button"
                      className="secondary-button"
                      disabled={busy}
                      onClick={reopenFailedForm}
                    >
                      返回修改已填内容
                    </button>
                  )}
                </div>
              </div>
            )}
            <FeatureBrowser
              features={visibleFeatures}
              busy={busy}
              unavailableReason={(feature) => registry.unavailableReason(feature, host.info)}
              onPrepare={(id) => void prepare(id)}
              onOpenBatchTool={() => {
                if (preview) runner.cancel(preview.id);
                setPreview(undefined);
                setResult(undefined);
                setFormContext(undefined);
                setFormReview(undefined);
                setBatchToolOpen(true);
              }}
            />
            {batchToolOpen && (
              <SheetBatchTool busy={busy} onClose={() => setBatchToolOpen(false)} />
            )}
            <DocumentTemplateTool
              busy={busy}
              onBusyChange={setBusy}
              fontHost={host.info.id === 'wps' ? 'WPS 文字' : 'Word'}
              checkFonts={host.checkTemplateFonts}
            />
            <button
              className="undo-button"
              disabled={busy || !runner.canUndo}
              onClick={() => void undo()}
            >
              <Undo2 size={18} />
              恢复上一次修改
            </button>
            <details className="activity">
              <summary>
                <History size={16} />
                刚才做过的事<span>{runner.history.length}</span>
              </summary>
              {runner.history.length ? (
                <ol>
                  {runner.history.map((entry) => (
                    <li key={entry.id}>
                      <span>{entry.title}</span>
                      <time>
                        {new Date(entry.time).toLocaleTimeString('zh-CN', {
                          hour: '2-digit',
                          minute: '2-digit',
                        })}
                      </time>
                    </li>
                  ))}
                </ol>
              ) : (
                <p>完成任务后，会在这里留下记录。</p>
              )}
            </details>
          </div>
          <footer className="assistant-footer">
            <ShieldCheck size={16} />
            <span>{isDemo ? '操作前先预览，格式修改可恢复' : '操作前先确认选中的范围'}</span>
          </footer>
        </aside>
      </main>
      {isDemo && (
        <footer className="site-footer">
          <span>小帮手 · 让日常办公更简单</span>
          <span>文字与表格，共用一个熟悉的助手</span>
        </footer>
      )}
    </div>
  );
}
