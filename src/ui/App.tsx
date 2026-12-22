import {
  Component,
  lazy,
  Suspense,
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type ComponentType,
  type ReactNode,
} from 'react';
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
  HostAdapter,
  PreparedTask,
  ReportFinding,
  SelectionSnapshot,
  SelectionSummary,
  TaskResult,
  UndoEntry,
} from '../core/contracts';
import { HelperError, UnchangedFormatError, userMessage } from '../core/errors';
import { selectionKey } from '../core/selection';
import { reopenBidDraft } from '../features/bid-checklist/draft';
import { DemoDocument } from './DemoDocument';
import { FeatureBrowser } from './FeatureBrowser';
import { FeatureForms, type FeatureFormContext } from './FeatureForms';
import { MockAdapter } from '../adapters/mock/adapter';
import { WpsHeadingDiagnostic } from './WpsHeadingDiagnostic';
import {
  BeginnerGuide,
  ConfigBackupPanel,
  EnvironmentCheck,
  RecentFiles,
  UndoHistory,
} from './AssistantSupport';
import { WorkflowControls } from './WorkflowControls';
import { resolveWorkflow, type WorkflowStep } from '../services/workflows';
import { sheetWorkflowKind } from '../features/sheet-tools/workflow-intent';
import { BidBoundaryAcceptance } from './BidBoundaryAcceptance';
import {
  BID_BOUNDARY_FEATURE,
  captureBidBoundaryToken,
  readBidBoundarySelection,
  recordBidBoundaryBusiness,
} from '../dev/bid-boundary';

type PanelLoader<P extends object> = () => Promise<{ default: ComponentType<P> }>;

class PanelErrorBoundary extends Component<
  { children: ReactNode; onRetry: () => void },
  { error?: Error }
> {
  state: { error?: Error } = {};

  static getDerivedStateFromError(error: Error) {
    return { error };
  }

  render() {
    if (this.state.error) {
      return (
        <div role="alert" className="support-panel-error">
          <p>工具暂时无法加载。此页中的其他内容和结果仍然可用。</p>
          <button className="secondary-button" onClick={this.props.onRetry}>
            重新打开此工具
          </button>
        </div>
      );
    }
    return this.props.children;
  }
}

function FocusPanel({ selector }: { selector: string }) {
  const ref = useRef<HTMLSpanElement>(null);
  useLayoutEffect(() => {
    const wrapper = ref.current?.parentElement;
    const target = wrapper?.querySelector<HTMLElement>(selector);
    if (target) {
      if (!target.matches('summary, button, input, select, textarea, a[href]'))
        target.tabIndex = -1;
      target.focus();
    }
  }, [selector]);
  return <span ref={ref} aria-hidden="true" hidden />;
}

function RetryablePanel<P extends object>({
  load,
  panelProps,
  loadingLabel,
  focusSelector,
}: {
  load: PanelLoader<P>;
  panelProps: P;
  loadingLabel: string;
  focusSelector: string;
}) {
  const [attempt, setAttempt] = useState(0);
  const Panel = useMemo(() => lazy(load), [load, attempt]);
  return (
    <PanelErrorBoundary key={attempt} onRetry={() => setAttempt((value) => value + 1)}>
      <Suspense fallback={<p>{loadingLabel}</p>}>
        <Panel {...panelProps} />
        <FocusPanel selector={focusSelector} />
      </Suspense>
    </PanelErrorBoundary>
  );
}

const importWordTools: PanelLoader<{ busy: boolean; autoOpen: boolean }> = async () => ({
  default: (await import('./WordTools')).WordTools,
});
const importBidTools: PanelLoader<{ busy: boolean; autoOpen: boolean }> = async () => ({
  default: (await import('./BidTools')).BidTools,
});
const importFileTools: PanelLoader<{ busy: boolean }> = async () => ({
  default: (await import('./FileTools')).FileTools,
});
const importSheetBatchTool: PanelLoader<{
  busy: boolean;
  onClose: () => void;
  workflow?: string;
}> = async () => ({
  default: (await import('./SheetBatchTool')).SheetBatchTool,
});
const importDocumentTemplateTool: PanelLoader<{
  busy: boolean;
  onBusyChange: (busy: boolean) => void;
  fontHost?: 'Word' | 'WPS 文字';
  checkFonts?: HostAdapter['checkTemplateFonts'];
  autoOpen: boolean;
}> = async () => ({
  default: (await import('./DocumentTemplateTool')).DocumentTemplateTool,
});

function DocumentPanels({
  busy,
  setBusy,
  fontHost,
  checkFonts,
}: {
  fontHost?: 'Word' | 'WPS 文字';
  checkFonts?: HostAdapter['checkTemplateFonts'];
  busy: boolean;
  setBusy: (busy: boolean) => void;
}) {
  const [loadWordTools, setLoadWordTools] = useState(false);
  const [loadBidTools, setLoadBidTools] = useState(false);
  const [loadDocumentTemplateTool, setLoadDocumentTemplateTool] = useState(false);
  return (
    <section className="scenario-group" aria-label="标书与 Word 工具">
      <h2>标书与 Word 工具</h2>
      <p className="scenario-description">
        导入文档，统一排版、核对标书、检查交标残留，另存处理后的副本。
      </p>
      {loadWordTools ? (
        <RetryablePanel
          load={importWordTools}
          panelProps={{ busy, autoOpen: true }}
          loadingLabel="正在加载文档工具…"
          focusSelector=".word-tools > summary"
        />
      ) : (
        <button className="secondary-button" disabled={busy} onClick={() => setLoadWordTools(true)}>
          Word 文档工具
        </button>
      )}
      {loadBidTools ? (
        <RetryablePanel
          load={importBidTools}
          panelProps={{ busy, autoOpen: true }}
          loadingLabel="正在加载标书工具…"
          focusSelector=".bid-tools.feature-form > summary"
        />
      ) : (
        <button className="secondary-button" disabled={busy} onClick={() => setLoadBidTools(true)}>
          标书核对与响应表
        </button>
      )}
      {loadDocumentTemplateTool ? (
        <RetryablePanel
          load={importDocumentTemplateTool}
          panelProps={{
            busy,
            onBusyChange: setBusy,
            fontHost,
            checkFonts,
            autoOpen: true,
          }}
          loadingLabel="正在加载模板工具…"
          focusSelector=".document-template-tool > summary"
        />
      ) : (
        <button
          className="secondary-button"
          disabled={busy}
          onClick={() => setLoadDocumentTemplateTool(true)}
        >
          DOCX 模板工具
        </button>
      )}
    </section>
  );
}

function LocalFilePanel({ busy }: { busy: boolean }) {
  const [loadFiles, setLoadFiles] = useState(false);
  return (
    <details
      className="support-panel"
      onToggle={(e) => {
        if (e.currentTarget.open) setLoadFiles(true);
      }}
    >
      <summary>PDF、图片识别与文件处理</summary>
      {loadFiles && (
        <RetryablePanel
          load={importFileTools}
          panelProps={{ busy }}
          loadingLabel="正在加载本机文件工具…"
          focusSelector=":scope > summary"
        />
      )}
    </details>
  );
}

export function LocalFilesApp({ reconnect }: { reconnect?: () => void }) {
  const [busy, setBusy] = useState(false);
  const [batch, setBatch] = useState(false);
  return (
    <div className="app native-mode">
      <main className="app-layout">
        <div className="assistant-panel">
          <div className="assistant-top">
            <div>
              <Leaf size={18} />
              <strong>本机文件工具</strong>
            </div>
            {reconnect && (
              <button className="support-link" disabled={busy} onClick={reconnect}>
                重新连接插件
              </button>
            )}
          </div>
          <div className="assistant-body">
            <div className="welcome">
              <p>选择电脑上的文件进行处理，结果会另存为副本。</p>
            </div>
            <section className="scenario-callout" aria-label="当前 WPS 快修">
              <h2>当前 WPS 快修</h2>
              <p>在 WPS 的“小帮手”侧栏中选中内容，可调整格式、写入公式和清洗金额。</p>
            </section>
            <DocumentPanels busy={busy} setBusy={setBusy} />
            <section className="scenario-group" aria-label="财务清洗与对账">
              <h2>财务清洗与对账</h2>
              <p className="scenario-description">
                导入流水、报销表和电子发票，预览清洗、分类与对账结果。
              </p>
              {batch ? (
                <RetryablePanel
                  load={importSheetBatchTool}
                  panelProps={{ busy, onClose: () => setBatch(false) }}
                  loadingLabel="正在加载表格工具…"
                  focusSelector=".sheet-batch-heading h2"
                />
              ) : (
                <button
                  className="secondary-button sheet-tool-entry"
                  disabled={busy}
                  onClick={() => setBatch(true)}
                >
                  批量合并、对账与高级表格工具
                </button>
              )}
            </section>
            <LocalFilePanel busy={busy} />
            <RecentFiles busy={busy} />
            <ConfigBackupPanel busy={busy} />
            <EnvironmentCheck local />
          </div>
        </div>
      </main>
    </div>
  );
}

interface ActiveWorkflow {
  steps: WorkflowStep[];
  index: number;
  documentId: string;
  previousRole?: WorkflowStep['selectionRole'];
  previousTarget?: string;
  matchingFormat?: string;
  skipped: number[];
}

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
  const batchRef = useRef<HTMLDivElement>(null);
  const [batchRequest, setBatchRequest] = useState('');
  const [workflow, setWorkflow] = useState<ActiveWorkflow>();
  const currentStep = workflow?.steps[workflow.index];
  const workflowRef = useRef<HTMLElement>(null);
  const [nativeFiles, setNativeFiles] = useState<TaskResult[]>([]);
  const [skipBackupId, setSkipBackupId] = useState<string>();
  const offerBackup =
    !!preview &&
    runner.changesSource(preview.id) &&
    (runner.canBackupFile || runner.reusesFileBackup(preview.id));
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
            : currentStep && !result
              ? workflowRef.current
              : result
                ? resultRef.current
                : null;
    if (preview && !error) previewRef.current?.focus({ preventScroll: true });
    if (formContext && !preview && !error)
      formRef.current?.querySelector<HTMLInputElement>('input')?.focus({ preventScroll: true });
    feedback?.scrollIntoView({ block: 'nearest' });
  }, [busy, error, findingFeedback, formContext, hint, preview, result, currentStep]);

  useEffect(() => {
    if (batchToolOpen) batchRef.current?.scrollIntoView({ block: 'start' });
  }, [batchToolOpen, batchRequest]);

  async function openForm(id: string, step?: WorkflowStep, documentId?: string) {
    const feature = registry.get(id);
    const bidBoundaryToken =
      import.meta.env.DEV && id === BID_BOUNDARY_FEATURE
        ? captureBidBoundaryToken(host, id)
        : undefined;
    const current = await readBidBoundarySelection(host, id, 'form-entry', feature.readOptions);
    if (documentId && current.documentId !== documentId)
      throw new HelperError('STALE_SELECTION', '文件已切换，请在原文件继续流程，或重新输入指令。');
    const context = {
      feature,
      selection: current,
      ...(bidBoundaryToken ? { bidBoundaryToken } : {}),
    };
    setFormContext(context);
    let parameters = step?.parameters;
    const header = step?.requiredHeader;
    if (header) {
      const columns =
        current.values?.[0]?.flatMap((value, index) => {
          const name = String(value).normalize('NFKC').trim().toLowerCase();
          const matches =
            header === '电话'
              ? /^(?:联系电话|手机号码?|手机号|电话号(?:码)?|电话|手机|联系方式|联系手机|联系电话号码)$/u.test(
                  name,
                )
              : name === header.normalize('NFKC').toLowerCase();
          return matches ? [index] : [];
        }) ?? [];
      if (columns.length === 1) {
        parameters = {
          duplicates: {
            keyColumns: [],
            requiredColumns: columns,
            trimWhitespace: true,
            ignoreCase: false,
            hasHeader: true,
          },
        };
        setHint(`已按首行表头选好${header}必填列，请核对后预览。`);
      } else setHint(`请选中带表头的范围，核对哪一列需要填写${header}，并勾选为必填列。`);
    }
    if (parameters) setFormReview({ context, parameters });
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

  function prepare(id: string) {
    return perform(async () => {
      setWorkflow(undefined);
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

  function advanceWorkflow() {
    if (!workflow) return;
    const { index, steps, matchingFormat, skipped } = workflow;
    if (index + 1 === steps.length) {
      setWorkflow(undefined);
      if (matchingFormat) setHint('最后一步的格式已符合要求，流程已结束。');
      return;
    }
    setWorkflow({
      ...workflow,
      index: index + 1,
      skipped: matchingFormat ? [...skipped, index] : skipped,
      matchingFormat: undefined,
      ...(currentStep?.selectionRole && selection
        ? { previousRole: currentStep.selectionRole, previousTarget: textTarget(selection) }
        : {}),
    });
  }

  function confirm() {
    if (!preview) return;
    const id = preview.id;
    setPreview(undefined);
    void perform(async () => {
      const outcome = await runner.execute(id, { backupFile: offerBackup && id !== skipBackupId });
      setFormReview(undefined);
      setResult(outcome);
      if (outcome.location && outcome.actions?.length)
        setNativeFiles((previous) =>
          [outcome, ...previous].slice(0, host.info.id === 'wps' ? 1 : 3),
        );
      if (outcome.outcome === 'guidance' || outcome.outcome === 'cancelled') setWorkflow(undefined);
      else advanceWorkflow();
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

  function textTarget(value: SelectionSnapshot) {
    return JSON.stringify([value.targetId, value.text]);
  }

  async function previewStep(step: WorkflowStep, documentId?: string) {
    setResult(undefined);
    setFormReview(undefined);
    setWorkflow((active) =>
      active?.matchingFormat ? { ...active, matchingFormat: undefined } : active,
    );
    const feature = registry.get(step.featureId);
    if (feature.form) return openForm(feature.id, step, documentId);
    if (isDemo && step.selectionRole === '正文')
      throw new HelperError(
        'UNAVAILABLE',
        '示例文档只选中了标题。请在 WPS 中选中正文后使用这一步。',
      );
    const current = documentId ? await host.readSelection(feature.readOptions) : undefined;
    if (current && current.documentId !== documentId)
      throw new HelperError('STALE_SELECTION', '文件已切换，请回到原文件继续，或重新安排流程。');
    if (
      current &&
      step.selectionRole &&
      workflow?.previousRole &&
      workflow.previousRole !== step.selectionRole &&
      textTarget(current) === workflow.previousTarget
    ) {
      throw new HelperError(
        'STALE_SELECTION',
        `当前仍选中上一步的${workflow.previousRole}，请先在文档中选中${step.selectionRole}，再预览。`,
      );
    }
    try {
      setPreview(await runner.prepare(feature.id, step.parameters, current));
    } catch (reason) {
      if (!current || !(reason instanceof UnchangedFormatError)) throw reason;
      setSelection(current);
      setWorkflow((active) => active && { ...active, matchingFormat: reason.message });
      return;
    }
    if (current && step.selectionRole) setSelection(current);
    else await refreshSelection();
  }

  function closeTask() {
    if (preview) runner.cancel(preview.id);
    setWorkflow(undefined);
    setPreview(undefined);
    setFormContext(undefined);
    setFormReview(undefined);
    setResult(undefined);
    setHint('');
    setError('');
  }

  function openBatch(request = '') {
    closeTask();
    setBatchRequest(request);
    setBatchToolOpen(true);
    batchRef.current?.scrollIntoView({ block: 'start' });
  }

  function undo(entry?: UndoEntry) {
    void perform(async () => {
      closeTask();
      try {
        await runner.undo(entry?.id);
      } catch (reason) {
        // A later conflict can leave earlier steps successfully restored.
        await refreshSelection().catch(() => setSelection(undefined));
        setError(`恢复未完成。${userMessage(reason)}`);
        return;
      }
      setResult({
        message: entry
          ? `已恢复 ${entry.steps} 步，回到“${entry.title}”之前。`
          : '已经恢复到上一次修改之前。',
        canUndo: runner.canUndo,
      });
      try {
        await refreshSelection();
      } catch {
        setSelection(undefined);
        setHint('已恢复修改。当前选区信息未能刷新，请重新选择要处理的内容。');
      }
    });
  }

  async function submitIntent(request = input) {
    await perform(async () => {
      closeTask();
      if (host.info.kind === 'sheet' && sheetWorkflowKind(request)) return openBatch(request);
      const available = visibleFeatures.filter(
        (feature) => !registry.unavailableReason(feature, host.info),
      );
      const response = await resolveWorkflow(request, available, intent);
      if (response.type === 'workflow') {
        const current = await host.readSelection();
        if (response.steps.length > 1 || response.steps[0]?.selectionRole)
          setWorkflow({
            steps: response.steps,
            index: 0,
            documentId: current.documentId,
            skipped: [],
          });
        if (response.steps[0]?.selectionRole) return;
        await previewStep(response.steps[0]!, current.documentId);
      } else if (response.type === 'match') {
        await previewStep({ ...response, input: request });
      } else if (response.type === 'choices') {
        setHint('请用“然后”连接每个操作，并写明数值，例如“加粗，然后行距设为1.5倍”。');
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
            {import.meta.env.DEV && host.info.kind === 'text' && host.info.id === 'wps' && (
              <BidBoundaryAcceptance
                host={host}
                documentName={displayedSelection?.documentName}
                busy={busy}
                onBusyChange={setBusy}
              />
            )}
            {import.meta.env.DEV && host.info.id === 'wps' && host.info.kind === 'text' && (
              <WpsHeadingDiagnostic host={host} busy={busy} onBusyChange={setBusy} />
            )}
            <BeginnerGuide
              sheet={host.info.kind === 'sheet'}
              busy={busy}
              onTry={() => void prepare('selection.inspect')}
            />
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
            <WorkflowControls
              busy={busy}
              input={input}
              onRun={(value) => {
                setInput(value);
                void submitIntent(value);
              }}
              onUse={(value) => {
                closeTask();
                setInput(value);
                document.getElementById('request')?.focus();
              }}
            />
            {workflow && (
              <section className="support-panel" aria-label="分步处理" ref={workflowRef}>
                <strong>
                  第 {workflow.index + 1} 步，共 {workflow.steps.length} 步
                </strong>
                <ol>
                  {workflow.steps.map((step, index) => (
                    <li
                      key={index}
                      aria-current={index === workflow.index ? 'step' : undefined}
                      className={
                        index === workflow.index
                          ? 'active-step'
                          : index < workflow.index
                            ? 'completed-step'
                            : ''
                      }
                    >
                      {workflow.skipped.includes(index)
                        ? '已符合 · '
                        : index < workflow.index
                          ? '已完成 · '
                          : ''}
                      {step.input}
                    </li>
                  ))}
                </ol>
                {currentStep?.selectionRole && !preview && (
                  <p>
                    请在原文档中选中{currentStep.selectionRole}，再预览本步。
                    {isDemo && '演示文档只能选中示例标题。'}
                  </p>
                )}
                {workflow.matchingFormat && <p role="status">{workflow.matchingFormat}</p>}
                <div className="preview-buttons">
                  {workflow.matchingFormat && (
                    <button className="primary-button" disabled={busy} onClick={advanceWorkflow}>
                      跳过本步
                    </button>
                  )}
                  {!preview && !formContext && (
                    <button
                      className="primary-button"
                      disabled={busy}
                      onClick={() =>
                        void perform(() =>
                          previewStep(workflow.steps[workflow.index]!, workflow.documentId),
                        )
                      }
                    >
                      预览第 {workflow.index + 1} 步
                    </button>
                  )}
                  <button className="secondary-button" disabled={busy} onClick={closeTask}>
                    结束流程
                  </button>
                </div>
              </section>
            )}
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
                    setWorkflow(undefined);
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
                {currentStep?.selectionRole && (
                  <p>
                    请核对所选{currentStep.selectionRole}“{selection?.text?.slice(0, 50)}
                    {(selection?.text?.length ?? 0) > 50 ? '…' : ''}”
                  </p>
                )}
                <p>{preview.summary}</p>
                {offerBackup && (
                  <label className="backup-option">
                    <input
                      type="checkbox"
                      disabled={busy}
                      checked={skipBackupId !== preview.id}
                      onChange={(e) => setSkipBackupId(e.target.checked ? undefined : preview.id)}
                    />
                    保留本组修改前的整份备份，最多 128 MB。同一文件连续修改沿用这份备份，
                    各步仍可独立恢复。可在“最近文件”取回；重新开始一组时替换上一份备份。
                    {host.info.id === 'wps' &&
                      '开始前有未保存修改时，需 WPS 支持可核对的副本接口。'}
                  </label>
                )}
                {host.info.id === 'wps' && !offerBackup && runner.changesSource(preview.id) && (
                  <p>当前 WPS 文件暂时无法整份备份。可先保存原稿，再重新预览。</p>
                )}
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
                      setWorkflow(undefined);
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
            <section className="scenario-group" aria-label="当前 WPS 快修">
              <h2>当前 WPS 快修</h2>
              <p className="scenario-description">
                {host.info.kind === 'text'
                  ? '处理当前选中的文字、段落与标题。'
                  : '向当前单元格写入公式，或清洗选区金额、调整列宽、定位重复记录。'}
              </p>
              <FeatureBrowser
                features={visibleFeatures}
                busy={busy}
                unavailableReason={(feature) => registry.unavailableReason(feature, host.info)}
                onPrepare={(id) => void prepare(id)}
                onOpenBatchTool={() => openBatch()}
              />
            </section>
            <DocumentPanels
              busy={busy}
              setBusy={setBusy}
              fontHost={
                host.info.id === 'wps' && host.info.kind === 'text' ? 'WPS 文字' : undefined
              }
              checkFonts={host.checkTemplateFonts}
            />
            <section className="scenario-group" aria-label="财务清洗与对账">
              <h2>财务清洗与对账</h2>
              <p className="scenario-description">
                导入流水、报销表和电子发票，预览清洗、分类与对账结果。
              </p>
              {!batchToolOpen && (
                <button
                  className="secondary-button sheet-tool-entry"
                  disabled={busy}
                  onClick={() => openBatch()}
                >
                  批量合并、对账与高级表格工具
                </button>
              )}
              {batchToolOpen && (
                <div ref={batchRef}>
                  <RetryablePanel
                    load={importSheetBatchTool}
                    panelProps={{
                      busy,
                      workflow: batchRequest,
                      onClose: () => setBatchToolOpen(false),
                    }}
                    loadingLabel="正在加载表格工具…"
                    focusSelector=".sheet-batch-heading h2"
                  />
                </div>
              )}
            </section>
            <LocalFilePanel busy={busy} />
            <RecentFiles
              runner={runner}
              native={nativeFiles}
              busy={busy}
              onOpen={(action) =>
                void perform(async () => {
                  if (host.openResult) await host.openResult(action);
                })
              }
              onClear={() => {
                runner.clearFileBackup();
                setNativeFiles([]);
              }}
            />
            <EnvironmentCheck host={host} connected={!!displayedSelection} busy={busy} />
            <ConfigBackupPanel busy={busy} />
            <button
              className="undo-button"
              disabled={busy || !runner.canUndo}
              onClick={() => undo()}
            >
              <Undo2 size={18} />
              恢复上一次修改
            </button>
            {runner.canUndo && (
              <UndoHistory entries={runner.undoHistory} busy={busy} onUndo={undo} />
            )}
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
