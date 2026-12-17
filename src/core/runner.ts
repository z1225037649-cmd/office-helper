import type {
  ActionPlan,
  ActivityEntry,
  ChangeReceipt,
  FeatureParameters,
  HostAdapter,
  PreparedTask,
  ReportFinding,
  SelectionSnapshot,
  TaskResult,
} from './contracts';
import { isExtendedPlan } from './contracts';
import { headingSelectionDiagnostic } from './document-style-diagnostic';
import { HelperError, UndoReadbackMismatch } from './errors';
import { validateExtendedPlan } from './extended-actions';
import { FeatureRegistry } from './registry';
import { assertSameSelection, assertSelectionLimit } from './selection';
import { isExcelSelectionReadUnavailable } from './selection-read-failure';
import { validateTextPlan } from './text-format';
import {
  BID_BOUNDARY_FEATURE,
  captureBidBoundaryToken,
  readBidBoundarySelection,
  recordBidBoundaryBusiness,
  type BidBoundaryToken,
} from '../dev/bid-boundary';

interface PendingTask {
  view: PreparedTask;
  selection: SelectionSnapshot;
  plan: ActionPlan;
  featureId: string;
  bidBoundaryToken?: BidBoundaryToken;
}

/** 界面、快捷按钮和未来的 AI 都经由同一个执行入口。 */
export class TaskRunner {
  private busy = false;
  private readonly pending = new Map<string, PendingTask>();
  private receipt?: ChangeReceipt;
  private entries: ActivityEntry[] = [];
  private report?: { selection: SelectionSnapshot; findings: ReportFinding[] };
  private resultActions = new Set<string>();

  constructor(
    readonly host: HostAdapter,
    readonly registry: FeatureRegistry,
  ) {}

  get history(): readonly ActivityEntry[] {
    return [...this.entries];
  }
  get canUndo(): boolean {
    return !!this.receipt?.canUndo;
  }

  async prepare(
    featureId: string,
    parameters?: FeatureParameters,
    expectedSelection?: SelectionSnapshot,
  ): Promise<PreparedTask> {
    return this.exclusive(async () => {
      const bidBoundaryToken =
        import.meta.env.DEV && featureId === BID_BOUNDARY_FEATURE
          ? captureBidBoundaryToken(this.host, featureId)
          : undefined;
      const feature = this.registry.get(featureId);
      const reason = this.registry.unavailableReason(feature, this.host.info);
      if (reason) throw new HelperError('UNAVAILABLE', reason);
      const selection = await readBidBoundarySelection(
        this.host,
        featureId,
        'prepare',
        feature.readOptions,
      );
      if (expectedSelection) assertSameSelection(expectedSelection, selection);
      assertSelectionLimit(selection);
      if (!feature.kinds.includes(selection.kind))
        throw new HelperError('UNAVAILABLE', '当前文件类型已改变，请重新打开助手。');
      if (bidBoundaryToken)
        recordBidBoundaryBusiness(this.host, featureId, selection.documentName, {
          sessionToken: bidBoundaryToken,
          stage: 'prepare-input',
          parameters,
          readSnapshot: selection,
        });
      const { summary, plan, confirmLabel, previewDetails } = feature.prepare(
        structuredClone(selection),
        parameters,
      );
      this.validatePlan(plan, selection);
      if (
        previewDetails !== undefined &&
        (!Array.isArray(previewDetails) ||
          previewDetails.length > 1500 ||
          previewDetails.some(
            (detail) =>
              !detail ||
              typeof detail.id !== 'string' ||
              !detail.id ||
              typeof detail.label !== 'string' ||
              !detail.label.trim() ||
              detail.label.length > 160 ||
              typeof detail.description !== 'string' ||
              detail.description.length > 500,
          ) ||
          new Set(previewDetails.map(({ id }) => id)).size !== previewDetails.length)
      )
        throw new HelperError('INVALID_PLAN', '预览明细无效，请重新检查。');
      const view: PreparedTask = Object.freeze({
        id: crypto.randomUUID(),
        title: feature.title,
        target: `${selection.documentName} · ${selection.targetLabel}`,
        summary,
        ...(previewDetails?.length ? { previewDetails: structuredClone(previewDetails) } : {}),
        changesDocument: plan.type !== 'report',
        ...(confirmLabel ? { confirmLabel } : {}),
      });
      // 单一待确认任务使旧预览无法被再次执行，也限制内存占用。
      this.pending.clear();
      this.report = undefined;
      this.resultActions.clear();
      const pendingBefore = !!bidBoundaryToken && this.pending.has(view.id);
      this.pending.set(view.id, {
        view,
        featureId,
        selection: structuredClone(selection),
        plan: structuredClone(plan),
        ...(bidBoundaryToken ? { bidBoundaryToken } : {}),
      });
      if (bidBoundaryToken && plan.type === 'report')
        recordBidBoundaryBusiness(this.host, featureId, selection.documentName, {
          sessionToken: bidBoundaryToken,
          stage: 'prepared',
          parameters,
          preparedTask: view,
          plan,
          taskId: view.id,
          pendingBefore,
          pendingAfter: this.pending.has(view.id),
          readSnapshot: selection,
          historyCount: this.entries.length,
          canUndo: this.canUndo,
        });
      return view;
    });
  }

  cancel(id: string, reason: 'cancel' | 'return-edit' | 'defer' = 'cancel'): void {
    const task = import.meta.env.DEV ? this.pending.get(id) : undefined;
    const pendingBefore = !!task?.bidBoundaryToken && this.pending.has(id);
    this.pending.delete(id);
    if (task?.bidBoundaryToken)
      recordBidBoundaryBusiness(this.host, task.featureId, task.selection.documentName, {
        sessionToken: task.bidBoundaryToken,
        stage: 'pending-cancelled',
        taskId: id,
        reason,
        pendingBefore,
        pendingAfter: this.pending.has(id),
        historyCount: this.entries.length,
        canUndo: this.canUndo,
      });
  }

  async execute(id: string): Promise<TaskResult> {
    return this.exclusive(async () => {
      const task = this.pending.get(id);
      if (!task) throw new HelperError('EXPIRED_TASK', '这次预览已经结束，请重新选择功能。');
      const pendingBefore = !!task.bidBoundaryToken && this.pending.has(id);
      this.pending.delete(id);
      const feature = this.registry.get(task.featureId);
      const reason = this.registry.unavailableReason(feature, this.host.info);
      if (reason) throw new HelperError('UNAVAILABLE', reason);
      this.validatePlan(task.plan, task.selection);
      let current: SelectionSnapshot;
      try {
        // This is the execute preflight: apply has not been called and the
        // pending preview was already consumed. Do not widen this catch to any
        // operation that could have queued a native mutation.
        current = await readBidBoundarySelection(
          this.host,
          task.featureId,
          'execute-preflight',
          feature.readOptions,
        );
      } catch (error) {
        if (
          this.host.info.id === 'office' &&
          this.host.info.kind === 'sheet' &&
          task.selection.kind === 'sheet' &&
          isExcelSelectionReadUnavailable(error)
        )
          throw new HelperError(
            'STALE_SELECTION',
            '当前选区无法核验，本次尚未执行。请回到原文件，重新选择单一区域并重新预览。',
          );
        throw error;
      }
      if (task.bidBoundaryToken)
        recordBidBoundaryBusiness(this.host, task.featureId, current.documentName, {
          sessionToken: task.bidBoundaryToken,
          stage: 'execute-preflight',
          taskId: id,
          pendingBefore,
          pendingAfter: this.pending.has(id),
          readSnapshot: current,
        });
      try {
        assertSameSelection(task.selection, current);
      } catch (error) {
        if (
          import.meta.env.DEV &&
          this.host.info.id === 'office' &&
          task.plan.type === 'text.documentStyles' &&
          error instanceof HelperError &&
          error.code === 'STALE_SELECTION'
        )
          throw new HelperError(
            error.code,
            error.message +
              headingSelectionDiagnostic(task.selection, current, 'runner-pre-execute'),
          );
        throw error;
      }
      let message: string;
      let outcome: TaskResult['outcome'] = 'completed';
      let location: string | undefined;
      let findings: ReportFinding[] | undefined;
      let actions: TaskResult['actions'];
      if (task.plan.type === 'report') {
        message = task.plan.message;
        outcome = task.plan.outcome ?? 'completed';
        findings = task.plan.findings;
        this.report = findings?.length
          ? { selection: structuredClone(task.selection), findings: structuredClone(findings) }
          : undefined;
      } else {
        // 写入开始即作废旧恢复入口，避免部分失败时误恢复更早的操作。
        const changesSource = !task.plan.type.startsWith('document.');
        const previousReceipt = this.receipt;
        if (changesSource) this.receipt = undefined;
        const receipt = await this.host.apply(task.plan, task.selection);
        if (changesSource || receipt.canUndo) {
          this.receipt =
            receipt.canUndo && this.host.info.capabilities.includes('history.undo')
              ? receipt
              : undefined;
        }
        message = receipt.message;
        outcome = receipt.outcome ?? 'completed';
        location = receipt.location;
        actions = receipt.actions
          ?.slice(0, 3)
          .map((action) => ({ id: action.id, label: action.label }));
        this.resultActions = new Set(actions?.map((action) => action.id));
        if (changesSource && !receipt.canUndo && outcome !== 'completed')
          this.receipt = previousReceipt;
      }
      if (outcome === 'completed')
        this.entries = [
          {
            id,
            featureId: feature.id,
            title: feature.title,
            status: 'completed' as const,
            time: Date.now(),
          },
          ...this.entries,
        ].slice(0, 20);
      const result: TaskResult = {
        message,
        canUndo: this.canUndo,
        outcome,
        location,
        findings,
        actions,
      };
      if (task.bidBoundaryToken)
        recordBidBoundaryBusiness(this.host, task.featureId, current.documentName, {
          sessionToken: task.bidBoundaryToken,
          stage: 'executed',
          taskId: id,
          result,
          historyCount: this.entries.length,
          canUndo: result.canUndo,
          pendingBefore: this.pending.has(id),
          pendingAfter: this.pending.has(id),
          readSnapshot: current,
        });
      return result;
    });
  }

  async openResult(actionId: string): Promise<void> {
    return this.exclusive(async () => {
      if (!this.resultActions.has(actionId) || !this.host.openResult)
        throw new HelperError('EXPIRED_TASK', '结果入口已失效，请重新导出后打开。');
      await this.host.openResult(actionId);
    });
  }

  async locate(findingId: string): Promise<void> {
    return this.exclusive(async () => {
      const report = this.report;
      const finding = report?.findings.find((item) => item.id === findingId);
      if (
        !report ||
        !finding ||
        !this.host.locate ||
        !this.host.info.capabilities.includes('selection.locate')
      ) {
        throw new HelperError('EXPIRED_TASK', '这条检查结果已失效，请重新检查后定位。');
      }
      await this.host.locate(structuredClone(report.selection), finding.row, finding.column);
      this.pending.clear();
    });
  }

  async undo(): Promise<void> {
    return this.exclusive(async () => {
      if (!this.receipt?.canUndo || !this.host.info.capabilities.includes('history.undo')) {
        throw new HelperError('UNAVAILABLE', '目前没有可以恢复的修改。');
      }
      try {
        await this.host.undo(this.receipt);
      } catch (error) {
        if (
          error instanceof HelperError &&
          (error.code === 'EXPIRED_TASK' ||
            error.code === 'INVALID_PLAN' ||
            error instanceof UndoReadbackMismatch)
        )
          this.receipt = undefined;
        throw error;
      }
      this.receipt = undefined;
      this.pending.clear();
      this.entries = [
        {
          id: crypto.randomUUID(),
          featureId: 'history.undo',
          title: '恢复上一次修改',
          status: 'restored' as const,
          time: Date.now(),
        },
        ...this.entries,
      ].slice(0, 20);
    });
  }

  private validatePlan(plan: ActionPlan, selection: SelectionSnapshot): void {
    if (
      plan.type === 'document.exportPdf' &&
      plan.mode === 'printCopy' &&
      (this.host.info.id !== 'wps' || this.host.info.kind !== 'sheet' || selection.kind !== 'sheet')
    )
      throw new HelperError(
        'UNAVAILABLE',
        '独立打印副本目前仅支持 WPS 表格；请改用普通 PDF 导出。',
      );
    if (plan.type === 'report') {
      if (typeof plan.message !== 'string' || !plan.message.trim())
        throw new HelperError('INVALID_PLAN', '检查结果无效，请重新检查。');
      const ids = new Set<string>();
      if (plan.findings !== undefined) {
        if (!Array.isArray(plan.findings) || plan.findings.length > 200)
          throw new HelperError('INVALID_PLAN', '检查结果过多，请缩小范围。');
        for (const finding of plan.findings) {
          const textParagraphs = selection.documentTextParagraphs ?? selection.documentParagraphs;
          const sheetRows = selection.values;
          const textFinding = !!textParagraphs;
          if (
            typeof finding.id !== 'string' ||
            !finding.id ||
            ids.has(finding.id) ||
            typeof finding.label !== 'string' ||
            typeof finding.description !== 'string' ||
            !Number.isInteger(finding.row) ||
            !Number.isInteger(finding.column) ||
            finding.row < 0 ||
            finding.column < 0 ||
            (textFinding
              ? finding.column !== 0 ||
                finding.row >= textParagraphs.length ||
                typeof finding.sourceExcerpt !== 'string' ||
                finding.sourceExcerpt.length > 500 ||
                typeof finding.category !== 'string' ||
                typeof finding.status !== 'string' ||
                !Number.isSafeInteger(finding.startOffset) ||
                !Number.isSafeInteger(finding.endOffset) ||
                finding.startOffset! < 0 ||
                finding.endOffset! < finding.startOffset! ||
                finding.endOffset! > (textParagraphs[finding.row]?.text.length ?? 0)
              : finding.row >= (sheetRows?.length ?? 0) ||
                finding.column >= (sheetRows?.[finding.row]?.length ?? 0))
          ) {
            throw new HelperError('INVALID_PLAN', '检查结果的位置无效，请重新检查。');
          }
          ids.add(finding.id);
        }
      }
      return;
    }
    if (isExtendedPlan(plan)) validateExtendedPlan(plan);
    else validateTextPlan(plan);
    if (!this.host.info.capabilities.includes(plan.type))
      throw new HelperError('UNAVAILABLE', '当前版本暂不能执行这个格式操作。');
  }

  private async exclusive<T>(operation: () => Promise<T>): Promise<T> {
    if (this.busy) throw new HelperError('BUSY', '正在处理上一步，请稍等。');
    this.busy = true;
    try {
      return await operation();
    } finally {
      this.busy = false;
    }
  }
}
