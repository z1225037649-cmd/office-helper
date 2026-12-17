import type {
  ActionPlan,
  ActivityEntry,
  ChangeReceipt,
  FeatureParameters,
  FileBackup,
  HostAdapter,
  PreparedTask,
  ReportFinding,
  SelectionReadOptions,
  SelectionSnapshot,
  TaskResult,
  UndoEntry,
} from './contracts';
import { isExtendedPlan, isSheetFinancePlan, MAX_UNDO_STEPS } from './contracts';
import { validateSheetFinancePlan } from '../features/sheet-finance/model';
import { HelperError, UndoReadbackMismatch, userMessage } from './errors';
import { validateExtendedPlan } from './extended-actions';
import { FeatureRegistry } from './registry';
import { assertSameSelection, assertSelectionLimit } from './selection';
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

interface RecoveryPoint {
  entry: Omit<UndoEntry, 'steps'>;
  receipt: ChangeReceipt;
  documentId: string;
}

function writesSource(plan: ActionPlan): boolean {
  return plan.type !== 'report' && !plan.type.startsWith('document.');
}

function recoveryScope(plan: ActionPlan): string {
  switch (plan.type) {
    case 'text.resize':
      return '选中文字的字号';
    case 'text.bold':
      return '选中文字的粗体状态';
    case 'text.cleanPunctuation':
      return '选中文字的标点与空格原文';
    case 'text.documentStyles':
      return `${plan.assignments.length} 个标题段落的样式`;
    case 'paragraph.center':
      return '所在段落的对齐方式';
    case 'paragraph.spacing':
      return '所在段落的行距';
    case 'paragraph.indent':
      return '所在段落的首行缩进';
    case 'sheet.autofit':
      return '选区涉及的整列列宽';
    case 'sheet.wrap':
      return '选区每格的自动换行属性';
    case 'sheet.header':
      return '选区首行各格的粗体状态';
    case 'sheet.print':
      return '打印区域、方向与缩放设置';
    case 'sheet.writeFormula':
      return '当前单元格的原值、公式和格式';
    case 'sheet.cleanValues':
      return '金额原值、公式、数字格式及涉及列的列宽';
    case 'sheet.cleanDates':
      return '日期原值、数字格式及涉及列的列宽';
    default:
      return '本次操作修改的属性';
  }
}

/** 界面、快捷按钮和未来的 AI 都经由同一个执行入口。 */
export class TaskRunner {
  private busy = false;
  private readonly pending = new Map<string, PendingTask>();
  private recovery: RecoveryPoint[] = [];
  private backup?: FileBackup & { time: number };
  private backupGroup?: { documentId: string; tokens: string[] };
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
    return this.recovery.length > 0;
  }

  get undoHistory(): readonly UndoEntry[] {
    return this.recovery.map(({ entry }, index) => ({ ...entry, steps: index + 1 }));
  }

  changesSource(id: string): boolean {
    const task = this.pending.get(id);
    return !!task && writesSource(task.plan);
  }

  get canBackupFile(): boolean {
    return this.host.canBackupFile === true && typeof this.host.captureFileBackup === 'function';
  }

  reusesFileBackup(id: string): boolean {
    const task = this.pending.get(id);
    return !!task && writesSource(task.plan) && this.hasGroupBackup(task.selection.documentId);
  }

  private hasGroupBackup(documentId: string): boolean {
    return (
      !!this.backup &&
      this.backupGroup?.documentId === documentId &&
      !!this.backupGroup.tokens.length &&
      this.backupGroup.tokens[0] === this.recovery[0]?.receipt.token
    );
  }

  get fileBackup() {
    if (!this.backup) return undefined;
    const { name, bytes, time } = this.backup;
    return { name, size: bytes.byteLength, time };
  }

  getFileBackup() {
    if (!this.backup) throw new HelperError('EXPIRED_TASK', '本次会话还没有可下载的文件备份。');
    return { name: this.backup.name, bytes: new Uint8Array(this.backup.bytes) };
  }

  clearFileBackup() {
    this.backup = undefined;
    this.backupGroup = undefined;
  }

  private clearRecovery() {
    this.recovery = [];
    this.backupGroup = undefined;
    this.host.retainUndo?.([]);
  }

  private syncRecovery() {
    const tokens = this.recovery.slice(0, MAX_UNDO_STEPS).map((point) => point.receipt.token);
    const count = this.host.retainUndo?.(tokens) ?? 1;
    this.recovery = this.recovery.slice(0, Math.min(tokens.length, count));
    if (
      this.backupGroup?.tokens.some(
        (token) => !this.recovery.some((point) => point.receipt.token === token),
      )
    )
      this.backupGroup = undefined;
  }

  private remember(task: PendingTask, receipt: ChangeReceipt, time: number) {
    const { id, title, target } = task.view;
    const documentId = task.selection.documentId;
    if (this.recovery[0]?.documentId !== documentId) this.recovery = [];
    this.recovery.unshift({
      entry: {
        id,
        title,
        target,
        time,
        featureId: task.featureId,
        scope: recoveryScope(task.plan),
      },
      documentId,
      receipt,
    });
    this.syncRecovery();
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
      if (selection.documentId !== this.backupGroup?.documentId) this.backupGroup = undefined;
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

  private async readPreflight(task: PendingTask, options?: SelectionReadOptions) {
    return readBidBoundarySelection(this.host, task.featureId, 'execute-preflight', options);
  }

  async execute(id: string, options: { backupFile?: boolean } = {}): Promise<TaskResult> {
    return this.exclusive(async () => {
      const task = this.pending.get(id);
      if (!task) throw new HelperError('EXPIRED_TASK', '这次预览已经结束，请重新选择功能。');
      const pendingBefore = !!task.bidBoundaryToken && this.pending.has(id);
      this.pending.delete(id);
      const feature = this.registry.get(task.featureId);
      const reason = this.registry.unavailableReason(feature, this.host.info);
      if (reason) throw new HelperError('UNAVAILABLE', reason);
      this.validatePlan(task.plan, task.selection);
      const current = await this.readPreflight(task, feature.readOptions);
      if (task.bidBoundaryToken)
        recordBidBoundaryBusiness(this.host, task.featureId, current.documentName, {
          sessionToken: task.bidBoundaryToken,
          stage: 'execute-preflight',
          taskId: id,
          pendingBefore,
          pendingAfter: this.pending.has(id),
          readSnapshot: current,
        });
      assertSameSelection(task.selection, current);
      let message: string;
      let outcome: TaskResult['outcome'] = 'completed';
      let location: string | undefined;
      let findings: ReportFinding[] | undefined;
      let actions: TaskResult['actions'];
      let completedAt: number | undefined;
      if (task.plan.type === 'report') {
        message = task.plan.message;
        outcome = task.plan.outcome ?? 'completed';
        findings = task.plan.findings;
        this.report = findings?.length
          ? { selection: structuredClone(task.selection), findings: structuredClone(findings) }
          : undefined;
      } else {
        const changesSource = writesSource(task.plan);
        const reuseBackup =
          changesSource && options.backupFile && this.hasGroupBackup(task.selection.documentId);
        let capturedBackup = false;
        if (changesSource && options.backupFile) {
          if (!reuseBackup) {
            if (!this.canBackupFile || !this.host.captureFileBackup)
              throw new HelperError(
                'UNAVAILABLE',
                '当前文件无法创建整份备份。请先保存副本，再重新预览。',
              );
            const backup = await this.host.captureFileBackup(task.selection);
            // Reuse begins only after a verified backup and a successful undoable write.
            // WPS can recreate its unsaved native wrappers, so later edits in the same
            // recovery group retain these original bytes instead of calling SaveCopyAs.
            assertSameSelection(
              task.selection,
              await this.readPreflight(task, feature.readOptions),
            );
            this.backup = { ...backup, time: Date.now() };
            this.backupGroup = undefined;
            capturedBackup = true;
          }
        }
        let receipt: ChangeReceipt;
        try {
          receipt = await this.host.apply(task.plan, task.selection);
        } catch (error) {
          // Adapter preflight can still reject a moved target before its first write.
          // Unknown failures and unverified writes invalidate the entire chain.
          if (
            changesSource &&
            !(
              error instanceof HelperError &&
              ['STALE_SELECTION', 'UNAVAILABLE'].includes(error.code)
            )
          )
            this.clearRecovery();
          throw error;
        }
        message = receipt.message;
        outcome = receipt.outcome ?? 'completed';
        location = receipt.location;
        actions = receipt.actions
          ?.slice(0, 3)
          .map((action) => ({ id: action.id, label: action.label }));
        this.resultActions = new Set(actions?.map((action) => action.id));
        completedAt = Date.now();
        if (receipt.canUndo && this.host.info.capabilities.includes('history.undo')) {
          this.remember(task, receipt, completedAt);
          if (
            changesSource &&
            (capturedBackup || (reuseBackup && this.backupGroup)) &&
            outcome === 'completed'
          ) {
            const covered = reuseBackup ? (this.backupGroup?.tokens ?? []) : [];
            this.backupGroup = {
              documentId: task.selection.documentId,
              tokens: [receipt.token, ...covered].filter((token) =>
                this.recovery.some((point) => point.receipt.token === token),
              ),
            };
            if (!this.backupGroup.tokens.length) this.backupGroup = undefined;
          } else if (changesSource) this.backupGroup = undefined;
        } else if (changesSource && outcome === 'completed') this.clearRecovery();
      }
      if (outcome === 'completed')
        this.entries = [
          {
            id,
            featureId: feature.id,
            title: feature.title,
            status: 'completed' as const,
            time: completedAt ?? Date.now(),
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

  async undo(id?: string): Promise<void> {
    return this.exclusive(async () => {
      if (!this.canUndo || !this.host.info.capabilities.includes('history.undo')) {
        throw new HelperError('UNAVAILABLE', '目前没有可以恢复的修改。');
      }
      const steps =
        id === undefined ? 1 : this.recovery.findIndex(({ entry }) => entry.id === id) + 1;
      if (!steps) throw new HelperError('EXPIRED_TASK', '所选恢复点已过期，请重新选择。');
      for (let completed = 0; completed < steps; completed++) {
        const point = this.recovery[0]!;
        try {
          await this.host.undo(point.receipt);
        } catch (error) {
          if (
            error instanceof HelperError &&
            (error.code === 'EXPIRED_TASK' ||
              error.code === 'INVALID_PLAN' ||
              error instanceof UndoReadbackMismatch)
          )
            this.clearRecovery();
          else this.syncRecovery();
          if (!this.canUndo) this.pending.clear();
          if (!completed) throw error;
          throw new HelperError(
            error instanceof HelperError ? error.code : 'HOST_CONNECTION',
            `已恢复 ${completed} / ${steps} 步，在“${point.entry.title}”处停止。${userMessage(error)}`,
          );
        }
        this.recovery.shift();
        if (this.backupGroup?.tokens[0] === point.receipt.token) {
          this.backupGroup.tokens.shift();
          if (!this.backupGroup.tokens.length) this.backupGroup = undefined;
        } else this.backupGroup = undefined;
        this.pending.clear();
        this.report = undefined;
        this.resultActions.clear();
        this.entries = [
          {
            id: crypto.randomUUID(),
            featureId: 'history.undo',
            title: steps === 1 ? '恢复上一次修改' : `恢复“${point.entry.title}”前的设置`,
            status: 'restored' as const,
            time: Date.now(),
          },
          ...this.entries,
        ].slice(0, 20);
      }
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
    if (isSheetFinancePlan(plan)) validateSheetFinancePlan(plan, selection);
    else if (isExtendedPlan(plan)) validateExtendedPlan(plan);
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
