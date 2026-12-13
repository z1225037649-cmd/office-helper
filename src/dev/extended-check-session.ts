import { createRuntime } from '../app/runtime';
import { readWpsPrintDiagnostic } from '../adapters/wps/tasks';
import type { HostAdapter, PreparedTask, SelectionSnapshot, TaskResult } from '../core/contracts';
import { noticeText } from '../core/extended-actions';
import {
  ExtendedUnsupported,
  assertNativeFixture,
  type ExtendedNativeState,
  type ExtendedObserver,
} from './extended-check-host';
import {
  addressOnly,
  assertExtendedConfig,
  assertExtendedSelection,
  expectedFindings,
  featureParameters,
  featuresFor,
  normalizeText,
  peerFixtureConfig,
  same,
  type ExtendedConfig,
  type ExtendedFeature,
} from './extended-check-spec';

export type ExtendedStatus = 'passed' | 'unsupported' | 'manual-required' | 'manual' | 'failed';
export type ExtendedReport = (stage: string, details: Record<string, unknown>) => Promise<void>;
type Capture = { native: ExtendedNativeState; selection: SelectionSnapshot };
type Preview = { feature: ExtendedFeature; task: PreparedTask; before: Capture };
type Recovery = { check: string; feature: ExtendedFeature; before: Capture };
const wrapRowScope = '核对可观察行高和隐藏状态；不验证隐藏行内部高度。';
const errorCode = (error: unknown) => (error as { code?: string } | null)?.code;
function expect(value: unknown, message: string): asserts value {
  if (!value) throw new Error(message);
}

/** Development-only coordinator; all feature writes use the real runtime runner. */
export class ExtendedCheckSession {
  private readonly runtime;
  private claimed = false;
  private sourceId = '';
  private busy = false;
  private stopped = false;
  private phase: 'source' | 'manual-files' = 'source';
  private enteringManualFiles = false;
  private sourceOperations = 0;
  private preview?: Preview;
  private change?: Preview & { after: Capture };
  private records?: { before: Capture; result: TaskResult };
  private recovery?: Recovery;
  private result?: TaskResult;
  readonly evidence: { check: string; status: ExtendedStatus }[] = [];

  constructor(
    readonly host: HostAdapter,
    readonly config: ExtendedConfig,
    private readonly observer: ExtendedObserver,
    private readonly report: ExtendedReport,
    private readonly local: (operation: string) => Promise<unknown>,
  ) {
    assertExtendedConfig(config);
    expect(import.meta.env.DEV, '只允许开发诊断。');
    expect(host.info.id === config.host && host.info.kind === config.kind, '宿主矩阵不匹配。');
    const requireWritable = () =>
      expect(!this.recovery, '负向验证与原稿恢复锁期间禁止写入、恢复或打开输出。');
    this.runtime = createRuntime({
      info: host.info,
      readSelection: (options) => host.readSelection(options),
      apply: (plan, expected) => {
        requireWritable();
        return host.apply(plan, expected);
      },
      undo: (receipt) => {
        requireWritable();
        return host.undo(receipt);
      },
      ...(host.locate
        ? {
            locate: (selection: SelectionSnapshot, row: number, column: number) =>
              host.locate!(selection, row, column),
          }
        : {}),
      ...(host.openResult
        ? {
            openResult: (id: string) => {
              requireWritable();
              return host.openResult!(id);
            },
          }
        : {}),
      dispose: () => host.dispose(),
    });
  }

  get state() {
    return {
      claimed: this.claimed,
      stopped: this.stopped,
      phase: this.phase,
      pending: this.preview?.feature,
      undo: this.change?.feature,
      preview: this.preview?.task.summary,
      after: this.change?.after,
      result: this.result,
      findings: this.records?.result.findings,
      recovery: this.recovery
        ? {
            check: this.recovery.check,
            next: '用原生 UI 返回原专用文件，撤回受控编辑并恢复原精确选区，再严格复核原快照。',
          }
        : undefined,
    };
  }

  async initialize(): Promise<void> {
    expect(!this.stopped && !this.busy, '已停止或仍有操作正在执行。');
    expect(!this.claimed, '此任务窗格已领取。');
    const capture = await this.capture();
    this.sourceId = capture.selection.documentId;
    await this.report('claim', {
      run: `extended:${this.config.run}:${this.config.matrix}`,
      capabilities: this.host.info.capabilities,
    });
    this.claimed = true;
    await this.record('fixture', 'passed', {
      ...(capture.native.printRaw ? { printRaw: capture.native.printRaw } : {}),
      ...(capture.selection.printSettings
        ? { printSettings: capture.selection.printSettings }
        : {}),
    });
  }

  private async capture(feature?: ExtendedFeature, requireRange = true): Promise<Capture> {
    expect(this.phase === 'source' && !this.stopped, '原稿核验已结束或会话已停止。');
    const native = await this.observer.read();
    assertNativeFixture(native, this.config);
    const featureOptions = feature ? this.runtime.registry.get(feature).readOptions : undefined;
    const selection = await this.host.readSelection({
      ...featureOptions,
      ...(this.config.kind === 'sheet' ? { includePrintSettings: true } : {}),
    });
    assertExtendedSelection(selection, this.config, requireRange);
    if (this.sourceId) expect(selection.documentId === this.sourceId, '原生文件身份已改变。');
    return { native, selection };
  }

  private async record(
    check: string,
    status: ExtendedStatus,
    details: Record<string, unknown> = {},
  ) {
    await this.report('extended-case', { check, status, ...details });
    this.evidence.push({ check, status });
  }

  async action<T>(operation: () => Promise<T>): Promise<T> {
    expect(this.claimed && !this.stopped && !this.busy, '尚未核验、已停止或仍有操作正在执行。');
    this.busy = true;
    try {
      return await operation();
    } catch (error) {
      if (
        error instanceof ExtendedUnsupported ||
        ['UNAVAILABLE', 'HOST_CONNECTION'].includes(errorCode(error) ?? '')
      ) {
        if (this.preview) this.runtime.runner.cancel(this.preview.task.id);
        this.preview = undefined;
        await this.record('operation', 'unsupported', {
          reason: error instanceof Error ? error.message : String(error),
        });
      } else {
        this.stopped = true;
        const printDiagnostic = readWpsPrintDiagnostic(error);
        await this.record('operation', 'failed', {
          reason: error instanceof Error ? error.message : String(error),
          code: errorCode(error) ?? '',
          ...(printDiagnostic ? { printDiagnostic } : {}),
        });
      }
      throw error;
    } finally {
      this.busy = false;
    }
  }

  async enterManualFiles(): Promise<void> {
    this.requireSourcePhase();
    expect(!this.busy, '仍有操作正在执行，不能结束原稿测试。');
    expect(!this.sourceOperations, '原稿操作尚未结束，不能进入人工文件核验。');
    expect(!this.preview && !this.change, '请先取消预览或完成本项恢复。');
    await this.action(async () => {
      this.enteringManualFiles = true;
      try {
        await this.capture();
        // Seal before reporting: a failed report must never reopen source operations.
        this.phase = 'manual-files';
        this.records = undefined;
        this.result = undefined;
        this.host.dispose();
        await this.record('manual-files.enter', 'manual-required', {
          irreversible: true,
          sourceValidated: true,
          acceptance: 'incomplete',
          next: '原稿测试已结束；仅可只读核对结果文件、记录人工证据和输出汇总，不能返回执行或恢复。',
        });
      } catch (error) {
        this.stopped = true;
        throw error;
      } finally {
        this.enteringManualFiles = false;
      }
    });
  }

  async prepare(feature: ExtendedFeature): Promise<void> {
    await this.sourceOperation(() => this.prepareSource(feature));
  }

  private async prepareSource(feature: ExtendedFeature): Promise<void> {
    expect(!this.change && !this.preview, '请先取消预览或完成本项恢复。');
    expect(featuresFor(this.config.kind).includes(feature), '功能不属于此矩阵。');
    const before = await this.capture(feature);
    const task = await this.runtime.runner.prepare(
      feature,
      featureParameters(feature, this.config),
    );
    this.preview = { feature, task, before };
    expect(same(before, await this.capture(feature)), '预览造成了原稿变化。');
    await this.record(`${feature}.preview`, 'passed', { summary: task.summary });
  }

  async cancel(): Promise<void> {
    await this.sourceOperation(() => this.cancelSource());
  }

  private async cancelSource(): Promise<void> {
    const item = this.requirePreview();
    this.runtime.runner.cancel(item.task.id);
    this.preview = undefined;
    await this.rejects(() => this.runtime.runner.execute(item.task.id), 'EXPIRED_TASK');
    expect(same(item.before, await this.capture(item.feature)), '取消后原稿或选区发生变化。');
    await this.record(`${item.feature}.cancel`, 'passed', {
      scope: '原稿读回与已取消任务拒绝执行；新窗口/原生对话框另需人工核对',
    });
  }

  async supersede(): Promise<void> {
    await this.sourceOperation(() => this.supersedeSource());
  }

  private async supersedeSource(): Promise<void> {
    const item = this.requirePreview();
    const replacement = await this.runtime.runner.prepare(
      item.feature,
      featureParameters(item.feature, this.config),
    );
    await this.rejects(() => this.runtime.runner.execute(item.task.id), 'EXPIRED_TASK');
    this.runtime.runner.cancel(replacement.id);
    this.preview = undefined;
    expect(same(item.before, await this.capture(item.feature)), '旧预览验证改变原稿。');
    await this.record(`${item.feature}.expired`, 'passed');
  }

  async stale(): Promise<void> {
    await this.sourceOperation(() => this.staleSource());
  }

  private async staleSource(): Promise<void> {
    const item = this.requirePreview();
    const current = await this.capture(item.feature, false);
    expect(
      current.selection.targetId !== item.before.selection.targetId,
      '请先用原生 UI 移动选区，保持同一专用文件及原内容。',
    );
    expect(same(current.native, item.before.native), '移动选区时原稿内容或格式也变了，停止。');
    this.preview = undefined;
    await this.rejects(() => this.runtime.runner.execute(item.task.id), 'STALE_SELECTION');
    expect(same(current, await this.capture(item.feature, false)), '过期预览覆盖了新选区或原稿。');
    await this.record(`${item.feature}.stale`, 'passed');
  }

  async switchFileStale(): Promise<void> {
    await this.sourceOperation(async () => {
      const item = this.requirePreview();
      expect(!this.change, '请先恢复本轮修改。');
      const check = `${item.feature}.switch-dedicated-file-stale`;
      if (this.config.host === 'office') {
        this.recovery = { check, feature: item.feature, before: item.before };
        this.runtime.runner.cancel(item.task.id);
        this.preview = undefined;
        await this.record(check, 'manual-required', {
          runnerAttempted: false,
          countsAsStalePass: false,
          reason:
            'Office 任务窗格仍绑定原文件，不能可靠观察另一原生窗口；未执行跨文件 runner 拒绝，人工说明不计 STALE_SELECTION 通过。',
        });
        return;
      }
      const current = await this.capturePeer(item.feature);
      this.recovery = { check, feature: item.feature, before: item.before };
      this.preview = undefined;
      await this.rejectsStale(() => this.runtime.runner.execute(item.task.id));
      expect(
        same(current, await this.capturePeer(item.feature)),
        '跨文件拒绝后另一专用文件或选区发生变化。',
      );
      await this.record(check, 'passed', {
        runnerAttempted: true,
        rejection: 'STALE_SELECTION',
        peerMatrix: peerFixtureConfig(this.config).matrix,
        peerIdentity: '由当前已鉴权配置派生的同 run、同类型唯一专用样本；完整内容和标记已核对。',
        peerUnchanged: true,
        originalSourceRetained: true,
      });
    });
  }

  private async capturePeer(feature: ExtendedFeature): Promise<Capture> {
    expect(this.observer.readPeer, '此宿主没有有界的同轮专用文件只读观察接口。');
    const peer = peerFixtureConfig(this.config);
    const native = await this.observer.readPeer();
    assertNativeFixture(native, peer);
    const selection = await this.host.readSelection({
      ...this.runtime.registry.get(feature).readOptions,
      ...(this.config.kind === 'sheet' ? { includePrintSettings: true } : {}),
    });
    assertExtendedSelection(selection, peer);
    expect(selection.documentId !== this.sourceId, '尚未切换到另一同轮专用文件。');
    return { native, selection };
  }

  async verifyReturnedSource(): Promise<void> {
    await this.sourceOperation(async () => {
      const recovery = this.recovery;
      expect(recovery, '没有待复核的原稿快照。');
      expect(
        same(recovery.before, await this.capture(recovery.feature)),
        '返回原稿后的完整内容、格式、文件身份或原精确选区不等于原快照；不能解除锁定。',
      );
      this.recovery = undefined;
      await this.record(`${recovery.check}.source-restored`, 'passed', {
        originalSnapshotMatched: true,
        originalSourceRetained: true,
      });
    }, true);
  }

  async confirm(): Promise<void> {
    await this.sourceOperation(() => this.confirmSource());
  }

  private async confirmSource(): Promise<void> {
    const item = this.requirePreview();
    expect(same(item.before, await this.capture(item.feature)), '确认前快照变化，请重新预览。');
    const file = item.feature === 'document.saveCopy' || item.feature === 'document.exportPdf';
    if (file) await this.local(item.feature.endsWith('Pdf') ? 'reserve-pdf' : 'reserve-copy');
    this.preview = undefined;
    const result = await this.runtime.runner.execute(item.task.id);
    this.result = result;
    if (item.feature === 'document.notice') {
      if (result.outcome !== 'completed') {
        expect(same(item.before, await this.capture(item.feature)), '通知指引改变了原稿。');
        await this.record(`${item.feature}.confirm`, 'unsupported', { result });
        return;
      }
      if (this.config.host === 'office') {
        // The original Office context stays bound to the source. No invented new-window API.
        expect(same(item.before.native, await this.observer.read()), '通知创建改变了原稿。');
        await this.record(`${item.feature}.confirm`, 'manual-required', {
          result,
          reason: '请在新 Word 窗口核对独立身份、未保存状态及五项完整正文。',
        });
      } else {
        const observed = await this.observer.notice();
        expect(
          observed.independent &&
            same(observed.source, item.before.native) &&
            observed.text === normalizeText(noticeText(this.config.notice)),
          '新通知独立身份、完整内容或原稿不变验证失败。',
        );
        await this.record(`${item.feature}.confirm`, 'passed', {
          result,
          sourceUnchanged: true,
          newUnsavedDocument: true,
        });
      }
      return;
    }
    const after = await this.capture(item.feature);
    if (result.outcome !== 'completed') {
      expect(same(item.before, after), '未完成操作改变了原稿。');
      await this.record(`${item.feature}.confirm`, 'unsupported', {
        outcome: result.outcome,
        result,
        reason: 'guidance/download/cancelled 不是原生功能通过；请按清单补人工证据。',
      });
      return;
    }
    if (file) {
      expect(same(item.before, after), '导出改变了原稿。');
      const expected = featureParameters(item.feature, this.config)!;
      expect(
        result.location?.replaceAll('/', '\\').toLowerCase() ===
          `${expected.folder}\\${expected.fileName}`.replaceAll('/', '\\').toLowerCase(),
        '导出位置不能核对到专用结果目录。',
      );
      const evidence = await this.local(
        item.feature.endsWith('Pdf') ? 'verify-pdf' : 'verify-copy',
      );
      await this.record(`${item.feature}.confirm`, 'manual-required', { result, evidence });
    } else if (item.feature === 'sheet.checkRecords') {
      expect(same(item.before, after), '只读检查改变了原稿。');
      expect(
        same(
          result.findings?.map(({ id, row, column }) => ({ id, row, column })),
          expectedFindings.map(({ id, row, column }) => ({ id, row, column })),
        ),
        '查重漏填条数或相对位置错误。',
      );
      this.records = { before: after, result };
      await this.record(`${item.feature}.confirm`, 'passed', { findings: result.findings });
    } else {
      expect(result.canUndo && this.runtime.runner.canUndo, '原生修改没有可恢复凭据。');
      this.change = { ...item, after };
      verifyChanged(item.feature, item.before, after);
      await this.record(`${item.feature}.confirm`, 'passed', {
        before: item.before.selection,
        after: after.selection,
        ...(item.feature === 'sheet.wrap'
          ? {
              rows: {
                before: rowObservation(item.before.native),
                after: rowObservation(after.native),
                scope: wrapRowScope,
              },
            }
          : {}),
      });
    }
  }

  async undo(): Promise<void> {
    await this.sourceOperation(() => this.undoSource());
  }

  private async undoSource(): Promise<void> {
    const change = this.change;
    expect(change, '没有待恢复的本轮修改。');
    await this.capture(change.feature);
    await this.runtime.runner.undo();
    const restored = await this.capture(change.feature);
    expect(
      same(change.before, restored),
      '恢复后原数据、公式、逐格格式、可观察行高、隐藏状态或打印原值不一致。',
    );
    this.change = undefined;
    await this.record(
      `${change.feature}.undo`,
      'passed',
      change.feature === 'sheet.wrap'
        ? { rows: { restored: rowObservation(restored.native), scope: wrapRowScope } }
        : change.feature === 'sheet.print'
          ? { printRaw: restored.native.printRaw, printSettings: restored.selection.printSettings }
          : {},
    );
  }

  async conflict(): Promise<void> {
    await this.sourceOperation(() => this.conflictSource());
  }

  private async conflictSource(): Promise<void> {
    const change = this.change;
    expect(change, '请先确认一项可恢复修改，再用原生 UI 修改本项属性。');
    const current = await this.capture(change.feature);
    expect(
      !same(property(change.feature, current), property(change.feature, change.after)),
      '本项属性尚无后续修改，不能声称已测冲突。',
    );
    await this.rejects(() => this.runtime.runner.undo(), 'STALE_SELECTION');
    expect(same(current, await this.capture(change.feature)), '恢复冲突覆盖了用户后续编辑。');
    await this.record(`${change.feature}.undo-conflict`, 'passed', {
      next: '按确认后快照还原冲突属性，再点恢复；不得先做下一项。',
    });
  }

  async locate(id: string): Promise<void> {
    await this.sourceOperation(() => this.locateSource(id));
  }

  private async locateSource(id: string): Promise<void> {
    const records = this.records;
    const expected = expectedFindings.find((finding) => finding.id === id);
    expect(records && expected, '没有本轮原始报告或未知结果。');
    const before = await this.capture('sheet.checkRecords', false);
    expect(same(before.native, records.before.native), '报告原数据已改变。');
    await this.runtime.runner.locate(id);
    const after = await this.capture('sheet.checkRecords', false);
    expect(
      same(before.native, after.native) &&
        addressOnly(after.selection.targetLabel) === expected.address,
      '定位没有落到原始报告单元格，或修改了源数据。',
    );
    await this.record(`sheet.checkRecords.locate.${id}`, 'passed', { address: expected.address });
  }

  async recordsDataStale(id: string): Promise<void> {
    await this.sourceOperation(async () => {
      const records = this.records;
      expect(
        this.config.kind === 'sheet' &&
          records &&
          records.result.findings?.some((finding) => finding.id === id) &&
          expectedFindings.some((finding) => finding.id === id),
        '没有本轮原始查重漏填报告或未知结果。',
      );
      expect(!this.preview && !this.change, '请先取消预览或恢复本轮修改。');
      expect(records.before.native.values?.[5]?.[3] === '', '原报告的 D6 不是预期空值。');
      const expected = structuredClone(records.before.native);
      expected.values![5]![3] = 'STALE';
      const captureChanged = async (): Promise<Capture> => {
        const native = await this.observer.read();
        expect(
          same(native, expected),
          '只允许 ExtendedData!D6 从空串改为 STALE；文件、其余值、公式、格式和哨兵必须完全不变。',
        );
        const selection = await this.host.readSelection({
          ...this.runtime.registry.get('sheet.checkRecords').readOptions,
          includePrintSettings: true,
        });
        assertExtendedSelection(selection, this.config, false);
        expect(selection.documentId === this.sourceId, '原生文件身份已改变。');
        expect(
          same(selection.printSettings, records.before.selection.printSettings),
          '受控编辑时打印设置发生变化。',
        );
        return { native, selection };
      };
      const current = await captureChanged();
      const check = 'sheet.checkRecords.records-data-stale';
      this.recovery = { check, feature: 'sheet.checkRecords', before: records.before };
      await this.rejectsStale(() => this.runtime.runner.locate(id));
      expect(same(current, await captureChanged()), '过期报告拒绝后仍改变了数据、格式或选区。');
      await this.record(check, 'passed', {
        runnerAttempted: true,
        rejection: 'STALE_SELECTION',
        finding: id,
        controlledEdit: 'ExtendedData!D6: empty string -> STALE',
        editedSnapshotUnchanged: true,
        originalSourceRetained: true,
      });
    });
  }

  async openResult(id: string): Promise<void> {
    await this.sourceOperation(() => this.openResultSource(id));
  }

  private async openResultSource(id: string): Promise<void> {
    expect(
      this.result?.actions?.some((action) => action.id === id),
      '未知结果操作。',
    );
    await this.capture(undefined, false);
    await this.runtime.runner.openResult(id);
    await this.record('output.open', 'manual-required', {
      reason: '原生结果入口已调用；人工确认文件及实际位置。',
    });
  }

  async verifyOutput(pdf: boolean): Promise<void> {
    this.requireSession();
    if (this.phase === 'source') await this.sourceOperation(() => this.capture(undefined, false));
    const evidence = await this.local(pdf ? 'verify-pdf' : 'verify-copy');
    await this.record(pdf ? 'manual.pdf-file' : 'manual.copy-file', 'manual-required', {
      phase: this.phase,
      evidence,
    });
  }

  async manual(check: string, evidence: string): Promise<void> {
    this.requireSession();
    expect(
      [
        'native-dialog-cancel',
        'native-collision-cancel',
        'native-wrong-folder-cancel',
        'print-preview',
        'output-scope-location',
        'notice-new-window',
        'switch-dedicated-file-stale',
        'records-data-stale',
      ].includes(check),
      '未知人工项。',
    );
    expect(
      evidence.trim().length >= 12 && evidence.length <= 2000,
      '请写实际软件版本、操作结果和证据位置（12–2000字）。',
    );
    await this.record(`manual.${check}`, 'manual', {
      evidence: evidence.trim(),
      acceptance: '人工补证不改变任何 unsupported/failed 自动项',
    });
  }

  async summary(): Promise<void> {
    this.requireSession();
    await this.report('extended-summary', {
      acceptance: 'incomplete',
      phase: this.phase,
      evidence: this.evidence.slice(-60),
      evidenceCount: this.evidence.length,
      pending: this.state.pending ?? null,
      undo: this.state.undo ?? null,
      recovery: this.state.recovery ?? null,
      stalePolicy:
        '只有真实 runner 精确拒绝 STALE_SELECTION 且前后快照一致才计自动通过。Office 跨文件 manual-required 的 runnerAttempted=false，人工说明不计 STALE_SELECTION 通过。',
      reason: '此入口不自动宣称五项四宿主总验收通过；需主线程按 CHECKLIST.md 复查所有必需项。',
    });
  }

  private requireSession(): void {
    expect(this.claimed && !this.stopped, '尚未核验或已停止。');
  }

  private requireSourcePhase(allowRecovery = false): void {
    this.requireSession();
    expect(this.phase === 'source', '已进入人工文件核验，不能返回原稿执行、恢复或定位。');
    expect(!this.enteringManualFiles, '正在结束原稿测试，不能开始其他原稿操作。');
    expect(allowRecovery || !this.recovery, '负向验证后原稿锁定；必须先严格复核返回的原快照。');
  }

  private async sourceOperation<T>(operation: () => Promise<T>, allowRecovery = false): Promise<T> {
    this.requireSourcePhase(allowRecovery);
    this.sourceOperations++;
    try {
      return await operation();
    } finally {
      this.sourceOperations--;
    }
  }

  private requirePreview(): Preview {
    expect(this.preview, '请先选择功能并预览。');
    return this.preview;
  }
  private async rejects(operation: () => Promise<unknown>, code: string) {
    let rejected = false;
    try {
      await operation();
    } catch (error) {
      if (errorCode(error) !== code) throw error;
      rejected = true;
    }
    expect(rejected, `原生任务未按 ${code} 安全拒绝。`);
  }

  private async rejectsStale(operation: () => Promise<unknown>): Promise<void> {
    try {
      await this.rejects(operation, 'STALE_SELECTION');
    } catch (error) {
      throw new Error('真实 runner 未精确拒绝 STALE_SELECTION；本负向项失败并停止。', {
        cause: error,
      });
    }
  }
}

function rowObservation(native: ExtendedNativeState) {
  return { rowHeights: native.rowHeights, hidden: native.hidden };
}

function property(feature: ExtendedFeature, capture: Capture): unknown {
  switch (feature) {
    case 'sheet.autofit':
      return capture.native.widths;
    case 'sheet.wrap':
      return {
        wrap: capture.native.wrap,
        rowHeights: capture.native.rowHeights?.slice(2, 10),
        hidden: capture.native.hidden?.slice(2, 10),
      };
    case 'sheet.header':
      return capture.native.bold;
    case 'sheet.print':
      return capture.selection.printSettings;
    default:
      throw new Error('非可恢复属性。');
  }
}

function verifyChanged(feature: ExtendedFeature, before: Capture, after: Capture): void {
  const projected = structuredClone(before.native);
  if (feature === 'sheet.autofit') {
    expect(
      after.native.widths?.length === 6 &&
        after.native.widths.every((w) => Number.isFinite(w) && w > 0),
      '列宽读回不可靠。',
    );
    expect(
      after.native.widths[0] === before.native.widths?.[0] &&
        !same(after.native.widths, before.native.widths),
      '未测到列宽变化或改动了选区外列。',
    );
    projected.widths = after.native.widths;
  } else if (feature === 'sheet.wrap' || feature === 'sheet.header') {
    const key = feature === 'sheet.wrap' ? 'wrap' : 'bold';
    expect(projected[key], '缺少逐格格式读回。');
    for (let r = 2; r <= (feature === 'sheet.wrap' ? 9 : 2); r++)
      for (let c = 1; c <= 5; c++) projected[key]![r]![c] = true;
    if (feature === 'sheet.wrap') {
      expect(projected.rowHeights && after.native.rowHeights, '缺少逐行行高读回。');
      for (let r = 2; r <= 9; r++)
        if (before.native.hidden?.[r] === false)
          projected.rowHeights[r] = after.native.rowHeights[r]!;
    }
  } else if (feature === 'sheet.print') {
    projected.printRaw = after.native.printRaw;
    const settings = after.selection.printSettings;
    expect(
      settings?.available &&
        addressOnly(settings.printArea) === 'B3:F10' &&
        settings.orientation.toLowerCase() === 'landscape' &&
        settings.zoom === false &&
        settings.fitWide === 1 &&
        settings.fitTall === 0,
      '打印参数读回不符合选区/横向/宽1页/高自动。',
    );
  } else throw new Error('未知原生写入验证。');
  expect(
    same(projected, after.native),
    '确认修改越过目标属性，或改变值、公式、顺序、行高、隐藏行或第2表。',
  );
  if (feature !== 'sheet.print')
    expect(
      same(before.selection.printSettings, after.selection.printSettings),
      '排版修改了打印设置。',
    );
}
