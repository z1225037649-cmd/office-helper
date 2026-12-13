import { useEffect, useRef, useState } from 'react';
import type { HostAdapter, PreparedTask, ReportFinding, TaskResult } from '../core/contracts';
import { HelperError } from '../core/errors';
import type { TaskRunner } from '../core/runner';

export const EXCEL_RUNNER_ACCEPTANCE_DELAY_MS = 30000;

export interface ExcelRunnerAcceptanceTrace {
  entryVersion: 'excel-real-runner-v1';
  operation: 'execute' | 'locate' | 'undo';
  targetId: string;
  scheduledAt: string;
  calledAt?: string;
  settledAt?: string;
  phase: 'waiting' | 'running' | 'cancelled' | 'completed' | 'refused' | 'failed';
  errorCode?: 'STALE_SELECTION' | 'EXPIRED_TASK' | 'UNAVAILABLE' | 'BUSY' | 'other';
  globalActiveWorkbookIdentityVerified: false;
  countsAsAcceptancePass: false;
}

/** Visibility only; this marker never grants host capabilities or identity. */
export function excelRunnerAcceptanceBuildId(): string | undefined {
  if (!import.meta.env.PROD || typeof document === 'undefined' || typeof location === 'undefined')
    return;
  if (
    !['http:', 'https:'].includes(location.protocol) ||
    !['localhost', '127.0.0.1', '[::1]'].includes(location.hostname)
  )
    return;
  const ids = document.querySelectorAll('meta[name="acceptance-build-id"]');
  const modes = document.querySelectorAll('meta[name="acceptance-build-mode"]');
  if (ids.length !== 1 || modes.length !== 1) return;
  const buildId = ids[0]?.getAttribute('content');
  if (
    typeof buildId !== 'string' ||
    !/^[a-f0-9]{64}$/u.test(buildId) ||
    modes[0]?.getAttribute('content') !== 'production' ||
    location.pathname !== `/acceptance-snapshots/${buildId}/index.html`
  )
    return;
  return buildId;
}

/** Real runner dispatch, with cancellation only before the native operation starts. */
export function scheduleExcelRunnerAcceptance(
  operation: ExcelRunnerAcceptanceTrace['operation'],
  targetId: string,
  action: () => Promise<void>,
  notify: (trace: ExcelRunnerAcceptanceTrace) => void,
): () => void {
  const trace: ExcelRunnerAcceptanceTrace = {
    entryVersion: 'excel-real-runner-v1',
    operation,
    targetId,
    scheduledAt: new Date().toISOString(),
    phase: 'waiting',
    globalActiveWorkbookIdentityVerified: false,
    countsAsAcceptancePass: false,
  };
  let started = false;
  let finished = false;
  const emit = () => notify({ ...trace });
  emit();
  const timer = setTimeout(() => {
    if (finished) return;
    started = true;
    trace.phase = 'running';
    trace.calledAt = new Date().toISOString();
    emit();
    void (async () => {
      try {
        // Invoke the supplied production runner exactly once. There is no
        // diagnostic/native alternative and no automatic retry.
        await action();
        trace.phase = 'completed';
      } catch (error) {
        let code: unknown;
        try {
          // Only inspect an own data property on a recognized helper error.
          // Accessors and native messages are never evaluated.
          if (error instanceof HelperError) {
            const own = Object.getOwnPropertyDescriptor(error, 'code');
            if (own && 'value' in own) code = own.value;
          }
        } catch {
          // An uninspectable external error remains an ordinary failed call.
        }
        trace.errorCode =
          code === 'STALE_SELECTION' ||
          code === 'EXPIRED_TASK' ||
          code === 'UNAVAILABLE' ||
          code === 'BUSY'
            ? code
            : 'other';
        trace.phase = code === 'STALE_SELECTION' ? 'refused' : 'failed';
      } finally {
        finished = true;
        trace.settledAt = new Date().toISOString();
        emit();
      }
    })();
  }, EXCEL_RUNNER_ACCEPTANCE_DELAY_MS);
  return () => {
    // Office requests cannot be recalled. Do not unlock the UI or discard a
    // late result after invocation; only a waiting timer can be cancelled.
    if (started || finished) return;
    finished = true;
    clearTimeout(timer);
    trace.phase = 'cancelled';
    trace.settledAt = new Date().toISOString();
    emit();
  };
}

export function ExcelRunnerAcceptance({
  host,
  runner,
  preview,
  findings,
  busy,
  onBusyChange,
  onConsumePreview,
  onExecuted,
  onLocated,
  onUndone,
  onFailure,
}: {
  host: HostAdapter;
  runner: TaskRunner;
  preview?: PreparedTask;
  findings?: ReportFinding[];
  busy: boolean;
  onBusyChange: (busy: boolean) => void;
  onConsumePreview: () => void;
  onExecuted: (result: TaskResult) => void;
  onLocated: () => void;
  onUndone?: () => void;
  onFailure: (error: unknown) => void;
}) {
  const [trace, setTrace] = useState<ExcelRunnerAcceptanceTrace>();
  const cancel = useRef<(() => void) | undefined>(undefined);
  const mounted = useRef(true);
  const active = useRef(false);
  const generation = useRef(0);
  useEffect(() => {
    mounted.current = true;
    return () => {
      // A waiting job can release the shared lock before this instance leaves.
      cancel.current?.();
      mounted.current = false;
      generation.current++;
    };
  }, [runner]);
  const acceptanceBuildId = excelRunnerAcceptanceBuildId();
  if (
    (!import.meta.env.DEV && !acceptanceBuildId) ||
    host.info.id !== 'office' ||
    host.info.kind !== 'sheet'
  )
    return null;
  const running = trace?.phase === 'waiting' || trace?.phase === 'running';
  const firstFinding = findings?.[0];
  const schedule = (operation: ExcelRunnerAcceptanceTrace['operation']) => {
    if (busy || running || active.current) return;
    if (operation === 'undo' && (!import.meta.env.DEV || !runner.canUndo)) return;
    // This ID identifies the attempt only; no receipt token is exposed or replaced.
    const target =
      operation === 'undo'
        ? { id: crypto.randomUUID() }
        : operation === 'execute'
          ? preview
          : firstFinding;
    if (!target || (operation === 'execute' && preview?.changesDocument)) return;
    active.current = true;
    const version = generation.current;
    const current = () => mounted.current && generation.current === version;
    onBusyChange(true);
    cancel.current = scheduleExcelRunnerAcceptance(
      operation,
      target.id,
      async () => {
        try {
          if (operation === 'execute') {
            if (current()) onConsumePreview();
            const result = await runner.execute(target.id);
            if (current()) onExecuted(result);
          } else if (operation === 'locate') {
            await runner.locate(target.id);
            if (current()) onLocated();
          } else {
            await runner.undo();
            if (current()) onUndone?.();
          }
        } catch (error) {
          if (current()) onFailure(error);
          throw error;
        }
      },
      (next) => {
        // A replacement runner still waits for an already-started native call
        // to settle. Only its UI result callbacks above are generation-scoped.
        if (!mounted.current) return;
        active.current = next.phase === 'waiting' || next.phase === 'running';
        setTrace(next);
        onBusyChange(active.current);
      },
    );
  };
  return (
    <details className="activity">
      <summary>验收：延时调用真实Excel任务</summary>
      {acceptanceBuildId && <p>当前验收构建：{acceptanceBuildId}</p>}
      <p>
        先在当前工作簿正常生成只读预览或检查报告，再启动30秒延时并用原生界面切换工作簿。
        本入口直接调用同一个runner.execute／runner.locate，记录调用时刻与固定结果码；
        它不证明全局活动工作簿身份，也不会自动判定验收通过。
      </p>
      <button
        className="secondary-button"
        disabled={busy || running || !preview || preview.changesDocument}
        onClick={() => schedule('execute')}
      >
        30秒后执行当前只读预览
      </button>
      <button
        className="secondary-button"
        disabled={busy || running || !firstFinding}
        onClick={() => schedule('locate')}
      >
        30秒后定位第一条现有结果
      </button>
      {import.meta.env.DEV && (
        <>
          <p>开发模式撤销验收直接使用当前实例已有的恢复记录；调用后请核对原生范围与格式。</p>
          <button
            className="secondary-button"
            disabled={busy || running || !runner.canUndo}
            onClick={() => schedule('undo')}
          >
            30秒后恢复当前实例上一次修改
          </button>
        </>
      )}
      {firstFinding && <p>定位目标：{firstFinding.label}</p>}
      {trace?.phase === 'waiting' && (
        <button className="secondary-button" onClick={() => cancel.current?.()}>
          取消待调用
        </button>
      )}
      {trace?.phase === 'running' && (
        <p>真实任务已经开始，无法撤回；结束前保持助手锁定，不自动重试。</p>
      )}
      {trace && (
        <pre role="status" style={{ whiteSpace: 'pre-wrap', overflowWrap: 'anywhere' }}>
          {JSON.stringify(trace, null, 2)}
        </pre>
      )}
    </details>
  );
}
