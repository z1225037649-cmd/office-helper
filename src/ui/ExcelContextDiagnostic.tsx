import { useEffect, useRef, useState } from 'react';
import type { ExcelContextDiagnosticCapture, HostAdapter } from '../core/contracts';

export const EXCEL_CONTEXT_DIAGNOSTIC_DELAY_MS = 30000;
export const EXCEL_CONTEXT_DIAGNOSTIC_TIMEOUT_MS = 10000;
export type ExcelContextDiagnosticState =
  | { phase: 'idle' | 'waiting' | 'capturing' | 'cancelled'; requestPending: boolean }
  | {
      phase: 'unavailable';
      requestPending: boolean;
      reason: 'timeout' | 'capture-failed';
    }
  | { phase: 'completed'; requestPending: false; capture: ExcelContextDiagnosticCapture };

/** One explicit timer and one native read; cancellation never claims to abort Office.js. */
export function scheduleExcelContextDiagnostic(
  capture: () => Promise<ExcelContextDiagnosticCapture>,
  notify: (state: ExcelContextDiagnosticState) => void,
): () => void {
  let state: ExcelContextDiagnosticState = { phase: 'waiting', requestPending: false };
  let started = false;
  let settled = false;
  let terminal = false;
  let timeout: ReturnType<typeof setTimeout> | undefined;
  const emit = (next: ExcelContextDiagnosticState) => {
    state = next;
    notify(next);
  };
  emit(state);
  const delay = setTimeout(() => {
    if (terminal) return;
    started = true;
    emit({ phase: 'capturing', requestPending: true });
    timeout = setTimeout(() => {
      terminal = true;
      emit({ phase: 'unavailable', reason: 'timeout', requestPending: true });
    }, EXCEL_CONTEXT_DIAGNOSTIC_TIMEOUT_MS);
    void Promise.resolve()
      .then(capture)
      .then(
        (result) => {
          if (!terminal) emit({ phase: 'completed', requestPending: false, capture: result });
        },
        () => {
          if (!terminal)
            emit({ phase: 'unavailable', reason: 'capture-failed', requestPending: false });
        },
      )
      .finally(() => {
        settled = true;
        clearTimeout(timeout);
        if (terminal) emit({ ...state, requestPending: false });
        terminal = true;
      });
  }, EXCEL_CONTEXT_DIAGNOSTIC_DELAY_MS);
  return () => {
    if (settled || terminal) return;
    terminal = true;
    clearTimeout(delay);
    clearTimeout(timeout);
    emit({ phase: 'cancelled', requestPending: started });
  };
}

export function ExcelContextDiagnostic({
  host,
  busy,
  onBusyChange,
}: {
  host: HostAdapter;
  busy: boolean;
  onBusyChange: (busy: boolean) => void;
}) {
  const [state, setState] = useState<ExcelContextDiagnosticState>({
    phase: 'idle',
    requestPending: false,
  });
  const cancel = useRef<(() => void) | undefined>(undefined);
  const mounted = useRef(true);
  const ownsBusy = useRef(false);
  useEffect(() => {
    mounted.current = true;
    return () => {
      mounted.current = false;
      cancel.current?.();
      if (ownsBusy.current) onBusyChange(false);
    };
  }, [host, onBusyChange]);
  if (
    !import.meta.env.DEV ||
    host.info.id !== 'office' ||
    host.info.kind !== 'sheet' ||
    !host.captureExcelContextDiagnostic
  )
    return null;
  const running = state.phase === 'waiting' || state.phase === 'capturing';
  const start = () => {
    if (busy || running || state.requestPending) return;
    cancel.current = scheduleExcelContextDiagnostic(
      () => host.captureExcelContextDiagnostic!(),
      (next) => {
        if (!mounted.current) return;
        setState(next);
        ownsBusy.current = next.phase === 'waiting' || next.phase === 'capturing';
        onBusyChange(ownsBusy.current);
      },
    );
  };
  return (
    <details className="activity">
      <summary>开发验收：Excel 只读上下文</summary>
      <p>
        启动后有 30 秒可用原生界面切换到另一验收工作簿。仅采一次绑定文档和 application.activeWindow
        元数据，不修改工作簿或清除原报告。
        窗口名称、索引和单元格地址不证明活动工作簿身份，也不代表跨簿 STALE 验收通过。
      </p>
      <button
        className="secondary-button"
        disabled={busy || running || state.requestPending}
        onClick={start}
      >
        启动 30 秒后只读采集
      </button>
      {running && (
        <button className="secondary-button" onClick={() => cancel.current?.()}>
          {state.phase === 'waiting' ? '取消待采集' : '停止接收本次结果'}
        </button>
      )}
      <div role="status">
        {state.phase === 'waiting' && <p>等待 30 秒；此时尚未调用原生读取。</p>}
        {state.phase === 'capturing' && <p>正在单次只读采集；原生请求送出后无法撤回。</p>}
        {state.phase === 'cancelled' && <p>本次采集已取消，后续返回不会作为采集结果展示。</p>}
        {state.phase === 'unavailable' && (
          <p>
            本次不可用（{state.reason === 'timeout' ? '原生读取超时' : '原生读取未完成'}
            ），未建立活动工作簿身份或 STALE 结论。
          </p>
        )}
        {state.requestPending && (state.phase === 'cancelled' || state.phase === 'unavailable') && (
          <p>原生只读请求已送出且尚未结束，不能撤回；结束前禁止再次启动采集。</p>
        )}
        {state.phase === 'completed' && (
          <pre style={{ whiteSpace: 'pre-wrap', overflowWrap: 'anywhere' }}>
            {JSON.stringify(state.capture, null, 2)}
          </pre>
        )}
      </div>
    </details>
  );
}
