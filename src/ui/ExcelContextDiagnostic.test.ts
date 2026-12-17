import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { ExcelContextDiagnosticCapture, HostAdapter } from '../core/contracts';
import {
  ExcelContextDiagnostic,
  scheduleExcelContextDiagnostic,
  type ExcelContextDiagnosticState,
} from './ExcelContextDiagnostic';

const capture: ExcelContextDiagnosticCapture = {
  startedAt: '2026-12-06T01:00:00.000Z',
  completedAt: '2026-12-06T01:00:00.001Z',
  status: 'unavailable',
  reason: 'unsupported-api',
  apiSet: { name: 'ExcelApiDesktop', version: '1.1', supported: false },
  bound: null,
  boundSelection: null,
  applicationActiveWindow: null,
  globalActiveWorkbookIdentityVerified: false,
  countsAsStalePass: false,
};
const host = (id: 'office' | 'mock' | 'wps' = 'office', kind: 'text' | 'sheet' = 'sheet') =>
  ({
    info: { id, kind },
    captureExcelContextDiagnostic: vi.fn(async () => capture),
  }) as unknown as HostAdapter;

afterEach(() => {
  vi.useRealTimers();
  vi.unstubAllEnvs();
  vi.restoreAllMocks();
});

describe('DEV Excel只读上下文入口', () => {
  it('仅DEV Office Excel显示手动启动，渲染时不读宿主或启动计时器', () => {
    vi.stubEnv('DEV', true);
    vi.useFakeTimers();
    const excel = host();
    const render = (adapter: HostAdapter) =>
      renderToStaticMarkup(
        createElement(ExcelContextDiagnostic, {
          host: adapter,
          busy: false,
          onBusyChange: vi.fn(),
        }),
      );
    const markup = render(excel);
    expect(markup).toContain('启动 30 秒后只读采集');
    expect(markup).toContain('不代表跨簿 STALE 验收通过');
    expect(excel.captureExcelContextDiagnostic).not.toHaveBeenCalled();
    expect(vi.getTimerCount()).toBe(0);
    for (const other of [host('mock'), host('wps'), host('office', 'text')])
      expect(render(other)).toBe('');
    delete excel.captureExcelContextDiagnostic;
    expect(render(excel)).toBe('');
    vi.stubEnv('DEV', false);
    expect(render(host())).toBe('');
  });

  it('共享busy时禁用启动', () => {
    vi.stubEnv('DEV', true);
    const markup = renderToStaticMarkup(
      createElement(ExcelContextDiagnostic, { host: host(), busy: true, onBusyChange: vi.fn() }),
    );
    expect(markup).toContain('disabled=""');
  });
});

describe('30秒后单次读取及有界等待', () => {
  it('恰在30000ms启动一次读取，完成后无轮询或残留计时器', async () => {
    vi.useFakeTimers();
    const read = vi.fn(async () => capture);
    const notify = vi.fn();
    scheduleExcelContextDiagnostic(read, notify);
    expect(notify).toHaveBeenLastCalledWith({ phase: 'waiting', requestPending: false });
    await vi.advanceTimersByTimeAsync(29999);
    expect(read).not.toHaveBeenCalled();
    await vi.advanceTimersByTimeAsync(1);
    expect(read).toHaveBeenCalledOnce();
    expect(notify).toHaveBeenLastCalledWith({
      phase: 'completed',
      requestPending: false,
      capture,
    });
    await vi.advanceTimersByTimeAsync(60000);
    expect(read).toHaveBeenCalledOnce();
    expect(vi.getTimerCount()).toBe(0);
  });

  it('30秒内取消时零次原生读取，并清理计时器', async () => {
    vi.useFakeTimers();
    const read = vi.fn(async () => capture);
    const notify = vi.fn();
    const cancel = scheduleExcelContextDiagnostic(read, notify);
    await vi.advanceTimersByTimeAsync(29999);
    cancel();
    cancel();
    await vi.advanceTimersByTimeAsync(60000);
    expect(read).not.toHaveBeenCalled();
    expect(notify).toHaveBeenLastCalledWith({ phase: 'cancelled', requestPending: false });
    expect(vi.getTimerCount()).toBe(0);
  });

  it('读请求送出后取消不冒充已撤回，迟到结果不展示，真实结束后解除pending', async () => {
    vi.useFakeTimers();
    let resolve!: (value: ExcelContextDiagnosticCapture) => void;
    const read = vi.fn(
      () => new Promise<ExcelContextDiagnosticCapture>((done) => (resolve = done)),
    );
    const states: ExcelContextDiagnosticState[] = [];
    const cancel = scheduleExcelContextDiagnostic(read, (state) => states.push(state));
    await vi.advanceTimersByTimeAsync(30000);
    cancel();
    expect(states.at(-1)).toEqual({ phase: 'cancelled', requestPending: true });
    resolve(capture);
    await vi.advanceTimersByTimeAsync(0);
    expect(states.at(-1)).toEqual({ phase: 'cancelled', requestPending: false });
    expect(states.some((state) => state.phase === 'completed')).toBe(false);
    expect(read).toHaveBeenCalledOnce();
    expect(vi.getTimerCount()).toBe(0);
  });

  it('原生读取10秒未结束则unavailable，迟到结果不变成成功', async () => {
    vi.useFakeTimers();
    let resolve!: (value: ExcelContextDiagnosticCapture) => void;
    const read = vi.fn(
      () => new Promise<ExcelContextDiagnosticCapture>((done) => (resolve = done)),
    );
    const states: ExcelContextDiagnosticState[] = [];
    const cancel = scheduleExcelContextDiagnostic(read, (state) => states.push(state));
    await vi.advanceTimersByTimeAsync(39999);
    expect(states.at(-1)).toEqual({ phase: 'capturing', requestPending: true });
    await vi.advanceTimersByTimeAsync(1);
    expect(states.at(-1)).toEqual({
      phase: 'unavailable',
      reason: 'timeout',
      requestPending: true,
    });
    cancel();
    resolve(capture);
    await vi.advanceTimersByTimeAsync(0);
    expect(states.at(-1)).toEqual({
      phase: 'unavailable',
      reason: 'timeout',
      requestPending: false,
    });
    expect(states.some((state) => state.phase === 'completed')).toBe(false);
    expect(read).toHaveBeenCalledOnce();
  });

  it.each(['throw', 'reject'] as const)(
    '%s只给固定unavailable，不泄露错误正文',
    async (failure) => {
      vi.useFakeTimers();
      const read = vi.fn((): Promise<ExcelContextDiagnosticCapture> => {
        if (failure === 'throw') throw new Error('private host failure');
        return Promise.reject(new Error('private host failure'));
      });
      const notify = vi.fn();
      scheduleExcelContextDiagnostic(read, notify);
      await vi.advanceTimersByTimeAsync(30000);
      expect(notify).toHaveBeenLastCalledWith({
        phase: 'unavailable',
        reason: 'capture-failed',
        requestPending: false,
      });
      expect(JSON.stringify(notify.mock.calls)).not.toContain('private');
      expect(vi.getTimerCount()).toBe(0);
    },
  );
});
