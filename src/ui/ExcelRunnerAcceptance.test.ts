import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { MockAdapter } from '../adapters/mock/adapter';
import type { FeatureDefinition, HostAdapter } from '../core/contracts';
import { HelperError } from '../core/errors';
import { FeatureRegistry } from '../core/registry';
import { TaskRunner } from '../core/runner';
import { excelSelectionReadUnavailable } from '../core/selection-read-failure';
import { features } from '../features';
import {
  ExcelRunnerAcceptance,
  excelRunnerAcceptanceBuildId,
  scheduleExcelRunnerAcceptance,
  type ExcelRunnerAcceptanceTrace,
} from './ExcelRunnerAcceptance';

const reportFeature: FeatureDefinition = {
  id: 'test.delayed-report',
  title: '测试只读报告',
  description: '测试',
  icon: 'inspect',
  kinds: ['sheet'],
  requires: ['selection.read'],
  phrases: [],
  prepare: () => ({
    summary: '一条检查结果',
    plan: {
      type: 'report',
      message: '只读检查完成',
      findings: [{ id: 'finding-1', label: '第一条', description: '检查', row: 1, column: 0 }],
    },
  }),
};
function setup() {
  const host = new MockAdapter('sheet');
  host.info.id = 'office';
  const runner = new TaskRunner(host, new FeatureRegistry([...features, reportFeature]));
  return { host, runner };
}

afterEach(() => {
  vi.useRealTimers();
  vi.unstubAllEnvs();
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

describe('DEV真实Excel runner延时入口', () => {
  it('只在DEV Office表格显示，渲染不读宿主、不执行任务、不启动计时器', async () => {
    vi.stubEnv('DEV', true);
    vi.useFakeTimers();
    const { host, runner } = setup();
    const preview = await runner.prepare('selection.inspect');
    const read = vi.spyOn(host, 'readSelection');
    const execute = vi.spyOn(runner, 'execute');
    const render = (adapter: HostAdapter, busy = false) =>
      renderToStaticMarkup(
        createElement(ExcelRunnerAcceptance, {
          host: adapter,
          runner,
          preview,
          busy,
          onBusyChange: vi.fn(),
          onConsumePreview: vi.fn(),
          onExecuted: vi.fn(),
          onLocated: vi.fn(),
          onFailure: vi.fn(),
        }),
      );
    const markup = render(host);
    expect(markup).toContain('30秒后执行当前只读预览');
    expect(markup).toContain('30秒后定位第一条现有结果');
    expect(markup).toContain('30秒后恢复当前实例上一次修改');
    expect(markup).toContain('它不证明全局活动工作簿身份');
    expect(markup).toContain('不会自动判定验收通过');
    expect(render(host, true)).toContain('disabled=""');
    expect(read).not.toHaveBeenCalled();
    expect(execute).not.toHaveBeenCalled();
    expect(vi.getTimerCount()).toBe(0);
    for (const other of [new MockAdapter('sheet'), new MockAdapter('text')])
      expect(render(other)).toBe('');
    vi.stubEnv('DEV', false);
    expect(render(host)).toBe('');
  });

  it('写入预览不能经此入口延时执行', async () => {
    vi.stubEnv('DEV', true);
    const { host, runner } = setup();
    const preview = await runner.prepare('sheet.wrap');
    const markup = renderToStaticMarkup(
      createElement(ExcelRunnerAcceptance, {
        host,
        runner,
        preview,
        busy: false,
        onBusyChange: vi.fn(),
        onConsumePreview: vi.fn(),
        onExecuted: vi.fn(),
        onLocated: vi.fn(),
        onFailure: vi.fn(),
      }),
    );
    expect(markup).toMatch(/disabled=""[^>]*>30秒后执行当前只读预览/u);
  });
});

describe('固定production验收快照可见性', () => {
  const buildId = 'a'.repeat(64);
  function snapshot({
    path = `/acceptance-snapshots/${buildId}/index.html`,
    id = buildId,
    mode = 'production',
    hostname = 'localhost',
    protocol = 'https:',
    count = 1,
  } = {}) {
    vi.stubGlobal('location', { pathname: path, hostname, protocol, search: '?acceptance=1' });
    vi.stubGlobal('document', {
      querySelectorAll: (selector: string) =>
        Array.from({ length: count }, () => ({
          getAttribute: () => (selector.includes('acceptance-build-id') ? id : mode),
        })),
    });
  }

  it('仅本机、生产模式、唯一meta且完整构建ID与固定路径一致时显示，marker不授权mock/WPS宿主', async () => {
    vi.stubEnv('DEV', false);
    vi.stubEnv('PROD', true);
    snapshot();
    expect(excelRunnerAcceptanceBuildId()).toBe(buildId);
    const { host, runner } = setup();
    const preview = await runner.prepare('selection.inspect');
    const render = (adapter: HostAdapter) =>
      renderToStaticMarkup(
        createElement(ExcelRunnerAcceptance, {
          host: adapter,
          runner,
          preview,
          busy: false,
          onBusyChange: vi.fn(),
          onConsumePreview: vi.fn(),
          onExecuted: vi.fn(),
          onLocated: vi.fn(),
          onFailure: vi.fn(),
        }),
      );
    const markup = render(host);
    expect(markup).toContain('验收：延时调用真实Excel任务');
    expect(markup).toContain(buildId);
    expect(markup).not.toContain('30秒后恢复当前实例上一次修改');
    expect(render(new MockAdapter('sheet'))).toBe('');
    const wps = new MockAdapter('sheet');
    wps.info.id = 'wps';
    expect(render(wps)).toBe('');
  });

  it.each([
    { path: '/index.html?acceptance=1' },
    { path: `/acceptance-snapshots/${'b'.repeat(64)}/index.html` },
    { path: `/acceptance-snapshots/${buildId}/../index.html` },
    { id: 'a'.repeat(12) },
    { mode: 'development' },
    { hostname: 'example.test' },
    { protocol: 'file:' },
    { count: 0 },
    { count: 2 },
  ])('任意参数、错路径/标记、非本机或重复meta均不能开放入口 %#', (change) => {
    vi.stubEnv('DEV', false);
    vi.stubEnv('PROD', true);
    snapshot(change);
    expect(excelRunnerAcceptanceBuildId()).toBeUndefined();
  });

  it('非production模式不能只靠页面marker开放固定快照入口', () => {
    vi.stubEnv('DEV', false);
    vi.stubEnv('PROD', false);
    snapshot();
    expect(excelRunnerAcceptanceBuildId()).toBeUndefined();
  });
});

describe('延时真实runner的单次派发和失败语义', () => {
  it('延时undo使用同一实例已有receipt，等待时取消不消费，开始后只调用一次', async () => {
    vi.useFakeTimers();
    const { runner } = setup();
    await runner.execute((await runner.prepare('sheet.wrap')).id);
    const history = structuredClone(runner.history);
    const undo = vi.spyOn(runner, 'undo');
    const notify = vi.fn();
    const dispatch = () =>
      scheduleExcelRunnerAcceptance('undo', 'attempt-only', () => runner.undo(), notify);
    const cancel = dispatch();
    await vi.advanceTimersByTimeAsync(29999);
    cancel();
    await vi.advanceTimersByTimeAsync(1);
    expect(undo).not.toHaveBeenCalled();
    expect(runner.history).toEqual(history);
    expect(runner.canUndo).toBe(true);
    dispatch();
    await vi.advanceTimersByTimeAsync(30000);
    expect(undo).toHaveBeenCalledOnce();
    expect(runner.canUndo).toBe(false);
    expect(runner.history).toHaveLength(history.length + 1);
    expect(notify).toHaveBeenLastCalledWith(
      expect.objectContaining({
        operation: 'undo',
        phase: 'completed',
        countsAsAcceptancePass: false,
      }),
    );
    await vi.advanceTimersByTimeAsync(60000);
    expect(undo).toHaveBeenCalledOnce();
  });

  it('恰在30秒调用真实execute一次，只记录固定状态且不自动宣布验收通过', async () => {
    vi.useFakeTimers();
    const { host, runner } = setup();
    const preview = await runner.prepare('selection.inspect');
    const read = vi.spyOn(host, 'readSelection');
    const execute = vi.spyOn(runner, 'execute');
    const traces: ExcelRunnerAcceptanceTrace[] = [];
    scheduleExcelRunnerAcceptance(
      'execute',
      preview.id,
      async () => {
        await runner.execute(preview.id);
      },
      (trace) => traces.push(trace),
    );
    await vi.advanceTimersByTimeAsync(29999);
    expect(execute).not.toHaveBeenCalled();
    await vi.advanceTimersByTimeAsync(1);
    expect(execute).toHaveBeenCalledExactlyOnceWith(preview.id);
    expect(read).toHaveBeenCalledOnce();
    expect(traces.map(({ phase }) => phase)).toEqual(['waiting', 'running', 'completed']);
    expect(traces.at(-1)).toMatchObject({
      operation: 'execute',
      targetId: preview.id,
      calledAt: expect.any(String),
      settledAt: expect.any(String),
      globalActiveWorkbookIdentityVerified: false,
      countsAsAcceptancePass: false,
    });
    await vi.advanceTimersByTimeAsync(120000);
    expect(execute).toHaveBeenCalledOnce();
    expect(vi.getTimerCount()).toBe(0);
  });

  it('调用前取消不消费预览；已经开始的调用不可取消或提前解锁，也没有超时重试', async () => {
    vi.useFakeTimers();
    const { runner } = setup();
    const preview = await runner.prepare('selection.inspect');
    const execute = vi.spyOn(runner, 'execute');
    const cancelled = vi.fn();
    const cancel = scheduleExcelRunnerAcceptance(
      'execute',
      preview.id,
      async () => {
        await runner.execute(preview.id);
      },
      cancelled,
    );
    await vi.advanceTimersByTimeAsync(29999);
    cancel();
    cancel();
    await vi.advanceTimersByTimeAsync(120000);
    expect(execute).not.toHaveBeenCalled();
    expect(cancelled).toHaveBeenLastCalledWith(expect.objectContaining({ phase: 'cancelled' }));
    await expect(runner.execute(preview.id)).resolves.toMatchObject({ canUndo: false });

    let settle!: () => void;
    const action = vi.fn(
      () =>
        new Promise<void>((resolve) => {
          settle = resolve;
        }),
    );
    const observed = vi.fn();
    const cancelRunning = scheduleExcelRunnerAcceptance(
      'locate',
      'existing-report',
      action,
      observed,
    );
    await vi.advanceTimersByTimeAsync(30000);
    cancelRunning();
    await vi.advanceTimersByTimeAsync(120000);
    expect(action).toHaveBeenCalledOnce();
    expect(observed).toHaveBeenLastCalledWith(expect.objectContaining({ phase: 'running' }));
    expect(vi.getTimerCount()).toBe(0);
    settle();
    await vi.advanceTimersByTimeAsync(0);
    expect(observed).toHaveBeenLastCalledWith(expect.objectContaining({ phase: 'completed' }));
  });

  it('真实execute的可信读取拒绝只标refused，消费pending、保留history和undo', async () => {
    vi.useFakeTimers();
    const { host, runner } = setup();
    await runner.execute((await runner.prepare('sheet.wrap')).id);
    const history = runner.history;
    const preview = await runner.prepare('selection.inspect');
    vi.spyOn(host, 'readSelection').mockRejectedValueOnce(
      excelSelectionReadUnavailable({ code: 'InvalidSelection' }),
    );
    const apply = vi.spyOn(host, 'apply');
    const notify = vi.fn();
    scheduleExcelRunnerAcceptance(
      'execute',
      preview.id,
      async () => {
        await runner.execute(preview.id);
      },
      notify,
    );
    await vi.advanceTimersByTimeAsync(30000);
    expect(notify).toHaveBeenLastCalledWith(
      expect.objectContaining({
        phase: 'refused',
        errorCode: 'STALE_SELECTION',
        countsAsAcceptancePass: false,
      }),
    );
    expect(apply).not.toHaveBeenCalled();
    expect(runner.history).toEqual(history);
    expect(runner.canUndo).toBe(true);
    await expect(runner.execute(preview.id)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
    await runner.undo();
    expect(runner.canUndo).toBe(false);
  });

  it('延时期间生成新预览时旧id仍由真实runner拒绝EXPIRED_TASK', async () => {
    vi.useFakeTimers();
    const { runner } = setup();
    const first = await runner.prepare('selection.inspect');
    const notify = vi.fn();
    scheduleExcelRunnerAcceptance(
      'execute',
      first.id,
      async () => {
        await runner.execute(first.id);
      },
      notify,
    );
    const fresh = await runner.prepare('selection.inspect');
    await vi.advanceTimersByTimeAsync(30000);
    expect(notify).toHaveBeenLastCalledWith(
      expect.objectContaining({ phase: 'failed', errorCode: 'EXPIRED_TASK' }),
    );
    await expect(runner.execute(fresh.id)).resolves.toBeDefined();
  });

  it('真实locate拒绝后保留同一报告；无需prepare即可延时重试正控', async () => {
    vi.useFakeTimers();
    const { host, runner } = setup();
    const report = await runner.execute((await runner.prepare(reportFeature.id)).id);
    const finding = report.findings![0]!;
    const prepare = vi.spyOn(runner, 'prepare');
    const locate = vi
      .spyOn(host, 'locate')
      .mockRejectedValueOnce(new HelperError('STALE_SELECTION', '无法核验'));
    const notify = vi.fn();
    const schedule = () =>
      scheduleExcelRunnerAcceptance('locate', finding.id, () => runner.locate(finding.id), notify);
    schedule();
    await vi.advanceTimersByTimeAsync(30000);
    expect(notify).toHaveBeenLastCalledWith(expect.objectContaining({ phase: 'refused' }));
    expect(host.locatedCell).toBeUndefined();
    schedule();
    await vi.advanceTimersByTimeAsync(30000);
    expect(notify).toHaveBeenLastCalledWith(expect.objectContaining({ phase: 'completed' }));
    expect(host.locatedCell).toEqual({ row: 1, column: 0 });
    expect(locate).toHaveBeenCalledTimes(2);
    expect(prepare).not.toHaveBeenCalled();
  });

  it('任意原生错误只产生other，不读取其code/message/getter或泄露路径', async () => {
    vi.useFakeTimers();
    const getter = vi.fn(() => 'PRIVATE');
    const data = { code: { get: getter }, message: { get: getter } };
    const failures = [
      Object.defineProperties({}, data),
      Object.defineProperties(Object.create(HelperError.prototype), data),
      new Proxy(
        {},
        {
          getPrototypeOf: () => {
            throw new Error('PRIVATE');
          },
        },
      ),
    ];
    const notify = vi.fn();
    for (const failure of failures) {
      scheduleExcelRunnerAcceptance(
        'execute',
        'preview',
        async () => {
          throw failure;
        },
        notify,
      );
      await vi.advanceTimersByTimeAsync(30000);
      expect(notify).toHaveBeenLastCalledWith(
        expect.objectContaining({ phase: 'failed', errorCode: 'other' }),
      );
    }
    expect(getter).not.toHaveBeenCalled();
    expect(JSON.stringify(notify.mock.calls)).not.toContain('PRIVATE');
  });
});
