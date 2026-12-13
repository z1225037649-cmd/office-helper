import { afterEach, describe, expect, it, vi } from 'vitest';
import { OfficeAdapter } from './adapter';
import { FeatureRegistry } from '../../core/registry';
import { TaskRunner } from '../../core/runner';
import { features } from '../../features';
import {
  excelSelectionReadUnavailable,
  isExcelSelectionReadUnavailable,
} from '../../core/selection-read-failure';

function setupReadOnlyExcel() {
  const range = {
    address: 'Sheet1!A1:A2',
    rowCount: 2,
    columnCount: 1,
    values: [[1], [2]],
    load: vi.fn(),
  };
  const sheet = { id: 'sheet-1', load: vi.fn() };
  const selected = vi.fn(() => range);
  const context = {
    workbook: {
      getSelectedRange: selected,
      worksheets: { getActiveWorksheet: () => sheet },
    },
    sync: vi.fn(async () => undefined),
  };
  const run = vi.fn(async (callback: (value: typeof context) => Promise<unknown>) =>
    callback(context),
  );
  vi.stubGlobal('Office', {
    context: {
      document: { url: 'file:///book-a.xlsx' },
      requirements: { isSetSupported: () => false },
    },
  });
  vi.stubGlobal('Excel', { run });
  const host = new OfficeAdapter('sheet');
  const runner = new TaskRunner(host, new FeatureRegistry(features));
  return { host, runner, context, selected, run };
}

function setupReadOnlyWord() {
  const state = { text: '活动通知', size: 18 };
  const document = { url: 'https://example.test/通知.docx' };
  const compareLocationWith = vi.fn(() => {
    throw new Error('WordApi 1.3 unavailable');
  });
  const track = vi.fn();
  const untrack = vi.fn();
  const range = {
    get text() {
      return state.text;
    },
    font: {
      get size() {
        return state.size;
      },
      load: vi.fn(),
    },
    load: vi.fn(),
    compareLocationWith,
    track,
    untrack,
  };
  track.mockReturnValue(range);
  const context = { document: { getSelection: () => range }, sync: vi.fn(async () => undefined) };
  const run = vi.fn(async (...args: unknown[]) => {
    const callback = args.at(-1) as (value: typeof context) => Promise<unknown>;
    return callback(context);
  });
  vi.stubGlobal('Office', { context: { document } });
  vi.stubGlobal('Word', { run });

  const host = new OfficeAdapter('text', false);
  const runner = new TaskRunner(host, new FeatureRegistry(features));
  return { host, runner, state, document, compareLocationWith, track, untrack };
}

afterEach(() => {
  vi.unstubAllGlobals();
});

describe('旧版 Word 只读选区快照', () => {
  it('重复读取同一内容时身份稳定，且不依赖比较位置或跟踪句柄', async () => {
    const { host, compareLocationWith, track, untrack } = setupReadOnlyWord();
    const first = await host.readSelection();
    const second = await host.readSelection();

    expect(second).toEqual(first);
    expect(first).toMatchObject({ text: '活动通知', fontSize: 18 });
    host.dispose();
    expect(compareLocationWith).not.toHaveBeenCalled();
    expect(track).not.toHaveBeenCalled();
    expect(untrack).not.toHaveBeenCalled();
  });

  it('查看选中内容能够从预览执行到结果，不被自身第二次读取判为过期', async () => {
    const { runner } = setupReadOnlyWord();
    const preview = await runner.prepare('selection.inspect');

    await expect(runner.execute(preview.id)).resolves.toMatchObject({
      message: '当前选中 4 个字符，字号 18 磅。',
      canUndo: false,
    });
  });

  it.each(['text', 'size'] as const)('预览后 %s 改变时仍拒绝过期报告', async (field) => {
    const { runner, state } = setupReadOnlyWord();
    const preview = await runner.prepare('selection.inspect');
    if (field === 'text') state.text = '不同的文字';
    else state.size = 30;

    await expect(runner.execute(preview.id)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(runner.history).toEqual([]);
  });

  it('预览后文件 URL 改变时拒绝过期报告', async () => {
    const { runner, document } = setupReadOnlyWord();
    const preview = await runner.prepare('selection.inspect');
    document.url = 'https://example.test/其他文件.docx';

    await expect(runner.execute(preview.id)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
  });

  it('稳定的只读快照不会开放字号写入能力', async () => {
    const { host, state } = setupReadOnlyWord();
    const before = await host.readSelection();
    expect(host.info.capabilities).not.toContain('text.resize');
    expect(host.info.capabilities).not.toContain('text.documentRead');
    expect(host.info.capabilities).not.toContain('text.documentStyles');
    expect(host.info.capabilities).not.toContain('history.undo');

    await expect(host.apply({ type: 'text.resize', size: 22 }, before)).rejects.toMatchObject({
      code: 'UNAVAILABLE',
    });
    expect(state.size).toBe(18);
  });
});

describe('Excel已知只读run边界的选区读取拒绝', () => {
  it.each(['run', 'selection', 'sync'] as const)(
    '%s边界精确原生InvalidSelection仅产生可信UNAVAILABLE，prepare不冒称已执行过期',
    async (stage) => {
      const { host, runner, context, selected, run } = setupReadOnlyExcel();
      const native = { code: 'InvalidSelection', message: 'PRIVATE native detail' };
      if (stage === 'run') run.mockRejectedValueOnce(native);
      if (stage === 'selection')
        selected.mockImplementationOnce(() => {
          throw native;
        });
      if (stage === 'sync') context.sync.mockRejectedValueOnce(native);
      let observed: unknown;
      try {
        await runner.prepare('selection.inspect');
      } catch (error) {
        observed = error;
      }
      expect(observed).toMatchObject({
        code: 'UNAVAILABLE',
        message: '当前选区无法读取。请回到原文件，选择单一区域后重试。',
      });
      expect(isExcelSelectionReadUnavailable(observed)).toBe(true);
      expect(String(observed)).not.toContain('PRIVATE');
      expect(runner.history).toEqual([]);
      expect(await host.readSelection()).toMatchObject({ values: [[1], [2]] });
    },
  );

  it('真实OfficeAdapter的execute预检拒绝消费pending，不调用apply或写入完成记录', async () => {
    const { host, runner, context } = setupReadOnlyExcel();
    const preview = await runner.prepare('selection.inspect');
    const apply = vi.spyOn(host, 'apply');
    context.sync.mockRejectedValueOnce({ code: 'InvalidSelection' });

    await expect(runner.execute(preview.id)).rejects.toMatchObject({
      code: 'STALE_SELECTION',
      message: '当前选区无法核验，本次尚未执行。请回到原文件，重新选择单一区域并重新预览。',
    });
    expect(apply).not.toHaveBeenCalled();
    expect(runner.history).toEqual([]);
    await expect(runner.execute(preview.id)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
    const fresh = await runner.prepare('selection.inspect');
    await expect(runner.execute(fresh.id)).resolves.toMatchObject({ canUndo: false });
  });

  it.each([
    { code: 'InvalidSelectionSuffix' },
    { code: 'invalidselection' },
    { message: 'InvalidSelection' },
    { cause: { code: 'InvalidSelection' } },
    Object.create({ code: 'InvalidSelection' }),
  ])('未知、原型、消息和cause不品牌化，保持原错误 %#', async (failure) => {
    const { host, context } = setupReadOnlyExcel();
    context.sync.mockRejectedValueOnce(failure);
    await expect(host.readSelection()).rejects.toBe(failure);
    expect(isExcelSelectionReadUnavailable(failure)).toBe(false);
  });

  it('不执行code getter或原型遍历，descriptor陷阱也不能改变原错误', async () => {
    const getter = vi.fn(() => 'InvalidSelection');
    const accessor = Object.defineProperty({}, 'code', { get: getter });
    const trap = vi.fn(() => {
      throw new Error('PRIVATE');
    });
    const proxy = new Proxy({}, { getOwnPropertyDescriptor: trap });
    for (const failure of [accessor, proxy]) {
      const { host, context } = setupReadOnlyExcel();
      context.sync.mockRejectedValueOnce(failure);
      await expect(host.readSelection()).rejects.toBe(failure);
    }
    expect(getter).not.toHaveBeenCalled();
    expect(trap).toHaveBeenCalledOnce();
    const prototype = vi.fn(() => {
      throw new Error('PRIVATE prototype');
    });
    const exact = new Proxy({ code: 'InvalidSelection' }, { getPrototypeOf: prototype });
    expect(isExcelSelectionReadUnavailable(excelSelectionReadUnavailable(exact))).toBe(true);
    expect(prototype).not.toHaveBeenCalled();
  });
});
