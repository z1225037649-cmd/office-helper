import { describe, expect, it, vi } from 'vitest';
import { runExtendedCoreCycle } from '../../src/dev/extended-check-batch';
import type { ExtendedFeature } from '../../src/dev/extended-check-spec';

const coreOrder = ['prepare', 'cancel', 'prepare', 'supersede', 'prepare', 'confirm'];

function setup({ canUndo = true, failAt = -1 } = {}) {
  const calls: string[] = [];
  const completed: string[] = [];
  const failure = Object.assign(new Error('原始诊断错误'), { code: 'UNAVAILABLE' });
  const state: { undo: ExtendedFeature | undefined } = { undo: undefined };
  const operation = async (name: string) => {
    expect(completed).toEqual(calls);
    calls.push(name);
    await Promise.resolve();
    if (calls.length - 1 === failAt) throw failure;
    completed.push(name);
  };
  const session = {
    state,
    prepare: vi.fn(async (_feature: ExtendedFeature) => operation('prepare')),
    cancel: vi.fn(async () => operation('cancel')),
    supersede: vi.fn(async () => operation('supersede')),
    confirm: vi.fn(async () => {
      await operation('confirm');
      if (canUndo) state.undo = 'sheet.wrap';
    }),
    undo: vi.fn(async () => {
      await operation('undo');
      state.undo = undefined;
    }),
  };
  return { session, calls, completed, failure };
}

describe('扩展诊断核心循环（编排单测，不代表真实宿主通过）', () => {
  it.each<ExtendedFeature>(['sheet.autofit', 'sheet.wrap', 'sheet.header', 'sheet.print'])(
    '%s 按顺序等待公开操作，确认后有恢复凭据才恢复',
    async (feature) => {
      const { session, calls, completed } = setup();

      await expect(runExtendedCoreCycle(session, feature)).resolves.toBeUndefined();

      expect(calls).toEqual([...coreOrder, 'undo']);
      expect(completed).toEqual(calls);
      expect(session.prepare.mock.calls).toEqual([[feature], [feature], [feature]]);
      expect(session.state.undo).toBeUndefined();
    },
  );

  it('记录检查完成后没有恢复凭据，不调用 undo', async () => {
    const { session, calls } = setup({ canUndo: false });

    await runExtendedCoreCycle(session, 'sheet.checkRecords');

    expect(calls).toEqual(coreOrder);
    expect(session.prepare.mock.calls).toEqual([
      ['sheet.checkRecords'],
      ['sheet.checkRecords'],
      ['sheet.checkRecords'],
    ]);
    expect(session.undo).not.toHaveBeenCalled();
  });

  it('可修改功能确认后未产生恢复凭据时也不调用 undo', async () => {
    const { session, calls } = setup({ canUndo: false });

    await runExtendedCoreCycle(session, 'sheet.print');

    expect(calls).toEqual(coreOrder);
    expect(session.undo).not.toHaveBeenCalled();
  });

  it.each([...coreOrder, 'undo'].map((step, index) => ({ step, index })))(
    '第 $index 步 $step 抛错后立即停止，原样抛出 unsupported 错误',
    async ({ index }) => {
      const { session, calls, completed, failure } = setup({ failAt: index });

      await expect(runExtendedCoreCycle(session, 'sheet.wrap')).rejects.toBe(failure);

      expect(calls).toEqual([...coreOrder, 'undo'].slice(0, index + 1));
      expect(completed).toEqual([...coreOrder, 'undo'].slice(0, index));
    },
  );

  it.each<ExtendedFeature>(['document.saveCopy', 'document.exportPdf', 'document.notice'])(
    '%s 在任何 session 调用前拒绝',
    async (feature) => {
      const { session, calls } = setup();

      await expect(runExtendedCoreCycle(session, feature)).rejects.toThrow('不支持文件输出或通知');

      expect(calls).toEqual([]);
      expect(session.prepare).not.toHaveBeenCalled();
      expect(session.undo).not.toHaveBeenCalled();
    },
  );
});
