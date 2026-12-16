import { describe, expect, it, vi } from 'vitest';
import { MockAdapter } from '../adapters/mock/adapter';
import { features } from '../features';
import { HelperError, UndoReadbackMismatch } from './errors';
import { FeatureRegistry } from './registry';
import { TaskRunner } from './runner';

function setup() {
  const host = new MockAdapter();
  const runner = new TaskRunner(host, new FeatureRegistry(features));
  const resize = async (fontSize: number) => {
    const task = await runner.prepare('text.enlarge', { fontSize });
    await runner.execute(task.id);
    return task;
  };
  return { host, runner, resize };
}

describe('会话内多步恢复', () => {
  it('保留最近五个恢复点，包含所选的一步，历史只暴露元数据', async () => {
    const { host, runner, resize } = setup();
    const tasks = [];
    for (const size of [20, 22, 24, 26, 28, 30]) tasks.push(await resize(size));
    const history = runner.undoHistory;
    expect(history.map(({ id }) => id)).toEqual(
      tasks
        .slice(1)
        .reverse()
        .map(({ id }) => id),
    );
    expect(history.map(({ steps }) => steps)).toEqual([1, 2, 3, 4, 5]);
    expect(history[0]).toEqual({
      id: tasks[5]!.id,
      featureId: 'text.enlarge',
      title: tasks[5]!.title,
      target: tasks[5]!.target,
      time: runner.history[0]!.time,
      scope: '选中文字的字号',
      steps: 1,
    });
    Reflect.set(history[0]!, 'id', '伪造');
    expect(runner.undoHistory[0]!.id).toBe(tasks[5]!.id);
    await expect(runner.undo(tasks[0]!.id)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
    expect((await host.readSelection()).fontSize).toBe(30);
    const pending = await runner.prepare('text.bold');
    await runner.undo(tasks[3]!.id);
    expect((await host.readSelection()).fontSize).toBe(24);
    expect(runner.undoHistory.map(({ steps }) => steps)).toEqual([1, 2]);
    expect(runner.history.filter(({ status }) => status === 'restored')).toHaveLength(3);
    await expect(runner.execute(pending.id)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
    await runner.undo();
    expect((await host.readSelection()).fontSize).toBe(22);
    await runner.undo();
    expect((await host.readSelection()).fontSize).toBe(20);
    expect(runner.canUndo).toBe(false);
  });

  it('只为直接修改当前文件的有效预览提供备份，报告和另存副本不占恢复步骤', async () => {
    const { runner, resize } = setup();
    const first = await resize(22);
    expect(runner.changesSource(first.id)).toBe(false);
    const report = await runner.prepare('selection.inspect');
    expect(runner.changesSource(report.id)).toBe(false);
    await runner.execute(report.id, { backupFile: true });
    const copy = await runner.prepare('document.saveCopy', { fileName: '我的副本.docx' });
    expect(runner.changesSource(copy.id)).toBe(false);
    await runner.execute(copy.id, { backupFile: true });
    expect(runner.undoHistory.map(({ id }) => id)).toEqual([first.id]);
    const change = await runner.prepare('text.bold');
    expect(runner.changesSource(change.id)).toBe(true);
    expect(runner.canBackupFile).toBe(false);
    await expect(runner.execute(change.id, { backupFile: true })).rejects.toMatchObject({
      code: 'UNAVAILABLE',
    });
    expect(runner.undoHistory.map(({ id }) => id)).toEqual([first.id]);
    await runner.undo();
  });

  it('前一步恢复完成后遇到冲突，保留可重试的部分并列出进度', async () => {
    const { host, runner, resize } = setup();
    const first = await resize(20);
    const second = await resize(22);
    await resize(24);
    const undo = host.undo.bind(host);
    vi.spyOn(host, 'undo')
      .mockImplementationOnce(undo)
      .mockRejectedValueOnce(new HelperError('STALE_SELECTION', '原区域已改变。'));
    await expect(runner.undo(first.id)).rejects.toMatchObject({
      code: 'STALE_SELECTION',
      message: expect.stringContaining('已恢复 1 / 3 步'),
    });
    expect((await host.readSelection()).fontSize).toBe(22);
    expect(runner.undoHistory.map(({ id }) => id)).toEqual([second.id, first.id]);
    await runner.undo(first.id);
    expect((await host.readSelection()).fontSize).toBe(18);
  });

  it.each([
    new HelperError('INVALID_PLAN', '需要核对原文件。'),
    new UndoReadbackMismatch('恢复后读取的格式与原格式不符。'),
  ])('恢复中途写后核对失败时整条历史作废（$code）', async (failure) => {
    const { host, runner, resize } = setup();
    const first = await resize(20);
    await resize(22);
    await resize(24);
    const undo = host.undo.bind(host);
    vi.spyOn(host, 'undo').mockImplementationOnce(undo).mockRejectedValueOnce(failure);
    await expect(runner.undo(first.id)).rejects.toMatchObject({
      code: failure.code,
      message: expect.stringContaining('已恢复 1 / 3 步'),
    });
    expect(host.undo).toHaveBeenCalledTimes(2);
    expect(runner.undoHistory).toEqual([]);
  });

  it('执行期间拒绝并发撤销或预览，再次写入失败时清除原有恢复点', async () => {
    const { host, runner, resize } = setup();
    const first = await resize(20);
    await resize(22);
    await resize(24);
    const restoring = runner.undo(runner.undoHistory[1]!.id);
    await Promise.all([
      restoring,
      expect(runner.undo()).rejects.toMatchObject({ code: 'BUSY' }),
      expect(runner.prepare('text.bold')).rejects.toMatchObject({ code: 'BUSY' }),
    ]);
    expect(runner.undoHistory.map(({ id }) => id)).toEqual([first.id]);
    vi.spyOn(host, 'apply').mockRejectedValueOnce(new HelperError('INVALID_PLAN', '写入失败。'));
    await expect(resize(26)).rejects.toMatchObject({ code: 'INVALID_PLAN' });
    expect(runner.canUndo).toBe(false);
  });

  it('旧宿主仅保留一步，外部写入也不能被跳过', async () => {
    const { host, runner, resize } = setup();
    Reflect.set(host, 'retainUndo', undefined);
    await resize(20);
    const second = await resize(22);
    expect(runner.undoHistory.map(({ id }) => id)).toEqual([second.id]);
    await host.apply({ type: 'text.resize', size: 24 }, await host.readSelection());
    await expect(runner.undo()).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
    expect((await host.readSelection()).fontSize).toBe(24);
    expect(runner.canUndo).toBe(false);
  });
});
