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

describe('连续修改共用组起点的整份备份', () => {
  function backedSetup() {
    const f = setup();
    let available = true;
    Object.defineProperty(f.host, 'canBackupFile', { get: () => available });
    const capture = vi.fn(async () => ({
      name: '组起点.docx',
      bytes: new Uint8Array([(await f.host.readSelection()).fontSize!]),
    }));
    Object.assign(f.host, { captureFileBackup: capture });
    const write = async (size: number, backupFile = true) => {
      const task = await f.runner.prepare('text.enlarge', { fontSize: size });
      await f.runner.execute(task.id, { backupFile });
      return task;
    };
    return { ...f, capture, write, unavailable: () => (available = false) };
  }

  it('首次成功备份后连续三步不再调用未保存副本接口，三次恢复及备份字节仍正确', async () => {
    const f = backedSetup();
    await f.write(20);
    f.unavailable();
    f.capture.mockRejectedValue(new Error('当前未保存副本接口不可用'));
    const second = await f.runner.prepare('text.bold');
    expect(f.runner.canBackupFile).toBe(false);
    expect(f.runner.reusesFileBackup(second.id)).toBe(true);
    await f.runner.execute(second.id, { backupFile: true });
    await f.write(24);
    expect(f.capture).toHaveBeenCalledTimes(1);
    expect(f.runner.getFileBackup().bytes).toEqual(new Uint8Array([18]));
    expect(f.runner.undoHistory).toHaveLength(3);
    await f.runner.undo();
    expect((await f.host.readSelection()).fontSize).toBe(20);
    expect((await f.host.readSelection()).bold).toBe(true);
    await f.runner.undo();
    expect((await f.host.readSelection()).bold).toBe(false);
    await f.runner.undo();
    expect((await f.host.readSelection()).fontSize).toBe(18);
    const next = await f.runner.prepare('text.enlarge', { fontSize: 26 });
    expect(f.runner.reusesFileBackup(next.id)).toBe(false);
    await expect(f.runner.execute(next.id, { backupFile: true })).rejects.toMatchObject({
      code: 'UNAVAILABLE',
    });
  });

  it('中途才勾选备份时，撤到该组起点便失效，不能借更早历史继续复用', async () => {
    const f = backedSetup();
    await f.write(20, false);
    await f.write(22);
    await f.write(24);
    expect(f.capture).toHaveBeenCalledTimes(1);
    expect(f.runner.getFileBackup().bytes).toEqual(new Uint8Array([20]));
    await f.runner.undo();
    await f.runner.undo();
    expect(f.runner.undoHistory).toHaveLength(1);
    const next = await f.runner.prepare('text.enlarge', { fontSize: 26 });
    expect(f.runner.reusesFileBackup(next.id)).toBe(false);
    await f.runner.execute(next.id, { backupFile: true });
    expect(f.capture).toHaveBeenCalledTimes(2);
    expect(f.runner.getFileBackup().bytes).toEqual(new Uint8Array([20]));
  });

  it.each(['clear', 'unchecked', 'other-document', 'failed-write', 'history-trimmed'] as const)(
    '%s后不沿用旧组备份，历史或宿主状态不会绕过首次备份',
    async (reason) => {
      const f = backedSetup();
      await f.write(20);
      if (reason === 'clear') f.runner.clearFileBackup();
      if (reason === 'unchecked') await f.write(22, false);
      if (reason === 'other-document') {
        const read = f.host.readSelection.bind(f.host);
        vi.spyOn(f.host, 'readSelection').mockImplementationOnce(async () => ({
          ...(await read()),
          documentId: 'another-document',
        }));
        const other = await f.runner.prepare('selection.inspect');
        f.runner.cancel(other.id);
      }
      if (reason === 'failed-write') {
        vi.spyOn(f.host, 'apply').mockRejectedValueOnce(
          new HelperError('INVALID_PLAN', '写入失败'),
        );
        await expect(f.write(22)).rejects.toMatchObject({ code: 'INVALID_PLAN' });
      }
      if (reason === 'history-trimmed') {
        for (const size of [22, 24, 26, 28, 30]) await f.write(size);
      }
      const next = await f.runner.prepare('text.enlarge', { fontSize: 32 });
      expect(f.runner.reusesFileBackup(next.id)).toBe(false);
      await f.runner.execute(next.id, { backupFile: true });
      expect(f.capture).toHaveBeenCalledTimes(2);
    },
  );

  it('捕获失败或首次写入拒绝后，旧文件字节不能变成可复用的成功组', async () => {
    const f = backedSetup();
    f.capture.mockRejectedValueOnce(new HelperError('STALE_SELECTION', '备份连接变化'));
    await expect(f.write(20)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(f.runner.fileBackup).toBeUndefined();
    vi.spyOn(f.host, 'apply').mockRejectedValueOnce(new HelperError('STALE_SELECTION', '范围变化'));
    await expect(f.write(20)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    const next = await f.runner.prepare('text.enlarge', { fontSize: 22 });
    expect(f.runner.reusesFileBackup(next.id)).toBe(false);
    await f.runner.execute(next.id, { backupFile: true });
    expect(f.capture).toHaveBeenCalledTimes(3);
  });

  it('不可撤回写入结束当前组；报告不占步骤，冲突仍在写入前拒绝', async () => {
    const f = backedSetup();
    await f.write(20);
    const report = await f.runner.prepare('selection.inspect');
    await f.runner.execute(report.id, { backupFile: true });
    const next = await f.runner.prepare('text.enlarge', { fontSize: 22 });
    expect(f.runner.reusesFileBackup(next.id)).toBe(true);
    const current = await f.host.readSelection();
    await f.host.apply({ type: 'text.resize', size: 26 }, current);
    await expect(f.runner.execute(next.id, { backupFile: true })).rejects.toMatchObject({
      code: 'STALE_SELECTION',
    });
    expect(f.capture).toHaveBeenCalledTimes(1);
    expect((await f.host.readSelection()).fontSize).toBe(26);
    const apply = f.host.apply.bind(f.host);
    vi.spyOn(f.host, 'apply').mockImplementationOnce(async (plan, selection) => ({
      ...(await apply(plan, selection)),
      canUndo: false,
    }));
    await f.write(28);
    expect(f.runner.canUndo).toBe(false);
    const after = await f.runner.prepare('text.enlarge', { fontSize: 30 });
    expect(f.runner.reusesFileBackup(after.id)).toBe(false);
    await f.runner.execute(after.id, { backupFile: true });
    expect(f.capture).toHaveBeenCalledTimes(2);
  });
});
