import { afterEach, describe, expect, it, vi } from 'vitest';
import { MockAdapter } from '../../src/adapters/mock/adapter';
import { WpsAdapter } from '../../src/adapters/wps/adapter';
import type { ActionPlan, FeatureDefinition, HostId } from '../../src/core/contracts';
import { MAX_HEADING_SELECTION_DIAGNOSTIC_LENGTH } from '../../src/core/document-style-diagnostic';
import { HelperError } from '../../src/core/errors';
import { FeatureRegistry } from '../../src/core/registry';
import { TaskRunner } from '../../src/core/runner';
import { excelSelectionReadUnavailable } from '../../src/core/selection-read-failure';
import { features } from '../../src/features';

const setup = () => {
  const host = new MockAdapter();
  return { host, runner: new TaskRunner(host, new FeatureRegistry(features)) };
};

async function executeFailure(runner: TaskRunner, id: string): Promise<HelperError> {
  try {
    await runner.execute(id);
  } catch (error) {
    if (error instanceof HelperError) return error;
    throw error;
  }
  throw new Error('Expected execute to reject.');
}

afterEach(() => vi.unstubAllEnvs());

describe('任务执行边界', () => {
  it('Office表格execute仅转换可信只读边界信号、中性拒绝、消费预览并保留上次恢复', async () => {
    const host = new MockAdapter('sheet');
    host.info.id = 'office';
    const runner = new TaskRunner(host, new FeatureRegistry(features));
    await runner.execute((await runner.prepare('sheet.wrap')).id);
    const history = runner.history;
    const preview = await runner.prepare('sheet.header');
    const before = await host.readSelection({ includeSheetLayout: true });
    const failure = excelSelectionReadUnavailable({ code: 'InvalidSelection' });
    const read = vi.spyOn(host, 'readSelection').mockRejectedValueOnce(failure);
    const apply = vi.spyOn(host, 'apply');

    await expect(runner.execute(preview.id)).rejects.toMatchObject({
      code: 'STALE_SELECTION',
      message: '当前选区无法核验，本次尚未执行。请回到原文件，重新选择单一区域并重新预览。',
    });
    expect(read).toHaveBeenCalledOnce();
    expect(apply).not.toHaveBeenCalled();
    expect(runner.history).toEqual(history);
    expect(runner.canUndo).toBe(true);
    await expect(runner.execute(preview.id)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
    expect(read).toHaveBeenCalledOnce();
    expect(await host.readSelection({ includeSheetLayout: true })).toEqual(before);
    await runner.undo();
    expect(runner.canUndo).toBe(false);
    expect((await host.readSelection({ includeSheetLayout: true })).sheetLayout?.wrapText).toEqual([
      [false],
      [false],
      [false],
      [false],
    ]);
  });

  it.each(['mock', 'wps'] as const)('%s表格不转换同名原生错误', async (id) => {
    const host = new MockAdapter('sheet');
    host.info.id = id;
    const runner = new TaskRunner(host, new FeatureRegistry(features));
    const preview = await runner.prepare('selection.inspect');
    const failure = excelSelectionReadUnavailable({ code: 'InvalidSelection' });
    vi.spyOn(host, 'readSelection').mockRejectedValueOnce(failure);
    await expect(runner.execute(preview.id)).rejects.toBe(failure);
  });

  it('Office文字不转换同名错误', async () => {
    const { host, runner } = setup();
    host.info.id = 'office';
    const preview = await runner.prepare('selection.inspect');
    const failure = excelSelectionReadUnavailable({ code: 'InvalidSelection' });
    vi.spyOn(host, 'readSelection').mockRejectedValueOnce(failure);
    await expect(runner.execute(preview.id)).rejects.toBe(failure);
  });

  it.each([
    { code: 'InvalidSelection' },
    { code: 'InvalidSelection private suffix' },
    { code: 'invalidselection' },
    { code: 'InactiveWorkbook' },
    { message: 'InvalidSelection' },
    { cause: { code: 'InvalidSelection' } },
    Object.create({ code: 'InvalidSelection' }),
    new HelperError('UNAVAILABLE', '原生读取暂不可用'),
  ])('Office表格不读外部错误code，未品牌化的同名、未知或伪造错误原样传播 %#', async (failure) => {
    const host = new MockAdapter('sheet');
    host.info.id = 'office';
    const runner = new TaskRunner(host, new FeatureRegistry(features));
    const preview = await runner.prepare('selection.inspect');
    vi.spyOn(host, 'readSelection').mockRejectedValueOnce(failure);
    await expect(runner.execute(preview.id)).rejects.toBe(failure);
  });

  it('原生错误getter不执行、descriptor陷阱失败仍传播原错误', async () => {
    const getter = vi.fn(() => 'InvalidSelection');
    const accessor = Object.defineProperty({}, 'code', { get: getter });
    const proxy = new Proxy(
      {},
      {
        getOwnPropertyDescriptor: () => {
          throw new Error('private');
        },
      },
    );
    for (const failure of [accessor, proxy]) {
      const host = new MockAdapter('sheet');
      host.info.id = 'office';
      const runner = new TaskRunner(host, new FeatureRegistry(features));
      const preview = await runner.prepare('selection.inspect');
      vi.spyOn(host, 'readSelection').mockRejectedValueOnce(failure);
      await expect(runner.execute(preview.id)).rejects.toBe(failure);
    }
    expect(getter).not.toHaveBeenCalled();
  });

  it('prepare的品牌读取信号保持UNAVAILABLE，apply阶段也不转成首写前拒绝', async () => {
    const host = new MockAdapter('sheet');
    host.info.id = 'office';
    const runner = new TaskRunner(host, new FeatureRegistry(features));
    const failure = excelSelectionReadUnavailable({ code: 'InvalidSelection' });
    vi.spyOn(host, 'readSelection').mockRejectedValueOnce(failure);
    await expect(runner.prepare('selection.inspect')).rejects.toBe(failure);
    const preview = await runner.prepare('sheet.wrap');
    vi.spyOn(host, 'apply').mockRejectedValueOnce(failure);
    await expect(runner.execute(preview.id)).rejects.toBe(failure);
  });

  it('预览不会修改文件，确认执行后可恢复原始字号', async () => {
    const { host, runner } = setup();
    const before = await host.readSelection();
    const preview = await runner.prepare('text.enlarge');
    expect((await host.readSelection()).fontSize).toBe(before.fontSize);
    expect(preview.changesDocument).toBe(true);
    await runner.execute(preview.id);
    expect((await host.readSelection()).fontSize).toBe(22);
    expect(runner.canUndo).toBe(true);
    await runner.undo();
    expect((await host.readSelection()).fontSize).toBe(18);
    expect(runner.canUndo).toBe(false);
  });
  it('明确字号会进入预览并按指定值执行', async () => {
    const { host, runner } = setup();
    const preview = await runner.prepare('text.enlarge', { fontSize: 30 });
    expect(preview.summary).toContain('30 磅');
    expect((await host.readSelection()).fontSize).toBe(18);
    await runner.execute(preview.id);
    expect((await host.readSelection()).fontSize).toBe(30);
  });

  it('拒绝已取消或重复执行的预览', async () => {
    const { runner } = setup();
    const first = await runner.prepare('text.enlarge');
    runner.cancel(first.id);
    await expect(runner.execute(first.id)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
    const second = await runner.prepare('text.enlarge');
    await runner.execute(second.id);
    await expect(runner.execute(second.id)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
  });

  it('生成新预览会使旧预览失效', async () => {
    const { runner } = setup();
    const first = await runner.prepare('text.enlarge');
    await runner.prepare('selection.inspect');
    await expect(runner.execute(first.id)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
  });

  it('预览后文档改变时拒绝写入', async () => {
    const { host, runner } = setup();
    const preview = await runner.prepare('text.enlarge');
    await host.apply({ type: 'text.resize', size: 30 }, await host.readSelection());
    await expect(runner.execute(preview.id)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect((await host.readSelection()).fontSize).toBe(30);
  });

  it('DEV Office 全文标题执行前首差只用两次既有读取，拒绝写入并消耗预览', async () => {
    vi.stubEnv('DEV', true);
    const { host, runner } = setup();
    host.info.id = 'office';
    const originalRead = host.readSelection.bind(host);
    const read = vi.spyOn(host, 'readSelection');
    const apply = vi.spyOn(host, 'apply');
    const preview = await runner.prepare('text.documentStyles');
    read.mockImplementationOnce(async (options) => ({
      ...(await originalRead(options)),
      documentId: 'C:\\PRIVATE\\secret.docx?token=SECRET',
    }));

    const failure = await executeFailure(runner, preview.id);

    expect(failure.code).toBe('STALE_SELECTION');
    expect(failure.message).toMatch(
      /^文件内容或选中范围变了，请重新预览后再操作。 \[DEV heading-selection /u,
    );
    const diagnostic = JSON.parse(
      failure.message.split(' [DEV heading-selection ')[1]!.slice(0, -1),
    );
    expect(diagnostic).toMatchObject({
      phase: 'runner-pre-execute',
      firstField: 'documentId',
      documentIdEqual: false,
      textEqual: true,
      styleEqual: true,
      revisionEqual: true,
    });
    expect(failure.message).not.toMatch(/PRIVATE|secret|SECRET|token/u);
    expect(failure.message.length).toBeLessThan(MAX_HEADING_SELECTION_DIAGNOSTIC_LENGTH + 50);
    expect(read).toHaveBeenCalledTimes(2);
    expect(read).toHaveBeenNthCalledWith(1, { includeDocumentParagraphs: true });
    expect(read).toHaveBeenNthCalledWith(2, { includeDocumentParagraphs: true });
    expect(apply).not.toHaveBeenCalled();
    expect(runner.history).toEqual([]);
    expect(runner.canUndo).toBe(false);
    await expect(runner.execute(preview.id)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
    expect(read).toHaveBeenCalledTimes(2);
    expect(apply).not.toHaveBeenCalled();
  });

  it.each([
    [false, 'office', 'text.documentStyles'],
    [true, 'mock', 'text.documentStyles'],
    [true, 'wps', 'text.documentStyles'],
    [true, 'office', 'text.enlarge'],
    [true, 'office', 'selection.inspect'],
  ] as const)('DEV=%s、宿主=%s、功能=%s 保留原始冲突提示', async (dev, hostId, featureId) => {
    vi.stubEnv('DEV', dev);
    const { host, runner } = setup();
    host.info.id = hostId satisfies HostId;
    const originalRead = host.readSelection.bind(host);
    const read = vi.spyOn(host, 'readSelection');
    const apply = vi.spyOn(host, 'apply');
    const preview = await runner.prepare(featureId);
    read.mockImplementationOnce(async (options) => ({
      ...(await originalRead(options)),
      documentId: 'changed',
    }));
    expect(await executeFailure(runner, preview.id)).toMatchObject({
      code: 'STALE_SELECTION',
      message: '文件内容或选中范围变了，请重新预览后再操作。',
    });
    expect(read).toHaveBeenCalledTimes(2);
    expect(apply).not.toHaveBeenCalled();
  });

  it('DEV 首差诊断遇到抛错 getter 时保留原冲突并安全回退，不增加读取', async () => {
    vi.stubEnv('DEV', true);
    const { host, runner } = setup();
    host.info.id = 'office';
    const originalRead = host.readSelection.bind(host);
    const read = vi.spyOn(host, 'readSelection');
    const apply = vi.spyOn(host, 'apply');
    const preview = await runner.prepare('text.documentStyles');
    let accesses = 0;
    read.mockImplementationOnce(async (options) => {
      const current = await originalRead(options);
      current.documentId = 'PRIVATE';
      const paragraphs = current.documentParagraphs;
      Object.defineProperty(current, 'documentParagraphs', {
        get() {
          if (++accesses > 1) throw new Error('PRIVATE token=SECRET');
          return paragraphs;
        },
      });
      return current;
    });

    expect(await executeFailure(runner, preview.id)).toMatchObject({
      code: 'STALE_SELECTION',
      message:
        '文件内容或选中范围变了，请重新预览后再操作。 [DEV heading-selection {"phase":"runner-pre-execute","status":"unavailable"}]',
    });
    expect(accesses).toBe(2);
    expect(read).toHaveBeenCalledTimes(2);
    expect(apply).not.toHaveBeenCalled();
  });

  it('DEV 执行前原生读取错误原样传播，不被标成比较阶段错误', async () => {
    vi.stubEnv('DEV', true);
    const { host, runner } = setup();
    host.info.id = 'office';
    const read = vi.spyOn(host, 'readSelection');
    const apply = vi.spyOn(host, 'apply');
    const preview = await runner.prepare('text.documentStyles');
    const failure = new HelperError('STALE_SELECTION', '原生读取拒绝');
    read.mockRejectedValueOnce(failure);

    await expect(runner.execute(preview.id)).rejects.toBe(failure);
    expect(read).toHaveBeenCalledTimes(2);
    expect(apply).not.toHaveBeenCalled();
  });

  it('修改后发生其他编辑时拒绝恢复，避免覆盖新编辑', async () => {
    const { host, runner } = setup();
    await runner.execute((await runner.prepare('text.enlarge')).id);
    await host.apply({ type: 'text.resize', size: 36 }, await host.readSelection());
    await expect(runner.undo()).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
    expect((await host.readSelection()).fontSize).toBe(36);
  });

  it.each(['EXPIRED_TASK', 'INVALID_PLAN'] as const)(
    '宿主以 %s 拒绝失效或部分恢复后，不保留可再次点击的恢复入口',
    async (code) => {
      const { host, runner } = setup();
      await runner.execute((await runner.prepare('text.enlarge')).id);
      const history = [...runner.history];
      const failure = new HelperError(code, '宿主恢复未完成，请核对原文。');
      const undo = vi.spyOn(host, 'undo').mockRejectedValueOnce(failure);

      await expect(runner.undo()).rejects.toBe(failure);
      expect(runner.canUndo).toBe(false);
      expect(runner.history).toEqual(history);
      await expect(runner.undo()).rejects.toMatchObject({ code: 'UNAVAILABLE' });
      expect(undo).toHaveBeenCalledTimes(1);
    },
  );

  it.each([
    new HelperError('STALE_SELECTION', '请回到原工作表后再恢复。'),
    new HelperError('UNAVAILABLE', '当前文档受保护，请解除保护后再恢复。'),
    new HelperError('HOST_CONNECTION', '宿主连接暂不可用。'),
    new Error('未知宿主错误'),
  ])('写前冲突或未证明凭证失效的错误保留恢复入口：%s', async (failure) => {
    const { host, runner } = setup();
    await runner.execute((await runner.prepare('text.enlarge')).id);
    const history = [...runner.history];
    const undo = vi.spyOn(host, 'undo').mockRejectedValueOnce(failure);

    await expect(runner.undo()).rejects.toBe(failure);
    expect(runner.canUndo).toBe(true);
    expect(runner.history).toEqual(history);
    await runner.undo();
    expect(undo).toHaveBeenCalledTimes(2);
    expect(runner.canUndo).toBe(false);
    expect((await host.readSelection()).fontSize).toBe(18);
  });

  it('读取信息不会清掉上次可恢复修改', async () => {
    const { runner } = setup();
    await runner.execute((await runner.prepare('text.enlarge')).id);
    await runner.execute((await runner.prepare('selection.inspect')).id);
    expect(runner.canUndo).toBe(true);
  });

  it('执行互斥，连续点击不会并发读取和写入', async () => {
    const { host, runner } = setup();
    const original = host.readSelection.bind(host);
    let release!: () => void;
    vi.spyOn(host, 'readSelection').mockImplementationOnce(async () => {
      await new Promise<void>((resolve) => {
        release = resolve;
      });
      return original();
    });
    const first = runner.prepare('text.enlarge');
    await expect(runner.prepare('text.enlarge')).rejects.toMatchObject({ code: 'BUSY' });
    release();
    await first;
  });

  it('功能不能通过漏报能力需求绕过宿主的写入限制', async () => {
    const hostile: FeatureDefinition = {
      ...features[0]!,
      requires: ['selection.read'],
      prepare: () => ({ summary: '修改', plan: { type: 'text.resize', size: 22 } }),
    };
    const host = new WpsAdapter('sheet', () => ({
      ActiveWorkbook: { Name: 'example.xlsx' },
      Selection: { Rows: { Count: 1 }, Columns: { Count: 1 }, Address: 'A1', Value2: 1 },
    }));
    hostile.kinds = ['sheet'];
    const runner = new TaskRunner(host, new FeatureRegistry([hostile]));
    await expect(runner.prepare(hostile.id)).rejects.toMatchObject({ code: 'UNAVAILABLE' });
  });

  it.each([NaN, Infinity, 0, 200])('拒绝无效字号 %s', async (size) => {
    const invalid = {
      ...features[0]!,
      prepare: () => ({ summary: '修改', plan: { type: 'text.resize', size } as ActionPlan }),
    };
    const runner = new TaskRunner(new MockAdapter(), new FeatureRegistry([invalid]));
    await expect(runner.prepare(invalid.id)).rejects.toMatchObject({ code: 'INVALID_PLAN' });
  });

  it('快照返回值与宿主内部数据隔离', async () => {
    const { host } = setup();
    const snapshot = await host.readSelection();
    snapshot.text = '外部改动';
    expect((await host.readSelection()).text).toBe('社区活动通知');
  });
});
