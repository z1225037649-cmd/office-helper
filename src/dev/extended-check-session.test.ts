import { afterEach, describe, expect, it, vi } from 'vitest';
import type {
  ActionPlan,
  CellType,
  CellValue,
  ChangeReceipt,
  HostAdapter,
  HostInfo,
  SelectionReadOptions,
  SelectionSnapshot,
} from '../core/contracts';
import { HelperError } from '../core/errors';
import { TaskRunner } from '../core/runner';
import { assertSameSelection } from '../core/selection';
import type { ExtendedNativeState } from './extended-check-host';
import { ExtendedCheckSession } from './extended-check-session';
import {
  extendedMarker,
  extendedRows,
  fixtureText,
  peerFixtureConfig,
  type ExtendedConfig,
} from './extended-check-spec';

function config(kind: 'text' | 'sheet', host: 'office' | 'wps' = 'wps'): ExtendedConfig {
  const run = 'a'.repeat(32);
  const matrix = `${host}-${kind}` as const;
  const directory = `C:\\workspace\\output\\native\\extended\\${run}`;
  const fileName = `OfficeHelper-Extended-Test-${run}-${matrix}.${kind === 'text' ? 'docx' : 'xlsx'}`;
  return {
    schema: 1,
    run,
    matrix,
    host,
    kind,
    fileName,
    fixturePath: `${directory}\\fixtures\\${matrix}\\${fileName}`,
    resultDirectory: `${directory}\\results\\${matrix}`,
    text: fixtureText(run, matrix),
    values: structuredClone(extendedRows),
    notice: {
      title: `扩展诊断通知 ${run}`,
      time: '2026年11月28日 09:00（测试数据）',
      location: '隔离验收室（测试数据）',
      body: `${extendedMarker}\nRUN=${run}\nMATRIX=${matrix}`,
      contact: '测试联系人，不发送通知',
    },
  };
}

function nativeFixture(c: ExtendedConfig): ExtendedNativeState {
  if (c.kind === 'text') return { path: c.fixturePath, text: c.text };
  const values: unknown[][] = Array.from({ length: 12 }, () => Array<unknown>(6).fill(''));
  values[0]!.splice(0, 3, extendedMarker, c.run, c.matrix);
  c.values.forEach((row, r) => values[r + 2]!.splice(1, 5, ...row));
  values[11]![1] = 'OFFICE_HELPER_EXTENDED_OUTSIDE';
  values[11]![5] = 909;
  const formulas = Array.from({ length: 12 }, () => Array<string | null>(6).fill(null));
  formulas[7]![5] = '=SUM(F4:F5)';
  return {
    path: c.fixturePath,
    values,
    formulas,
    second: [['OFFICE_HELPER_EXTENDED_SECOND_SHEET', c.run, c.matrix]],
    catalogue: ['ExtendedData', 'ScopeSentinel'],
    widths: Array<number>(6).fill(11),
    bold: Array.from({ length: 12 }, () => Array<boolean>(6).fill(false)),
    wrap: Array.from({ length: 12 }, () => Array<boolean>(6).fill(false)),
    hidden: Array.from({ length: 12 }, (_, r) => r === 8),
    rowHeights: Array.from({ length: 12 }, (_, r) => (r === 8 ? 0 : 15)),
  };
}

/** In-memory host double; only the production TaskRunner is exercised here. */
class ProbeHost implements HostAdapter {
  readonly info: HostInfo;
  activeConfig: ExtendedConfig;
  native: ExtendedNativeState;
  documentId = 'original-source';
  target = 'B3:F10';
  navigationCount = 0;
  locateFailure?: Error;
  acceptChangedReport = false;
  afterLocateRejection?: () => void;
  print = {
    available: true,
    printArea: 'ExtendedData!B3:D6',
    orientation: 'portrait',
    zoom: 85,
    fitWide: 2,
    fitTall: 3,
  };
  constructor(readonly originalConfig: ExtendedConfig) {
    this.activeConfig = originalConfig;
    this.native = nativeFixture(originalConfig);
    this.info = {
      id: originalConfig.host,
      kind: originalConfig.kind,
      label: 'unit double, not native acceptance',
      capabilities: [
        'selection.read',
        'selection.locate',
        'document.saveCopy',
        'document.exportPdf',
        'document.notice',
        'sheet.wrap',
        'history.undo',
      ],
    };
  }
  snapshot(options?: SelectionReadOptions, originalRange = false): SelectionSnapshot {
    const c = this.activeConfig;
    const target = originalRange ? 'B3:F10' : this.target;
    const base = {
      documentId: this.documentId,
      documentName: c.fileName,
      kind: c.kind,
      targetId: target,
      targetLabel: `ExtendedData!${target}`,
      revision: '',
    };
    if (c.kind === 'text')
      return { ...base, text: this.native.text, revision: this.native.text!, fontSize: 12 };
    const values = structuredClone(
      target === 'B3:F10'
        ? this.native.values!.slice(2, 10).map((row) => row.slice(1, 6))
        : [[this.native.values![5]![3]]],
    ) as CellValue[][];
    return {
      ...base,
      values,
      revision: JSON.stringify(values),
      ...(options?.includeCellTypes
        ? {
            cellTypes: values.map((row) =>
              row.map((value): CellType => {
                if (value === '' || value === null) return 'empty';
                if (typeof value === 'number') return 'number';
                if (typeof value === 'boolean') return 'boolean';
                return 'text';
              }),
            ),
            rowScope: 'all' as const,
          }
        : {}),
      ...(options?.includePrintSettings ? { printSettings: structuredClone(this.print) } : {}),
    };
  }
  readSelection = vi.fn(async (options?: SelectionReadOptions) => this.snapshot(options));
  apply = vi.fn(async (_plan: Exclude<ActionPlan, { type: 'report' }>): Promise<ChangeReceipt> => ({
    token: 'unit-receipt',
    message: 'unit only',
    canUndo: false,
    outcome: 'completed',
  }));
  undo = vi.fn(async (_receipt: ChangeReceipt) => {});
  openResult = vi.fn(async (_id: string) => {});
  locate = vi.fn(async (expected: SelectionSnapshot, row: number, column: number) => {
    if (this.locateFailure) throw this.locateFailure;
    try {
      if (!this.acceptChangedReport)
        assertSameSelection(expected, this.snapshot({ includeCellTypes: true }, true));
    } catch (error) {
      this.afterLocateRejection?.();
      throw error;
    }
    this.navigationCount++;
    this.target = `${String.fromCharCode(66 + column)}${3 + row}`;
  });
  dispose = vi.fn();
  switchToPeer(): void {
    this.activeConfig = peerFixtureConfig(this.originalConfig);
    this.native = nativeFixture(this.activeConfig);
    this.documentId = 'same-run-peer';
    this.target = 'B3:F10';
  }
  restoreSource(): void {
    this.activeConfig = this.originalConfig;
    this.native = nativeFixture(this.originalConfig);
    this.documentId = 'original-source';
    this.target = 'B3:F10';
  }
}

async function setup(kind: 'text' | 'sheet' = 'sheet', hostName: 'office' | 'wps' = 'wps') {
  const c = config(kind, hostName);
  const host = new ProbeHost(c);
  const report = vi.fn(async (_stage: string, _details: Record<string, unknown>) => {});
  const local = vi.fn(async (_operation: string) => ({}));
  const observer = {
    read: vi.fn(async () => structuredClone(host.native)),
    readPeer: vi.fn(async () => structuredClone(host.native)),
    notice: vi.fn(async () => ({ source: host.native, text: '', independent: false })),
  };
  const session = new ExtendedCheckSession(host, c, observer, report, local);
  await session.initialize();
  return { c, host, report, local, observer, session };
}

async function checkedRecords(hostName: 'office' | 'wps' = 'wps') {
  const item = await setup('sheet', hostName);
  await item.session.action(() => item.session.prepare('sheet.checkRecords'));
  await item.session.action(() => item.session.confirm());
  item.host.native.values![5]![3] = 'STALE';
  item.host.target = 'D6';
  return item;
}

afterEach(() => vi.restoreAllMocks());

describe('同轮跨文件负向 probe 与原快照恢复锁', () => {
  it.each(['text', 'sheet'] as const)(
    'WPS %s 真正到达 runner.execute 并以 STALE 拒绝，不调用写入或导出',
    async (kind) => {
      const { host, session, local } = await setup(kind);
      await session.action(() => session.prepare('document.saveCopy'));
      host.switchToPeer();
      const before = structuredClone(host.native);
      const execute = vi.spyOn(TaskRunner.prototype, 'execute');
      await session.action(() => session.switchFileStale());
      expect(execute).toHaveBeenCalledOnce();
      expect(session.evidence.at(-1)).toMatchObject({ status: 'passed' });
      expect(host.native).toEqual(before);
      expect(host.apply).not.toHaveBeenCalled();
      expect(local).not.toHaveBeenCalled();
      expect(session.state.pending).toBeUndefined();
      expect(session.state.recovery).toBeDefined();
    },
  );

  it.each(['text', 'sheet'] as const)(
    'Office %s 明确未尝试 runner，汇总不计 STALE 自动通过',
    async (kind) => {
      const { session, host, report, observer } = await setup(kind, 'office');
      await session.action(() => session.prepare('document.saveCopy'));
      host.switchToPeer();
      const execute = vi.spyOn(TaskRunner.prototype, 'execute');
      await session.action(() => session.switchFileStale());
      expect(execute).not.toHaveBeenCalled();
      expect(observer.readPeer).not.toHaveBeenCalled();
      expect(host.apply).not.toHaveBeenCalled();
      expect(report).toHaveBeenLastCalledWith(
        'extended-case',
        expect.objectContaining({
          status: 'manual-required',
          runnerAttempted: false,
          countsAsStalePass: false,
        }),
      );
      await session.summary();
      expect(report).toHaveBeenLastCalledWith(
        'extended-summary',
        expect.objectContaining({
          acceptance: 'incomplete',
          recovery: expect.any(Object),
          stalePolicy: expect.stringContaining('人工说明不计 STALE_SELECTION 通过'),
        }),
      );
    },
  );

  it.each(['other-run', 'wrong-matrix', 'wrong-name', 'same-identity', 'wrong-kind'] as const)(
    '拒绝 %s，预检失败不能伪造 runner 的 STALE',
    async (mismatch) => {
      const { host, session } = await setup('text');
      await session.prepare('document.saveCopy');
      host.switchToPeer();
      if (mismatch === 'other-run')
        host.native.path = host.native.path.replaceAll('a'.repeat(32), 'b'.repeat(32));
      if (mismatch === 'wrong-matrix')
        host.native.text = host.native.text!.replace('office-text', 'wps-text');
      if (mismatch === 'wrong-name')
        host.activeConfig = { ...host.activeConfig, fileName: 'other.docx' };
      if (mismatch === 'same-identity') host.documentId = 'original-source';
      if (mismatch === 'wrong-kind')
        host.readSelection.mockResolvedValueOnce({ ...host.snapshot(), kind: 'sheet' });
      const execute = vi.spyOn(TaskRunner.prototype, 'execute');
      await expect(session.action(() => session.switchFileStale())).rejects.toThrow();
      expect(execute).not.toHaveBeenCalled();
      expect(host.apply).not.toHaveBeenCalled();
      expect(session.state.stopped).toBe(true);
      expect(
        session.evidence.some((item) => item.check.endsWith('switch-dedicated-file-stale')),
      ).toBe(false);
    },
  );

  it('真实 runner 读到 HOST_CONNECTION 时按本项失败停止，不能作为 unsupported 继续', async () => {
    const { host, session } = await setup('text');
    await session.prepare('document.saveCopy');
    host.switchToPeer();
    host.readSelection
      .mockResolvedValueOnce(host.snapshot())
      .mockRejectedValueOnce(new HelperError('HOST_CONNECTION', 'unit failure'));
    const execute = vi.spyOn(TaskRunner.prototype, 'execute');
    await expect(session.action(() => session.switchFileStale())).rejects.toThrow('未精确拒绝');
    expect(execute).toHaveBeenCalledOnce();
    expect(session.state.stopped).toBe(true);
    expect(session.state.recovery).toBeDefined();
    expect(session.evidence.at(-1)).toEqual({ check: 'operation', status: 'failed' });
    expect(host.apply).not.toHaveBeenCalled();
  });

  it('观察 peer 后抢先返回原稿也被写屏障拒绝，不能意外执行原有效导出', async () => {
    const { host, session, local } = await setup('text');
    await session.prepare('document.saveCopy');
    const sourceRead = host.snapshot();
    host.switchToPeer();
    host.readSelection.mockResolvedValueOnce(host.snapshot()).mockResolvedValueOnce(sourceRead);
    const execute = vi.spyOn(TaskRunner.prototype, 'execute');
    await expect(session.action(() => session.switchFileStale())).rejects.toThrow('未精确拒绝');
    expect(execute).toHaveBeenCalledOnce();
    expect(host.apply).not.toHaveBeenCalled();
    expect(local).not.toHaveBeenCalled();
    expect(session.state.stopped).toBe(true);
  });

  it('拒绝后的 peer 变化不能通过', async () => {
    const { host, session, observer } = await setup('sheet');
    await session.prepare('document.saveCopy');
    host.switchToPeer();
    const changed = structuredClone(host.native);
    changed.widths![1] = 20;
    observer.readPeer
      .mockResolvedValueOnce(structuredClone(host.native))
      .mockResolvedValueOnce(changed);
    const execute = vi.spyOn(TaskRunner.prototype, 'execute');
    await expect(session.action(() => session.switchFileStale())).rejects.toThrow('发生变化');
    expect(execute).toHaveBeenCalledOnce();
    expect(session.state.stopped).toBe(true);
    expect(host.apply).not.toHaveBeenCalled();
  });

  it('恢复锁禁止所有普通源操作与输出，只在完整原 snapshot 匹配后解除', async () => {
    const { host, session, local, observer } = await setup('text');
    await session.prepare('document.saveCopy');
    host.switchToPeer();
    await session.switchFileStale();
    const reads = observer.read.mock.calls.length;
    const operations = [
      () => session.prepare('document.saveCopy'),
      () => session.cancel(),
      () => session.supersede(),
      () => session.stale(),
      () => session.switchFileStale(),
      () => session.confirm(),
      () => session.undo(),
      () => session.conflict(),
      () => session.locate('duplicate-2'),
      () => session.recordsDataStale('missing-3-2'),
      () => session.openResult('output'),
      () => session.verifyOutput(false),
      () => session.verifyOutput(true),
      () => session.enterManualFiles(),
    ];
    for (const operation of operations) await expect(operation()).rejects.toThrow('原稿锁定');
    expect(observer.read).toHaveBeenCalledTimes(reads);
    expect(host.apply).not.toHaveBeenCalled();
    expect(host.undo).not.toHaveBeenCalled();
    expect(host.locate).not.toHaveBeenCalled();
    expect(host.openResult).not.toHaveBeenCalled();
    expect(host.dispose).not.toHaveBeenCalled();
    expect(local).not.toHaveBeenCalled();
    await session.manual(
      'switch-dedicated-file-stale',
      '单元测试人工说明；不是任何原生验收通过证据。',
    );
    await session.summary();
    host.restoreSource();
    await session.action(() => session.verifyReturnedSource());
    expect(session.state.recovery).toBeUndefined();
    await session.action(() => session.prepare('document.saveCopy'));
    await session.action(() => session.cancel());
    expect(host.apply).not.toHaveBeenCalled();
  });

  it('返回相同路径和内容但 documentId 改变时不能重绑源身份', async () => {
    const { host, session } = await setup('text');
    await session.prepare('document.saveCopy');
    host.switchToPeer();
    await session.switchFileStale();
    host.restoreSource();
    host.documentId = 'reopened-or-rebound';
    await expect(session.action(() => session.verifyReturnedSource())).rejects.toThrow(
      '身份已改变',
    );
    expect(session.state.recovery).toBeDefined();
    expect(session.state.stopped).toBe(true);
  });
});

describe('仅 D6 受控编辑的原报告定位负向 probe', () => {
  it.each(['office', 'wps'] as const)(
    '%s 真实 runner.locate 将原报告交给宿主快照校验，拒绝后数据与当前选区保持原样',
    async (hostName) => {
      const { host, session } = await checkedRecords(hostName);
      const before = structuredClone(host.native);
      const locate = vi.spyOn(TaskRunner.prototype, 'locate');
      await session.action(() => session.recordsDataStale('missing-3-2'));
      expect(locate).toHaveBeenCalledWith('missing-3-2');
      expect(host.locate).toHaveBeenCalledOnce();
      expect(host.locate.mock.calls[0]![0].values).toEqual(extendedRows);
      expect(host.native).toEqual(before);
      expect(host.target).toBe('D6');
      expect(host.navigationCount).toBe(0);
      expect(host.apply).not.toHaveBeenCalled();
      expect(session.evidence.at(-1)).toEqual({
        check: 'sheet.checkRecords.records-data-stale',
        status: 'passed',
      });
      expect(session.state.recovery).toBeDefined();
      host.restoreSource();
      await session.action(() => session.verifyReturnedSource());
      expect(session.state.recovery).toBeUndefined();
      await session.action(() => session.locate('duplicate-2'));
      expect(host.target).toBe('C5');
    },
  );

  it.each([
    'uncontrolled-value',
    'extra-cell',
    'formula',
    'outside',
    'second-sheet',
    'format',
    'row-height',
    'print',
  ] as const)('拒绝额外变化 %s，不能到达 runner.locate', async (change) => {
    const { host, session } = await checkedRecords();
    if (change === 'uncontrolled-value') host.native.values![5]![3] = 'another edit';
    if (change === 'extra-cell') host.native.values![4]![3] = 'extra';
    if (change === 'formula') host.native.formulas![7]![5] = '=SUM(F4:F6)';
    if (change === 'outside') host.native.values![11]![5] = 910;
    if (change === 'second-sheet') host.native.second![0]![0] = 'changed';
    if (change === 'format') host.native.wrap![5]![3] = true;
    if (change === 'row-height') host.native.rowHeights![5] = 30;
    if (change === 'print') host.print.zoom = 90;
    const locate = vi.spyOn(TaskRunner.prototype, 'locate');
    await expect(session.action(() => session.recordsDataStale('missing-3-2'))).rejects.toThrow();
    expect(locate).not.toHaveBeenCalled();
    expect(host.locate).not.toHaveBeenCalled();
    expect(host.apply).not.toHaveBeenCalled();
    expect(session.state.stopped).toBe(true);
  });

  it.each(['UNAVAILABLE', 'EXPIRED_TASK'] as const)(
    'runner 的 %s 不能冒充 STALE 或降为 unsupported',
    async (code) => {
      const { host, session } = await checkedRecords();
      host.locateFailure = new HelperError(code, 'unit wrong rejection');
      const locate = vi.spyOn(TaskRunner.prototype, 'locate');
      await expect(session.action(() => session.recordsDataStale('missing-3-2'))).rejects.toThrow(
        '未精确拒绝',
      );
      expect(locate).toHaveBeenCalledOnce();
      expect(session.state.stopped).toBe(true);
      expect(session.state.recovery).toBeDefined();
      expect(session.evidence.at(-1)).toEqual({ check: 'operation', status: 'failed' });
    },
  );

  it('runner.locate 未拒绝时必须失败，即使后读内容没有变化', async () => {
    const { host, session } = await checkedRecords();
    host.acceptChangedReport = true;
    await expect(session.action(() => session.recordsDataStale('missing-3-2'))).rejects.toThrow(
      '未精确拒绝',
    );
    expect(host.locate).toHaveBeenCalledOnce();
    expect(session.state.stopped).toBe(true);
    expect(session.evidence.at(-1)?.status).toBe('failed');
  });

  it('真实 STALE 后若已导航，仍不能通过', async () => {
    const { host, session } = await checkedRecords();
    host.afterLocateRejection = () => {
      host.target = 'C5';
    };
    await expect(session.action(() => session.recordsDataStale('missing-3-2'))).rejects.toThrow(
      '改变了数据、格式或选区',
    );
    expect(host.locate).toHaveBeenCalledOnce();
    expect(session.state.stopped).toBe(true);
  });

  it('受控值还原但仍停留 D6 时不能解除恢复锁', async () => {
    const { host, session } = await checkedRecords();
    await session.recordsDataStale('missing-3-2');
    host.native.values![5]![3] = '';
    await expect(session.action(() => session.verifyReturnedSource())).rejects.toThrow('请选择');
    expect(session.state.recovery).toBeDefined();
    expect(session.state.stopped).toBe(true);
  });

  it('未生成报告和未知结果都不能尝试该负向项', async () => {
    const { host, session } = await setup();
    await expect(session.recordsDataStale('missing-3-2')).rejects.toThrow('没有本轮');
    await session.prepare('sheet.checkRecords');
    await session.confirm();
    await expect(session.recordsDataStale('unknown-finding')).rejects.toThrow('没有本轮');
    expect(host.locate).not.toHaveBeenCalled();
  });
});
