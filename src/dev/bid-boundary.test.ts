import { afterEach, describe, expect, it, vi } from 'vitest';
import { MockAdapter } from '../adapters/mock/adapter';
import type {
  FeatureParameters,
  HostAdapter,
  SelectionReadOptions,
  SelectionSnapshot,
} from '../core/contracts';
import {
  BID_BOUNDARY_FEATURE,
  bidBoundaryObserver,
  captureBidBoundarySupplement,
  captureBidBoundaryToken,
  getBidBoundaryView,
  readBidBoundarySelection,
  recordBidBoundaryBusiness,
  startBidBoundary,
  stopBidBoundary,
  subscribeBidBoundary,
  type BidBoundaryBusinessPayload,
} from './bid-boundary';

function setup() {
  const host = new MockAdapter('text');
  host.info.id = 'office';
  const snapshot: SelectionSnapshot = {
    documentId: 'session:https://example.test/bid.docx',
    documentName: 'bid.docx',
    kind: 'text',
    targetId: 'document-body',
    targetLabel: '全文（3 个段落）',
    revision: 'exact-product-revision',
    documentTextParagraphs: [
      { index: 0, text: '', inTable: false },
      { index: 1, text: '必须提供😀\r\u0007', inTable: true },
      { index: 2, text: '\ud800', inTable: false },
    ],
  };
  const native = {
    sessionId: 'session',
    documentUrl: 'https://example.test/bid.docx',
    paragraphCount: 3,
    paragraphs: snapshot.documentTextParagraphs!.map(({ index, text, inTable }) => ({
      order: index,
      text,
      tableNestingLevel: inTable ? 2 : 0,
    })),
  };
  const read = vi.spyOn(host, 'readSelection').mockImplementation(async (options) => {
    bidBoundaryObserver(options)?.(native);
    return snapshot;
  });
  const enable = (run = 'native-r1') => startBidBoundary(host, run, 'bid.docx', 'bid.docx');
  const collect = (stage: 'form-entry' | 'prepare' | 'execute-preflight' = 'prepare') =>
    readBidBoundarySelection(host, BID_BOUNDARY_FEATURE, stage, {
      includeDocumentTextParagraphs: true,
    });
  return { host, snapshot, native, read, enable, collect };
}

afterEach(() => {
  vi.unstubAllEnvs();
  vi.restoreAllMocks();
});

describe('DEV BID 同次读取采集', () => {
  it('生产直接透传原options、单次返回原快照，不访问诊断用host/options getter', async () => {
    vi.stubEnv('DEV', false);
    const snapshot = { revision: 'unchanged' } as SelectionSnapshot;
    const options = Object.defineProperty({}, 'includeDocumentTextParagraphs', {
      get: () => {
        throw new Error('production must not inspect diagnostic options');
      },
    });
    const readSelection = vi.fn(async (_options?: SelectionReadOptions) => snapshot);
    const host = Object.defineProperty({ readSelection }, 'info', {
      get: () => {
        throw new Error('production must not inspect diagnostic host');
      },
    }) as unknown as Parameters<typeof readBidBoundarySelection>[0];
    expect(await readBidBoundarySelection(host, BID_BOUNDARY_FEATURE, 'prepare', options)).toBe(
      snapshot,
    );
    expect(readSelection).toHaveBeenCalledTimes(1);
    expect(readSelection.mock.calls[0]?.[0]).toBe(options);
  });

  it('生产单次读取失败时原样传播同一错误', async () => {
    vi.stubEnv('DEV', false);
    const failure = new Error('original host error');
    const { host, read } = setup();
    const options = { includeDocumentTextParagraphs: true };
    read.mockRejectedValueOnce(failure);
    await expect(
      readBidBoundarySelection(host, BID_BOUNDARY_FEATURE, 'prepare', options),
    ).rejects.toBe(failure);
    expect(read).toHaveBeenCalledExactlyOnceWith(options);
  });
  it('默认关闭、生产、其他宿主或非文字均不保留事件；普通读取 options 原样传递', async () => {
    vi.stubEnv('DEV', true);
    const { host, read, collect, enable } = setup();
    const options = { includeDocumentTextParagraphs: true };
    await readBidBoundarySelection(host, BID_BOUNDARY_FEATURE, 'prepare', options);
    expect(read).toHaveBeenLastCalledWith(options);
    expect(read.mock.calls[0]?.[0]).toBe(options);
    expect(getBidBoundaryView(host).json).toBe('');
    expect(enable()).toBe(true);
    vi.stubEnv('DEV', false);
    await collect();
    expect(getBidBoundaryView(host).json).toBe('');
    expect(enable()).toBe(false);
    vi.stubEnv('DEV', true);
    host.info.id = 'mock';
    expect(enable()).toBe(false);
    await collect();
    expect(getBidBoundaryView(host).json).toBe('');
    host.info.id = 'office';
    host.info.kind = 'sheet';
    expect(enable()).toBe(false);
    await collect();
    expect(getBidBoundaryView(host).json).toBe('');
  });

  it.each(['', ' has-space', 'a/b', 'a'.repeat(81)])('非法 run %j 不启用或读取', (run) => {
    vi.stubEnv('DEV', true);
    const { host, enable, read } = setup();
    expect(enable(run)).toBe(false);
    expect(read).not.toHaveBeenCalled();
    expect(getBidBoundaryView(host).eventCount).toBe(0);
  });

  it('须手动输入与当前显示完全一致的文档名，每个实际快照再次精确匹配', async () => {
    vi.stubEnv('DEV', true);
    const { host, enable, collect, snapshot, read } = setup();
    expect(startBidBoundary(host, 'r1', 'BID.docx', 'bid.docx')).toBe(false);
    expect(startBidBoundary(host, 'r1', 'bid.docx ', 'bid.docx')).toBe(false);
    expect(read).not.toHaveBeenCalled();
    expect(enable()).toBe(true);
    snapshot.documentName = 'another.docx';
    expect(await collect()).toBe(snapshot);
    expect(getBidBoundaryView(host)).toMatchObject({
      eventCount: 0,
      status: expect.stringContaining('不匹配'),
    });
    expect(getBidBoundaryView(host).json).not.toContain('another.docx');
  });

  it('完整克隆同次产品与native，保留空项、CR、U+0007和UTF-16代理对/孤立代理项', async () => {
    vi.stubEnv('DEV', true);
    const { host, enable, collect, snapshot, native, read } = setup();
    enable();
    expect(await collect('form-entry')).toBe(snapshot);
    expect(read).toHaveBeenCalledTimes(1);
    const view = getBidBoundaryView(host);
    const event = JSON.parse(view.json).events[0];
    expect(event).toMatchObject({
      order: 0,
      stage: 'form-entry',
      source: 'business-input',
      snapshot,
      native,
    });
    expect(view).toMatchObject({
      sessionId: 'session',
      documentUrl: 'https://example.test/bid.docx',
    });
    const witness = event.textEvidence.find(
      (item: { path: string }) => item.path === '$.snapshot.documentTextParagraphs.1.text',
    );
    const original = snapshot.documentTextParagraphs![1]!.text;
    expect(witness).toEqual({
      path: '$.snapshot.documentTextParagraphs.1.text',
      escapedJson: JSON.stringify(original),
      utf16Length: original.length,
      utf16CodeUnits: Array.from({ length: original.length }, (_, index) =>
        original.charCodeAt(index),
      ),
    });
    expect(witness.utf16CodeUnits).toContain(0xd83d);
    expect(witness.utf16CodeUnits).toContain(0xde00);
    snapshot.documentTextParagraphs![1]!.text = 'changed';
    native.paragraphs[1]!.text = 'changed native';
    expect(getBidBoundaryView(host).json).toBe(view.json);
  });

  it('非BID、格式读取、缺少同次native均不记录，也不额外调用宿主', async () => {
    vi.stubEnv('DEV', true);
    const { host, read, enable, collect, snapshot } = setup();
    enable();
    for (const [id, options] of [
      ['selection.inspect', { includeDocumentTextParagraphs: true }],
      [BID_BOUNDARY_FEATURE, { includeDocumentParagraphs: true }],
      [BID_BOUNDARY_FEATURE, undefined],
    ] as const)
      await readBidBoundarySelection(host, id, 'prepare', options);
    read.mockResolvedValueOnce(snapshot);
    await collect();
    expect(read).toHaveBeenCalledTimes(4);
    expect(getBidBoundaryView(host).eventCount).toBe(0);
    expect(getBidBoundaryView(host).status).toContain('原生边界未完整提供');
  });

  it('手动补采明确独立来源；停止后禁止补采并保留导出', async () => {
    vi.stubEnv('DEV', true);
    const { host, enable, read } = setup();
    await expect(captureBidBoundarySupplement(host, 'before')).rejects.toThrow();
    expect(read).not.toHaveBeenCalled();
    enable();
    for (const stage of ['before', 'afterCancel', 'afterResult'] as const)
      await captureBidBoundarySupplement(host, stage);
    const before = getBidBoundaryView(host).json;
    expect(JSON.parse(before).events.map(({ source }: { source: string }) => source)).toEqual([
      'independent-read',
      'independent-read',
      'independent-read',
    ]);
    stopBidBoundary(host);
    await expect(captureBidBoundarySupplement(host, 'before')).rejects.toThrow();
    expect(getBidBoundaryView(host).json).toBe(before);
    expect(read).toHaveBeenCalledTimes(3);
  });

  it('并发读取按独立options关联，不把末次native误接到其他snapshot', async () => {
    vi.stubEnv('DEV', true);
    const { host, enable, read, snapshot } = setup();
    const pending: { options?: SelectionReadOptions; resolve: (s: SelectionSnapshot) => void }[] =
      [];
    read.mockImplementation(
      (options) => new Promise((resolve) => pending.push({ options, resolve })),
    );
    enable();
    const first = readBidBoundarySelection(host, BID_BOUNDARY_FEATURE, 'form-entry', {
      includeDocumentTextParagraphs: true,
    });
    const second = readBidBoundarySelection(host, BID_BOUNDARY_FEATURE, 'prepare', {
      includeDocumentTextParagraphs: true,
    });
    expect(pending[0]!.options).not.toBe(pending[1]!.options);
    bidBoundaryObserver(pending[1]!.options)?.({ marker: 2 });
    pending[1]!.resolve({ ...snapshot, revision: 'second' });
    await second;
    bidBoundaryObserver(pending[0]!.options)?.({ marker: 1 });
    pending[0]!.resolve({ ...snapshot, revision: 'first' });
    await first;
    expect(JSON.parse(getBidBoundaryView(host).json).events).toMatchObject([
      { stage: 'prepare', snapshot: { revision: 'second' }, native: { marker: 2 } },
      { stage: 'form-entry', snapshot: { revision: 'first' }, native: { marker: 1 } },
    ]);
    expect(bidBoundaryObserver(pending[0]!.options)).toBeUndefined();
  });

  it.each(['restart', 'stop'] as const)('%s 时丢弃在途旧run，不污染新run', async (action) => {
    vi.stubEnv('DEV', true);
    const { host, enable, read, collect, snapshot } = setup();
    let resolve!: (s: SelectionSnapshot) => void;
    read.mockImplementationOnce(
      (options) =>
        new Promise((done) => {
          bidBoundaryObserver(options)?.({ marker: 'old' });
          resolve = done;
        }),
    );
    enable('old');
    const inflight = collect();
    if (action === 'restart') enable('new');
    else stopBidBoundary(host);
    resolve(snapshot);
    expect(await inflight).toBe(snapshot);
    expect(getBidBoundaryView(host).eventCount).toBe(0);
    expect(getBidBoundaryView(host).json).not.toContain('"marker"');
  });

  it('订阅、native clone、产品clone失败不改变实际返回或错误，不导出错误原文', async () => {
    vi.stubEnv('DEV', true);
    const { host, read, enable, collect, snapshot } = setup();
    subscribeBidBoundary(host, () => {
      throw new Error('listener secret');
    });
    enable();
    const cycle: { self?: unknown } = {};
    cycle.self = cycle;
    read.mockImplementationOnce(async (options) => {
      bidBoundaryObserver(options)?.(cycle as never);
      return snapshot;
    });
    expect(await collect()).toBe(snapshot);
    const originalStringify = JSON.stringify;
    const stringify = vi.spyOn(JSON, 'stringify').mockImplementation((value) => {
      if (value === snapshot) throw new Error('clone secret');
      return originalStringify(value);
    });
    expect(await collect()).toBe(snapshot);
    stringify.mockRestore();
    const failure = new Error('native secret');
    read.mockRejectedValueOnce(failure);
    await expect(collect()).rejects.toBe(failure);
    expect(getBidBoundaryView(host).json).not.toContain('secret');
    expect(getBidBoundaryView(host).eventCount).toBe(0);
  });

  it('停止后仍按原options读取，事件上限后不再记录且业务继续', async () => {
    vi.stubEnv('DEV', true);
    const { host, enable, collect, read } = setup();
    enable();
    for (let index = 0; index < 33; index++) await collect();
    expect(getBidBoundaryView(host).eventCount).toBe(32);
    expect(read).toHaveBeenCalledTimes(33);
    stopBidBoundary(host);
    await collect();
    expect(getBidBoundaryView(host).eventCount).toBe(32);
  });
});

describe('DEV BID 缓存业务状态观察', () => {
  const stages = [
    'prepare-input',
    'prepared',
    'pending-cancelled',
    'form-submit',
    'form-cancel',
    'return-edit',
    'form-state',
    'execute-preflight',
    'executed',
  ] as const;

  it('token只在DEV的已开启BID宿主捕获，生产/非BID/关闭不访问宿主且异常不影响业务', () => {
    const info = vi.fn(() => {
      throw new Error('must not inspect host');
    });
    const unreadable = Object.defineProperty({}, 'info', { get: info }) as HostAdapter;
    vi.stubEnv('DEV', false);
    expect(captureBidBoundaryToken(unreadable, BID_BOUNDARY_FEATURE)).toBeUndefined();
    vi.stubEnv('DEV', true);
    expect(captureBidBoundaryToken(unreadable, 'text.documentStyles')).toBeUndefined();
    expect(captureBidBoundaryToken(unreadable, BID_BOUNDARY_FEATURE)).toBeUndefined();
    expect(info).not.toHaveBeenCalled();
    const { host, enable, read } = setup();
    expect(captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE)).toBeUndefined();
    enable();
    expect(captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE)).toEqual({});
    host.info.id = 'mock';
    expect(captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE)).toBeUndefined();
    host.info.id = 'office';
    Object.defineProperty(host, 'info', { get: info });
    expect(() => captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE)).not.toThrow();
    expect(info).toHaveBeenCalledTimes(1);
    expect(read).not.toHaveBeenCalled();
  });

  it('undefined/伪造/跨host/旧run token均拒绝，不检查后续业务字段或改变当前run', () => {
    vi.stubEnv('DEV', true);
    const { host, enable, read } = setup();
    const disabledToken = captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE);
    enable('old');
    const oldToken = captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE);
    const peer = setup();
    peer.enable();
    const peerToken = captureBidBoundaryToken(peer.host, BID_BOUNDARY_FEATURE);
    // Even reusing the same visible run label creates a distinct private session identity.
    enable('old');
    const currentToken = captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE);
    const before = getBidBoundaryView(host);
    const inspected: PropertyKey[] = [];
    for (const sessionToken of [undefined, disabledToken, {}, 1, oldToken, peerToken]) {
      const payload = new Proxy(
        { sessionToken },
        {
          getOwnPropertyDescriptor(target, key) {
            inspected.push(key);
            if (key !== 'sessionToken') throw new Error('ineligible payload data');
            return Reflect.getOwnPropertyDescriptor(target, key);
          },
        },
      ) as BidBoundaryBusinessPayload;
      expect(() =>
        recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', payload),
      ).not.toThrow();
    }
    expect(inspected).toEqual(Array.from({ length: 6 }, () => 'sessionToken'));
    expect(getBidBoundaryView(host)).toEqual(before);
    recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', {
      stage: 'prepared',
      sessionToken: currentToken,
    });
    expect(getBidBoundaryView(host).businessEventCount).toBe(1);
    expect(getBidBoundaryView(host).json).not.toContain('sessionToken');
    stopBidBoundary(host);
    const stopped = getBidBoundaryView(host);
    recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', {
      stage: 'pending-cancelled',
      sessionToken: currentToken,
    });
    expect(getBidBoundaryView(host)).toEqual(stopped);
    expect(read).not.toHaveBeenCalled();
  });

  it('await前的token固定来源，关闭时开始或旧run跨restart完成均不进入新run', async () => {
    vi.stubEnv('DEV', true);
    const { host, enable, read, native, snapshot } = setup();
    const beforeEnabled = captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE);
    enable('old');
    const oldToken = captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE);
    let release: (() => void) | undefined;
    read.mockImplementationOnce((options) => {
      bidBoundaryObserver(options)?.(native);
      return new Promise((resolve) => {
        release = () => resolve(snapshot);
      });
    });
    const pending = readBidBoundarySelection(host, BID_BOUNDARY_FEATURE, 'prepare', {
      includeDocumentTextParagraphs: true,
    });
    enable('new');
    release!();
    const actual = await pending;
    for (const sessionToken of [beforeEnabled, oldToken])
      recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', {
        stage: 'prepared',
        sessionToken,
        readSnapshot: actual,
        parameters: { folder: 'old-source' },
      });
    expect(getBidBoundaryView(host)).toMatchObject({
      run: 'new',
      eventCount: 0,
      businessEventCount: 0,
    });
    expect(getBidBoundaryView(host).json).not.toContain('old-source');
    expect(read).toHaveBeenCalledTimes(1);
  });

  it('生产、非BID、未手动开启或文档不匹配均不检查payload，不读取宿主', () => {
    const trap = new Proxy({} as BidBoundaryBusinessPayload, {
      ownKeys() {
        throw new Error('payload must remain untouched');
      },
    });
    const info = vi.fn(() => {
      throw new Error('host must remain untouched');
    });
    const unreadable = Object.defineProperty({}, 'info', { get: info }) as HostAdapter;
    vi.stubEnv('DEV', false);
    expect(() =>
      recordBidBoundaryBusiness(unreadable, BID_BOUNDARY_FEATURE, 'bid.docx', trap),
    ).not.toThrow();
    vi.stubEnv('DEV', true);
    recordBidBoundaryBusiness(unreadable, 'text.documentStyles', 'bid.docx', trap);
    recordBidBoundaryBusiness(unreadable, BID_BOUNDARY_FEATURE, 'bid.docx', trap);
    expect(info).not.toHaveBeenCalled();
    const { host, enable, read } = setup();
    recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', trap);
    expect(getBidBoundaryView(host).json).toBe('');
    enable();
    const before = getBidBoundaryView(host).json;
    for (const documentName of ['BID.docx', 'bid.docx ', 'another.docx'])
      recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, documentName, trap);
    recordBidBoundaryBusiness(host, 'selection.inspect', 'bid.docx', trap);
    expect(getBidBoundaryView(host).json).toBe(before);
    expect(read).not.toHaveBeenCalled();
  });

  it.each(['mock', 'sheet', 'production', 'stopped'] as const)(
    '%s不保留业务事件或影响原读取状态',
    (mode) => {
      vi.stubEnv('DEV', true);
      const { host, enable, read } = setup();
      enable();
      if (mode === 'mock') host.info.id = 'mock';
      if (mode === 'sheet') host.info.kind = 'sheet';
      if (mode === 'production') vi.stubEnv('DEV', false);
      if (mode === 'stopped') stopBidBoundary(host);
      const before = getBidBoundaryView(host);
      recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', {
        stage: 'prepared',
        sessionToken: captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE),
        taskId: 'must-not-be-recorded',
      });
      expect(getBidBoundaryView(host)).toEqual(before);
      expect(read).not.toHaveBeenCalled();
    },
  );

  it.each(['office', 'wps'] as const)(
    '%s逐次记录实际stage与缓存值，schema v2独立计数且不制造读取',
    (id) => {
      vi.stubEnv('DEV', true);
      const { host, enable, read } = setup();
      host.info.id = id;
      enable();
      const apply = vi.spyOn(host, 'apply');
      const undo = vi.spyOn(host, 'undo');
      const before = getBidBoundaryView(host);
      for (const stage of stages)
        recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', {
          stage,
          sessionToken: captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE),
          taskId: 'actual-task',
          pendingBefore: stage === 'pending-cancelled',
          pendingAfter: false,
          ...(stage === 'form-state' ? { checkpoint: 'materials-imported' as const } : {}),
          ...(stage === 'pending-cancelled' ? { reason: 'defer' as const } : {}),
          ...(stage === 'executed'
            ? {
                result: { message: '实际结果', outcome: 'completed' as const, canUndo: false },
                historyCount: 3,
                canUndo: false,
              }
            : {}),
        });
      const view = getBidBoundaryView(host);
      const exported = JSON.parse(view.json);
      expect(exported.schema).toBe('bid-boundary-v2');
      expect(exported.events).toEqual([]);
      expect(view).toMatchObject({
        eventCount: 0,
        businessEventCount: stages.length,
        stage: before.stage,
        status: before.status,
        sessionId: '',
        documentUrl: '',
      });
      expect(exported.businessEvents.map((event: { stage: string }) => event.stage)).toEqual(
        stages,
      );
      for (const [order, event] of exported.businessEvents.entries()) {
        expect(event).toMatchObject({
          order,
          source: 'business-state',
          documentName: 'bid.docx',
          taskId: 'actual-task',
          readEventOrder: null,
          pendingAfter: false,
        });
        expect(event.capturedAt).toMatch(/^\d{4}-\d\d-\d\dT/u);
      }
      expect(exported.businessEvents.at(-1)).toMatchObject({
        result: { message: '实际结果', outcome: 'completed', canUndo: false },
        historyCount: 3,
        canUndo: false,
      });
      expect(read).not.toHaveBeenCalled();
      expect(apply).not.toHaveBeenCalled();
      expect(undo).not.toHaveBeenCalled();
    },
  );

  it('材料原文、响应、说明与显示摘要各保留完整LF/TAB/代理字符并冻结克隆', () => {
    vi.stubEnv('DEV', true);
    const { host, enable } = setup();
    enable();
    const rawText = `  RAW_START\n${'完整材料'.repeat(1800)}\t原始TAB\r\nEND😀\ud800  `;
    const parameters: FeatureParameters = {
      bidMaterials: [{ id: 'alpha', fileName: 'alpha.txt', text: rawText }],
      bidAssociations: [
        {
          requirementId: '[0,0,9,"必须提供"]',
          status: 'found',
          responseText: '响应\n逐行\t😀',
          materialIds: ['alpha'],
          note: '说明\t完整\n\udfff',
        },
      ],
    };
    const payload: BidBoundaryBusinessPayload = {
      stage: 'prepared',
      sessionToken: captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE),
      parameters,
      preparedTask: {
        id: 'task-alpha',
        title: '检查标书要求',
        target: 'bid.docx · 全文',
        summary: '只有归一化后的显示摘要',
        changesDocument: false,
      },
      plan: { type: 'report', message: '实际\n报告', findings: [] },
      taskId: 'task-alpha',
    };
    recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', payload);
    const view = getBidBoundaryView(host);
    const event = JSON.parse(view.json).businessEvents[0];
    expect(event.parameters).toEqual(parameters);
    expect(event.preparedTask.summary).toBe('只有归一化后的显示摘要');
    expect(event.parameters.bidMaterials[0].text).toBe(rawText);
    for (const [path, text] of [
      ['$.parameters.bidMaterials.0.text', rawText],
      ['$.parameters.bidAssociations.0.responseText', '响应\n逐行\t😀'],
      ['$.parameters.bidAssociations.0.note', '说明\t完整\n\udfff'],
      ['$.preparedTask.summary', '只有归一化后的显示摘要'],
      ['$.plan.message', '实际\n报告'],
    ] as const) {
      expect(event.textEvidence.find((item: { path: string }) => item.path === path)).toEqual({
        path,
        escapedJson: JSON.stringify(text),
        utf16Length: text.length,
        utf16CodeUnits: Array.from({ length: text.length }, (_, index) => text.charCodeAt(index)),
      });
    }
    parameters.bidMaterials![0]!.text = 'changed material';
    parameters.bidAssociations![0]!.materialIds.push('changed source');
    payload.plan!.message = 'changed report';
    expect(getBidBoundaryView(host).json).toBe(view.json);
    expect(event.textEvidence[0].path).toBe('$.stage');
  });

  it('只按返回引用关联原生read，副本或无证明均为null，跨host已知引用拒绝', async () => {
    vi.stubEnv('DEV', true);
    const { host, enable, read, snapshot, native } = setup();
    enable();
    const first = await readBidBoundarySelection(host, BID_BOUNDARY_FEATURE, 'form-entry', {
      includeDocumentTextParagraphs: true,
    });
    const second = { ...snapshot, revision: 'second-actual-read' };
    read.mockImplementationOnce(async (options) => {
      bidBoundaryObserver(options)?.(native);
      return second;
    });
    await readBidBoundarySelection(host, BID_BOUNDARY_FEATURE, 'prepare', {
      includeDocumentTextParagraphs: true,
    });
    const before = getBidBoundaryView(host);
    for (const readSnapshot of [first, structuredClone(first), second, undefined])
      recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', {
        stage: 'prepared',
        sessionToken: captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE),
        readSnapshot,
      });
    const events = JSON.parse(getBidBoundaryView(host).json).businessEvents;
    expect(events.map((event: { readEventOrder: number | null }) => event.readEventOrder)).toEqual([
      0,
      null,
      1,
      null,
    ]);
    expect(events.every((event: object) => !Object.hasOwn(event, 'readSnapshot'))).toBe(true);
    const after = getBidBoundaryView(host);
    expect(JSON.parse(after.json).events).toEqual(JSON.parse(before.json).events);
    for (const key of ['stage', 'status', 'eventCount', 'sessionId', 'documentUrl'] as const)
      expect(after[key]).toBe(before[key]);
    const peer = setup();
    peer.enable();
    recordBidBoundaryBusiness(peer.host, BID_BOUNDARY_FEATURE, 'bid.docx', {
      stage: 'prepared',
      sessionToken: captureBidBoundaryToken(peer.host, BID_BOUNDARY_FEATURE),
      readSnapshot: first,
    });
    expect(getBidBoundaryView(peer.host).businessEventCount).toBe(0);
    expect(peer.read).not.toHaveBeenCalled();
    expect(read).toHaveBeenCalledTimes(2);
  });

  it('readSnapshot不遍历或序列化，未知字段不能覆盖观察元数据', () => {
    vi.stubEnv('DEV', true);
    const { host, enable, read } = setup();
    enable();
    const snapshotTrap = new Proxy({} as SelectionSnapshot, {
      get() {
        throw new Error('snapshot must not be read');
      },
      ownKeys() {
        throw new Error('snapshot must not be copied');
      },
    });
    recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', {
      stage: 'form-submit',
      sessionToken: captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE),
      readSnapshot: snapshotTrap,
      source: 'independent-read',
      readEventOrder: 999,
      order: 999,
      documentName: 'wrong.docx',
      textEvidence: [{ path: 'forged' }],
    } as BidBoundaryBusinessPayload);
    expect(JSON.parse(getBidBoundaryView(host).json).businessEvents[0]).toMatchObject({
      stage: 'form-submit',
      order: 0,
      source: 'business-state',
      documentName: 'bid.docx',
      readEventOrder: null,
    });
    expect(getBidBoundaryView(host).json).not.toContain('forged');
    expect(getBidBoundaryView(host).json).not.toContain('readSnapshot');
    expect(getBidBoundaryView(host).json).not.toContain('sessionToken');
    expect(read).not.toHaveBeenCalled();
  });

  it('未记录成功read的返回值没有证明，同引用复用后不猜最后read', async () => {
    vi.stubEnv('DEV', true);
    const { host, enable, collect, snapshot, read } = setup();
    enable();
    read.mockResolvedValueOnce(snapshot);
    await collect();
    recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', {
      stage: 'prepare-input',
      sessionToken: captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE),
      readSnapshot: snapshot,
    });
    await collect();
    recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', {
      stage: 'prepared',
      sessionToken: captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE),
      readSnapshot: snapshot,
    });
    await collect();
    recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', {
      stage: 'execute-preflight',
      sessionToken: captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE),
      readSnapshot: snapshot,
    });
    expect(
      JSON.parse(getBidBoundaryView(host).json).businessEvents.map(
        (event: { readEventOrder: number | null }) => event.readEventOrder,
      ),
    ).toEqual([null, 0, null]);
  });

  it('restart清空业务事件并隔离旧run读取引用，stop保留但不再记录', async () => {
    vi.stubEnv('DEV', true);
    const { host, enable, collect } = setup();
    enable('old');
    const old = await collect();
    recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', {
      stage: 'prepared',
      sessionToken: captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE),
      taskId: 'old-task',
      readSnapshot: old,
    });
    enable('new');
    expect(getBidBoundaryView(host).businessEventCount).toBe(0);
    recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', {
      stage: 'prepared',
      sessionToken: captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE),
      taskId: 'new-task',
      readSnapshot: old,
    });
    expect(getBidBoundaryView(host).businessEventCount).toBe(0);
    recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', {
      stage: 'prepared',
      sessionToken: captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE),
      taskId: 'new-task',
    });
    expect(JSON.parse(getBidBoundaryView(host).json).businessEvents[0]).toMatchObject({
      readEventOrder: null,
      taskId: 'new-task',
    });
    expect(getBidBoundaryView(host).json).not.toContain('old-task');
    stopBidBoundary(host);
    const stopped = getBidBoundaryView(host);
    recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', { stage: 'form-cancel' });
    expect(getBidBoundaryView(host)).toEqual(stopped);
  });

  it('两个32上限独立，满额时不触碰payload也不篡改读取状态', async () => {
    vi.stubEnv('DEV', true);
    const { host, enable, collect, read } = setup();
    enable();
    for (let index = 0; index < 33; index++)
      recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', {
        stage: 'form-submit',
        sessionToken: captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE),
        taskId: `task-${index}`,
      });
    expect(getBidBoundaryView(host).businessEventCount).toBe(32);
    expect(getBidBoundaryView(host).eventCount).toBe(0);
    for (let index = 0; index < 32; index++) await collect();
    expect(getBidBoundaryView(host)).toMatchObject({ eventCount: 32, businessEventCount: 32 });
    expect(read).toHaveBeenCalledTimes(32);
    const full = getBidBoundaryView(host);
    const trap = new Proxy({} as BidBoundaryBusinessPayload, {
      ownKeys() {
        throw new Error('over-limit payload');
      },
    });
    recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', trap);
    expect(getBidBoundaryView(host)).toEqual(full);
    const peer = setup();
    peer.enable();
    for (let index = 0; index < 32; index++) await peer.collect();
    recordBidBoundaryBusiness(peer.host, BID_BOUNDARY_FEATURE, 'bid.docx', {
      stage: 'form-cancel',
      sessionToken: captureBidBoundaryToken(peer.host, BID_BOUNDARY_FEATURE),
    });
    expect(getBidBoundaryView(peer.host)).toMatchObject({ eventCount: 32, businessEventCount: 1 });
  });

  it('业务UTF16预算按run累计，超额不截断或写入部分事件，限制状态独立且粘性保留', () => {
    vi.stubEnv('DEV', true);
    const { host, enable, read } = setup();
    enable();
    const sessionToken = captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE);
    const before = getBidBoundaryView(host);
    const first = '原'.repeat(600_000);
    const second = '后'.repeat(400_000);
    for (const folder of [first, second])
      expect(() =>
        recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', {
          stage: 'prepared',
          sessionToken,
          parameters: { folder },
        }),
      ).not.toThrow();
    const view = getBidBoundaryView(host);
    const exported = JSON.parse(view.json);
    expect(view.businessEventCount).toBe(1);
    expect(exported.businessEvents[0].parameters.folder).toBe(first);
    expect(
      exported.businessEvents[0].textEvidence.find(
        (item: { path: string }) => item.path === '$.parameters.folder',
      ).utf16CodeUnits,
    ).toHaveLength(600_000);
    expect(exported.businessIncomplete).toBe(true);
    expect(exported.businessLimits).toEqual({
      events: 32,
      utf16CodeUnits: 1_000_000,
      dataNodes: 20_000,
      depth: 128,
    });
    expect(exported.businessUsage.utf16CodeUnits).toBeGreaterThan(600_000);
    expect(exported.businessUsage.utf16CodeUnits).toBeLessThan(1_000_000);
    expect(view.businessStatus).toContain('不能据此判定完整验收');
    for (const key of ['status', 'stage', 'eventCount', 'sessionId', 'documentUrl'] as const)
      expect(view[key]).toBe(before[key]);
    recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', {
      stage: 'form-cancel',
      sessionToken,
    });
    const later = JSON.parse(getBidBoundaryView(host).json);
    expect(later.businessEvents).toHaveLength(2);
    expect(later.businessIncomplete).toBe(true);
    expect(later.businessStatus).toContain('不能据此判定完整验收');
    enable('fresh-budget');
    const fresh = JSON.parse(getBidBoundaryView(host).json);
    expect(fresh.businessIncomplete).toBe(false);
    expect(fresh.businessUsage).toEqual({ utf16CodeUnits: 0, dataNodes: 0 });
    expect(read).not.toHaveBeenCalled();
  });

  it('巨大字符串、稀疏数组、键数量或嵌套深度先拒绝观察，不执行数据getter', () => {
    vi.stubEnv('DEV', true);
    const { host, enable, read } = setup();
    const getter = vi.fn(() => {
      throw new Error('must not evaluate array getter');
    });
    const sparse = new Array(20_001);
    Object.defineProperty(sparse, '0', { get: getter, enumerable: true });
    const descriptors = vi.fn(() => {
      throw new Error('too many keys must be rejected before individual inspection');
    });
    const manyKeys = new Proxy(
      {},
      {
        ownKeys: () => Array.from({ length: 20_001 }, (_, index) => `key-${index}`),
        getOwnPropertyDescriptor: descriptors,
      },
    );
    let deep: Record<string, unknown> = {};
    for (let index = 0; index < 129; index++) deep = { next: deep };
    for (const parameters of [
      { folder: 'x'.repeat(1_000_001) },
      { values: sparse },
      manyKeys,
      deep,
    ]) {
      enable('oversize');
      const sessionToken = captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE);
      expect(() =>
        recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', {
          stage: 'form-submit',
          sessionToken,
          parameters: parameters as FeatureParameters,
        }),
      ).not.toThrow();
      const exported = JSON.parse(getBidBoundaryView(host).json);
      expect(exported.businessEvents).toEqual([]);
      expect(exported.businessUsage).toEqual({ utf16CodeUnits: 0, dataNodes: 0 });
      expect(exported.businessIncomplete).toBe(true);
      expect(exported.businessStatus).toContain('预算');
      expect(exported.businessStatus).not.toContain('must not');
    }
    expect(getter).not.toHaveBeenCalled();
    expect(descriptors).not.toHaveBeenCalled();
    expect(read).not.toHaveBeenCalled();
  });

  it('普通data节点预算按run累计而非仅限制单个event', () => {
    vi.stubEnv('DEV', true);
    const { host, enable, read } = setup();
    enable();
    const sessionToken = captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE);
    const parameters = {
      values: Array.from({ length: 10_001 }, (_, index) => index),
    } as FeatureParameters;
    for (let index = 0; index < 2; index++)
      recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', {
        stage: 'prepared',
        sessionToken,
        parameters,
      });
    const exported = JSON.parse(getBidBoundaryView(host).json);
    expect(exported.businessEvents).toHaveLength(1);
    expect(exported.businessUsage.dataNodes).toBeGreaterThan(10_001);
    expect(exported.businessUsage.dataNodes).toBeLessThanOrEqual(20_000);
    expect(exported.businessIncomplete).toBe(true);
    expect(read).not.toHaveBeenCalled();
  });

  it('代理检查重入也不能越过同run累计预算或添加部分event', () => {
    vi.stubEnv('DEV', true);
    const { host, enable } = setup();
    enable();
    const sessionToken = captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE);
    const parameters = new Proxy(
      { folder: 'outer'.repeat(80_000) },
      {
        ownKeys(target) {
          recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', {
            stage: 'form-state',
            sessionToken,
            parameters: { folder: 'inner'.repeat(120_000) },
          });
          return Reflect.ownKeys(target);
        },
      },
    );
    recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', {
      stage: 'form-submit',
      sessionToken,
      parameters,
    });
    const exported = JSON.parse(getBidBoundaryView(host).json);
    expect(exported.businessEvents).toHaveLength(1);
    expect(exported.businessEvents[0].stage).toBe('form-state');
    expect(exported.businessIncomplete).toBe(true);
    expect(exported.businessUsage.utf16CodeUnits).toBeLessThanOrEqual(1_000_000);
  });

  it.each([
    { stage: 'unknown-stage' },
    { stage: 'prepared', plan: { type: 'text.fontSize', fontSize: 12 } },
    { stage: 'prepared', plan: null },
    { stage: 'prepared', plan: ['report'] },
    { stage: 'form-state', checkpoint: 'guessed-checkpoint' },
    { stage: 'pending-cancelled', reason: 'guessed-reason' },
    { stage: 'pending-cancelled', pendingBefore: 1 },
    { stage: 'pending-cancelled', pendingAfter: 'false' },
    { stage: 'executed', canUndo: 0 },
    { stage: 'executed', historyCount: -1 },
    { stage: 'executed', historyCount: 1.5 },
    { stage: 'prepared', taskId: 42 },
  ])('运行时非法stage/metadata/非report计划不导出：%j', (payload) => {
    vi.stubEnv('DEV', true);
    const { host, enable } = setup();
    enable();
    const before = getBidBoundaryView(host);
    expect(() =>
      recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', {
        ...payload,
        sessionToken: captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE),
      } as BidBoundaryBusinessPayload),
    ).not.toThrow();
    expect(getBidBoundaryView(host)).toEqual(before);
  });

  it('只读报告导出的用量可以从实际 JSON 重算，省略的 location 和 actions 不占用量', () => {
    vi.stubEnv('DEV', true);
    const { host, enable } = setup();
    enable();
    recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', {
      stage: 'executed',
      sessionToken: captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE),
      result: { message: '已完成😀', canUndo: false, location: undefined, actions: undefined },
    });
    const exported = JSON.parse(getBidBoundaryView(host).json);
    expect(exported.businessEvents[0].result).toEqual({ message: '已完成😀', canUndo: false });
    expect(exported.businessUsage).toEqual({
      utf16CodeUnits: 'stageexecutedresultmessage已完成😀canUndo'.length,
      dataNodes: 4,
    });
  });

  it('undefined省略，null不变造为值，空材料和false/零保持实际值', () => {
    vi.stubEnv('DEV', true);
    const { host, enable } = setup();
    enable();
    recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', {
      stage: 'executed',
      sessionToken: captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE),
      parameters: { bidMaterials: [], bidAssociations: [], folder: undefined },
      preparedTask: undefined,
      historyCount: 0,
      pendingBefore: false,
      pendingAfter: false,
      canUndo: false,
    });
    const event = JSON.parse(getBidBoundaryView(host).json).businessEvents[0];
    expect(event.parameters).toEqual({ bidMaterials: [], bidAssociations: [] });
    expect(event).not.toHaveProperty('preparedTask');
    expect(event).toMatchObject({
      historyCount: 0,
      pendingBefore: false,
      pendingAfter: false,
      canUndo: false,
      readEventOrder: null,
    });
  });

  it('循环/accessor/toJSON/非data值不执行或输出错误原文，监听失败仍只追加一次', () => {
    vi.stubEnv('DEV', true);
    const { host, enable, read } = setup();
    enable();
    const cycle: Record<string, unknown> = {};
    cycle.self = cycle;
    const getter = vi.fn(() => {
      throw new Error('getter secret');
    });
    const toJSON = vi.fn(() => 'normalized material');
    const invalid = [
      cycle,
      Object.defineProperty({}, 'bidMaterials', { get: getter, enumerable: true }),
      { toJSON },
      { value: Number.NaN },
      { value: Number.POSITIVE_INFINITY },
      { value: 1n },
      { value: new Date() },
    ];
    const before = getBidBoundaryView(host);
    for (const parameters of invalid)
      expect(() =>
        recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', {
          stage: 'form-submit',
          sessionToken: captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE),
          parameters: parameters as FeatureParameters,
        }),
      ).not.toThrow();
    expect(getter).not.toHaveBeenCalled();
    expect(toJSON).not.toHaveBeenCalled();
    expect(getBidBoundaryView(host)).toEqual(before);
    const listener = vi.fn(() => {
      throw new Error('listener secret');
    });
    subscribeBidBoundary(host, listener);
    recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', {
      stage: 'form-submit',
      sessionToken: captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE),
    });
    expect(listener).toHaveBeenCalledTimes(1);
    expect(getBidBoundaryView(host).businessEventCount).toBe(1);
    expect(getBidBoundaryView(host).json).not.toContain('secret');
    expect(read).not.toHaveBeenCalled();
  });

  it.each(['stop', 'restart'] as const)(
    '缓存代理检查时%s不向失效run追加，监听中重启不会泄漏旧事件',
    (action) => {
      vi.stubEnv('DEV', true);
      const { host, enable } = setup();
      enable('old');
      const parameters = new Proxy(
        {},
        {
          ownKeys() {
            if (action === 'stop') stopBidBoundary(host);
            else enable('new');
            return [];
          },
        },
      );
      recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', {
        stage: 'prepared',
        sessionToken: captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE),
        taskId: 'old-task',
        parameters,
      });
      expect(getBidBoundaryView(host).businessEventCount).toBe(0);
      expect(getBidBoundaryView(host).json).not.toContain('old-task');
      enable('before-listener');
      const unsubscribe = subscribeBidBoundary(host, () => {
        unsubscribe();
        enable('after-listener');
      });
      recordBidBoundaryBusiness(host, BID_BOUNDARY_FEATURE, 'bid.docx', {
        stage: 'prepared',
        sessionToken: captureBidBoundaryToken(host, BID_BOUNDARY_FEATURE),
        taskId: 'listener-old-task',
      });
      expect(getBidBoundaryView(host)).toMatchObject({
        run: 'after-listener',
        businessEventCount: 0,
      });
      expect(getBidBoundaryView(host).json).not.toContain('listener-old-task');
    },
  );
});
