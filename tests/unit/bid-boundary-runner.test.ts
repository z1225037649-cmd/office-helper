import { afterEach, describe, expect, it, vi } from 'vitest';
import { MockAdapter } from '../../src/adapters/mock/adapter';
import type { FeatureParameters, SelectionSnapshot } from '../../src/core/contracts';
import { FeatureRegistry } from '../../src/core/registry';
import { TaskRunner } from '../../src/core/runner';
import {
  BID_BOUNDARY_FEATURE,
  bidBoundaryObserver,
  getBidBoundaryView,
  startBidBoundary,
  stopBidBoundary,
  subscribeBidBoundary,
} from '../../src/dev/bid-boundary';
import { bidRequirementId } from '../../src/features/bid-checklist/association';
import { bidChecklist } from '../../src/features/bid-checklist/feature';
import { analyzeBidParagraphs } from '../../src/features/bid-checklist/scope';

const source: SelectionSnapshot = {
  documentId: 'C:\\fixtures\\bid.docx',
  documentName: 'bid.docx',
  kind: 'text',
  targetId: 'document-body',
  targetLabel: '全文',
  revision: 'same-body',
  documentTextParagraphs: [
    { index: 0, text: '投标人必须具备营业执照。', inTable: false },
    { index: 1, text: '无需提供纸质副本。', inTable: false },
    { index: 2, text: `必须提交响应文件。${'长要求'.repeat(190)}末尾😀`, inTable: false },
  ],
};

function setup() {
  const host = new MockAdapter('text');
  host.info.id = 'office';
  const returned: SelectionSnapshot[] = [];
  const read = vi.spyOn(host, 'readSelection').mockImplementation(async (options) => {
    const snapshot = structuredClone(source);
    bidBoundaryObserver(options)?.({
      documentUrl: source.documentId,
      sessionId: 'synthetic-native-session',
      paragraphs: snapshot.documentTextParagraphs!.map(({ text, index }) => ({
        index,
        text,
        tableNestingLevel: 0,
      })),
    });
    returned.push(snapshot);
    return snapshot;
  });
  const apply = vi.spyOn(host, 'apply');
  const prepareFeature = vi.fn(bidChecklist.prepare);
  const runner = new TaskRunner(
    host,
    new FeatureRegistry([{ ...bidChecklist, prepare: prepareFeature }]),
  );
  const entries = analyzeBidParagraphs(source.documentTextParagraphs!).entries;
  const parameters: FeatureParameters = {
    bidMaterials: [
      { id: 'a', fileName: 'alpha.txt', text: `开头\n\t${'完整材料'.repeat(1000)}末尾😀` },
      { id: 'b', fileName: 'beta.txt', text: '第二份\n\t未签章😀' },
    ],
    bidAssociations: entries.map((entry, index) => ({
      requirementId: bidRequirementId(entry),
      status: index === 0 ? 'found' : 'missing',
      responseText: index === 0 ? '模拟营业执照摘录\n\t待核验😀' : '模拟响应缺少签章。',
      materialIds: [index === 0 ? 'a' : 'b'],
      note: '仅检查模拟内容和关联，真实性另行人工确认。',
    })),
  };
  return { host, returned, read, apply, prepareFeature, runner, parameters };
}

function exported(host: MockAdapter) {
  return JSON.parse(getBidBoundaryView(host).json) as {
    schema: string;
    events: { order: number; snapshot: SelectionSnapshot }[];
    businessEvents: {
      stage: string;
      taskId?: string;
      pendingBefore?: boolean;
      pendingAfter?: boolean;
      reason?: string;
      parameters?: FeatureParameters;
      plan?: unknown;
      result?: unknown;
      historyCount?: number;
      canUndo?: boolean;
      readEventOrder: number | null;
      textEvidence: { path: string; escapedJson: string; utf16CodeUnits: number[] }[];
    }[];
  };
}

afterEach(() => {
  vi.unstubAllEnvs();
  vi.restoreAllMocks();
});

describe('BID真实TaskRunner与实际feature的诊断集成（合成宿主）', () => {
  it('P1返回修改、P2先不做均消费pending；P3只执行一次且保留完整输入与实际plan', async () => {
    vi.stubEnv('DEV', true);
    const { host, read, apply, prepareFeature, runner, parameters } = setup();
    startBidBoundary(host, 'three-previews', 'bid.docx', 'bid.docx');
    subscribeBidBoundary(host, () => {
      throw new Error('A diagnostic subscriber cannot alter a task.');
    });
    const first = await runner.prepare(BID_BOUNDARY_FEATURE, parameters);
    runner.cancel(first.id, 'return-edit');
    await expect(runner.execute(first.id)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
    expect(read).toHaveBeenCalledTimes(1);
    expect(runner.history).toEqual([]);
    const second = await runner.prepare(BID_BOUNDARY_FEATURE, parameters);
    runner.cancel(second.id, 'defer');
    runner.cancel(second.id, 'defer');
    await expect(runner.execute(second.id)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
    expect(read).toHaveBeenCalledTimes(2);
    expect(runner.history).toEqual([]);
    const third = await runner.prepare(BID_BOUNDARY_FEATURE, parameters);
    expect(new Set([first.id, second.id, third.id]).size).toBe(3);
    const result = await runner.execute(third.id);
    await expect(runner.execute(third.id)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
    expect(result).toMatchObject({ outcome: 'completed', canUndo: false });
    expect(result.findings?.map(({ status }) => status)).toEqual(['found', 'missing']);
    expect(runner.history.map(({ id }) => id)).toEqual([third.id]);
    expect(runner.canUndo).toBe(false);
    expect(read).toHaveBeenCalledTimes(4);
    expect(apply).not.toHaveBeenCalled();
    expect(prepareFeature).toHaveBeenCalledTimes(3);
    const data = exported(host);
    expect(data.schema).toBe('bid-boundary-v2');
    expect(data.events.map(({ snapshot }) => snapshot)).toEqual(Array(4).fill(source));
    const prepared = data.businessEvents.filter(({ stage }) => stage === 'prepared');
    expect(prepared.map(({ readEventOrder }) => readEventOrder)).toEqual([0, 1, 2]);
    expect(prepared.map(({ parameters: actual }) => actual)).toEqual(Array(3).fill(parameters));
    expect(
      prepared.map(({ pendingBefore, pendingAfter }) => [pendingBefore, pendingAfter]),
    ).toEqual(Array(3).fill([false, true]));
    for (let index = 0; index < 3; index += 1)
      expect(prepared[index]!.plan).toEqual(prepareFeature.mock.results[index]!.value.plan);
    expect(data.businessEvents.filter(({ stage }) => stage === 'pending-cancelled')).toMatchObject([
      {
        taskId: first.id,
        reason: 'return-edit',
        pendingBefore: true,
        pendingAfter: false,
        historyCount: 0,
      },
      {
        taskId: second.id,
        reason: 'defer',
        pendingBefore: true,
        pendingAfter: false,
        historyCount: 0,
      },
    ]);
    expect(data.businessEvents.filter(({ stage }) => stage === 'execute-preflight')).toMatchObject([
      { taskId: third.id, readEventOrder: 3, pendingBefore: true, pendingAfter: false },
    ]);
    expect(data.businessEvents.filter(({ stage }) => stage === 'executed')).toMatchObject([
      {
        taskId: third.id,
        readEventOrder: 3,
        historyCount: 1,
        canUndo: false,
        result: JSON.parse(JSON.stringify(result)),
      },
    ]);
    const material = parameters.bidMaterials![0]!.text;
    const evidence = prepared[0]!.textEvidence.find(
      ({ path }) => path === '$.parameters.bidMaterials.0.text',
    )!;
    expect(evidence.escapedJson).toBe(JSON.stringify(material));
    expect(evidence.utf16CodeUnits).toEqual(
      Array.from({ length: material.length }, (_, index) => material.charCodeAt(index)),
    );
    parameters.bidMaterials![0]!.text = '后续修改';
    expect(
      exported(host).businessEvents.find(({ stage }) => stage === 'prepared')!.parameters,
    ).toEqual(prepared[0]!.parameters);
    expect(getBidBoundaryView(host).json).not.toContain('sessionToken');
  });

  it.each([false, true])('DEV=%s且未手动启用时，prepare/取消/execute不生成观察', async (dev) => {
    vi.stubEnv('DEV', dev);
    const { host, runner, read, apply, parameters } = setup();
    const cancelled = await runner.prepare(BID_BOUNDARY_FEATURE, parameters);
    runner.cancel(cancelled.id);
    const executed = await runner.prepare(BID_BOUNDARY_FEATURE, parameters);
    await runner.execute(executed.id);
    expect(read).toHaveBeenCalledTimes(3);
    expect(apply).not.toHaveBeenCalled();
    expect(runner.history).toHaveLength(1);
    expect(getBidBoundaryView(host)).toMatchObject({
      eventCount: 0,
      businessEventCount: 0,
      json: '',
    });
  });

  it.each(['cancel', 'execute'] as const)(
    'restart后旧pending的%s不污染新run，业务照常',
    async (action) => {
      vi.stubEnv('DEV', true);
      const { host, runner, read, parameters } = setup();
      startBidBoundary(host, 'old-run', 'bid.docx', 'bid.docx');
      const pending = await runner.prepare(BID_BOUNDARY_FEATURE, parameters);
      stopBidBoundary(host);
      startBidBoundary(host, 'new-run', 'bid.docx', 'bid.docx');
      if (action === 'cancel') runner.cancel(pending.id, 'defer');
      else
        await expect(runner.execute(pending.id)).resolves.toMatchObject({ outcome: 'completed' });
      expect(getBidBoundaryView(host).businessEventCount).toBe(0);
      expect(read).toHaveBeenCalledTimes(action === 'cancel' ? 1 : 2);
      expect(runner.history).toHaveLength(action === 'cancel' ? 0 : 1);
      await expect(runner.execute(pending.id)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
    },
  );

  it('prepare读取中restart只丢弃旧run观察，不改真实预览、结果或读写次数', async () => {
    vi.stubEnv('DEV', true);
    const { host, runner, read, apply, parameters } = setup();
    startBidBoundary(host, 'old-deferred', 'bid.docx', 'bid.docx');
    let finish!: (snapshot: SelectionSnapshot) => void;
    const deferred = new Promise<SelectionSnapshot>((resolve) => {
      finish = resolve;
    });
    read.mockImplementationOnce(async (options) => {
      bidBoundaryObserver(options)?.({
        paragraphs: [{ text: source.documentTextParagraphs![0]!.text }],
      });
      return deferred;
    });
    const preparing = runner.prepare(BID_BOUNDARY_FEATURE, parameters);
    stopBidBoundary(host);
    startBidBoundary(host, 'new-deferred', 'bid.docx', 'bid.docx');
    finish(structuredClone(source));
    const pending = await preparing;
    expect(getBidBoundaryView(host)).toMatchObject({ eventCount: 0, businessEventCount: 0 });
    await expect(runner.execute(pending.id)).resolves.toMatchObject({ outcome: 'completed' });
    expect(getBidBoundaryView(host).businessEventCount).toBe(0);
    expect(read).toHaveBeenCalledTimes(2);
    expect(apply).not.toHaveBeenCalled();
    expect(runner.history).toHaveLength(1);
  });

  it('正文冲突沿原错误消费pending，记录真实preflight且不伪造executed', async () => {
    vi.stubEnv('DEV', true);
    const { host, runner, read, apply, parameters } = setup();
    startBidBoundary(host, 'stale-preflight', 'bid.docx', 'bid.docx');
    const pending = await runner.prepare(BID_BOUNDARY_FEATURE, parameters);
    read.mockImplementationOnce(async (options) => {
      const changed = { ...structuredClone(source), revision: 'changed-body' };
      bidBoundaryObserver(options)?.({
        paragraphs: changed.documentTextParagraphs!.map(({ text }) => ({ text })),
      });
      return changed;
    });
    await expect(runner.execute(pending.id)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    await expect(runner.execute(pending.id)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
    expect(
      exported(host).businessEvents.filter(({ stage }) => stage === 'execute-preflight'),
    ).toHaveLength(1);
    expect(exported(host).businessEvents.filter(({ stage }) => stage === 'executed')).toHaveLength(
      0,
    );
    expect(read).toHaveBeenCalledTimes(2);
    expect(apply).not.toHaveBeenCalled();
    expect(runner.history).toEqual([]);
    expect(runner.canUndo).toBe(false);
  });
});
