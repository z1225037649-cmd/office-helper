import { afterEach, describe, expect, it, vi } from 'vitest';
import { OfficeAdapter } from './adapter';
import { WordTemplateDiagnosticSession } from './template-diagnostic-session';
import type {
  WordTemplateCollectorOptions,
  WordTemplateCollectorResult,
} from './template-native-collector';
import { parseDocumentTemplateReadView } from '../../features/document-styles/template-native-contract';

function success(options: WordTemplateCollectorOptions): WordTemplateCollectorResult {
  return {
    ok: true,
    nativeVerified: false,
    writePermission: false,
    restorePermission: false,
    requirementsSummary: { wordApi13: true, wordApi14: true, wordApiDesktop13: true },
    read: parseDocumentTemplateReadView({
      kind: 'document-template-native-read-view',
      nativeVerified: false,
      writePermission: false,
      restorePermission: false,
      source: 'office-word-native-observation',
      adapterSession: options.adapterSession,
      ownerId: options.ownerId,
      lifetimeGeneration: options.lifetimeGeneration,
      readSequence: options.readSequence,
      contentProofKey: 'sha256:' + '0'.repeat(64),
      requirements: {
        wordApi13: { status: 'known', value: true },
        wordApiDesktop13: { status: 'known', value: true },
      },
      identity: { status: 'known', value: 'unproven' },
      revisions: { status: 'known', value: 'Off' },
      tables: { status: 'known', value: 0 },
      sections: { status: 'known', value: 0 },
      locations: [],
    }),
  };
}

function deferred<T>() {
  let resolve!: (value: T) => void;
  let reject!: (error: unknown) => void;
  const promise = new Promise<T>((yes, no) => {
    resolve = yes;
    reject = no;
  });
  return { promise, resolve, reject };
}

afterEach(() => {
  vi.unstubAllGlobals();
  vi.unstubAllEnvs();
  vi.restoreAllMocks();
});

function pairedWord() {
  let binding = 'private-document';
  const relations: unknown[] = [];
  const load = vi.fn();
  const getOoxml = vi.fn(() => ({ value: '<body/>' }));
  const untrack = vi.fn();
  const range = { untrack };
  const track = vi.fn(() => range);
  const compareLocationWith = vi.fn((_anchor: unknown) => ({
    value: relations.length ? relations.shift() : 'Equal',
  }));
  const sync = vi.fn(async () => {});
  const getRange = vi.fn((_where: string) => ({ track, compareLocationWith }));
  const context = {
    sync,
    document: {
      load,
      changeTrackingMode: 'Off',
      sections: { load, items: [] },
      body: { getRange, getOoxml, paragraphs: { load, items: [] }, tables: { load, items: [] } },
    },
  };
  type Callback = (ctx: typeof context) => Promise<unknown>;
  const run = vi.fn(async (first: typeof range | Callback, second?: Callback) => {
    const fn = typeof first === 'function' ? first : second!;
    return fn(context);
  });
  vi.stubGlobal('Office', { context: { requirements: { isSetSupported: () => true } } });
  vi.stubGlobal('Word', { run });
  const session = new WordTemplateDiagnosticSession('adapter', () => binding);
  const lifetime = new AbortController();
  const read = (phase: 'baseline' | 'fresh', controller = lifetime) =>
    session.capture(undefined, { phase, lifetime: controller.signal });
  return {
    session,
    lifetime,
    read,
    relations,
    range,
    run,
    track,
    untrack,
    getOoxml,
    getRange,
    compareLocationWith,
    sync,
    changeDocument: () => {
      binding = 'second-document';
    },
  };
}

describe('Word 模板同一基线的原生正文范围追踪', () => {
  it.each(['cancelled', 'digest-failed'] as const)(
    '整体摘要成功后分类计算中断时不发布部分结果，并停用基线 %s',
    async (code) => {
      const f = pairedWord();
      expect((await f.read('baseline')).result.ok).toBe(true);
      const controller = new AbortController();
      const digest = vi.fn(async () => {
        if (digest.mock.calls.length === 3) {
          if (code === 'cancelled') controller.abort();
          else throw new Error('private-error');
        }
        return new ArrayBuffer(32);
      });
      vi.stubGlobal('crypto', { subtle: { digest } });
      const fresh = await f.session.capture(controller.signal, {
        phase: 'fresh',
        lifetime: f.lifetime.signal,
      });
      expect(fresh.result).toMatchObject({ ok: false, failure: { code } });
      expect(fresh.changedGroups).toBeUndefined();
      expect(JSON.stringify(fresh)).not.toContain('private-error');
      expect((await f.read('fresh')).bodyRange).toBe('expired');
      expect(digest).toHaveBeenCalledTimes(3);
      f.session.dispose();
    },
  );

  it('配对时只导出变化类别，多次复核仍对照初次基线，新基线重新计算', async () => {
    const f = pairedWord();
    const initial = await f.read('baseline');
    expect(initial.changedGroups).toBeUndefined();
    f.getOoxml.mockReturnValue({ value: '<body>private-value</body>' });
    const changed = await f.read('fresh');
    expect(changed.changedGroups).toEqual(['bodyXml']);
    expect(Object.isFrozen(changed.changedGroups)).toBe(true);
    expect(JSON.stringify(changed)).not.toMatch(/private-value|digests/iu);
    expect((await f.read('fresh')).changedGroups).toEqual(['bodyXml']);
    const next = new AbortController();
    await f.read('baseline', next);
    expect((await f.read('fresh', next)).changedGroups).toEqual([]);
    expect(f.getOoxml).toHaveBeenCalledTimes(10);
    f.session.dispose();
  });

  it('复核重用原范围，每轮前后都核对位置，原生身份和读数摘要独立', async () => {
    const f = pairedWord();
    const baseline = await f.read('baseline');
    const fresh = await f.read('fresh');
    const again = await f.read('fresh');
    expect(f.track).toHaveBeenCalledOnce();
    expect(f.getOoxml).toHaveBeenCalledTimes(6);
    expect(f.compareLocationWith).toHaveBeenCalledTimes(6);
    for (const [anchor] of f.compareLocationWith.mock.calls) expect(anchor).toBe(f.range);
    for (const [where] of f.getRange.mock.calls) expect(where).toBe('Whole');
    for (const [anchor] of f.run.mock.calls.slice(1)) expect(anchor).toBe(f.range);
    const proofs = new Set();
    for (const capture of [baseline, fresh, again]) {
      expect(capture).toMatchObject({
        bodyRange: 'equal-before-and-after',
        sameUrlReplacementDetection: false,
        nativeIdentityVerified: false,
        writePermission: false,
        restorePermission: false,
        result: { ok: true, read: { identity: { value: 'unproven' } } },
      });
      if (capture.result.ok) proofs.add(capture.result.read.contentProofKey);
      expect(JSON.stringify(capture)).not.toMatch(/private-document|untrack|lifetime":/u);
    }
    expect(proofs.size).toBe(1);
    expect(f.untrack).not.toHaveBeenCalled();
    f.lifetime.abort();
    f.session.dispose();
    expect(f.untrack).toHaveBeenCalledOnce();
    expect(f.run.mock.calls.at(-1)?.[0]).toBe(f.range);
  });

  it.each([
    ['different-before', ['Unrelated'], 1],
    ['different-after', ['Equal', 'Contains'], 2],
    ['different-before', ['InsideStart'], 1],
  ] as const)('位置不一致 %s 时拒绝，不能再使用原基线', async (status, values, reads) => {
    const f = pairedWord();
    await f.read('baseline');
    f.relations.push(...values);
    expect(await f.read('fresh')).toMatchObject({
      bodyRange: status,
      result: { ok: false, failure: { code: 'invalidated' } },
    });
    expect(f.getOoxml).toHaveBeenCalledTimes(reads * 2);
    expect(f.untrack).toHaveBeenCalledOnce();
    const count = f.run.mock.calls.length;
    expect(await f.read('fresh')).toMatchObject({ bodyRange: 'expired', result: { ok: false } });
    expect(f.run).toHaveBeenCalledTimes(count);
  });

  it.each([[undefined], ['equal'], ['Equal', 'UnknownRelation']])(
    '无法识别位置返回值时拒绝且不声称范围变化 %s',
    async (...relations) => {
      const f = pairedWord();
      await f.read('baseline');
      f.relations.push(...relations);
      expect(await f.read('fresh')).toMatchObject({
        bodyRange: 'incomplete',
        result: { ok: false, failure: { code: 'native-read-failed' } },
      });
      expect(f.untrack).toHaveBeenCalledOnce();
      expect(await f.read('fresh')).toMatchObject({ bodyRange: 'expired', result: { ok: false } });
    },
  );

  it('另一轮请求不能借用当前范围，重新采集和 URL 变化立即淘汰旧范围', async () => {
    const f = pairedWord();
    const other = new AbortController();
    expect((await f.read('fresh')).result.ok).toBe(false);
    expect(f.run).not.toHaveBeenCalled();
    await f.read('baseline');
    expect((await f.read('fresh', other)).result.ok).toBe(false);
    expect(f.untrack).not.toHaveBeenCalled();
    await f.read('baseline', other);
    expect(f.untrack).toHaveBeenCalledOnce();
    expect((await f.read('fresh')).result.ok).toBe(false);
    expect((await f.read('fresh', other)).result.ok).toBe(true);
    f.changeDocument();
    expect(await f.read('fresh', other)).toMatchObject({
      bodyRange: 'expired',
      result: { ok: false },
    });
    expect(f.untrack).toHaveBeenCalledTimes(2);
    expect(f.getOoxml).toHaveBeenCalledTimes(6);
  });

  it('等待原生同步时取消立即失效，退出原批次后才解绑，关闭文档造成的异常不外泄', async () => {
    const f = pairedWord();
    const pending = deferred<void>();
    f.sync
      .mockImplementationOnce(() => pending.promise)
      .mockRejectedValueOnce(new Error('PRIVATE cleanup'));
    const capture = f.read('baseline');
    expect(f.track).toHaveBeenCalledOnce();
    f.lifetime.abort();
    expect(f.untrack).not.toHaveBeenCalled();
    pending.resolve();
    const observed = await capture;
    expect(observed).toMatchObject({
      bodyRange: 'expired',
      result: { ok: false, failure: { code: 'invalidated' } },
    });
    expect(f.untrack).toHaveBeenCalledOnce();
    expect(f.getOoxml).not.toHaveBeenCalled();
    expect(JSON.stringify(observed)).not.toContain('PRIVATE');
  });

  it('复核上下文失效时拒绝并释放，不能按相同路径另建上下文继续采集', async () => {
    const f = pairedWord();
    await f.read('baseline');
    f.run.mockRejectedValueOnce(new Error('PRIVATE invalid object path'));
    const observed = await f.read('fresh');
    expect(observed).toMatchObject({
      bodyRange: 'incomplete',
      result: { ok: false, failure: { code: 'native-read-failed' } },
    });
    expect(f.getOoxml).toHaveBeenCalledTimes(2);
    expect(f.untrack).toHaveBeenCalledOnce();
    expect(JSON.stringify(observed)).not.toContain('PRIVATE');
  });
});

describe('隔离 Word 模板诊断会话', () => {
  it('同会话只读序号递增，URL漂移只提升普通代次且不证明原生身份', async () => {
    let binding = 'session:file-a';
    const collect = vi.fn(async (options: WordTemplateCollectorOptions) => success(options));
    const session = new WordTemplateDiagnosticSession('adapter-session', () => binding, collect);
    const first = await session.capture();
    const second = await session.capture();
    binding = 'session:file-b';
    const third = await session.capture();
    expect(collect.mock.calls.map(([options]) => options.readSequence)).toEqual([1, 2, 3]);
    expect(collect.mock.calls.map(([options]) => options.lifetimeGeneration)).toEqual([0, 0, 1]);
    expect(new Set(collect.mock.calls.map(([options]) => options.ownerId)).size).toBe(1);
    for (const capture of [first, second, third]) {
      expect(Object.isFrozen(capture)).toBe(true);
      expect(capture).toMatchObject({
        usage: 'observation-only',
        atomicSnapshotVerified: false,
        nativeIdentityVerified: false,
        sameUrlReplacementDetection: false,
        nativeVerified: false,
        writePermission: false,
        restorePermission: false,
        result: { ok: true, read: { identity: { status: 'known', value: 'unproven' } } },
      });
      expect(JSON.stringify(capture)).not.toContain('file-a');
      expect(JSON.stringify(capture)).not.toContain('file-b');
    }
  });

  it('外部取消不发布晚到成功，也不允许原生请求未结束时重新读取', async () => {
    const pending = deferred<WordTemplateCollectorResult>();
    let options!: WordTemplateCollectorOptions;
    const collect = vi.fn((input: WordTemplateCollectorOptions) => {
      options = input;
      return pending.promise;
    });
    const session = new WordTemplateDiagnosticSession('adapter', () => 'url-a', collect);
    const external = new AbortController();
    const capture = session.capture(external.signal);
    external.abort();
    expect(options.signal?.aborted).toBe(true);
    await expect(session.capture()).rejects.toMatchObject({ code: 'UNAVAILABLE' });
    expect(collect).toHaveBeenCalledOnce();
    pending.resolve(success(options));
    expect((await capture).result).toMatchObject({ ok: false, failure: { code: 'cancelled' } });
    collect.mockImplementation(async (input) => success(input));
    expect((await session.capture()).result.ok).toBe(true);
  });

  it.each(['resolve', 'reject'] as const)(
    'dispose后%s均不发布结果，也不能重开会话',
    async (settle) => {
      const pending = deferred<WordTemplateCollectorResult>();
      let options!: WordTemplateCollectorOptions;
      const session = new WordTemplateDiagnosticSession(
        'adapter',
        () => 'url-a',
        (input) => {
          options = input;
          return pending.promise;
        },
      );
      const capture = session.capture();
      session.dispose();
      expect(options.signal?.aborted).toBe(true);
      if (settle === 'resolve') pending.resolve(success(options));
      else pending.reject(new Error('PRIVATE native path'));
      const result = await capture;
      expect(result.result).toMatchObject({ ok: false, failure: { code: 'cancelled' } });
      expect(JSON.stringify(result)).not.toContain('PRIVATE');
      await expect(session.capture()).rejects.toMatchObject({ code: 'UNAVAILABLE' });
    },
  );

  it.each(['resolve', 'reject'] as const)(
    'URL在外层await期间改变，%s均复核并拒绝',
    async (settle) => {
      let binding = 'url-a';
      const pending = deferred<WordTemplateCollectorResult>();
      let options!: WordTemplateCollectorOptions;
      const session = new WordTemplateDiagnosticSession(
        'adapter',
        () => binding,
        (input) => {
          options = input;
          return pending.promise;
        },
      );
      const capture = session.capture();
      binding = 'url-b';
      if (settle === 'resolve') pending.resolve(success(options));
      else pending.reject(new Error('PRIVATE native rejection'));
      const observed = await capture;
      expect(observed.result).toMatchObject({ ok: false, failure: { code: 'invalidated' } });
      expect(JSON.stringify(observed)).not.toContain('url-');
      expect(JSON.stringify(observed)).not.toContain('PRIVATE');
    },
  );

  it('URL getter抛错使本次失效，旧URL恢复也不能复活该次结果', async () => {
    let throws = false;
    let options!: WordTemplateCollectorOptions;
    const session = new WordTemplateDiagnosticSession(
      'adapter',
      () => {
        if (throws) throw new Error('PRIVATE URL');
        return 'url-a';
      },
      async (input) => {
        options = input;
        throws = true;
        expect(input.isCurrent?.()).toBe(false);
        throws = false;
        expect(input.isCurrent?.()).toBe(false);
        return success(input);
      },
    );
    expect((await session.capture()).result).toMatchObject({
      ok: false,
      failure: { code: 'invalidated' },
    });
    expect(options.readSequence).toBe(1);
  });

  it('已经取消的信号不会调用采集器，也不消费读取序号', async () => {
    const collect = vi.fn(async (options: WordTemplateCollectorOptions) => success(options));
    const session = new WordTemplateDiagnosticSession('adapter', () => 'url-a', collect);
    const signal = new AbortController();
    signal.abort();
    expect((await session.capture(signal.signal)).result).toMatchObject({
      ok: false,
      failure: { code: 'cancelled' },
    });
    expect(collect).not.toHaveBeenCalled();
    await session.capture();
    expect(collect.mock.calls[0]![0].readSequence).toBe(1);
  });

  it('适配器在生产和Excel拒绝入口，不改变旧选区或写入能力', async () => {
    const run = vi.fn();
    vi.stubGlobal('Word', { run });
    vi.stubEnv('DEV', false);
    const word = new OfficeAdapter('text');
    const capabilities = [...word.info.capabilities];
    await expect(word.captureWordTemplateReadDiagnostic()).rejects.toMatchObject({
      code: 'UNAVAILABLE',
    });
    vi.stubEnv('DEV', true);
    await expect(
      new OfficeAdapter('sheet').captureWordTemplateReadDiagnostic(),
    ).rejects.toMatchObject({
      code: 'UNAVAILABLE',
    });
    expect(word.info.capabilities).toEqual(capabilities);
    expect(run).not.toHaveBeenCalled();
  });

  it('真实适配器dispose使独立collector门失效，未触碰标题/选区对象', async () => {
    vi.stubEnv('DEV', true);
    const pending = deferred<void>();
    const getSelection = vi.fn();
    const context = { document: { getSelection } };
    const run = vi.fn(async (callback: (value: typeof context) => Promise<unknown>) => {
      await pending.promise;
      return callback(context);
    });
    vi.stubGlobal('Word', { run });
    vi.stubGlobal('Office', {
      context: {
        document: { url: 'file:///read-only-fixture.docx' },
        requirements: { isSetSupported: () => true },
      },
    });
    const host = new OfficeAdapter('text');
    const capture = host.captureWordTemplateReadDiagnostic();
    expect(run).toHaveBeenCalledOnce();
    host.dispose();
    pending.resolve();
    const observed = await capture;
    expect(observed.result).toMatchObject({ ok: false, failure: { code: 'cancelled' } });
    expect(getSelection).not.toHaveBeenCalled();
    await expect(host.captureWordTemplateReadDiagnostic()).rejects.toMatchObject({
      code: 'EXPIRED_TASK',
    });
  });
});
