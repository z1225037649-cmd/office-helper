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
