import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  documentTemplateReadContentKey,
  type DocumentTemplateReadView,
} from '../../features/document-styles/template-native-contract';
import {
  assertTemplateNativeFreshRead,
  cancelTemplateNativeRead,
  createTemplateNativeOwner,
  disposeTemplateNativeOwner,
  inspectTemplateNativeOwner,
  invalidateTemplateNativeOwner,
  readTemplateNativeOwner,
  requireTemplateNativeReadLease,
  templateNativeStateScope,
  TemplateNativeStateError,
  type TemplateNativeOwner,
  type TemplateNativeReadLease,
  type TemplateNativeReadPort,
  type TemplateNativeReadRequest,
  type TemplateNativeStateErrorCode,
} from './template-native-state';

function deferred<T>() {
  let resolve!: (value: T | PromiseLike<T>) => void;
  let reject!: (reason: unknown) => void;
  const promise = new Promise<T>((accept, refuse) => {
    resolve = accept;
    reject = refuse;
  });
  return { promise, resolve, reject };
}

function fixture(
  request: TemplateNativeReadRequest,
  override: Partial<DocumentTemplateReadView> = {},
): DocumentTemplateReadView {
  return {
    kind: 'document-template-native-read-view',
    nativeVerified: false,
    writePermission: false,
    restorePermission: false,
    source: 'office-word-native-observation',
    adapterSession: request.adapterSession,
    ownerId: request.ownerId,
    lifetimeGeneration: request.lifetimeGeneration,
    readSequence: request.readSequence,
    contentProofKey: 'opaque:complete-proof-label',
    diagnosticName: '未命名文档',
    requirements: {
      wordApi13: { status: 'known', value: true },
      wordApiDesktop13: { status: 'known', value: true },
    },
    identity: { status: 'known', value: 'tracked-anchor-observed' },
    revisions: { status: 'known', value: 'Off' },
    tables: { status: 'known', value: 0 },
    sections: { status: 'known', value: 1 },
    locations: [
      {
        kind: 'paragraph',
        index: 0,
        id: 'p:0',
        pureSupport: 'supported',
        carrier: 'unverified-terminal-boundary',
        properties: {
          fontEastAsia: { status: 'known', value: '宋体', directOrigin: 'captured' },
        },
      },
      {
        kind: 'section',
        index: 0,
        id: 's:0',
        pureSupport: 'supported',
        carrier: 'not-applicable',
        properties: {
          marginTop: {
            status: 'known',
            value: { unit: 'pt', value: 72 },
            directOrigin: 'captured',
          },
        },
      },
    ],
    ...override,
  };
}

const binding = { adapterSession: 'adapter-session-a', ownerId: 'owner-a' };
const asOwner = (value: unknown) => value as TemplateNativeOwner;
const asLease = (value: unknown) => value as TemplateNativeReadLease;
const asPort = (value: unknown) => value as TemplateNativeReadPort;
const code = (value: TemplateNativeStateErrorCode) => expect.objectContaining({ code: value });

function create(read: TemplateNativeReadPort['read'] = async (request) => fixture(request)) {
  return createTemplateNativeOwner(binding, { read });
}

function queued() {
  const pending: ReturnType<typeof deferred<unknown>>[] = [];
  const requests: TemplateNativeReadRequest[] = [];
  const read = vi.fn((request: TemplateNativeReadRequest) => {
    const result = deferred<unknown>();
    pending.push(result);
    requests.push(request);
    return result.promise;
  });
  return { owner: create(read), pending, requests, read };
}

function outcome<T>(promise: Promise<T>): Promise<T | unknown> {
  // Attach the rejection handler before deliberately delaying a race result.
  return promise.catch((error: unknown) => error);
}

afterEach(() => {
  vi.restoreAllMocks();
});

describe('纯 owner 与严格只读依赖入口', () => {
  it('初始状态明确为纯模型，所有权限固定 false', () => {
    const owner = create();
    expect(Object.isFrozen(owner)).toBe(true);
    expect(Object.isFrozen(templateNativeStateScope)).toBe(true);
    expect(owner).toMatchObject(templateNativeStateScope);
    const state = inspectTemplateNativeOwner(owner);
    expect(state).toEqual({
      kind: 'template-native-owner-inspection',
      ...templateNativeStateScope,
      ...binding,
      state: 'created',
      lifetimeGeneration: 0,
      readSequence: 0,
      reason: null,
      hasCurrentLease: false,
      hasInFlightRead: false,
      cleanupState: 'not-requested',
    });
    expect(Object.isFrozen(state)).toBe(true);
  });

  it('只捕获自己的数据回调一次，后续调用方替换不能改换依赖', async () => {
    const read = vi.fn(async (request: TemplateNativeReadRequest) => fixture(request));
    const replacement = vi.fn();
    const port = { read };
    const owner = createTemplateNativeOwner(binding, port);
    port.read = replacement;
    await readTemplateNativeOwner(owner);
    expect(read).toHaveBeenCalledTimes(1);
    expect(replacement).not.toHaveBeenCalled();
  });

  it('binding 是精确诊断标签，不按空格合并为同一 owner', async () => {
    const labels = Object.assign(Object.create(null), {
      adapterSession: ' session ',
      ownerId: ' owner ',
    });
    const read = vi.fn(async (request: TemplateNativeReadRequest) => fixture(request));
    const owner = createTemplateNativeOwner(labels, Object.assign(Object.create(null), { read }));
    const lease = await readTemplateNativeOwner(owner);
    expect(requireTemplateNativeReadLease(owner, lease).view.adapterSession).toBe(' session ');
    expect(inspectTemplateNativeOwner(owner).ownerId).toBe(' owner ');
  });

  it.each([null, [], 'session', {}, { adapterSession: 's' }, { ...binding, extra: true }])(
    '拒绝非完整且含额外字段的 binding %j',
    (input) => {
      expect(() =>
        createTemplateNativeOwner(input as typeof binding, { read: async () => null }),
      ).toThrow(code('INVALID_ARGUMENT'));
    },
  );

  it.each(['', ' ', 'x'.repeat(201), 12, null])('拒绝无效 session 标签 %j', (input) => {
    expect(() =>
      createTemplateNativeOwner(
        { ...binding, adapterSession: input as string },
        asPort({ read() {} }),
      ),
    ).toThrow(code('INVALID_ARGUMENT'));
  });

  it.each([
    null,
    [],
    {},
    { read: true },
    { read: async () => null, cleanup: true },
    { read: async () => null, cleanup: undefined },
    { read: async () => null, write: () => null },
    Object.create({ read: async () => null }),
  ])('拒绝非只读 own-data port %j', (input) => {
    expect(() => createTemplateNativeOwner(binding, asPort(input))).toThrow(
      code('INVALID_ARGUMENT'),
    );
  });

  it.each(['read', 'cleanup'])('拒绝 accessor %s 且不执行普通 getter', (property) => {
    const getter = vi.fn(() => async () => null);
    const port = { read: async () => null };
    Object.defineProperty(port, property, { enumerable: true, get: getter });
    expect(() => createTemplateNativeOwner(binding, port)).toThrow(code('INVALID_ARGUMENT'));
    expect(getter).not.toHaveBeenCalled();
  });

  it.each(['hidden', 'symbol'])('拒绝 port %s 附带能力', (kind) => {
    const port = { read: async () => null };
    Object.defineProperty(port, kind === 'hidden' ? 'write' : Symbol('write'), {
      value: () => null,
    });
    expect(() => createTemplateNativeOwner(binding, port)).toThrow(code('INVALID_ARGUMENT'));
  });

  it('同标签的新 owner 也是独立所有权', async () => {
    const first = create();
    const second = create();
    expect(first).not.toBe(second);
    expect(first).toEqual(second);
    const lease = await readTemplateNativeOwner(first);
    expect(() => requireTemplateNativeReadLease(second, lease)).toThrow(code('INVALID_LEASE'));
  });
});

describe('只读观察、不可伪造 lease 和内容等值', () => {
  it('传入冻结请求，在等待中准确公开 reading 且不签发 lease', async () => {
    const run = queued();
    const result = readTemplateNativeOwner(run.owner);
    const request = run.requests[0]!;
    expect(Object.isFrozen(request)).toBe(true);
    expect(request).toMatchObject({ ...binding, lifetimeGeneration: 0, readSequence: 1 });
    expect(request.signal.aborted).toBe(false);
    expect(inspectTemplateNativeOwner(run.owner)).toMatchObject({
      state: 'reading',
      readSequence: 1,
      hasCurrentLease: false,
      hasInFlightRead: true,
    });
    run.pending[0]!.resolve(fixture(request));
    const lease = await result;
    const observed = requireTemplateNativeReadLease(run.owner, lease);
    expect(observed).toMatchObject({
      ...templateNativeStateScope,
      usage: 'observation-only',
      state: 'observed',
      blockers: [],
    });
    expect(inspectTemplateNativeOwner(run.owner)).toMatchObject({
      state: 'observed',
      hasCurrentLease: true,
      hasInFlightRead: false,
    });
    expect(observed.computedContentKey).toBe(await documentTemplateReadContentKey(observed.view));
    expect(observed.computedContentKey).not.toBe(observed.view.contentProofKey);
    for (const value of [lease, observed, observed.view, observed.blockers])
      expect(Object.isFrozen(value)).toBe(true);
  });

  it('普通 source/identity 标签即使称为 native/anchor 也不授予任何权限', async () => {
    const owner = create();
    const expected = await readTemplateNativeOwner(owner);
    const fresh = await readTemplateNativeOwner(owner);
    const comparison = assertTemplateNativeFreshRead(owner, expected, fresh);
    for (const result of [
      owner,
      fresh,
      inspectTemplateNativeOwner(owner),
      requireTemplateNativeReadLease(owner, fresh),
      requireTemplateNativeReadLease(owner, fresh).view,
      comparison,
    ]) {
      expect(result).toMatchObject({
        nativeVerified: false,
        writePermission: false,
        restorePermission: false,
      });
      expect(result).not.toHaveProperty('canUndo');
      expect(result).not.toHaveProperty('receipt');
      expect(result).not.toHaveProperty('writer');
    }
    expect(comparison.usage).toBe('observation-only');
  });

  it.each<DocumentTemplateReadView['identity']>([
    { status: 'unknown' },
    { status: 'failure', reason: 'native-read-failed' },
    { status: 'known', value: 'unproven' },
  ])('未知/未证明身份仍可查看明确 blocked 的观察 %j', async (identity) => {
    const owner = create(async (request) => fixture(request, { identity }));
    const lease = await readTemplateNativeOwner(owner);
    expect(requireTemplateNativeReadLease(owner, lease)).toMatchObject({
      ...templateNativeStateScope,
      usage: 'observation-only',
      state: 'blocked',
      blockers: ['DOCUMENT_IDENTITY_UNPROVEN'],
    });
    expect(inspectTemplateNativeOwner(owner).reason).toBe('DOCUMENT_IDENTITY_UNPROVEN');
  });

  it('synthetic 的 blocked lease 只比较模型内容与序号，不变成 native eligibility', async () => {
    const owner = create(async (request) =>
      fixture(request, { source: 'synthetic-read-model', identity: { status: 'unknown' } }),
    );
    const first = await readTemplateNativeOwner(owner);
    const second = await readTemplateNativeOwner(owner);
    const comparison = assertTemplateNativeFreshRead(owner, first, second);
    expect(comparison).toMatchObject({
      ...templateNativeStateScope,
      usage: 'observation-only',
      observation: {
        state: 'blocked',
        blockers: ['SYNTHETIC_OBSERVATION', 'DOCUMENT_IDENTITY_UNPROVEN'],
      },
    });
  });

  it('全局表/节观察允许大于1或unknown，本层不会把它们推断成完整覆盖', async () => {
    const owner = create(async (request) =>
      fixture(request, {
        tables: { status: 'known', value: 3 },
        sections: { status: 'known', value: 9 },
        revisions: { status: 'unknown' },
        locations: [],
      }),
    );
    const lease = await readTemplateNativeOwner(owner);
    const observation = requireTemplateNativeReadLease(owner, lease);
    expect(observation.view.tables).toEqual({ status: 'known', value: 3 });
    expect(observation.view.sections).toEqual({ status: 'known', value: 9 });
    expect(observation.view.revisions).toEqual({ status: 'unknown' });
    expect(observation.usage).toBe('observation-only');
    expect(observation.nativeVerified).toBe(false);
  });

  it('同内容的新读取序号增加，诊断名变化不影响内容key', async () => {
    const owner = create(async (request) =>
      fixture(request, { diagnosticName: `name-${request.readSequence}` }),
    );
    const first = await readTemplateNativeOwner(owner);
    const before = requireTemplateNativeReadLease(owner, first);
    const second = await readTemplateNativeOwner(owner);
    const after = requireTemplateNativeReadLease(owner, second);
    expect(after.view.readSequence).toBe(before.view.readSequence + 1);
    expect(after.view.diagnosticName).not.toBe(before.view.diagnosticName);
    expect(after.computedContentKey).toBe(before.computedContentKey);
    expect(() => requireTemplateNativeReadLease(owner, first)).toThrow(code('STALE_LEASE'));
    expect(assertTemplateNativeFreshRead(owner, first, second)).toMatchObject({
      expectedReadSequence: 1,
      freshReadSequence: 2,
      computedContentKey: before.computedContentKey,
      usage: 'observation-only',
    });
  });

  it('同一个lease自己不能充当fresh', async () => {
    const owner = create();
    const lease = await readTemplateNativeOwner(owner);
    expect(() => assertTemplateNativeFreshRead(owner, lease, lease)).toThrow(
      code('FRESH_READ_REQUIRED'),
    );
  });

  it('section原值0变成不支持的-0时完整内容key改变且fresh拒绝', async () => {
    const owner = create(async (request) => {
      const view = fixture(request);
      return {
        ...view,
        locations: [
          view.locations[0]!,
          {
            ...view.locations[1]!,
            properties: {
              marginTop: {
                status: 'known',
                value: { unit: 'pt', value: request.readSequence === 1 ? 0 : -0 },
                directOrigin: 'captured',
              },
            },
          },
        ],
      };
    });
    const expected = await readTemplateNativeOwner(owner);
    const expectedObservation = requireTemplateNativeReadLease(owner, expected);
    const fresh = await readTemplateNativeOwner(owner);
    const freshObservation = requireTemplateNativeReadLease(owner, fresh);
    const original = freshObservation.view.locations[1]!.properties.marginTop;
    expect(
      original?.status === 'known' &&
        typeof original.value === 'object' &&
        Object.is(original.value.value, -0),
    ).toBe(true);
    expect(() => assertTemplateNativeFreshRead(owner, expected, fresh)).toThrow(
      code('CONTENT_CHANGED'),
    );
    expect(freshObservation.computedContentKey).not.toBe(expectedObservation.computedContentKey);
  });

  it('读取结果与调用方对象完全脱离，后续更改不能改写已发布证据', async () => {
    let raw!: DocumentTemplateReadView;
    const owner = create(async (request) => (raw = fixture(request)));
    const lease = await readTemplateNativeOwner(owner);
    const observation = requireTemplateNativeReadLease(owner, lease);
    const key = observation.computedContentKey;
    Object.assign(raw.locations[0]!.properties.fontEastAsia!, { value: 'changed' });
    Object.assign(raw, { ownerId: 'other', contentProofKey: 'opaque:changed' });
    expect(observation.view.ownerId).toBe(binding.ownerId);
    expect(observation.view.locations[0]!.properties.fontEastAsia).toMatchObject({ value: '宋体' });
    expect(observation.computedContentKey).toBe(key);
    expect(Object.isFrozen(observation.view.locations[1]!.properties.marginTop)).toBe(true);
  });

  const copies = [
    ['spread', (value: object) => ({ ...value })],
    ['freeze-spread', (value: object) => Object.freeze({ ...value })],
    ['JSON', (value: object) => JSON.parse(JSON.stringify(value)) as unknown],
    ['structuredClone', (value: object) => structuredClone(value)],
    ['prototype-copy', (value: object) => Object.create(value) as unknown],
  ] as const;

  it.each(copies)('owner 经 %s 复制不能复用所有权', async (_name, copy) => {
    const owner = create();
    const forged = asOwner(copy(owner));
    expect(() => inspectTemplateNativeOwner(forged)).toThrow(code('INVALID_OWNER'));
    await expect(readTemplateNativeOwner(forged)).rejects.toThrow(code('INVALID_OWNER'));
    expect(() => cancelTemplateNativeRead(forged)).toThrow(code('INVALID_OWNER'));
    expect(() => disposeTemplateNativeOwner(forged)).toThrow(code('INVALID_OWNER'));
  });

  it.each(copies)('lease 经 %s 复制不能授权读取或fresh', async (_name, copy) => {
    const owner = create();
    const lease = await readTemplateNativeOwner(owner);
    const forged = asLease(copy(lease));
    expect(() => requireTemplateNativeReadLease(owner, forged)).toThrow(code('INVALID_LEASE'));
    expect(() => assertTemplateNativeFreshRead(owner, forged, lease)).toThrow(
      code('INVALID_LEASE'),
    );
  });

  it.each([null, true, 1, 'owner', {}, Object.freeze({ kind: 'template-native-owner' })])(
    '伪造owner拒绝且不读取其公开字段 %j',
    (value) => {
      expect(() => inspectTemplateNativeOwner(asOwner(value))).toThrow(code('INVALID_OWNER'));
    },
  );

  it('WeakMap验证不触发传入假handle的getter/Proxy trap', async () => {
    const owner = create();
    const lease = await readTemplateNativeOwner(owner);
    const trap = vi.fn(() => {
      throw new Error('untrusted handle trap');
    });
    const fake = new Proxy({}, { get: trap, ownKeys: trap, getPrototypeOf: trap });
    expect(() => inspectTemplateNativeOwner(asOwner(fake))).toThrow(code('INVALID_OWNER'));
    expect(() => requireTemplateNativeReadLease(owner, asLease(fake))).toThrow(
      code('INVALID_LEASE'),
    );
    expect(() => requireTemplateNativeReadLease(asOwner(lease), lease)).toThrow(
      code('INVALID_OWNER'),
    );
    expect(() => requireTemplateNativeReadLease(owner, asLease(owner))).toThrow(
      code('INVALID_LEASE'),
    );
    expect(trap).not.toHaveBeenCalled();
  });

  it('跨owner的expected/fresh即使所有公开字段相同也拒绝', async () => {
    const first = create();
    const second = create();
    const expected = await readTemplateNativeOwner(first);
    const fresh = await readTemplateNativeOwner(second);
    expect(() => assertTemplateNativeFreshRead(first, expected, fresh)).toThrow(
      code('INVALID_LEASE'),
    );
    expect(() => assertTemplateNativeFreshRead(second, expected, fresh)).toThrow(
      code('INVALID_LEASE'),
    );
  });

  const contentChanges: ReadonlyArray<
    [string, (view: DocumentTemplateReadView) => Partial<DocumentTemplateReadView>]
  > = [
    ['caller-proof', () => ({ contentProofKey: 'opaque:changed' })],
    ['source', () => ({ source: 'synthetic-read-model' })],
    [
      'requirements',
      (view) => ({ requirements: { ...view.requirements, wordApi13: { status: 'unknown' } } }),
    ],
    [
      'desktop-requirements',
      (view) => ({
        requirements: { ...view.requirements, wordApiDesktop13: { status: 'known', value: false } },
      }),
    ],
    ['identity', () => ({ identity: { status: 'known', value: 'unproven' } })],
    ['revisions', () => ({ revisions: { status: 'known', value: 'TrackAll' } })],
    ['tables', () => ({ tables: { status: 'known', value: 1 } })],
    ['sections', () => ({ sections: { status: 'known', value: 2 } })],
    ['locations-order', (view) => ({ locations: [...view.locations].reverse() })],
    [
      'location-id',
      (view) => ({ locations: [{ ...view.locations[0]!, id: 'p:replaced' }, view.locations[1]!] }),
    ],
    [
      'location-index',
      (view) => ({ locations: [{ ...view.locations[0]!, index: 2 }, view.locations[1]!] }),
    ],
    [
      'pure-support',
      (view) => ({
        locations: [{ ...view.locations[0]!, pureSupport: 'unsupported' }, view.locations[1]!],
      }),
    ],
    [
      'carrier',
      (view) => ({
        locations: [{ ...view.locations[0]!, carrier: 'missing' }, view.locations[1]!],
      }),
    ],
    [
      'property-value',
      (view) => ({
        locations: [
          {
            ...view.locations[0]!,
            properties: {
              fontEastAsia: { status: 'known', value: '黑体', directOrigin: 'captured' },
            },
          },
          view.locations[1]!,
        ],
      }),
    ],
    [
      'property-origin',
      (view) => ({
        locations: [
          {
            ...view.locations[0]!,
            properties: {
              fontEastAsia: { status: 'known', value: '宋体', directOrigin: 'unproven' },
            },
          },
          view.locations[1]!,
        ],
      }),
    ],
    [
      'property-observation',
      (view) => ({
        locations: [
          {
            ...view.locations[0]!,
            properties: { fontEastAsia: { status: 'mixed', directOrigin: 'captured' } },
          },
          view.locations[1]!,
        ],
      }),
    ],
    [
      'section-value',
      (view) => ({
        locations: [
          view.locations[0]!,
          {
            ...view.locations[1]!,
            properties: {
              marginTop: {
                status: 'known',
                value: { unit: 'pt', value: 73 },
                directOrigin: 'captured',
              },
            },
          },
        ],
      }),
    ],
  ];

  it.each(contentChanges)(
    '完整安全字段 %s 漂移不能凭相同caller key冒充等值',
    async (_name, change) => {
      const owner = create(async (request) => {
        const original = fixture(request);
        return request.readSequence === 1 ? original : { ...original, ...change(original) };
      });
      const expected = await readTemplateNativeOwner(owner);
      const fresh = await readTemplateNativeOwner(owner);
      expect(() => assertTemplateNativeFreshRead(owner, expected, fresh)).toThrow(
        code('CONTENT_CHANGED'),
      );
    },
  );
});

describe('替换、取消、失效与异步晚到结果', () => {
  it.each(['resolve', 'reject'] as const)('被替换读取晚到%s不能覆盖新lease', async (settle) => {
    const run = queued();
    const old = outcome(readTemplateNativeOwner(run.owner));
    const current = readTemplateNativeOwner(run.owner);
    expect(run.requests[0]!.signal.aborted).toBe(true);
    run.pending[1]!.resolve(fixture(run.requests[1]!));
    const fresh = await current;
    if (settle === 'resolve') run.pending[0]!.resolve(fixture(run.requests[0]!));
    else run.pending[0]!.reject(new Error('late failure'));
    expect(await old).toMatchObject({ code: 'READ_REPLACED' });
    expect(requireTemplateNativeReadLease(run.owner, fresh).view.readSequence).toBe(2);
    expect(inspectTemplateNativeOwner(run.owner)).toMatchObject({
      state: 'observed',
      readSequence: 2,
    });
  });

  it('新读取开始时旧current立即失效，历史expected仅可用于后续fresh比较', async () => {
    const run = queued();
    const first = readTemplateNativeOwner(run.owner);
    run.pending[0]!.resolve(fixture(run.requests[0]!));
    const baseline = await first;
    const second = readTemplateNativeOwner(run.owner);
    expect(() => requireTemplateNativeReadLease(run.owner, baseline)).toThrow(code('STALE_LEASE'));
    run.pending[1]!.resolve(fixture(run.requests[1]!));
    const fresh = await second;
    expect(assertTemplateNativeFreshRead(run.owner, baseline, fresh).freshReadSequence).toBe(2);
    const third = readTemplateNativeOwner(run.owner);
    expect(() => assertTemplateNativeFreshRead(run.owner, baseline, fresh)).toThrow(
      code('STALE_LEASE'),
    );
    run.pending[2]!.resolve(fixture(run.requests[2]!));
    const latest = await third;
    expect(assertTemplateNativeFreshRead(run.owner, baseline, latest).freshReadSequence).toBe(3);
  });

  it.each(['resolve', 'reject'] as const)(
    '取消后晚到%s不发布；新读取仍可独立完成',
    async (settle) => {
      const run = queued();
      const old = outcome(readTemplateNativeOwner(run.owner));
      cancelTemplateNativeRead(run.owner);
      expect(run.requests[0]!.signal.aborted).toBe(true);
      expect(inspectTemplateNativeOwner(run.owner)).toMatchObject({
        state: 'blocked',
        reason: 'READ_CANCELLED',
        lifetimeGeneration: 0,
        hasCurrentLease: false,
      });
      const next = readTemplateNativeOwner(run.owner);
      run.pending[1]!.resolve(fixture(run.requests[1]!));
      const fresh = await next;
      if (settle === 'resolve') run.pending[0]!.resolve(fixture(run.requests[0]!));
      else run.pending[0]!.reject(new Error('late cancelled failure'));
      expect(await old).toMatchObject({ code: 'READ_CANCELLED' });
      expect(requireTemplateNativeReadLease(run.owner, fresh).view.readSequence).toBe(2);
    },
  );

  it('取消消费历史expected资格，即使后来内容相同也不能重用', async () => {
    const owner = create();
    const expected = await readTemplateNativeOwner(owner);
    cancelTemplateNativeRead(owner);
    expect(() => requireTemplateNativeReadLease(owner, expected)).toThrow(code('STALE_LEASE'));
    const fresh = await readTemplateNativeOwner(owner);
    expect(() => assertTemplateNativeFreshRead(owner, expected, fresh)).toThrow(
      code('STALE_LEASE'),
    );
    expect(inspectTemplateNativeOwner(owner).lifetimeGeneration).toBe(0);
  });

  it.each(['invalidate', 'dispose'] as const)(
    '%s先同步结束生命周期，旧lease不可复活',
    async (action) => {
      const run = queued();
      const old = outcome(readTemplateNativeOwner(run.owner));
      const cleanup = action === 'dispose' ? disposeTemplateNativeOwner(run.owner) : undefined;
      if (action === 'invalidate') invalidateTemplateNativeOwner(run.owner);
      expect(inspectTemplateNativeOwner(run.owner)).toMatchObject({
        state: action === 'dispose' ? 'disposed' : 'invalidated',
        lifetimeGeneration: 1,
        hasCurrentLease: false,
        hasInFlightRead: false,
      });
      expect(run.requests[0]!.signal.aborted).toBe(true);
      run.pending[0]!.resolve(fixture(run.requests[0]!));
      const expectedCode = action === 'dispose' ? 'OWNER_DISPOSED' : 'OWNER_INVALIDATED';
      expect(await old).toMatchObject({ code: expectedCode });
      await expect(readTemplateNativeOwner(run.owner)).rejects.toThrow(code(expectedCode));
      expect(() => cancelTemplateNativeRead(run.owner)).toThrow(code(expectedCode));
      await cleanup;
    },
  );

  it.each(['invalidate', 'dispose'] as const)(
    '终止后晚到reject也不能把%s改回blocked',
    async (action) => {
      const run = queued();
      const old = outcome(readTemplateNativeOwner(run.owner));
      if (action === 'invalidate') invalidateTemplateNativeOwner(run.owner);
      else await disposeTemplateNativeOwner(run.owner);
      run.pending[0]!.reject(new Error('late'));
      expect(await old).toMatchObject({
        code: action === 'dispose' ? 'OWNER_DISPOSED' : 'OWNER_INVALIDATED',
      });
      expect(inspectTemplateNativeOwner(run.owner).state).toBe(
        action === 'dispose' ? 'disposed' : 'invalidated',
      );
    },
  );

  it.each(['adapterSession', 'ownerId', 'lifetimeGeneration'] as const)(
    '%s漂移使owner永久失效',
    async (field) => {
      const owner = create(async (request) =>
        fixture(request, {
          [field]: field === 'lifetimeGeneration' ? request.lifetimeGeneration + 1 : 'different',
        }),
      );
      await expect(readTemplateNativeOwner(owner)).rejects.toThrow(code('DOCUMENT_IDENTITY_DRIFT'));
      expect(inspectTemplateNativeOwner(owner)).toMatchObject({
        state: 'invalidated',
        reason: 'DOCUMENT_IDENTITY_DRIFT',
        lifetimeGeneration: 1,
      });
      await expect(readTemplateNativeOwner(owner)).rejects.toThrow(code('DOCUMENT_IDENTITY_DRIFT'));
    },
  );

  it('响应序号错误只阻断当前读取，不接受调用方seq作为新鲜度', async () => {
    const owner = create(async (request) => fixture(request, { readSequence: 0 }));
    await expect(readTemplateNativeOwner(owner)).rejects.toThrow(code('READ_SEQUENCE_MISMATCH'));
    expect(inspectTemplateNativeOwner(owner)).toMatchObject({
      state: 'blocked',
      lifetimeGeneration: 0,
      readSequence: 1,
      hasCurrentLease: false,
    });
  });

  it('已完成lease在invalidate/dispose后均拒绝；新owner同内容不继承资格', async () => {
    const owner = create();
    const lease = await readTemplateNativeOwner(owner);
    invalidateTemplateNativeOwner(owner);
    expect(() => requireTemplateNativeReadLease(owner, lease)).toThrow(code('OWNER_INVALIDATED'));
    expect(() => assertTemplateNativeFreshRead(owner, lease, lease)).toThrow(
      code('OWNER_INVALIDATED'),
    );
    await disposeTemplateNativeOwner(owner);
    expect(() => requireTemplateNativeReadLease(owner, lease)).toThrow(code('OWNER_DISPOSED'));
    const other = create();
    const fresh = await readTemplateNativeOwner(other);
    expect(() => assertTemplateNativeFreshRead(other, lease, fresh)).toThrow(code('INVALID_LEASE'));
  });
});

describe('digest await 与同步重入边界', () => {
  it.each(['cancel', 'invalidate', 'dispose', 'replace'] as const)(
    'digest await期间%s阻止旧结果发布',
    async (action) => {
      const digest = deferred<ArrayBuffer>();
      const entered = deferred<void>();
      const realDigest = globalThis.crypto.subtle.digest.bind(globalThis.crypto.subtle);
      vi.spyOn(globalThis.crypto.subtle, 'digest')
        .mockImplementationOnce(() => {
          entered.resolve();
          return digest.promise;
        })
        .mockImplementation(realDigest);
      const owner = create();
      const old = outcome(readTemplateNativeOwner(owner));
      await entered.promise;
      let fresh: TemplateNativeReadLease | undefined;
      if (action === 'cancel') cancelTemplateNativeRead(owner);
      else if (action === 'invalidate') invalidateTemplateNativeOwner(owner);
      else if (action === 'dispose') await disposeTemplateNativeOwner(owner);
      else fresh = await readTemplateNativeOwner(owner);
      digest.resolve(new ArrayBuffer(32));
      const expectedCode = {
        cancel: 'READ_CANCELLED',
        invalidate: 'OWNER_INVALIDATED',
        dispose: 'OWNER_DISPOSED',
        replace: 'READ_REPLACED',
      }[action];
      expect(await old).toMatchObject({ code: expectedCode });
      if (fresh) expect(requireTemplateNativeReadLease(owner, fresh).view.readSequence).toBe(2);
      else expect(inspectTemplateNativeOwner(owner).hasCurrentLease).toBe(false);
    },
  );

  it('digest晚到失败不能把新结果改成CONTENT_KEY_FAILED', async () => {
    const digest = deferred<ArrayBuffer>();
    const entered = deferred<void>();
    const realDigest = globalThis.crypto.subtle.digest.bind(globalThis.crypto.subtle);
    vi.spyOn(globalThis.crypto.subtle, 'digest')
      .mockImplementationOnce(() => {
        entered.resolve();
        return digest.promise;
      })
      .mockImplementation(realDigest);
    const owner = create();
    const old = outcome(readTemplateNativeOwner(owner));
    await entered.promise;
    const fresh = await readTemplateNativeOwner(owner);
    digest.reject(new Error('obsolete hash failure'));
    expect(await old).toMatchObject({ code: 'READ_REPLACED' });
    expect(requireTemplateNativeReadLease(owner, fresh).state).toBe('observed');
    expect(inspectTemplateNativeOwner(owner).reason).toBe(null);
  });

  it('digest调用中的同步cancel也不能绕过await后检查', async () => {
    const digest = deferred<ArrayBuffer>();
    let owner!: TemplateNativeOwner;
    vi.spyOn(globalThis.crypto.subtle, 'digest').mockImplementationOnce(() => {
      cancelTemplateNativeRead(owner);
      return digest.promise;
    });
    owner = create();
    const old = outcome(readTemplateNativeOwner(owner));
    digest.resolve(new ArrayBuffer(32));
    expect(await old).toMatchObject({ code: 'READ_CANCELLED' });
    expect(inspectTemplateNativeOwner(owner).hasCurrentLease).toBe(false);
  });

  it.each(['cancel', 'invalidate', 'dispose', 'replace'] as const)(
    'parse的Proxy元操作同步%s后不能发布原观察',
    async (action) => {
      let owner!: TemplateNativeOwner;
      let fresh: Promise<TemplateNativeReadLease> | undefined;
      let calls = 0;
      const read = async (request: TemplateNativeReadRequest) => {
        const view = fixture(request);
        if (++calls > 1) return view;
        let once = false;
        return new Proxy(view, {
          ownKeys(target) {
            if (!once) {
              once = true;
              if (action === 'cancel') cancelTemplateNativeRead(owner);
              else if (action === 'invalidate') invalidateTemplateNativeOwner(owner);
              else if (action === 'dispose') void disposeTemplateNativeOwner(owner);
              else fresh = readTemplateNativeOwner(owner);
            }
            return Reflect.ownKeys(target);
          },
        });
      };
      owner = create(read);
      const expectedCode = {
        cancel: 'READ_CANCELLED',
        invalidate: 'OWNER_INVALIDATED',
        dispose: 'OWNER_DISPOSED',
        replace: 'READ_REPLACED',
      }[action];
      await expect(readTemplateNativeOwner(owner)).rejects.toThrow(
        code(expectedCode as TemplateNativeStateErrorCode),
      );
      if (fresh) {
        const lease = await fresh;
        expect(requireTemplateNativeReadLease(owner, lease).view.readSequence).toBe(2);
      } else expect(inspectTemplateNativeOwner(owner).hasCurrentLease).toBe(false);
    },
  );

  it('嵌套Proxy重入新读取后抛错不能覆盖新读取状态', async () => {
    let owner!: TemplateNativeOwner;
    let fresh!: Promise<TemplateNativeReadLease>;
    let calls = 0;
    owner = create(async (request) => {
      const view = fixture(request);
      if (++calls > 1) return view;
      return {
        ...view,
        requirements: new Proxy(view.requirements, {
          ownKeys() {
            fresh = readTemplateNativeOwner(owner);
            throw new Error('trap after replacement');
          },
        }),
      };
    });
    await expect(readTemplateNativeOwner(owner)).rejects.toThrow(code('READ_REPLACED'));
    const lease = await fresh;
    expect(requireTemplateNativeReadLease(owner, lease).state).toBe('observed');
  });

  it('port同步取消后再返回或throw都不会写回blocked失败原因', async () => {
    for (const throws of [false, true]) {
      let owner!: TemplateNativeOwner;
      owner = create(async (request) => {
        cancelTemplateNativeRead(owner);
        if (throws) throw new Error('after cancellation');
        return fixture(request);
      });
      await expect(readTemplateNativeOwner(owner)).rejects.toThrow(code('READ_CANCELLED'));
      expect(inspectTemplateNativeOwner(owner).reason).toBe('READ_CANCELLED');
    }
  });

  it('替换的abort listener重入第三次读取，第二次不能调用port或抢回状态', async () => {
    const first = deferred<unknown>();
    const requests: TemplateNativeReadRequest[] = [];
    let owner!: TemplateNativeOwner;
    let third!: Promise<TemplateNativeReadLease>;
    owner = create((request) => {
      requests.push(request);
      if (request.readSequence === 1) {
        request.signal.addEventListener('abort', () => {
          third = readTemplateNativeOwner(owner);
        });
        return first.promise;
      }
      return Promise.resolve(fixture(request));
    });
    const old = outcome(readTemplateNativeOwner(owner));
    const second = outcome(readTemplateNativeOwner(owner));
    const latest = await third;
    expect(requests.map((request) => request.readSequence)).toEqual([1, 3]);
    expect(await second).toMatchObject({ code: 'READ_REPLACED' });
    first.resolve(fixture(requests[0]!));
    expect(await old).toMatchObject({ code: 'READ_REPLACED' });
    expect(requireTemplateNativeReadLease(owner, latest).view.readSequence).toBe(3);
  });

  it('取消先清空状态再调用abort listener，重入的新读取保留所有权', async () => {
    const first = deferred<unknown>();
    let owner!: TemplateNativeOwner;
    let latest!: Promise<TemplateNativeReadLease>;
    let request1!: TemplateNativeReadRequest;
    owner = create((request) => {
      if (request.readSequence === 1) {
        request1 = request;
        request.signal.addEventListener('abort', () => {
          expect(inspectTemplateNativeOwner(owner)).toMatchObject({
            reason: 'READ_CANCELLED',
            hasInFlightRead: false,
          });
          latest = readTemplateNativeOwner(owner);
        });
        return first.promise;
      }
      return Promise.resolve(fixture(request));
    });
    const old = outcome(readTemplateNativeOwner(owner));
    cancelTemplateNativeRead(owner);
    const fresh = await latest;
    first.resolve(fixture(request1));
    expect(await old).toMatchObject({ code: 'READ_CANCELLED' });
    expect(requireTemplateNativeReadLease(owner, fresh).view.readSequence).toBe(2);
  });
});

describe('失败隔离与先失效后best-effort释放', () => {
  it.each(['reject', 'throw', 'invalid-view'] as const)(
    '当前%s只阻断此流，不释放其他功能资源或改写标题凭据',
    async (failure) => {
      const titleReceipt = { id: 'existing-title-receipt', canUndo: true, original: '<w:p/>' };
      const before = structuredClone(titleReceipt);
      const cleanup = vi.fn();
      const owner = createTemplateNativeOwner(binding, {
        read: () => {
          if (failure === 'throw') throw new Error('sync read failed');
          if (failure === 'reject') return Promise.reject(new Error('async read failed'));
          return Promise.resolve({ nativeVerified: true });
        },
        cleanup,
      });
      const reason = failure === 'invalid-view' ? 'READ_VIEW_INVALID' : 'READ_FAILED';
      await expect(readTemplateNativeOwner(owner)).rejects.toThrow(code(reason));
      expect(inspectTemplateNativeOwner(owner)).toMatchObject({
        state: 'blocked',
        reason,
        hasCurrentLease: false,
      });
      expect(cleanup).not.toHaveBeenCalled();
      expect(titleReceipt).toEqual(before);
    },
  );

  it('当前digest失败明确blocked，不能使用调用方proof key回退', async () => {
    vi.spyOn(globalThis.crypto.subtle, 'digest').mockRejectedValueOnce(
      new Error('hash unavailable'),
    );
    const owner = create();
    await expect(readTemplateNativeOwner(owner)).rejects.toThrow(code('CONTENT_KEY_FAILED'));
    expect(inspectTemplateNativeOwner(owner)).toMatchObject({
      state: 'blocked',
      reason: 'CONTENT_KEY_FAILED',
      hasCurrentLease: false,
    });
  });

  it('只读失败后可新读，同一owner生命周期不被失败假复用为已完成lease', async () => {
    let attempts = 0;
    const owner = create(async (request) => {
      if (++attempts === 1) throw new Error('temporary');
      return fixture(request);
    });
    await expect(readTemplateNativeOwner(owner)).rejects.toThrow(code('READ_FAILED'));
    const lease = await readTemplateNativeOwner(owner);
    expect(requireTemplateNativeReadLease(owner, lease).view).toMatchObject({
      readSequence: 2,
      lifetimeGeneration: 0,
    });
  });

  it('dispose在cleanup执行前同步废除lease，重复与cleanup重入只释放一次', async () => {
    let owner!: TemplateNativeOwner;
    let lease!: TemplateNativeReadLease;
    let reentrant!: Promise<void>;
    const cleanup = vi.fn(() => {
      expect(inspectTemplateNativeOwner(owner)).toMatchObject({
        state: 'disposed',
        hasCurrentLease: false,
        cleanupState: 'pending',
      });
      expect(() => requireTemplateNativeReadLease(owner, lease)).toThrow(code('OWNER_DISPOSED'));
      reentrant = disposeTemplateNativeOwner(owner);
    });
    owner = createTemplateNativeOwner(binding, {
      read: async (request) => fixture(request),
      cleanup,
    });
    lease = await readTemplateNativeOwner(owner);
    const completion = disposeTemplateNativeOwner(owner);
    expect(inspectTemplateNativeOwner(owner).state).toBe('disposed');
    expect(reentrant).toBe(completion);
    expect(disposeTemplateNativeOwner(owner)).toBe(completion);
    await completion;
    expect(cleanup).toHaveBeenCalledTimes(1);
    expect(inspectTemplateNativeOwner(owner).cleanupState).toBe('completed');
    invalidateTemplateNativeOwner(owner);
    expect(inspectTemplateNativeOwner(owner)).toMatchObject({
      state: 'disposed',
      lifetimeGeneration: 1,
    });
  });

  it.each(['throw', 'reject'] as const)(
    'cleanup %s不会恢复owner或拒绝best-effort完成promise',
    async (failure) => {
      let owner!: TemplateNativeOwner;
      const cleanup = vi.fn(() => {
        expect(inspectTemplateNativeOwner(owner).state).toBe('disposed');
        if (failure === 'throw') throw new Error('untrack failed');
        return Promise.reject(new Error('async untrack failed'));
      });
      owner = createTemplateNativeOwner(binding, {
        read: async (request) => fixture(request),
        cleanup,
      });
      const lease = await readTemplateNativeOwner(owner);
      await expect(disposeTemplateNativeOwner(owner)).resolves.toBeUndefined();
      expect(inspectTemplateNativeOwner(owner)).toMatchObject({
        state: 'disposed',
        cleanupState: 'failed',
      });
      expect(() => requireTemplateNativeReadLease(owner, lease)).toThrow(code('OWNER_DISPOSED'));
      await expect(readTemplateNativeOwner(owner)).rejects.toThrow(code('OWNER_DISPOSED'));
      const other = create();
      const fresh = await readTemplateNativeOwner(other);
      expect(requireTemplateNativeReadLease(other, fresh).state).toBe('observed');
    },
  );

  it('cleanup直接返回重入dispose的同一个完成promise时不会自等死锁', async () => {
    let owner!: TemplateNativeOwner;
    const cleanup = vi.fn(() => disposeTemplateNativeOwner(owner));
    owner = createTemplateNativeOwner(binding, {
      read: async (request) => fixture(request),
      cleanup,
    });
    await expect(disposeTemplateNativeOwner(owner)).resolves.toBeUndefined();
    expect(cleanup).toHaveBeenCalledTimes(1);
    expect(inspectTemplateNativeOwner(owner)).toMatchObject({
      state: 'disposed',
      cleanupState: 'failed',
    });
  });

  it('cleanup await期间仍为同步disposed，失败只更新终态诊断', async () => {
    const release = deferred<void>();
    const owner = createTemplateNativeOwner(binding, {
      read: async (request) => fixture(request),
      cleanup: () => release.promise,
    });
    const lease = await readTemplateNativeOwner(owner);
    const completion = disposeTemplateNativeOwner(owner);
    expect(inspectTemplateNativeOwner(owner)).toMatchObject({
      state: 'disposed',
      cleanupState: 'pending',
    });
    expect(() => requireTemplateNativeReadLease(owner, lease)).toThrow(code('OWNER_DISPOSED'));
    release.reject(new Error('late cleanup failure'));
    await completion;
    expect(inspectTemplateNativeOwner(owner)).toMatchObject({
      state: 'disposed',
      cleanupState: 'failed',
    });
  });

  it('dispose先废除状态再触发abort listener，listener也不能重开owner', async () => {
    const pending = deferred<unknown>();
    let owner!: TemplateNativeOwner;
    let retry!: Promise<unknown>;
    let request1!: TemplateNativeReadRequest;
    owner = create((request) => {
      request1 = request;
      request.signal.addEventListener('abort', () => {
        expect(inspectTemplateNativeOwner(owner).state).toBe('disposed');
        retry = outcome(readTemplateNativeOwner(owner));
      });
      return pending.promise;
    });
    const old = outcome(readTemplateNativeOwner(owner));
    await disposeTemplateNativeOwner(owner);
    expect(await retry).toMatchObject({ code: 'OWNER_DISPOSED' });
    pending.resolve(fixture(request1));
    expect(await old).toMatchObject({ code: 'OWNER_DISPOSED' });
    expect(inspectTemplateNativeOwner(owner).state).toBe('disposed');
  });

  it('invalidate本身不调用cleanup，随后dispose可以唯一释放', async () => {
    const cleanup = vi.fn();
    const owner = createTemplateNativeOwner(binding, {
      read: async (request) => fixture(request),
      cleanup,
    });
    invalidateTemplateNativeOwner(owner);
    invalidateTemplateNativeOwner(owner);
    expect(inspectTemplateNativeOwner(owner).lifetimeGeneration).toBe(1);
    expect(cleanup).not.toHaveBeenCalled();
    await disposeTemplateNativeOwner(owner);
    expect(cleanup).toHaveBeenCalledTimes(1);
    expect(inspectTemplateNativeOwner(owner)).toMatchObject({
      state: 'disposed',
      lifetimeGeneration: 2,
    });
  });

  it('错误含固定代码，不把调用方正文、名称或底层失败对象复制进消息', async () => {
    const secret = 'private document content';
    const owner = create(async () => {
      throw new Error(secret);
    });
    const result = await outcome(readTemplateNativeOwner(owner));
    expect(result).toBeInstanceOf(TemplateNativeStateError);
    expect(String(result)).not.toContain(secret);
    expect(result).toMatchObject({ code: 'READ_FAILED' });
  });
});
