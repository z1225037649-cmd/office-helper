import { createHash, webcrypto } from 'node:crypto';
import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  documentTemplateReadContentKey,
  parseDocumentTemplateReadView,
  type DocumentTemplateReadView,
  type NativeTemplateLocationView,
  type NativeTemplatePropertyObservation,
  type TemplateNativeReadStatus,
} from './template-native-contract';

function paragraph() {
  return {
    kind: 'paragraph',
    index: 0,
    id: 'paragraph-0',
    pureSupport: 'supported',
    carrier: 'unverified-terminal-boundary',
    properties: {
      fontLatin: { status: 'known', value: 'Synthetic Latin', directOrigin: 'captured' },
      fontEastAsia: { status: 'known', value: 'Synthetic CJK', directOrigin: 'absent' },
      fontSize: { status: 'known', value: { unit: 'pt', value: 11.5 }, directOrigin: 'unproven' },
      lineSpacing: {
        status: 'known',
        value: { mode: 'exact', unit: 'pt', value: 21 },
        directOrigin: 'captured',
      },
      alignment: { status: 'known', value: 'both', directOrigin: 'captured' },
    },
  };
}

function section() {
  return {
    kind: 'section',
    index: 0,
    id: 'section-0',
    pureSupport: 'supported',
    carrier: 'not-applicable',
    properties: Object.fromEntries(
      [
        'marginTop',
        'marginRight',
        'marginBottom',
        'marginLeft',
        'headerDistance',
        'footerDistance',
      ].map((property, index) => [
        property,
        { status: 'known', value: { unit: 'pt', value: index }, directOrigin: 'captured' },
      ]),
    ),
  };
}

/** Synthetic caller observations, never proof of a native read or unit defaults. */
function specimen() {
  return {
    kind: 'document-template-native-read-view',
    nativeVerified: false,
    writePermission: false,
    restorePermission: false,
    source: 'synthetic-read-model',
    adapterSession: 'adapter-session-1',
    ownerId: 'owner-1',
    lifetimeGeneration: 0,
    contentProofKey: 'opaque:content-1',
    readSequence: 0,
    diagnosticName: 'Synthetic caller view',
    requirements: {
      wordApi13: { status: 'known', value: true },
      wordApiDesktop13: { status: 'known', value: true },
    },
    identity: { status: 'known', value: 'unproven' },
    revisions: { status: 'known', value: 'Off' },
    tables: { status: 'known', value: 0 },
    sections: { status: 'known', value: 1 },
    locations: [paragraph(), section()],
  };
}

function withParagraph(properties: Record<string, unknown>) {
  return { ...specimen(), locations: [{ ...paragraph(), properties }] };
}

function withSectionPoint(property: string, value: number) {
  return {
    ...specimen(),
    locations: [
      {
        ...section(),
        properties: {
          [property]: { status: 'known', value: { unit: 'pt', value }, directOrigin: 'captured' },
        },
      },
    ],
  };
}

function reverseKeys(input: unknown): unknown {
  if (Array.isArray(input)) return input.map(reverseKeys);
  if (!input || typeof input !== 'object') return input;
  return Object.fromEntries(
    Object.entries(input)
      .reverse()
      .map(([key, value]) => [key, reverseKeys(value)]),
  );
}

function expectDeepFrozen(input: unknown): void {
  if (!input || typeof input !== 'object') return;
  expect(Object.isFrozen(input)).toBe(true);
  for (const value of Object.values(input)) expectDeepFrozen(value);
}

afterEach(() => vi.unstubAllGlobals());

describe('serializable document template native read view', () => {
  it('binds the mark, text font and run count to a mixed observation and the content key', async () => {
    const origins = { mark: '仿宋_GB2312', text: '黑体', runCount: 5 };
    const mixed = {
      ...paragraph(),
      properties: { fontEastAsia: { status: 'mixed', directOrigin: 'unproven' } },
      eastAsiaOrigins: origins,
    };
    const input = { ...specimen(), locations: [mixed] };
    const parsed = parseDocumentTemplateReadView(input);
    expectDeepFrozen(parsed);
    const key = await documentTemplateReadContentKey(parsed);
    for (const change of [{ mark: '仿宋' }, { text: '宋体' }, { runCount: 4 }]) {
      const other = {
        ...input,
        locations: [{ ...mixed, eastAsiaOrigins: { ...origins, ...change } }],
      };
      expect(await documentTemplateReadContentKey(other)).not.toEqual(key);
    }
    for (const change of [
      { mark: '黑体' },
      { text: '  黑体' },
      { text: '\ud800' },
      { runCount: 0 },
      { runCount: 2.5 },
      { runCount: 25001 },
      { field: 'extra' },
    ]) {
      expect(() =>
        parseDocumentTemplateReadView({
          ...input,
          locations: [{ ...mixed, eastAsiaOrigins: { ...origins, ...change } }],
        }),
      ).toThrow();
    }
    for (const item of [
      paragraph(),
      section(),
      { ...mixed, properties: { fontEastAsia: { status: 'mixed', directOrigin: 'captured' } } },
    ]) {
      expect(() =>
        parseDocumentTemplateReadView({
          ...input,
          locations: [{ ...item, eastAsiaOrigins: origins }],
        }),
      ).toThrow();
    }
    origins.mark = '改动';
    expect(parsed.locations[0]?.eastAsiaOrigins?.mark).toBe('仿宋_GB2312');
  });
  it('detaches, deeply freezes and round-trips all explicit paragraph and section values', () => {
    const input = specimen();
    const parsed = parseDocumentTemplateReadView(input);
    expect(parsed).toEqual(input);
    expect(parsed).not.toBe(input);
    expect(parsed.requirements).not.toBe(input.requirements);
    expect(parsed.locations).not.toBe(input.locations);
    expect(parsed.locations[0]!.properties).not.toBe(input.locations[0]!.properties);
    expectDeepFrozen(parsed);
    expect(parseDocumentTemplateReadView(JSON.parse(JSON.stringify(parsed)))).toEqual(parsed);
    input.requirements.wordApi13.value = false;
    input.locations[0]!.properties.fontSize!.value.value = 55;
    expect(parsed.requirements.wordApi13).toEqual({ status: 'known', value: true });
    expect(parsed.locations[0]!.properties.fontSize).toEqual({
      status: 'known',
      value: { unit: 'pt', value: 11.5 },
      directOrigin: 'unproven',
    });
    expect(() => Reflect.set(parsed, 'ownerId', 'mutated')).not.toThrow();
    expect(Reflect.set(parsed.locations[0]!.properties, 'alignment', {})).toBe(false);
    expect(parsed.ownerId).toBe('owner-1');
  });

  it('accepts null-prototype data records while returning detached ordinary JSON data', () => {
    const input = Object.assign(Object.create(null) as object, specimen());
    expect(parseDocumentTemplateReadView(input)).toEqual(specimen());
  });

  it('preserves exact labels, zero counts and sparse indexes without inferring coverage', () => {
    const input = {
      ...specimen(),
      adapterSession: ' session ',
      ownerId: ' owner ',
      sections: { status: 'known', value: 0 },
      locations: [{ ...paragraph(), index: Number.MAX_SAFE_INTEGER, id: ' location ' }],
    };
    const parsed = parseDocumentTemplateReadView(input);
    expect(parsed.adapterSession).toBe(' session ');
    expect(parsed.ownerId).toBe(' owner ');
    expect(parsed.tables).toEqual({ status: 'known', value: 0 });
    expect(parsed.sections).toEqual({ status: 'known', value: 0 });
    expect(parsed.locations[0]!.index).toBe(Number.MAX_SAFE_INTEGER);
    expect(parsed.locations[0]!.id).toBe(' location ');
    expect(parseDocumentTemplateReadView({ ...input, locations: [] }).locations).toEqual([]);
  });

  it.each(['wordApi13', 'wordApiDesktop13'])(
    'preserves false, unknown and failure for %s without treating them as unavailable defaults',
    (property) => {
      for (const observation of [
        { status: 'known', value: false },
        { status: 'unknown' },
        { status: 'failure', reason: 'unsupported-api' },
      ]) {
        const input = specimen();
        const parsed = parseDocumentTemplateReadView({
          ...input,
          requirements: { ...input.requirements, [property]: observation },
        });
        expect(parsed.requirements[property as keyof typeof parsed.requirements]).toEqual(
          observation,
        );
      }
    },
  );

  it.each(['identity', 'revisions', 'tables', 'sections'])(
    'preserves unknown and every failure reason for %s',
    (property) => {
      for (const status of [
        { status: 'unknown' },
        ...['unsupported-api', 'native-read-failed', 'invalid-native-return', 'unproven'].map(
          (reason) => ({ status: 'failure', reason }),
        ),
      ]) {
        const parsed = parseDocumentTemplateReadView({ ...specimen(), [property]: status });
        expect(parsed[property as 'identity' | 'revisions' | 'tables' | 'sections']).toEqual(
          status,
        );
      }
    },
  );

  it('retains native-looking claims while withholding all native and write authority', () => {
    const parsed = parseDocumentTemplateReadView({
      ...specimen(),
      source: 'office-word-native-observation',
      identity: { status: 'known', value: 'tracked-anchor-observed' },
      contentProofKey: `sha256:${'a'.repeat(64)}`,
    });
    expect(parsed.source).toBe('office-word-native-observation');
    expect(parsed.identity).toEqual({ status: 'known', value: 'tracked-anchor-observed' });
    expect(parsed.nativeVerified).toBe(false);
    expect(parsed.writePermission).toBe(false);
    expect(parsed.restorePermission).toBe(false);
    for (const field of ['plan', 'writer', 'capability', 'nativeOwner', 'execute', 'restore'])
      expect(parsed).not.toHaveProperty(field);
  });

  it.each(['Off', 'TrackAll', 'TrackMineOnly'])('accepts explicit revision mode %s', (value) => {
    expect(
      parseDocumentTemplateReadView({ ...specimen(), revisions: { status: 'known', value } })
        .revisions,
    ).toEqual({ status: 'known', value });
  });

  it('retains large observed counts without claiming the document fits the location budget', () => {
    const parsed = parseDocumentTemplateReadView({
      ...specimen(),
      tables: { status: 'known', value: Number.MAX_SAFE_INTEGER },
      sections: { status: 'known', value: 1501 },
    });
    expect(parsed.tables).toEqual({ status: 'known', value: Number.MAX_SAFE_INTEGER });
    expect(parsed.sections).toEqual({ status: 'known', value: 1501 });
  });

  it.each(['captured', 'absent', 'unproven'])(
    'preserves known, mixed and unavailable independently of %s direct origin',
    (directOrigin) => {
      for (const observation of [
        { status: 'known', value: 'Synthetic Latin', directOrigin },
        { status: 'mixed', directOrigin },
        { status: 'unavailable', reason: 'native-read-failed', directOrigin },
      ]) {
        const parsed = parseDocumentTemplateReadView(withParagraph({ fontLatin: observation }));
        expect(parsed.locations[0]!.properties.fontLatin).toEqual(observation);
        expectDeepFrozen(parsed);
      }
    },
  );

  it.each([
    { mode: 'multiple', value: 1.5 },
    { mode: 'atLeast', unit: 'pt', value: 12.5 },
    { mode: 'exact', unit: 'pt', value: 17.25 },
  ])('preserves explicit read-side line spacing %#', (value) => {
    const observation = { status: 'known', value, directOrigin: 'captured' };
    expect(
      parseDocumentTemplateReadView(withParagraph({ lineSpacing: observation })).locations[0]!
        .properties.lineSpacing,
    ).toEqual(observation);
  });

  it.each(['supported', 'unsupported', 'unknown'])(
    'preserves explicit pure support %s with no write grant',
    (pureSupport) => {
      const parsed = parseDocumentTemplateReadView({
        ...specimen(),
        locations: [{ ...paragraph(), pureSupport }],
      });
      expect(parsed.locations[0]!.pureSupport).toBe(pureSupport);
      expect(parsed.writePermission).toBe(false);
    },
  );

  it.each(['unknown', 'missing', 'unverified-terminal-boundary'])(
    'preserves paragraph carrier %s without proving it is writable',
    (carrier) => {
      const parsed = parseDocumentTemplateReadView({
        ...specimen(),
        locations: [{ ...paragraph(), carrier, properties: {} }],
      });
      expect(parsed.locations[0]!.carrier).toBe(carrier);
      expect(parsed.locations[0]!.properties).toEqual({});
    },
  );

  it('bounds the combined location list at 1500, including sections', () => {
    const locations = Array.from({ length: 1499 }, (_, index) => ({
      ...paragraph(),
      index,
      id: `p-${index}`,
      properties: {},
    }));
    const input = { ...specimen(), locations: [...locations, section()] };
    expect(parseDocumentTemplateReadView(input).locations).toHaveLength(1500);
    expect(() =>
      parseDocumentTemplateReadView({
        ...input,
        locations: [...input.locations, { ...paragraph(), index: 1499, id: 'p-1499' }],
      }),
    ).toThrow(/bounded data array/u);
  });

  it.each([{ ...paragraph(), id: 'second-id' }, { ...paragraph(), index: 1 }, paragraph()])(
    'rejects duplicate kind-local location indexes or identities %#',
    (duplicate) => {
      expect(() =>
        parseDocumentTemplateReadView({ ...specimen(), locations: [paragraph(), duplicate] }),
      ).toThrow(/duplicate location/u);
    },
  );

  it('keeps paragraph and section identity/index namespaces separate', () => {
    expect(
      parseDocumentTemplateReadView({
        ...specimen(),
        locations: [paragraph(), { ...section(), id: paragraph().id }],
      }).locations,
    ).toHaveLength(2);
  });

  it.each(['nativeVerified', 'writePermission', 'restorePermission'])(
    'requires explicit false for %s without inferring it from source labels',
    (field) => {
      for (const value of [true, null, 0, 'false', undefined])
        expect(() => parseDocumentTemplateReadView({ ...specimen(), [field]: value })).toThrow(
          TypeError,
        );
      const missing: Record<string, unknown> = specimen();
      delete missing[field];
      expect(() => parseDocumentTemplateReadView(missing)).toThrow(/missing required/u);
    },
  );

  it.each([
    '',
    'opaque:',
    `opaque:${'x'.repeat(81)}`,
    'opaque:has space',
    'opaque:has/slash',
    `sha256:${'a'.repeat(63)}`,
    `sha256:${'a'.repeat(65)}`,
    `sha256:${'A'.repeat(64)}`,
    `sha256:${'g'.repeat(64)}`,
    'full-structural-fingerprint-with-document-content',
    null,
  ])('rejects malformed or unbounded content proof label %#', (contentProofKey) => {
    expect(() => parseDocumentTemplateReadView({ ...specimen(), contentProofKey })).toThrow(
      /bounded proof label/u,
    );
  });

  it.each(['\n', '\r', '\r\n', '\u2028', '\u2029'])(
    'rejects trailing line terminators instead of accepting a regex end-of-line match %#',
    (suffix) => {
      for (const proof of ['opaque:x', `sha256:${'a'.repeat(64)}`])
        expect(() =>
          parseDocumentTemplateReadView({ ...specimen(), contentProofKey: `${proof}${suffix}` }),
        ).toThrow(/bounded proof label/u);
    },
  );

  it.each(['opaque:x', `opaque:${'_-aA09'.repeat(13)}`, `sha256:${'0123456789abcdef'.repeat(4)}`])(
    'accepts bounded proof syntax without authenticating its claim %#',
    (contentProofKey) => {
      expect(
        parseDocumentTemplateReadView({ ...specimen(), contentProofKey }).contentProofKey,
      ).toBe(contentProofKey);
    },
  );

  it.each(['adapterSession', 'ownerId', 'diagnosticName'])(
    'rejects empty, oversized and non-string %s labels',
    (field) => {
      for (const value of ['', '   ', 'x'.repeat(201), 1, undefined])
        expect(() => parseDocumentTemplateReadView({ ...specimen(), [field]: value })).toThrow(
          TypeError,
        );
    },
  );

  it.each([-1, 1.2, Number.MAX_SAFE_INTEGER + 1, Number.NaN, Number.POSITIVE_INFINITY, '0', null])(
    'rejects invalid generation, sequence, count and location index %#',
    (value) => {
      for (const field of ['lifetimeGeneration', 'readSequence'])
        expect(() => parseDocumentTemplateReadView({ ...specimen(), [field]: value })).toThrow(
          /safe integer/u,
        );
      for (const field of ['tables', 'sections'])
        expect(() =>
          parseDocumentTemplateReadView({
            ...specimen(),
            [field]: { status: 'known', value },
          }),
        ).toThrow(/safe integer/u);
      expect(() =>
        parseDocumentTemplateReadView({
          ...specimen(),
          locations: [{ ...paragraph(), index: value }],
        }),
      ).toThrow(/safe integer/u);
    },
  );

  it.each([
    undefined,
    null,
    [],
    {},
    { status: 'known' },
    { status: 'known', value: true, reason: 'unproven' },
    { status: 'unknown', value: false },
    { status: 'unknown', reason: 'unproven' },
    { status: 'failure' },
    { status: 'failure', reason: 'unproven', value: false },
    { status: 'failure', reason: 'arbitrary' },
    { status: 'unavailable', reason: 'unproven' },
    { status: 'mixed' },
    { status: 'known', value: 'true' },
    { status: 'known', value: 1 },
  ])('rejects malformed requirement read status %#', (wordApi13) => {
    const input = specimen();
    expect(() =>
      parseDocumentTemplateReadView({
        ...input,
        requirements: { ...input.requirements, wordApi13 },
      }),
    ).toThrow(TypeError);
  });

  it.each([
    ['kind', 'native-plan'],
    ['source', 'native-verified'],
    ['requirements', {}],
    ['identity', { status: 'known', value: 'verified' }],
    ['revisions', { status: 'known', value: 'off' }],
    ['locations', undefined],
  ])('rejects invalid root %s data', (field, value) => {
    expect(() =>
      parseDocumentTemplateReadView({ ...specimen(), [field as string]: value }),
    ).toThrow(TypeError);
  });

  it.each([
    { kind: 'table' },
    { id: '' },
    { id: 'x'.repeat(201) },
    { pureSupport: true },
    { carrier: 'not-applicable' },
    { carrier: 'verified' },
    { properties: { marginTop: { status: 'mixed', directOrigin: 'unproven' } } },
  ])('rejects invalid paragraph location fields %#', (patch) => {
    expect(() =>
      parseDocumentTemplateReadView({
        ...specimen(),
        locations: [{ ...paragraph(), ...patch }],
      }),
    ).toThrow(TypeError);
  });

  it.each(['unknown', 'missing', 'unverified-terminal-boundary'])(
    'rejects section carrier %s rather than treating paragraph carrier semantics as section proof',
    (carrier) => {
      expect(() =>
        parseDocumentTemplateReadView({
          ...specimen(),
          locations: [{ ...section(), carrier }],
        }),
      ).toThrow(TypeError);
    },
  );

  it('rejects paragraph-only properties on sections', () => {
    expect(() =>
      parseDocumentTemplateReadView({
        ...specimen(),
        locations: [{ ...section(), properties: paragraph().properties }],
      }),
    ).toThrow(TypeError);
  });

  it.each([
    undefined,
    {},
    { status: 'known', value: 'Synthetic Latin' },
    { status: 'known', value: 'Synthetic Latin', directOrigin: 'native-verified' },
    { status: 'known', directOrigin: 'captured' },
    { status: 'known', value: 'Synthetic Latin', reason: 'unproven', directOrigin: 'captured' },
    { status: 'mixed', value: 'Synthetic Latin', directOrigin: 'captured' },
    { status: 'mixed', reason: 'unproven', directOrigin: 'captured' },
    { status: 'unavailable', directOrigin: 'captured' },
    { status: 'unavailable', reason: 'unexpected', directOrigin: 'captured' },
    { status: 'unavailable', reason: 'unproven', value: 'x', directOrigin: 'captured' },
    { status: 'unknown', directOrigin: 'captured' },
  ])('rejects malformed property observation %#', (fontLatin) => {
    expect(() => parseDocumentTemplateReadView(withParagraph({ fontLatin }))).toThrow(TypeError);
  });

  it.each([
    ['fontLatin', ' '],
    ['fontEastAsia', false],
    ['fontSize', { unit: 'pt', value: 0 }],
    ['fontSize', { unit: 'px', value: 12 }],
    ['lineSpacing', { mode: 'multiple', unit: 'pt', value: 1.5 }],
    ['lineSpacing', { mode: 'exact', unit: 'pt', value: Number.POSITIVE_INFINITY }],
    ['alignment', 'justify'],
  ])('rejects malformed explicit known property %s', (property, value) => {
    expect(() =>
      parseDocumentTemplateReadView(
        withParagraph({
          [property as string]: { status: 'known', value, directOrigin: 'captured' },
        }),
      ),
    ).toThrow(TypeError);
  });

  it('rejects unknown fields at every record layer', () => {
    const input = specimen();
    for (const changed of [
      { ...input, approved: true },
      { ...input, requirements: { ...input.requirements, approved: true } },
      {
        ...input,
        requirements: {
          ...input.requirements,
          wordApi13: { ...input.requirements.wordApi13, approved: true },
        },
      },
      { ...input, identity: { ...input.identity, approved: true } },
      { ...input, locations: [{ ...paragraph(), approved: true }] },
      withParagraph({ unknown: { status: 'mixed', directOrigin: 'unproven' } }),
      withParagraph({ fontLatin: { ...paragraph().properties.fontLatin, approved: true } }),
      withParagraph({
        fontSize: {
          status: 'known',
          value: { unit: 'pt', value: 12, approved: true },
          directOrigin: 'captured',
        },
      }),
    ])
      expect(() => parseDocumentTemplateReadView(changed)).toThrow(/unknown or non-data key/u);
  });

  it('does not call getters while rejecting accessor, hidden, symbol and inherited records', () => {
    let reads = 0;
    const accessor = {
      ...specimen(),
      get ownerId() {
        reads += 1;
        return 'unexpected getter';
      },
    };
    const nested = {
      get unit() {
        reads += 1;
        return 'pt';
      },
      value: 12,
    };
    const nestedView = withParagraph({
      fontSize: { status: 'known', value: nested, directOrigin: 'captured' },
    });
    for (const input of [
      accessor,
      nestedView,
      Object.defineProperty(specimen(), 'hidden', { value: true }),
      { ...specimen(), [Symbol('hidden')]: true },
      Object.assign(Object.create({ approved: true }) as object, specimen()),
    ])
      expect(() => parseDocumentTemplateReadView(input)).toThrow(TypeError);
    expect(reads).toBe(0);
  });

  it('rejects sparse, accessor-backed and extra-field location arrays without entry getters', () => {
    let reads = 0;
    const accessor: unknown[] = [];
    Object.defineProperty(accessor, '0', {
      enumerable: true,
      get() {
        reads += 1;
        return paragraph();
      },
    });
    const hidden = [paragraph()];
    Object.defineProperty(hidden, '0', { value: paragraph(), enumerable: false });
    for (const locations of [
      new Array(1),
      accessor,
      hidden,
      Object.assign([paragraph()], { approved: true }),
      Object.assign([paragraph()], { [Symbol('extra')]: true }),
    ])
      expect(() => parseDocumentTemplateReadView({ ...specimen(), locations })).toThrow(TypeError);
    expect(reads).toBe(0);
  });

  it('parses every nested layer from each descriptor once without ordinary reads or methods', async () => {
    const input = specimen();
    let reads = 0;
    const descriptions = new WeakMap<object, Map<PropertyKey, number>>();
    const wrapped = new WeakMap<object, object>();
    function wrap(value: unknown): unknown {
      if (!value || typeof value !== 'object') return value;
      const existing = wrapped.get(value);
      if (existing) return existing;
      const proxy = new Proxy(value, {
        get() {
          reads += 1;
          throw new Error('ordinary caller read');
        },
        getOwnPropertyDescriptor(target, key) {
          let counts = descriptions.get(target);
          if (!counts) {
            counts = new Map();
            descriptions.set(target, counts);
          }
          counts.set(key, (counts.get(key) ?? 0) + 1);
          if (counts.get(key) !== 1) throw new Error('repeated caller descriptor read');
          const descriptor = Reflect.getOwnPropertyDescriptor(target, key);
          return descriptor && 'value' in descriptor
            ? { ...descriptor, value: wrap(descriptor.value) }
            : descriptor;
        },
      });
      wrapped.set(value, proxy);
      return proxy;
    }
    const wrappedInput = wrap(input);
    expect(parseDocumentTemplateReadView(wrappedInput)).toEqual(input);
    expect(reads).toBe(0);
    // A new parse is a new read, so use a fresh nested graph for the digest path.
    const digestInput = wrap(specimen());
    expect(await documentTemplateReadContentKey(digestInput)).toMatch(/^sha256:[0-9a-f]{64}$/u);
    expect(reads).toBe(0);
  });

  it('uses descriptor data even if ordinary get values would change discriminants and permissions', () => {
    let reads = 0;
    const input = new Proxy(specimen(), {
      get(target, key, receiver) {
        reads += 1;
        if (key === 'writePermission') return true;
        if (key === 'source') return 'native-verified';
        return Reflect.get(target, key, receiver);
      },
    });
    expect(parseDocumentTemplateReadView(input)).toEqual(specimen());
    expect(reads).toBe(0);
  });

  it('rejects 1501 locations from the length descriptor before reading entries or ordinary length', () => {
    let reads = 0;
    const descriptions: PropertyKey[] = [];
    const locations = new Proxy(new Array(1501), {
      get(_target, key) {
        reads += 1;
        if (key === 'length') return 0;
        throw new Error('ordinary array read');
      },
      getOwnPropertyDescriptor(target, key) {
        descriptions.push(key);
        return Reflect.getOwnPropertyDescriptor(target, key);
      },
    });
    expect(() => parseDocumentTemplateReadView({ ...specimen(), locations })).toThrow(
      /bounded data array/u,
    );
    expect(descriptions).toEqual(['length']);
    expect(reads).toBe(0);
  });

  it('does not claim to suppress prototype or descriptor proxy traps', () => {
    for (const input of [
      new Proxy(specimen(), {
        getPrototypeOf() {
          throw new Error('prototype trap');
        },
      }),
      new Proxy(specimen(), {
        getOwnPropertyDescriptor() {
          throw new Error('descriptor trap');
        },
      }),
    ])
      expect(() => parseDocumentTemplateReadView(input)).toThrow(/trap/u);
  });

  it('exposes readonly types as well as runtime freezing', () => {
    // Uncalled assertions keep compile-time checks separate from runtime mutation probes.
    function readonlyAssertions(
      view: DocumentTemplateReadView,
      location: NativeTemplateLocationView,
      property: NativeTemplatePropertyObservation,
      status: TemplateNativeReadStatus<boolean>,
    ) {
      // @ts-expect-error read views do not permit owner reassignment
      view.ownerId = 'changed';
      // @ts-expect-error location arrays are readonly
      view.locations.push(location);
      // @ts-expect-error requirements are readonly
      view.requirements.wordApi13 = { status: 'unknown' };
      // @ts-expect-error locations are readonly
      location.carrier = 'unknown';
      // @ts-expect-error property maps are readonly
      location.properties.fontLatin = property;
      // @ts-expect-error property observations are readonly
      property.directOrigin = 'captured';
      if (property.status === 'known' && typeof property.value === 'object') {
        // @ts-expect-error explicit property values are readonly
        property.value.value = 44;
      }
      if (status.status === 'known') {
        // @ts-expect-error known status values are readonly
        status.value = false;
      }
    }
    expect(typeof readonlyAssertions).toBe('function');
  });
});

describe('stable template read content comparison key', () => {
  const sectionPointProperties = [
    'marginTop',
    'marginRight',
    'marginBottom',
    'marginLeft',
    'headerDistance',
    'footerDistance',
  ] as const;

  it.each(sectionPointProperties)('preserves parsed negative zero for %s', (property) => {
    const parsed = parseDocumentTemplateReadView(withSectionPoint(property, -0));
    const observation = parsed.locations[0]!.properties[property];
    expect(observation?.status).toBe('known');
    if (observation?.status !== 'known' || typeof observation.value !== 'object')
      throw new Error('expected explicit known point observation');
    expect(Object.is(observation.value.value, -0)).toBe(true);
  });

  it.each(sectionPointProperties)(
    'distinguishes zero from negative zero in %s safety data',
    async (property) => {
      const zero = await documentTemplateReadContentKey(withSectionPoint(property, 0));
      const negativeZero = await documentTemplateReadContentKey(withSectionPoint(property, -0));
      expect(negativeZero).not.toBe(zero);
    },
  );

  it('keeps a negative-zero digest stable across input key order, sequence and diagnostic names', async () => {
    const input = withSectionPoint('marginTop', -0);
    const expected = await documentTemplateReadContentKey(input);
    for (const variant of [
      reverseKeys(input),
      { ...input, readSequence: 19 },
      { ...input, diagnosticName: 'Renamed negative-zero diagnostic' },
      reverseKeys({ ...input, readSequence: 29, diagnosticName: 'Another label' }),
    ])
      expect(await documentTemplateReadContentKey(variant)).toBe(expected);
  });

  it('encodes negative zero as an unambiguous JSON number without reserving schema strings or objects', async () => {
    const serialized: string[] = [];
    const digest = vi.fn(async (algorithm: string, data: ArrayBuffer) => {
      serialized.push(new TextDecoder().decode(data));
      return webcrypto.subtle.digest(algorithm, data);
    });
    vi.stubGlobal('crypto', { subtle: { digest } });
    const markerLikeStrings = [
      '-0',
      '0',
      '{"negativeZero":true}',
      '{"$number":"-0"}',
      '{"unit":"pt","value":-0}',
      '[-0]',
      '"-0"',
      '\\u002d0',
      '0,"value":-0',
    ];
    const inputs = [withSectionPoint('marginTop', 0), withSectionPoint('marginTop', -0)];
    for (const label of markerLikeStrings)
      inputs.push({ ...withSectionPoint('marginTop', -0), ownerId: label });
    for (const input of inputs) {
      const parsed = parseDocumentTemplateReadView(input);
      const projection = Object.fromEntries(
        Object.entries(parsed).filter(
          ([key]) => key !== 'readSequence' && key !== 'diagnosticName',
        ),
      );
      await documentTemplateReadContentKey(input);
      // Valid JSON must recover the exact schema structure and numeric sign.
      // A replacement string/object sentinel cannot satisfy this assertion.
      expect(JSON.parse(serialized.at(-1)!)).toEqual(projection);
    }
    expect(serialized[0]).toContain('"value":0');
    expect(serialized[1]).toContain('"value":-0');
    expect(
      Object.is(JSON.parse(serialized[1]!).locations[0].properties.marginTop.value.value, -0),
    ).toBe(true);
    expect(new Set(serialized).size).toBe(inputs.length);
  });

  it('uses SHA-256 over canonical normalized safety data', async () => {
    const parsed = parseDocumentTemplateReadView(specimen());
    const comparison = Object.fromEntries(
      Object.entries(parsed).filter(([key]) => key !== 'readSequence' && key !== 'diagnosticName'),
    );
    const expected = `sha256:${createHash('sha256').update(JSON.stringify(comparison)).digest('hex')}`;
    expect(await documentTemplateReadContentKey(parsed)).toBe(expected);
    expect(await documentTemplateReadContentKey(specimen())).toBe(expected);
  });

  it('ignores sequence and diagnostic name while canonicalizing caller key order', async () => {
    const input = specimen();
    const expected = await documentTemplateReadContentKey(input);
    for (const variant of [
      { ...input, readSequence: 99 },
      { ...input, diagnosticName: 'A renamed diagnostic' },
      reverseKeys(input),
    ])
      expect(await documentTemplateReadContentKey(variant)).toBe(expected);
    const noDiagnostic: Record<string, unknown> = { ...input };
    delete noDiagnostic.diagnosticName;
    expect(await documentTemplateReadContentKey(noDiagnostic)).toBe(expected);
  });

  it.each([
    ['source', { source: 'office-word-native-observation' }],
    ['adapter session', { adapterSession: 'adapter-session-2' }],
    ['owner identity', { ownerId: 'owner-2' }],
    ['lifetime generation', { lifetimeGeneration: 1 }],
    ['supplied proof label', { contentProofKey: 'opaque:content-2' }],
    [
      'Word API support',
      {
        requirements: {
          wordApi13: { status: 'known', value: false },
          wordApiDesktop13: { status: 'known', value: true },
        },
      },
    ],
    [
      'Desktop API support',
      {
        requirements: {
          wordApi13: { status: 'known', value: true },
          wordApiDesktop13: { status: 'unknown' },
        },
      },
    ],
    ['identity status', { identity: { status: 'unknown' } }],
    ['identity claim', { identity: { status: 'known', value: 'tracked-anchor-observed' } }],
    ['revision mode', { revisions: { status: 'known', value: 'TrackAll' } }],
    ['table count', { tables: { status: 'known', value: 1 } }],
    ['section count', { sections: { status: 'known', value: 2 } }],
    ['read failure', { tables: { status: 'failure', reason: 'native-read-failed' } }],
    ['empty locations', { locations: [] }],
    ['location order', { locations: [section(), paragraph()] }],
    ['location kind', { locations: [section()] }],
    ['location index', { locations: [{ ...paragraph(), index: 1 }, section()] }],
    ['location identity', { locations: [{ ...paragraph(), id: 'p-2' }, section()] }],
    ['pure support', { locations: [{ ...paragraph(), pureSupport: 'unknown' }, section()] }],
    ['carrier state', { locations: [{ ...paragraph(), carrier: 'missing' }, section()] }],
    [
      'observed property value',
      {
        locations: [
          {
            ...paragraph(),
            properties: {
              ...paragraph().properties,
              fontSize: {
                status: 'known',
                value: { unit: 'pt', value: 12 },
                directOrigin: 'unproven',
              },
            },
          },
          section(),
        ],
      },
    ],
    [
      'direct origin state',
      {
        locations: [
          {
            ...paragraph(),
            properties: {
              ...paragraph().properties,
              fontLatin: { ...paragraph().properties.fontLatin, directOrigin: 'absent' },
            },
          },
          section(),
        ],
      },
    ],
    [
      'mixed property state',
      {
        locations: [
          {
            ...paragraph(),
            properties: {
              ...paragraph().properties,
              fontLatin: { status: 'mixed', directOrigin: 'captured' },
            },
          },
          section(),
        ],
      },
    ],
    [
      'unavailable property state',
      {
        locations: [
          {
            ...paragraph(),
            properties: {
              ...paragraph().properties,
              fontLatin: { status: 'unavailable', reason: 'unproven', directOrigin: 'captured' },
            },
          },
          section(),
        ],
      },
    ],
  ])('changes when %s safety data changes', async (_description, patch) => {
    const before = await documentTemplateReadContentKey(specimen());
    expect(await documentTemplateReadContentKey({ ...specimen(), ...patch })).not.toBe(before);
  });

  it('includes unavailable and global failure reasons, and omitted property state', async () => {
    const unavailable = (reason: string) =>
      withParagraph({ fontLatin: { status: 'unavailable', reason, directOrigin: 'unproven' } });
    expect(await documentTemplateReadContentKey(unavailable('unproven'))).not.toBe(
      await documentTemplateReadContentKey(unavailable('native-read-failed')),
    );
    expect(await documentTemplateReadContentKey(withParagraph({}))).not.toBe(
      await documentTemplateReadContentKey(unavailable('unproven')),
    );
    const globalFailure = (reason: string) => ({
      ...specimen(),
      tables: { status: 'failure', reason },
    });
    expect(await documentTemplateReadContentKey(globalFailure('unproven'))).not.toBe(
      await documentTemplateReadContentKey(globalFailure('invalid-native-return')),
    );
  });

  it('takes its entire detached content snapshot before the first asynchronous yield', async () => {
    const input = specimen();
    const expected = await documentTemplateReadContentKey(input);
    let release!: () => void;
    const digestGate = new Promise<void>((resolve) => {
      release = resolve;
    });
    const digest = vi.fn(async (algorithm: string, data: ArrayBuffer) => {
      await digestGate;
      return webcrypto.subtle.digest(algorithm, data);
    });
    vi.stubGlobal('crypto', { subtle: { digest } });
    const pending = documentTemplateReadContentKey(input);
    expect(digest).toHaveBeenCalledOnce();
    input.ownerId = 'changed-after-snapshot';
    input.contentProofKey = 'opaque:changed-after-snapshot';
    input.requirements.wordApi13.value = false;
    input.locations[0]!.properties.fontSize!.value.value = 99;
    input.locations.length = 0;
    release();
    expect(await pending).toBe(expected);
  });

  it.each([undefined, {}, { subtle: {} }])(
    'fails closed when WebCrypto SHA-256 is unavailable %#',
    async (crypto) => {
      vi.stubGlobal('crypto', crypto);
      await expect(documentTemplateReadContentKey(specimen())).rejects.toThrow(
        /WebCrypto SHA-256 is unavailable/u,
      );
    },
  );

  it('propagates SHA-256 errors without falling back to a caller key or weak digest', async () => {
    vi.stubGlobal('crypto', {
      subtle: { digest: vi.fn().mockRejectedValue(new Error('digest failed')) },
    });
    await expect(documentTemplateReadContentKey(specimen())).rejects.toThrow('digest failed');
  });

  it('rejects invalid authority flags before starting a digest', async () => {
    const digest = vi.fn();
    vi.stubGlobal('crypto', { subtle: { digest } });
    await expect(
      documentTemplateReadContentKey({ ...specimen(), writePermission: true }),
    ).rejects.toThrow(TypeError);
    expect(digest).not.toHaveBeenCalled();
  });
});
