import { createHash, webcrypto } from 'node:crypto';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { documentTemplateReadContentKey } from '../../features/document-styles/template-native-contract';
import {
  collectWordTemplateRead,
  wordTemplateCollectorLimits,
  type WordTemplateCollectorContext,
  type WordTemplateCollectorOptions,
  type WordTemplateCollectorPort,
  type WordTemplateCollectorResult,
} from './template-native-collector';

const binding: WordTemplateCollectorOptions = {
  adapterSession: 'this-call-session',
  ownerId: 'this-call-owner-label',
  lifetimeGeneration: 3,
  readSequence: 7,
  diagnosticName: 'Read-only test capture',
};
type ParagraphValues = {
  text: unknown;
  isListItem: unknown;
  tableNestingLevel: unknown;
  alignment: unknown;
  lineSpacing: unknown;
  nameAscii: unknown;
  nameOther: unknown;
  nameFarEast: unknown;
  size: unknown;
  xml: unknown;
};
type SectionValues = {
  topMargin: unknown;
  rightMargin: unknown;
  bottomMargin: unknown;
  leftMargin: unknown;
  headerDistance: unknown;
  footerDistance: unknown;
};
function paragraph(values: Partial<ParagraphValues> = {}): ParagraphValues {
  return {
    text: 'Body text\r',
    isListItem: false,
    tableNestingLevel: 0,
    alignment: 'Left',
    lineSpacing: 33,
    nameAscii: 'Latin A',
    nameOther: 'Latin B',
    nameFarEast: 'CJK font',
    size: 12,
    xml: '<pkg:package>paragraph package</pkg:package>',
    ...values,
  };
}
function section(values: Partial<SectionValues> = {}): SectionValues {
  return {
    topMargin: 72,
    rightMargin: 73,
    bottomMargin: 74,
    leftMargin: 75,
    headerDistance: 36,
    footerDistance: 37,
    ...values,
  };
}
function fixture(
  input: {
    paragraphs?: ParagraphValues[];
    sections?: SectionValues[];
    tables?: unknown[];
    bodyXml?: unknown;
    revision?: unknown;
    supports?: WordTemplateCollectorPort['isSetSupported'];
    onSync?: (index: number) => Promise<void> | void;
    afterRun?: () => Promise<void> | void;
    onLoad?: (name: string, properties: string | string[]) => void;
    onGet?: (name: string, property: string) => void;
  } = {},
) {
  const trace: string[] = [];
  const proofFrames: string[] = [];
  const pending: (() => void)[] = [];
  const sources = input.paragraphs ?? [paragraph()];
  const sectionSources = input.sections ?? [section()];
  const bodyXml = input.bodyXml ?? '<pkg:package>body package</pkg:package>';
  let syncIndex = 0;
  function loaded<T extends Record<string, unknown>>(name: string, values: T) {
    const keys = new Set<string>();
    const result: Record<string, unknown> = {
      load(properties: string | string[]) {
        trace.push(`${name}.load:${JSON.stringify(properties)}`);
        input.onLoad?.(name, properties);
        pending.push(() => {
          for (const key of typeof properties === 'string' ? [properties] : properties)
            keys.add(key);
        });
      },
    };
    for (const key of Object.keys(values)) {
      Object.defineProperty(result, key, {
        enumerable: true,
        get() {
          trace.push(`${name}.${key}`);
          if (!keys.has(key)) throw new Error(`Property not loaded: ${name}.${key}`);
          input.onGet?.(name, key);
          return values[key];
        },
        set() {
          throw new Error('A native setter was invoked');
        },
      });
    }
    return result;
  }
  const nativeParagraphs = sources.map((source, index) => {
    const fontValues = {
      get nameAscii() {
        return source.nameAscii;
      },
      get nameOther() {
        return source.nameOther;
      },
      get nameFarEast() {
        return source.nameFarEast;
      },
      get size() {
        return source.size;
      },
    };
    const font = loaded(`p${index}.font`, fontValues);
    const values = Object.fromEntries(
      ['text', 'isListItem', 'tableNestingLevel', 'alignment', 'lineSpacing'].map((key) => [
        key,
        source[key as keyof ParagraphValues],
      ]),
    );
    return {
      ...Object.getOwnPropertyDescriptors(loaded(`p${index}`, values)),
      font: { value: font, enumerable: true },
      getRange: {
        value(location: 'Whole') {
          trace.push(`p${index}.getRange:${location}`);
          expect(location).toBe('Whole');
          return {
            getOoxml() {
              trace.push(`p${index}.range.getOoxml`);
              proofFrames.push(String(source.xml));
              return { value: source.xml };
            },
          };
        },
        enumerable: true,
      },
    };
  });
  const paragraphObjects = nativeParagraphs.map((descriptors) =>
    Object.defineProperties({}, descriptors),
  );
  const nativeSections = sectionSources.map((source, index) => ({
    pageSetup: loaded(`s${index}.pageSetup`, source),
  }));
  const paragraphs = loaded('paragraphs', { items: paragraphObjects });
  const tables = loaded('tables', { items: input.tables ?? [] });
  const sections = loaded('sections', { items: nativeSections });
  const document = loaded('document', { changeTrackingMode: input.revision ?? 'Off' });
  Object.defineProperties(document, {
    body: {
      value: {
        paragraphs,
        tables,
        getOoxml() {
          trace.push('body.getOoxml');
          proofFrames.push(String(bodyXml));
          return { value: bodyXml };
        },
      },
    },
    sections: { value: sections, configurable: true },
  });
  const context = {
    document,
    async sync() {
      const index = ++syncIndex;
      trace.push(`sync:${index}`);
      await input.onSync?.(index);
      for (const apply of pending.splice(0)) apply();
    },
  } as unknown as WordTemplateCollectorContext;
  const port: WordTemplateCollectorPort = {
    isSetSupported(set, version) {
      trace.push(`requirements:${set}:${version}`);
      return input.supports?.(set, version) ?? true;
    },
    async run(read) {
      trace.push('run:begin');
      const result = await read(context);
      await input.afterRun?.();
      trace.push('run:end');
      return result;
    },
  };
  return { port, trace, sources, sectionSources, context, proofFrames };
}
function successful(result: WordTemplateCollectorResult) {
  expect(result.ok).toBe(true);
  if (!result.ok) throw new Error(JSON.stringify(result.failure));
  return result;
}
function failed(result: WordTemplateCollectorResult, code: string, stage: string) {
  expect(result).toEqual({
    nativeVerified: false,
    writePermission: false,
    restorePermission: false,
    ok: false,
    failure: { code, stage },
  });
  expect(Object.isFrozen(result)).toBe(true);
  expect(!result.ok && Object.isFrozen(result.failure)).toBe(true);
}
function deferred<T>() {
  let resolve!: (value: T | PromiseLike<T>) => void;
  let reject!: (reason: unknown) => void;
  const promise = new Promise<T>((yes, no) => {
    resolve = yes;
    reject = no;
  });
  return { promise, resolve, reject };
}
afterEach(() => {
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

describe('isolated Word template collector', () => {
  it('uses only explicit SDK read calls in order and detaches a deeply frozen A view', async () => {
    const native = fixture();
    const result = successful(await collectWordTemplateRead(binding, native.port));
    expect(native.trace).toEqual([
      'requirements:WordApi:1.3',
      'requirements:WordApi:1.4',
      'requirements:WordApiDesktop:1.3',
      'run:begin',
      'paragraphs.load:"items"',
      'tables.load:"items"',
      'sections.load:"items"',
      'document.load:"changeTrackingMode"',
      'body.getOoxml',
      'sync:1',
      'paragraphs.items',
      'sections.items',
      'tables.items',
      'document.changeTrackingMode',
      'p0.load:["text","isListItem","tableNestingLevel","alignment","lineSpacing"]',
      'p0.font.load:["nameAscii","nameOther","nameFarEast","size"]',
      'p0.getRange:Whole',
      'p0.range.getOoxml',
      'sync:2',
      'p0.text',
      'p0.tableNestingLevel',
      'p0.isListItem',
      'p0.font.nameAscii',
      'p0.font.nameOther',
      'p0.font.nameFarEast',
      'p0.font.size',
      'p0.lineSpacing',
      'p0.alignment',
      's0.pageSetup.load:["topMargin","rightMargin","bottomMargin","leftMargin","headerDistance","footerDistance"]',
      'sync:3',
      's0.pageSetup.topMargin',
      's0.pageSetup.rightMargin',
      's0.pageSetup.bottomMargin',
      's0.pageSetup.leftMargin',
      's0.pageSetup.headerDistance',
      's0.pageSetup.footerDistance',
      'run:end',
    ]);
    expect(result.requirementsSummary).toEqual({
      wordApi13: true,
      wordApi14: true,
      wordApiDesktop13: true,
    });
    expect(result.read).toMatchObject({
      ...binding,
      nativeVerified: false,
      writePermission: false,
      restorePermission: false,
      source: 'office-word-native-observation',
      identity: { status: 'known', value: 'unproven' },
      tables: { status: 'known', value: 0 },
      sections: { status: 'known', value: 1 },
    });
    expect(result.read.locations[0]).toEqual({
      kind: 'paragraph',
      index: 0,
      id: 'paragraph:0',
      pureSupport: 'unknown',
      carrier: 'unknown',
      properties: {
        fontLatin: { status: 'unavailable', reason: 'unproven', directOrigin: 'unproven' },
        fontEastAsia: { status: 'known', value: 'CJK font', directOrigin: 'unproven' },
        fontSize: { status: 'known', value: { unit: 'pt', value: 12 }, directOrigin: 'unproven' },
        lineSpacing: { status: 'unavailable', reason: 'unproven', directOrigin: 'unproven' },
        alignment: { status: 'known', value: 'left', directOrigin: 'unproven' },
      },
    });
    const sectionProperties = result.read.locations[1]!.properties;
    expect(sectionProperties.marginTop).toMatchObject({
      value: { unit: 'pt', value: 72 },
      directOrigin: 'unproven',
    });
    expect(sectionProperties.marginRight).toMatchObject({ value: { value: 73 } });
    expect(sectionProperties.marginBottom).toMatchObject({ value: { value: 74 } });
    expect(sectionProperties.marginLeft).toMatchObject({ value: { value: 75 } });
    expect(sectionProperties.headerDistance).toMatchObject({ value: { value: 36 } });
    expect(sectionProperties.footerDistance).toMatchObject({ value: { value: 37 } });
    const frozen = (value: unknown): void => {
      if (value === null || typeof value !== 'object') return;
      expect(Object.isFrozen(value)).toBe(true);
      for (const nested of Object.values(value)) frozen(nested);
    };
    frozen(result);
    expect(JSON.stringify(result)).not.toContain('pkg:package');
    expect(JSON.stringify(result)).not.toContain('Body text');
    expect(JSON.stringify(result)).not.toContain('getRange');
    expect(JSON.stringify(result)).not.toContain('Latin A');
    native.sectionSources[0]!.topMargin = 900;
    expect(sectionProperties.marginTop).toMatchObject({ value: { value: 72 } });
  });

  it('uses the real default Word.run and requirements wrapper without a production import', async () => {
    const native = fixture();
    vi.stubGlobal('Office', {
      context: { requirements: { isSetSupported: native.port.isSetSupported } },
    });
    vi.stubGlobal('Word', { run: native.port.run });
    successful(await collectWordTemplateRead(binding));
    expect(native.trace).toContain('run:begin');
  });

  it.each([
    ['WordApi', '1.3', 'requirements-word-api13'],
    ['WordApi', '1.4', 'requirements-word-api14'],
    ['WordApiDesktop', '1.3', 'requirements-word-api-desktop13'],
  ])('rejects missing %s %s before any run or Desktop access', async (set, version, stage) => {
    const native = fixture({ supports: (s, v) => !(s === set && v === version) });
    failed(await collectWordTemplateRead(binding, native.port), 'unsupported-requirement', stage);
    expect(native.trace.some((entry) => entry.startsWith('run:'))).toBe(false);
  });

  it('rejects requirement errors and non-booleans without native content or errors', async () => {
    const native = fixture();
    native.port.isSetSupported = () => {
      throw new Error('SECRET /native/path <xml>');
    };
    failed(
      await collectWordTemplateRead(binding, native.port),
      'requirement-check-failed',
      'requirements-word-api13',
    );
    native.port.isSetSupported = () => undefined as unknown as boolean;
    failed(
      await collectWordTemplateRead(binding, native.port),
      'invalid-native-return',
      'requirements-word-api13',
    );
  });

  it.each(['Off', 'TrackAll', 'TrackMineOnly'])(
    'observes %s without changing tracking settings',
    async (revision) => {
      const native = fixture({ revision });
      expect(
        successful(await collectWordTemplateRead(binding, native.port)).read.revisions,
      ).toEqual({ status: 'known', value: revision });
    },
  );

  it.each([
    ['Left', 'left'],
    ['Centered', 'center'],
    ['Right', 'right'],
    ['Justified', 'both'],
  ])('maps the explicit alignment enum %s', async (alignment, expected) => {
    const native = fixture({ paragraphs: [paragraph({ alignment })] });
    expect(
      successful(await collectWordTemplateRead(binding, native.port)).read.locations[0]!.properties
        .alignment,
    ).toEqual({ status: 'known', value: expected, directOrigin: 'unproven' });
  });

  it('distinguishes Mixed, Unknown and malformed alignment values', async () => {
    const native = fixture({
      paragraphs: [paragraph({ alignment: 'Mixed' }), paragraph({ alignment: 'Unknown' })],
    });
    const read = successful(await collectWordTemplateRead(binding, native.port)).read;
    expect(read.locations[0]!.properties.alignment).toEqual({
      status: 'mixed',
      directOrigin: 'unproven',
    });
    expect(read.locations[1]!.properties.alignment).toEqual({
      status: 'unavailable',
      reason: 'unproven',
      directOrigin: 'unproven',
    });
    failed(
      await collectWordTemplateRead(
        binding,
        fixture({ paragraphs: [paragraph({ alignment: 'guess-left' })] }).port,
      ),
      'invalid-native-return',
      'paragraph-alignment',
    );
  });

  it('does not infer line spacing mode or Latin representation from matching getters', async () => {
    const native = fixture({
      paragraphs: [
        paragraph({ nameAscii: 'Same', nameOther: 'Same', lineSpacing: 12, nameFarEast: '' }),
      ],
    });
    const properties = successful(await collectWordTemplateRead(binding, native.port)).read
      .locations[0]!.properties;
    expect(properties.fontLatin).toEqual({
      status: 'unavailable',
      reason: 'unproven',
      directOrigin: 'unproven',
    });
    expect(properties.lineSpacing).toEqual({
      status: 'unavailable',
      reason: 'unproven',
      directOrigin: 'unproven',
    });
    expect(properties.fontEastAsia).toEqual({
      status: 'unavailable',
      reason: 'unproven',
      directOrigin: 'unproven',
    });
  });

  it('retains table/section counts, empty paragraphs and duplicate texts without roles', async () => {
    const native = fixture({
      tables: [{}, {}],
      paragraphs: [
        paragraph({ text: '', tableNestingLevel: 1, isListItem: true }),
        paragraph({ text: 'same' }),
        paragraph({ text: 'same' }),
      ],
      sections: [section(), section()],
    });
    const read = successful(await collectWordTemplateRead(binding, native.port)).read;
    expect(read.tables).toEqual({ status: 'known', value: 2 });
    expect(read.sections).toEqual({ status: 'known', value: 2 });
    expect(read.locations.map(({ kind, index, id }) => [kind, index, id])).toEqual([
      ['paragraph', 0, 'paragraph:0'],
      ['paragraph', 1, 'paragraph:1'],
      ['paragraph', 2, 'paragraph:2'],
      ['section', 0, 'section:0'],
      ['section', 1, 'section:1'],
    ]);
  });

  it.each([
    [{ bodyXml: 4 }, 'body-ooxml'],
    [{ bodyXml: ' \r\n ' }, 'body-ooxml'],
    [{ revision: 'unknown' }, 'revisions'],
    [{ paragraphs: [paragraph({ xml: null })] }, 'paragraph-ooxml'],
    [{ paragraphs: [paragraph({ text: 7 })] }, 'paragraph-text'],
    [{ paragraphs: [paragraph({ tableNestingLevel: 0.5 })] }, 'paragraph-structure'],
    [{ paragraphs: [paragraph({ isListItem: 'false' })] }, 'paragraph-structure'],
    [{ paragraphs: [paragraph({ nameOther: undefined })] }, 'paragraph-fonts'],
    [
      { paragraphs: [paragraph({ lineSpacing: Number.POSITIVE_INFINITY })] },
      'paragraph-line-spacing',
    ],
    [{ sections: [section({ topMargin: -1 })] }, 'section-page-setup'],
    [{ sections: [section({ footerDistance: null })] }, 'section-page-setup'],
  ])('rejects malformed native data as a whole (%j)', async (options, stage) => {
    failed(
      await collectWordTemplateRead(binding, fixture(options).port),
      'invalid-native-return',
      stage,
    );
  });

  it.each([1, 2, 3])(
    'rejects a failed native sync %s without publishing partial reads',
    async (index) => {
      const native = fixture({
        onSync: (current) => {
          if (current === index) throw new Error('HOST SECRET <xml> C:/path');
        },
      });
      const result = await collectWordTemplateRead(binding, native.port);
      failed(
        result,
        'native-read-failed',
        ['collections', 'paragraph-load', 'section-load'][index - 1]!,
      );
      expect(JSON.stringify(result)).not.toMatch(/HOST|SECRET|path|xml/);
      expect(native.trace.some((entry) => entry.startsWith('s0.'))).toBe(index === 3);
    },
  );

  it('rejects synchronous load errors, outer run errors and invalid late run returns', async () => {
    const native = fixture({
      onLoad: (name) => {
        if (name === 'p0.font') throw new Error('native');
      },
    });
    failed(
      await collectWordTemplateRead(binding, native.port),
      'native-read-failed',
      'paragraph-load',
    );
    native.port.run = () => Promise.reject(new Error('native'));
    failed(await collectWordTemplateRead(binding, native.port), 'native-read-failed', 'run');
    native.port.run = async () => undefined as never;
    failed(await collectWordTemplateRead(binding, native.port), 'invalid-native-return', 'publish');
  });

  it.each(['signal', 'isCurrent'] as const)(
    'rejects publish-parse %s invalidation before returning success',
    async (mode) => {
      for (const rejects of [false, true]) {
        const control = new AbortController();
        let current = true;
        let trapFired = false;
        const native = fixture();
        const descriptor = Object.getOwnPropertyDescriptor;
        native.port.run = async (read) => {
          const captured = await read(native.context);
          vi.spyOn(Object, 'getOwnPropertyDescriptor').mockImplementation((object, key) => {
            if (object === captured && key === 'readSequence') {
              trapFired = true;
              if (mode === 'signal') control.abort();
              else current = false;
              if (rejects) throw new Error('PRIVATE parse error');
            }
            return descriptor(object, key);
          });
          return captured;
        };
        failed(
          await collectWordTemplateRead(
            { ...binding, signal: control.signal, isCurrent: () => current },
            native.port,
          ),
          mode === 'signal' ? 'cancelled' : 'invalidated',
          'publish',
        );
        expect(trapFired).toBe(true);
        vi.restoreAllMocks();
      }
    },
  );

  it.each(['without-callback', 'changed-callback-result', 'proxy-result'] as const)(
    'rejects run-substituted view %s without accepting foreign proof',
    async (mode) => {
      const seed = successful(await collectWordTemplateRead(binding, fixture().port)).read;
      const native = fixture();
      let proxyRead = false;
      let callbackExecuted = false;
      native.port.run = async (read) => {
        const captured = mode === 'without-callback' ? (seed as never) : await read(native.context);
        callbackExecuted = mode !== 'without-callback';
        if (mode === 'proxy-result') {
          return new Proxy(captured as object, {
            getOwnPropertyDescriptor(target, key) {
              proxyRead = true;
              return Reflect.getOwnPropertyDescriptor(target, key);
            },
          }) as typeof captured;
        }
        const changed = structuredClone(captured) as unknown as Record<string, unknown>;
        changed.adapterSession = 'foreign-session';
        changed.ownerId = 'foreign-owner';
        changed.identity = { status: 'known', value: 'tracked-anchor-observed' };
        return changed as typeof captured;
      };
      failed(
        await collectWordTemplateRead(binding, native.port),
        'invalid-native-return',
        'publish',
      );
      expect(callbackExecuted).toBe(mode !== 'without-callback');
      expect(proxyRead).toBe(false);
    },
  );

  it('rejects repeated run callbacks even if the port catches the second failure', async () => {
    const native = fixture();
    native.port.run = async (read) => {
      const captured = await read(native.context);
      try {
        await read(native.context);
      } catch {
        // A port cannot hide its second invocation and publish the first one.
      }
      return captured;
    };
    failed(await collectWordTemplateRead(binding, native.port), 'invalid-native-return', 'publish');
    expect(native.trace.filter((entry) => entry === 'paragraphs.load:"items"')).toHaveLength(1);
  });

  it('closes abandoned callbacks after the outer run returned without waiting', async () => {
    const waiting = deferred<void>();
    const native = fixture({ onSync: () => waiting.promise });
    let abandoned!: Promise<unknown>;
    native.port.run = (read) => {
      abandoned = read(native.context);
      return Promise.resolve(undefined as never);
    };
    failed(await collectWordTemplateRead(binding, native.port), 'invalid-native-return', 'publish');
    waiting.resolve();
    await expect(abandoned).rejects.toBeDefined();
    expect(native.trace.some((entry) => entry.startsWith('p0.'))).toBe(false);
  });

  it.each(['input', 'isCurrent', 'run', 'sync', 'digest'] as const)(
    'returns a fixed failure for a hostile %s error without prototype inspection',
    async (origin) => {
      let trapCalls = 0;
      const hostile = new Proxy(
        {},
        {
          getPrototypeOf() {
            trapCalls++;
            throw hostile;
          },
        },
      );
      const native = fixture({
        onSync: () => {
          if (origin === 'sync') throw hostile;
        },
      });
      let options: WordTemplateCollectorOptions = binding;
      if (origin === 'input') {
        options = new Proxy(binding, {
          getPrototypeOf: () => {
            throw hostile;
          },
        });
      }
      if (origin === 'isCurrent')
        options = {
          ...binding,
          isCurrent: () => {
            throw hostile;
          },
        };
      if (origin === 'run') native.port.run = () => Promise.reject(hostile);
      if (origin === 'digest')
        vi.stubGlobal('crypto', { subtle: { digest: () => Promise.reject(hostile) } });
      const code = {
        input: 'invalid-input',
        isCurrent: 'invalidated',
        run: 'native-read-failed',
        sync: 'native-read-failed',
        digest: 'digest-failed',
      }[origin];
      const stage = {
        input: 'input',
        isCurrent: 'requirements-word-api13',
        run: 'run',
        sync: 'collections',
        digest: 'digest',
      }[origin];
      const settled = await collectWordTemplateRead(options, native.port).then(
        (result) => ({ fulfilled: true as const, result }),
        () => ({ fulfilled: false as const }),
      );
      // Never pass a hostile rejected object to the test runner's formatter.
      expect(settled.fulfilled).toBe(true);
      if (settled.fulfilled) failed(settled.result, code, stage);
      expect(trapCalls).toBe(0);
    },
  );

  it('keeps failure metadata private when a port catches and mutates a callback failure', async () => {
    const native = fixture({ revision: 'invalid-revision' });
    native.port.run = async (read) => {
      try {
        return await read(native.context);
      } catch (error) {
        Reflect.set(error as object, 'code', 'PRIVATE RAW XML');
        Reflect.set(error as object, 'stage', 'PRIVATE C:/path');
        throw error;
      }
    };
    failed(
      await collectWordTemplateRead(binding, native.port),
      'invalid-native-return',
      'revisions',
    );
  });

  it.each([
    ['nameAscii', 'fontLatin'],
    ['nameOther', 'fontLatin'],
    ['nameFarEast', 'fontEastAsia'],
    ['size', 'fontSize'],
    ['lineSpacing', 'lineSpacing'],
  ] as const)('r3 treats exact null %s as unavailable/unproven', async (field, property) => {
    const result = successful(
      await collectWordTemplateRead(
        binding,
        fixture({ paragraphs: [paragraph({ [field]: null })] }).port,
      ),
    );
    expect(result.read.locations[0]!.properties[property]).toEqual({
      status: 'unavailable',
      reason: 'unproven',
      directOrigin: 'unproven',
    });
    expect(result).toMatchObject({
      nativeVerified: false,
      writePermission: false,
      restorePermission: false,
    });
  });

  it('r3 accepts all five null paragraph getters without inferring mixed formatting', async () => {
    const result = successful(
      await collectWordTemplateRead(
        binding,
        fixture({
          paragraphs: [
            paragraph({
              nameAscii: null,
              nameOther: null,
              nameFarEast: null,
              size: null,
              lineSpacing: null,
            }),
          ],
        }).port,
      ),
    );
    const properties = result.read.locations[0]!.properties;
    for (const property of ['fontLatin', 'fontEastAsia', 'fontSize', 'lineSpacing'] as const)
      expect(properties[property]).toEqual({
        status: 'unavailable',
        reason: 'unproven',
        directOrigin: 'unproven',
      });
    expect(JSON.stringify(result)).not.toContain('mixed');
  });

  it.each(['nameAscii', 'nameOther', 'nameFarEast'] as const)(
    'r3 binds null, literal null text and empty %s to distinct typed proof frames',
    async (field) => {
      const keys = [];
      for (const value of [null, 'null', '', 'null:', 'string:null']) {
        const read = successful(
          await collectWordTemplateRead(
            binding,
            fixture({ paragraphs: [paragraph({ [field]: value })] }).port,
          ),
        ).read;
        keys.push(read.contentProofKey);
      }
      expect(new Set(keys).size).toBe(5);
    },
  );

  it('r3 uses fixed typed raw frames retaining string boundaries, null and negative zero', async () => {
    let encoded = '';
    vi.stubGlobal('crypto', {
      subtle: {
        digest: async (_algorithm: string, data: BufferSource) => {
          encoded = new TextDecoder().decode(data);
          return new ArrayBuffer(32);
        },
      },
    });
    successful(
      await collectWordTemplateRead(
        binding,
        fixture({
          paragraphs: [
            paragraph({
              nameAscii: null,
              nameOther: 'null:',
              nameFarEast: 'string:a\"],\"b\ud800',
              size: null,
              lineSpacing: -0,
              tableNestingLevel: -0,
            }),
          ],
          sections: [section({ topMargin: -0 })],
        }).port,
      ),
    );
    const frame = JSON.parse(encoded) as string[];
    expect(frame[0]).toBe('office-word-template-read-v2');
    expect(frame.slice(7, 20)).toEqual([
      'paragraph',
      'number:0',
      'string:<pkg:package>paragraph package</pkg:package>',
      'string:Body text\r',
      'boolean:false',
      'number:-0',
      'null:',
      'string:null:',
      'string:string:a\"],\"b\ud800',
      'null:',
      'number:-0',
      'string:Left',
      'section-property',
    ]);
    expect(frame.slice(20, 23)).toEqual(['number:0', 'marginTop', 'number:-0']);
  });

  it('r3 retains null and both zero signs as distinct raw line spacing proofs', async () => {
    const keys = [];
    for (const lineSpacing of [null, 0, -0])
      keys.push(
        successful(
          await collectWordTemplateRead(
            binding,
            fixture({ paragraphs: [paragraph({ lineSpacing })] }).port,
          ),
        ).read.contentProofKey,
      );
    expect(new Set(keys).size).toBe(3);
  });

  it.each([
    'topMargin',
    'rightMargin',
    'bottomMargin',
    'leftMargin',
    'headerDistance',
    'footerDistance',
  ] as const)('r3 still rejects null %s without a font diagnostic', async (field) => {
    failed(
      await collectWordTemplateRead(
        binding,
        fixture({ sections: [section({ [field]: null })] }).port,
      ),
      'invalid-native-return',
      'section-page-setup',
    );
  });

  it.each([
    ['nameAscii', undefined, 'paragraph-fonts'],
    ['nameOther', {}, 'paragraph-fonts'],
    ['nameFarEast', false, 'paragraph-fonts'],
    ['lineSpacing', undefined, 'paragraph-line-spacing'],
    ['lineSpacing', {}, 'paragraph-line-spacing'],
    ['lineSpacing', false, 'paragraph-line-spacing'],
    ['lineSpacing', -1, 'paragraph-line-spacing'],
    ['lineSpacing', Number.NaN, 'paragraph-line-spacing'],
  ] as const)('r3 keeps malformed %s strict (case %#)', async (field, value, stage) => {
    failed(
      await collectWordTemplateRead(
        binding,
        fixture({ paragraphs: [paragraph({ [field]: value })] }).port,
      ),
      'invalid-native-return',
      stage,
    );
  });

  it.each([
    ['zero', 0, { returnedKind: 'number', numberKind: 'finite', numericValue: 0 }],
    ['negative-zero', -0, { returnedKind: 'number', numberKind: 'finite', numericValue: -0 }],
    ['negative', -1, { returnedKind: 'number', numberKind: 'finite', numericValue: -1 }],
    ['nan', Number.NaN, { returnedKind: 'number', numberKind: 'NaN' }],
    ['positive-inf', Number.POSITIVE_INFINITY, { returnedKind: 'number', numberKind: '+inf' }],
    ['negative-inf', Number.NEGATIVE_INFINITY, { returnedKind: 'number', numberKind: '-inf' }],
    ['string', 'PRIVATE XML <pkg> path', { returnedKind: 'string' }],
    ['boolean', false, { returnedKind: 'boolean' }],
    ['undefined', undefined, { returnedKind: 'undefined' }],
    ['object', { secret: 'PRIVATE XML path' }, { returnedKind: 'object' }],
    ['function', () => 'PRIVATE XML path', { returnedKind: 'function' }],
    ['symbol', Symbol('PRIVATE XML path'), { returnedKind: 'symbol' }],
    ['bigint', 1n, { returnedKind: 'bigint' }],
  ] as const)(
    'r3 reports only bounded safe font-size diagnostic for %s',
    async (_case, size, detail) => {
      const result = await collectWordTemplateRead(
        binding,
        fixture({ paragraphs: [paragraph(), paragraph({ size })] }).port,
      );
      expect(result).toEqual({
        nativeVerified: false,
        writePermission: false,
        restorePermission: false,
        ok: false,
        failure: {
          code: 'invalid-native-return',
          stage: 'paragraph-font-size',
          diagnostic: {
            schemaVersion: 1,
            kind: 'paragraph-font-size',
            index: 1,
            ...detail,
          },
        },
      });
      if (result.ok) throw new Error('Expected controlled font-size failure');
      expect(Object.isFrozen(result.failure)).toBe(true);
      const diagnostic = (result.failure as unknown as { diagnostic: object }).diagnostic;
      expect(Object.isFrozen(diagnostic)).toBe(true);
      expect(JSON.stringify(result)).not.toMatch(/PRIVATE|XML|path|pkg|secret/);
    },
  );

  it('r3 classifies a hostile raw font-size object without inspecting or coercing it', async () => {
    let trapCalls = 0;
    const hostile = new Proxy(
      {},
      {
        get() {
          trapCalls++;
          throw new Error('PRIVATE object field');
        },
        getPrototypeOf() {
          trapCalls++;
          throw new Error('PRIVATE object prototype');
        },
        ownKeys() {
          trapCalls++;
          throw new Error('PRIVATE object keys');
        },
        getOwnPropertyDescriptor() {
          trapCalls++;
          throw new Error('PRIVATE object descriptor');
        },
      },
    );
    const result = await collectWordTemplateRead(
      binding,
      fixture({ paragraphs: [paragraph({ size: hostile })] }).port,
    );
    expect(result).toMatchObject({
      ok: false,
      failure: {
        code: 'invalid-native-return',
        stage: 'paragraph-font-size',
        diagnostic: {
          schemaVersion: 1,
          kind: 'paragraph-font-size',
          index: 0,
          returnedKind: 'object',
        },
      },
    });
    expect(trapCalls).toBe(0);
  });

  it('r3 keeps diagnostic metadata private across caught and tampered failure tokens', async () => {
    const native = fixture({ paragraphs: [paragraph({ size: -1 })] });
    let caught = false;
    native.port.run = async (read) => {
      try {
        return await read(native.context);
      } catch (error) {
        caught = true;
        expect(Object.isFrozen(error)).toBe(true);
        expect(Object.getPrototypeOf(error)).toBe(null);
        expect(Reflect.ownKeys(error as object)).toEqual([]);
        expect(Reflect.set(error as object, 'diagnostic', { secret: 'PRIVATE XML' })).toBe(false);
        expect(Reflect.set(error as object, 'code', 'PRIVATE XML')).toBe(false);
        throw error;
      }
    };
    const result = await collectWordTemplateRead(binding, native.port);
    expect(caught).toBe(true);
    expect(result).toMatchObject({
      ok: false,
      failure: {
        code: 'invalid-native-return',
        stage: 'paragraph-font-size',
        diagnostic: {
          schemaVersion: 1,
          kind: 'paragraph-font-size',
          index: 0,
          returnedKind: 'number',
          numberKind: 'finite',
          numericValue: -1,
        },
      },
    });
    if (result.ok) throw new Error('Expected controlled font-size failure');
    const diagnostic = (result.failure as unknown as { diagnostic: object }).diagnostic;
    expect(Reflect.set(diagnostic, 'returnedKind', 'PRIVATE XML')).toBe(false);
    expect(JSON.stringify(result)).not.toContain('PRIVATE');
  });

  it('r3 omits a font-size return diagnostic when the native getter itself throws', async () => {
    const native = fixture({
      onGet: (name, property) => {
        if (name === 'p0.font' && property === 'size') throw new Error('PRIVATE getter XML');
      },
    });
    failed(
      await collectWordTemplateRead(binding, native.port),
      'native-read-failed',
      'paragraph-font-size',
    );
  });

  it('checks the combined location budget before queueing paragraph or page setup reads', async () => {
    const native = fixture({ paragraphs: Array.from({ length: 1500 }, () => paragraph()) });
    failed(await collectWordTemplateRead(binding, native.port), 'budget-exceeded', 'collections');
    expect(native.trace.some((entry) => /^p\d+\.|^s\d+\./u.test(entry))).toBe(false);
  });

  it('accepts the combined boundary and batches rather than queueing every paragraph at once', async () => {
    const native = fixture({
      paragraphs: Array.from({ length: 1499 }, () => paragraph({ text: '' })),
    });
    const read = successful(await collectWordTemplateRead(binding, native.port)).read;
    expect(read.locations).toHaveLength(1500);
    expect(native.trace.filter((entry) => entry.startsWith('sync:'))).toHaveLength(77);
  });

  it.each([
    [{ bodyXml: 'x'.repeat(1_000_001) }, 'body-ooxml'],
    [{ paragraphs: [paragraph({ xml: 'x'.repeat(1_000_001) })] }, 'paragraph-ooxml'],
    [{ paragraphs: [paragraph({ text: 'x'.repeat(120_001) })] }, 'paragraph-text'],
    [{ paragraphs: [paragraph({ nameFarEast: 'x'.repeat(2001) })] }, 'paragraph-fonts'],
  ])('rejects budget overrun case %# without truncation', async (options, stage) => {
    failed(await collectWordTemplateRead(binding, fixture(options).port), 'budget-exceeded', stage);
  });

  it('enforces the total XML budget across the body and all paragraphs', async () => {
    const native = fixture({
      bodyXml: 'b'.repeat(1_000_000),
      paragraphs: Array.from({ length: 8 }, () => paragraph({ xml: 'p'.repeat(1_000_000) })),
    });
    failed(
      await collectWordTemplateRead(binding, native.port),
      'budget-exceeded',
      'paragraph-ooxml',
    );
    const boundary = fixture({
      bodyXml: 'b'.repeat(1_000_000),
      paragraphs: Array.from({ length: 7 }, () => paragraph({ xml: 'p'.repeat(1_000_000) })),
    });
    successful(await collectWordTemplateRead(binding, boundary.port));
  });

  it('accepts the text boundary without truncating the exact proof input', async () => {
    const native = fixture({
      paragraphs: [
        paragraph({ text: 'a'.repeat(60_000) }),
        paragraph({ text: 'b'.repeat(60_000) }),
      ],
    });
    successful(await collectWordTemplateRead(binding, native.port));
  });

  it('rejects malformed/sparse collection returns instead of substituting empty arrays', async () => {
    for (const returned of [undefined, {}, new Array(1)]) {
      const native = fixture();
      const bad = {
        load() {},
        get items() {
          return returned;
        },
      };
      Object.defineProperty(native.context.document, 'sections', {
        value: bad,
        configurable: true,
      });
      failed(
        await collectWordTemplateRead(binding, native.port),
        'invalid-native-return',
        'collections',
      );
    }
  });

  it('rejects invalid bindings and accessor callbacks before native work', async () => {
    const native = fixture();
    const getter = vi.fn(() => true);
    const invalid: unknown[] = [
      { ...binding, adapterSession: '' },
      { ...binding, ownerId: 'x'.repeat(201) },
      { ...binding, lifetimeGeneration: -1 },
      { ...binding, readSequence: 0.5 },
      { ...binding, diagnosticName: undefined },
      { ...binding, isCurrent: true },
      { ...binding, signal: {} },
      { ...binding, extra: true },
      Object.defineProperty({ ...binding }, 'isCurrent', { get: getter, enumerable: true }),
    ];
    for (const options of invalid)
      failed(
        await collectWordTemplateRead(options as WordTemplateCollectorOptions, native.port),
        'invalid-input',
        'input',
      );
    expect(getter).not.toHaveBeenCalled();
    expect(native.trace).toEqual([]);
  });

  it('snapshots labels and callback references before the first await', async () => {
    const waiting = deferred<void>();
    const reached = deferred<void>();
    const options = { ...binding, isCurrent: () => true };
    const native = fixture({
      onSync: (index) => {
        if (index === 1) {
          reached.resolve();
          return waiting.promise;
        }
      },
    });
    const collecting = collectWordTemplateRead(options, native.port);
    await reached.promise;
    options.ownerId = 'changed-after-start';
    options.readSequence = 900;
    options.isCurrent = () => false;
    native.port.run = () => {
      throw new Error('changed callback');
    };
    waiting.resolve();
    const read = successful(await collecting).read;
    expect(read.ownerId).toBe(binding.ownerId);
    expect(read.readSequence).toBe(binding.readSequence);
  });

  it('cancels before requirements without touching Word', async () => {
    const control = new AbortController();
    control.abort();
    const native = fixture();
    failed(
      await collectWordTemplateRead({ ...binding, signal: control.signal }, native.port),
      'cancelled',
      'requirements-word-api13',
    );
    expect(native.trace).toEqual([]);
  });

  it.each([1, 2, 3])(
    'rejects cancel and invalidation after sync %s resolves or rejects',
    async (index) => {
      for (const rejects of [false, true]) {
        for (const cancel of [false, true]) {
          const control = new AbortController();
          let current = true;
          const native = fixture({
            onSync: (now) => {
              if (now === index) {
                if (cancel) control.abort();
                else current = false;
                if (rejects) throw new Error('late error');
              }
            },
          });
          failed(
            await collectWordTemplateRead(
              { ...binding, signal: control.signal, isCurrent: () => current },
              native.port,
            ),
            cancel ? 'cancelled' : 'invalidated',
            ['collections', 'paragraph-load', 'section-load'][index - 1]!,
          );
        }
      }
    },
  );

  it('invalidates late run success and rejection, even after the complete callback', async () => {
    for (const rejects of [false, true]) {
      let current = true;
      const native = fixture({
        afterRun: () => {
          current = false;
          if (rejects) throw new Error('late run');
        },
      });
      failed(
        await collectWordTemplateRead({ ...binding, isCurrent: () => current }, native.port),
        'invalidated',
        'run',
      );
    }
  });

  it('invalidates throwing or non-boolean isCurrent callbacks', async () => {
    for (const isCurrent of [
      () => {
        throw new Error('dispose');
      },
      () => undefined as unknown as boolean,
    ]) {
      const native = fixture();
      failed(
        await collectWordTemplateRead({ ...binding, isCurrent }, native.port),
        'invalidated',
        'requirements-word-api13',
      );
      expect(native.trace).toEqual([]);
    }
  });

  it('checks cancellation after digest success and rejection without publishing', async () => {
    for (const rejects of [false, true]) {
      const control = new AbortController();
      vi.stubGlobal('crypto', {
        subtle: {
          digest: async () => {
            control.abort();
            if (rejects) throw new Error('digest');
            return new ArrayBuffer(32);
          },
        },
      });
      failed(
        await collectWordTemplateRead({ ...binding, signal: control.signal }, fixture().port),
        'cancelled',
        'digest',
      );
    }
  });

  it('rejects unavailable/failed/invalid SHA-256 instead of returning an opaque fallback', async () => {
    vi.stubGlobal('crypto', {});
    failed(await collectWordTemplateRead(binding, fixture().port), 'digest-unavailable', 'digest');
    vi.stubGlobal('crypto', { subtle: { digest: () => Promise.reject(new Error('crypto')) } });
    failed(await collectWordTemplateRead(binding, fixture().port), 'digest-failed', 'digest');
    vi.stubGlobal('crypto', { subtle: { digest: async () => new ArrayBuffer(2) } });
    failed(await collectWordTemplateRead(binding, fixture().port), 'digest-failed', 'digest');
  });

  it('hashes an unambiguous exact string frame and retains no raw packages in the result', async () => {
    let encoded = '';
    vi.stubGlobal('crypto', {
      subtle: {
        digest: async (algorithm: string, data: BufferSource) => {
          expect(algorithm).toBe('SHA-256');
          encoded = new TextDecoder().decode(data);
          return webcrypto.subtle.digest(
            'SHA-256',
            data as Parameters<typeof webcrypto.subtle.digest>[1],
          );
        },
      },
    });
    const native = fixture({
      bodyXml: '<body>\ud800\"\\</body>',
      paragraphs: [paragraph({ xml: 'a\"],\"b', text: 'a\nb' })],
    });
    const result = successful(await collectWordTemplateRead(binding, native.port));
    const frame = JSON.parse(encoded) as string[];
    expect(frame[6]).toBe('string:<body>\ud800\"\\</body>');
    expect(frame).toContain('string:a\"],\"b');
    expect(frame).toContain('string:a\nb');
    expect(result.read.contentProofKey).toBe(
      `sha256:${createHash('sha256').update(encoded).digest('hex')}`,
    );
    expect(JSON.stringify(result)).not.toContain('<body>');
  });

  it('binds every exact raw XML/text/direct-getter observation to content, independent of labels and sequence', async () => {
    const base = successful(await collectWordTemplateRead(binding, fixture().port)).read;
    const renamed = successful(
      await collectWordTemplateRead(
        {
          ...binding,
          readSequence: 8,
          diagnosticName: 'another name',
          ownerId: 'another local label',
        },
        fixture().port,
      ),
    ).read;
    expect(renamed.contentProofKey).toBe(base.contentProofKey);
    for (const options of [
      { bodyXml: '<pkg:package>body  package</pkg:package>' },
      { paragraphs: [paragraph({ xml: '<pkg:package>paragraph  package</pkg:package>' })] },
      { paragraphs: [paragraph({ text: 'different text' })] },
      { paragraphs: [paragraph({ nameAscii: 'changed' })] },
      { paragraphs: [paragraph({ nameOther: 'changed' })] },
      { paragraphs: [paragraph({ nameFarEast: 'changed' })] },
      { paragraphs: [paragraph({ size: 13 })] },
      { paragraphs: [paragraph({ lineSpacing: 34 })] },
      { paragraphs: [paragraph({ alignment: 'Right' })] },
      { paragraphs: [paragraph({ isListItem: true })] },
      { paragraphs: [paragraph({ tableNestingLevel: 1 })] },
      { sections: [section({ topMargin: 73 })] },
      { tables: [{}] },
      { revision: 'TrackAll' },
    ]) {
      const changed = successful(
        await collectWordTemplateRead(binding, fixture(options).port),
      ).read;
      expect(changed.contentProofKey).not.toBe(base.contentProofKey);
    }
  });

  it.each([
    'topMargin',
    'rightMargin',
    'bottomMargin',
    'leftMargin',
    'headerDistance',
    'footerDistance',
  ] as const)('preserves %s negative zero and a different full A content key', async (field) => {
    const zero = successful(
      await collectWordTemplateRead(binding, fixture({ sections: [section({ [field]: 0 })] }).port),
    ).read;
    const negative = successful(
      await collectWordTemplateRead(
        binding,
        fixture({ sections: [section({ [field]: -0 })] }).port,
      ),
    ).read;
    expect(negative.contentProofKey).not.toBe(zero.contentProofKey);
    expect(await documentTemplateReadContentKey(negative)).not.toBe(
      await documentTemplateReadContentKey(zero),
    );
    const property = [
      'marginTop',
      'marginRight',
      'marginBottom',
      'marginLeft',
      'headerDistance',
      'footerDistance',
    ][
      [
        'topMargin',
        'rightMargin',
        'bottomMargin',
        'leftMargin',
        'headerDistance',
        'footerDistance',
      ].indexOf(field)
    ]!;
    const observed = negative.locations[1]!.properties[property as 'marginTop'];
    expect(observed?.status).toBe('known');
    if (observed?.status === 'known')
      expect(Object.is((observed.value as { value: number }).value, -0)).toBe(true);
  });

  it('is independent across calls and exposes conservative immutable budgets', async () => {
    const one = fixture();
    const two = fixture();
    const [first, second] = await Promise.all([
      collectWordTemplateRead(binding, one.port),
      collectWordTemplateRead({ ...binding, readSequence: 8 }, two.port),
    ]);
    expect(successful(first).read).not.toBe(successful(second).read);
    expect(successful(first).read.contentProofKey).toBe(successful(second).read.contentProofKey);
    expect(Object.isFrozen(wordTemplateCollectorLimits)).toBe(true);
    expect(wordTemplateCollectorLimits.locations).toBe(1500);
  });
});
