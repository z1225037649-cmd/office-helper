import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { HostAdapter } from '../core/contracts';
import type { DocumentTemplateReadView } from '../features/document-styles/template-native-contract';
import type { TemplatePreflightLocation } from '../features/document-styles/template-preflight';
import { templateSectionPropertyNames } from '../features/document-styles/template-spec';
import {
  downloadWordTemplatePreflightEvidence,
  WordTemplatePreflightPreview,
} from '../ui/WordTemplatePreflightPreview';
import type {
  WordTemplateDiagnosticCapture,
  WordTemplateReadPair,
} from './word-template-diagnostic';
import {
  wordTemplatePreflightLocationKey,
  WordTemplatePreflightController,
} from './word-template-preflight-controller';

type Mutable<T> = T extends object ? { -readonly [K in keyof T]: Mutable<T[K]> } : T;

/** Synthetic returned observations; native-looking labels are not authentication. */
function read(sequence = 1): Mutable<DocumentTemplateReadView> {
  return {
    kind: 'document-template-native-read-view',
    nativeVerified: false,
    writePermission: false,
    restorePermission: false,
    source: 'office-word-native-observation',
    adapterSession: 'synthetic-adapter',
    ownerId: 'synthetic-owner',
    lifetimeGeneration: 0,
    readSequence: sequence,
    contentProofKey: 'opaque:synthetic-body',
    requirements: {
      wordApi13: { status: 'known', value: true },
      wordApiDesktop13: { status: 'known', value: true },
    },
    identity: { status: 'known', value: 'unproven' },
    revisions: { status: 'known', value: 'Off' },
    tables: { status: 'known', value: 0 },
    sections: { status: 'known', value: 1 },
    locations: [
      {
        kind: 'paragraph',
        index: 0,
        id: 'paragraph:0',
        pureSupport: 'unknown',
        carrier: 'unknown',
        properties: {
          fontEastAsia: { status: 'known', value: '宋体', directOrigin: 'unproven' },
          fontSize: { status: 'known', value: { unit: 'pt', value: 12 }, directOrigin: 'unproven' },
          lineSpacing: { status: 'unavailable', reason: 'unproven', directOrigin: 'unproven' },
          alignment: { status: 'known', value: 'left', directOrigin: 'unproven' },
        },
      },
      {
        kind: 'section',
        index: 0,
        id: 'section:0',
        pureSupport: 'unknown',
        carrier: 'not-applicable',
        properties: Object.fromEntries(
          templateSectionPropertyNames.map((property) => [
            property,
            { status: 'known', value: { unit: 'pt', value: 36 }, directOrigin: 'unproven' },
          ]),
        ),
      },
    ],
  };
}

function capture(input = read()): Mutable<WordTemplateDiagnosticCapture> {
  return {
    kind: 'word-template-read-diagnostic',
    usage: 'observation-only',
    startedAt: '2026-12-11T20:00:00.000Z',
    completedAt: '2026-12-11T20:00:01.000Z',
    scope: 'main-document-body',
    atomicSnapshotVerified: false,
    nativeIdentityVerified: false,
    sameUrlReplacementDetection: false,
    bodyRange: 'equal-before-and-after',
    nativeVerified: false,
    writePermission: false,
    restorePermission: false,
    result: {
      ok: true,
      read: input,
      requirementsSummary: { wordApi13: true, wordApi14: true, wordApiDesktop13: true },
      nativeVerified: false,
      writePermission: false,
      restorePermission: false,
    },
  };
}

function failure(): WordTemplateDiagnosticCapture {
  const base = capture();
  delete base.bodyRange;
  return {
    ...base,
    result: {
      ok: false,
      failure: { code: 'invalid-native-return', stage: 'paragraph-font-size' },
      nativeVerified: false,
      writePermission: false,
      restorePermission: false,
    },
  };
}

function deferred<T>() {
  let resolve!: (value: T | PromiseLike<T>) => void;
  let reject!: (reason?: unknown) => void;
  const promise = new Promise<T>((yes, no) => {
    resolve = yes;
    reject = no;
  });
  return { promise, resolve, reject };
}

function host(
  inputs: (WordTemplateDiagnosticCapture | Promise<WordTemplateDiagnosticCapture>)[] = [
    capture(),
    capture(read(2)),
  ],
  id = 'office',
  kind = 'text',
) {
  const queue = [...inputs];
  const collect = vi.fn(async (_signal?: AbortSignal, _pair?: WordTemplateReadPair) => {
    const next = queue.shift();
    if (!next) throw new Error('Unexpected additional native read');
    return await next;
  });
  const apply = vi.fn(() => {
    throw new Error('A preview must never write');
  });
  const undo = vi.fn(() => {
    throw new Error('A preview must never undo');
  });
  const readSelection = vi.fn(() => {
    throw new Error('No unrelated host reads');
  });
  const adapter = {
    info: { id, kind },
    captureWordTemplateReadDiagnostic: collect,
    apply,
    undo,
    readSelection,
  } as unknown as HostAdapter;
  return { adapter, collect, apply, undo, readSelection };
}

function locations(controller: WordTemplatePreflightController) {
  const result = controller.snapshot.baseline?.result;
  if (!result?.ok) throw new Error('Expected a successful baseline');
  return result.read.locations;
}

function chooseAll(controller: WordTemplatePreflightController, preserve = false) {
  for (const location of locations(controller))
    expect(
      controller.choose(
        location,
        preserve ? 'preserve' : location.kind === 'paragraph' ? 'title' : 'document-section',
      ),
    ).toBe(true);
}

function codes(controller: WordTemplatePreflightController) {
  return controller.snapshot.report?.blockers.map((blocker) => blocker.code) ?? [];
}

async function prepared(inputs?: Parameters<typeof host>[0]) {
  const fixture = host(inputs);
  const controller = new WordTemplatePreflightController(fixture.adapter);
  expect(await controller.collectBaseline()).toBe(true);
  chooseAll(controller);
  expect(await controller.preview()).toBe(true);
  return { ...fixture, controller };
}

function noWrites(fixture: ReturnType<typeof host>) {
  expect(fixture.apply).not.toHaveBeenCalled();
  expect(fixture.undo).not.toHaveBeenCalled();
  expect(fixture.readSelection).not.toHaveBeenCalled();
}

beforeEach(() => vi.stubEnv('DEV', true));
afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllEnvs();
  vi.unstubAllGlobals();
});

describe('Word DEV template read/compare controller', () => {
  it('does not read on construction, subscription, selection or export; explicit actions read exactly twice', async () => {
    const fixture = host();
    const controller = new WordTemplatePreflightController(fixture.adapter);
    const listener = vi.fn();
    controller.subscribe(listener);
    expect(controller.snapshot.choices).toEqual({});
    expect(controller.exportEvidence(fixture.adapter)).toBeUndefined();
    expect(fixture.collect).not.toHaveBeenCalled();
    expect(await controller.collectBaseline()).toBe(true);
    expect(fixture.collect).toHaveBeenCalledTimes(1);
    expect(controller.snapshot.choices).toEqual({});
    expect(controller.snapshot.fresh).toBeUndefined();
    chooseAll(controller);
    expect(fixture.collect).toHaveBeenCalledTimes(1);
    expect(await controller.preview()).toBe(true);
    expect(fixture.collect).toHaveBeenCalledTimes(2);
    expect(listener).toHaveBeenCalled();
    expect(controller.snapshot.report?.items).toHaveLength(10);
    expect(
      controller.snapshot.report?.items.find((item) => item.property === 'fontSize'),
    ).toMatchObject({
      before: { status: 'known', value: { unit: 'pt', value: 12 } },
      target: { unit: 'pt', value: 22 },
      comparison: 'different',
    });
    noWrites(fixture);
  });

  it('keeps every existing native write/readback/restore and identity/carrier gate in a real preflight report', async () => {
    const fixture = await prepared();
    expect(codes(fixture.controller)).toEqual(
      expect.arrayContaining([
        'DOCUMENT_IDENTITY_UNPROVEN',
        'SPECIFICATION_UNRESOLVED',
        'PURE_TRANSFORM_UNSUPPORTED',
        'PROPERTY_UNAVAILABLE',
        'DIRECT_ORIGIN_UNPROVEN',
        'SECTION_ORIGINALS_UNPROVEN',
        'CARRIER_UNPROVEN',
        'NATIVE_OWNER_UNVERIFIED',
        'NATIVE_CONTEXT_UNVERIFIED',
        'PURE_XML_PROOF_UNVERIFIED',
        'NATIVE_WRITE_UNIMPLEMENTED',
        'NATIVE_READBACK_UNVERIFIED',
        'NATIVE_RESTORE_UNIMPLEMENTED',
      ]),
    );
    expect(fixture.controller.snapshot.report).toMatchObject({
      status: 'blocked',
      nativeVerified: false,
      writePermission: false,
      restorePermission: false,
      nativeOwnerVerified: false,
      nativeReadLeaseVerified: false,
      pureXmlVerified: false,
      usage: 'ordinary-read-data-only',
      sourceAuthority: 'caller-supplied-unverified',
    });
    const data = JSON.parse(fixture.controller.exportEvidence(fixture.adapter)!);
    expect(data.atomicSnapshotVerified).toBe(false);
    expect(data.nativeIdentityVerified).toBe(false);
    expect(data.referenceSha256).toBe(
      '2e913c50a6b843abf4f02b7dff17f46219a902a0f9cf9a3f9b6beb5e49a9571a',
    );
    expect(data.sourceAuthority).toBe('public-source-project-choice-not-user-or-unit-approval');
    expect(data.report).not.toHaveProperty('receipt');
    noWrites(fixture);
  });

  it('rejects incomplete location coverage before issuing a fresh read', async () => {
    const fixture = host();
    const controller = new WordTemplatePreflightController(fixture.adapter);
    await controller.collectBaseline();
    expect(await controller.preview()).toBe(false);
    controller.choose(locations(controller)[0]!, 'title');
    expect(await controller.preview()).toBe(false);
    expect(controller.snapshot.error).toContain('每个段落和节');
    expect(fixture.collect).toHaveBeenCalledTimes(1);
    expect(controller.snapshot.report).toBeUndefined();
  });

  it('rejects unknown and wrong-kind roles, foreign id/index/kind, and empty choices', async () => {
    const fixture = host();
    const controller = new WordTemplatePreflightController(fixture.adapter);
    await controller.collectBaseline();
    const paragraph = locations(controller)[0]!;
    const section = locations(controller)[1]!;
    for (const [location, role] of [
      [paragraph, ''],
      [paragraph, 'Normal'],
      [paragraph, 'document-section'],
      [section, 'title'],
      [{ ...paragraph, id: 'foreign' }, 'title'],
      [{ ...paragraph, index: 1 }, 'title'],
      [{ ...paragraph, kind: 'section' }, 'document-section'],
    ] as [TemplatePreflightLocation, string][])
      expect(controller.choose(location, role)).toBe(false);
    expect(controller.snapshot.choices).toEqual({});
    expect(fixture.collect).toHaveBeenCalledTimes(1);
  });

  it('preserves every explicit all-preserve location without converting it to a template request', async () => {
    const fixture = host();
    const controller = new WordTemplatePreflightController(fixture.adapter);
    await controller.collectBaseline();
    chooseAll(controller, true);
    await controller.preview();
    expect(controller.snapshot.report?.items).toEqual([]);
    expect(controller.snapshot.report?.preserved).toEqual(
      locations(controller).map(({ kind, index, id }) => ({ kind, index, id })),
    );
    expect(controller.snapshot.report?.writePermission).toBe(false);
    expect(codes(controller)).toContain('SPECIFICATION_UNRESOLVED');
    noWrites(fixture);
  });

  it.each(['proof', 'property', 'location'] as const)(
    'reports content drift from the actual fresh %s observation',
    async (change) => {
      const fresh = read(2);
      if (change === 'proof') fresh.contentProofKey = 'opaque:changed-body';
      if (change === 'property')
        fresh.locations[0]!.properties.fontSize = {
          status: 'known',
          value: { unit: 'pt', value: 18 },
          directOrigin: 'unproven',
        };
      if (change === 'location') fresh.locations[0]!.id = 'changed-location';
      const fixture = await prepared([capture(), capture(fresh)]);
      expect(codes(fixture.controller)).toContain('CONTENT_CHANGED');
      if (change === 'property')
        expect(
          fixture.controller.snapshot.report?.items.find((item) => item.property === 'fontSize')
            ?.before,
        ).toMatchObject({ value: { value: 18 } });
      if (change === 'location')
        expect(fixture.controller.snapshot.report?.items[0]?.before).toBeNull();
      expect(fixture.collect).toHaveBeenCalledTimes(2);
      noWrites(fixture);
    },
  );

  it.each([0, 1])(
    'keeps sequence %s blocked instead of manufacturing a newer fresh read',
    async (sequence) => {
      const fixture = await prepared([capture(), capture(read(sequence))]);
      expect(codes(fixture.controller)).toContain('FRESH_READ_NOT_NEWER');
      const exported = JSON.parse(fixture.controller.exportEvidence(fixture.adapter)!);
      expect(exported.fresh.result.read.readSequence).toBe(sequence);
    },
  );

  it.each(['adapterSession', 'ownerId', 'lifetimeGeneration'] as const)(
    'retains the %s drift blocker',
    async (field) => {
      const fresh = read(2);
      if (field === 'lifetimeGeneration') fresh[field] = 1;
      else fresh[field] = 'other';
      const fixture = await prepared([capture(), capture(fresh)]);
      expect(codes(fixture.controller)).toContain('OWNER_CHANGED');
    },
  );

  it('recollects a new baseline only on an explicit action and clears all earlier choices, fresh data and export', async () => {
    const fixture = await prepared([capture(), capture(read(2)), capture(read(3))]);
    const old = locations(fixture.controller)[0]!;
    expect(fixture.controller.exportEvidence(fixture.adapter)).toBeTypeOf('string');
    expect(await fixture.controller.collectBaseline()).toBe(true);
    expect(fixture.collect).toHaveBeenCalledTimes(3);
    expect(fixture.controller.snapshot.choices).toEqual({});
    expect(fixture.controller.snapshot.fresh).toBeUndefined();
    expect(fixture.controller.snapshot.report).toBeUndefined();
    expect(fixture.controller.exportEvidence(fixture.adapter)).toBeUndefined();
    expect(await fixture.controller.preview()).toBe(false);
    expect(fixture.controller.choose(old, 'title')).toBe(true); // Explicit action; never auto-carried.
    expect(Object.keys(fixture.controller.snapshot.choices)).toHaveLength(1);
  });

  it('invalidates the report/export when a role changes and does not automatically reread', async () => {
    const fixture = await prepared();
    fixture.controller.choose(locations(fixture.controller)[0]!, 'body');
    expect(fixture.controller.snapshot.report).toBeUndefined();
    expect(fixture.controller.snapshot.fresh).toBeUndefined();
    expect(fixture.controller.exportEvidence(fixture.adapter)).toBeUndefined();
    expect(fixture.collect).toHaveBeenCalledTimes(2);
  });

  it('cancels a pending baseline, rejects overlapping reads and ignores a late success until the native slot settles', async () => {
    const pending = deferred<WordTemplateDiagnosticCapture>();
    const fixture = host([pending.promise, capture(read(2))]);
    const controller = new WordTemplatePreflightController(fixture.adapter);
    const first = controller.collectBaseline();
    expect(await controller.collectBaseline()).toBe(false);
    controller.cancel();
    expect(fixture.collect.mock.calls[0]![0]?.aborted).toBe(true);
    expect(controller.snapshot.busy).toBe(true);
    expect(await controller.collectBaseline()).toBe(false);
    pending.resolve(capture());
    expect(await first).toBe(false);
    expect(controller.snapshot).toMatchObject({ busy: false, cancelled: true, choices: {} });
    expect(controller.snapshot.capture).toBeUndefined();
    expect(await controller.collectBaseline()).toBe(true);
    expect(fixture.collect).toHaveBeenCalledTimes(2);
    expect(controller.snapshot.choices).toEqual({});
    noWrites(fixture);
  });

  it('does not publish raw late failures after cancellation', async () => {
    const pending = deferred<WordTemplateDiagnosticCapture>();
    const fixture = host([pending.promise]);
    const controller = new WordTemplatePreflightController(fixture.adapter);
    const first = controller.collectBaseline();
    controller.cancel();
    pending.reject(new Error('SECRET NATIVE MESSAGE'));
    expect(await first).toBe(false);
    expect(JSON.stringify(controller.snapshot)).not.toContain('SECRET');
    expect(controller.snapshot.error).toBe('');
  });

  it('cancels during the real preflight digest and publishes no late comparison or export', async () => {
    const fixture = host();
    const controller = new WordTemplatePreflightController(fixture.adapter);
    await controller.collectBaseline();
    chooseAll(controller);
    const started = deferred<void>();
    const release = deferred<void>();
    const digest = crypto.subtle.digest.bind(crypto.subtle);
    let first = true;
    vi.spyOn(crypto.subtle, 'digest').mockImplementation(async (algorithm, data) => {
      const result = await digest(algorithm, data);
      if (first) {
        first = false;
        started.resolve();
        await release.promise;
      }
      return result;
    });
    const preview = controller.preview();
    await started.promise;
    controller.cancel();
    expect(controller.snapshot.busy).toBe(true);
    release.resolve();
    expect(await preview).toBe(false);
    expect(controller.snapshot.report).toBeUndefined();
    expect(controller.exportEvidence(fixture.adapter)).toBeUndefined();
    expect(controller.snapshot.busy).toBe(false);
    noWrites(fixture);
  });

  it('switches host during a pending fresh read and ignores that old promise after the new baseline succeeds', async () => {
    const oldFresh = deferred<WordTemplateDiagnosticCapture>();
    const a = host([capture(), oldFresh.promise]);
    const bRead = read();
    bRead.ownerId = 'B-owner';
    const b = host([capture(bRead)]);
    const controller = new WordTemplatePreflightController(a.adapter);
    await controller.collectBaseline();
    chooseAll(controller);
    const old = controller.preview();
    controller.setHost(b.adapter);
    expect(a.collect.mock.calls[1]![0]?.aborted).toBe(true);
    expect(controller.snapshot.baseline).toBeUndefined();
    expect(controller.snapshot.choices).toEqual({});
    expect(await controller.collectBaseline()).toBe(true);
    const before = controller.snapshot;
    oldFresh.resolve(capture(read(2)));
    expect(await old).toBe(false);
    expect(controller.snapshot).toBe(before);
    expect(controller.snapshot.baseline?.result).toMatchObject({ read: { ownerId: 'B-owner' } });
    expect(controller.exportEvidence(a.adapter)).toBeUndefined();
    noWrites(a);
    noWrites(b);
  });

  it('disposes on unmount without publishing a late read, and cannot restart or export', async () => {
    const pending = deferred<WordTemplateDiagnosticCapture>();
    const fixture = host([pending.promise]);
    const controller = new WordTemplatePreflightController(fixture.adapter);
    const listener = vi.fn();
    controller.subscribe(listener);
    const active = controller.collectBaseline();
    controller.dispose();
    const calls = listener.mock.calls.length;
    pending.resolve(capture());
    expect(await active).toBe(false);
    expect(listener).toHaveBeenCalledTimes(calls);
    expect(fixture.collect.mock.calls[0]![0]?.aborted).toBe(true);
    expect(await controller.collectBaseline()).toBe(false);
    expect(await controller.preview()).toBe(false);
    expect(controller.exportEvidence(fixture.adapter)).toBeUndefined();
    expect(controller.snapshot.baseline).toBeUndefined();
  });

  it('owns frozen detached captures/choices and does not observe later mutations of host-returned objects', async () => {
    const original = capture();
    const fixture = host([original, capture(read(2))]);
    const controller = new WordTemplatePreflightController(fixture.adapter);
    await controller.collectBaseline();
    if (!original.result.ok) throw new Error();
    original.result.read.ownerId = 'mutated';
    original.result.read.locations[0]!.id = 'mutated';
    const p = locations(controller)[0]!;
    expect(p.id).toBe('paragraph:0');
    expect(() => {
      (p as Mutable<typeof p>).id = 'changed';
    }).toThrow();
    controller.choose(p, 'title');
    expect(() => {
      (controller.snapshot.choices as Record<string, unknown>)[
        wordTemplatePreflightLocationKey(p)
      ] = {};
    }).toThrow();
    chooseAll(controller);
    await controller.preview();
    expect(codes(controller)).not.toContain('OWNER_CHANGED');
    expect(codes(controller)).not.toContain('CONTENT_CHANGED');
  });

  it('keeps subscriber exceptions from causing duplicate calls or failed read lifetimes', async () => {
    const fixture = host();
    const controller = new WordTemplatePreflightController(fixture.adapter);
    controller.subscribe(() => {
      throw new Error('display callback');
    });
    expect(await controller.collectBaseline()).toBe(true);
    chooseAll(controller);
    expect(await controller.preview()).toBe(true);
    expect(fixture.collect).toHaveBeenCalledTimes(2);
    expect(controller.snapshot.busy).toBe(false);
  });

  it('pairs explicit reads privately and releases the right lifetime on replacement, cancel, adapter change and disposal', async () => {
    const a = host([capture(), capture(read(2)), capture(), capture()]);
    const b = host();
    const controller = new WordTemplatePreflightController(a.adapter);
    await controller.collectBaseline();
    const first = a.collect.mock.calls[0]![1]!;
    expect(first.phase).toBe('baseline');
    chooseAll(controller);
    await controller.preview();
    const fresh = a.collect.mock.calls[1]![1]!;
    expect(fresh.phase).toBe('fresh');
    expect(fresh.lifetime).toBe(first.lifetime);
    expect(first.lifetime.aborted).toBe(false);
    expect(controller.exportEvidence(a.adapter)).not.toContain('"lifetime"');
    await controller.collectBaseline();
    expect(first.lifetime.aborted).toBe(true);
    const second = a.collect.mock.calls[2]![1]!;
    expect(second.lifetime.aborted).toBe(false);
    controller.cancel();
    expect(second.lifetime.aborted).toBe(true);
    await controller.collectBaseline();
    controller.setHost(b.adapter);
    expect(a.collect.mock.calls[3]![1]!.lifetime.aborted).toBe(true);
    await controller.collectBaseline();
    controller.dispose();
    expect(b.collect.mock.calls[0]![1]!.lifetime.aborted).toBe(true);
  });

  it('discards the baseline and requires a new read after a tracked range mismatch', async () => {
    const f = host([capture(), { ...failure(), bodyRange: 'different-after' }]);
    const controller = new WordTemplatePreflightController(f.adapter);
    await controller.collectBaseline();
    chooseAll(controller);
    expect(await controller.preview()).toBe(false);
    expect(controller.snapshot.baseline).toBeUndefined();
    expect(controller.snapshot.choices).toEqual({});
    expect(controller.snapshot.error).toContain('重新采集基线');
    expect(await controller.preview()).toBe(false);
    expect(f.collect).toHaveBeenCalledTimes(2);
    expect(f.collect.mock.calls[0]![1]!.lifetime.aborted).toBe(true);
    expect(controller.exportEvidence(f.adapter)).toBeUndefined();
  });

  it.each([
    ['body-ooxml', '正文或格式不一致'],
    ['revisions', '修订状态不一致'],
  ] as const)('discards the baseline and previous evidence on %s drift', async (stage, reason) => {
    const drift = { ...failure(), bodyRange: 'incomplete' as const };
    Object.assign(drift.result, { failure: { code: 'invalidated', stage } });
    const f = host([drift, capture(), capture(read(2)), drift]);
    const controller = new WordTemplatePreflightController(f.adapter);
    expect(await controller.collectBaseline()).toBe(false);
    expect(controller.snapshot.error).toContain(reason);
    expect(f.collect.mock.calls[0]![1]!.lifetime.aborted).toBe(true);
    expect(await controller.collectBaseline()).toBe(true);
    chooseAll(controller);
    expect(await controller.preview()).toBe(true);
    expect(controller.exportEvidence(f.adapter)).toBeDefined();
    expect(await controller.preview()).toBe(false);
    expect(controller.snapshot.error).toContain(reason);
    expect(controller.snapshot.baseline).toBeUndefined();
    expect(controller.snapshot.choices).toEqual({});
    expect(controller.snapshot.report).toBeUndefined();
    expect(controller.exportEvidence(f.adapter)).toBeUndefined();
    expect(f.collect.mock.calls[1]![1]!.lifetime.aborted).toBe(true);
    expect(await controller.preview()).toBe(false);
    expect(f.collect).toHaveBeenCalledTimes(4);
    noWrites(f);
  });

  it.each([undefined, 'incomplete', 'unknown'])(
    'rejects a paired success with range status %s on either read',
    async (status) => {
      const invalid = capture();
      if (status === undefined) delete invalid.bodyRange;
      else Object.assign(invalid, { bodyRange: status });
      const f = host([invalid, capture(), invalid]);
      const controller = new WordTemplatePreflightController(f.adapter);
      expect(await controller.collectBaseline()).toBe(false);
      expect(f.collect.mock.calls[0]![1]!.lifetime.aborted).toBe(true);
      expect(await controller.collectBaseline()).toBe(true);
      chooseAll(controller);
      expect(await controller.preview()).toBe(false);
      expect(f.collect.mock.calls[1]![1]!.lifetime.aborted).toBe(true);
      expect(controller.snapshot.baseline).toBeUndefined();
      expect(controller.snapshot.choices).toEqual({});
      expect(controller.exportEvidence(f.adapter)).toBeUndefined();
      expect(await controller.preview()).toBe(false);
      expect(f.collect).toHaveBeenCalledTimes(3);
    },
  );

  it('retires a previous report when the next paired read throws', async () => {
    const f = await prepared();
    expect(f.controller.exportEvidence(f.adapter)).toBeDefined();
    f.collect.mockRejectedValueOnce(new Error('PRIVATE'));
    expect(await f.controller.preview()).toBe(false);
    expect(f.collect.mock.calls[0]![1]!.lifetime.aborted).toBe(true);
    expect(f.controller.snapshot.baseline).toBeUndefined();
    expect(f.controller.snapshot.choices).toEqual({});
    expect(f.controller.snapshot.report).toBeUndefined();
    expect(f.controller.exportEvidence(f.adapter)).toBeUndefined();
    expect(JSON.stringify(f.controller.snapshot)).not.toContain('PRIVATE');
    expect(await f.controller.preview()).toBe(false);
    expect(f.collect).toHaveBeenCalledTimes(3);
  });

  it('retains ordinary collector failures without constructing a baseline or a fake comparison', async () => {
    const fixture = host([failure(), capture(), failure()]);
    const controller = new WordTemplatePreflightController(fixture.adapter);
    expect(await controller.collectBaseline()).toBe(false);
    expect(controller.snapshot.capture?.result.ok).toBe(false);
    expect(controller.snapshot.baseline).toBeUndefined();
    expect(await controller.collectBaseline()).toBe(true);
    chooseAll(controller);
    expect(await controller.preview()).toBe(false);
    expect(controller.snapshot.fresh?.result.ok).toBe(false);
    expect(controller.snapshot.baseline?.result.ok).toBe(true);
    expect(controller.snapshot.report).toBeUndefined();
    expect(controller.exportEvidence(fixture.adapter)).toBeUndefined();
    noWrites(fixture);
  });

  it('rejects permission-upgraded or malformed returned observations without normalizing them into safety', async () => {
    const upgraded = capture();
    Object.assign(upgraded, { nativeVerified: true });
    const invalid = capture();
    if (!invalid.result.ok) throw new Error();
    invalid.result.read.locations.push(structuredClone(invalid.result.read.locations[0]!));
    const fixture = host([upgraded, invalid]);
    const controller = new WordTemplatePreflightController(fixture.adapter);
    expect(await controller.collectBaseline()).toBe(false);
    expect(await controller.collectBaseline()).toBe(false);
    expect(controller.snapshot.baseline).toBeUndefined();
    expect(controller.snapshot.nativeVerified).toBe(false);
    expect(controller.snapshot.writePermission).toBe(false);
    noWrites(fixture);
  });

  it.each([
    ['mock', 'text'],
    ['wps', 'text'],
    ['office', 'sheet'],
  ])('never reads unsupported %s/%s adapters', async (id, kind) => {
    const fixture = host(undefined, id, kind);
    const controller = new WordTemplatePreflightController(fixture.adapter);
    expect(await controller.collectBaseline()).toBe(false);
    expect(await controller.preview()).toBe(false);
    expect(fixture.collect).not.toHaveBeenCalled();
  });

  it('enforces the production gate on both native actions and exporting an already completed DEV report', async () => {
    const fixture = await prepared();
    vi.stubEnv('DEV', false);
    expect(await fixture.controller.collectBaseline()).toBe(false);
    expect(await fixture.controller.preview()).toBe(false);
    expect(fixture.controller.choose(locations(fixture.controller)[0]!, 'body')).toBe(false);
    expect(fixture.controller.exportEvidence(fixture.adapter)).toBeUndefined();
    expect(fixture.collect).toHaveBeenCalledTimes(2);
    noWrites(fixture);
  });
});

describe('DEV preview rendering and explicit local export', () => {
  it('shows the mark-only font difference while keeping scalar and write blockers', async () => {
    const baseline = read();
    const paragraph = baseline.locations[0]!;
    paragraph.properties.fontEastAsia = { status: 'mixed', directOrigin: 'unproven' };
    paragraph.eastAsiaOrigins = { mark: '仿宋_GB2312', text: '方正小标宋简体', runCount: 5 };
    const fixture = await prepared([capture(baseline), capture({ ...baseline, readSequence: 2 })]);
    const html = renderToStaticMarkup(
      createElement(WordTemplatePreflightPreview, {
        view: fixture.controller.snapshot,
        disabled: false,
        onChoose: vi.fn(),
        onPreview: vi.fn(),
        onDownload: vi.fn(),
      }),
    );
    expect(html).toContain('段落标记为「仿宋_GB2312」，5 处文字均为「方正小标宋简体」。');
    expect(html).toContain('文字已符合，仅段落标记不同。');
    const report = fixture.controller.snapshot.report!;
    expect(report.items.filter((item) => item.eastAsiaOrigins)).toMatchObject([
      {
        property: 'fontEastAsia',
        comparison: 'unavailable',
        eastAsiaOrigins: paragraph.eastAsiaOrigins,
      },
    ]);
    for (const code of ['PROPERTY_UNAVAILABLE', 'DIRECT_ORIGIN_UNPROVEN'])
      expect(report.blockers).toContainEqual(
        expect.objectContaining({ code, property: 'fontEastAsia' }),
      );
    expect(report.writePermission).toBe(false);
    expect(report.restorePermission).toBe(false);
    noWrites(fixture);
  });
  it('renders every position initially unselected without firing callbacks or native calls', async () => {
    const fixture = host();
    const controller = new WordTemplatePreflightController(fixture.adapter);
    await controller.collectBaseline();
    const onChoose = vi.fn();
    const onPreview = vi.fn();
    const onDownload = vi.fn();
    const html = renderToStaticMarkup(
      createElement(WordTemplatePreflightPreview, {
        view: controller.snapshot,
        disabled: false,
        onChoose,
        onPreview,
        onDownload,
      }),
    );
    expect(html.match(/请选择角色或保留原样/gu)).toHaveLength(2);
    expect(html).toContain('已明确选择 0／2');
    expect(html).toContain('非用户提供或单位批准模板');
    expect(html).toContain('再次读取并预览属性差异（只读）');
    expect(onChoose).not.toHaveBeenCalled();
    expect(onPreview).not.toHaveBeenCalled();
    expect(onDownload).not.toHaveBeenCalled();
    expect(fixture.collect).toHaveBeenCalledTimes(1);
  });

  it('renders actual property values/targets/unavailability and native blockers without an apply control', async () => {
    const fixture = await prepared();
    const html = renderToStaticMarkup(
      createElement(WordTemplatePreflightPreview, {
        view: fixture.controller.snapshot,
        disabled: false,
        onChoose: vi.fn(),
        onPreview: vi.fn(),
        onDownload: vi.fn(),
      }),
    );
    expect(html).toContain('12 pt');
    expect(html).toContain('22 pt');
    expect(html).toContain('不可比较');
    expect(html).toContain('CARRIER_UNPROVEN');
    expect(html).toContain('NATIVE_CONTEXT_UNVERIFIED');
    // Later hard gates are on page 2; pagination must not drop export evidence.
    expect(JSON.parse(fixture.controller.exportEvidence(fixture.adapter)!).report.blockers).toEqual(
      expect.arrayContaining([expect.objectContaining({ code: 'NATIVE_RESTORE_UNIMPLEMENTED' })]),
    );
    expect(html).toContain('writePermission=false');
    expect(html).toContain('下载本次基线／复核／角色与只读预检 JSON');
    expect(html).not.toContain('确认应用');
    expect(html).not.toContain('恢复格式</button>');
    vi.stubEnv('DEV', false);
    expect(
      renderToStaticMarkup(
        createElement(WordTemplatePreflightPreview, {
          view: fixture.controller.snapshot,
          disabled: false,
          onChoose: vi.fn(),
          onPreview: vi.fn(),
          onDownload: vi.fn(),
        }),
      ),
    ).toBe('');
  });

  it('paginates display while retaining all explicit bindings and all comparison evidence', async () => {
    const baseline = read();
    const paragraph = baseline.locations[0]!;
    baseline.locations = [
      ...Array.from({ length: 22 }, (_, index) => ({
        ...structuredClone(paragraph),
        index,
        id: `p${index}`,
      })),
      baseline.locations[1]!,
    ];
    const fresh = structuredClone(baseline);
    fresh.readSequence = 2;
    const fixture = await prepared([capture(baseline), capture(fresh)]);
    const html = renderToStaticMarkup(
      createElement(WordTemplatePreflightPreview, {
        view: fixture.controller.snapshot,
        disabled: false,
        onChoose: vi.fn(),
        onPreview: vi.fn(),
        onDownload: vi.fn(),
      }),
    );
    expect(html.match(/<select/gu)).toHaveLength(20);
    const data = JSON.parse(fixture.controller.exportEvidence(fixture.adapter)!);
    expect(data.bindings.locations).toHaveLength(23);
    expect(data.report.items).toHaveLength(94);
    expect(html).toContain('下一组位置');
    expect(html).toContain('下一组属性');
    expect(html).toContain('下一组阻断');
    expect(fixture.collect).toHaveBeenCalledTimes(2);
  });

  it('downloads one immutable complete envelope only on explicit DEV/matching-host request and preserves -0 numbers', async () => {
    const baseline = read();
    baseline.locations[1]!.properties.marginTop = {
      status: 'known',
      value: { unit: 'pt', value: -0 },
      directOrigin: 'unproven',
    };
    baseline.locations[0]!.id = 'literal "-0"';
    const fresh = structuredClone(baseline);
    fresh.readSequence = 2;
    const fixture = await prepared([capture(baseline), capture(fresh)]);
    const json = fixture.controller.exportEvidence(fixture.adapter)!;
    const data = JSON.parse(json);
    expect(
      Object.is(data.baseline.result.read.locations[1].properties.marginTop.value.value, -0),
    ).toBe(true);
    expect(
      Object.is(data.fresh.result.read.locations[1].properties.marginTop.value.value, -0),
    ).toBe(true);
    expect(
      Object.is(
        data.report.items.find((item: { property: string }) => item.property === 'marginTop').before
          .value.value,
        -0,
      ),
    ).toBe(true);
    expect(data.bindings.locations[0].id).toBe('literal "-0"');
    expect(data.bindings.locations).toHaveLength(2);
    expect(data.report.writePermission).toBe(false);
    const anchor = { href: '', download: '', click: vi.fn(), remove: vi.fn() };
    const appendChild = vi.fn();
    vi.stubGlobal('document', { createElement: vi.fn(() => anchor), body: { appendChild } });
    const createObjectURL = vi.fn((_blob: Blob) => 'blob:template-preflight');
    const revokeObjectURL = vi.fn();
    vi.stubGlobal('URL', { createObjectURL, revokeObjectURL });
    const setTimeout = vi.fn();
    vi.stubGlobal('window', { setTimeout });
    expect(createObjectURL).not.toHaveBeenCalled();
    downloadWordTemplatePreflightEvidence(host().adapter, fixture.controller);
    vi.stubEnv('DEV', false);
    downloadWordTemplatePreflightEvidence(fixture.adapter, fixture.controller);
    expect(createObjectURL).not.toHaveBeenCalled();
    vi.stubEnv('DEV', true);
    downloadWordTemplatePreflightEvidence(fixture.adapter, fixture.controller);
    expect(await createObjectURL.mock.calls[0]![0].text()).toBe(json);
    expect(anchor.download).toBe('word-template-read-only-preflight.json');
    expect(anchor.click).toHaveBeenCalledOnce();
    expect(anchor.remove).toHaveBeenCalledOnce();
    expect(appendChild).toHaveBeenCalledWith(anchor);
    (setTimeout.mock.calls[0]![0] as () => void)();
    expect(revokeObjectURL).toHaveBeenCalledWith('blob:template-preflight');
    expect(fixture.controller.exportEvidence(fixture.adapter)).toBe(json);
    fixture.controller.cancel();
    downloadWordTemplatePreflightEvidence(fixture.adapter, fixture.controller);
    expect(anchor.click).toHaveBeenCalledOnce();
    expect(fixture.collect).toHaveBeenCalledTimes(2);
    noWrites(fixture);
  });
});
