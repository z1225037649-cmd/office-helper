import { afterEach, describe, expect, it, vi } from 'vitest';
import type { DocumentTemplateReadView } from './template-native-contract';
import {
  inspectDocumentTemplatePreflight,
  type DocumentTemplatePreflightReport,
  type TemplatePreflightBlockerCode,
} from './template-preflight';
import {
  templateSectionPropertyNames,
  type DocumentTemplateSpec,
  type TemplatePropertyName,
  type TemplatePropertyValue,
} from './template-spec';

type Mutable<T> = T extends object ? { -readonly [K in keyof T]: Mutable<T[K]> } : T;

/** All native-looking labels below are synthetic caller claims. */
function view(sequence = 1): Mutable<DocumentTemplateReadView> {
  return {
    kind: 'document-template-native-read-view',
    nativeVerified: false,
    writePermission: false,
    restorePermission: false,
    source: 'office-word-native-observation',
    adapterSession: 'synthetic-session',
    ownerId: 'synthetic-owner',
    lifetimeGeneration: 0,
    readSequence: sequence,
    contentProofKey: 'opaque:synthetic-content',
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
        id: 'p0',
        pureSupport: 'supported',
        carrier: 'unverified-terminal-boundary',
        properties: {
          fontEastAsia: { status: 'known', value: 'Synthetic CJK', directOrigin: 'captured' },
          fontSize: { status: 'known', value: { unit: 'pt', value: 12 }, directOrigin: 'captured' },
          lineSpacing: {
            status: 'known',
            value: { mode: 'exact', unit: 'pt', value: 24 },
            directOrigin: 'captured',
          },
          alignment: { status: 'known', value: 'both', directOrigin: 'captured' },
        },
      },
      {
        kind: 'section',
        index: 0,
        id: 's0',
        pureSupport: 'supported',
        carrier: 'not-applicable',
        properties: Object.fromEntries(
          templateSectionPropertyNames.map((property) => [
            property,
            { status: 'known', value: { unit: 'pt', value: 36 }, directOrigin: 'captured' },
          ]),
        ),
      },
    ],
  };
}

function spec(): DocumentTemplateSpec {
  return {
    schemaVersion: 1,
    id: 'synthetic-template',
    version: '1',
    title: 'Synthetic specification',
    sources: [
      { id: 'source', title: 'Caller', reference: 'synthetic', provenance: 'caller-supplied' },
    ],
    scope: { documentRole: 'caller-role', applicability: 'synthetic' },
    unresolvedFields: [],
    rules: [
      {
        id: 'paragraph-rule',
        kind: 'paragraph',
        role: 'body',
        sourceIds: ['source'],
        properties: { fontSize: { unit: 'pt', value: 12 } },
      },
      {
        id: 'section-rule',
        kind: 'section',
        role: 'page',
        sourceIds: ['source'],
        properties: { marginTop: { unit: 'pt', value: 36 } },
      },
    ],
  };
}

function bindings(input = view(), roles: ('paragraph' | 'section')[] = ['paragraph']) {
  return {
    templateId: 'synthetic-template',
    templateVersion: '1',
    locations: input.locations.map(({ kind, index, id }) => ({
      kind,
      index,
      id,
      ...(roles.includes(kind)
        ? { disposition: 'role', role: kind === 'paragraph' ? 'body' : 'page' }
        : { disposition: 'preserve' }),
    })),
  };
}

function codes(report: DocumentTemplatePreflightReport): TemplatePreflightBlockerCode[] {
  return report.blockers.map(({ code }) => code);
}

async function assess(
  input = view(),
  specification = spec(),
  roles: ('paragraph' | 'section')[] = ['paragraph'],
) {
  return inspectDocumentTemplatePreflight(specification, bindings(input, roles), input, {
    ...input,
    readSequence: input.readSequence + 1,
  });
}

function deepFrozen(input: unknown): void {
  if (!input || typeof input !== 'object') return;
  expect(Object.isFrozen(input)).toBe(true);
  for (const value of Object.values(input)) deepFrozen(value);
}

afterEach(() => vi.restoreAllMocks());

describe('ordinary-data template preflight', () => {
  it('reports matching values but keeps every native gate closed', async () => {
    const report = await assess();
    expect(report.status).toBe('blocked');
    expect(report.items).toMatchObject([
      { property: 'fontSize', comparison: 'unchanged', before: { directOrigin: 'captured' } },
    ]);
    expect(codes(report)).toEqual([
      'CARRIER_UNPROVEN',
      'NATIVE_OWNER_UNVERIFIED',
      'NATIVE_CONTEXT_UNVERIFIED',
      'PURE_XML_PROOF_UNVERIFIED',
      'NATIVE_WRITE_UNIMPLEMENTED',
      'NATIVE_READBACK_UNVERIFIED',
      'NATIVE_RESTORE_UNIMPLEMENTED',
    ]);
    expect(report).toMatchObject({
      usage: 'ordinary-read-data-only',
      nativeVerified: false,
      writePermission: false,
      restorePermission: false,
      nativeOwnerVerified: false,
      nativeReadLeaseVerified: false,
      pureXmlVerified: false,
      sourceAuthority: 'caller-supplied-unverified',
      coverage: 'explicit-read-model-locations-only',
    });
    expect(report).not.toHaveProperty('receipt');
    expect(report).not.toHaveProperty('canUndo');
    expect(report).not.toHaveProperty('writer');
    deepFrozen(report);
  });

  it('only calls an explicit all-preserve assessment no-op, without granting permissions', async () => {
    const report = await assess(view(), spec(), []);
    expect(report.status).toBe('no-op');
    expect(report.blockers).toEqual([]);
    expect(report.items).toEqual([]);
    expect(report.preserved).toEqual([
      { kind: 'paragraph', index: 0, id: 'p0' },
      { kind: 'section', index: 0, id: 's0' },
    ]);
    expect(report.nativeReadLeaseVerified).toBe(false);
    expect(report.writePermission).toBe(false);
  });

  it('blocks section-only matching values through native owner/XML/write/restore gates', async () => {
    const report = await assess(view(), spec(), ['section']);
    expect(report.items[0]?.comparison).toBe('unchanged');
    expect(codes(report)).toContain('NATIVE_OWNER_UNVERIFIED');
    expect(codes(report)).toContain('PURE_XML_PROOF_UNVERIFIED');
    expect(codes(report)).toContain('NATIVE_RESTORE_UNIMPLEMENTED');
    expect(codes(report)).not.toContain('CARRIER_UNPROVEN');
    expect(codes(report)).not.toContain('SECTION_ORIGINALS_UNPROVEN');
  });

  it('merges disjoint rules for an explicit role without inferring roles from text', async () => {
    const specification = spec();
    specification.rules.push({
      id: 'other-paragraph-rule',
      kind: 'paragraph',
      role: 'body',
      sourceIds: ['source'],
      properties: { alignment: 'center' },
    });
    const report = await assess(view(), specification);
    expect(
      report.items.map(({ ruleId, property, comparison }) => [ruleId, property, comparison]),
    ).toEqual([
      ['paragraph-rule', 'fontSize', 'unchanged'],
      ['other-paragraph-rule', 'alignment', 'different'],
    ]);
    expect(report.items.every(({ sourceIds }) => sourceIds[0] === 'source')).toBe(true);
    expect(report.preserved).toHaveLength(1);
  });

  it('does not accept the same view or a non-increasing sequence as a fresh read', async () => {
    const input = view();
    for (const readSequence of [0, 1]) {
      const report = await inspectDocumentTemplatePreflight(spec(), bindings(input, []), input, {
        ...input,
        readSequence,
      });
      expect(codes(report)).toContain('FRESH_READ_NOT_NEWER');
    }
  });

  it('ignores only sequence and diagnostic name in content comparison', async () => {
    const input = view();
    const report = await inspectDocumentTemplatePreflight(spec(), bindings(input, []), input, {
      ...input,
      readSequence: 2,
      diagnosticName: 'another display name',
    });
    expect(report.expectedContentKey).toBe(report.freshContentKey);
    expect(report.status).toBe('no-op');
  });

  it.each(['adapterSession', 'ownerId', 'lifetimeGeneration'] as const)(
    'detects %s drift independently of the supplied proof label',
    async (field) => {
      const input = view();
      const fresh = view(2);
      if (field === 'lifetimeGeneration') fresh[field] = 1;
      else fresh[field] += '-other';
      const report = await inspectDocumentTemplatePreflight(
        spec(),
        bindings(input, []),
        input,
        fresh,
      );
      expect(codes(report)).toContain('OWNER_CHANGED');
      expect(codes(report)).toContain('CONTENT_CHANGED');
    },
  );

  it('hashes actual values even when the caller repeats the same proof key', async () => {
    const input = view();
    const fresh = view(2);
    fresh.locations[0]!.properties.fontSize = {
      status: 'known',
      value: { unit: 'pt', value: 13 },
      directOrigin: 'captured',
    };
    const report = await inspectDocumentTemplatePreflight(spec(), bindings(input), input, fresh);
    expect(codes(report)).toContain('CONTENT_CHANGED');
    expect(report.items[0]?.comparison).toBe('different');
  });

  it('detects section zero-to-negative-zero origin drift as changed safety content', async () => {
    const input = view();
    const fresh = view(2);
    input.locations[1]!.properties.marginTop = {
      status: 'known',
      value: { unit: 'pt', value: 0 },
      directOrigin: 'captured',
    };
    fresh.locations[1]!.properties.marginTop = {
      status: 'known',
      value: { unit: 'pt', value: -0 },
      directOrigin: 'captured',
    };
    const report = await inspectDocumentTemplatePreflight(
      spec(),
      bindings(input, ['section']),
      input,
      fresh,
    );
    expect(codes(report)).toContain('SECTION_ORIGINALS_UNPROVEN');
    expect(codes(report)).toContain('CONTENT_CHANGED');
    expect(report.expectedContentKey).not.toBe(report.freshContentKey);
    expect(report.writePermission).toBe(false);
  });

  it('distinguishes a negative-zero target from a captured zero value in the comparison', async () => {
    const input = view();
    input.locations[1]!.properties.marginTop = {
      status: 'known',
      value: { unit: 'pt', value: 0 },
      directOrigin: 'captured',
    };
    const specification = spec();
    const rule = specification.rules.find((rule) => rule.kind === 'section')!;
    rule.properties = { marginTop: { unit: 'pt', value: -0 } };
    const report = await assess(input, specification, ['section']);
    expect(report.items[0]?.comparison).toBe('different');
    expect(codes(report)).toContain('PROPERTY_PRECISION_UNSUPPORTED');
    expect(report.writePermission).toBe(false);
  });

  it.each(['unknown', 'failure', 'false'] as const)(
    'does not replace %s requirement results with defaults',
    async (status) => {
      const input = view();
      input.requirements.wordApiDesktop13 =
        status === 'false'
          ? { status: 'known', value: false }
          : status === 'failure'
            ? { status, reason: 'unsupported-api' }
            : { status };
      expect(codes(await assess(input, spec(), []))).toContain('REQUIREMENTS_UNAVAILABLE');
    },
  );

  it.each(['tables', 'sections', 'identity', 'revisions'] as const)(
    'keeps unknown and failed %s results blocked',
    async (field) => {
      for (const observation of [
        { status: 'unknown' } as const,
        { status: 'failure', reason: 'native-read-failed' } as const,
      ]) {
        const input = view();
        input[field] = observation;
        const blocker = {
          tables: 'TABLES_UNPROVEN',
          sections: 'SECTIONS_UNPROVEN',
          identity: 'DOCUMENT_IDENTITY_UNPROVEN',
          revisions: 'REVISIONS_UNPROVEN',
        }[field];
        expect(codes(await assess(input, spec(), []))).toContain(blocker);
      }
    },
  );

  it('blocks synthetic source, unproven identity, revisions, tables, sections and unresolved policy', async () => {
    const input = view();
    input.source = 'synthetic-read-model';
    input.identity = { status: 'known', value: 'unproven' };
    input.revisions = { status: 'known', value: 'TrackAll' };
    input.tables = { status: 'known', value: 1 };
    input.sections = { status: 'known', value: 2 };
    const specification = spec();
    specification.unresolvedFields.push('business font policy');
    expect(codes(await assess(input, specification, []))).toEqual(
      expect.arrayContaining([
        'SOURCE_UNVERIFIED',
        'DOCUMENT_IDENTITY_UNPROVEN',
        'REVISIONS_UNPROVEN',
        'TABLES_UNSUPPORTED',
        'SECTIONS_UNSUPPORTED',
        'LOCATION_TOPOLOGY_UNPROVEN',
        'SPECIFICATION_UNRESOLVED',
      ]),
    );
  });

  it.each([
    'no-paragraphs',
    'no-section',
    'sparse-paragraph',
    'sparse-section',
    'out-of-order',
  ] as const)('refuses incomplete or ambiguous topology: %s', async (testCase) => {
    const input = view();
    if (testCase === 'no-paragraphs') input.locations.shift();
    if (testCase === 'no-section') input.locations.pop();
    if (testCase === 'sparse-paragraph') input.locations[0]!.index = 1;
    if (testCase === 'sparse-section') input.locations[1]!.index = 1;
    if (testCase === 'out-of-order')
      input.locations.unshift({ ...input.locations[0]!, id: 'p1', index: 1 });
    expect(codes(await assess(input, spec(), []))).toContain('LOCATION_TOPOLOGY_UNPROVEN');
  });

  it.each(['unknown', 'unsupported'] as const)(
    'keeps %s pure support blocked',
    async (pureSupport) => {
      const input = view();
      input.locations[0]!.pureSupport = pureSupport;
      expect(codes(await assess(input))).toContain('PURE_TRANSFORM_UNSUPPORTED');
    },
  );

  it.each(['mixed', 'unavailable', 'missing'] as const)(
    'reports %s properties as unavailable without coercion',
    async (status) => {
      const input = view();
      if (status === 'missing') delete input.locations[0]!.properties.fontSize;
      else
        input.locations[0]!.properties.fontSize =
          status === 'mixed'
            ? { status, directOrigin: 'captured' }
            : { status, reason: 'invalid-native-return', directOrigin: 'unproven' };
      const report = await assess(input);
      expect(report.items[0]?.comparison).toBe('unavailable');
      expect(codes(report)).toContain('PROPERTY_UNAVAILABLE');
      if (status !== 'mixed') expect(codes(report)).toContain('DIRECT_ORIGIN_UNPROVEN');
    },
  );

  it('keeps inherited absence separate from an unproven direct origin', async () => {
    for (const directOrigin of ['absent', 'unproven'] as const) {
      const input = view();
      input.locations[0]!.properties.fontSize = {
        status: 'known',
        value: { unit: 'pt', value: 12 },
        directOrigin,
      };
      const report = await assess(input);
      expect(report.items[0]?.before?.directOrigin).toBe(directOrigin);
      expect(codes(report).includes('DIRECT_ORIGIN_UNPROVEN')).toBe(directOrigin === 'unproven');
      expect(report.writePermission).toBe(false);
    }
  });

  it.each(templateSectionPropertyNames)(
    'requires captured valid originals for unrequested section property %s',
    async (property) => {
      for (const problem of ['missing', 'absent', 'fractional'] as const) {
        const input = view();
        if (problem === 'missing') delete input.locations[1]!.properties[property];
        else
          input.locations[1]!.properties[property] = {
            status: 'known',
            value: { unit: 'pt', value: problem === 'fractional' ? 0.001 : 36 },
            directOrigin: problem === 'absent' ? 'absent' : 'captured',
          };
        expect(codes(await assess(input, spec(), ['section']))).toContain(
          'SECTION_ORIGINALS_UNPROVEN',
        );
      }
    },
  );

  const propertyCases: [
    TemplatePropertyName,
    TemplatePropertyValue,
    TemplatePreflightBlockerCode | undefined,
  ][] = [
    ['fontLatin', 'Synthetic Latin', 'UNSUPPORTED_PROPERTY'],
    ['fontEastAsia', '中文字体', undefined],
    ['fontComplexScript', 'Synthetic complex-script font', 'UNSUPPORTED_PROPERTY'],
    ['fontEastAsia', ' ' + 'Font', 'UNSUPPORTED_PROPERTY'],
    ['fontEastAsia', 'Font\u0000', 'UNSUPPORTED_PROPERTY'],
    ['fontEastAsia', 'Font\ud800', 'UNSUPPORTED_PROPERTY'],
    ['fontEastAsia', 'Font\uffff', 'UNSUPPORTED_PROPERTY'],
    ['fontEastAsia', 'F'.repeat(201), 'UNSUPPORTED_PROPERTY'],
    ['fontSize', { unit: 'pt', value: 0.5 }, undefined],
    ['fontSize', { unit: 'pt', value: 1638 }, undefined],
    ['fontSize', { unit: 'pt', value: 1638.5 }, 'PROPERTY_PRECISION_UNSUPPORTED'],
    ['fontSize', { unit: 'pt', value: 12.1 }, 'PROPERTY_PRECISION_UNSUPPORTED'],
    ['lineSpacing', { mode: 'multiple', value: 1.5 }, 'UNSUPPORTED_LINE_MODE'],
    ['lineSpacing', { mode: 'atLeast', unit: 'pt', value: 12 }, 'UNSUPPORTED_LINE_MODE'],
    ['lineSpacing', { mode: 'exact', unit: 'pt', value: 0.05 }, undefined],
    ['lineSpacing', { mode: 'exact', unit: 'pt', value: 1584 }, undefined],
    [
      'lineSpacing',
      { mode: 'exact', unit: 'pt', value: 1584.05 },
      'PROPERTY_PRECISION_UNSUPPORTED',
    ],
    ['lineSpacing', { mode: 'exact', unit: 'pt', value: 0.001 }, 'PROPERTY_PRECISION_UNSUPPORTED'],
    ['alignment', 'left', undefined],
    ['alignment', 'center', undefined],
    ['alignment', 'right', undefined],
    ['alignment', 'both', undefined],
    ['marginTop', { unit: 'pt', value: 0 }, undefined],
    ['marginTop', { unit: 'pt', value: -0 }, 'PROPERTY_PRECISION_UNSUPPORTED'],
    ['marginTop', { unit: 'pt', value: 1584 }, undefined],
    ['marginTop', { unit: 'pt', value: 1584.05 }, 'PROPERTY_PRECISION_UNSUPPORTED'],
    ['marginTop', { unit: 'pt', value: 0.001 }, 'PROPERTY_PRECISION_UNSUPPORTED'],
  ];
  it.each(propertyCases)(
    'checks representability of %s = %j',
    async (property, target, blocker) => {
      const kind = templateSectionPropertyNames.includes(
        property as (typeof templateSectionPropertyNames)[number],
      )
        ? 'section'
        : 'paragraph';
      const specification = spec();
      const rule = specification.rules.find((rule) => rule.kind === kind)!;
      rule.properties = { [property]: target };
      const report = await assess(view(), specification, [kind]);
      const technical = report.blockers
        .filter(({ property: candidate }) => candidate === property)
        .map(({ code }) => code);
      if (blocker) expect(technical).toContain(blocker);
      else {
        expect(technical).not.toContain('UNSUPPORTED_PROPERTY');
        expect(technical).not.toContain('UNSUPPORTED_LINE_MODE');
        expect(technical).not.toContain('PROPERTY_PRECISION_UNSUPPORTED');
      }
      expect(report.writePermission).toBe(false);
    },
  );

  it('requires exact template identity, complete explicit coverage and roles of the same kind', async () => {
    const input = view();
    const valid = bindings(input);
    const badBindings = [
      { ...valid, templateId: 'other' },
      { ...valid, templateVersion: '2' },
      { ...valid, locations: valid.locations.slice(0, 1) },
      { ...valid, locations: [...valid.locations, valid.locations[0]] },
      { ...valid, locations: [valid.locations[0], valid.locations[0]] },
      { ...valid, locations: [{ ...valid.locations[0], id: 'foreign' }, valid.locations[1]] },
      { ...valid, locations: [{ ...valid.locations[0], role: 'page' }, valid.locations[1]] },
      {
        ...valid,
        locations: [{ ...valid.locations[0], role: 'invented-role' }, valid.locations[1]],
      },
      {
        ...valid,
        locations: [{ ...valid.locations[0], disposition: 'preserve' }, valid.locations[1]],
      },
      {
        ...valid,
        locations: [{ ...valid.locations[0], disposition: 'inferred' }, valid.locations[1]],
      },
    ];
    for (const binding of badBindings)
      await expect(
        inspectDocumentTemplatePreflight(spec(), binding, input, view(2)),
      ).rejects.toBeInstanceOf(TypeError);
  });

  it('detects a location removed or relabelled after the explicit choices were made', async () => {
    const input = view();
    const fresh = view(2);
    fresh.locations[0]!.id = 'replacement';
    const report = await inspectDocumentTemplatePreflight(spec(), bindings(input), input, fresh);
    expect(codes(report)).toContain('CONTENT_CHANGED');
    expect(codes(report)).toContain('PURE_TRANSFORM_UNSUPPORTED');
    expect(report.items[0]?.before).toBeNull();
  });

  it('rejects accessor bindings without invoking the getter', async () => {
    const input = view();
    const binding = bindings(input);
    const getter = vi.fn(() => 'body');
    Object.defineProperty(binding.locations[0], 'role', { enumerable: true, get: getter });
    await expect(
      inspectDocumentTemplatePreflight(spec(), binding, input, view(2)),
    ).rejects.toBeInstanceOf(TypeError);
    expect(getter).not.toHaveBeenCalled();
  });

  it('uses descriptors without ordinary Proxy gets and propagates a descriptor trap failure', async () => {
    const get = vi.fn(() => {
      throw new Error('ordinary get');
    });
    const binding = new Proxy(bindings(), { get });
    expect(
      (await inspectDocumentTemplatePreflight(spec(), binding, view(), view(2))).items,
    ).toHaveLength(1);
    expect(get).not.toHaveBeenCalled();
    const failure = new Error('descriptor failure');
    await expect(
      inspectDocumentTemplatePreflight(
        spec(),
        new Proxy(bindings(), {
          getOwnPropertyDescriptor() {
            throw failure;
          },
        }),
        view(),
        view(2),
      ),
    ).rejects.toBe(failure);
  });

  it('captures all input layers before yielding and detaches the deeply frozen report', async () => {
    const input = view();
    const fresh = view(2);
    const specification = spec();
    const binding = bindings(input);
    const pending = inspectDocumentTemplatePreflight(specification, binding, input, fresh);
    const paragraphRule = specification.rules[0]!;
    if (paragraphRule.kind !== 'paragraph') throw new Error('expected paragraph fixture');
    paragraphRule.properties.fontSize = { unit: 'pt', value: 99 };
    specification.rules[0]!.sourceIds[0] = 'changed';
    binding.locations[0]!.id = 'changed';
    input.ownerId = 'changed';
    fresh.locations[0]!.properties.fontSize = { status: 'mixed', directOrigin: 'unproven' };
    const report = await pending;
    expect(report.items[0]).toMatchObject({
      target: { unit: 'pt', value: 12 },
      before: { status: 'known' },
      comparison: 'unchanged',
      sourceIds: ['source'],
      location: { id: 'p0' },
    });
    expect(codes(report)).not.toContain('CONTENT_CHANGED');
    deepFrozen(report);
  });

  it('rejects a 1501-location binding before returning a partial report', async () => {
    const binding = bindings();
    binding.locations = Array.from({ length: 1501 }, (_, index) => ({
      kind: 'paragraph' as const,
      index,
      id: `p${index}`,
      disposition: 'preserve',
    }));
    await expect(
      inspectDocumentTemplatePreflight(spec(), binding, view(), view(2)),
    ).rejects.toBeInstanceOf(TypeError);
  });

  it('propagates a digest failure without reporting a successful assessment', async () => {
    const failure = new Error('digest unavailable');
    vi.spyOn(crypto.subtle, 'digest').mockRejectedValueOnce(failure);
    await expect(assess()).rejects.toBe(failure);
  });
});
