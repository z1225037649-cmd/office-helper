import { describe, expect, it } from 'vitest';
import {
  checkDocumentTemplate,
  type DocumentTemplateCheckInput,
  type TemplateCheckLocation,
  type TemplatePropertyObservation,
} from './template-check';
import type { DocumentTemplateSpec } from './template-spec';

/** All names and values are synthetic, not defaults or unit-template evidence. */
function specimen(): DocumentTemplateSpec {
  return {
    schemaVersion: 1,
    id: 'synthetic-template',
    version: 'example-v1',
    title: 'Explicit test rules',
    sources: [
      {
        id: 'source-A',
        title: 'Synthetic reference',
        reference: 'Example reference A',
        provenance: 'caller-supplied',
      },
    ],
    scope: { documentRole: 'Example document', applicability: 'Only explicit test bindings' },
    unresolvedFields: [],
    rules: [
      {
        id: 'para-rule',
        kind: 'paragraph',
        role: 'explicit-role',
        sourceIds: ['source-A'],
        properties: {
          fontLatin: 'Example Latin',
          fontEastAsia: 'Example East Asian',
          fontSize: { unit: 'pt', value: 11.5 },
          lineSpacing: { mode: 'multiple', value: 1.25 },
        },
      },
      {
        id: 'section-rule',
        kind: 'section',
        role: 'explicit-section',
        sourceIds: ['source-A'],
        properties: {
          marginTop: { unit: 'pt', value: 31.5 },
          marginRight: { unit: 'pt', value: 32.5 },
          marginBottom: { unit: 'pt', value: 33.5 },
          marginLeft: { unit: 'pt', value: 34.5 },
        },
      },
    ],
  };
}

const paragraph: TemplateCheckLocation = { kind: 'paragraph', id: 'opaque-paragraph', index: 8 };
const section: TemplateCheckLocation = { kind: 'section', id: 'opaque-section', index: 2 };

function observations(): DocumentTemplateCheckInput {
  return {
    documentId: 'caller-document',
    revision: 'caller-revision',
    bindings: [
      { ruleId: 'para-rule', locations: [{ ...paragraph }] },
      { ruleId: 'section-rule', locations: [{ ...section }] },
    ],
    observations: [
      {
        location: { ...paragraph },
        properties: {
          fontLatin: { status: 'known', value: 'Example Latin' },
          fontEastAsia: { status: 'known', value: 'Example East Asian' },
          fontSize: { status: 'known', value: { unit: 'pt', value: 11.5 } },
          lineSpacing: { status: 'known', value: { mode: 'multiple', value: 1.25 } },
        },
      },
      {
        location: { ...section },
        properties: {
          marginTop: { status: 'known', value: { unit: 'pt', value: 31.5 } },
          marginRight: { status: 'known', value: { unit: 'pt', value: 32.5 } },
          marginBottom: { status: 'known', value: { unit: 'pt', value: 33.5 } },
          marginLeft: { status: 'known', value: { unit: 'pt', value: 34.5 } },
        },
      },
    ],
  };
}

describe('explicit read-only template checks', () => {
  it('keeps descriptor-backed observed values despite a changing ordinary get trap', () => {
    const input = observations();
    let reads = 0;
    input.observations[0]!.properties.fontSize = new Proxy(
      { status: 'known' as const, value: { unit: 'pt' as const, value: 11.5 } },
      {
        get(target, key, receiver) {
          reads += 1;
          if (key === 'value') return { unit: 'pt', value: 9.5 };
          return Reflect.get(target, key, receiver);
        },
      },
    );
    const report = checkDocumentTemplate(specimen(), input);
    expect(report.counts).toEqual({ unchanged: 8, different: 0, unavailable: 0 });
    expect(report.items.find((item) => item.property === 'fontSize')).toMatchObject({
      status: 'unchanged',
      before: { unit: 'pt', value: 11.5 },
      target: { unit: 'pt', value: 11.5 },
    });
    expect(reads).toBe(0);
  });

  it('compares explicit alignment and header/footer distances while retaining read-only permissions', () => {
    const spec = specimen();
    spec.rules[0]!.properties = { alignment: 'center' };
    spec.rules[1]!.properties = {
      headerDistance: { unit: 'pt', value: 28.35 },
      footerDistance: { unit: 'pt', value: 82.2 },
    };
    const input = observations();
    input.observations[0]!.properties = { alignment: { status: 'known', value: 'left' } };
    input.observations[1]!.properties = {
      headerDistance: { status: 'known', value: { unit: 'pt', value: 28.35 } },
      footerDistance: { status: 'known', value: { unit: 'pt', value: 80 } },
    };
    const report = checkDocumentTemplate(spec, input);
    expect(report.counts).toEqual({ unchanged: 1, different: 2, unavailable: 0 });
    expect(report).toMatchObject({
      status: 'differences',
      writePermission: false,
      restorePermission: false,
      nativeStateVerified: false,
    });
    delete input.observations[1]!.properties.footerDistance;
    input.observations[0]!.properties.alignment = { status: 'mixed' };
    expect(checkDocumentTemplate(spec, input).counts).toEqual({
      unchanged: 1,
      different: 0,
      unavailable: 2,
    });
    input.observations[0]!.properties.alignment = { status: 'known', value: 'justify' };
    expect(() => checkDocumentTemplate(spec, input)).toThrow(TypeError);
  });

  it('compares all supported properties but makes no compliance, approval or native claim', () => {
    const report = checkDocumentTemplate(specimen(), observations());
    expect(report.status).toBe('checked-values-match');
    expect(report.counts).toEqual({ unchanged: 8, different: 0, unavailable: 0 });
    expect(report).toMatchObject({
      type: 'document-template-read-only-check',
      sourceAuthority: 'caller-supplied-unverified',
      coverage: 'explicit-bindings-and-properties-only',
      specificationCompleteness: 'not-established',
      nativeStateVerified: false,
      writePermission: false,
      restorePermission: false,
      templateId: 'synthetic-template',
      templateVersion: 'example-v1',
      documentId: 'caller-document',
      revision: 'caller-revision',
    });
    for (const absent of ['allCompliant', 'approved', 'plan', 'restoreToken', 'canUndo'])
      expect(report).not.toHaveProperty(absent);
    expect(report.items[0]).toMatchObject({
      ruleId: 'para-rule',
      role: 'explicit-role',
      location: paragraph,
      property: 'fontLatin',
      before: 'Example Latin',
      target: 'Example Latin',
      sourceIds: ['source-A'],
    });
  });

  it('returns precise supplied before/target values and identifies only actual differences', () => {
    const input = observations();
    input.observations[0]!.properties.fontSize = {
      status: 'known',
      value: { unit: 'pt', value: 9.5 },
    };
    input.observations[1]!.properties.marginLeft = {
      status: 'known',
      value: { unit: 'pt', value: 0 },
    };
    const report = checkDocumentTemplate(specimen(), input);
    expect(report.status).toBe('differences');
    expect(report.counts).toEqual({ unchanged: 6, different: 2, unavailable: 0 });
    expect(report.items.filter((item) => item.status === 'different')).toEqual([
      expect.objectContaining({
        location: paragraph,
        property: 'fontSize',
        before: { unit: 'pt', value: 9.5 },
        target: { unit: 'pt', value: 11.5 },
      }),
      expect.objectContaining({
        location: section,
        property: 'marginLeft',
        before: { unit: 'pt', value: 0 },
        target: { unit: 'pt', value: 34.5 },
      }),
    ]);
  });

  it.each([
    'fontLatin',
    'fontEastAsia',
    'fontSize',
    'lineSpacing',
    'marginTop',
    'marginRight',
    'marginBottom',
    'marginLeft',
  ] as const)(
    'reports missing, mixed and unsupported %s observations as unavailable without before values',
    (property) => {
      for (const observed of [
        undefined,
        { status: 'mixed' },
        { status: 'unsupported', reason: 'No native proof in this synthetic input' },
      ] as const) {
        const input = observations();
        const values = input.observations[property.startsWith('margin') ? 1 : 0]!.properties;
        if (observed) values[property] = observed;
        else delete values[property];
        const report = checkDocumentTemplate(specimen(), input);
        const item = report.items.find((item) => item.property === property)!;
        expect(report.status).toBe('unavailable');
        expect(report.counts.unavailable).toBe(1);
        expect(item).toMatchObject({
          status: 'unavailable',
          reason: !observed
            ? 'missing-observation'
            : observed.status === 'mixed'
              ? 'mixed-observation'
              : 'unsupported-observation',
        });
        expect(item).not.toHaveProperty('before');
        expect(item).toHaveProperty('target');
      }
    },
  );

  it('does not treat absent property observations or the existing lightweight paragraph shape as observed formatting', () => {
    const input = observations();
    input.observations = input.observations.map((entry) => ({ ...entry, properties: {} }));
    const report = checkDocumentTemplate(specimen(), input);
    expect(report.status).toBe('unavailable');
    expect(report.counts).toEqual({ unchanged: 0, different: 0, unavailable: 8 });
    expect(
      report.items.every((item) => item.status === 'unavailable' && !Object.hasOwn(item, 'before')),
    ).toBe(true);
    expect(() =>
      checkDocumentTemplate(specimen(), {
        ...input,
        observations: [
          { index: 8, text: '第一章 Example', style: 'Normal', isListItem: false, inTable: false },
        ],
      }),
    ).toThrow(TypeError);
  });

  it('does not infer roles or locations from observations and reports every unbound rule', () => {
    const input = observations();
    input.bindings = [];
    const report = checkDocumentTemplate(specimen(), input);
    expect(report.counts).toEqual({ unchanged: 0, different: 0, unavailable: 8 });
    expect(
      report.items.every(
        (item) =>
          item.status === 'unavailable' &&
          item.reason === 'unbound-rule' &&
          item.location === null &&
          !Object.hasOwn(item, 'before'),
      ),
    ).toBe(true);
    input.bindings = [{ ruleId: 'para-rule', locations: [] }];
    expect(checkDocumentTemplate(specimen(), input).items).toEqual(report.items);
  });

  it('retains unresolved specification fields even when every supplied value matches', () => {
    const spec = specimen();
    spec.unresolvedFields = ['Source has not specified header rules'];
    const report = checkDocumentTemplate(spec, observations());
    expect(report.status).toBe('unavailable');
    expect(report.counts.unavailable).toBe(0);
    expect(report.unresolvedFields).toEqual(spec.unresolvedFields);
    expect(report.specificationCompleteness).toBe('not-established');
  });

  it('keeps spacing modes distinct instead of treating points as a multiple or converting exact to minimum', () => {
    const input = observations();
    input.observations[0]!.properties.lineSpacing = {
      status: 'known',
      value: { mode: 'exact', unit: 'pt', value: 15 },
    };
    const report = checkDocumentTemplate(specimen(), input);
    expect(report.items.find((item) => item.property === 'lineSpacing')).toMatchObject({
      status: 'different',
      before: { mode: 'exact', unit: 'pt', value: 15 },
      target: { mode: 'multiple', value: 1.25 },
    });
    const spec = specimen();
    spec.rules[0]!.properties = { lineSpacing: { mode: 'atLeast', unit: 'pt', value: 15 } };
    expect(
      checkDocumentTemplate(spec, input).items.find((item) => item.property === 'lineSpacing')!
        .status,
    ).toBe('different');
  });

  it('checks explicit nonzero positions and never invents targets for unbound locations or omitted properties', () => {
    const spec = specimen();
    spec.rules = [
      {
        ...spec.rules[0]!,
        properties: { fontLatin: 'Example Latin' },
      } as DocumentTemplateSpec['rules'][number],
    ];
    const input = observations();
    input.bindings = [input.bindings[0]!];
    input.observations.push({
      location: { kind: 'paragraph', id: 'other-paragraph', index: 0 },
      properties: { fontLatin: { status: 'known', value: 'Other Latin' } },
    });
    const report = checkDocumentTemplate(spec, input);
    expect(report.items).toHaveLength(1);
    expect(report.items[0]).toMatchObject({
      location: paragraph,
      property: 'fontLatin',
      status: 'unchanged',
    });
  });

  it('has deterministic rule/location/property order and leaves all input data untouched', () => {
    const spec = specimen();
    const input = observations();
    input.bindings[0]!.locations.push({ kind: 'paragraph', id: 'second-paragraph', index: 3 });
    input.observations.push({
      location: { kind: 'paragraph', id: 'second-paragraph', index: 3 },
      properties: structuredClone(input.observations[0]!.properties),
    });
    const before = structuredClone({ spec, input });
    const report = checkDocumentTemplate(spec, input);
    expect(checkDocumentTemplate(spec, input)).toEqual(report);
    expect(report.items.map((item) => [item.location!.index, item.property])).toEqual([
      [8, 'fontLatin'],
      [8, 'fontEastAsia'],
      [8, 'fontSize'],
      [8, 'lineSpacing'],
      [3, 'fontLatin'],
      [3, 'fontEastAsia'],
      [3, 'fontSize'],
      [3, 'lineSpacing'],
      [2, 'marginTop'],
      [2, 'marginRight'],
      [2, 'marginBottom'],
      [2, 'marginLeft'],
    ]);
    report.items[0]!.location!.id = 'edited report';
    report.items[0]!.sourceIds.push('edited source');
    const point = report.items.find((item) => item.property === 'fontSize')!.target;
    if (typeof point !== 'string') point.value = 99;
    expect({ spec, input }).toEqual(before);
  });

  it.each([
    { status: 'known' },
    { status: 'known', value: { unit: 'cm', value: 1 } },
    { status: 'known', value: { unit: 'pt', value: NaN } },
    { status: 'known', value: { unit: 'pt', value: 11.5 }, reason: 'ambiguous extra' },
    { status: 'mixed', value: { unit: 'pt', value: 11.5 } },
    { status: 'unsupported' },
    { status: 'unsupported', reason: '' },
    { status: 'unsupported', reason: 'unsupported', value: 11.5 },
    { status: 'assumed', value: 11.5 },
  ])('strictly rejects invalid observation states and units %#', (value) => {
    const input = observations();
    input.observations[0]!.properties.fontSize = value as TemplatePropertyObservation;
    expect(() => checkDocumentTemplate(specimen(), input)).toThrow(TypeError);
  });

  it('rejects unknown input, binding, location and observation properties', () => {
    const input = observations();
    for (const changed of [
      { ...input, writePermission: true },
      { ...input, bindings: [{ ...input.bindings[0], autoDetect: true }] },
      {
        ...input,
        bindings: [{ ruleId: 'para-rule', locations: [{ ...paragraph, role: 'body' }] }],
      },
      { ...input, observations: [{ ...input.observations[0], nativeVerified: true }] },
      {
        ...input,
        observations: [
          {
            location: paragraph,
            properties: { fontName: { status: 'known', value: 'unknown property' } },
          },
        ],
      },
      {
        ...input,
        observations: [
          {
            location: section,
            properties: { fontSize: { status: 'known', value: { unit: 'pt', value: 11.5 } } },
          },
        ],
      },
    ])
      expect(() => checkDocumentTemplate(specimen(), changed)).toThrow(TypeError);
  });

  it('rejects missing document identity, revision or input collections', () => {
    const input = observations();
    for (const changed of [
      undefined,
      {},
      { ...input, documentId: '' },
      { ...input, revision: '' },
      { ...input, bindings: undefined },
      { ...input, observations: undefined },
    ])
      expect(() => checkDocumentTemplate(specimen(), changed)).toThrow(TypeError);
  });

  it('rejects unknown/duplicate bindings, kind mismatch and duplicate observations', () => {
    const input = observations();
    for (const changed of [
      { ...input, bindings: [{ ruleId: 'unknown-rule', locations: [paragraph] }] },
      { ...input, bindings: [input.bindings[0], input.bindings[0]] },
      { ...input, bindings: [{ ruleId: 'para-rule', locations: [section] }] },
      { ...input, bindings: [{ ruleId: 'para-rule', locations: [paragraph, paragraph] }] },
      { ...input, observations: [input.observations[0], input.observations[0]] },
    ])
      expect(() => checkDocumentTemplate(specimen(), changed)).toThrow(TypeError);
  });

  it.each([-1, 1.5, NaN, Infinity, Number.MAX_SAFE_INTEGER + 1])(
    'rejects invalid explicit location index %s',
    (index) => {
      const input = observations();
      input.bindings[0]!.locations[0]!.index = index;
      expect(() => checkDocumentTemplate(specimen(), input)).toThrow(TypeError);
    },
  );

  it('rejects conflicting location identities and positions', () => {
    for (const conflicting of [
      { ...paragraph, id: 'different-identity' },
      { ...paragraph, index: 9 },
    ]) {
      const input = observations();
      input.observations[0]!.location = conflicting;
      expect(() => checkDocumentTemplate(specimen(), input)).toThrow(/conflicting/u);
    }
  });

  it('rejects two different roles bound to the same property at a single location', () => {
    const spec = specimen();
    spec.rules.push({
      id: 'other-role-rule',
      kind: 'paragraph',
      role: 'other-explicit-role',
      sourceIds: ['source-A'],
      properties: { fontLatin: 'Other Latin' },
    });
    const input = observations();
    input.bindings.push({ ruleId: 'other-role-rule', locations: [paragraph] });
    expect(() => checkDocumentTemplate(spec, input)).toThrow(/overlapping/u);
  });

  it('allows disjoint explicit properties at the same location without precedence rules', () => {
    const spec = specimen();
    spec.rules[0]!.properties = { fontLatin: 'Example Latin' };
    spec.rules.push({
      id: 'separate-size-rule',
      kind: 'paragraph',
      role: 'another-caller-role',
      sourceIds: ['source-A'],
      properties: { fontSize: { unit: 'pt', value: 11.5 } },
    });
    const input = observations();
    input.bindings.push({ ruleId: 'separate-size-rule', locations: [paragraph] });
    expect(checkDocumentTemplate(spec, input).counts).toEqual({
      unchanged: 6,
      different: 0,
      unavailable: 0,
    });
  });

  it('rejects excessive expanded comparisons instead of truncating or returning partial coverage', () => {
    const spec = specimen();
    const baseRule = spec.rules[0]!;
    spec.rules = Array.from({ length: 3 }, (_, index) => ({
      ...baseRule,
      id: `rule-${index}`,
      role: `role-${index}`,
    }));
    const input: DocumentTemplateCheckInput = {
      documentId: 'caller-document',
      revision: 'caller-revision',
      observations: [],
      bindings: spec.rules.map((rule, ruleIndex) => ({
        ruleId: rule.id,
        locations: Array.from({ length: 1500 }, (_, index) => ({
          kind: 'paragraph',
          id: `location-${ruleIndex}-${index}`,
          index: ruleIndex * 1500 + index,
        })),
      })),
    };
    expect(() => checkDocumentTemplate(spec, input)).toThrow(
      /comparison budget exceeded; no partial report/u,
    );
  });
});
