import { describe, expect, it } from 'vitest';
import {
  parseDocumentTemplateSpec,
  parseTemplateProperty,
  templateArray,
  templateParagraphPropertyNames,
  templatePropertyNames,
  templateRecord,
  templateRestorationContract,
  templateSectionPropertyNames,
  type DocumentTemplateSpec,
} from './template-spec';

/** Synthetic contract data only; none of these values are unit defaults. */
function specimen(): DocumentTemplateSpec {
  return {
    schemaVersion: 1,
    id: 'synthetic-template',
    version: 'test-revision',
    title: 'Synthetic contract example',
    sources: [
      {
        id: 'caller-reference',
        title: 'Synthetic caller reference',
        reference: 'Example section A; not a unit authority',
        provenance: 'caller-supplied',
      },
    ],
    scope: {
      documentRole: 'Explicit example role',
      applicability: 'Only caller-selected test locations',
    },
    unresolvedFields: ['Headers and footers have not been specified'],
    rules: [
      {
        id: 'paragraph-rule',
        kind: 'paragraph',
        role: 'caller-role-A',
        sourceIds: ['caller-reference'],
        properties: {
          fontLatin: 'Example Latin',
          fontComplexScript: 'Example Complex Script',
          fontSize: { unit: 'pt', value: 11.5 },
        },
      },
      {
        id: 'section-rule',
        kind: 'section',
        role: 'caller-role-B',
        sourceIds: ['caller-reference'],
        properties: { marginTop: { unit: 'pt', value: 31.5 } },
      },
    ],
  };
}

describe('caller-supplied document template specification', () => {
  it('returns detached explicit values without adding unit defaults or approval', () => {
    const input = specimen();
    const before = structuredClone(input);
    const parsed = parseDocumentTemplateSpec(input);
    expect(parsed).toEqual(input);
    expect(input).toEqual(before);
    expect(parsed).not.toBe(input);
    expect(parsed.rules[0]!.properties).not.toBe(input.rules[0]!.properties);
    expect(parsed.rules[0]!.properties).not.toHaveProperty('fontEastAsia');
    expect(parsed.rules[0]!.properties).not.toHaveProperty('lineSpacing');
    expect(parsed.sources[0]!.provenance).toBe('caller-supplied');
    expect(parsed).not.toHaveProperty('approved');
    parsed.sources[0]!.title = 'Changed detached source';
    expect(input).toEqual(before);
  });

  it.each([
    ['root', (input: DocumentTemplateSpec) => ({ ...input, approved: true })],
    [
      'source',
      (input: DocumentTemplateSpec) => ({
        ...input,
        sources: [{ ...input.sources[0], approved: true }],
      }),
    ],
    [
      'scope',
      (input: DocumentTemplateSpec) => ({ ...input, scope: { ...input.scope, host: 'word' } }),
    ],
    [
      'rule',
      (input: DocumentTemplateSpec) => ({
        ...input,
        rules: [{ ...input.rules[0], inferredRole: true }],
      }),
    ],
    [
      'property',
      (input: DocumentTemplateSpec) => ({
        ...input,
        rules: [{ ...input.rules[0], properties: { fontName: 'Unscoped font' } }],
      }),
    ],
    [
      'nested value',
      (input: DocumentTemplateSpec) => ({
        ...input,
        rules: [
          {
            ...input.rules[0],
            properties: { fontSize: { unit: 'pt', value: 11.5, guessed: true } },
          },
        ],
      }),
    ],
  ])('rejects unknown %s keys', (_label, change) => {
    expect(() => parseDocumentTemplateSpec(change(specimen()))).toThrow(TypeError);
  });

  it.each([
    undefined,
    null,
    [],
    {},
    { ...specimen(), schemaVersion: 2 },
    { ...specimen(), id: '   ' },
    { ...specimen(), version: '' },
    { ...specimen(), sources: [] },
    { ...specimen(), sources: undefined },
    {
      ...specimen(),
      sources: [
        { id: 'caller-reference', title: 'Missing reference', provenance: 'caller-supplied' },
      ],
    },
    { ...specimen(), sources: [{ ...specimen().sources[0], provenance: 'approved' }] },
    { ...specimen(), scope: undefined },
    { ...specimen(), scope: {} },
    { ...specimen(), scope: { documentRole: ' ', applicability: 'explicit' } },
    { ...specimen(), scope: { documentRole: 'explicit', applicability: '' } },
    { ...specimen(), rules: [] },
    { ...specimen(), unresolvedFields: undefined },
  ])('rejects incomplete identity, source or applicability data %#', (input) => {
    expect(() => parseDocumentTemplateSpec(input)).toThrow(TypeError);
  });

  it('rejects duplicate sources, rules, source references and unresolved fields', () => {
    const input = specimen();
    for (const changed of [
      { ...input, sources: [input.sources[0], input.sources[0]] },
      { ...input, rules: [input.rules[0], input.rules[0]] },
      {
        ...input,
        rules: [{ ...input.rules[0], sourceIds: ['caller-reference', 'caller-reference'] }],
      },
      { ...input, unresolvedFields: ['missing', 'missing'] },
    ])
      expect(() => parseDocumentTemplateSpec(changed)).toThrow(TypeError);
  });

  it('requires every rule to have an explicit role, property and existing source', () => {
    const input = specimen();
    for (const patch of [
      { role: '' },
      { sourceIds: [] },
      { sourceIds: ['unknown-source'] },
      { properties: {} },
      { kind: 'document' },
      { kind: 'paragraph', properties: { marginLeft: { unit: 'pt', value: 10 } } },
      { kind: 'section', properties: { fontSize: { unit: 'pt', value: 10 } } },
    ])
      expect(() =>
        parseDocumentTemplateSpec({ ...input, rules: [{ ...input.rules[0], ...patch }] }),
      ).toThrow(TypeError);
  });

  it('rejects overlapping same-role properties even when their values happen to match', () => {
    const input = specimen();
    for (const font of ['Example Latin', 'Different Latin']) {
      const overlap = { ...input.rules[0], id: 'second-rule', properties: { fontLatin: font } };
      expect(() =>
        parseDocumentTemplateSpec({ ...input, rules: [...input.rules, overlap] }),
      ).toThrow(/overlapping/u);
    }
  });

  it('permits disjoint properties for a role and distinct caller roles without merging them', () => {
    const input = specimen();
    input.rules.push({
      id: 'spacing-rule',
      kind: 'paragraph',
      role: 'caller-role-A',
      sourceIds: ['caller-reference'],
      properties: { lineSpacing: { mode: 'multiple', value: 1.25 } },
    });
    input.rules.push({
      id: 'other-role',
      kind: 'paragraph',
      role: 'caller-role-C',
      sourceIds: ['caller-reference'],
      properties: { fontLatin: 'Different Latin' },
    });
    expect(parseDocumentTemplateSpec(input).rules).toEqual(input.rules);
  });

  it.each([
    { fontSize: { unit: 'mm', value: 11.5 } },
    { fontSize: { unit: 'pt', value: NaN } },
    { fontSize: { unit: 'pt', value: Infinity } },
    { fontSize: { unit: 'pt', value: 0 } },
    { fontSize: { unit: 'pt', value: -1 } },
    { fontSize: 11.5 },
    { fontLatin: '' },
    { fontEastAsia: undefined },
    { fontComplexScript: undefined },
    { lineSpacing: { mode: 'multiple', unit: 'pt', value: 1.25 } },
    { lineSpacing: { mode: 'multiple', value: 0 } },
    { lineSpacing: { mode: 'exact', unit: 'mm', value: 15 } },
    { lineSpacing: { mode: 'exact', value: 15 } },
    { lineSpacing: { mode: 'single', value: 1 } },
  ])('rejects unknown units, ambiguous spacing and invalid paragraph values %#', (properties) => {
    const input = specimen();
    expect(() =>
      parseDocumentTemplateSpec({ ...input, rules: [{ ...input.rules[0], properties }] }),
    ).toThrow(TypeError);
  });

  it('preserves each explicit spacing mode without converting it', () => {
    for (const lineSpacing of [
      { mode: 'multiple', value: 1.25 },
      { mode: 'exact', unit: 'pt', value: 15 },
      { mode: 'atLeast', unit: 'pt', value: 15 },
    ]) {
      const input = specimen();
      const parsed = parseDocumentTemplateSpec({
        ...input,
        rules: [{ ...input.rules[0], properties: { lineSpacing } }],
      });
      expect(parsed.rules[0]!.properties).toEqual({ lineSpacing });
    }
  });

  it('allows an explicit zero margin, but rejects negative, non-finite or unlabelled margins', () => {
    const input = specimen();
    const withMargin = (marginTop: unknown) => ({
      ...input,
      rules: [{ ...input.rules[1], properties: { marginTop } }],
    });
    expect(
      parseDocumentTemplateSpec(withMargin({ unit: 'pt', value: 0 })).rules[0]!.properties,
    ).toEqual({ marginTop: { unit: 'pt', value: 0 } });
    for (const margin of [
      { unit: 'pt', value: -1 },
      { unit: 'pt', value: Infinity },
      { value: 10 },
      { unit: 'cm', value: 1 },
    ])
      expect(() => parseDocumentTemplateSpec(withMargin(margin))).toThrow(TypeError);
  });

  it('accepts only explicit supported paragraph alignments without adding defaults', () => {
    for (const alignment of ['left', 'center', 'right', 'both']) {
      const input = specimen();
      expect(
        parseDocumentTemplateSpec({
          ...input,
          rules: [{ ...input.rules[0], properties: { alignment } }],
        }).rules[0]!.properties,
      ).toEqual({ alignment });
    }
    for (const alignment of ['Center', 'justify', '', undefined, null, 0, { value: 'center' }]) {
      const input = specimen();
      expect(() =>
        parseDocumentTemplateSpec({
          ...input,
          rules: [{ ...input.rules[0], properties: { alignment } }],
        }),
      ).toThrow(TypeError);
    }
  });

  it('validates header/footer distances as nonnegative explicit point values and keeps their kind scoped', () => {
    for (const property of ['headerDistance', 'footerDistance']) {
      const input = specimen();
      const sectionWith = (value: unknown) => ({
        ...input,
        rules: [{ ...input.rules[1], properties: { [property]: value } }],
      });
      for (const value of [0, 28.35, 82.2])
        expect(
          parseDocumentTemplateSpec(sectionWith({ unit: 'pt', value })).rules[0]!.properties,
        ).toEqual({ [property]: { unit: 'pt', value } });
      for (const value of [
        { unit: 'pt', value: -1 },
        { unit: 'pt', value: NaN },
        { unit: 'pt', value: Infinity },
        { unit: 'cm', value: 1 },
        { value: 1 },
        1,
      ])
        expect(() => parseDocumentTemplateSpec(sectionWith(value))).toThrow(TypeError);
      expect(() =>
        parseDocumentTemplateSpec({
          ...input,
          rules: [{ ...input.rules[0], properties: { [property]: { unit: 'pt', value: 1 } } }],
        }),
      ).toThrow(TypeError);
    }
    const input = specimen();
    expect(() =>
      parseDocumentTemplateSpec({
        ...input,
        rules: [{ ...input.rules[1], properties: { alignment: 'center' } }],
      }),
    ).toThrow(TypeError);
  });

  it('rejects accessor/prototype/hidden/symbol data without invoking getters', () => {
    let reads = 0;
    const accessor = {
      ...specimen(),
      get title() {
        reads += 1;
        return 'getter';
      },
    };
    const hidden = Object.defineProperty(specimen(), 'hidden', { value: true });
    const symbolic = { ...specimen(), [Symbol('unknown')]: true };
    const inherited = Object.assign(Object.create({ approved: true }) as object, specimen());
    for (const input of [accessor, hidden, symbolic, inherited])
      expect(() => parseDocumentTemplateSpec(input)).toThrow(TypeError);
    expect(reads).toBe(0);
  });

  it('rejects sparse, oversized and accessor-backed arrays instead of skipping entries', () => {
    let reads = 0;
    const accessor: unknown[] = [];
    Object.defineProperty(accessor, '0', {
      enumerable: true,
      get() {
        reads += 1;
        return specimen().sources[0];
      },
    });
    const extra = Object.assign([specimen().sources[0]], { approved: true });
    for (const sources of [new Array(1), new Array(1501), accessor, extra])
      expect(() => parseDocumentTemplateSpec({ ...specimen(), sources })).toThrow(TypeError);
    expect(reads).toBe(0);
  });

  it('parses nested records and arrays without ordinary caller property reads', () => {
    const input = specimen();
    let reads = 0;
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
          const descriptor = Reflect.getOwnPropertyDescriptor(target, key);
          return descriptor && 'value' in descriptor
            ? { ...descriptor, value: wrap(descriptor.value) }
            : descriptor;
        },
      });
      wrapped.set(value, proxy);
      return proxy;
    }
    expect(parseDocumentTemplateSpec(wrap(input))).toEqual(input);
    expect(reads).toBe(0);
  });

  it('uses the descriptor spacing mode rather than changing ordinary get results', () => {
    let reads = 0;
    const spacing = new Proxy(
      { mode: 'exact', unit: 'pt', value: 33 },
      {
        get(target, key, receiver) {
          reads += 1;
          if (key === 'mode') return reads === 1 ? 'exact' : 'multiple';
          return Reflect.get(target, key, receiver);
        },
      },
    );
    expect(parseTemplateProperty('lineSpacing', spacing, 'test')).toEqual({
      mode: 'exact',
      unit: 'pt',
      value: 33,
    });
    expect(reads).toBe(0);
  });

  it('checks required keys against the same descriptor snapshot', () => {
    let descriptions = 0;
    const input = new Proxy(
      { id: 'descriptor-once' },
      {
        getOwnPropertyDescriptor(target, key) {
          descriptions += 1;
          return descriptions === 1 ? Reflect.getOwnPropertyDescriptor(target, key) : undefined;
        },
      },
    );
    expect(templateRecord(input, ['id'], ['id'], 'test')).toEqual({ id: 'descriptor-once' });
    expect(descriptions).toBe(1);
  });

  it('retains a detached record after the caller changes its own data', () => {
    const input = { id: 'original' };
    const parsed = templateRecord(input, ['id'], ['id'], 'test');
    input.id = 'changed';
    expect(parsed.id).toBe('original');
    expect(Object.isFrozen(parsed)).toBe(true);
    expect(Object.getPrototypeOf(parsed)).toBe(null);
  });

  it('rejects an oversized real array even if ordinary length reports an empty array', () => {
    let reads = 0;
    const input = new Proxy(new Array(1501), {
      get(_target, key) {
        reads += 1;
        if (key === 'length') return 0;
        throw new Error('ordinary caller read');
      },
    });
    expect(() => templateArray(input, 'test', true)).toThrow(/bounded data array/u);
    expect(reads).toBe(0);
  });

  it('takes array length and entries from descriptors without invoking array reads', () => {
    let reads = 0;
    const descriptions: PropertyKey[] = [];
    const input = new Proxy(['first', 'second'], {
      get() {
        reads += 1;
        throw new Error('ordinary caller read');
      },
      getOwnPropertyDescriptor(target, key) {
        descriptions.push(key);
        return Reflect.getOwnPropertyDescriptor(target, key);
      },
    });
    expect(templateArray(input, 'test')).toEqual(['first', 'second']);
    expect(descriptions).toEqual(['length', '0', '1']);
    expect(reads).toBe(0);
  });

  it('declares restoration prerequisites while withholding all permissions', () => {
    expect(templateRestorationContract.status).toBe('requirements-only');
    expect(templateRestorationContract.writePermission).toBe(false);
    expect(templateRestorationContract.restorePermission).toBe(false);
    expect(templateRestorationContract.unspecifiedProperties).toBe('preserve');
    expect(templateRestorationContract.requirements).toContain(
      'native-original-values-and-representation-per-property',
    );
    expect(templateRestorationContract.requirements).toContain(
      'refuse-restoration-after-conflicting-later-edits',
    );
    expect(Object.isFrozen(templateRestorationContract)).toBe(true);
    expect(Object.isFrozen(templateRestorationContract.requirements)).toBe(true);
  });

  it('freezes schema property names and rejects unknown helper keys at runtime', () => {
    expect(Object.isFrozen(templateParagraphPropertyNames)).toBe(true);
    expect(Object.isFrozen(templateSectionPropertyNames)).toBe(true);
    expect(() =>
      parseTemplateProperty('unknown' as never, { unit: 'pt', value: 1 }, 'test'),
    ).toThrow(TypeError);
    expect(() => templatePropertyNames('unknown' as never)).toThrow(TypeError);
  });
});
