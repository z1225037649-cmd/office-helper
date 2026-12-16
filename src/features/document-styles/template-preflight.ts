import { MAX_TEMPLATE_CHECK_ITEMS } from './template-check';
import {
  documentTemplateReadContentKey,
  parseDocumentTemplateReadView,
  type DocumentTemplateReadView,
  type NativeTemplatePropertyObservation,
  type TemplateEastAsiaOrigins,
} from './template-native-contract';
import {
  parseDocumentTemplateSpec,
  templateArray,
  templateContractError,
  templatePropertyNames,
  templateRecord,
  templateSectionPropertyNames,
  templateText,
  type TemplatePropertyName,
  type TemplatePropertyValue,
} from './template-spec';

export interface TemplatePreflightLocation {
  readonly kind: 'paragraph' | 'section';
  readonly index: number;
  readonly id: string;
}

export type TemplatePreflightBinding = TemplatePreflightLocation &
  ({ readonly disposition: 'preserve' } | { readonly disposition: 'role'; readonly role: string });

export interface DocumentTemplatePreflightBindings {
  readonly templateId: string;
  readonly templateVersion: string;
  readonly locations: readonly TemplatePreflightBinding[];
}

export type TemplatePreflightBlockerCode =
  | 'CONTENT_CHANGED'
  | 'OWNER_CHANGED'
  | 'FRESH_READ_NOT_NEWER'
  | 'SOURCE_UNVERIFIED'
  | 'REQUIREMENTS_UNAVAILABLE'
  | 'DOCUMENT_IDENTITY_UNPROVEN'
  | 'REVISIONS_UNPROVEN'
  | 'TABLES_UNPROVEN'
  | 'TABLES_UNSUPPORTED'
  | 'SECTIONS_UNPROVEN'
  | 'SECTIONS_UNSUPPORTED'
  | 'LOCATION_TOPOLOGY_UNPROVEN'
  | 'SPECIFICATION_UNRESOLVED'
  | 'PURE_TRANSFORM_UNSUPPORTED'
  | 'PROPERTY_UNAVAILABLE'
  | 'DIRECT_ORIGIN_UNPROVEN'
  | 'UNSUPPORTED_PROPERTY'
  | 'UNSUPPORTED_LINE_MODE'
  | 'PROPERTY_PRECISION_UNSUPPORTED'
  | 'SECTION_ORIGINALS_UNPROVEN'
  | 'CARRIER_UNPROVEN'
  | 'NATIVE_OWNER_UNVERIFIED'
  | 'NATIVE_CONTEXT_UNVERIFIED'
  | 'PURE_XML_PROOF_UNVERIFIED'
  | 'NATIVE_WRITE_UNIMPLEMENTED'
  | 'NATIVE_READBACK_UNVERIFIED'
  | 'NATIVE_RESTORE_UNIMPLEMENTED';

export interface TemplatePreflightBlocker {
  readonly code: TemplatePreflightBlockerCode;
  readonly location?: TemplatePreflightLocation;
  readonly property?: TemplatePropertyName;
}

export interface TemplatePreflightItem {
  readonly location: TemplatePreflightLocation;
  readonly ruleId: string;
  readonly role: string;
  readonly sourceIds: readonly string[];
  readonly property: TemplatePropertyName;
  readonly target: Readonly<TemplatePropertyValue>;
  readonly before: NativeTemplatePropertyObservation | null;
  readonly eastAsiaOrigins?: TemplateEastAsiaOrigins;
  /** Value comparison only, never feasibility, write approval, or a native plan. */
  readonly comparison: 'unchanged' | 'different' | 'unavailable';
}

export interface DocumentTemplatePreflightReport {
  readonly kind: 'document-template-native-preflight-report';
  readonly usage: 'ordinary-read-data-only';
  readonly status: 'blocked' | 'no-op';
  readonly nativeVerified: false;
  readonly writePermission: false;
  readonly restorePermission: false;
  readonly nativeOwnerVerified: false;
  readonly nativeReadLeaseVerified: false;
  readonly pureXmlVerified: false;
  readonly sourceAuthority: 'caller-supplied-unverified';
  readonly coverage: 'explicit-read-model-locations-only';
  readonly templateId: string;
  readonly templateVersion: string;
  readonly expectedContentKey: string;
  readonly freshContentKey: string;
  readonly unresolvedFields: readonly string[];
  readonly preserved: readonly TemplatePreflightLocation[];
  readonly items: readonly TemplatePreflightItem[];
  readonly blockers: readonly TemplatePreflightBlocker[];
}

function position(location: TemplatePreflightLocation): string {
  return JSON.stringify([location.kind, location.index]);
}

function locationIdentity(location: TemplatePreflightLocation): TemplatePreflightLocation {
  return { kind: location.kind, index: location.index, id: location.id };
}

function parseBindings(input: unknown): DocumentTemplatePreflightBindings {
  const root = templateRecord(
    input,
    ['templateId', 'templateVersion', 'locations'],
    ['templateId', 'templateVersion', 'locations'],
    'preflight.bindings',
  );
  const seen = new Set<string>();
  const locations = templateArray(root.locations, 'preflight.bindings.locations', true).map(
    (input, index): TemplatePreflightBinding => {
      const path = `preflight.bindings.locations[${index}]`;
      const data = templateRecord(
        input,
        ['kind', 'index', 'id', 'disposition', 'role'],
        ['kind', 'index', 'id', 'disposition'],
        path,
      );
      if (data.kind !== 'paragraph' && data.kind !== 'section')
        return templateContractError(path, 'unknown location kind');
      if (typeof data.index !== 'number' || !Number.isSafeInteger(data.index) || data.index < 0)
        return templateContractError(path, 'expected a non-negative safe index');
      const id = templateText(data.id, `${path}.id`);
      if (id.length > 200) return templateContractError(path, 'location id exceeds read budget');
      const location: TemplatePreflightLocation = {
        kind: data.kind,
        index: data.index === 0 ? 0 : data.index,
        id,
      };
      const key = position(location);
      if (seen.has(key)) return templateContractError(path, 'duplicate location binding');
      seen.add(key);
      if (data.disposition === 'preserve') {
        if (Object.hasOwn(data, 'role'))
          return templateContractError(path, 'preserve cannot also assign a role');
        return { ...location, disposition: 'preserve' };
      }
      if (data.disposition !== 'role')
        return templateContractError(path, 'expected an explicit role or preserve');
      return {
        ...location,
        disposition: 'role',
        role: templateText(data.role, `${path}.role`),
      };
    },
  );
  return {
    templateId: templateText(root.templateId, 'preflight.bindings.templateId'),
    templateVersion: templateText(root.templateVersion, 'preflight.bindings.templateVersion'),
    locations,
  };
}

/** Only called on new detached records; never walks a caller object. */
function freezeReport<T>(value: T): T {
  if (value && typeof value === 'object') {
    for (const child of Object.values(value)) freezeReport(child);
    Object.freeze(value);
  }
  return value;
}

function exactUnits(value: number, multiplier: number, maximum: number, allowZero: boolean) {
  return (
    !Object.is(value, -0) &&
    (allowZero ? value >= 0 : value > 0) &&
    Number.isSafeInteger(value * multiplier) &&
    value * multiplier <= maximum &&
    (value * multiplier) / multiplier === value
  );
}

function validFont(value: string): boolean {
  if (value.length > 200 || value !== value.trim() || /[\u0000-\u001f]/u.test(value)) return false;
  for (let index = 0; index < value.length; index++) {
    const code = value.charCodeAt(index);
    if (code === 0xfffe || code === 0xffff) return false;
    if (code >= 0xd800 && code <= 0xdbff) {
      const next = value.charCodeAt(++index);
      if (!(next >= 0xdc00 && next <= 0xdfff)) return false;
    } else if (code >= 0xdc00 && code <= 0xdfff) return false;
  }
  return true;
}

function samePropertyValue(
  left: Readonly<TemplatePropertyValue>,
  right: Readonly<TemplatePropertyValue>,
): boolean {
  if (typeof left === 'string' || typeof right === 'string') return left === right;
  return (
    Object.is(left.value, right.value) &&
    ('unit' in left ? left.unit : undefined) === ('unit' in right ? right.unit : undefined) &&
    ('mode' in left ? left.mode : undefined) === ('mode' in right ? right.mode : undefined)
  );
}

function technicalBlocker(
  property: TemplatePropertyName,
  target: Readonly<TemplatePropertyValue>,
): TemplatePreflightBlockerCode | undefined {
  if (property === 'fontLatin') return 'UNSUPPORTED_PROPERTY';
  if (property === 'fontEastAsia')
    return typeof target === 'string' && validFont(target) ? undefined : 'UNSUPPORTED_PROPERTY';
  if (property === 'alignment') return undefined; // already parsed against four explicit values
  if (typeof target === 'string') return 'UNSUPPORTED_PROPERTY';
  if (property === 'lineSpacing' && (!('mode' in target) || target.mode !== 'exact'))
    return 'UNSUPPORTED_LINE_MODE';
  const isSize = property === 'fontSize';
  return exactUnits(
    target.value,
    isSize ? 2 : 20,
    isSize ? 3276 : 31680,
    !isSize && property !== 'lineSpacing',
  )
    ? undefined
    : 'PROPERTY_PRECISION_UNSUPPORTED';
}

function topologyConsistent(view: DocumentTemplateReadView): boolean {
  const paragraphs = view.locations.filter((location) => location.kind === 'paragraph');
  const sections = view.locations.filter((location) => location.kind === 'section');
  return (
    paragraphs.length > 0 &&
    paragraphs.every((location, index) => location.index === index) &&
    sections.length === 1 &&
    sections[0]!.index === 0 &&
    view.sections.status === 'known' &&
    view.sections.value === sections.length
  );
}

/**
 * Assess normalized ordinary observations and explicit per-location choices.
 * Invalid input/coverage/roles reject before returning any report. There is no
 * native port, XML, writer, receipt, or undo handle in this API. Public labels
 * and increasing readSequence cannot prove a real read lease or native owner.
 * All role requests, even equal values and section-only requests, stay blocked.
 * A no-op means a valid all-preserve read-model assessment only.
 */
export async function inspectDocumentTemplatePreflight(
  specInput: unknown,
  bindingInput: unknown,
  expectedInput: unknown,
  freshInput: unknown,
): Promise<DocumentTemplatePreflightReport> {
  // Capture every caller input before the first await. Nested descriptor
  // traps can still execute; this is not an atomic snapshot of the object graph.
  const spec = parseDocumentTemplateSpec(specInput);
  const bindings = parseBindings(bindingInput);
  const expected = parseDocumentTemplateReadView(expectedInput);
  const fresh = parseDocumentTemplateReadView(freshInput);
  if (bindings.templateId !== spec.id || bindings.templateVersion !== spec.version)
    return templateContractError('preflight.bindings', 'template identity/version mismatch');
  const expectedLocations = new Map(
    expected.locations.map((location) => [position(location), location]),
  );
  if (bindings.locations.length !== expected.locations.length)
    return templateContractError(
      'preflight.bindings',
      'every observed location needs an explicit choice',
    );
  const rulesByRole = new Map<string, typeof spec.rules>();
  for (const rule of spec.rules) {
    const key = JSON.stringify([rule.kind, rule.role]);
    rulesByRole.set(key, [...(rulesByRole.get(key) ?? []), rule]);
  }
  for (const binding of bindings.locations) {
    const location = expectedLocations.get(position(binding));
    if (!location || location.id !== binding.id)
      return templateContractError(
        'preflight.bindings',
        'foreign or conflicting location identity',
      );
    if (
      binding.disposition === 'role' &&
      !rulesByRole.has(JSON.stringify([binding.kind, binding.role]))
    )
      return templateContractError('preflight.bindings', 'unknown role for location kind');
  }
  const [expectedContentKey, freshContentKey] = await Promise.all([
    documentTemplateReadContentKey(expected),
    documentTemplateReadContentKey(fresh),
  ]);
  const blockers: TemplatePreflightBlocker[] = [];
  const add = (
    code: TemplatePreflightBlockerCode,
    location?: TemplatePreflightLocation,
    property?: TemplatePropertyName,
  ) => {
    blockers.push({
      code,
      ...(location ? { location: locationIdentity(location) } : {}),
      ...(property ? { property } : {}),
    });
  };
  if (expectedContentKey !== freshContentKey) add('CONTENT_CHANGED');
  if (
    expected.adapterSession !== fresh.adapterSession ||
    expected.ownerId !== fresh.ownerId ||
    expected.lifetimeGeneration !== fresh.lifetimeGeneration
  )
    add('OWNER_CHANGED');
  if (fresh.readSequence <= expected.readSequence) add('FRESH_READ_NOT_NEWER');
  if (fresh.source !== 'office-word-native-observation') add('SOURCE_UNVERIFIED');
  if (
    Object.values(fresh.requirements).some(
      (requirement) => requirement.status !== 'known' || !requirement.value,
    )
  )
    add('REQUIREMENTS_UNAVAILABLE');
  if (fresh.identity.status !== 'known' || fresh.identity.value !== 'tracked-anchor-observed')
    add('DOCUMENT_IDENTITY_UNPROVEN');
  if (fresh.revisions.status !== 'known' || fresh.revisions.value !== 'Off')
    add('REVISIONS_UNPROVEN');
  if (fresh.tables.status !== 'known') add('TABLES_UNPROVEN');
  else if (fresh.tables.value !== 0) add('TABLES_UNSUPPORTED');
  if (fresh.sections.status !== 'known') add('SECTIONS_UNPROVEN');
  else if (fresh.sections.value !== 1) add('SECTIONS_UNSUPPORTED');
  if (!topologyConsistent(fresh)) add('LOCATION_TOPOLOGY_UNPROVEN');
  if (spec.unresolvedFields.length) add('SPECIFICATION_UNRESOLVED');

  const freshLocations = new Map(fresh.locations.map((location) => [position(location), location]));
  const preserved: TemplatePreflightLocation[] = [];
  const items: TemplatePreflightItem[] = [];
  let hasParagraphRequest = false;
  for (const binding of bindings.locations) {
    if (binding.disposition === 'preserve') {
      preserved.push(locationIdentity(binding));
      continue;
    }
    hasParagraphRequest ||= binding.kind === 'paragraph';
    const observedLocation = freshLocations.get(position(binding));
    const observed = observedLocation?.id === binding.id ? observedLocation : undefined;
    if (observed?.pureSupport !== 'supported') add('PURE_TRANSFORM_UNSUPPORTED', binding);
    if (binding.kind === 'section') {
      // Section XML transformation needs all six explicit original attributes.
      // A scalar origin label still does not prove raw XML/getter agreement.
      if (
        templateSectionPropertyNames.some((property) => {
          const original = observed?.properties[property];
          return (
            original?.status !== 'known' ||
            original.directOrigin !== 'captured' ||
            technicalBlocker(property, original.value) !== undefined
          );
        })
      )
        add('SECTION_ORIGINALS_UNPROVEN', binding);
    }
    for (const rule of rulesByRole.get(JSON.stringify([binding.kind, binding.role]))!) {
      for (const property of templatePropertyNames(rule.kind)) {
        if (!Object.hasOwn(rule.properties, property)) continue;
        if (items.length >= MAX_TEMPLATE_CHECK_ITEMS)
          return templateContractError(
            'preflight',
            'comparison budget exceeded; no partial report',
          );
        const target = (
          rule.properties as Partial<Record<TemplatePropertyName, TemplatePropertyValue>>
        )[property]!;
        const before = observed?.properties[property] ?? null;
        const comparison =
          before?.status === 'known'
            ? samePropertyValue(before.value, target)
              ? 'unchanged'
              : 'different'
            : 'unavailable';
        if (comparison === 'unavailable') add('PROPERTY_UNAVAILABLE', binding, property);
        if (!before || before.directOrigin === 'unproven')
          add('DIRECT_ORIGIN_UNPROVEN', binding, property);
        const technical = technicalBlocker(property, target);
        if (technical) add(technical, binding, property);
        items.push({
          location: locationIdentity(binding),
          ruleId: rule.id,
          role: rule.role,
          sourceIds: [...rule.sourceIds],
          property,
          target,
          before,
          ...(property === 'fontEastAsia' && observed?.eastAsiaOrigins
            ? { eastAsiaOrigins: observed.eastAsiaOrigins }
            : {}),
          comparison,
        });
      }
    }
  }
  if (items.length) {
    // These proofs are not in this ordinary data API. No scalar, supported
    // flag, all-matching comparison, or recognized terminal boundary opens them.
    if (hasParagraphRequest) add('CARRIER_UNPROVEN');
    add('NATIVE_OWNER_UNVERIFIED');
    add('NATIVE_CONTEXT_UNVERIFIED');
    add('PURE_XML_PROOF_UNVERIFIED');
    add('NATIVE_WRITE_UNIMPLEMENTED');
    add('NATIVE_READBACK_UNVERIFIED');
    add('NATIVE_RESTORE_UNIMPLEMENTED');
  }
  return freezeReport({
    kind: 'document-template-native-preflight-report',
    usage: 'ordinary-read-data-only',
    status: blockers.length ? 'blocked' : 'no-op',
    nativeVerified: false,
    writePermission: false,
    restorePermission: false,
    nativeOwnerVerified: false,
    nativeReadLeaseVerified: false,
    pureXmlVerified: false,
    sourceAuthority: 'caller-supplied-unverified',
    coverage: 'explicit-read-model-locations-only',
    templateId: spec.id,
    templateVersion: spec.version,
    expectedContentKey,
    freshContentKey,
    unresolvedFields: [...spec.unresolvedFields],
    preserved,
    items,
    blockers,
  });
}
