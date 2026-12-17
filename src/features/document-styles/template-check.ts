import {
  parseDocumentTemplateSpec,
  parseTemplateProperty,
  templateArray,
  templateContractError,
  templatePropertyNames,
  templateRecord,
  templateText,
  type TemplatePropertyName,
  type TemplatePropertyValue,
} from './template-spec';

/** Technical report budget, not a unit rule or a claim of document coverage. */
export const MAX_TEMPLATE_CHECK_ITEMS = 12_000;

/** Opaque caller identity and zero-based position; neither is a native handle. */
export interface TemplateCheckLocation {
  kind: 'paragraph' | 'section';
  id: string;
  index: number;
}

export type TemplatePropertyObservation =
  | { status: 'known'; value: TemplatePropertyValue }
  | { status: 'mixed' }
  | { status: 'unsupported'; reason: string };

export interface DocumentTemplateCheckInput {
  documentId: string;
  revision: string;
  bindings: { ruleId: string; locations: TemplateCheckLocation[] }[];
  observations: {
    location: TemplateCheckLocation;
    properties: Partial<Record<TemplatePropertyName, TemplatePropertyObservation>>;
  }[];
}

interface TemplateCheckItemBase {
  ruleId: string;
  role: string;
  sourceIds: string[];
  location: TemplateCheckLocation | null;
  property: TemplatePropertyName;
  target: TemplatePropertyValue;
}

export type TemplateCheckItem = TemplateCheckItemBase &
  (
    | { status: 'unchanged' | 'different'; before: TemplatePropertyValue }
    | {
        status: 'unavailable';
        reason:
          'unbound-rule' | 'missing-observation' | 'mixed-observation' | 'unsupported-observation';
      }
  );

export interface DocumentTemplateCheckReport {
  type: 'document-template-read-only-check';
  templateId: string;
  templateVersion: string;
  documentId: string;
  revision: string;
  sourceAuthority: 'caller-supplied-unverified';
  coverage: 'explicit-bindings-and-properties-only';
  specificationCompleteness: 'not-established';
  nativeStateVerified: false;
  writePermission: false;
  restorePermission: false;
  status: 'unavailable' | 'differences' | 'checked-values-match';
  unresolvedFields: string[];
  counts: { unchanged: number; different: number; unavailable: number };
  items: TemplateCheckItem[];
}

function locationKey(location: TemplateCheckLocation): string {
  return JSON.stringify([location.kind, location.index]);
}

function parseLocation(input: unknown, path: string): TemplateCheckLocation {
  const location = templateRecord(input, ['kind', 'id', 'index'], ['kind', 'id', 'index'], path);
  if (location.kind !== 'paragraph' && location.kind !== 'section')
    return templateContractError(path, 'unknown location kind');
  if (!Number.isSafeInteger(location.index) || (location.index as number) < 0)
    return templateContractError(path, 'index must be a non-negative safe integer');
  return {
    kind: location.kind,
    id: templateText(location.id, `${path}.id`),
    index: location.index as number,
  };
}

function parseCheckInput(input: unknown): DocumentTemplateCheckInput {
  const root = templateRecord(
    input,
    ['documentId', 'revision', 'bindings', 'observations'],
    ['documentId', 'revision', 'bindings', 'observations'],
    'check',
  );
  const identitiesByPosition = new Map<string, string>();
  const positionsByIdentity = new Map<string, string>();
  const checkedLocation = (input: unknown, path: string) => {
    const location = parseLocation(input, path);
    const position = locationKey(location);
    const identity = JSON.stringify([location.kind, location.id]);
    if (
      (identitiesByPosition.has(position) && identitiesByPosition.get(position) !== identity) ||
      (positionsByIdentity.has(identity) && positionsByIdentity.get(identity) !== position)
    )
      return templateContractError(path, 'conflicting caller location identities');
    identitiesByPosition.set(position, identity);
    positionsByIdentity.set(identity, position);
    return location;
  };
  const ruleIds = new Set<string>();
  const bindings = templateArray(root.bindings, 'check.bindings', true).map((input, index) => {
    const path = `check.bindings[${index}]`;
    const binding = templateRecord(input, ['ruleId', 'locations'], ['ruleId', 'locations'], path);
    const ruleId = templateText(binding.ruleId, `${path}.ruleId`);
    if (ruleIds.has(ruleId)) return templateContractError(path, 'duplicate rule binding');
    ruleIds.add(ruleId);
    const locations = templateArray(binding.locations, `${path}.locations`, true).map(
      (input, index) => checkedLocation(input, `${path}.locations[${index}]`),
    );
    if (new Set(locations.map(locationKey)).size !== locations.length)
      return templateContractError(path, 'duplicate location in binding');
    return { ruleId, locations };
  });
  const observationKeys = new Set<string>();
  const observations = templateArray(root.observations, 'check.observations', true).map(
    (input, index) => {
      const path = `check.observations[${index}]`;
      const observation = templateRecord(
        input,
        ['location', 'properties'],
        ['location', 'properties'],
        path,
      );
      const location = checkedLocation(observation.location, `${path}.location`);
      const key = locationKey(location);
      if (observationKeys.has(key))
        return templateContractError(path, 'duplicate location observation');
      observationKeys.add(key);
      const properties = templateRecord(
        observation.properties,
        templatePropertyNames(location.kind),
        [],
        `${path}.properties`,
      );
      const parsed: Partial<Record<TemplatePropertyName, TemplatePropertyObservation>> = {};
      for (const property of templatePropertyNames(location.kind)) {
        if (!Object.hasOwn(properties, property)) continue;
        const propertyPath = `${path}.properties.${property}`;
        const value = templateRecord(
          properties[property],
          ['status', 'value', 'reason'],
          ['status'],
          propertyPath,
        );
        if (value.status === 'known') {
          templateRecord(value, ['status', 'value'], ['status', 'value'], propertyPath);
          parsed[property] = {
            status: 'known',
            value: parseTemplateProperty(property, value.value, propertyPath),
          };
        } else if (value.status === 'mixed') {
          templateRecord(value, ['status'], ['status'], propertyPath);
          parsed[property] = { status: 'mixed' };
        } else if (value.status === 'unsupported') {
          templateRecord(value, ['status', 'reason'], ['status', 'reason'], propertyPath);
          parsed[property] = {
            status: 'unsupported',
            reason: templateText(value.reason, `${propertyPath}.reason`),
          };
        } else return templateContractError(propertyPath, 'unknown observation status');
      }
      return { location, properties: parsed };
    },
  );
  return {
    documentId: templateText(root.documentId, 'check.documentId'),
    revision: templateText(root.revision, 'check.revision'),
    bindings,
    observations,
  };
}

/**
 * Compare only supplied values at explicit bindings. This does not read a host,
 * infer paragraph roles, certify a document, execute changes or restore state.
 */
export function checkDocumentTemplate(
  specInput: unknown,
  checkInput: unknown,
): DocumentTemplateCheckReport {
  const spec = parseDocumentTemplateSpec(specInput);
  const input = parseCheckInput(checkInput);
  const rules = new Map(spec.rules.map((rule) => [rule.id, rule]));
  const bindings = new Map(input.bindings.map((binding) => [binding.ruleId, binding.locations]));
  const occupiedTargets = new Set<string>();
  for (const binding of input.bindings) {
    const rule = rules.get(binding.ruleId);
    if (!rule) return templateContractError('check.bindings', 'unknown rule binding');
    for (const location of binding.locations) {
      if (location.kind !== rule.kind)
        return templateContractError('check.bindings', 'rule and location kinds differ');
      for (const property of templatePropertyNames(rule.kind)) {
        if (!Object.hasOwn(rule.properties, property)) continue;
        const key = JSON.stringify([locationKey(location), property]);
        if (occupiedTargets.has(key))
          return templateContractError(
            'check.bindings',
            'overlapping rules at the same location and property',
          );
        if (occupiedTargets.size >= MAX_TEMPLATE_CHECK_ITEMS)
          return templateContractError(
            'check.bindings',
            'comparison budget exceeded; no partial report',
          );
        occupiedTargets.add(key);
      }
    }
  }
  const observations = new Map(
    input.observations.map((observation) => [
      locationKey(observation.location),
      observation.properties,
    ]),
  );
  const items: TemplateCheckItem[] = [];
  const counts = { unchanged: 0, different: 0, unavailable: 0 };
  // Rule order, location order, then a fixed property order are deterministic.
  for (const rule of spec.rules) {
    const locations = bindings.get(rule.id);
    for (const location of locations?.length ? locations : [null]) {
      for (const property of templatePropertyNames(rule.kind)) {
        if (!Object.hasOwn(rule.properties, property)) continue;
        if (items.length >= MAX_TEMPLATE_CHECK_ITEMS)
          return templateContractError(
            'check.bindings',
            'comparison budget exceeded; no partial report',
          );
        const target = (
          rule.properties as Partial<Record<TemplatePropertyName, TemplatePropertyValue>>
        )[property]!;
        const base: TemplateCheckItemBase = {
          ruleId: rule.id,
          role: rule.role,
          sourceIds: [...rule.sourceIds],
          location: location ? { ...location } : null,
          property,
          target: structuredClone(target),
        };
        const observed = location ? observations.get(locationKey(location))?.[property] : undefined;
        if (!location || !observed || observed.status !== 'known') {
          const reason = !location
            ? 'unbound-rule'
            : !observed
              ? 'missing-observation'
              : observed.status === 'mixed'
                ? 'mixed-observation'
                : 'unsupported-observation';
          items.push({ ...base, status: 'unavailable', reason });
          counts.unavailable += 1;
        } else {
          // Parsers construct canonical key order, preserving modes and units.
          const status =
            JSON.stringify(observed.value) === JSON.stringify(target) ? 'unchanged' : 'different';
          items.push({ ...base, status, before: structuredClone(observed.value) });
          counts[status] += 1;
        }
      }
    }
  }
  return {
    type: 'document-template-read-only-check',
    templateId: spec.id,
    templateVersion: spec.version,
    documentId: input.documentId,
    revision: input.revision,
    sourceAuthority: 'caller-supplied-unverified',
    coverage: 'explicit-bindings-and-properties-only',
    specificationCompleteness: 'not-established',
    nativeStateVerified: false,
    writePermission: false,
    restorePermission: false,
    status:
      counts.unavailable || spec.unresolvedFields.length
        ? 'unavailable'
        : counts.different
          ? 'differences'
          : 'checked-values-match',
    unresolvedFields: [...spec.unresolvedFields],
    counts,
    items,
  };
}
