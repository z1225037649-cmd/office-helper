import {
  parseTemplateProperty,
  templateArray,
  templateContractError,
  templatePropertyNames,
  templateRecord,
  type TemplatePropertyName,
  type TemplatePropertyValue,
} from './template-spec';

export type TemplateNativeReadFailureReason =
  'unsupported-api' | 'native-read-failed' | 'invalid-native-return' | 'unproven';

export type TemplateNativeReadStatus<T> =
  | { readonly status: 'known'; readonly value: T }
  | { readonly status: 'unknown' }
  | { readonly status: 'failure'; readonly reason: TemplateNativeReadFailureReason };

export type NativeTemplatePropertyObservation =
  | {
      readonly status: 'known';
      readonly value: Readonly<TemplatePropertyValue>;
      readonly directOrigin: 'captured' | 'absent' | 'unproven';
    }
  | {
      readonly status: 'mixed';
      readonly directOrigin: 'captured' | 'absent' | 'unproven';
    }
  | {
      readonly status: 'unavailable';
      readonly reason: TemplateNativeReadFailureReason;
      readonly directOrigin: 'captured' | 'absent' | 'unproven';
    };

/** Explicit XML names when every text run agrees but the paragraph mark differs. */
export interface TemplateEastAsiaOrigins {
  readonly mark: string;
  readonly text: string;
  readonly runCount: number;
}

export interface NativeTemplateLocationView {
  readonly kind: 'paragraph' | 'section';
  readonly index: number;
  readonly id: string;
  readonly pureSupport: 'supported' | 'unsupported' | 'unknown';
  readonly carrier: 'unknown' | 'missing' | 'unverified-terminal-boundary' | 'not-applicable';
  readonly eastAsiaOrigins?: TemplateEastAsiaOrigins;
  readonly properties: Readonly<
    Partial<Record<TemplatePropertyName, NativeTemplatePropertyObservation>>
  >;
}

/**
 * Serializable observation data, never a native capability or executable plan.
 * Source, identity, proof and origin labels are caller claims, not authentication.
 */
export interface DocumentTemplateReadView {
  readonly kind: 'document-template-native-read-view';
  readonly nativeVerified: false;
  readonly writePermission: false;
  readonly restorePermission: false;
  readonly source: 'office-word-native-observation' | 'synthetic-read-model';
  readonly adapterSession: string;
  readonly ownerId: string;
  readonly lifetimeGeneration: number;
  readonly contentProofKey: string;
  readonly readSequence: number;
  readonly diagnosticName?: string;
  readonly requirements: {
    readonly wordApi13: TemplateNativeReadStatus<boolean>;
    readonly wordApiDesktop13: TemplateNativeReadStatus<boolean>;
  };
  readonly identity: TemplateNativeReadStatus<'unproven' | 'tracked-anchor-observed'>;
  readonly revisions: TemplateNativeReadStatus<'Off' | 'TrackAll' | 'TrackMineOnly'>;
  readonly tables: TemplateNativeReadStatus<number>;
  readonly sections: TemplateNativeReadStatus<number>;
  readonly locations: readonly NativeTemplateLocationView[];
}

const failureReasons = [
  'unsupported-api',
  'native-read-failed',
  'invalid-native-return',
  'unproven',
] as const;

function choice<T extends string>(input: unknown, values: readonly T[], path: string): T {
  if (typeof input !== 'string' || !values.includes(input as T))
    return templateContractError(path, 'unknown explicit value');
  return input as T;
}

function label(input: unknown, path: string): string {
  if (typeof input !== 'string' || !input.trim() || input.length > 200)
    return templateContractError(path, 'expected non-empty text of at most 200 characters');
  // Identities retain exact text; normalization could merge distinct owners.
  return input;
}

function nonnegativeInteger(input: unknown, path: string): number {
  if (typeof input !== 'number' || !Number.isSafeInteger(input) || input < 0)
    return templateContractError(path, 'expected a non-negative safe integer');
  return input === 0 ? 0 : input;
}

function booleanValue(input: unknown, path: string): boolean {
  if (typeof input !== 'boolean') return templateContractError(path, 'expected a boolean');
  return input;
}

function readStatus<T>(
  input: unknown,
  readValue: (input: unknown, path: string) => T,
  path: string,
): TemplateNativeReadStatus<T> {
  const data = templateRecord(input, ['status', 'value', 'reason'], ['status'], path);
  if (data.status === 'unknown') {
    if (Object.hasOwn(data, 'value') || Object.hasOwn(data, 'reason'))
      return templateContractError(path, 'unknown status cannot carry a value or failure');
    return Object.freeze({ status: 'unknown' });
  }
  if (data.status === 'known') {
    if (!Object.hasOwn(data, 'value') || Object.hasOwn(data, 'reason'))
      return templateContractError(path, 'known status requires only a value');
    return Object.freeze({ status: 'known', value: readValue(data.value, `${path}.value`) });
  }
  if (data.status === 'failure') {
    if (!Object.hasOwn(data, 'reason') || Object.hasOwn(data, 'value'))
      return templateContractError(path, 'failure status requires only a reason');
    return Object.freeze({
      status: 'failure',
      reason: choice(data.reason, failureReasons, `${path}.reason`),
    });
  }
  return templateContractError(path, 'unknown read status');
}

function propertyObservation(
  property: TemplatePropertyName,
  input: unknown,
  path: string,
): NativeTemplatePropertyObservation {
  const data = templateRecord(
    input,
    ['status', 'value', 'reason', 'directOrigin'],
    ['status', 'directOrigin'],
    path,
  );
  const directOrigin = choice(
    data.directOrigin,
    ['captured', 'absent', 'unproven'],
    `${path}.directOrigin`,
  );
  if (data.status === 'known') {
    if (!Object.hasOwn(data, 'value') || Object.hasOwn(data, 'reason'))
      return templateContractError(path, 'known property requires only a value');
    const value = parseTemplateProperty(property, data.value, `${path}.value`);
    return Object.freeze({
      status: 'known',
      value: typeof value === 'object' ? Object.freeze(value) : value,
      directOrigin,
    });
  }
  if (data.status === 'mixed') {
    if (Object.hasOwn(data, 'value') || Object.hasOwn(data, 'reason'))
      return templateContractError(path, 'mixed property cannot carry a value or failure');
    return Object.freeze({ status: 'mixed', directOrigin });
  }
  if (data.status === 'unavailable') {
    if (!Object.hasOwn(data, 'reason') || Object.hasOwn(data, 'value'))
      return templateContractError(path, 'unavailable property requires only a reason');
    return Object.freeze({
      status: 'unavailable',
      reason: choice(data.reason, failureReasons, `${path}.reason`),
      directOrigin,
    });
  }
  return templateContractError(path, 'unknown property observation status');
}

function parseEastAsiaOrigins(input: unknown, path: string): TemplateEastAsiaOrigins {
  const keys = ['mark', 'text', 'runCount'];
  const data = templateRecord(input, keys, keys, path);
  const mark = label(data.mark, `${path}.mark`);
  const text = label(data.text, `${path}.text`);
  const runCount = nonnegativeInteger(data.runCount, `${path}.runCount`);
  if (
    mark === text ||
    runCount < 1 ||
    runCount > 25_000 ||
    [mark, text].some(
      (name) => name !== name.trim() || /[\u0000-\u001f\ud800-\udfff\ufffe\uffff]/u.test(name),
    )
  )
    return templateContractError(
      path,
      'expected distinct explicit mark and text fonts and nonempty runs',
    );
  return Object.freeze({ mark, text, runCount });
}

function locationView(input: unknown, path: string): NativeTemplateLocationView {
  const keys = ['kind', 'index', 'id', 'pureSupport', 'carrier', 'properties'];
  const data = templateRecord(input, [...keys, 'eastAsiaOrigins'], keys, path);
  const kind = choice(data.kind, ['paragraph', 'section'], `${path}.kind`);
  const carrier = choice(
    data.carrier,
    kind === 'section'
      ? ['not-applicable']
      : ['unknown', 'missing', 'unverified-terminal-boundary'],
    `${path}.carrier`,
  );
  const values = templateRecord(
    data.properties,
    templatePropertyNames(kind),
    [],
    `${path}.properties`,
  );
  const properties: Partial<Record<TemplatePropertyName, NativeTemplatePropertyObservation>> = {};
  for (const property of templatePropertyNames(kind)) {
    if (Object.hasOwn(values, property))
      properties[property] = propertyObservation(
        property,
        values[property],
        `${path}.properties.${property}`,
      );
  }
  let eastAsiaOrigins: TemplateEastAsiaOrigins | undefined;
  if (Object.hasOwn(data, 'eastAsiaOrigins')) {
    const font = properties.fontEastAsia;
    if (kind !== 'paragraph' || font?.status !== 'mixed' || font.directOrigin !== 'unproven')
      return templateContractError(path, 'font details require an unresolved mixed paragraph font');
    eastAsiaOrigins = parseEastAsiaOrigins(data.eastAsiaOrigins, `${path}.eastAsiaOrigins`);
  }
  return Object.freeze({
    kind,
    index: nonnegativeInteger(data.index, `${path}.index`),
    id: label(data.id, `${path}.id`),
    pureSupport: choice(
      data.pureSupport,
      ['supported', 'unsupported', 'unknown'],
      `${path}.pureSupport`,
    ),
    carrier,
    ...(eastAsiaOrigins ? { eastAsiaOrigins } : {}),
    properties: Object.freeze(properties),
  });
}

/**
 * Snapshot each parsed layer through data descriptors, then detach and deeply
 * freeze it. Caller ordinary getters and methods are never used. Proxy traps
 * for prototypes/own keys/descriptors can still run or throw; this is not an
 * atomic snapshot of an arbitrary object graph.
 *
 * Total paragraph plus section locations are limited to 1500. Counts and
 * sparse indexes remain observations, so no coverage or identity is inferred.
 */
export function parseDocumentTemplateReadView(input: unknown): DocumentTemplateReadView {
  const requiredKeys = [
    'kind',
    'nativeVerified',
    'writePermission',
    'restorePermission',
    'source',
    'adapterSession',
    'ownerId',
    'lifetimeGeneration',
    'contentProofKey',
    'readSequence',
    'requirements',
    'identity',
    'revisions',
    'tables',
    'sections',
    'locations',
  ];
  const data = templateRecord(
    input,
    [...requiredKeys, 'diagnosticName'],
    requiredKeys,
    'templateReadView',
  );
  if (
    data.kind !== 'document-template-native-read-view' ||
    data.nativeVerified !== false ||
    data.writePermission !== false ||
    data.restorePermission !== false
  )
    return templateContractError(
      'templateReadView',
      'read observations require all permissions false',
    );
  if (
    typeof data.contentProofKey !== 'string' ||
    !/^(?:sha256:[0-9a-f]{64}|opaque:[A-Za-z0-9_-]{1,80})$/u.test(data.contentProofKey)
  )
    return templateContractError(
      'templateReadView.contentProofKey',
      'expected a bounded proof label',
    );
  const requirements = templateRecord(
    data.requirements,
    ['wordApi13', 'wordApiDesktop13'],
    ['wordApi13', 'wordApiDesktop13'],
    'templateReadView.requirements',
  );
  const indexes = new Set<string>();
  const identities = new Set<string>();
  const locations = templateArray(data.locations, 'templateReadView.locations', true).map(
    (input, index) => {
      const path = `templateReadView.locations[${index}]`;
      const location = locationView(input, path);
      const indexKey = JSON.stringify([location.kind, location.index]);
      const identityKey = JSON.stringify([location.kind, location.id]);
      if (indexes.has(indexKey) || identities.has(identityKey))
        return templateContractError(path, 'duplicate location index or identity for its kind');
      indexes.add(indexKey);
      identities.add(identityKey);
      return location;
    },
  );
  return Object.freeze({
    kind: 'document-template-native-read-view',
    nativeVerified: false,
    writePermission: false,
    restorePermission: false,
    source: choice(
      data.source,
      ['office-word-native-observation', 'synthetic-read-model'],
      'templateReadView.source',
    ),
    adapterSession: label(data.adapterSession, 'templateReadView.adapterSession'),
    ownerId: label(data.ownerId, 'templateReadView.ownerId'),
    lifetimeGeneration: nonnegativeInteger(
      data.lifetimeGeneration,
      'templateReadView.lifetimeGeneration',
    ),
    contentProofKey: data.contentProofKey,
    readSequence: nonnegativeInteger(data.readSequence, 'templateReadView.readSequence'),
    ...(Object.hasOwn(data, 'diagnosticName')
      ? { diagnosticName: label(data.diagnosticName, 'templateReadView.diagnosticName') }
      : {}),
    requirements: Object.freeze({
      wordApi13: readStatus(
        requirements.wordApi13,
        booleanValue,
        'templateReadView.requirements.wordApi13',
      ),
      wordApiDesktop13: readStatus(
        requirements.wordApiDesktop13,
        booleanValue,
        'templateReadView.requirements.wordApiDesktop13',
      ),
    }),
    identity: readStatus(
      data.identity,
      (value, path) => choice(value, ['unproven', 'tracked-anchor-observed'] as const, path),
      'templateReadView.identity',
    ),
    revisions: readStatus(
      data.revisions,
      (value, path) => choice(value, ['Off', 'TrackAll', 'TrackMineOnly'] as const, path),
      'templateReadView.revisions',
    ),
    tables: readStatus(data.tables, nonnegativeInteger, 'templateReadView.tables'),
    sections: readStatus(data.sections, nonnegativeInteger, 'templateReadView.sections'),
    locations: Object.freeze(locations),
  });
}

/**
 * Serialize only the detached normalized safety projection. JSON.stringify
 * folds -0 into 0, although explicit point observations retain their sign.
 * Emit the valid JSON number token -0 instead. Keys and strings remain JSON
 * quoted, so no legal string, object or array can impersonate that number;
 * no sentinel shape or reserved string value is introduced.
 */
function contentComparisonJson(input: unknown): string {
  if (typeof input === 'number') {
    if (!Number.isFinite(input))
      return templateContractError('templateReadView.contentKey', 'expected a finite number');
    return Object.is(input, -0) ? '-0' : JSON.stringify(input);
  }
  if (input === null || typeof input === 'string' || typeof input === 'boolean')
    return JSON.stringify(input);
  if (Array.isArray(input)) return `[${input.map(contentComparisonJson).join(',')}]`;
  if (typeof input === 'object')
    return `{${Object.entries(input)
      .map(([key, value]) => `${JSON.stringify(key)}:${contentComparisonJson(value)}`)
      .join(',')}}`;
  return templateContractError('templateReadView.contentKey', 'expected normalized JSON data');
}

/**
 * A stable comparison digest of normalized safety fields, preserving negative
 * zero in explicit point observations. Sequence and a
 * diagnostic name describe the read, not content equality. The supplied proof
 * key itself is included; computing this digest never authenticates that key,
 * source, owner or native identity and never grants any permission.
 */
export async function documentTemplateReadContentKey(input: unknown): Promise<string> {
  // Finish snapshotting synchronously, before a digest await can yield control.
  const view = parseDocumentTemplateReadView(input);
  const projection = {
    kind: view.kind,
    nativeVerified: view.nativeVerified,
    writePermission: view.writePermission,
    restorePermission: view.restorePermission,
    source: view.source,
    adapterSession: view.adapterSession,
    ownerId: view.ownerId,
    lifetimeGeneration: view.lifetimeGeneration,
    contentProofKey: view.contentProofKey,
    requirements: view.requirements,
    identity: view.identity,
    revisions: view.revisions,
    tables: view.tables,
    sections: view.sections,
    locations: view.locations,
  };
  const subtle = globalThis.crypto?.subtle;
  if (!subtle || typeof subtle.digest !== 'function')
    return templateContractError('templateReadView.contentKey', 'WebCrypto SHA-256 is unavailable');
  const bytes = new TextEncoder().encode(contentComparisonJson(projection));
  const digest = await subtle.digest('SHA-256', new Uint8Array(bytes).buffer);
  const hex = Array.from(new Uint8Array(digest), (byte) => byte.toString(16).padStart(2, '0')).join(
    '',
  );
  return `sha256:${hex}`;
}
