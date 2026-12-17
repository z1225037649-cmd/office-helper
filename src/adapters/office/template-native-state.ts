import {
  documentTemplateReadContentKey,
  parseDocumentTemplateReadView,
  type DocumentTemplateReadView,
} from '../../features/document-styles/template-native-contract';

/** Pure injected read model. No real document identity or native lifecycle is proved. */
export const templateNativeStateScope = Object.freeze({
  scope: 'pure-owner-read-model-only' as const,
  nativeVerified: false as const,
  writePermission: false as const,
  restorePermission: false as const,
});

type Scope = typeof templateNativeStateScope;
export type TemplateNativeOwnerState =
  'created' | 'reading' | 'observed' | 'blocked' | 'invalidated' | 'disposed';

export type TemplateNativeStateErrorCode =
  | 'INVALID_ARGUMENT'
  | 'INVALID_OWNER'
  | 'INVALID_LEASE'
  | 'OWNER_INVALIDATED'
  | 'OWNER_DISPOSED'
  | 'DOCUMENT_IDENTITY_DRIFT'
  | 'READ_REPLACED'
  | 'READ_CANCELLED'
  | 'READ_FAILED'
  | 'READ_VIEW_INVALID'
  | 'READ_SEQUENCE_MISMATCH'
  | 'READ_SEQUENCE_EXHAUSTED'
  | 'CONTENT_KEY_FAILED'
  | 'STALE_LEASE'
  | 'FRESH_READ_REQUIRED'
  | 'CONTENT_CHANGED';

export class TemplateNativeStateError extends Error {
  constructor(readonly code: TemplateNativeStateErrorCode) {
    super(`Template native read model: ${code}.`);
    this.name = 'TemplateNativeStateError';
  }
}

declare const ownerBrand: unique symbol;
declare const leaseBrand: unique symbol;

/** Ordinary fields, copied handles and matching owner labels confer no ownership. */
export interface TemplateNativeOwner extends Scope {
  readonly kind: 'template-native-owner';
  readonly [ownerBrand]: true;
}

export interface TemplateNativeReadLease extends Scope {
  readonly kind: 'template-native-read-lease';
  readonly [leaseBrand]: true;
}

export interface TemplateNativeReadRequest {
  readonly adapterSession: string;
  readonly ownerId: string;
  readonly lifetimeGeneration: number;
  readonly readSequence: number;
  readonly signal: AbortSignal;
}

/**
 * Captured once as own data properties. This is a read-only dependency contract,
 * not proof that arbitrary supplied JavaScript callbacks have no side effects.
 * No Word objects, setters, writer, receipt or title-history state are accepted.
 */
export interface TemplateNativeReadPort {
  read(request: TemplateNativeReadRequest): Promise<unknown>;
  cleanup?(): void | Promise<void>;
}

export type TemplateNativeObservationBlocker =
  'SYNTHETIC_OBSERVATION' | 'DOCUMENT_IDENTITY_UNPROVEN';

export interface TemplateNativeReadObservation extends Scope {
  readonly kind: 'template-native-read-observation';
  readonly usage: 'observation-only';
  /** "observed" describes a completed model read, never native qualification. */
  readonly state: 'observed' | 'blocked';
  readonly blockers: readonly TemplateNativeObservationBlocker[];
  readonly view: DocumentTemplateReadView;
  /** Independently computed over A's complete normalized safety projection. */
  readonly computedContentKey: string;
}

export interface TemplateNativeFreshReadObservation extends Scope {
  readonly kind: 'template-native-fresh-read-observation';
  readonly usage: 'observation-only';
  readonly expectedReadSequence: number;
  readonly freshReadSequence: number;
  readonly computedContentKey: string;
  readonly observation: TemplateNativeReadObservation;
}

export interface TemplateNativeOwnerInspection extends Scope {
  readonly kind: 'template-native-owner-inspection';
  readonly state: TemplateNativeOwnerState;
  readonly adapterSession: string;
  readonly ownerId: string;
  readonly lifetimeGeneration: number;
  readonly readSequence: number;
  readonly reason: TemplateNativeStateErrorCode | TemplateNativeObservationBlocker | null;
  readonly hasCurrentLease: boolean;
  readonly hasInFlightRead: boolean;
  readonly cleanupState: 'not-requested' | 'pending' | 'completed' | 'failed';
}

interface ReadAttempt {
  readonly lifetimeGeneration: number;
  readonly readSequence: number;
  readonly authorizationEpoch: number;
  readonly controller: AbortController;
}

interface OwnerRecord {
  readonly adapterSession: string;
  readonly ownerId: string;
  readonly read: TemplateNativeReadPort['read'];
  readonly cleanup: TemplateNativeReadPort['cleanup'];
  state: TemplateNativeOwnerState;
  lifetimeGeneration: number;
  readSequence: number;
  /** Cancellation consumes all baseline authorization without changing lifetime. */
  authorizationEpoch: number;
  currentAttempt: ReadAttempt | undefined;
  currentLease: TemplateNativeReadLease | undefined;
  reason: TemplateNativeOwnerInspection['reason'];
  cleanupState: TemplateNativeOwnerInspection['cleanupState'];
  cleanupPromise: Promise<void> | undefined;
}

interface LeaseRecord {
  readonly owner: TemplateNativeOwner;
  readonly lifetimeGeneration: number;
  readonly readSequence: number;
  readonly authorizationEpoch: number;
  readonly observation: TemplateNativeReadObservation;
}

const owners = new WeakMap<TemplateNativeOwner, OwnerRecord>();
const leases = new WeakMap<TemplateNativeReadLease, LeaseRecord>();

function fail(code: TemplateNativeStateErrorCode): never {
  throw new TemplateNativeStateError(code);
}

function object(input: unknown): input is object {
  return typeof input === 'object' && input !== null;
}

function ownData(input: unknown, allowed: readonly string[], required: readonly string[]) {
  if (!object(input)) return fail('INVALID_ARGUMENT');
  const prototype: unknown = Object.getPrototypeOf(input);
  if (prototype !== null && prototype !== Object.prototype) return fail('INVALID_ARGUMENT');
  const snapshot: Record<string, unknown> = Object.create(null) as Record<string, unknown>;
  for (const key of Reflect.ownKeys(input)) {
    if (typeof key !== 'string' || !allowed.includes(key)) return fail('INVALID_ARGUMENT');
    const descriptor = Object.getOwnPropertyDescriptor(input, key);
    if (!descriptor || !descriptor.enumerable || !Object.hasOwn(descriptor, 'value'))
      return fail('INVALID_ARGUMENT');
    snapshot[key] = descriptor.value;
  }
  if (required.some((key) => !Object.hasOwn(snapshot, key))) return fail('INVALID_ARGUMENT');
  return snapshot;
}

function label(input: unknown): string {
  if (typeof input !== 'string' || !input.trim() || input.length > 200)
    return fail('INVALID_ARGUMENT');
  return input;
}

function ownerRecord(input: unknown): { owner: TemplateNativeOwner; record: OwnerRecord } {
  if (!object(input)) return fail('INVALID_OWNER');
  const owner = input as TemplateNativeOwner;
  const record = owners.get(owner);
  if (!record) return fail('INVALID_OWNER');
  return { owner, record };
}

function live(record: OwnerRecord): void {
  if (record.state === 'disposed') return fail('OWNER_DISPOSED');
  if (record.state === 'invalidated')
    return fail(
      record.reason === 'DOCUMENT_IDENTITY_DRIFT' ? 'DOCUMENT_IDENTITY_DRIFT' : 'OWNER_INVALIDATED',
    );
}

function checkpoint(owner: TemplateNativeOwner, record: OwnerRecord, attempt: ReadAttempt): void {
  if (owners.get(owner) !== record) return fail('INVALID_OWNER');
  live(record);
  if (record.lifetimeGeneration !== attempt.lifetimeGeneration) return fail('OWNER_INVALIDATED');
  if (record.authorizationEpoch !== attempt.authorizationEpoch) return fail('READ_CANCELLED');
  if (record.currentAttempt !== attempt || record.readSequence !== attempt.readSequence)
    return fail('READ_REPLACED');
}

function block(record: OwnerRecord, code: TemplateNativeStateErrorCode): never {
  record.state = 'blocked';
  record.reason = code;
  record.currentAttempt = undefined;
  record.currentLease = undefined;
  return fail(code);
}

function invalidate(record: OwnerRecord, reason: 'OWNER_INVALIDATED' | 'DOCUMENT_IDENTITY_DRIFT') {
  if (record.state === 'disposed' || record.state === 'invalidated') return;
  const previous = record.currentAttempt;
  record.state = 'invalidated';
  record.reason = reason;
  record.lifetimeGeneration += 1;
  record.authorizationEpoch += 1;
  record.currentAttempt = undefined;
  record.currentLease = undefined;
  // All invalidation precedes synchronous AbortSignal listeners and their reentry.
  previous?.controller.abort();
}

/** Binding strings are diagnostic labels, not proven native document identity. */
export function createTemplateNativeOwner(
  binding: { readonly adapterSession: string; readonly ownerId: string },
  port: TemplateNativeReadPort,
): TemplateNativeOwner {
  const labels = ownData(binding, ['adapterSession', 'ownerId'], ['adapterSession', 'ownerId']);
  const callbacks = ownData(port, ['read', 'cleanup'], ['read']);
  const adapterSession = label(labels.adapterSession);
  const ownerId = label(labels.ownerId);
  if (
    typeof callbacks.read !== 'function' ||
    (Object.hasOwn(callbacks, 'cleanup') && typeof callbacks.cleanup !== 'function')
  )
    return fail('INVALID_ARGUMENT');
  const owner = Object.freeze({
    kind: 'template-native-owner',
    ...templateNativeStateScope,
  }) as TemplateNativeOwner;
  owners.set(owner, {
    adapterSession,
    ownerId,
    read: callbacks.read as TemplateNativeReadPort['read'],
    cleanup: callbacks.cleanup as TemplateNativeReadPort['cleanup'],
    state: 'created',
    lifetimeGeneration: 0,
    readSequence: 0,
    authorizationEpoch: 0,
    currentAttempt: undefined,
    currentLease: undefined,
    reason: null,
    cleanupState: 'not-requested',
    cleanupPromise: undefined,
  });
  return owner;
}

/**
 * Replacement retires the old current lease immediately. Its private completed
 * record remains usable only as an expected comparison baseline until cancel,
 * invalidation or disposal consumes that authorization epoch.
 */
export async function readTemplateNativeOwner(
  input: TemplateNativeOwner,
): Promise<TemplateNativeReadLease> {
  const { owner, record } = ownerRecord(input);
  live(record);
  if (record.readSequence === Number.MAX_SAFE_INTEGER) {
    invalidate(record, 'OWNER_INVALIDATED');
    return fail('READ_SEQUENCE_EXHAUSTED');
  }
  const previous = record.currentAttempt;
  const attempt: ReadAttempt = {
    lifetimeGeneration: record.lifetimeGeneration,
    readSequence: record.readSequence + 1,
    authorizationEpoch: record.authorizationEpoch,
    controller: new AbortController(),
  };
  record.readSequence = attempt.readSequence;
  record.currentAttempt = attempt;
  record.currentLease = undefined;
  record.state = 'reading';
  record.reason = null;
  previous?.controller.abort();
  checkpoint(owner, record, attempt);
  const request: TemplateNativeReadRequest = Object.freeze({
    adapterSession: record.adapterSession,
    ownerId: record.ownerId,
    lifetimeGeneration: attempt.lifetimeGeneration,
    readSequence: attempt.readSequence,
    signal: attempt.controller.signal,
  });
  let raw: unknown;
  try {
    raw = await Reflect.apply(record.read, undefined, [request]);
  } catch {
    checkpoint(owner, record, attempt);
    return block(record, 'READ_FAILED');
  }
  checkpoint(owner, record, attempt);
  let view: DocumentTemplateReadView;
  try {
    view = parseDocumentTemplateReadView(raw);
  } catch {
    checkpoint(owner, record, attempt);
    return block(record, 'READ_VIEW_INVALID');
  }
  // Descriptor/Proxy traps during synchronous parsing can invalidate or replace.
  checkpoint(owner, record, attempt);
  if (
    view.adapterSession !== record.adapterSession ||
    view.ownerId !== record.ownerId ||
    view.lifetimeGeneration !== attempt.lifetimeGeneration
  ) {
    invalidate(record, 'DOCUMENT_IDENTITY_DRIFT');
    return fail('DOCUMENT_IDENTITY_DRIFT');
  }
  if (view.readSequence !== attempt.readSequence) return block(record, 'READ_SEQUENCE_MISMATCH');
  let computedContentKey: string;
  try {
    computedContentKey = await documentTemplateReadContentKey(view);
  } catch {
    checkpoint(owner, record, attempt);
    return block(record, 'CONTENT_KEY_FAILED');
  }
  checkpoint(owner, record, attempt);
  const blockers: TemplateNativeObservationBlocker[] = [];
  if (view.source === 'synthetic-read-model') blockers.push('SYNTHETIC_OBSERVATION');
  if (view.identity.status !== 'known' || view.identity.value !== 'tracked-anchor-observed')
    blockers.push('DOCUMENT_IDENTITY_UNPROVEN');
  const state = blockers.length ? 'blocked' : 'observed';
  const observation: TemplateNativeReadObservation = Object.freeze({
    kind: 'template-native-read-observation',
    usage: 'observation-only',
    ...templateNativeStateScope,
    state,
    blockers: Object.freeze(blockers),
    view,
    computedContentKey,
  });
  const lease = Object.freeze({
    kind: 'template-native-read-lease',
    ...templateNativeStateScope,
  }) as TemplateNativeReadLease;
  leases.set(lease, {
    owner,
    lifetimeGeneration: attempt.lifetimeGeneration,
    readSequence: attempt.readSequence,
    authorizationEpoch: attempt.authorizationEpoch,
    observation,
  });
  record.currentLease = lease;
  record.currentAttempt = undefined;
  record.state = state;
  record.reason = blockers[0] ?? null;
  return lease;
}

function leaseRecord(owner: TemplateNativeOwner, record: OwnerRecord, input: unknown): LeaseRecord {
  if (!object(input)) return fail('INVALID_LEASE');
  const lease = leases.get(input as TemplateNativeReadLease);
  if (!lease || lease.owner !== owner) return fail('INVALID_LEASE');
  if (
    lease.lifetimeGeneration !== record.lifetimeGeneration ||
    lease.authorizationEpoch !== record.authorizationEpoch
  )
    return fail('STALE_LEASE');
  return lease;
}

/** Returns current read-only observations, including explicit blocked material. */
export function requireTemplateNativeReadLease(
  input: TemplateNativeOwner,
  readLease: TemplateNativeReadLease,
): TemplateNativeReadObservation {
  const { owner, record } = ownerRecord(input);
  live(record);
  const lease = leaseRecord(owner, record, readLease);
  if (record.currentLease !== readLease || record.currentAttempt) return fail('STALE_LEASE');
  return lease.observation;
}

/**
 * Only model ordering and full normalized content equality are asserted. A
 * blocked observation can be compared; this result never qualifies native
 * identity, preflight eligibility, a writer, readback or restore permission.
 */
export function assertTemplateNativeFreshRead(
  input: TemplateNativeOwner,
  expectedLease: TemplateNativeReadLease,
  freshLease: TemplateNativeReadLease,
): TemplateNativeFreshReadObservation {
  const { owner, record } = ownerRecord(input);
  live(record);
  const expected = leaseRecord(owner, record, expectedLease);
  const fresh = leaseRecord(owner, record, freshLease);
  const observation = requireTemplateNativeReadLease(owner, freshLease);
  if (fresh.readSequence <= expected.readSequence) return fail('FRESH_READ_REQUIRED');
  if (expected.observation.computedContentKey !== observation.computedContentKey)
    return fail('CONTENT_CHANGED');
  return Object.freeze({
    kind: 'template-native-fresh-read-observation',
    usage: 'observation-only',
    ...templateNativeStateScope,
    expectedReadSequence: expected.readSequence,
    freshReadSequence: fresh.readSequence,
    computedContentKey: observation.computedContentKey,
    observation,
  });
}

export function inspectTemplateNativeOwner(
  input: TemplateNativeOwner,
): TemplateNativeOwnerInspection {
  const { record } = ownerRecord(input);
  return Object.freeze({
    kind: 'template-native-owner-inspection',
    ...templateNativeStateScope,
    state: record.state,
    adapterSession: record.adapterSession,
    ownerId: record.ownerId,
    lifetimeGeneration: record.lifetimeGeneration,
    readSequence: record.readSequence,
    reason: record.reason,
    hasCurrentLease: record.currentLease !== undefined,
    hasInFlightRead: record.currentAttempt !== undefined,
    cleanupState: record.cleanupState,
  });
}

/** Invalidates current and historical baseline leases before any abort listener. */
export function cancelTemplateNativeRead(input: TemplateNativeOwner): void {
  const { record } = ownerRecord(input);
  live(record);
  const previous = record.currentAttempt;
  record.authorizationEpoch += 1;
  record.currentAttempt = undefined;
  record.currentLease = undefined;
  record.state = 'blocked';
  record.reason = 'READ_CANCELLED';
  previous?.controller.abort();
}

export function invalidateTemplateNativeOwner(
  input: TemplateNativeOwner,
  reason: 'OWNER_INVALIDATED' | 'DOCUMENT_IDENTITY_DRIFT' = 'OWNER_INVALIDATED',
): void {
  const { record } = ownerRecord(input);
  if (reason !== 'OWNER_INVALIDATED' && reason !== 'DOCUMENT_IDENTITY_DRIFT')
    return fail('INVALID_ARGUMENT');
  invalidate(record, reason);
}

/** Synchronous terminal invalidation precedes best-effort, one-time cleanup. */
export function disposeTemplateNativeOwner(input: TemplateNativeOwner): Promise<void> {
  const { owner, record } = ownerRecord(input);
  if (record.cleanupPromise) return record.cleanupPromise;
  let complete!: () => void;
  const completion = new Promise<void>((resolve) => {
    complete = resolve;
  });
  record.cleanupPromise = completion;
  const previous = record.currentAttempt;
  record.state = 'disposed';
  record.reason = 'OWNER_DISPOSED';
  record.lifetimeGeneration += 1;
  record.authorizationEpoch += 1;
  record.currentAttempt = undefined;
  record.currentLease = undefined;
  record.cleanupState = 'pending';
  const generation = record.lifetimeGeneration;
  previous?.controller.abort();
  // Cleanup only updates terminal diagnostics. A failed release cannot reopen it.
  void (async () => {
    let result: 'completed' | 'failed' = 'completed';
    try {
      if (record.cleanup) {
        const release: void | Promise<void> = Reflect.apply(record.cleanup, undefined, []);
        // A synchronous cleanup reentry may return this very completion promise.
        if (release === completion) result = 'failed';
        else await release;
      }
    } catch {
      result = 'failed';
    }
    if (
      owners.get(owner) === record &&
      record.state === 'disposed' &&
      record.lifetimeGeneration === generation
    )
      record.cleanupState = result;
    complete();
  })();
  return completion;
}
