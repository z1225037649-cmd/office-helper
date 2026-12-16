import type {
  ActionPlan,
  FeatureParameters,
  HostAdapter,
  PreparedTask,
  SelectionReadOptions,
  SelectionSnapshot,
  TaskResult,
} from '../core/contracts';

export const BID_BOUNDARY_FEATURE = 'document.bidChecklist';
export type BidBoundaryStage =
  'form-entry' | 'prepare' | 'execute-preflight' | 'before' | 'afterCancel' | 'afterResult';
export type BidBoundaryBusinessStage =
  | 'prepare-input'
  | 'prepared'
  | 'pending-cancelled'
  | 'form-submit'
  | 'form-cancel'
  | 'return-edit'
  | 'form-state'
  | 'execute-preflight'
  | 'executed';
declare const bidBoundaryTokenBrand: unique symbol;
/** Opaque run identity; callers retain it before awaiting any observed work. */
export type BidBoundaryToken = { readonly [bidBoundaryTokenBrand]: true };
export interface BidBoundaryBusinessPayload {
  stage: BidBoundaryBusinessStage;
  /** Required to record; never inspected, cloned, or exported. */
  sessionToken?: BidBoundaryToken;
  parameters?: FeatureParameters;
  preparedTask?: PreparedTask;
  plan?: Extract<ActionPlan, { type: 'report' }>;
  taskId?: string;
  pendingBefore?: boolean;
  pendingAfter?: boolean;
  checkpoint?: 'mounted' | 'materials-imported';
  reason?: 'cancel' | 'return-edit' | 'defer';
  result?: TaskResult;
  historyCount?: number;
  canUndo?: boolean;
  /** Only the exact returned reference can prove a link; this object is never exported. */
  readSnapshot?: SelectionSnapshot;
}
type BoundaryValue = string | number | boolean | null | BoundaryValue[] | BoundaryRecord;
export interface BoundaryRecord {
  [key: string]: BoundaryValue;
}
export type BidBoundaryObserver = (native: BoundaryRecord) => void;

interface BoundaryEvent {
  order: number;
  stage: BidBoundaryStage;
  source: 'business-input' | 'independent-read';
  capturedAt: string;
  snapshot: SelectionSnapshot;
  native: BoundaryRecord | null;
  textEvidence: {
    path: string;
    escapedJson: string;
    utf16Length: number;
    utf16CodeUnits: number[];
  }[];
}
interface BusinessEvent extends Omit<BidBoundaryBusinessPayload, 'readSnapshot' | 'sessionToken'> {
  order: number;
  source: 'business-state';
  capturedAt: string;
  documentName: string;
  readEventOrder: number | null;
  textEvidence: BoundaryEvent['textEvidence'];
}
interface Session {
  run: string;
  documentName: string;
  enabled: boolean;
  status: string;
  stage: BidBoundaryStage | null;
  events: BoundaryEvent[];
  businessEvents: BusinessEvent[];
  businessStatus: string;
  businessIncomplete: boolean;
  businessUsage: BusinessUsage;
}
interface BusinessUsage {
  utf16CodeUnits: number;
  dataNodes: number;
}
interface BusinessBudget extends BusinessUsage {
  maxUtf16CodeUnits: number;
  maxDataNodes: number;
}
interface ReadContext {
  native: BoundaryRecord | null;
}
export interface BidBoundaryView {
  enabled: boolean;
  run: string;
  documentName: string;
  status: string;
  stage: BidBoundaryStage | null;
  eventCount: number;
  businessEventCount: number;
  businessStatus: string;
  sessionId: string;
  documentUrl: string;
  json: string;
}

const sessions = new WeakMap<HostAdapter, Session>();
const reads = new WeakMap<SelectionReadOptions, ReadContext>();
const businessTokens = new WeakMap<BidBoundaryToken, { host: HostAdapter; session: Session }>();
const readProofs = new WeakMap<
  SelectionSnapshot,
  { session: Session; readEventOrder: number | null }
>();
const listeners = new WeakMap<HostAdapter, Set<() => void>>();
const EVENT_LIMIT = 32;
const BUSINESS_UTF16_LIMIT = 1_000_000;
const BUSINESS_NODE_LIMIT = 20_000;
const BUSINESS_DEPTH_LIMIT = 128;
const BUSINESS_BUDGET_EXCEEDED = Symbol('business observation budget exceeded');
const BUSINESS_STAGES: readonly BidBoundaryBusinessStage[] = [
  'prepare-input',
  'prepared',
  'pending-cancelled',
  'form-submit',
  'form-cancel',
  'return-edit',
  'form-state',
  'execute-preflight',
  'executed',
];
const BUSINESS_FIELDS = [
  'parameters',
  'preparedTask',
  'plan',
  'taskId',
  'pendingBefore',
  'pendingAfter',
  'checkpoint',
  'reason',
  'result',
  'historyCount',
  'canUndo',
] as const;

export function isBidBoundaryHost(host: HostAdapter): boolean {
  return (
    import.meta.env.DEV &&
    host.info.kind === 'text' &&
    (host.info.id === 'office' || host.info.id === 'wps')
  );
}

function notify(host: HostAdapter): void {
  for (const listener of listeners.get(host) ?? []) {
    try {
      listener();
    } catch {
      // Diagnostics must never change a business read's result.
    }
  }
}

export function subscribeBidBoundary(host: HostAdapter, listener: () => void): () => void {
  if (!isBidBoundaryHost(host)) return () => {};
  const set = listeners.get(host) ?? new Set();
  set.add(listener);
  listeners.set(host, set);
  return () => {
    set.delete(listener);
  };
}

export function startBidBoundary(
  host: HostAdapter,
  run: string,
  documentName: string,
  displayedDocumentName: string | undefined,
): boolean {
  if (
    !isBidBoundaryHost(host) ||
    !/^[a-z\d][a-z\d._-]{0,79}$/iu.test(run) ||
    !documentName.trim() ||
    documentName !== displayedDocumentName
  )
    return false;
  sessions.set(host, {
    run,
    documentName,
    enabled: true,
    status: '已启用；等待本 run 的手动采集或 BID 业务读取。',
    stage: null,
    events: [],
    businessEvents: [],
    businessStatus: '已启用；等待本 run 的实际 BID 业务缓存值。',
    businessIncomplete: false,
    businessUsage: { utf16CodeUnits: 0, dataNodes: 0 },
  });
  notify(host);
  return true;
}

export function stopBidBoundary(host: HostAdapter): void {
  const session = sessions.get(host);
  if (!session) return;
  session.enabled = false;
  session.status = '已停止；保留本 run 已采集事件供导出。';
  notify(host);
}

export function getBidBoundaryView(host: HostAdapter): BidBoundaryView {
  const session = isBidBoundaryHost(host) ? sessions.get(host) : undefined;
  const last = session?.events.at(-1);
  const native = last?.native;
  return {
    enabled: session?.enabled ?? false,
    run: session?.run ?? '',
    documentName: session?.documentName ?? '',
    status: session?.status ?? '默认关闭；尚未采集任何 BID 边界事件。',
    stage: session?.stage ?? null,
    eventCount: session?.events.length ?? 0,
    businessEventCount: session?.businessEvents.length ?? 0,
    businessStatus: session?.businessStatus ?? '默认关闭；尚未采集任何 BID 业务缓存状态。',
    sessionId: typeof native?.sessionId === 'string' ? native.sessionId : '',
    documentUrl:
      typeof native?.documentUrl === 'string'
        ? native.documentUrl
        : typeof native?.documentFullName === 'string'
          ? native.documentFullName
          : '',
    json: session
      ? JSON.stringify(
          {
            schema: 'bid-boundary-v2',
            run: session.run,
            documentName: session.documentName,
            host: host.info.id,
            events: session.events,
            businessEvents: session.businessEvents,
            businessStatus: session.businessStatus,
            businessIncomplete: session.businessIncomplete,
            businessLimits: {
              events: EVENT_LIMIT,
              utf16CodeUnits: BUSINESS_UTF16_LIMIT,
              dataNodes: BUSINESS_NODE_LIMIT,
              depth: BUSINESS_DEPTH_LIMIT,
            },
            businessUsage: session.businessUsage,
          },
          null,
          2,
        )
      : '',
  };
}

/** The unique options object binds a native observation to this actual read only. */
export function bidBoundaryObserver(
  options: SelectionReadOptions | undefined,
): BidBoundaryObserver | undefined {
  if (!import.meta.env.DEV || !options) return;
  const context = reads.get(options);
  if (!context) return;
  return (native) => {
    try {
      // Native adapters supply only primitives and arrays, never host proxies.
      context.native = JSON.parse(JSON.stringify(native)) as BoundaryRecord;
    } catch {
      context.native = null;
    }
  };
}

function textEvidence(value: unknown, allStrings = false): BoundaryEvent['textEvidence'] {
  const result: BoundaryEvent['textEvidence'] = [];
  function visit(item: unknown, path: string) {
    if (!item || typeof item !== 'object') return;
    for (const [key, child] of Object.entries(item)) {
      const next = `${path}.${key}`;
      if ((allStrings || key === 'text') && typeof child === 'string')
        result.push({
          path: next,
          escapedJson: JSON.stringify(child),
          utf16Length: child.length,
          utf16CodeUnits: Array.from({ length: child.length }, (_, index) =>
            child.charCodeAt(index),
          ),
        });
      else visit(child, next);
    }
  }
  visit(value, '$');
  return result;
}

/** Clone cached data without invoking accessors, toJSON, or non-data objects. */
function cloneBusinessValue(
  value: unknown,
  budget: BusinessBudget,
  ancestors = new Set<object>(),
): BoundaryValue | undefined {
  if (value === undefined) return undefined;
  budget.dataNodes += 1;
  if (budget.dataNodes > budget.maxDataNodes) throw BUSINESS_BUDGET_EXCEEDED;
  if (typeof value === 'string') {
    budget.utf16CodeUnits += value.length;
    if (budget.utf16CodeUnits > budget.maxUtf16CodeUnits) throw BUSINESS_BUDGET_EXCEEDED;
    return value;
  }
  if (value === null || typeof value === 'boolean') return value;
  if (typeof value === 'number' && Number.isFinite(value)) return value;
  if (typeof value !== 'object' || value === null || ancestors.has(value)) throw new TypeError();
  if (ancestors.size >= BUSINESS_DEPTH_LIMIT) throw BUSINESS_BUDGET_EXCEEDED;
  const array = Array.isArray(value);
  const prototype = Object.getPrototypeOf(value);
  if (!array && prototype !== Object.prototype && prototype !== null) throw new TypeError();
  const keys = Reflect.ownKeys(value);
  if (keys.length > budget.maxDataNodes - budget.dataNodes + 1) throw BUSINESS_BUDGET_EXCEEDED;
  ancestors.add(value);
  try {
    if (array) {
      const result: BoundaryValue[] = [];
      const length = Object.getOwnPropertyDescriptor(value, 'length')?.value as number;
      if (!Number.isSafeInteger(length) || length < 0) throw new TypeError();
      if (length > budget.maxDataNodes - budget.dataNodes) throw BUSINESS_BUDGET_EXCEEDED;
      for (let index = 0; index < length; index += 1) {
        const descriptor = Object.getOwnPropertyDescriptor(value, String(index));
        if (descriptor && !('value' in descriptor)) throw new TypeError();
        // Array holes and undefined become actual null values in the exported data.
        result.push(cloneBusinessValue(descriptor?.value ?? null, budget, ancestors) ?? null);
      }
      return result;
    }
    const result: BoundaryRecord = Object.create(null) as BoundaryRecord;
    for (const key of keys) {
      if (typeof key !== 'string') continue;
      const descriptor = Object.getOwnPropertyDescriptor(value, key);
      if (!descriptor?.enumerable) continue;
      if (!('value' in descriptor)) throw new TypeError();
      // Only keys present in the exported JSON contribute to its UTF-16 usage.
      if (descriptor.value === undefined) continue;
      budget.utf16CodeUnits += key.length;
      if (budget.utf16CodeUnits > budget.maxUtf16CodeUnits) throw BUSINESS_BUDGET_EXCEEDED;
      const cloned = cloneBusinessValue(descriptor.value, budget, ancestors);
      if (cloned !== undefined) result[key] = cloned;
    }
    return result;
  } finally {
    ancestors.delete(value);
  }
}

/** Captures eligibility now, so async work cannot acquire a later run's identity. */
export function captureBidBoundaryToken(
  host: HostAdapter,
  featureId: string,
): BidBoundaryToken | undefined {
  if (!import.meta.env.DEV || featureId !== BID_BOUNDARY_FEATURE) return;
  try {
    const session = sessions.get(host);
    if (
      !session?.enabled ||
      !isBidBoundaryHost(host) ||
      sessions.get(host) !== session ||
      !session.enabled
    )
      return;
    const token = Object.freeze({}) as BidBoundaryToken;
    businessTokens.set(token, { host, session });
    return token;
  } catch {
    // Even eligibility checks must not change the business call.
    return;
  }
}

/** Observes this actual call's cached BID values; never reads or changes the host. */
export function recordBidBoundaryBusiness(
  host: HostAdapter,
  featureId: string,
  documentName: string,
  payload: BidBoundaryBusinessPayload,
): void {
  if (!import.meta.env.DEV || featureId !== BID_BOUNDARY_FEATURE) return;
  let session: Session | undefined;
  try {
    session = sessions.get(host);
    if (
      !session?.enabled ||
      documentName !== session.documentName ||
      session.businessEvents.length >= EVENT_LIMIT ||
      !isBidBoundaryHost(host) ||
      !payload ||
      typeof payload !== 'object' ||
      Array.isArray(payload)
    )
      return;
    const field = (key: keyof BidBoundaryBusinessPayload): unknown => {
      const descriptor = Object.getOwnPropertyDescriptor(payload, key);
      if (descriptor && !('value' in descriptor)) throw new TypeError();
      return descriptor?.value;
    };
    const token = field('sessionToken') as BidBoundaryToken | undefined;
    const identity = token && businessTokens.get(token);
    if (!identity || identity.host !== host || identity.session !== session) return;
    const stage = field('stage');
    if (!BUSINESS_STAGES.includes(stage as BidBoundaryBusinessStage)) return;
    const readSnapshot = field('readSnapshot') as SelectionSnapshot | undefined;
    const proof = readSnapshot && readProofs.get(readSnapshot);
    if (proof && proof.session !== session) return;
    const values: BoundaryRecord = Object.create(null) as BoundaryRecord;
    const budget: BusinessBudget = {
      utf16CodeUnits: 'stage'.length,
      dataNodes: 0,
      maxUtf16CodeUnits: BUSINESS_UTF16_LIMIT - session.businessUsage.utf16CodeUnits,
      maxDataNodes: BUSINESS_NODE_LIMIT - session.businessUsage.dataNodes,
    };
    values.stage = cloneBusinessValue(stage, budget) as BidBoundaryBusinessStage;
    for (const key of BUSINESS_FIELDS) {
      const cloned = cloneBusinessValue(field(key), budget);
      if (cloned !== undefined) {
        budget.utf16CodeUnits += key.length;
        if (budget.utf16CodeUnits > budget.maxUtf16CodeUnits) throw BUSINESS_BUDGET_EXCEEDED;
        values[key] = cloned;
      }
    }
    if (
      (values.taskId !== undefined && typeof values.taskId !== 'string') ||
      (values.checkpoint !== undefined &&
        !['mounted', 'materials-imported'].includes(values.checkpoint as string)) ||
      (values.reason !== undefined &&
        !['cancel', 'return-edit', 'defer'].includes(values.reason as string)) ||
      (values.historyCount !== undefined &&
        (!Number.isSafeInteger(values.historyCount) || (values.historyCount as number) < 0)) ||
      ['pendingBefore', 'pendingAfter', 'canUndo'].some(
        (key) => values[key] !== undefined && typeof values[key] !== 'boolean',
      ) ||
      (values.plan !== undefined &&
        (!values.plan ||
          typeof values.plan !== 'object' ||
          Array.isArray(values.plan) ||
          values.plan.type !== 'report'))
    )
      return;
    if (
      sessions.get(host) !== session ||
      !session.enabled ||
      session.businessEvents.length >= EVENT_LIMIT
    )
      return;
    if (
      session.businessUsage.utf16CodeUnits + budget.utf16CodeUnits > BUSINESS_UTF16_LIMIT ||
      session.businessUsage.dataNodes + budget.dataNodes > BUSINESS_NODE_LIMIT
    )
      throw BUSINESS_BUDGET_EXCEEDED;
    const event: BusinessEvent = {
      ...(values as unknown as Omit<BidBoundaryBusinessPayload, 'readSnapshot' | 'sessionToken'>),
      order: session.businessEvents.length,
      source: 'business-state',
      capturedAt: new Date().toISOString(),
      documentName,
      readEventOrder: proof?.session === session ? proof.readEventOrder : null,
      textEvidence: textEvidence(values, true),
    };
    // Data/proxy inspection may reenter diagnostics. Never append into an old run.
    if (
      !isBidBoundaryHost(host) ||
      sessions.get(host) !== session ||
      !session.enabled ||
      session.businessEvents.length >= EVENT_LIMIT
    )
      return;
    if (
      session.businessUsage.utf16CodeUnits + budget.utf16CodeUnits > BUSINESS_UTF16_LIMIT ||
      session.businessUsage.dataNodes + budget.dataNodes > BUSINESS_NODE_LIMIT
    )
      throw BUSINESS_BUDGET_EXCEEDED;
    event.order = session.businessEvents.length;
    session.businessEvents.push(event);
    session.businessUsage.utf16CodeUnits += budget.utf16CodeUnits;
    session.businessUsage.dataNodes += budget.dataNodes;
    if (session.businessEvents.length >= EVENT_LIMIT) {
      session.businessIncomplete = true;
      session.businessStatus =
        '本 run 已达到 32 个业务事件上限；后续观察不再采集，不能据此判定完整验收。';
    } else
      session.businessStatus = session.businessIncomplete
        ? '本 run 已有业务观察受限，不能据此判定完整验收。'
        : '已记录本 run 的实际 BID 业务缓存值；尚未判定验收结论。';
    notify(host);
  } catch (error) {
    if (
      error === BUSINESS_BUDGET_EXCEEDED &&
      session &&
      sessions.get(host) === session &&
      session.enabled
    ) {
      session.businessIncomplete = true;
      session.businessStatus =
        '本 run 业务观察超过 UTF16、节点或深度预算；本次观察被丢弃，不能据此判定完整验收。';
      notify(host);
    }
    // Observation and serialization failures cannot change the caller's business behavior.
  }
}

/** Wraps exactly one existing read; disabled and non-BID paths pass options through. */
export async function readBidBoundarySelection(
  host: HostAdapter,
  featureId: string,
  stage: BidBoundaryStage,
  options: SelectionReadOptions | undefined,
): Promise<SelectionSnapshot> {
  if (!import.meta.env.DEV) return host.readSelection(options);
  let session: Session | undefined;
  let captureOptions: SelectionReadOptions | undefined;
  let context: ReadContext | undefined;
  try {
    const active = isBidBoundaryHost(host) ? sessions.get(host) : undefined;
    if (
      featureId === BID_BOUNDARY_FEATURE &&
      options?.includeDocumentTextParagraphs &&
      !options.includeDocumentParagraphs &&
      active?.enabled &&
      active.events.length < EVENT_LIMIT
    ) {
      session = active;
      captureOptions = { ...options };
      context = { native: null };
      reads.set(captureOptions, context);
    }
  } catch {
    // Even diagnostic setup failures leave the original business read intact.
  }
  let snapshot: SelectionSnapshot;
  try {
    snapshot = await host.readSelection(captureOptions ?? options);
  } catch (error) {
    if (session && sessions.get(host) === session && session.enabled) {
      session.stage = stage;
      session.status = '本次宿主读取失败；未记录内容或错误原文。';
      notify(host);
    }
    throw error;
  } finally {
    if (captureOptions) reads.delete(captureOptions);
  }
  try {
    if (!session || !context || sessions.get(host) !== session || !session.enabled) return snapshot;
    session.stage = stage;
    if (snapshot.documentName !== session.documentName) {
      session.status = '精确文档名不匹配；本次读取未记录。';
    } else if (!context.native) {
      session.status = '同次原生边界未完整提供；本次读取未记录。';
    } else if (session.events.length >= EVENT_LIMIT) {
      session.status = '已达到 32 个事件上限；请导出后开启新 run。';
    } else {
      const cloned = JSON.parse(JSON.stringify(snapshot)) as SelectionSnapshot;
      const event: BoundaryEvent = {
        order: session.events.length,
        stage,
        source: ['before', 'afterCancel', 'afterResult'].includes(stage)
          ? 'independent-read'
          : 'business-input',
        capturedAt: new Date().toISOString(),
        snapshot: cloned,
        native: context.native,
        textEvidence: textEvidence({ snapshot: cloned, native: context.native }),
      };
      if (sessions.get(host) !== session || !session.enabled) return snapshot;
      session.events.push(event);
      // A reused reference cannot distinguish its earlier reads. Keep that ambiguity explicit.
      readProofs.set(snapshot, {
        session,
        readEventOrder: readProofs.has(snapshot) ? null : event.order,
      });
      session.status = '已记录同次完整产品快照和原生边界；尚未判定验收结论。';
    }
    notify(host);
  } catch {
    // Cloning, serialization, and listener failures must not affect the product.
  }
  return snapshot;
}

export function captureBidBoundarySupplement(
  host: HostAdapter,
  stage: 'before' | 'afterCancel' | 'afterResult',
): Promise<SelectionSnapshot> {
  if (!isBidBoundaryHost(host) || !sessions.get(host)?.enabled)
    return Promise.reject(new Error('BID boundary capture is disabled.'));
  return readBidBoundarySelection(host, BID_BOUNDARY_FEATURE, stage, {
    includeDocumentTextParagraphs: true,
  });
}
