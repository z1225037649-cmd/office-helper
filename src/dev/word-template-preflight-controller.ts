import type { HostAdapter } from '../core/contracts';
import { genericReportRequestProfile } from '../features/document-template/generic-profile';
import {
  parseDocumentTemplateReadView,
  type DocumentTemplateReadView,
} from '../features/document-styles/template-native-contract';
import {
  inspectDocumentTemplatePreflight,
  type DocumentTemplatePreflightBindings,
  type DocumentTemplatePreflightReport,
  type TemplatePreflightBinding,
  type TemplatePreflightLocation,
} from '../features/document-styles/template-preflight';
import { parseDocumentTemplateSpec } from '../features/document-styles/template-spec';
import {
  isWordTemplateDiagnosticHost,
  type WordTemplateDiagnosticCapture,
  type WordTemplateDiagnosticHost,
} from './word-template-diagnostic';

export interface WordTemplatePreflightView {
  readonly busy: boolean;
  readonly operation?: 'baseline' | 'fresh';
  readonly cancelled: boolean;
  readonly baseline?: WordTemplateDiagnosticCapture;
  readonly fresh?: WordTemplateDiagnosticCapture;
  /** Latest completed, accepted capture, including an ordinary collector failure. */
  readonly capture?: WordTemplateDiagnosticCapture;
  readonly choices: Readonly<Record<string, TemplatePreflightBinding>>;
  readonly roles: Readonly<Record<'paragraph' | 'section', readonly string[]>>;
  readonly report?: DocumentTemplatePreflightReport;
  readonly error: string;
  readonly nativeVerified: false;
  readonly writePermission: false;
  readonly restorePermission: false;
}

function freezeData<T>(value: T): T {
  if (value && typeof value === 'object') {
    for (const item of Object.values(value)) freezeData(item);
    Object.freeze(value);
  }
  return value;
}

// This is the existing public-source project choice, never a user/unit approval.
// Capture a detached specification once; mutable exported profile data cannot
// change a controller's roles or target values after its baseline was read.
const specification = freezeData(
  parseDocumentTemplateSpec(genericReportRequestProfile.specification),
);
const referenceSha256 = genericReportRequestProfile.referenceSha256;
const roles = freezeData({
  paragraph: [
    ...new Set(
      specification.rules.filter((rule) => rule.kind === 'paragraph').map((rule) => rule.role),
    ),
  ],
  section: [
    ...new Set(
      specification.rules.filter((rule) => rule.kind === 'section').map((rule) => rule.role),
    ),
  ],
});

export function emptyWordTemplatePreflightView(): WordTemplatePreflightView {
  return Object.freeze({
    busy: false,
    cancelled: false,
    choices: Object.freeze({}),
    roles,
    error: '',
    nativeVerified: false,
    writePermission: false,
    restorePermission: false,
  });
}

export function wordTemplatePreflightLocationKey(location: TemplatePreflightLocation): string {
  return JSON.stringify([location.kind, location.index, location.id]);
}

/** Snapshot only accepted diagnostic data; never upgrade any returned permission. */
function snapshotCapture(input: WordTemplateDiagnosticCapture): WordTemplateDiagnosticCapture {
  const capture = structuredClone(input);
  if (
    capture.kind !== 'word-template-read-diagnostic' ||
    capture.usage !== 'observation-only' ||
    capture.scope !== 'main-document-body' ||
    capture.atomicSnapshotVerified !== false ||
    capture.nativeIdentityVerified !== false ||
    capture.sameUrlReplacementDetection !== false ||
    (capture.bodyRange !== 'equal-before-and-after' &&
      (capture.result.ok ||
        (capture.bodyRange !== undefined &&
          !['different-before', 'different-after', 'expired', 'incomplete'].includes(
            capture.bodyRange,
          )))) ||
    capture.nativeVerified !== false ||
    capture.writePermission !== false ||
    capture.restorePermission !== false ||
    capture.result.nativeVerified !== false ||
    capture.result.writePermission !== false ||
    capture.result.restorePermission !== false ||
    typeof capture.result.ok !== 'boolean'
  )
    throw new TypeError('Unexpected template diagnostic scope.');
  if (capture.result.ok) parseDocumentTemplateReadView(capture.result.read);
  return freezeData(capture);
}

function readDriftMessage({ result }: WordTemplateDiagnosticCapture): string | undefined {
  if (result.ok || result.failure.code !== 'invalidated') return;
  if (result.failure.stage === 'revisions')
    return '采集前后的修订状态不一致。请保持修订设置不变，重新采集基线。';
  if (result.failure.stage === 'body-ooxml')
    return '采集前后读取的正文或格式不一致。请暂停编辑，重新采集基线。';
}

/** Encode detached finite data without JSON.stringify's -0 to 0 conversion. */
function encodeEvidence(value: unknown): string {
  if (typeof value === 'number' && Number.isFinite(value))
    return Object.is(value, -0) ? '-0' : String(value);
  if (value === null || typeof value === 'string' || typeof value === 'boolean')
    return JSON.stringify(value);
  if (Array.isArray(value)) return `[${value.map(encodeEvidence).join(',')}]`;
  if (value && typeof value === 'object')
    return `{${Object.entries(value)
      .map(([key, item]) => `${JSON.stringify(key)}:${encodeEvidence(item)}`)
      .join(',')}}`;
  throw new TypeError('Expected finite detached preflight evidence.');
}

interface Request {
  readonly generation: number;
  readonly host: WordTemplateDiagnosticHost;
  readonly controller: AbortController;
}

/**
 * DEV read/compare coordinator only. It receives no native writer, XML transform,
 * receipt or undo API. Two captures occur only through explicit method calls.
 * Detached returned observations go to the existing ordinary-data preflight;
 * no source/identity/origin/carrier labels are synthesized or upgraded here.
 */
export class WordTemplatePreflightController {
  private host: HostAdapter;
  private view = emptyWordTemplatePreflightView();
  private generation = 0;
  private disposed = false;
  private request?: Request;
  private baselineLifetime?: AbortController;
  private evidenceJson?: string;
  private readonly listeners = new Set<(view: WordTemplatePreflightView) => void>();

  constructor(host: HostAdapter) {
    this.host = host;
  }

  get snapshot(): WordTemplatePreflightView {
    return this.view;
  }

  subscribe(listener: (view: WordTemplatePreflightView) => void): () => void {
    if (this.disposed) return () => {};
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  private publish(patch: Partial<WordTemplatePreflightView>): void {
    if (this.disposed) return;
    this.view = Object.freeze({ ...this.view, ...patch });
    for (const listener of [...this.listeners]) {
      try {
        listener(this.view);
      } catch {
        // A display subscriber must not change the read/compare lifetime.
      }
    }
  }

  private current(request: Request): boolean {
    return (
      !this.disposed &&
      this.request === request &&
      this.generation === request.generation &&
      this.host === request.host &&
      !request.controller.signal.aborted &&
      isWordTemplateDiagnosticHost(this.host)
    );
  }

  private start(operation: 'baseline' | 'fresh'): Request | undefined {
    if (this.disposed || this.request || !isWordTemplateDiagnosticHost(this.host)) return;
    const request: Request = {
      generation: this.generation,
      host: this.host,
      controller: new AbortController(),
    };
    this.request = request;
    this.evidenceJson = undefined;
    this.publish({
      busy: true,
      operation,
      ...(operation === 'baseline' ? { baseline: undefined, choices: Object.freeze({}) } : {}),
      cancelled: false,
      error: '',
      capture: undefined,
      fresh: undefined,
      report: undefined,
    });
    return request;
  }

  private finish(request: Request): void {
    if (this.request !== request) return;
    this.request = undefined;
    // Cancellation invalidates results immediately, but keeps this busy slot
    // until its actual read/digest settles. Native reads cannot be recalled.
    if (!this.disposed && this.host === request.host)
      this.publish({ busy: false, operation: undefined });
  }

  private releaseBaseline(): void {
    const lifetime = this.baselineLifetime;
    this.baselineLifetime = undefined;
    lifetime?.abort();
  }

  /** Changing adapters invalidates even same-name/same-URL outstanding reads. */
  setHost(host: HostAdapter): void {
    if (this.disposed || this.host === host) return;
    this.generation++;
    this.request?.controller.abort();
    this.releaseBaseline();
    this.request = undefined;
    this.host = host;
    this.evidenceJson = undefined;
    this.view = emptyWordTemplatePreflightView();
    this.publish({});
  }

  async collectBaseline(): Promise<boolean> {
    if (this.disposed || this.request || !isWordTemplateDiagnosticHost(this.host)) return false;
    this.generation++;
    this.releaseBaseline();
    const lifetime = new AbortController();
    this.baselineLifetime = lifetime;
    const request = this.start('baseline');
    if (!request) return false;
    try {
      if (!this.current(request)) return false;
      const returned = await request.host.captureWordTemplateReadDiagnostic(
        request.controller.signal,
        { phase: 'baseline', lifetime: lifetime.signal },
      );
      if (!this.current(request)) return false;
      const capture = snapshotCapture(returned);
      if (!this.current(request)) return false;
      if (!capture.result.ok) {
        this.publish({
          capture,
          error: readDriftMessage(capture) ?? '基线采集未成功，请查看只读诊断后重新采集。',
        });
        return false;
      }
      this.publish({ baseline: capture, capture });
      return true;
    } catch {
      if (this.current(request)) this.publish({ error: '模板基线只读采集未完成，请重新采集。' });
      return false;
    } finally {
      if (this.baselineLifetime === lifetime && !this.view.baseline) this.releaseBaseline();
      this.finish(request);
    }
  }

  choose(location: TemplatePreflightLocation, role: string): boolean {
    if (this.disposed || this.request || !isWordTemplateDiagnosticHost(this.host)) return false;
    const baseline = this.view.baseline?.result;
    if (!baseline?.ok) return false;
    const actual = baseline.read.locations.find(
      (item) =>
        item.kind === location.kind && item.index === location.index && item.id === location.id,
    );
    if (!actual || (role !== 'preserve' && !roles[actual.kind].includes(role))) {
      this.publish({ error: '角色或位置与本次基线不符，请逐项选择有效角色或保留原样。' });
      return false;
    }
    const identity = { kind: actual.kind, index: actual.index, id: actual.id };
    const choice: TemplatePreflightBinding = Object.freeze(
      role === 'preserve'
        ? { ...identity, disposition: 'preserve' }
        : { ...identity, disposition: 'role', role },
    );
    this.evidenceJson = undefined;
    this.publish({
      choices: Object.freeze({
        ...this.view.choices,
        [wordTemplatePreflightLocationKey(actual)]: choice,
      }),
      fresh: undefined,
      capture: this.view.baseline,
      report: undefined,
      error: '',
    });
    return true;
  }

  private bindings(read: DocumentTemplateReadView): DocumentTemplatePreflightBindings {
    if (Object.keys(this.view.choices).length !== read.locations.length)
      throw new TypeError('Every baseline location needs an explicit choice.');
    return {
      templateId: specification.id,
      templateVersion: specification.version,
      locations: read.locations.map((location) => {
        const choice = this.view.choices[wordTemplatePreflightLocationKey(location)];
        if (
          !choice ||
          choice.kind !== location.kind ||
          choice.index !== location.index ||
          choice.id !== location.id ||
          (choice.disposition === 'role' && !roles[location.kind].includes(choice.role))
        )
          throw new TypeError('Invalid location choice.');
        return choice;
      }),
    };
  }

  async preview(): Promise<boolean> {
    if (this.disposed || this.request || !isWordTemplateDiagnosticHost(this.host)) return false;
    const baseline = this.view.baseline?.result;
    const lifetime = this.baselineLifetime;
    if (!baseline?.ok || !lifetime || lifetime.signal.aborted) return false;
    let bindings: DocumentTemplatePreflightBindings;
    try {
      // Finish coverage validation before issuing the second native read.
      bindings = this.bindings(baseline.read);
    } catch {
      this.publish({ error: '请为基线中的每个段落和节明确选择角色或保留原样。' });
      return false;
    }
    const request = this.start('fresh');
    if (!request) return false;
    try {
      if (!this.current(request)) return false;
      const returned = await request.host.captureWordTemplateReadDiagnostic(
        request.controller.signal,
        { phase: 'fresh', lifetime: lifetime.signal },
      );
      if (!this.current(request)) return false;
      const capture = snapshotCapture(returned);
      if (!this.current(request)) return false;
      if (!capture.result.ok) {
        const drift = readDriftMessage(capture);
        if (capture.bodyRange || drift) {
          this.releaseBaseline();
          this.publish({
            baseline: undefined,
            choices: Object.freeze({}),
            fresh: capture,
            capture,
            error:
              drift ??
              (capture.bodyRange === 'equal-before-and-after'
                ? '复核采集未成功，请重新采集基线。'
                : '无法核对原来的正文范围，请重新采集基线。'),
          });
        } else
          this.publish({ fresh: capture, capture, error: '复核采集未成功，没有生成逐属性预览。' });
        return false;
      }
      const report = await inspectDocumentTemplatePreflight(
        specification,
        bindings,
        baseline.read,
        capture.result.read,
      );
      if (!this.current(request)) return false;
      this.evidenceJson = encodeEvidence({
        kind: 'word-template-read-only-preflight-evidence',
        schemaVersion: 1,
        usage: 'DEV-ordinary-read-data-only',
        sourceAuthority: 'public-source-project-choice-not-user-or-unit-approval',
        referenceSha256,
        specification,
        baseline: this.view.baseline,
        fresh: capture,
        bindings,
        report,
        atomicSnapshotVerified: false,
        nativeIdentityVerified: false,
        nativeVerified: false,
        writePermission: false,
        restorePermission: false,
      });
      if (!this.current(request)) return false;
      this.publish({ fresh: capture, capture, report });
      return true;
    } catch {
      if (this.current(request)) {
        this.releaseBaseline();
        this.evidenceJson = undefined;
        this.publish({
          baseline: undefined,
          choices: Object.freeze({}),
          error: '只读预检未完成，请重新采集基线并核对全部位置。',
        });
      }
      return false;
    } finally {
      this.finish(request);
    }
  }

  cancel(): void {
    if (this.disposed) return;
    this.generation++;
    this.request?.controller.abort();
    this.releaseBaseline();
    this.evidenceJson = undefined;
    this.publish({
      baseline: undefined,
      fresh: undefined,
      capture: undefined,
      choices: Object.freeze({}),
      report: undefined,
      error: '',
      cancelled: true,
    });
  }

  dispose(): void {
    if (this.disposed) return;
    this.disposed = true;
    this.generation++;
    this.request?.controller.abort();
    this.releaseBaseline();
    this.request = undefined;
    this.evidenceJson = undefined;
    this.view = emptyWordTemplatePreflightView();
    this.listeners.clear();
  }

  /** Local export only; requesting a string never reads the host or downloads. */
  exportEvidence(expectedHost: HostAdapter): string | undefined {
    if (
      this.disposed ||
      this.request ||
      this.host !== expectedHost ||
      !isWordTemplateDiagnosticHost(this.host) ||
      !this.view.report
    )
      return;
    return this.evidenceJson;
  }
}
