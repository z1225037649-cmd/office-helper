import { HelperError } from '../../core/errors';
import type {
  WordTemplateBodyObservation,
  WordTemplateDiagnosticCapture,
  WordTemplateReadPair,
} from '../../dev/word-template-diagnostic';
import { WordTemplateBodyAnchor } from './template-body-anchor';
import {
  collectWordTemplateRead,
  type WordTemplateCollectorOptions,
  type WordTemplateCollectorResult,
  type WordTemplateProofDigests,
  type WordTemplateProofGroup,
} from './template-native-collector';
import type { DocumentTemplateReadView } from '../../features/document-styles/template-native-contract';

type Collect = typeof collectWordTemplateRead;

function rejected(
  code: 'cancelled' | 'invalidated' | 'native-read-failed',
): WordTemplateCollectorResult {
  return Object.freeze({
    ok: false,
    failure: Object.freeze({ code, stage: 'publish' }),
    nativeVerified: false,
    writePermission: false,
    restorePermission: false,
  });
}

/**
 * A separate DEV read lifetime. Only explicitly paired reads retain a body range.
 * A URL comparison is only a drift guard. Equal URLs never prove native identity.
 */
export class WordTemplateDiagnosticSession {
  private readonly ownerId = crypto.randomUUID();
  private generation = 0;
  private readSequence = 0;
  private disposed = false;
  private inFlight: AbortController | undefined;
  private previousBinding: string | undefined;
  private anchor?: WordTemplateBodyAnchor;
  private readonly baselineDigests = new WeakMap<
    WordTemplateBodyAnchor,
    WordTemplateProofDigests
  >();

  constructor(
    private readonly adapterSession: string,
    private readonly readBinding: () => string,
    private readonly collect: Collect = collectWordTemplateRead,
  ) {}

  async capture(
    signal?: AbortSignal,
    pair?: WordTemplateReadPair,
  ): Promise<WordTemplateDiagnosticCapture> {
    if (this.disposed) throw new HelperError('UNAVAILABLE', '本次只读采集会话已结束。');
    if (this.inFlight)
      throw new HelperError('UNAVAILABLE', '前一次原生只读请求尚未结束，请等待后再采集。');
    if (this.readSequence === Number.MAX_SAFE_INTEGER)
      throw new HelperError('UNAVAILABLE', '只读采集序号已用尽，请重新打开助手。');
    const startedAt = new Date().toISOString();
    const controller = new AbortController();
    this.inFlight = controller;
    let invalidated = false;
    let baseline: string | undefined;
    let anchor: WordTemplateBodyAnchor | undefined;
    let bodyRange: WordTemplateBodyObservation | undefined;
    const digests = new WeakMap<DocumentTemplateReadView, WordTemplateProofDigests>();
    let changedGroups: readonly WordTemplateProofGroup[] | undefined;
    const cancel = () => controller.abort();
    const current = () => {
      if (
        invalidated ||
        this.disposed ||
        this.inFlight !== controller ||
        (anchor && !anchor.active)
      )
        return false;
      try {
        if (this.readBinding() === baseline) return true;
      } catch {
        // Never publish native messages, document URLs or stacks.
      }
      invalidated = true;
      this.generation++;
      this.anchor?.retire();
      return false;
    };
    let result: WordTemplateCollectorResult;
    try {
      baseline = this.readBinding();
      if (typeof baseline !== 'string' || !baseline) {
        this.anchor?.retire();
        throw new Error();
      }
      if (this.previousBinding !== undefined && this.previousBinding !== baseline) {
        this.generation++;
        this.anchor?.retire();
      }
      this.previousBinding = baseline;
      if (signal?.aborted) cancel();
      signal?.addEventListener('abort', cancel, { once: true });
      if (controller.signal.aborted) result = rejected('cancelled');
      else {
        if (pair) {
          if (pair.lifetime.aborted || (pair.phase !== 'baseline' && pair.phase !== 'fresh')) {
            invalidated = true;
            throw new Error('Expired pair');
          }
          if (pair.phase === 'baseline') {
            this.anchor?.retire();
            this.anchor = new WordTemplateBodyAnchor(pair.lifetime, this.generation);
          }
          if (
            !this.anchor?.active ||
            this.anchor.lifetime !== pair.lifetime ||
            this.anchor.generation !== this.generation
          ) {
            bodyRange = 'expired';
            invalidated = true;
            throw new Error('Expired pair');
          }
          anchor = this.anchor;
        }
        const options: WordTemplateCollectorOptions = {
          adapterSession: this.adapterSession,
          ownerId: this.ownerId,
          lifetimeGeneration: this.generation,
          readSequence: ++this.readSequence,
          diagnosticName: 'DEV Word template read',
          signal: controller.signal,
          isCurrent: current,
        };
        result =
          anchor && pair
            ? await this.collect(
                options,
                anchor.port(pair.phase, () => !controller.signal.aborted && current()),
                digests,
              )
            : await this.collect(options);
        // Check the outer await as well as the collector's internal awaits.
        if (controller.signal.aborted) result = rejected('cancelled');
        else if (!current() || (anchor && result.ok && anchor.status !== 'equal-before-and-after'))
          result = rejected('invalidated');
      }
    } catch {
      const stillCurrent = baseline === undefined ? true : current();
      if (baseline === undefined) this.anchor?.retire();
      result = rejected(
        controller.signal.aborted
          ? 'cancelled'
          : !stillCurrent || invalidated || this.disposed
            ? 'invalidated'
            : 'native-read-failed',
      );
    } finally {
      signal?.removeEventListener('abort', cancel);
      if (this.inFlight === controller) this.inFlight = undefined;
    }
    if (anchor) {
      bodyRange = anchor.status;
      if (!result.ok) anchor.retire();
      else {
        const values = digests.get(result.read);
        const baseline = this.baselineDigests.get(anchor);
        if (values && pair?.phase === 'baseline') this.baselineDigests.set(anchor, values);
        else if (values && baseline)
          changedGroups = Object.freeze(
            (Object.keys(baseline) as WordTemplateProofGroup[]).filter(
              (key) => values[key] !== baseline[key],
            ),
          );
      }
    }
    return Object.freeze({
      kind: 'word-template-read-diagnostic',
      usage: 'observation-only',
      startedAt,
      completedAt: new Date().toISOString(),
      scope: 'main-document-body',
      atomicSnapshotVerified: false,
      nativeIdentityVerified: false,
      sameUrlReplacementDetection: false,
      ...(pair ? { bodyRange: bodyRange ?? 'expired' } : {}),
      ...(changedGroups ? { changedGroups } : {}),
      nativeVerified: false,
      writePermission: false,
      restorePermission: false,
      result,
    });
  }

  dispose(): void {
    if (this.disposed) return;
    this.disposed = true;
    this.generation++;
    this.inFlight?.abort();
    this.anchor?.retire();
  }
}
