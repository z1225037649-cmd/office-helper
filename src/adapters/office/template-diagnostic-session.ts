import { HelperError } from '../../core/errors';
import type { WordTemplateDiagnosticCapture } from '../../dev/word-template-diagnostic';
import {
  collectWordTemplateRead,
  type WordTemplateCollectorOptions,
  type WordTemplateCollectorResult,
} from './template-native-collector';

type Collect = (options: WordTemplateCollectorOptions) => Promise<WordTemplateCollectorResult>;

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
 * A separate DEV read lifetime, with no title targets, receipts or tracked objects.
 * A URL comparison is only a drift guard. Equal URLs never prove native identity.
 */
export class WordTemplateDiagnosticSession {
  private readonly ownerId = crypto.randomUUID();
  private generation = 0;
  private readSequence = 0;
  private disposed = false;
  private inFlight: AbortController | undefined;
  private previousBinding: string | undefined;

  constructor(
    private readonly adapterSession: string,
    private readonly readBinding: () => string,
    private readonly collect: Collect = collectWordTemplateRead,
  ) {}

  async capture(signal?: AbortSignal): Promise<WordTemplateDiagnosticCapture> {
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
    const cancel = () => controller.abort();
    const current = () => {
      if (invalidated || this.disposed || this.inFlight !== controller) return false;
      try {
        if (this.readBinding() === baseline) return true;
      } catch {
        // Never publish native messages, document URLs or stacks.
      }
      invalidated = true;
      this.generation++;
      return false;
    };
    let result: WordTemplateCollectorResult;
    try {
      baseline = this.readBinding();
      if (typeof baseline !== 'string' || !baseline) throw new Error();
      if (this.previousBinding !== undefined && this.previousBinding !== baseline)
        this.generation++;
      this.previousBinding = baseline;
      if (signal?.aborted) cancel();
      signal?.addEventListener('abort', cancel, { once: true });
      if (controller.signal.aborted) result = rejected('cancelled');
      else {
        result = await this.collect({
          adapterSession: this.adapterSession,
          ownerId: this.ownerId,
          lifetimeGeneration: this.generation,
          readSequence: ++this.readSequence,
          diagnosticName: 'DEV Word template read',
          signal: controller.signal,
          isCurrent: current,
        });
        // Check the outer await as well as the collector's internal awaits.
        if (controller.signal.aborted) result = rejected('cancelled');
        else if (!current()) result = rejected('invalidated');
      }
    } catch {
      const stillCurrent = baseline === undefined ? true : current();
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
    return Object.freeze({
      kind: 'word-template-read-diagnostic',
      usage: 'observation-only',
      startedAt,
      completedAt: new Date().toISOString(),
      scope: 'main-document-body',
      atomicSnapshotVerified: false,
      nativeIdentityVerified: false,
      sameUrlReplacementDetection: false,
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
  }
}
