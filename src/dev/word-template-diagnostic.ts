import type { HostAdapter } from '../core/contracts';
import type {
  WordTemplateCollectorResult,
  WordTemplateProofGroup,
} from '../adapters/office/template-native-collector';

/** A local cancellation handle shared by one baseline and its own re-reads only. */
export interface WordTemplateReadPair {
  readonly phase: 'baseline' | 'fresh';
  readonly lifetime: AbortSignal;
}

export type WordTemplateBodyObservation =
  'equal-before-and-after' | 'different-before' | 'different-after' | 'expired' | 'incomplete';

export interface WordTemplateDiagnosticCapture {
  readonly kind: 'word-template-read-diagnostic';
  readonly usage: 'observation-only';
  readonly startedAt: string;
  readonly completedAt: string;
  readonly scope: 'main-document-body';
  readonly atomicSnapshotVerified: false;
  readonly nativeIdentityVerified: false;
  readonly sameUrlReplacementDetection: false;
  readonly bodyRange?: WordTemplateBodyObservation;
  readonly changedGroups?: readonly WordTemplateProofGroup[];
  readonly nativeVerified: false;
  readonly writePermission: false;
  readonly restorePermission: false;
  readonly result: WordTemplateCollectorResult;
}

/** Separate DEV interface; this does not add a production formatting capability. */
export interface WordTemplateDiagnosticHost extends HostAdapter {
  captureWordTemplateReadDiagnostic(
    signal?: AbortSignal,
    pair?: WordTemplateReadPair,
  ): Promise<WordTemplateDiagnosticCapture>;
}

export function isWordTemplateDiagnosticHost(
  host: HostAdapter,
): host is WordTemplateDiagnosticHost {
  return (
    import.meta.env.DEV &&
    host.info.id === 'office' &&
    host.info.kind === 'text' &&
    typeof (host as Partial<WordTemplateDiagnosticHost>).captureWordTemplateReadDiagnostic ===
      'function'
  );
}

/** Export only detached diagnostic data, keeping finite -0 as a JSON number. */
export function serializeWordTemplateDiagnostic(capture: WordTemplateDiagnosticCapture): string {
  const encode = (value: unknown): string => {
    if (typeof value === 'number' && Number.isFinite(value))
      return Object.is(value, -0) ? '-0' : String(value);
    if (value === null || typeof value === 'string' || typeof value === 'boolean')
      return JSON.stringify(value);
    if (Array.isArray(value)) return `[${value.map(encode).join(',')}]`;
    if (value !== null && typeof value === 'object')
      return `{${Object.entries(value)
        .map(([key, item]) => `${JSON.stringify(key)}:${encode(item)}`)
        .join(',')}}`;
    throw new Error('Invalid detached template diagnostic data.');
  };
  return encode(capture);
}
