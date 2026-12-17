import {
  captureWordCompressedPackage,
  type WordPackageProbeApi,
  type WordPackageProbeResult,
} from './word-package-probe';

export interface WordPackageProbeReport {
  readonly schema: 'word-compressed-package-observation/v1';
  readonly buildId: string;
  readonly status: 'captured' | 'failed';
  readonly startedAt: string;
  readonly completedAt: string;
  readonly captureSequence: number;
  readonly callCount: number;
  readonly closeStatus: WordPackageProbeResult['closeStatus'];
  readonly ledger: WordPackageProbeResult['ledger'];
  readonly ledgerTruncated: boolean;
  readonly errorCode?: string;
  readonly closeErrorCode?: string;
  readonly fileSize?: number;
  readonly sliceCount?: number;
  readonly sliceSize?: number;
  readonly sha256?: string;
}

interface ProbeSessionDependencies {
  readonly buildId: string;
  readonly capture?: typeof captureWordCompressedPackage;
  readonly sha256: (bytes: Uint8Array) => Promise<string>;
  readonly now?: () => string;
}

/** One explicit capture per page. Repeated clicks never start a second native observation. */
export function createWordPackageProbeSession(dependencies: ProbeSessionDependencies) {
  const capture = dependencies.capture ?? captureWordCompressedPackage;
  const now = dependencies.now ?? (() => new Date().toISOString());
  let state: 'idle' | 'capturing' | 'complete' = 'idle';
  let report: WordPackageProbeReport | undefined;
  let packageBytes: Uint8Array | undefined;

  return {
    get state() {
      return state;
    },
    get report() {
      return report;
    },
    /** A defensive copy prevents a download consumer from changing the captured observation. */
    getPackageBytes(): Uint8Array | undefined {
      return packageBytes?.slice();
    },
    async capture(api: WordPackageProbeApi): Promise<WordPackageProbeReport> {
      if (state !== 'idle') throw new Error('CAPTURE_ALREADY_STARTED');
      state = 'capturing';
      const startedAt = now();
      try {
        const result = await capture(api);
        const base = {
          schema: 'word-compressed-package-observation/v1' as const,
          buildId: dependencies.buildId,
          startedAt,
          captureSequence: result.captureSequence,
          callCount: result.callCount,
          closeStatus: result.closeStatus,
          ledger: result.ledger,
          ledgerTruncated: result.ledgerTruncated,
        };
        if (!result.ok) {
          report = Object.freeze({
            ...base,
            status: 'failed',
            completedAt: now(),
            errorCode: result.error.code,
            ...(result.closeError ? { closeErrorCode: result.closeError.code } : {}),
          });
          return report;
        }
        // The raw Office response is retained as ZIP bytes; it is never called an original file.
        if (
          result.bytes.length < 4 ||
          result.bytes[0] !== 0x50 ||
          result.bytes[1] !== 0x4b ||
          result.bytes[2] !== 0x03 ||
          result.bytes[3] !== 0x04
        ) {
          report = Object.freeze({
            ...base,
            status: 'failed',
            completedAt: now(),
            errorCode: 'UNEXPECTED_PACKAGE_SIGNATURE',
          });
          return report;
        }
        let hash: string;
        try {
          hash = await dependencies.sha256(result.bytes.slice());
          if (!/^[a-f0-9]{64}$/.test(hash)) throw new Error('INVALID_HASH');
        } catch {
          report = Object.freeze({
            ...base,
            status: 'failed',
            completedAt: now(),
            errorCode: 'HASH_FAILED',
          });
          return report;
        }
        packageBytes = result.bytes.slice();
        report = Object.freeze({
          ...base,
          status: 'captured',
          completedAt: now(),
          fileSize: result.fileSize,
          sliceCount: result.sliceCount,
          sliceSize: result.sliceSize,
          sha256: hash,
        });
        return report;
      } finally {
        // Unexpected failures also consume the attempt; a fresh page is required for another run.
        state = 'complete';
      }
    },
  };
}
