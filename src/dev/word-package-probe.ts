/** Explicitly invoked DEV observation; importing this module performs no Office calls. */
export const WORD_PACKAGE_MAX_BYTES = 64 * 1024 * 1024;
export const WORD_PACKAGE_MAX_SLICES = 1024;
export const WORD_PACKAGE_DEFAULT_SLICE_SIZE = 64 * 1024;
export const WORD_PACKAGE_MAX_LEDGER_EVENTS = 4096;

export interface WordPackageProbeDocument {
  getFileAsync(
    fileType: unknown,
    options: { sliceSize: number },
    callback: (result: unknown) => void,
  ): void;
}

export interface WordPackageProbeApi {
  document: WordPackageProbeDocument;
  /** Pass Office.FileType.Compressed; other file types are rejected. */
  compressedFileType: unknown;
  /** Defaults to the Office.js value "succeeded". */
  succeededStatus?: unknown;
}

export interface WordPackageProbeOptions {
  sliceSize?: number;
  /** Each native callback deadline, including close; default 30 seconds. */
  timeoutMs?: number;
}

export type WordPackageProbeErrorCode =
  | 'INVALID_OPTIONS'
  | 'INVALID_API'
  | 'OPEN_FAILED'
  | 'OPEN_TIMEOUT'
  | 'INVALID_FILE'
  | 'INVALID_METADATA'
  | 'SIZE_LIMIT'
  | 'SLICE_LIMIT'
  | 'SLICE_FAILED'
  | 'SLICE_TIMEOUT'
  | 'SLICE_INDEX'
  | 'SLICE_LENGTH'
  | 'SLICE_DATA'
  | 'TOTAL_LENGTH'
  | 'DUPLICATE_CALLBACK'
  | 'LEDGER_LIMIT'
  | 'CLOSE_FAILED'
  | 'CLOSE_TIMEOUT';

export interface WordPackageProbeError {
  readonly code: WordPackageProbeErrorCode;
  /** Fixed diagnostic text, never a host error message or document content. */
  readonly message: string;
}

export interface WordPackageProbeEvent {
  readonly sequence: number;
  readonly callSequence: number;
  readonly operation: 'capture' | 'getFileAsync' | 'getSliceAsync' | 'closeAsync';
  readonly phase: 'start' | 'request' | 'callback' | 'validated' | 'failed' | 'complete' | 'late';
  readonly sliceIndex?: number;
  readonly bytes?: number;
  readonly code?: WordPackageProbeErrorCode;
}

interface WordPackageProbeResultBase {
  readonly captureSequence: number;
  readonly callCount: number;
  readonly ledger: readonly WordPackageProbeEvent[];
  readonly ledgerTruncated: boolean;
}

export type WordPackageProbeResult =
  | (WordPackageProbeResultBase & {
      readonly ok: true;
      readonly bytes: Uint8Array;
      readonly fileSize: number;
      readonly sliceCount: number;
      readonly sliceSize: number;
      readonly closeStatus: 'succeeded';
    })
  | (WordPackageProbeResultBase & {
      readonly ok: false;
      readonly error: WordPackageProbeError;
      readonly closeError?: WordPackageProbeError;
      /** not-opened means no file handle was returned before this result. */
      readonly closeStatus: 'not-opened' | 'succeeded' | 'failed';
    });

type RecordValue = Record<string, unknown>;
type Callback = (result: unknown) => void;
type FileMethod = (...args: unknown[]) => unknown;

class ProbeFailure extends Error {
  constructor(readonly code: WordPackageProbeErrorCode) {
    super(`Compressed package observation failed: ${code}.`);
  }
}

function recordValue(value: unknown): RecordValue | undefined {
  return value !== null && typeof value === 'object' ? (value as RecordValue) : undefined;
}

function failure(code: WordPackageProbeErrorCode): never {
  throw new ProbeFailure(code);
}

function errorValue(error: unknown, fallback: WordPackageProbeErrorCode): WordPackageProbeError {
  const code = error instanceof ProbeFailure ? error.code : fallback;
  return Object.freeze({ code, message: `Compressed package observation failed: ${code}.` });
}

let captureCount = 0;

/**
 * Reads only getFileAsync(Compressed), getSliceAsync and closeAsync on the injected API.
 * Call from an explicit user action. This is a serialized representation observation,
 * not proof that Word's memory or the original DOCX package was preserved.
 *
 * An acquired file is closed exactly once even when validation/reading fails. If an
 * first opening callback arrives only after its deadline, it cannot produce success;
 * its returned handle is closed once after the failed result.
 */
export async function captureWordCompressedPackage(
  api: WordPackageProbeApi,
  options: WordPackageProbeOptions = {},
): Promise<WordPackageProbeResult> {
  const captureSequence = ++captureCount;
  const ledger: WordPackageProbeEvent[] = [];
  let callCount = 0;
  let ledgerTruncated = false;
  let protocolFailure: ProbeFailure | undefined;
  let file: RecordValue | undefined;
  let closePromise: Promise<void> | undefined;
  const cleanup: {
    status: 'not-opened' | 'succeeded' | 'failed';
    error?: WordPackageProbeError;
  } = { status: 'not-opened' };
  let primaryError: WordPackageProbeError | undefined;
  let bytes: Uint8Array | undefined;
  let fileSize = 0;
  let sliceCount = 0;
  let sliceSize = WORD_PACKAGE_DEFAULT_SLICE_SIZE;
  let timeoutMs = 30_000;
  let succeededStatus: unknown = 'succeeded';

  function event(
    operation: WordPackageProbeEvent['operation'],
    phase: WordPackageProbeEvent['phase'],
    sequence: number,
    details: Pick<WordPackageProbeEvent, 'sliceIndex' | 'bytes' | 'code'> = {},
  ) {
    if (ledger.length >= WORD_PACKAGE_MAX_LEDGER_EVENTS) {
      ledgerTruncated = true;
      protocolFailure ??= new ProbeFailure('LEDGER_LIMIT');
      return;
    }
    ledger.push({
      sequence: ledger.length + 1,
      callSequence: sequence,
      operation,
      phase,
      ...details,
    });
  }

  function assertProtocol() {
    if (protocolFailure) throw protocolFailure;
  }

  function nativeCall(
    operation: 'getFileAsync' | 'getSliceAsync' | 'closeAsync',
    invoke: (callback: Callback) => void,
    failureCode: WordPackageProbeErrorCode,
    timeoutCode: WordPackageProbeErrorCode,
    details: Pick<WordPackageProbeEvent, 'sliceIndex'> = {},
    observe?: (result: unknown, late: boolean) => void,
  ): Promise<unknown> {
    const callSequence = ++callCount;
    event(operation, 'request', callSequence, details);
    return new Promise((resolve, reject) => {
      let callbackCount = 0;
      let settled = false;
      let callFailure: ProbeFailure | undefined;
      const timer = setTimeout(() => {
        if (settled) return;
        settled = true;
        event(operation, 'failed', callSequence, { ...details, code: timeoutCode });
        reject(new ProbeFailure(timeoutCode));
      }, timeoutMs);
      const callback: Callback = (result) => {
        callbackCount++;
        if (callbackCount > 1) {
          callFailure ??= new ProbeFailure('DUPLICATE_CALLBACK');
          protocolFailure ??= callFailure;
          event(operation, 'failed', callSequence, { ...details, code: 'DUPLICATE_CALLBACK' });
          return;
        }
        if (settled) {
          event(operation, 'late', callSequence, details);
          try {
            observe?.(result, true);
          } catch {
            // A late callback never changes a failed observation into success.
          }
          return;
        }
        settled = true;
        clearTimeout(timer);
        event(operation, 'callback', callSequence, details);
        try {
          observe?.(result, false);
          // Synchronous duplicate callbacks/throws are visible before the awaiting continuation.
          queueMicrotask(() => {
            if (callFailure) reject(callFailure);
            else resolve(result);
          });
        } catch (error) {
          reject(error);
        }
      };
      try {
        invoke(callback);
      } catch {
        clearTimeout(timer);
        callFailure ??= new ProbeFailure(failureCode);
        protocolFailure ??= callFailure;
        event(operation, 'failed', callSequence, { ...details, code: failureCode });
        if (!settled) {
          settled = true;
          reject(callFailure);
        }
      }
    });
  }

  function successfulValue(result: unknown, code: WordPackageProbeErrorCode): unknown {
    const value = recordValue(result);
    if (!value || value.status !== succeededStatus) failure(code);
    return value.value;
  }

  function closeFile(): Promise<void> {
    if (closePromise) return closePromise;
    const acquired = file;
    if (!acquired) return Promise.resolve();
    // Assign before invoking native code; even a synchronous callback cannot start a second close.
    closePromise = Promise.resolve().then(async () => {
      try {
        const close = acquired.closeAsync;
        if (typeof close !== 'function') failure('CLOSE_FAILED');
        const result = await nativeCall(
          'closeAsync',
          (callback) => (close as FileMethod).call(acquired, callback),
          'CLOSE_FAILED',
          'CLOSE_TIMEOUT',
        );
        successfulValue(result, 'CLOSE_FAILED');
        cleanup.status = 'succeeded';
      } catch (error) {
        cleanup.status = 'failed';
        cleanup.error = errorValue(error, 'CLOSE_FAILED');
      }
    });
    return closePromise;
  }

  event('capture', 'start', 0);
  try {
    if (!recordValue(options) || Array.isArray(options)) failure('INVALID_OPTIONS');
    sliceSize = options.sliceSize ?? WORD_PACKAGE_DEFAULT_SLICE_SIZE;
    timeoutMs = options.timeoutMs ?? 30_000;
    if (
      !Number.isSafeInteger(sliceSize) ||
      sliceSize < 1 ||
      sliceSize > 4 * 1024 * 1024 ||
      !Number.isSafeInteger(timeoutMs) ||
      timeoutMs < 1 ||
      timeoutMs > 60_000
    )
      failure('INVALID_OPTIONS');
    if (
      !recordValue(api) ||
      Array.isArray(api) ||
      api.compressedFileType !== 'compressed' ||
      typeof api.document?.getFileAsync !== 'function' ||
      (api.succeededStatus !== undefined && api.succeededStatus !== 'succeeded')
    )
      failure('INVALID_API');
    succeededStatus = api.succeededStatus ?? 'succeeded';
    const opened = await nativeCall(
      'getFileAsync',
      (callback) => api.document.getFileAsync(api.compressedFileType, { sliceSize }, callback),
      'OPEN_FAILED',
      'OPEN_TIMEOUT',
      {},
      (result, late) => {
        const returned = recordValue(recordValue(result)?.value);
        if (returned && !file) {
          file = returned;
          if (late) void closeFile();
        }
      },
    );
    successfulValue(opened, 'OPEN_FAILED');
    assertProtocol();
    if (!file || typeof file.getSliceAsync !== 'function') failure('INVALID_FILE');
    const acquired = file;
    const size = acquired.size;
    const count = acquired.sliceCount;
    if (typeof size !== 'number' || !Number.isSafeInteger(size) || size < 1)
      failure('INVALID_METADATA');
    if (size > WORD_PACKAGE_MAX_BYTES) failure('SIZE_LIMIT');
    if (typeof count !== 'number' || !Number.isSafeInteger(count) || count < 1)
      failure('INVALID_METADATA');
    if (count > WORD_PACKAGE_MAX_SLICES) failure('SLICE_LIMIT');
    if (count !== Math.ceil(size / sliceSize)) failure('INVALID_METADATA');
    fileSize = size;
    sliceCount = count;
    event('getFileAsync', 'validated', 1, { bytes: size });
    bytes = new Uint8Array(size);
    let offset = 0;
    const seen = new Set<number>();
    for (let requested = 0; requested < count; requested++) {
      assertProtocol();
      const method = acquired.getSliceAsync;
      if (typeof method !== 'function') failure('INVALID_FILE');
      const returned = await nativeCall(
        'getSliceAsync',
        (callback) => (method as FileMethod).call(acquired, requested, callback),
        'SLICE_FAILED',
        'SLICE_TIMEOUT',
        { sliceIndex: requested },
      );
      assertProtocol();
      const slice = recordValue(successfulValue(returned, 'SLICE_FAILED'));
      if (!slice) failure('SLICE_DATA');
      const index = slice.index;
      if (
        typeof index !== 'number' ||
        !Number.isSafeInteger(index) ||
        index !== requested ||
        seen.has(index)
      )
        failure('SLICE_INDEX');
      seen.add(index);
      const expectedLength = Math.min(sliceSize, size - offset);
      const length = slice.size;
      const data = slice.data;
      if (typeof length !== 'number' || !Number.isSafeInteger(length) || length !== expectedLength)
        failure('SLICE_LENGTH');
      if (!Array.isArray(data) && !(data instanceof Uint8Array)) failure('SLICE_DATA');
      if (data.length !== length || offset + length > size) failure('SLICE_LENGTH');
      for (let position = 0; position < length; position++) {
        const value: unknown = data[position];
        if (typeof value !== 'number' || !Number.isInteger(value) || value < 0 || value > 255)
          failure('SLICE_DATA');
        bytes[offset + position] = value;
      }
      offset += length;
      event('getSliceAsync', 'validated', callCount, { sliceIndex: index, bytes: length });
    }
    if (seen.size !== count || offset !== size || bytes.length !== size) failure('TOTAL_LENGTH');
    assertProtocol();
  } catch (error) {
    primaryError = errorValue(error, 'INVALID_FILE');
  } finally {
    await closeFile();
  }

  if (!primaryError && protocolFailure)
    primaryError = errorValue(protocolFailure, 'DUPLICATE_CALLBACK');
  if (!primaryError && cleanup.error) primaryError = cleanup.error;
  if (!primaryError && (!bytes || cleanup.status !== 'succeeded'))
    primaryError = errorValue(undefined, 'CLOSE_FAILED');
  event(
    'capture',
    primaryError ? 'failed' : 'complete',
    callCount,
    primaryError ? { code: primaryError.code } : { bytes: fileSize },
  );
  const base: WordPackageProbeResultBase = {
    captureSequence,
    callCount,
    ledger: Object.freeze(ledger.map((item) => Object.freeze({ ...item }))),
    ledgerTruncated,
  };
  if (primaryError) {
    return {
      ...base,
      ok: false,
      error: primaryError,
      ...(cleanup.error ? { closeError: cleanup.error } : {}),
      closeStatus: cleanup.status,
    };
  }
  return {
    ...base,
    ok: true,
    bytes: bytes!,
    fileSize,
    sliceCount,
    sliceSize,
    closeStatus: 'succeeded',
  };
}
