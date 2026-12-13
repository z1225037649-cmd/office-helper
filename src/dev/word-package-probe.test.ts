import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  captureWordCompressedPackage,
  WORD_PACKAGE_DEFAULT_SLICE_SIZE,
  WORD_PACKAGE_MAX_BYTES,
  WORD_PACKAGE_MAX_LEDGER_EVENTS,
  WORD_PACKAGE_MAX_SLICES,
  type WordPackageProbeApi,
  type WordPackageProbeOptions,
  type WordPackageProbeResult,
} from './word-package-probe';

type Callback = (result: unknown) => void;
const succeeded = (value?: unknown) => ({ status: 'succeeded', value });
const rejected = () => ({ status: 'failed', error: { code: 5, message: 'PRIVATE DOCUMENT TEXT' } });

function fixture(data = [0, 255, 128, 13, 10, 0, 192, 80, 75], sliceSize = 4) {
  const bytes = Uint8Array.from(data);
  const closeAsync = vi.fn((callback: Callback) => callback(succeeded()));
  const getSliceAsync = vi.fn((index: number, callback: Callback) => {
    const part = bytes.slice(index * sliceSize, (index + 1) * sliceSize);
    callback(succeeded({ index, size: part.length, data: Array.from(part) }));
  });
  const file = {
    size: bytes.length,
    sliceCount: Math.ceil(bytes.length / sliceSize),
    getSliceAsync,
    closeAsync,
  };
  const getFileAsync = vi.fn(
    (_type: unknown, _options: { sliceSize: number }, callback: Callback) =>
      callback(succeeded(file)),
  );
  const api: WordPackageProbeApi = { document: { getFileAsync }, compressedFileType: 'compressed' };
  const capture = () => captureWordCompressedPackage(api, { sliceSize });
  return { bytes, file, api, capture, getFileAsync, getSliceAsync, closeAsync };
}

function failed(result: WordPackageProbeResult, code: string) {
  expect(result.ok).toBe(false);
  expect(result).not.toHaveProperty('bytes');
  if (result.ok) throw new Error('Unexpected successful capture');
  expect(result.error.code).toBe(code);
  expect(JSON.stringify(result)).not.toContain('PRIVATE DOCUMENT TEXT');
  return result;
}

afterEach(() => {
  vi.useRealTimers();
  vi.unstubAllGlobals();
});

describe('independent Word Compressed package observation', () => {
  it('does nothing until explicitly invoked; returns exact binary, ordered calls and one close', async () => {
    const host = fixture();
    expect(host.getFileAsync).not.toHaveBeenCalled();
    const result = await host.capture();
    expect(result.ok).toBe(true);
    if (!result.ok) throw new Error(result.error.code);
    expect(result.bytes).toEqual(host.bytes);
    expect(result.bytes).not.toBe(host.bytes);
    expect(result).toMatchObject({
      fileSize: 9,
      sliceCount: 3,
      sliceSize: 4,
      closeStatus: 'succeeded',
      callCount: 5,
    });
    expect(host.getFileAsync).toHaveBeenCalledExactlyOnceWith(
      'compressed',
      { sliceSize: 4 },
      expect.any(Function),
    );
    expect(host.getSliceAsync.mock.calls.map(([index]) => index)).toEqual([0, 1, 2]);
    expect(host.closeAsync).toHaveBeenCalledTimes(1);
    expect(result.ledger.map((event) => event.sequence)).toEqual(
      result.ledger.map((_, index) => index + 1),
    );
    expect(
      result.ledger
        .filter((event) => event.phase === 'request')
        .map((event) => [event.callSequence, event.operation]),
    ).toEqual([
      [1, 'getFileAsync'],
      [2, 'getSliceAsync'],
      [3, 'getSliceAsync'],
      [4, 'getSliceAsync'],
      [5, 'closeAsync'],
    ]);
    expect(
      result.ledger.every((event) =>
        Object.keys(event).every((key) =>
          [
            'sequence',
            'callSequence',
            'operation',
            'phase',
            'sliceIndex',
            'bytes',
            'code',
          ].includes(key),
        ),
      ),
    ).toBe(true);
    expect(Object.isFrozen(result.ledger)).toBe(true);
  });

  it('uses 64 KiB by default and permits a typed binary slice', async () => {
    const host = fixture([0, 255, 0x80, 0x50, 0x4b], WORD_PACKAGE_DEFAULT_SLICE_SIZE);
    host.getSliceAsync.mockImplementation((index, callback) =>
      callback(succeeded({ index, size: 5, data: host.bytes })),
    );
    const result = await captureWordCompressedPackage(host.api);
    expect(result.ok && result.bytes).toEqual(host.bytes);
    expect(host.getFileAsync).toHaveBeenCalledExactlyOnceWith(
      'compressed',
      { sliceSize: WORD_PACKAGE_DEFAULT_SLICE_SIZE },
      expect.any(Function),
    );
  });

  it('does not access Word.run, Body, selection or save APIs', async () => {
    const host = fixture();
    const forbidden = vi.fn(() => {
      throw new Error('must not access document content');
    });
    vi.stubGlobal('Word', { run: forbidden });
    for (const name of ['body', 'getSelection', 'save', 'saveAsync', 'getSelectedDataAsync']) {
      Object.defineProperty(host.api.document, name, { get: forbidden });
    }
    const result = await host.capture();
    expect(result.ok).toBe(true);
    expect(forbidden).not.toHaveBeenCalled();
  });

  it('numbers separate captures and never shares their byte buffers or ledgers', async () => {
    const first = fixture([0, 1]);
    const second = fixture([2, 255]);
    const [a, b] = await Promise.all([first.capture(), second.capture()]);
    expect(b.captureSequence).toBe(a.captureSequence + 1);
    expect(a.ledger).not.toBe(b.ledger);
    expect(a.ok && a.bytes).toEqual(first.bytes);
    expect(b.ok && b.bytes).toEqual(second.bytes);
    expect(first.closeAsync).toHaveBeenCalledTimes(1);
    expect(second.closeAsync).toHaveBeenCalledTimes(1);
  });

  it.each([0, -1, 1.5, Number.NaN, Number.POSITIVE_INFINITY, '9', undefined])(
    'rejects invalid file size %j and closes once',
    async (size) => {
      const host = fixture();
      Object.assign(host.file, { size });
      failed(await host.capture(), 'INVALID_METADATA');
      expect(host.getSliceAsync).not.toHaveBeenCalled();
      expect(host.closeAsync).toHaveBeenCalledTimes(1);
    },
  );

  it('rejects over 64 MiB before allocating or requesting slices', async () => {
    const host = fixture();
    host.file.size = WORD_PACKAGE_MAX_BYTES + 1;
    failed(await host.capture(), 'SIZE_LIMIT');
    expect(host.getSliceAsync).not.toHaveBeenCalled();
    expect(host.closeAsync).toHaveBeenCalledTimes(1);
  });

  it.each([0, -1, 1.5, Number.NaN, '3', undefined])(
    'rejects invalid sliceCount %j',
    async (sliceCount) => {
      const host = fixture();
      Object.assign(host.file, { sliceCount });
      failed(await host.capture(), 'INVALID_METADATA');
      expect(host.getSliceAsync).not.toHaveBeenCalled();
      expect(host.closeAsync).toHaveBeenCalledTimes(1);
    },
  );

  it('rejects too many slices and rejects missing/extra advertised slices', async () => {
    const limited = fixture();
    limited.file.sliceCount = WORD_PACKAGE_MAX_SLICES + 1;
    failed(await limited.capture(), 'SLICE_LIMIT');
    expect(limited.getSliceAsync).not.toHaveBeenCalled();
    for (const count of [2, 4]) {
      const host = fixture();
      host.file.sliceCount = count;
      failed(await host.capture(), 'INVALID_METADATA');
      expect(host.getSliceAsync).not.toHaveBeenCalled();
      expect(host.closeAsync).toHaveBeenCalledTimes(1);
    }
  });

  it.each([0, -1, 1.5, Number.NaN, 4 * 1024 * 1024 + 1])(
    'does not open a file for invalid sliceSize %j',
    async (sliceSize) => {
      const host = fixture();
      failed(await captureWordCompressedPackage(host.api, { sliceSize }), 'INVALID_OPTIONS');
      expect(host.getFileAsync).not.toHaveBeenCalled();
      expect(host.closeAsync).not.toHaveBeenCalled();
    },
  );

  it.each([0, -1, 1.5, Number.NaN, 60_001])(
    'does not open a file for invalid callback deadline %j',
    async (timeoutMs) => {
      const host = fixture();
      failed(await captureWordCompressedPackage(host.api, { timeoutMs }), 'INVALID_OPTIONS');
      expect(host.getFileAsync).not.toHaveBeenCalled();
    },
  );

  it('rejects another file type or malformed API without touching the host', async () => {
    const host = fixture();
    failed(
      await captureWordCompressedPackage({ ...host.api, compressedFileType: 'pdf' }),
      'INVALID_API',
    );
    failed(
      await captureWordCompressedPackage({
        ...host.api,
        succeededStatus: undefined,
        document: {} as WordPackageProbeApi['document'],
      }),
      'INVALID_API',
    );
    expect(host.getFileAsync).not.toHaveBeenCalled();
  });

  it.each([null, [], 'compressed', 1])(
    'rejects a malformed runtime API or options value %j',
    async (value) => {
      const host = fixture();
      failed(
        await captureWordCompressedPackage(value as unknown as WordPackageProbeApi),
        'INVALID_API',
      );
      failed(
        await captureWordCompressedPackage(host.api, value as unknown as WordPackageProbeOptions),
        'INVALID_OPTIONS',
      );
      expect(host.getFileAsync).not.toHaveBeenCalled();
    },
  );

  it.each([-1, 0.5, 1, undefined, '0', Number.NaN])(
    'rejects an unexpected/noninteger first actual index %j',
    async (index) => {
      const host = fixture();
      host.getSliceAsync.mockImplementation((_requested, callback) =>
        callback(succeeded({ index, size: 4, data: [0, 1, 2, 3] })),
      );
      failed(await host.capture(), 'SLICE_INDEX');
      expect(host.getSliceAsync).toHaveBeenCalledTimes(1);
      expect(host.closeAsync).toHaveBeenCalledTimes(1);
    },
  );

  it('rejects duplicate or reordered slice indices before producing output', async () => {
    for (const duplicate of [0, 2]) {
      const host = fixture();
      host.getSliceAsync.mockImplementation((index, callback) =>
        callback(
          succeeded({ index: index === 1 ? duplicate : index, size: 4, data: [0, 1, 2, 3] }),
        ),
      );
      failed(await host.capture(), 'SLICE_INDEX');
      expect(host.getSliceAsync).toHaveBeenCalledTimes(2);
      expect(host.closeAsync).toHaveBeenCalledTimes(1);
    }
  });

  it.each([0, -1, 3, 5, 4.5, undefined, '4'])(
    'rejects incorrect/noninteger declared slice size %j',
    async (size) => {
      const host = fixture();
      host.getSliceAsync.mockImplementation((index, callback) =>
        callback(succeeded({ index, size, data: [0, 1, 2, 3] })),
      );
      failed(await host.capture(), 'SLICE_LENGTH');
      expect(host.closeAsync).toHaveBeenCalledTimes(1);
    },
  );

  it('rejects truncated or extended data and an incorrect final remainder', async () => {
    for (const data of [
      [0, 1, 2],
      [0, 1, 2, 3, 4],
    ]) {
      const host = fixture();
      host.getSliceAsync.mockImplementation((index, callback) =>
        callback(succeeded({ index, size: 4, data })),
      );
      failed(await host.capture(), 'SLICE_LENGTH');
      expect(host.closeAsync).toHaveBeenCalledTimes(1);
    }
    const remainder = fixture();
    remainder.getSliceAsync.mockImplementation((index, callback) =>
      callback(succeeded({ index, size: 4, data: [0, 1, 2, 3] })),
    );
    failed(await remainder.capture(), 'SLICE_LENGTH');
    expect(remainder.getSliceAsync).toHaveBeenCalledTimes(3);
    expect(remainder.closeAsync).toHaveBeenCalledTimes(1);
  });

  it.each([-1, 256, 1.5, Number.NaN, Number.POSITIVE_INFINITY, '1', undefined, null, true])(
    'rejects invalid array byte %j without coercion',
    async (byte) => {
      const host = fixture();
      host.getSliceAsync.mockImplementation((index, callback) =>
        callback(succeeded({ index, size: 4, data: [0, byte, 2, 3] })),
      );
      failed(await host.capture(), 'SLICE_DATA');
      expect(host.closeAsync).toHaveBeenCalledTimes(1);
    },
  );

  it.each([
    '0000',
    new Int8Array([0, 1, 2, 3]),
    new ArrayBuffer(4),
    { 0: 1, length: 4 },
    null,
    undefined,
  ])('rejects nonbinary slice data %j', async (data) => {
    const host = fixture();
    host.getSliceAsync.mockImplementation((index, callback) =>
      callback(succeeded({ index, size: 4, data })),
    );
    failed(await host.capture(), 'SLICE_DATA');
    expect(host.closeAsync).toHaveBeenCalledTimes(1);
  });

  it('rejects holes and throwing getters while closing the acquired file once', async () => {
    const sparse = fixture();
    sparse.getSliceAsync.mockImplementation((index, callback) =>
      callback(succeeded({ index, size: 4, data: Array(4) })),
    );
    failed(await sparse.capture(), 'SLICE_DATA');
    expect(sparse.closeAsync).toHaveBeenCalledTimes(1);
    const getters = fixture();
    Object.defineProperty(getters.file, 'size', {
      get: () => {
        throw new Error('PRIVATE DOCUMENT TEXT');
      },
    });
    failed(await getters.capture(), 'INVALID_FILE');
    expect(getters.closeAsync).toHaveBeenCalledTimes(1);
  });

  it('handles open callback failure and synchronous open throw without returning bytes', async () => {
    const host = fixture();
    host.getFileAsync.mockImplementationOnce((_type, _options, callback) => callback(rejected()));
    expect(failed(await host.capture(), 'OPEN_FAILED').closeStatus).toBe('not-opened');
    expect(host.closeAsync).not.toHaveBeenCalled();
    host.getFileAsync.mockImplementationOnce(() => {
      throw new Error('PRIVATE DOCUMENT TEXT');
    });
    failed(await host.capture(), 'OPEN_FAILED');
    expect(host.closeAsync).not.toHaveBeenCalled();
  });

  it('still closes a handle returned alongside a failed opening result', async () => {
    const host = fixture();
    host.getFileAsync.mockImplementation((_type, _options, callback) =>
      callback({ ...rejected(), value: host.file }),
    );
    expect(failed(await host.capture(), 'OPEN_FAILED').closeStatus).toBe('succeeded');
    expect(host.closeAsync).toHaveBeenCalledTimes(1);
  });

  it('rejects an opening invocation that throws after returning its handle and closes it once', async () => {
    const host = fixture();
    host.getFileAsync.mockImplementation((_type, _options, callback) => {
      callback(succeeded(host.file));
      throw new Error('PRIVATE DOCUMENT TEXT');
    });
    const result = failed(await host.capture(), 'OPEN_FAILED');
    expect(result.closeStatus).toBe('succeeded');
    expect(result.closeError).toBeUndefined();
    expect(host.getSliceAsync).not.toHaveBeenCalled();
    expect(host.closeAsync).toHaveBeenCalledTimes(1);
  });

  it('handles slice failure/throw and malformed file data with one close and no retry', async () => {
    const callbackFailure = fixture();
    callbackFailure.getSliceAsync.mockImplementation((_index, callback) => callback(rejected()));
    failed(await callbackFailure.capture(), 'SLICE_FAILED');
    expect(callbackFailure.getSliceAsync).toHaveBeenCalledTimes(1);
    expect(callbackFailure.closeAsync).toHaveBeenCalledTimes(1);
    const throwing = fixture();
    throwing.getSliceAsync.mockImplementation(() => {
      throw new Error('PRIVATE DOCUMENT TEXT');
    });
    const thrownResult = failed(await throwing.capture(), 'SLICE_FAILED');
    expect(thrownResult.closeStatus).toBe('succeeded');
    expect(thrownResult.closeError).toBeUndefined();
    expect(throwing.closeAsync).toHaveBeenCalledTimes(1);
    const malformed = fixture();
    Object.assign(malformed.file, { getSliceAsync: undefined });
    failed(await malformed.capture(), 'INVALID_FILE');
    expect(malformed.closeAsync).toHaveBeenCalledTimes(1);
  });

  it('does not report success when close callback fails or close throws', async () => {
    const callbackFailure = fixture();
    callbackFailure.closeAsync.mockImplementation((callback) => callback(rejected()));
    expect(failed(await callbackFailure.capture(), 'CLOSE_FAILED').closeStatus).toBe('failed');
    expect(callbackFailure.closeAsync).toHaveBeenCalledTimes(1);
    const throwing = fixture();
    throwing.closeAsync.mockImplementation(() => {
      throw new Error('PRIVATE DOCUMENT TEXT');
    });
    expect(failed(await throwing.capture(), 'CLOSE_FAILED').closeStatus).toBe('failed');
    expect(throwing.closeAsync).toHaveBeenCalledTimes(1);
  });

  it('rejects a close invocation that throws after its callback and does not retry', async () => {
    const host = fixture();
    host.closeAsync.mockImplementation((callback) => {
      callback(succeeded());
      throw new Error('PRIVATE DOCUMENT TEXT');
    });
    const result = failed(await host.capture(), 'CLOSE_FAILED');
    expect(result.closeStatus).toBe('failed');
    expect(result.closeError?.code).toBe('CLOSE_FAILED');
    expect(host.closeAsync).toHaveBeenCalledTimes(1);
  });

  it('rejects a duplicate close callback and does not retry or return bytes', async () => {
    const host = fixture();
    host.closeAsync.mockImplementation((callback) => {
      callback(succeeded());
      callback(succeeded());
    });
    const result = failed(await host.capture(), 'DUPLICATE_CALLBACK');
    expect(result.closeStatus).toBe('failed');
    expect(result.closeError?.code).toBe('DUPLICATE_CALLBACK');
    expect(host.closeAsync).toHaveBeenCalledTimes(1);
  });

  it('retains read failure and separately reports close failure', async () => {
    const host = fixture();
    host.getSliceAsync.mockImplementation((_index, callback) => callback(rejected()));
    host.closeAsync.mockImplementation((callback) => callback(rejected()));
    const result = failed(await host.capture(), 'SLICE_FAILED');
    expect(result.closeError?.code).toBe('CLOSE_FAILED');
    expect(result.closeStatus).toBe('failed');
    expect(host.closeAsync).toHaveBeenCalledTimes(1);
  });

  it('rejects synchronous duplicate callbacks and still closes exactly once', async () => {
    const host = fixture();
    host.getSliceAsync.mockImplementation((index, callback) => {
      const result = succeeded({ index, size: 4, data: [0, 1, 2, 3] });
      callback(result);
      callback(result);
    });
    const result = failed(await host.capture(), 'DUPLICATE_CALLBACK');
    expect(result.closeStatus).toBe('succeeded');
    expect(result.closeError).toBeUndefined();
    expect(host.getSliceAsync).toHaveBeenCalledTimes(1);
    expect(host.closeAsync).toHaveBeenCalledTimes(1);
  });

  it('times out a missing slice callback, closes once, and never returns partial bytes', async () => {
    vi.useFakeTimers();
    const host = fixture();
    host.getSliceAsync.mockImplementation(() => undefined);
    const pending = captureWordCompressedPackage(host.api, { sliceSize: 4, timeoutMs: 10 });
    await vi.runAllTimersAsync();
    expect(failed(await pending, 'SLICE_TIMEOUT').closeStatus).toBe('succeeded');
    expect(host.closeAsync).toHaveBeenCalledTimes(1);
  });

  it('times out close without retry and cannot return success', async () => {
    vi.useFakeTimers();
    const host = fixture();
    host.closeAsync.mockImplementation(() => undefined);
    const pending = captureWordCompressedPackage(host.api, { sliceSize: 4, timeoutMs: 10 });
    await vi.runAllTimersAsync();
    expect(failed(await pending, 'CLOSE_TIMEOUT').closeStatus).toBe('failed');
    expect(host.closeAsync).toHaveBeenCalledTimes(1);
  });

  it('closes a late opening handle once after the opening timeout, without changing the failed result', async () => {
    vi.useFakeTimers();
    const host = fixture();
    let opening: Callback | undefined;
    host.getFileAsync.mockImplementation((_type, _options, callback) => {
      opening = callback;
    });
    const pending = captureWordCompressedPackage(host.api, { sliceSize: 4, timeoutMs: 10 });
    await vi.runAllTimersAsync();
    const result = failed(await pending, 'OPEN_TIMEOUT');
    expect(result.closeStatus).toBe('not-opened');
    opening!(succeeded(host.file));
    await vi.runAllTimersAsync();
    expect(host.closeAsync).toHaveBeenCalledTimes(1);
    expect(host.getSliceAsync).not.toHaveBeenCalled();
    expect(result).not.toHaveProperty('bytes');
  });

  it('keeps the complete valid maximum-slice ledger bounded', async () => {
    const host = fixture(
      Array.from({ length: WORD_PACKAGE_MAX_SLICES }, (_, index) => index % 256),
      1,
    );
    const result = await host.capture();
    expect(result.ok && result.bytes).toEqual(host.bytes);
    expect(result.ledger.length).toBeLessThanOrEqual(WORD_PACKAGE_MAX_LEDGER_EVENTS);
    expect(result.ledgerTruncated).toBe(false);
    expect(host.getSliceAsync).toHaveBeenCalledTimes(WORD_PACKAGE_MAX_SLICES);
    expect(host.closeAsync).toHaveBeenCalledTimes(1);
  });
});
