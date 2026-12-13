import { createHash } from 'node:crypto';
import { describe, expect, it, vi } from 'vitest';
import type { WordPackageProbeApi, WordPackageProbeResult } from './word-package-probe';
import { createWordPackageProbeSession } from './word-package-probe-session';

const zipBytes = Uint8Array.of(0x50, 0x4b, 0x03, 0x04, 17, 21, 0, 255);
const successful = (): WordPackageProbeResult => ({
  ok: true,
  bytes: zipBytes.slice(),
  fileSize: zipBytes.length,
  sliceCount: 1,
  sliceSize: 65536,
  captureSequence: 1,
  callCount: 3,
  closeStatus: 'succeeded',
  ledger: [],
  ledgerTruncated: false,
});
const unusedApi = {} as WordPackageProbeApi;
const digest = async (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex');

describe('explicit standalone Word package session', () => {
  it('does no native work until capture and refuses concurrent or repeated captures', async () => {
    let complete!: (result: WordPackageProbeResult) => void;
    const capture = vi.fn(
      () =>
        new Promise<WordPackageProbeResult>((resolve) => {
          complete = resolve;
        }),
    );
    const session = createWordPackageProbeSession({
      buildId: 'test-build',
      capture,
      sha256: digest,
    });
    expect(capture).not.toHaveBeenCalled();
    expect(session.state).toBe('idle');
    expect(session.getPackageBytes()).toBeUndefined();
    const pending = session.capture(unusedApi);
    expect(session.state).toBe('capturing');
    await expect(session.capture(unusedApi)).rejects.toThrow('CAPTURE_ALREADY_STARTED');
    complete(successful());
    const report = await pending;
    expect(report.status).toBe('captured');
    expect(report.sha256).toBe(await digest(zipBytes));
    expect(report.buildId).toBe('test-build');
    expect(session.state).toBe('complete');
    await expect(session.capture(unusedApi)).rejects.toThrow('CAPTURE_ALREADY_STARTED');
    expect(capture).toHaveBeenCalledTimes(1);
  });

  it('keeps report content-free and returns exact independent download bytes', async () => {
    const result = successful();
    const session = createWordPackageProbeSession({
      buildId: 'test',
      capture: async () => result,
      sha256: digest,
    });
    const report = await session.capture(unusedApi);
    expect(Object.keys(report)).not.toContain('bytes');
    expect(JSON.stringify(report)).not.toContain('documentText');
    const download = session.getPackageBytes()!;
    expect(download).toEqual(zipBytes);
    download.fill(0);
    if (result.ok) result.bytes.fill(0);
    expect(session.getPackageBytes()).toEqual(zipBytes);
  });

  it('retains failed native/cleanup metadata and never exposes a partial package', async () => {
    const sha256 = vi.fn(digest);
    const session = createWordPackageProbeSession({
      buildId: 'test',
      sha256,
      capture: async () => ({
        ok: false,
        error: { code: 'SLICE_LENGTH', message: 'fixed' },
        closeError: { code: 'CLOSE_FAILED', message: 'fixed' },
        closeStatus: 'failed',
        captureSequence: 2,
        callCount: 3,
        ledger: [{ sequence: 1, callSequence: 1, operation: 'getFileAsync', phase: 'request' }],
        ledgerTruncated: false,
      }),
    });
    const report = await session.capture(unusedApi);
    expect(report).toMatchObject({
      status: 'failed',
      errorCode: 'SLICE_LENGTH',
      closeErrorCode: 'CLOSE_FAILED',
      closeStatus: 'failed',
    });
    expect(report.ledger).toHaveLength(1);
    expect(session.getPackageBytes()).toBeUndefined();
    expect(sha256).not.toHaveBeenCalled();
  });

  it('rejects an unexpected serialized package without hashing or exposing it', async () => {
    const sha256 = vi.fn(digest);
    const session = createWordPackageProbeSession({
      buildId: 'test',
      sha256,
      capture: async () =>
        ({ ...successful(), bytes: Uint8Array.of(37, 80, 68, 70) }) as WordPackageProbeResult,
    });
    expect(await session.capture(unusedApi)).toMatchObject({
      status: 'failed',
      errorCode: 'UNEXPECTED_PACKAGE_SIGNATURE',
    });
    expect(session.getPackageBytes()).toBeUndefined();
    expect(sha256).not.toHaveBeenCalled();
  });

  it.each([
    async () => {
      throw new Error('host content must not leak');
    },
    async () => 'invalid',
  ])('fails closed when hashing fails', async (sha256) => {
    const session = createWordPackageProbeSession({
      buildId: 'test',
      capture: async () => successful(),
      sha256,
    });
    const report = await session.capture(unusedApi);
    expect(report).toMatchObject({ status: 'failed', errorCode: 'HASH_FAILED' });
    expect(JSON.stringify(report)).not.toContain('host content');
    expect(session.getPackageBytes()).toBeUndefined();
  });

  it('consumes an unexpectedly rejected attempt without a retry or partial download', async () => {
    const capture = vi.fn(async () => {
      throw new Error('unexpected');
    });
    const session = createWordPackageProbeSession({ buildId: 'test', capture, sha256: digest });
    await expect(session.capture(unusedApi)).rejects.toThrow('unexpected');
    expect(session.state).toBe('complete');
    expect(session.report).toBeUndefined();
    expect(session.getPackageBytes()).toBeUndefined();
    await expect(session.capture(unusedApi)).rejects.toThrow('CAPTURE_ALREADY_STARTED');
    expect(capture).toHaveBeenCalledTimes(1);
  });
});
