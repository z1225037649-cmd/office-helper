import { webcrypto } from 'node:crypto';
import { fileURLToPath } from 'node:url';
import { runInNewContext } from 'node:vm';
import { build } from 'esbuild';
import { beforeAll, describe, expect, it, vi } from 'vitest';

let entryCode: string;
const bytes = [0x50, 0x4b, 0x03, 0x04, 0x00, 0xff, 0x80, 0x0a];

beforeAll(async () => {
  const bundle = await build({
    entryPoints: [fileURLToPath(new URL('./word-package-probe-page.ts', import.meta.url))],
    bundle: true,
    write: false,
    format: 'iife',
    platform: 'browser',
    define: { __WORD_PACKAGE_PROBE_BUILD_ID__: JSON.stringify('page-test-build') },
  });
  entryCode = bundle.outputFiles[0]!.text;
});

function page(host = 'Word', failedSlice = false) {
  const controls = new Map<
    string,
    {
      disabled: boolean;
      textContent: string;
      handlers: Record<string, () => void>;
      addEventListener: (event: string, listener: () => void) => void;
    }
  >();
  for (const name of [
    'capture-package',
    'download-package',
    'download-report',
    'probe-status',
    'probe-summary',
    'probe-build-id',
  ]) {
    const handlers: Record<string, () => void> = {};
    controls.set('#' + name, {
      disabled: true,
      textContent: '',
      handlers,
      addEventListener: (event, listener) => {
        handlers[event] = listener;
      },
    });
  }
  const closeAsync = vi.fn((callback) => callback({ status: 'succeeded' }));
  const getSliceAsync = vi.fn((index, callback) =>
    callback(
      failedSlice
        ? { status: 'failed', error: { message: 'DO NOT LEAK DOCUMENT CONTENT' } }
        : { status: 'succeeded', value: { index, size: bytes.length, data: bytes } },
    ),
  );
  const getFileAsync = vi.fn((_type, _options, callback) =>
    callback({
      status: 'succeeded',
      value: { size: bytes.length, sliceCount: 1, getSliceAsync, closeAsync },
    }),
  );
  const forbidden = vi.fn(() => {
    throw new Error('Unexpected document/Word access');
  });
  const nativeDocument = { getFileAsync };
  for (const name of ['body', 'getSelection', 'save', 'saveAsync', 'getSelectedDataAsync'])
    Object.defineProperty(nativeDocument, name, { get: forbidden });
  const downloads: Blob[] = [];
  const appendChild = vi.fn();
  const onReady = vi.fn(async () => ({ host, platform: 'PC' }));
  runInNewContext(entryCode, {
    document: {
      querySelector: (name: string) => controls.get(name),
      head: { appendChild },
      body: { appendChild },
      createElement: () => ({ click: vi.fn(), remove: vi.fn() }),
    },
    Office: {
      onReady,
      HostType: { Word: 'Word' },
      FileType: { Compressed: 'compressed' },
      AsyncResultStatus: { Succeeded: 'succeeded' },
      context: { document: nativeDocument },
    },
    Word: { run: forbidden },
    window: { setTimeout, clearTimeout },
    setTimeout,
    clearTimeout,
    queueMicrotask,
    crypto: webcrypto,
    Blob,
    Uint8Array,
    URL: {
      createObjectURL: (blob: Blob) => {
        downloads.push(blob);
        return 'blob:test';
      },
      revokeObjectURL: vi.fn(),
    },
  });
  const control = (name: string) => controls.get('#' + name)!;
  const click = (name: string) => control(name).handlers.click!();
  return {
    control,
    click,
    getFileAsync,
    getSliceAsync,
    closeAsync,
    forbidden,
    downloads,
    onReady,
    appendChild,
  };
}

describe('standalone probe page boundary', () => {
  it('connects without reading content, captures once and exports exact bytes separately from metadata', async () => {
    const view = page();
    await vi.waitFor(() => expect(view.control('capture-package').disabled).toBe(false));
    expect(view.onReady).toHaveBeenCalledTimes(1);
    expect(view.getFileAsync).not.toHaveBeenCalled();
    expect(view.forbidden).not.toHaveBeenCalled();
    expect(view.appendChild).not.toHaveBeenCalled();
    view.click('download-package');
    expect(view.downloads).toHaveLength(0);
    view.click('capture-package');
    view.click('capture-package');
    await vi.waitFor(() => expect(view.control('download-package').disabled).toBe(false));
    expect(view.getFileAsync).toHaveBeenCalledTimes(1);
    expect(view.getSliceAsync).toHaveBeenCalledTimes(1);
    expect(view.closeAsync).toHaveBeenCalledTimes(1);
    expect(view.forbidden).not.toHaveBeenCalled();
    view.click('download-package');
    expect([...new Uint8Array(await view.downloads[0]!.arrayBuffer())]).toEqual(bytes);
    view.click('download-report');
    const report = JSON.parse(await view.downloads[1]!.text());
    expect(report).toMatchObject({
      status: 'captured',
      buildId: 'page-test-build',
      fileSize: bytes.length,
      closeStatus: 'succeeded',
    });
    expect(report).not.toHaveProperty('bytes');
    expect(report.sha256).toMatch(/^[a-f0-9]{64}$/);
  });

  it('leaves capture disabled for another host and performs no document API call', async () => {
    const view = page('Excel');
    await vi.waitFor(() =>
      expect(view.control('probe-status').textContent).toContain('当前宿主不支持'),
    );
    view.click('capture-package');
    expect(view.control('capture-package').disabled).toBe(true);
    expect(view.getFileAsync).not.toHaveBeenCalled();
    expect(view.forbidden).not.toHaveBeenCalled();
  });

  it('offers only metadata after failure and closes the native file', async () => {
    const view = page('Word', true);
    await vi.waitFor(() => expect(view.control('capture-package').disabled).toBe(false));
    view.click('capture-package');
    await vi.waitFor(() => expect(view.control('download-report').disabled).toBe(false));
    expect(view.control('download-package').disabled).toBe(true);
    view.click('download-package');
    expect(view.downloads).toHaveLength(0);
    view.click('download-report');
    const report = await view.downloads[0]!.text();
    expect(JSON.parse(report)).toMatchObject({
      status: 'failed',
      errorCode: 'SLICE_FAILED',
      closeStatus: 'succeeded',
    });
    expect(report).not.toContain('DO NOT LEAK DOCUMENT CONTENT');
    expect(view.closeAsync).toHaveBeenCalledTimes(1);
    view.click('capture-package');
    expect(view.getFileAsync).toHaveBeenCalledTimes(1);
  });
});
