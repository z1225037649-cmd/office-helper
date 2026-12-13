import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { HostAdapter, WordBodyOoxmlDiagnosticCapture } from '../core/contracts';
import { createBodyOoxmlDiagnosticCapture } from '../adapters/office/body-ooxml-diagnostic';
import { downloadWordBodyOoxml, WordBodyDiagnostic } from './WordBodyDiagnostic';

const host = (id: 'office' | 'mock' | 'wps' = 'office', kind: 'text' | 'sheet' = 'text') =>
  ({
    info: { id, kind },
    captureWordBodyOoxmlDiagnostic: vi.fn(),
  }) as unknown as HostAdapter;

afterEach(() => {
  vi.unstubAllGlobals();
  vi.unstubAllEnvs();
  vi.restoreAllMocks();
});

describe('DEV Word 正文诊断入口及显式下载', () => {
  it('仅在 DEV Office Word 中显示手动采集按钮，挂载时不读取文档', () => {
    vi.stubEnv('DEV', true);
    const word = host();
    const markup = renderToStaticMarkup(
      createElement(WordBodyDiagnostic, { host: word, busy: false, onBusyChange: vi.fn() }),
    );
    expect(markup).toContain('采集正文 OOXML（只读）');
    expect(markup).not.toContain('下载原始 OOXML');
    expect(word.captureWordBodyOoxmlDiagnostic).not.toHaveBeenCalled();
    for (const other of [host('mock'), host('wps'), host('office', 'sheet')]) {
      expect(
        renderToStaticMarkup(
          createElement(WordBodyDiagnostic, { host: other, busy: false, onBusyChange: vi.fn() }),
        ),
      ).toBe('');
    }
    vi.stubEnv('DEV', false);
    expect(
      renderToStaticMarkup(
        createElement(WordBodyDiagnostic, { host: word, busy: false, onBusyChange: vi.fn() }),
      ),
    ).toBe('');
  });

  it('只通过本地 Blob 原样下载，不把原串放进 DOM 或 URL，并释放对象 URL', async () => {
    vi.stubEnv('DEV', true);
    const raw = '\uFEFF<?xml version="1.0"?>\r\n<private>正文 &amp; text</private>\r\n';
    const capture = createBodyOoxmlDiagnosticCapture(raw);
    const anchor = { href: '', download: '', click: vi.fn(), remove: vi.fn() };
    const appendChild = vi.fn();
    const createElement = vi.fn(() => anchor);
    vi.stubGlobal('document', { createElement, body: { appendChild } });
    const createObjectURL = vi.fn((_blob: Blob) => 'blob:local-diagnostic');
    const revokeObjectURL = vi.fn();
    vi.stubGlobal('URL', { createObjectURL, revokeObjectURL });
    const setTimeout = vi.fn();
    vi.stubGlobal('window', { setTimeout });

    downloadWordBodyOoxml(host(), capture);

    const blob = createObjectURL.mock.calls[0]?.[0] as unknown as Blob;
    // Blob.text strips an existing UTF-8 BOM; compare bytes to preserve the native string exactly.
    expect(new Uint8Array(await blob.arrayBuffer())).toEqual(new TextEncoder().encode(raw));
    expect(blob.type).toBe('application/xml;charset=utf-8');
    expect(createElement).toHaveBeenCalledWith('a');
    expect(anchor.href).toBe('blob:local-diagnostic');
    expect(anchor.download).toBe('word-body-ooxml.xml');
    expect(anchor.click).toHaveBeenCalledOnce();
    expect(anchor.remove).toHaveBeenCalledOnce();
    expect(appendChild).toHaveBeenCalledWith(anchor);
    expect(JSON.stringify(anchor)).not.toContain('private');
    expect(setTimeout).toHaveBeenCalledWith(expect.any(Function), 1000);
    const release = setTimeout.mock.calls[0]?.[0] as () => void;
    release();
    expect(revokeObjectURL).toHaveBeenCalledWith('blob:local-diagnostic');
  });

  it('生产、其他宿主或超限结果不会创建下载', () => {
    const createObjectURL = vi.fn();
    vi.stubGlobal('URL', { createObjectURL });
    const capture = { rawOoxml: '<private/>' } as WordBodyOoxmlDiagnosticCapture;
    vi.stubEnv('DEV', false);
    downloadWordBodyOoxml(host(), capture);
    vi.stubEnv('DEV', true);
    downloadWordBodyOoxml(host('wps'), capture);
    downloadWordBodyOoxml(host('mock'), capture);
    downloadWordBodyOoxml(host('office', 'sheet'), capture);
    downloadWordBodyOoxml(host(), { ...capture, rawOoxml: null });
    expect(createObjectURL).not.toHaveBeenCalled();
  });
});
