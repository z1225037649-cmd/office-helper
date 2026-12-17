import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { HostAdapter } from '../core/contracts';
import type { WordTemplateDiagnosticCapture } from '../dev/word-template-diagnostic';
import { serializeWordTemplateDiagnostic } from '../dev/word-template-diagnostic';
import { downloadWordTemplateDiagnostic, WordTemplateDiagnostic } from './WordTemplateDiagnostic';

function host(id = 'office', kind = 'text') {
  return {
    info: { id, kind },
    captureWordTemplateReadDiagnostic: vi.fn(),
  } as unknown as HostAdapter;
}

afterEach(() => {
  vi.unstubAllGlobals();
  vi.unstubAllEnvs();
  vi.restoreAllMocks();
});

describe('模板DEV观察面板', () => {
  it('仅DEV Word显示，挂载没有原生读取或自动下载', () => {
    vi.stubEnv('DEV', true);
    const word = host();
    expect(
      renderToStaticMarkup(
        createElement(WordTemplateDiagnostic, {
          host: word,
          busy: false,
          onBusyChange: vi.fn(),
        }),
      ),
    ).toContain('采集模板观察（只读）');
    expect(
      (word as unknown as { captureWordTemplateReadDiagnostic: unknown })
        .captureWordTemplateReadDiagnostic,
    ).not.toHaveBeenCalled();
    for (const other of [host('mock'), host('wps'), host('office', 'sheet')])
      expect(
        renderToStaticMarkup(
          createElement(WordTemplateDiagnostic, {
            host: other,
            busy: false,
            onBusyChange: vi.fn(),
          }),
        ),
      ).toBe('');
    vi.stubEnv('DEV', false);
    expect(
      renderToStaticMarkup(
        createElement(WordTemplateDiagnostic, {
          host: word,
          busy: false,
          onBusyChange: vi.fn(),
        }),
      ),
    ).toBe('');
  });

  it('JSON保留负零数字，合法字符串和对象不能冒充该数值', () => {
    const data = { value: -0, string: '-0', object: { value: '-0' }, array: [0, -0, '"'] };
    const json = serializeWordTemplateDiagnostic(data as unknown as WordTemplateDiagnosticCapture);
    const parsed = JSON.parse(json) as typeof data;
    expect(Object.is(parsed.value, -0)).toBe(true);
    expect(parsed.string).toBe('-0');
    expect(parsed.object).toEqual({ value: '-0' });
    expect(Object.is(parsed.array[0], 0)).toBe(true);
    expect(Object.is(parsed.array[1], -0)).toBe(true);
    expect(parsed.array[2]).toBe('"');
  });

  it('显式本地下载使用有限诊断JSON并释放URL，生产环境不下载', async () => {
    const capture = {
      kind: 'word-template-read-diagnostic',
      value: -0,
    } as unknown as WordTemplateDiagnosticCapture;
    const anchor = { href: '', download: '', click: vi.fn(), remove: vi.fn() };
    const appendChild = vi.fn();
    vi.stubGlobal('document', { createElement: () => anchor, body: { appendChild } });
    const createObjectURL = vi.fn((_blob: Blob) => 'blob:template-read');
    const revokeObjectURL = vi.fn();
    vi.stubGlobal('URL', { createObjectURL, revokeObjectURL });
    const setTimeout = vi.fn();
    vi.stubGlobal('window', { setTimeout });
    vi.stubEnv('DEV', false);
    downloadWordTemplateDiagnostic(host(), capture);
    expect(createObjectURL).not.toHaveBeenCalled();
    vi.stubEnv('DEV', true);
    downloadWordTemplateDiagnostic(host(), capture);
    const blob = createObjectURL.mock.calls[0]![0];
    expect(Object.is(JSON.parse(await blob.text()).value, -0)).toBe(true);
    expect(anchor.download).toBe('word-template-read-diagnostic.json');
    expect(anchor.click).toHaveBeenCalledOnce();
    expect(anchor.remove).toHaveBeenCalledOnce();
    expect(appendChild).toHaveBeenCalledWith(anchor);
    (setTimeout.mock.calls[0]![0] as () => void)();
    expect(revokeObjectURL).toHaveBeenCalledWith('blob:template-read');
  });
});
