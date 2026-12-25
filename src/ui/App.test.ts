import { createElement } from 'react';
import { act } from 'react';
import { parseHTML } from 'linkedom';
import { renderToStaticMarkup } from 'react-dom/server';
import { createRoot, type Root } from 'react-dom/client';
import { describe, expect, it, vi } from 'vitest';
import { MockAdapter } from '../adapters/mock/adapter';
import { createRuntime } from '../app/runtime';
import type { HostAdapter, SelectionSnapshot } from '../core/contracts';
import { App } from './App';

describe('App', () => {
  it('does not render speech input and keeps local image/PDF recognition tools', () => {
    const markup = renderToStaticMarkup(
      createElement(App, {
        runtime: createRuntime(new MockAdapter()),
        onDemoSwitch: () => undefined,
      }),
    );

    expect(markup).not.toMatch(/语音输入|停止录音|下载中文语音包/u);
    expect(markup).toContain('PDF、图片识别与文件处理');
  });

  it.each(['uninterrupted', 'return to WPS', 'another control'])(
    'only focuses a delayed preview while the request still owns focus (%s)',
    async (reason) => {
      const window = parseHTML('<html><head></head><body><main></main></body></html>');
      vi.stubGlobal('window', window);
      vi.stubGlobal('document', window.document);
      vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
      let active: Element = document.body;
      Object.defineProperty(document, 'activeElement', { get: () => active });
      Object.defineProperty(document, 'hasFocus', { value: () => true });
      Object.defineProperty(window.HTMLElement.prototype, 'scrollIntoView', {
        configurable: true,
        value: vi.fn(),
      });
      const focus = vi.spyOn(window.HTMLElement.prototype, 'focus').mockImplementation(function (
        this: HTMLElement,
      ) {
        active = this;
      });
      const host: HostAdapter = new MockAdapter('sheet');
      host.info.id = 'wps';
      const selection = await host.readSelection();
      host.readSelectionSummary = vi.fn(async () => ({
        documentName: selection.documentName,
        targetId: selection.targetId,
      }));
      let finish!: (selection: SelectionSnapshot) => void;
      const pending = new Promise<SelectionSnapshot>((resolve) => (finish = resolve));
      const read = vi.spyOn(host, 'readSelection').mockReturnValueOnce(pending);
      const root: Root = createRoot(document.querySelector('main')!);
      try {
        await act(async () =>
          root.render(
            createElement(App, { runtime: createRuntime(host), onDemoSwitch: () => undefined }),
          ),
        );
        expect(read).not.toHaveBeenCalled();
        const open = document.querySelector<HTMLButtonElement>(
          '.quick-feature[aria-label="查看选区"]',
        )!;
        open.focus();
        act(() => open.click());
        expect(read).toHaveBeenCalledOnce();
        if (reason === 'return to WPS') {
          act(() => window.dispatchEvent(new window.Event('blur')));
          act(() => window.dispatchEvent(new window.Event('focus')));
        }
        if (reason === 'another control') {
          const search = document.querySelector<HTMLInputElement>('input[type=search]')!;
          search.focus();
        }
        const previous = active;
        await act(async () => finish(selection));
        const preview = document.querySelector('.preview-card h2');
        expect(preview).not.toBeNull();
        expect(active === (reason === 'uninterrupted' ? preview : previous)).toBe(true);
      } finally {
        await act(async () => root.unmount());
        focus.mockRestore();
        Reflect.deleteProperty(window.HTMLElement.prototype, 'scrollIntoView');
        vi.unstubAllGlobals();
      }
    },
  );

  it('loads each document tool only on request and immediately expands its original details', async () => {
    const window = parseHTML('<html><head></head><body><main></main></body></html>');
    const values = new Map<string, string>();
    vi.stubGlobal('window', window);
    vi.stubGlobal('document', window.document);
    Object.defineProperty(document, 'hasFocus', { value: () => true });
    const focus = vi.spyOn(window.HTMLElement.prototype, 'focus');
    vi.stubGlobal('localStorage', {
      getItem: (key: string) => values.get(key) ?? null,
      setItem: (key: string, value: string) => values.set(key, value),
      removeItem: (key: string) => values.delete(key),
    });
    vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
    const root: Root = createRoot(document.querySelector('main')!);

    try {
      await act(async () => {
        root.render(
          createElement(App, {
            runtime: createRuntime(new MockAdapter()),
            onDemoSwitch: () => undefined,
          }),
        );
      });

      expect(document.querySelector('.word-tools')).toBeNull();
      expect(document.querySelector('.bid-tools')).toBeNull();
      expect(document.querySelector('.document-template-tool')).toBeNull();

      const tools = [
        { button: 'Word 文档工具', selector: '.word-tools' },
        { button: '标书核对与响应表', selector: '.bid-tools.feature-form' },
        { button: 'DOCX 模板工具', selector: '.document-template-tool' },
      ];
      for (const [index, tool] of tools.entries()) {
        act(() => {
          Array.from(document.querySelectorAll('button'))
            .find((item) => item.textContent?.includes(tool.button))!
            .click();
        });
        // Flushing the click starts the lazy import. Wait for its module graph
        // and React's Suspense update, including on a cold parallel test run.
        await act(async () => vi.dynamicImportSettled());

        const details = document.querySelector<HTMLDetailsElement>(tool.selector);
        expect(details, `${tool.button} mounts after its own click`).toBeTruthy();
        expect(details!.open, `${tool.button} opens after its own click`).toBe(true);
        expect(focus.mock.contexts.at(-1) === details!.querySelector('summary')).toBe(true);
        for (const unopened of tools.slice(index + 1))
          expect(
            document.querySelector(unopened.selector),
            `${unopened.button} stays unloaded`,
          ).toBeNull();
      }
    } finally {
      await act(async () => root.unmount());
      focus.mockRestore();
      vi.unstubAllGlobals();
    }
  });
});
