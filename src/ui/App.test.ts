import { createElement } from 'react';
import { act } from 'react';
import { parseHTML } from 'linkedom';
import { renderToStaticMarkup } from 'react-dom/server';
import { createRoot, type Root } from 'react-dom/client';
import { describe, expect, it, vi } from 'vitest';
import { MockAdapter } from '../adapters/mock/adapter';
import { createRuntime } from '../app/runtime';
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
        await act(async () => {
          Array.from(document.querySelectorAll('button'))
            .find((item) => item.textContent?.includes(tool.button))!
            .click();
          for (let attempt = 0; !document.querySelector(tool.selector) && attempt < 50; attempt++)
            await new Promise((resolve) => setTimeout(resolve, 0));
        });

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
