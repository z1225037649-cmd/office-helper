import { createElement } from 'react';
import { act } from 'react';
import { parseHTML } from 'linkedom';
import { renderToStaticMarkup } from 'react-dom/server';
import { createRoot, type Root } from 'react-dom/client';
import { describe, expect, it, vi } from 'vitest';
import { MockAdapter } from '../adapters/mock/adapter';
import { createRuntime } from '../app/runtime';
import type { HostAdapter, SelectionSnapshot } from '../core/contracts';
import { saveWorkflow } from '../services/workflows';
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
      const scroll = vi.fn();
      Object.defineProperty(window.HTMLElement.prototype, 'scrollIntoView', {
        configurable: true,
        value: scroll,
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
        expect(scroll).toHaveBeenCalledTimes(reason === 'uninterrupted' ? 1 : 0);
      } finally {
        await act(async () => root.unmount());
        focus.mockRestore();
        Reflect.deleteProperty(window.HTMLElement.prototype, 'scrollIntoView');
        vi.unstubAllGlobals();
      }
    },
  );

  it('keeps a failed workflow draft on its original workbook, sheet and range', async () => {
    const window = parseHTML('<html><head></head><body><main></main></body></html>');
    const store = new Map<string, string>();
    const storage = {
      getItem: (key: string) => store.get(key) ?? null,
      setItem: (key: string, value: string) => void store.set(key, value),
    };
    saveWorkflow(storage, '处理费用', '清洗金额，然后自动调整列宽');
    vi.stubGlobal('window', window);
    vi.stubGlobal('document', window.document);
    vi.stubGlobal('localStorage', storage);
    vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
    Object.defineProperty(document, 'hasFocus', { value: () => true });
    Object.defineProperty(window.HTMLElement.prototype, 'scrollIntoView', {
      configurable: true,
      value: vi.fn(),
    });
    const host: HostAdapter = new MockAdapter('sheet');
    host.info.id = 'wps';
    const original = {
      ...(await host.readSelection({ includeSheetWriteState: true })),
      targetId: '费用表!$B$2:$B$5',
      targetLabel: '$B$2:$B$5',
    };
    let current = original;
    host.readSelectionSummary = async () => ({
      documentName: current.documentName,
      targetId: current.targetId,
    });
    host.readSelection = async () => structuredClone(current);
    const apply = vi.spyOn(host, 'apply');
    const root = createRoot(document.querySelector('main')!);
    const click = async (selector: string) => {
      const button = document.querySelector<HTMLButtonElement>(selector);
      expect(button, document.querySelector('.error-card')?.textContent ?? selector).toBeTruthy();
      await act(async () => button!.click());
    };
    try {
      await act(async () =>
        root.render(
          createElement(App, { runtime: createRuntime(host), onDemoSwitch: () => undefined }),
        ),
      );
      await click('[aria-label="直接复用：处理费用"]');
      expect(document.querySelector('[aria-label="分步处理"]')?.textContent).toContain('共 2 步');
      const submit = async () => {
        await act(async () => {
          document
            .querySelector('form.feature-form')!
            .dispatchEvent(new window.Event('submit', { bubbles: true, cancelable: true }));
        });
      };
      const target = '活动费用.xlsx · 费用表!$B$2:$B$5';
      expect.soft(document.querySelector('.form-target')?.textContent).toBe(target);
      await submit();
      expect.soft(document.querySelector('.preview-target')?.textContent).toBe(target);
      current = { ...original, documentId: 'other-book' };
      await click('.preview-card .primary-button');
      for (const other of [
        current,
        { ...original, sheetInstanceId: 'same-name-copy' },
        {
          ...original,
          targetId: '其他表!$B$2:$B$5',
          sheetWrite: { ...original.sheetWrite!, sheetName: '其他表' },
        },
        { ...original, targetId: '费用表!$C$2:$C$5', targetLabel: '$C$2:$C$5' },
      ]) {
        current = other;
        await click('.error-card button');
        expect(!!document.querySelector('form.feature-form')).toBe(false);
        expect(document.querySelector('.error-card')?.textContent).toContain('请切回');
      }
      current = { ...original, revision: 'edited' };
      await click('.error-card button');
      expect(document.querySelector('.form-target')?.textContent).toBe(target);
      await submit();
      expect(document.querySelector('.preview-target')?.textContent).toBe(target);
      expect(apply).not.toHaveBeenCalled();
    } finally {
      await act(async () => root.unmount());
      Reflect.deleteProperty(window.HTMLElement.prototype, 'scrollIntoView');
      vi.unstubAllGlobals();
    }
  });

  it.each(['selection', 'document'])(
    'only requires the original text range when reopening a selection PDF draft (%s)',
    async (scope) => {
      const window = parseHTML('<html><head></head><body><main></main></body></html>');
      vi.stubGlobal('window', window);
      vi.stubGlobal('document', window.document);
      vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
      Object.defineProperty(document, 'hasFocus', { value: () => true });
      Object.defineProperty(window.HTMLElement.prototype, 'scrollIntoView', {
        configurable: true,
        value: vi.fn(),
      });
      const host = new MockAdapter('text');
      host.info.id = 'wps';
      const original = { ...(await host.readSelection()), targetId: '0:6' };
      let current = original;
      host.readSelection = async () => structuredClone(current);
      const apply = vi.spyOn(host, 'apply');
      const root = createRoot(document.querySelector('main')!);
      const click = async (selector: string) => {
        const button = document.querySelector<HTMLButtonElement>(selector);
        expect(button, selector).toBeTruthy();
        await act(async () => button!.click());
      };
      const submit = async () => {
        await act(async () => {
          document
            .querySelector('form.feature-form')!
            .dispatchEvent(new window.Event('submit', { bubbles: true, cancelable: true }));
        });
      };
      try {
        await act(async () =>
          root.render(
            createElement(App, { runtime: createRuntime(host), onDemoSwitch: () => undefined }),
          ),
        );
        await click('button[aria-label="保存成 PDF"]');
        if (scope === 'selection') {
          const select = document.querySelector<HTMLSelectElement>('form.feature-form select')!;
          select.querySelector<HTMLOptionElement>('option[value="selection"]')!.selected = true;
          act(() => select.dispatchEvent(new window.Event('change', { bubbles: true })));
        }
        await submit();
        const expectedScope = scope === 'selection' ? '仅当前选区「通知标题」' : '整份文档';
        expect(document.querySelector('.preview-card')?.textContent).toContain(expectedScope);
        current = { ...original, targetId: '20:26' };
        await click('.preview-card .primary-button');
        if (scope === 'selection') {
          for (const other of [current, { ...original, text: '另一活动通知' }]) {
            current = other;
            await click('.error-card button');
            expect(document.querySelector('form.feature-form')).toBeNull();
            expect(document.querySelector('.error-card')?.textContent).toContain('选中原文字区域');
          }
          current = original;
        }
        await click('.error-card button');
        expect(document.querySelector('form.feature-form')).not.toBeNull();
        await submit();
        expect(document.querySelector('.preview-card')?.textContent).toContain(expectedScope);
        expect(apply).not.toHaveBeenCalled();
      } finally {
        await act(async () => root.unmount());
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
