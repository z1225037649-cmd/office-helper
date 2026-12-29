import { act, createElement, Fragment, type ComponentType } from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { parseHTML } from 'linkedom';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { RetryablePanel } from './RetryablePanel';

describe('lazy panel recovery and focus', () => {
  let dom: ReturnType<typeof parseHTML>;
  let root: Root;
  let active: Element | null;
  let focused: boolean;
  let visibility: DocumentVisibilityState;

  beforeEach(() => {
    dom = parseHTML('<html><head></head><body><input id=outside><main></main></body></html>');
    vi.stubGlobal('window', dom);
    vi.stubGlobal('document', dom.document);
    vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
    active = document.body;
    focused = true;
    visibility = 'visible';
    Object.defineProperty(document, 'activeElement', { configurable: true, get: () => active });
    Object.defineProperty(document, 'hasFocus', { configurable: true, value: () => focused });
    Object.defineProperty(document, 'visibilityState', {
      configurable: true,
      get: () => visibility,
    });
    vi.spyOn(dom.HTMLElement.prototype, 'focus').mockImplementation(function (this: HTMLElement) {
      active = this;
    });
    root = createRoot(document.querySelector('main')!);
  });
  afterEach(() => {
    act(() => root.unmount());
    vi.restoreAllMocks();
    vi.unstubAllGlobals();
  });

  function deferredPanel() {
    let resolve!: (value: { default: ComponentType<object> }) => void;
    let reject!: (reason: Error) => void;
    const promise = new Promise<{ default: ComponentType<object> }>((yes, no) => {
      resolve = yes;
      reject = no;
    });
    return { resolve, reject, promise };
  }
  const panel = () => createElement('section', { id: 'loaded-tool' }, '工具已加载');
  async function mount(
    load: () => Promise<{ default: ComponentType<object> }>,
    focusOnMount = true,
  ) {
    await act(async () =>
      root.render(
        createElement(RetryablePanel, {
          load,
          panelProps: {},
          loadingLabel: '加载中',
          focusSelector: '#loaded-tool',
          focusOnMount,
        }),
      ),
    );
  }
  function event(target: EventTarget, type: string) {
    act(() => target.dispatchEvent(new dom.Event(type, { bubbles: true })));
  }

  it('focuses the opened tool after its requested load finishes', async () => {
    const pending = deferredPanel();
    await mount(() => pending.promise);
    expect(document.querySelector('main')!.textContent).toBe('加载中');
    await act(async () => pending.resolve({ default: panel }));
    expect(active).toBe(document.querySelector('#loaded-tool'));
    expect(document.querySelector<HTMLElement>('#loaded-tool')!.tabIndex).toBe(-1);
  });

  it('leaves initial focus to the parent when a nested tool loads', async () => {
    await mount(async () => ({ default: panel }), false);
    expect(document.querySelector('#loaded-tool')).not.toBeNull();
    expect(active).toBe(document.body);
  });

  it('does not treat an already focused input as the trigger of a delayed panel mount', async () => {
    // A details toggle may reach React after the user already moved to another control.
    const pending = deferredPanel();
    const outside = document.querySelector<HTMLInputElement>('#outside')!;
    outside.focus();
    await mount(() => pending.promise);
    await act(async () => pending.resolve({ default: panel }));
    expect(active).toBe(outside);
  });

  it('does not restore focus when the pane was already inactive at mount', async () => {
    const pending = deferredPanel();
    focused = false;
    await mount(() => pending.promise);
    focused = true;
    await act(async () => pending.resolve({ default: panel }));
    expect(active).toBe(document.body);
  });

  it('does not steal focus when the user returned to WPS during a retry', async () => {
    vi.spyOn(console, 'error').mockImplementation(() => undefined);
    const failed = deferredPanel();
    const retry = deferredPanel();
    const load = vi.fn().mockReturnValueOnce(failed.promise).mockReturnValueOnce(retry.promise);
    await mount(load);
    await act(async () => failed.reject(new Error('test import failure')));
    const button = document.querySelector<HTMLButtonElement>('[role=alert] button')!;
    button.focus();
    act(() => button.click());
    active = document.body;
    focused = false;
    event(window, 'blur');
    focused = true;
    await act(async () => retry.resolve({ default: panel }));
    expect(document.querySelector('#loaded-tool')).not.toBeNull();
    expect(active).toBe(document.body);
  });

  it.each(['other input', 'window blur', 'hidden page'])(
    'does not steal focus after %s while loading',
    async (reason) => {
      const pending = deferredPanel();
      await mount(() => pending.promise);
      const outside = document.querySelector<HTMLInputElement>('#outside')!;
      if (reason === 'other input') {
        outside.focus();
        event(outside, 'focusin');
      }
      if (reason === 'window blur') {
        focused = false;
        event(window, 'blur');
        focused = true;
      }
      if (reason === 'hidden page') {
        visibility = 'hidden';
        event(document, 'visibilitychange');
        visibility = 'visible';
      }
      const before = active;
      await act(async () => pending.resolve({ default: panel }));
      expect(document.querySelector('#loaded-tool')).not.toBeNull();
      expect(active).toBe(before);
    },
  );

  it('keeps a failed tool local and retries with a fresh import and restored focus', async () => {
    vi.spyOn(console, 'error').mockImplementation(() => undefined);
    const failed = deferredPanel();
    const retry = deferredPanel();
    const load = vi.fn().mockReturnValueOnce(failed.promise).mockReturnValueOnce(retry.promise);
    const otherAction = vi.fn();
    await act(async () =>
      root.render(
        createElement(
          Fragment,
          null,
          createElement('button', { id: 'other-tool', onClick: otherAction }, '其他工具'),
          createElement(RetryablePanel, {
            load,
            panelProps: {},
            loadingLabel: '加载中',
            focusSelector: '#loaded-tool',
          }),
        ),
      ),
    );
    await act(async () => failed.reject(new Error('test import failure')));
    expect(document.querySelector('[role=alert]')!.textContent).toContain('工具暂时无法加载');
    act(() => document.querySelector<HTMLButtonElement>('#other-tool')!.click());
    expect(otherAction).toHaveBeenCalledOnce();
    const button = document.querySelector<HTMLButtonElement>('[role=alert] button')!;
    button.focus();
    act(() => button.click());
    active = document.body; // Removing the retry button returns browser focus to body.
    await act(async () => retry.resolve({ default: panel }));
    expect(load).toHaveBeenCalledTimes(2);
    expect(document.querySelector('[role=alert]')).toBeNull();
    expect(active).toBe(document.querySelector('#loaded-tool'));
  });
});
