import { act, createElement, createRef } from 'react';
import type { Root } from 'react-dom/client';
import { parseHTML } from 'linkedom';
import { afterAll, afterEach, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest';
import { CommandInput } from './CommandInput';

describe('WPS command input focus policy', () => {
  const dom = parseHTML('<html><head></head><body><main></main></body></html>');
  let createRoot: typeof import('react-dom/client').createRoot;
  let root: Root;
  let active: Element | null;
  let focused: boolean;
  let acceptsFocus: boolean;
  let visibility: DocumentVisibilityState;
  const inputRef = createRef<HTMLInputElement>();
  const onChange = vi.fn();
  const onSubmit = vi.fn();

  beforeAll(async () => {
    vi.stubGlobal('window', dom);
    vi.stubGlobal('document', dom.document);
    vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
    // Linkedom has no focus model. Stub only that browser capability; input,
    // keyboard, composition and submit events still pass through React DOM.
    Object.defineProperty(document, 'activeElement', { configurable: true, get: () => active });
    Object.defineProperty(document, 'hasFocus', { configurable: true, value: () => focused });
    Object.defineProperty(document, 'visibilityState', {
      configurable: true,
      get: () => visibility,
    });
    Object.defineProperty(document, 'oninput', { configurable: true, value: null });
    Object.defineProperty(dom, 'CompositionEvent', { configurable: true, value: dom.Event });
    Object.defineProperty(dom, 'focus', { configurable: true, value: vi.fn() });
    ({ createRoot } = await import('react-dom/client'));
  });

  beforeEach(() => {
    document.body.innerHTML = '<main></main>';
    active = document.body;
    focused = true;
    acceptsFocus = true;
    visibility = 'visible';
    onChange.mockClear();
    onSubmit.mockClear();
    vi.spyOn(dom.HTMLElement.prototype, 'focus').mockImplementation(function (this: HTMLElement) {
      if (acceptsFocus) active = this;
    });
    root = createRoot(document.querySelector('main')!);
    render();
  });

  afterEach(() => {
    act(() => root.unmount());
    vi.restoreAllMocks();
  });
  afterAll(() => vi.unstubAllGlobals());

  function render(options: { busy?: boolean; protectFocus?: boolean; value?: string } = {}) {
    act(() =>
      root.render(
        createElement(CommandInput, {
          value: '清理空格',
          busy: false,
          protectFocus: true,
          placeholder: '输入指令',
          inputRef,
          onChange,
          onSubmit,
          ...options,
        }),
      ),
    );
  }
  function input() {
    return inputRef.current!;
  }
  function unlock() {
    act(() => document.querySelector<HTMLButtonElement>('button[type=button]')!.click());
  }
  function event(target: EventTarget, type: string, properties: Record<string, unknown> = {}) {
    const native = new dom.Event(type, { bubbles: true, cancelable: true });
    Object.assign(native, properties);
    act(() => target.dispatchEvent(native));
    return native;
  }
  function type(value: string) {
    // Use the native setter so React can observe a browser-originated change.
    Object.getOwnPropertyDescriptor(dom.HTMLInputElement.prototype, 'value')!.set!.call(
      input(),
      value,
    );
    event(input(), 'input');
  }
  function submit(submitter: HTMLButtonElement | null = null) {
    event(document.querySelector('form')!, 'submit', { submitter });
  }

  it('starts locked and only enables typing after a click obtains DOM and window focus', () => {
    expect(
      input()
        .getAttributeNames()
        .some((name) => name.toLowerCase() === 'readonly'),
    ).toBe(true);
    acceptsFocus = false;
    unlock();
    expect(
      input()
        .getAttributeNames()
        .some((name) => name.toLowerCase() === 'readonly'),
    ).toBe(true);
    expect(document.querySelector('[role=status]')!.textContent).toContain('未取得输入框焦点');
    acceptsFocus = true;
    focused = false;
    unlock();
    expect(
      input()
        .getAttributeNames()
        .some((name) => name.toLowerCase() === 'readonly'),
    ).toBe(true);
    focused = true;
    unlock();
    expect(active).toBe(input());
    expect(
      input()
        .getAttributeNames()
        .some((name) => name.toLowerCase() === 'readonly'),
    ).toBe(false);
    type('统一字号');
    expect(onChange).toHaveBeenCalledExactlyOnceWith('统一字号');
  });

  it.each(['input', 'window', 'hidden', 'busy'])(
    'relocks after %s loses the input context',
    (reason) => {
      unlock();
      expect(
        input()
          .getAttributeNames()
          .some((name) => name.toLowerCase() === 'readonly'),
      ).toBe(false);
      if (reason === 'input') {
        active = document.body;
        event(input(), 'focusout');
      }
      if (reason === 'window') {
        focused = false;
        event(window, 'blur');
      }
      if (reason === 'hidden') {
        visibility = 'hidden';
        event(document, 'visibilitychange');
      }
      if (reason === 'busy') {
        render({ busy: true });
        render();
      }
      expect(
        input()
          .getAttributeNames()
          .some((name) => name.toLowerCase() === 'readonly'),
      ).toBe(true);
    },
  );

  it('rejects a late change after native focus was lost even before the blur event', () => {
    unlock();
    focused = false;
    type('不应接收');
    expect(onChange).not.toHaveBeenCalled();
    expect(
      input()
        .getAttributeNames()
        .some((name) => name.toLowerCase() === 'readonly'),
    ).toBe(true);
  });

  it.each(['blur', 'lost window', 'lost input', 'hidden page'])(
    'blocks late paste and Enter after %s until an explicit click',
    (reason) => {
      unlock();
      if (reason === 'blur') event(window, 'blur');
      if (reason === 'lost window') focused = false;
      if (reason === 'lost input') active = document.body;
      if (reason === 'hidden page') visibility = 'hidden';
      const button = document.querySelector<HTMLButtonElement>('button[type=submit]')!;
      expect(event(input(), 'keydown', { key: 'Enter', keyCode: 13 }).defaultPrevented).toBe(true);
      // Implicit submit can identify the default button even when it does not have focus.
      submit(button);
      expect(onSubmit).not.toHaveBeenCalled();
      expect(event(input(), 'paste').defaultPrevented).toBe(true);
      type('过期的粘贴');
      expect(onChange).not.toHaveBeenCalled();
      visibility = 'visible';
      focused = true;
      active = input();
      expect(event(input(), 'paste').defaultPrevented).toBe(true);
      unlock();
      expect(event(input(), 'paste').defaultPrevented).toBe(false);
      type('粘贴后的命令');
      expect(onChange).toHaveBeenCalledExactlyOnceWith('粘贴后的命令');
    },
  );

  it('allows one ordinary Enter and an explicit submit button click after input blur', () => {
    unlock();
    const button = document.querySelector<HTMLButtonElement>('button[type=submit]')!;
    expect(event(input(), 'keydown', { key: 'Enter', keyCode: 13 }).defaultPrevented).toBe(false);
    submit(button);
    expect(onSubmit).toHaveBeenCalledOnce();
    active = button;
    event(input(), 'focusout');
    submit(button);
    expect(onSubmit).toHaveBeenCalledTimes(2);
    focused = false;
    submit(button);
    expect(onSubmit).toHaveBeenCalledTimes(2);
  });

  it('does not submit Enter while a Chinese IME is composing', () => {
    unlock();
    event(input(), 'compositionstart', { data: '' });
    expect(event(input(), 'keydown', { key: 'Enter', keyCode: 13 }).defaultPrevented).toBe(true);
    submit();
    expect(onSubmit).not.toHaveBeenCalled();
    event(input(), 'compositionend', { data: '清理' });
    expect(
      event(input(), 'keydown', { key: 'Enter', keyCode: 13, isComposing: true }).defaultPrevented,
    ).toBe(true);
    // Some WebViews end composition before dispatching its last Enter.
    expect(event(input(), 'keydown', { key: 'Enter', keyCode: 229 }).defaultPrevented).toBe(true);
    expect(event(input(), 'keydown', { key: 'Enter', keyCode: 13 }).defaultPrevented).toBe(false);
    submit();
    expect(onSubmit).toHaveBeenCalledOnce();
  });

  it('submits an existing command and blocks empty or busy submission', () => {
    unlock();
    submit();
    expect(onSubmit).toHaveBeenCalledOnce();
    render({ busy: true });
    submit();
    render({ value: '  ' });
    submit();
    expect(onSubmit).toHaveBeenCalledOnce();
  });

  it('keeps demo input editable without the WPS click step', () => {
    render({ protectFocus: false });
    expect(
      input()
        .getAttributeNames()
        .some((name) => name.toLowerCase() === 'readonly'),
    ).toBe(false);
    expect(document.querySelector('[role=status]')).toBeNull();
    type('算一下合计');
    expect(onChange).toHaveBeenCalledExactlyOnceWith('算一下合计');
  });
});
