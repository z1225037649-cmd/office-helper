import { readFileSync } from 'node:fs';
import { runInNewContext } from 'node:vm';
import { DOMParser } from '@xmldom/xmldom';
import { describe, expect, it, vi } from 'vitest';

const origin = 'http://127.0.0.1:18765';
function load(entry, app, wps) {
  const read = (file) =>
    readFileSync(new URL(`../../public/wps/${entry}/${file}`, import.meta.url), 'utf8');
  const window = {
    location: { origin, pathname: `/wps/${entry}/`, search: '?host=mock&kind=wrong' },
    Application: app,
    wps,
    alert: vi.fn(),
    confirm: vi.fn(() => true),
  };
  runInNewContext(read('main.js'), { window });
  const ribbon = new DOMParser().parseFromString(read('ribbon.xml'), 'application/xml');
  const buttons = Array.from(ribbon.getElementsByTagName('button'));
  const click = (label) => {
    const button = buttons.find((item) => item.getAttribute('label') === label);
    return window[button.getAttribute('onAction')]();
  };
  return { window, open: () => click('帮我一下'), reload: () => click('重新加载窗格') };
}

describe('WPS helper pane recovery', () => {
  it.each([
    ['writer', 'text'],
    ['sheet', 'sheet'],
  ])('keeps drafts on reopen and on cancellation in %s', (entry, kind) => {
    const pane = { Visible: false, draft: ['待核对'], Navigate: vi.fn() };
    const create = vi.fn(() => pane);
    const { window, open, reload } = load(entry, {
      ActiveWorkbook: entry === 'writer' ? {} : undefined,
      CreateTaskPane: create,
    });
    expect(window.OnAddinLoad()).toBe(true);
    expect(create).not.toHaveBeenCalled();
    const url = `${origin}/?host=wps&kind=${kind}`;
    expect(open()).toBe(true);
    expect(create).toHaveBeenCalledExactlyOnceWith(url);
    pane.Visible = false;
    pane.Width = 490;
    expect(open()).toBe(true);
    expect(window.confirm).not.toHaveBeenCalled();
    window.confirm.mockReturnValueOnce(false);
    expect(reload()).toBe(false);
    expect(pane).toMatchObject({ Visible: true, Width: 490, draft: ['待核对'] });
    expect(pane.Navigate).not.toHaveBeenCalled();
    expect(reload()).toBe(true);
    expect(pane.Navigate).toHaveBeenCalledExactlyOnceWith(url);
    expect(create).toHaveBeenCalledOnce();
  });

  it.each([0, 'writer-2'])('can recover a delayed %s handle on the other bridge', (id) => {
    const pane = { Navigate: vi.fn() };
    const lookup = vi.fn().mockReturnValueOnce(undefined).mockReturnValue(pane);
    const create = vi.fn(() => id);
    const { window, open, reload } = load(
      'writer',
      { CreateTaskPane: create },
      { GetTaskPane: lookup },
    );
    expect(open()).toBe(false);
    expect(window.alert).toHaveBeenCalledOnce();
    expect(reload()).toBe(true);
    expect(lookup).toHaveBeenLastCalledWith(id);
    expect(pane.Navigate).toHaveBeenCalledExactlyOnceWith(`${origin}/?host=wps&kind=text`);
    expect(pane.Visible).toBe(true);
    expect(create).toHaveBeenCalledOnce();
  });

  it.each(['writer', 'sheet'])('reopens the current wrapper for a retained %s handle', (entry) => {
    const stale = { Visible: false, Navigate: vi.fn() };
    const current = { Visible: false, Navigate: vi.fn() };
    const create = vi.fn(() => 0);
    const lookup = vi.fn().mockReturnValueOnce(stale).mockReturnValue(current);
    const { window, open, reload } = load(
      entry,
      { CreateTaskPane: create },
      { GetTaskPane: lookup },
    );
    expect(open()).toBe(true);
    stale.Visible = false;
    const other = vi.fn(() => stale);
    window.wps = { GetTaskPane: other };
    expect(open()).toBe(true);
    expect(current.Visible).toBe(true);
    expect(stale.Visible).toBe(false);
    lookup.mockReturnValueOnce(undefined);
    expect(reload()).toBe(false);
    expect(window.confirm).not.toHaveBeenCalled();
    expect(current.Navigate).not.toHaveBeenCalled();
    expect(reload()).toBe(true);
    expect(current.Navigate).toHaveBeenCalledOnce();
    expect(stale.Navigate).not.toHaveBeenCalled();
    expect(other).not.toHaveBeenCalled();
    expect(create).toHaveBeenCalledOnce();
  });

  it('does not reenter on creation or confirmation', () => {
    const pane = { Navigate: vi.fn() };
    const nested = [];
    const create = vi.fn(() => {
      nested.push(open());
      return pane;
    });
    const { window, open, reload } = load('sheet', {}, { CreateTaskPane: create });
    window.confirm.mockImplementation(() => {
      nested.push(reload());
      return true;
    });
    expect(reload()).toBe(true);
    expect(window.confirm).not.toHaveBeenCalled();
    expect(reload()).toBe(true);
    expect(nested).toEqual([false, false]);
    expect(create).toHaveBeenCalledOnce();
    expect(pane.Navigate).toHaveBeenCalledOnce();
  });

  it.each([undefined, false, '', '  ', NaN])('does not pile up panes for %s', (result) => {
    const create = vi.fn(() => result);
    const { window, open, reload } = load('writer', { CreateTaskPane: create });
    expect(open()).toBe(false);
    expect(reload()).toBe(false);
    expect(create).toHaveBeenCalledOnce();
    expect(window.alert).toHaveBeenCalledTimes(2);
  });

  it.each([
    ['writer', 'text'],
    ['sheet', 'sheet'],
  ])('allows an explicit retry after creation throws in %s', (entry, kind) => {
    const pane = { Navigate: vi.fn() };
    const create = vi
      .fn()
      .mockImplementationOnce(() => {
        throw Error('host still starting');
      })
      .mockReturnValue(pane);
    const { window, open, reload } = load(entry, { CreateTaskPane: create });
    expect(open()).toBe(false);
    expect(open()).toBe(false);
    expect(window.confirm).not.toHaveBeenCalled();
    window.confirm.mockReturnValueOnce(false);
    expect(reload()).toBe(false);
    expect(create).toHaveBeenCalledOnce();
    window.confirm.mockImplementationOnce(() => {
      expect(open()).toBe(false);
      return true;
    });
    expect(reload()).toBe(true);
    expect(window.confirm).toHaveBeenCalledTimes(2);
    expect(create).toHaveBeenLastCalledWith(`${origin}/?host=wps&kind=${kind}`);
    expect(pane).toMatchObject({ Width: 400, Visible: true });
    expect(pane.Navigate).not.toHaveBeenCalled();
    expect(open()).toBe(true);
    expect(create).toHaveBeenCalledTimes(2);
    expect(reload()).toBe(true);
    expect(pane.Navigate).toHaveBeenCalledExactlyOnceWith(`${origin}/?host=wps&kind=${kind}`);
  });

  it('recovers a delayed handle through the bridge that created it after a retry', () => {
    const pane = { Visible: false };
    const other = { Visible: false };
    const app = { GetTaskPane: vi.fn(() => other) };
    const wps = {
      CreateTaskPane: vi
        .fn()
        .mockImplementationOnce(() => {
          throw Error('busy');
        })
        .mockReturnValue(0),
      GetTaskPane: vi.fn().mockReturnValueOnce(undefined).mockReturnValue(pane),
    };
    const { open, reload } = load('writer', app, wps);
    expect(open()).toBe(false);
    expect(reload()).toBe(false);
    expect(open()).toBe(true);
    expect(app.GetTaskPane).not.toHaveBeenCalled();
    expect(wps.GetTaskPane).toHaveBeenLastCalledWith(0);
    expect(wps.CreateTaskPane).toHaveBeenCalledTimes(2);
    expect(pane.Visible).toBe(true);
    expect(other.Visible).toBe(false);
  });

  it.each([
    undefined,
    () => false,
    () => {
      throw Error('unavailable');
    },
  ])('preserves the open pane when navigation is unavailable or fails', (Navigate) => {
    const pane = { Navigate };
    const create = vi.fn(() => pane);
    const { window, open, reload } = load('writer', { CreateTaskPane: create });
    expect(open()).toBe(true);
    expect(reload()).toBe(false);
    expect(window.alert).toHaveBeenCalledOnce();
    expect(open()).toBe(true);
    expect(create).toHaveBeenCalledOnce();
  });
});
