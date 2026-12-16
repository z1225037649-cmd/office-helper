import { readFileSync } from 'node:fs';
import { createServer } from 'node:http';
import { runInNewContext } from 'node:vm';
import { DOMParser } from '@xmldom/xmldom';
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest';
import { wpsAcceptanceEntryPlugin } from '../../scripts/wps-acceptance-entry.mjs';

const origin = 'http://127.0.0.1:5173';
let server;
let url;
let runtime;

beforeAll(async () => {
  const plugin = wpsAcceptanceEntryPlugin();
  plugin.configureServer({
    middlewares: {
      use(middleware) {
        server = createServer((req, res) => middleware(req, res, () => res.end('fallthrough')));
      },
    },
  });
  await new Promise((done, fail) => server.once('error', fail).listen(0, '127.0.0.1', done));
  url = `http://127.0.0.1:${server.address().port}`;
  runtime = await (await fetch(`${url}/wps/sheet/main.js?v=1`)).text();
});

afterAll(async () => {
  if (server) await new Promise((done) => server.close(done));
});

function load(overrides) {
  const window = {
    location: { origin, search: '?run=old&kind=text' },
    alert: vi.fn(),
    ...overrides,
  };
  runInNewContext(runtime, { window });
  return window;
}

describe('explicit WPS sheet acceptance service', () => {
  it('keeps both manual buttons wired and leaves the normal runtime intact', async () => {
    const response = await fetch(`${url}/wps/sheet/ribbon.xml?cache=1`);
    const xml = new DOMParser().parseFromString(await response.text(), 'application/xml');
    const buttons = Array.from(xml.getElementsByTagName('button'));
    const window = load({});
    expect(buttons.map((button) => button.getAttribute('label'))).toEqual([
      '帮我一下',
      '重新加载窗格',
      '独立验收窗格',
    ]);
    for (const button of buttons)
      expect(window[button.getAttribute('onAction')]).toBeTypeOf('function');
    const normal = readFileSync(new URL('../../public/wps/sheet/main.js', import.meta.url), 'utf8');
    expect(runtime.startsWith(normal)).toBe(true);
    expect(response.headers.get('cache-control')).toBe('no-store');
    const head = await fetch(`${url}/wps/sheet/main.js`, { method: 'HEAD' });
    expect(await head.text()).toBe('');
    expect(Number(head.headers.get('content-length'))).toBe(Buffer.byteLength(runtime));
    expect((await fetch(`${url}/wps/sheet/main.js`, { method: 'POST' })).status).toBe(405);
  });

  it.each([
    '/wps/sheet/',
    '/wps/writer/main.js',
    '/wps/writer/ribbon.xml',
    '/acceptance-current.json',
    '/acceptance-snapshots/test/index.html',
    '/?host=wps&kind=sheet',
  ])('passes through %s', async (path) => {
    expect(await (await fetch(url + path)).text()).toBe('fallthrough');
  });

  it.each(['object', 0, 'task2'])(
    'preserves the original pane and reuses the separate %s handle',
    (id) => {
      const normal = { draft: ['kept'], Visible: false };
      const extra = {};
      const app = {
        ActiveWorkbook: {},
        CreateTaskPane: vi
          .fn()
          .mockReturnValueOnce(normal)
          .mockReturnValueOnce(id === 'object' ? extra : id),
        GetTaskPane: vi.fn(() => extra),
      };
      const window = load({ wps: { Application: app } });
      window.OnAddinLoad();
      expect(app.CreateTaskPane).not.toHaveBeenCalled();
      window.OnOpenHelper();
      normal.Visible = false;
      expect(window.OnOpenSheetAcceptance()).toBe(true);
      expect(app.CreateTaskPane).toHaveBeenNthCalledWith(2, origin + '/?host=wps&kind=sheet');
      if (id !== 'object') expect(app.GetTaskPane).toHaveBeenCalledWith(id);
      expect(normal).toMatchObject({ draft: ['kept'], Visible: false });
      expect(extra).toMatchObject({ Visible: true, Width: 400 });
      extra.Visible = false;
      window.OnOpenSheetAcceptance();
      expect(extra.Visible).toBe(true);
      window.OnOpenHelper();
      expect(normal.Visible).toBe(true);
      expect(app.CreateTaskPane).toHaveBeenCalledTimes(2);
      expect(window.alert).not.toHaveBeenCalled();
    },
  );

  it('does not create a sheet pane without a workbook or bridge, and can retry once ready', () => {
    const window = load({});
    expect(window.OnOpenSheetAcceptance()).toBe(false);
    const create = vi.fn(() => 'taskId');
    const pane = {};
    window.Application = {};
    window.wps = { CreateTaskPane: create, GetTaskPane: () => pane };
    expect(window.OnOpenSheetAcceptance()).toBe(false);
    expect(create).not.toHaveBeenCalled();
    window.Application.ActiveWorkbook = {};
    expect(window.OnOpenSheetAcceptance()).toBe(true);
    expect(create).toHaveBeenCalledOnce();
    expect(pane.Visible).toBe(true);
  });

  it.each([undefined, 'unresolved', false])(
    'does not create duplicates on an uncertain %s result',
    (result) => {
      const create = vi.fn(() => result);
      const window = load({ Application: { ActiveWorkbook: {}, CreateTaskPane: create } });
      expect(window.OnOpenSheetAcceptance()).toBe(false);
      expect(window.OnOpenSheetAcceptance()).toBe(false);
      expect(create).toHaveBeenCalledOnce();
      expect(window.alert).toHaveBeenCalledTimes(2);
    },
  );
});
