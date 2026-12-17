import { createHash } from 'node:crypto';
import { runInNewContext } from 'node:vm';
import { DOMParser } from '@xmldom/xmldom';
import { describe, expect, it, vi } from 'vitest';
import {
  addR18WpsEntry,
  BUILD_ID,
  OFFICE_ID,
  OFFICE_MANIFEST,
  officeRegistration,
  removeR18WpsEntry,
  validateEvent,
  wpsResponses,
} from '../../scripts/r18-host-integration.mjs';

const publish =
  '<?xml version="1.0" encoding="UTF-8"?><jsplugins>' +
  '<jspluginonline name="OfficeHelperWriter" type="wps" url="http://127.0.0.1:5173/wps/writer/" enable="enable_dev" debug="" install="null" />' +
  '<jspluginonline name="OfficeHelperSheet" type="et" url="http://127.0.0.1:5173/wps/sheet/" enable="enable_dev" debug="" install="null" />' +
  '<jspluginonline name="OfficeHelperPortableWriter" type="wps" url="http://127.0.0.1:18765/wps/writer/" enable="enable_dev" install="null" debug="" />' +
  '<jspluginonline name="OfficeHelperPortableSheet" type="et" url="http://127.0.0.1:18765/wps/sheet/" enable="enable_dev" install="null" debug="" />' +
  '</jsplugins>';

describe('R18 independent WPS registration transform', () => {
  it('installs both kinds and removes them back to the original bytes, including unrelated entries', () => {
    const original = publish.replace(
      '</jsplugins>',
      '\r\n<!-- 保留 -->\r\n<jspluginonline name="Other" custom="value" />\r\n</jsplugins>\r\n',
    );
    const installed = addR18WpsEntry(original);
    expect(installed).toContain(
      'name="OfficeHelperSheetR18" type="et" url="http://127.0.0.1:5174/wps/sheet/"',
    );
    expect(installed).toContain(
      'name="OfficeHelperWriterR18" type="wps" url="http://127.0.0.1:5174/wps/writer/"',
    );
    expect(addR18WpsEntry(installed)).toBe(installed);
    expect(removeR18WpsEntry(installed)).toBe(original);
    expect(removeR18WpsEntry(publish)).toBe(publish);
  });

  it('upgrades the former sheet-only registration without duplicating it', () => {
    const previous = publish.replace(
      '</jsplugins>',
      '  <jspluginonline name="OfficeHelperSheetR18" type="et" url="http://127.0.0.1:5174/wps/sheet/" enable="enable_dev" debug="" install="null" />\n</jsplugins>',
    );
    expect(addR18WpsEntry(previous)).toBe(addR18WpsEntry(publish));
    expect(removeR18WpsEntry(previous)).toBe(publish);
    expect(removeR18WpsEntry(addR18WpsEntry(previous))).toBe(publish);
  });

  it.each(['sheet', 'writer'])('refuses to replace or remove a conflicting %s entry', (host) => {
    const conflicting = addR18WpsEntry(publish).replace(`5174/wps/${host}`, `9999/wps/${host}`);
    expect(() => addR18WpsEntry(conflicting)).toThrow(/different settings/u);
    expect(() => removeR18WpsEntry(conflicting)).toThrow(/no change made/u);
  });

  it('refuses malformed or unexpected registration files without normalizing them', () => {
    expect(() => addR18WpsEntry('<unexpected />')).toThrow(/Unexpected WPS publish.xml/u);
    const duplicate = addR18WpsEntry(publish).replace(
      'OfficeHelperSheetR18',
      'OfficeHelperWriterR18',
    );
    expect(() => addR18WpsEntry(duplicate)).toThrow(/duplicate/u);
    expect(() => removeR18WpsEntry(duplicate)).toThrow(/duplicate/u);
    expect(() =>
      addR18WpsEntry(
        publish.replace(
          'url="http://127.0.0.1:5173/wps/sheet/"',
          'url="http://127.0.0.1:9999/wps/sheet/"',
        ),
      ),
    ).toThrow(/do not match the expected set/u);
  });
});

describe('R18 WPS HTTP resources', () => {
  it('provides byte-accurate metadata for every WPS entry response', () => {
    const routes = wpsResponses();
    expect(routes.size).toBe(10);
    for (const resource of routes.values()) {
      expect(resource.data).toBeInstanceOf(Buffer);
      expect(resource.bytes).toBe(resource.data.byteLength);
      expect(resource.sha256).toBe(createHash('sha256').update(resource.data).digest('hex'));
    }
  });

  it.each([
    ['sheet', 'sheet', 'OfficeHelperSheetR18', 'ActiveWorkbook', 'ActiveDocument'],
    ['writer', 'text', 'OfficeHelperWriterR18', 'ActiveDocument', 'ActiveWorkbook'],
  ])(
    'opens and reuses only the pinned %s pane and records its correct kind',
    (path, kind, name, active, wrong) => {
      const routes = wpsResponses();
      const root = `/wps/${path}/`;
      const body = (file) => routes.get(root + file).data.toString('utf8');
      const xml = (file) => new DOMParser().parseFromString(body(file), 'application/xml');
      expect(xml('manifest.xml').getElementsByTagName('Name')[0].textContent).toBe(name);
      expect(body('index.html')).toEqual(body(''));
      expect(body('')).toContain(`src="${root}main.js"`);
      const ribbon = xml('ribbon.xml');
      const open = ribbon.getElementsByTagName('button')[0].getAttribute('onAction');
      const load = ribbon.documentElement.getAttribute('onLoad');
      const origin = 'http://127.0.0.1:5174';
      const target = `/acceptance-snapshots/${BUILD_ID}/index.html?host=wps&kind=${kind}`;
      const pane = {};
      const app = { [wrong]: {} };
      const create = vi.fn(() => (kind === 'text' ? 0 : pane));
      const lookup = vi.fn(() => pane);
      const window = {
        location: { origin },
        alert: vi.fn(),
        wps: { Application: app, CreateTaskPane: create, GetTaskPane: lookup },
      };
      const fetch = vi.fn(async () => ({}));
      runInNewContext(body('main.js'), { window, fetch });
      expect(window[load]()).toBe(true);
      expect(window[open]()).toBe(false);
      expect(create).not.toHaveBeenCalled();
      expect(window.alert).toHaveBeenCalledWith(
        expect.stringContaining(kind === 'text' ? 'WPS 文字' : 'WPS 表格'),
      );
      delete app[wrong];
      Object.defineProperty(app, wrong, {
        get() {
          throw new Error('wrong host');
        },
      });
      app[active] = {};
      expect(window[open]()).toBe(true);
      expect(create).toHaveBeenCalledWith(origin + target);
      if (kind === 'text') expect(lookup).toHaveBeenCalledWith(0);
      expect(pane).toMatchObject({ Width: 400, Visible: true });
      pane.Visible = false;
      expect(window[open]()).toBe(true);
      expect(pane.Visible).toBe(true);
      expect(create).toHaveBeenCalledOnce();
      const events = fetch.mock.calls.map(([url, options]) => {
        expect(url).toBe('/__acceptance-event');
        const event = validateEvent(Buffer.from(options.body));
        expect(event).toMatchObject({ host: 'wps', kind, buildId: BUILD_ID });
        return event;
      });
      expect(events.map(({ stage }) => stage)).toEqual([
        'wps-addin-loaded',
        'wps-pane-host-unavailable',
        'wps-pane-create-request',
        'wps-pane-created',
        'wps-pane-reshown',
      ]);
      expect(events[2].detail.target).toBe(target);
    },
  );

  it('rejects mismatched build, host, kind and pane targets instead of logging false evidence', () => {
    const capture = {
      host: 'wps',
      kind: 'text',
      buildId: BUILD_ID,
      stage: 'wps-pane-create-request',
      detail: { target: `/acceptance-snapshots/${BUILD_ID}/index.html?host=wps&kind=text` },
    };
    for (const change of [
      { host: 'office' },
      { kind: 'writer' },
      { buildId: 'old' },
      { kind: 'sheet' },
      { detail: [] },
      { stage: 'unrecognized' },
    ]) {
      expect(() => validateEvent(Buffer.from(JSON.stringify({ ...capture, ...change })))).toThrow(
        /schema-invalid/u,
      );
    }
  });
});

describe('R18 shared Office manifest and registration', () => {
  function mockSettings(initial = []) {
    let entries = initial;
    return {
      getRegisteredAddIns: vi.fn(async () => entries),
      registerAddIn: vi.fn(async (manifestPath) => {
        entries = [{ id: OFFICE_ID.toUpperCase(), manifestPath }];
      }),
      unregisterAddIn: vi.fn(async () => {
        entries = [];
      }),
    };
  }

  it('uses one Word and Excel manifest, checks registration and supports repeat installs and removals', async () => {
    const settings = mockSettings();
    const state = await officeRegistration('office-test', settings);
    expect(state).toMatchObject({
      id: '8aef2c77-2c7e-4d35-b3bc-600bd73c0185',
      source: `https://localhost:3444/acceptance-snapshots/${BUILD_ID}/index.html?host=office`,
      hosts: ['Document', 'Workbook'],
      changed: false,
      r18Installed: false,
    });
    expect(OFFICE_MANIFEST).toMatch(/[\\/]scripts[\\/]manifest-r18-office\.xml$/u);
    for (const action of ['office-install', 'office-remove']) {
      expect(await officeRegistration(action, settings)).toMatchObject({
        changed: true,
        r18Installed: action === 'office-install',
      });
      expect(await officeRegistration(action, settings)).toMatchObject({ changed: false });
    }
    expect(settings.registerAddIn).toHaveBeenCalledExactlyOnceWith(state.path);
    expect(settings.unregisterAddIn).toHaveBeenCalledExactlyOnceWith(state.path);
  });

  it('never changes an unrelated registration with the same GUID and reports failed readback', async () => {
    const conflict = mockSettings([{ id: OFFICE_ID, manifestPath: 'other.xml' }]);
    for (const action of ['office-install', 'office-remove']) {
      await expect(officeRegistration(action, conflict)).rejects.toThrow(/another manifest/u);
    }
    expect(conflict.registerAddIn).not.toHaveBeenCalled();
    expect(conflict.unregisterAddIn).not.toHaveBeenCalled();
    const stale = mockSettings();
    stale.registerAddIn.mockResolvedValueOnce(undefined);
    await expect(officeRegistration('office-install', stale)).rejects.toThrow(/readback mismatch/u);
  });
});
