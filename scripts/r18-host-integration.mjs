import { createHash, randomUUID } from 'node:crypto';
import { createServer as createHttpServer } from 'node:http';
import { createServer as createHttpsServer } from 'node:https';
import { appendFile, mkdir, readFile, realpath, rename, writeFile } from 'node:fs/promises';
import { homedir } from 'node:os';
import { extname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { DOMParser } from '@xmldom/xmldom';
import { readStableFile, verifyAcceptanceSnapshot } from './acceptance-snapshot-support.mjs';

export const BUILD_ID = '4d73247b1115c9e27b3934ef5ecaaf7d730a355e1a4b59ffcd9a26c073e10194';
export const MANIFEST_SHA256 = '8af0d4e072728d12c5f958a01def9a2dd81836755c4e0937238b390d14a9be91';
const WPS_HOSTS = [
  {
    name: 'OfficeHelperSheetR18',
    type: 'et',
    path: '/wps/sheet/',
    kind: 'sheet',
    active: 'ActiveWorkbook',
    prompt: '请在支持加载项的 WPS 表格中打开工作簿。',
  },
  {
    name: 'OfficeHelperWriterR18',
    type: 'wps',
    path: '/wps/writer/',
    kind: 'text',
    active: 'ActiveDocument',
    prompt: '请在支持加载项的 WPS 文字中打开文档。',
  },
];
const R18_WPS_ENTRIES = WPS_HOSTS.map(({ name, type, path }) => ({
  name,
  type,
  url: `http://127.0.0.1:5174${path}`,
  enable: 'enable_dev',
  debug: '',
  install: 'null',
}));
// Preserve the original sheet-only script's exported identifiers.
export const WPS_ADDIN_NAME = R18_WPS_ENTRIES[0].name;
export const WPS_ADDIN_URL = R18_WPS_ENTRIES[0].url;
export const WPS_SHEET_PUBLISH_PATH = join(
  process.env.APPDATA ?? '',
  'kingsoft',
  'wps',
  'jsaddons',
  'publish.xml',
);

const ROOT = fileURLToPath(new URL('../', import.meta.url));
const R18_DIR = resolve(ROOT, '.local/phase1-resume-20261214-r18');
const CANDIDATE_DIR = join(R18_DIR, 'candidate-cross-source-r2');
const HOST_OUTPUT = join(R18_DIR, 'host-integration');
export const OFFICE_MANIFEST = fileURLToPath(new URL('./manifest-r18-office.xml', import.meta.url));
export const OFFICE_ID = '8aef2c77-2c7e-4d35-b3bc-600bd73c0185';
const ICON_DIR = resolve(ROOT, 'public/assets');
const BASE_WPS_ENTRIES = [
  {
    name: 'OfficeHelperWriter',
    type: 'wps',
    url: 'http://127.0.0.1:5173/wps/writer/',
    enable: 'enable_dev',
    debug: '',
    install: 'null',
  },
  {
    name: 'OfficeHelperSheet',
    type: 'et',
    url: 'http://127.0.0.1:5173/wps/sheet/',
    enable: 'enable_dev',
    debug: '',
    install: 'null',
  },
  {
    name: 'OfficeHelperPortableWriter',
    type: 'wps',
    url: 'http://127.0.0.1:18765/wps/writer/',
    enable: 'enable_dev',
    install: 'null',
    debug: '',
  },
  {
    name: 'OfficeHelperPortableSheet',
    type: 'et',
    url: 'http://127.0.0.1:18765/wps/sheet/',
    enable: 'enable_dev',
    install: 'null',
    debug: '',
  },
];

function wpsEntryXml(entry) {
  const attributes = Object.entries(entry).map(([key, value]) => `${key}="${value}"`);
  return `  <jspluginonline ${attributes.join(' ')} />\n`;
}
const contentTypes = {
  '.css': 'text/css',
  '.html': 'text/html',
  '.js': 'text/javascript',
  '.json': 'application/json',
  '.png': 'image/png',
  '.xml': 'application/xml',
};

function parsePublishXml(source) {
  const issues = [];
  const document = new DOMParser({
    errorHandler: {
      warning(message) {
        issues.push(message);
      },
      error(message) {
        issues.push(message);
      },
      fatalError(message) {
        issues.push(message);
      },
    },
  }).parseFromString(source, 'application/xml');
  if (issues.length || document.documentElement?.nodeName !== 'jsplugins')
    throw new Error(`Unexpected WPS publish.xml; no change made. ${issues.join('; ')}`);
  const entries = Array.from(document.documentElement.childNodes)
    .filter((node) => node.nodeType === 1 && node.nodeName === 'jspluginonline')
    .map((node) =>
      Object.fromEntries(Array.from(node.attributes, (attr) => [attr.name, attr.value])),
    );
  const names = entries.map((entry) => entry.name);
  if (names.some((name) => !name) || new Set(names).size !== names.length)
    throw new Error(
      'WPS publish.xml contains a missing or duplicate plug-in name; no change made.',
    );
  return entries;
}

function matchesEntry(entry, expected) {
  return Object.keys(expected).every((key) => entry[key] === expected[key]);
}

function installedWpsEntries(entries) {
  return R18_WPS_ENTRIES.filter((expected) => {
    const entry = entries.find(({ name }) => name === expected.name);
    if (!entry) return false;
    if (
      !matchesEntry(entry, expected) ||
      Object.keys(entry).length !== Object.keys(expected).length
    )
      throw new Error(`${expected.name} already exists with different settings; no change made.`);
    return true;
  });
}

export function addR18WpsEntry(source) {
  const before = parsePublishXml(source);
  const installed = installedWpsEntries(before);
  const missing = R18_WPS_ENTRIES.filter((entry) => !installed.includes(entry));
  if (!missing.length) return source;
  if (BASE_WPS_ENTRIES.some((expected) => !before.some((entry) => matchesEntry(entry, expected))))
    throw new Error('The four existing WPS entries do not match the expected set; no change made.');
  const closing = /<\/jsplugins>\s*$/u.exec(source);
  if (!closing) throw new Error('Could not locate the WPS publish.xml root close; no change made.');
  const position = closing.index;
  const updated =
    source.slice(0, position) + missing.map(wpsEntryXml).join('') + source.slice(position);
  const after = parsePublishXml(updated);
  const preserved = after.filter((entry) => !missing.some(({ name }) => name === entry.name));
  if (
    JSON.stringify(preserved) !== JSON.stringify(before) ||
    installedWpsEntries(after).length !== R18_WPS_ENTRIES.length
  )
    throw new Error('WPS entry insertion changed another registration; no change made.');
  return updated;
}

export function removeR18WpsEntry(source) {
  const before = parsePublishXml(source);
  const installed = installedWpsEntries(before);
  if (!installed.length) return source;
  let updated = source;
  for (const { name } of installed) {
    // Match a single self-closing element without reserializing the user's XML.
    const tag = new RegExp(
      `(?:  )?<jspluginonline\\b[^>]*\\sname="${name}"[^>]*\\/\\s*>(?:\\r?\\n)?`,
      'gu',
    );
    const matches = [...updated.matchAll(tag)];
    if (matches.length !== 1) throw new Error(`Could not isolate ${name}; no change made.`);
    updated = updated.replace(tag, '');
  }
  const after = parsePublishXml(updated);
  const preserved = before.filter((entry) => !installed.some(({ name }) => name === entry.name));
  if (JSON.stringify(after) !== JSON.stringify(preserved))
    throw new Error('WPS removal changed another registration; no change made.');
  return updated;
}

function sha256(bytes) {
  return createHash('sha256').update(bytes).digest('hex');
}

function wpsPanePath(kind) {
  return `/acceptance-snapshots/${BUILD_ID}/index.html?host=wps&kind=${kind}`;
}

function wpsMainSource({ kind, active, prompt }) {
  return `(() => {
  const buildId = ${JSON.stringify(BUILD_ID)};
  const target = ${JSON.stringify(wpsPanePath(kind))};
  let pane;
  let attempted = false;
  const report = (stage, detail) => {
    try {
      void fetch('/__acceptance-event', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ host: 'wps', kind: '${kind}', buildId, stage, detail }),
        keepalive: true,
      }).catch(() => {});
    } catch (_) {
      // Host operation remains available if optional local logging is unavailable.
    }
  };
  window.OnAddinLoad = function () {
    report('wps-addin-loaded', { application: typeof window.Application, wps: typeof window.wps });
    return true;
  };
  window.OnOpenR18Acceptance = function () {
    try {
      if (pane) {
        pane.Visible = true;
        report('wps-pane-reshown', {});
        return true;
      }
      if (attempted) {
        window.alert('已尝试打开 R18 验收窗格，请先检查 WPS 中已有的窗格。');
        report('wps-pane-ambiguous', {});
        return false;
      }
      const api = window.wps;
      const app = window.Application || (api && api.Application) || api;
      const owner = app && typeof app.CreateTaskPane === 'function' ? app : api;
      const hasDocument = !!(app && app.${active});
      if (!owner || typeof owner.CreateTaskPane !== 'function' || !hasDocument) {
        window.alert(${JSON.stringify(prompt)});
        report('wps-pane-host-unavailable', {
          application: typeof window.Application,
          wps: typeof window.wps,
          ${active[0].toLowerCase() + active.slice(1)}: hasDocument,
        });
        return false;
      }
      attempted = true;
      report('wps-pane-create-request', { target });
      let handle = owner.CreateTaskPane(window.location.origin + target);
      if (typeof handle === 'number' || typeof handle === 'string') {
        const lookup = typeof owner.GetTaskPane === 'function' ? owner : api;
        handle = lookup && typeof lookup.GetTaskPane === 'function' && lookup.GetTaskPane(handle);
      }
      if (!handle || typeof handle !== 'object') {
        window.alert('WPS 未返回可用的 R18 验收窗格，请检查是否已经打开。');
        report('wps-pane-create-uncertain', { handle: typeof handle });
        return false;
      }
      pane = handle;
      pane.Width = 400;
      pane.Visible = true;
      report('wps-pane-created', { width: 400 });
      return true;
    } catch (error) {
      window.alert('无法显示 R18 验收窗格，请保留当前工作并检查加载项。');
      report('wps-pane-create-error', { name: error && error.name, message: String(error) });
      return false;
    }
  };
})();\n`;
}

function textResource(type, body) {
  const data = Buffer.from(body, 'utf8');
  return { type, data, bytes: data.length, sha256: sha256(data) };
}

export function wpsResponses() {
  const ribbon =
    '<?xml version="1.0" encoding="UTF-8"?><customUI xmlns="http://schemas.microsoft.com/office/2006/01/customui" onLoad="OnAddinLoad">' +
    '<ribbon><tabs><tab id="OfficeHelperR18Tab" label="小帮手 R18 验收"><group id="OfficeHelperR18Group" label="独立候选">' +
    '<button id="OpenR18Acceptance" label="打开 R18 验收窗格" size="large" onAction="OnOpenR18Acceptance" />' +
    '</group></tab></tabs></ribbon></customUI>';
  const routes = new Map();
  for (const host of WPS_HOSTS) {
    const { path, name } = host;
    const manifest =
      '<?xml version="1.0" encoding="UTF-8"?><JsPlugin><ApiVersion>1.0.0</ApiVersion>' +
      `<Name>${name}</Name><Description>R18 独立验收入口</Description></JsPlugin>`;
    const index =
      '<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>R18 WPS 独立入口</title></head>' +
      `<body><script src="${path}main.js"></script></body></html>`;
    routes.set(`${path}manifest.xml`, textResource('application/xml', manifest));
    routes.set(`${path}ribbon.xml`, textResource('application/xml', ribbon));
    routes.set(path, textResource('text/html', index));
    routes.set(`${path}index.html`, routes.get(path));
    routes.set(`${path}main.js`, textResource('text/javascript', wpsMainSource(host)));
  }
  return routes;
}

async function stableRuntimeResources() {
  const verified = await verifyAcceptanceSnapshot(CANDIDATE_DIR, {
    expectedManifestSha256: MANIFEST_SHA256,
  });
  if (!verified.pass || verified.buildId !== BUILD_ID)
    throw new Error(`R18 candidate verification failed: ${verified.errors.join('; ')}`);
  const manifestRead = await readStableFile(join(CANDIDATE_DIR, 'acceptance-manifest.json'));
  const manifest = JSON.parse(manifestRead.data.toString('utf8'));
  if (
    manifestRead.identity.sha256 !== MANIFEST_SHA256 ||
    manifest.buildId !== BUILD_ID ||
    manifest.mode !== 'production'
  )
    throw new Error('R18 candidate identity mismatch.');
  const resources = new Map();
  for (const file of manifest.files.filter(
    (entry) => entry.path === 'index.html' || entry.path.startsWith('assets/'),
  )) {
    const stable = await readStableFile(join(CANDIDATE_DIR, file.path));
    if (stable.identity.sha256 !== file.sha256 || Number(stable.identity.bytes) !== file.bytes)
      throw new Error(`R18 runtime resource changed: ${file.path}`);
    resources.set(`/acceptance-snapshots/${BUILD_ID}/${file.path}`, {
      data: stable.data,
      sha256: stable.identity.sha256,
      bytes: Number(stable.identity.bytes),
      type: contentTypes[extname(file.path)] ?? 'application/octet-stream',
    });
  }
  if (resources.size !== 3) throw new Error('R18 runtime must contain exactly index, JS, and CSS.');
  const icons = new Map();
  for (const name of ['icon-32.png', 'icon-64.png', 'icon-80.png']) {
    const stable = await readStableFile(join(ICON_DIR, name));
    icons.set(`/assets/${name}`, {
      data: stable.data,
      sha256: stable.identity.sha256,
      bytes: Number(stable.identity.bytes),
      type: 'image/png',
    });
  }
  return { resources, icons, manifest };
}

function asJson(data) {
  return Buffer.from(JSON.stringify(data) + '\n');
}

export function validateEvent(raw) {
  if (raw.length > 4096) throw new Error('event-too-large');
  const value = JSON.parse(raw.toString('utf8'));
  const stages = new Set([
    'wps-addin-loaded',
    'wps-pane-reshown',
    'wps-pane-ambiguous',
    'wps-pane-host-unavailable',
    'wps-pane-create-request',
    'wps-pane-created',
    'wps-pane-create-uncertain',
    'wps-pane-create-error',
  ]);
  if (
    value?.host !== 'wps' ||
    !WPS_HOSTS.some(({ kind }) => kind === value?.kind) ||
    value?.buildId !== BUILD_ID ||
    !stages.has(value?.stage) ||
    value?.detail === null ||
    typeof value?.detail !== 'object' ||
    Array.isArray(value.detail) ||
    (value.stage === 'wps-pane-create-request' && value.detail.target !== wpsPanePath(value.kind))
  )
    throw new Error('event-schema-invalid');
  return {
    host: value.host,
    kind: value.kind,
    buildId: value.buildId,
    stage: value.stage,
    detail: value.detail,
  };
}

async function listen(server, port, host) {
  await new Promise((resolveListen, rejectListen) => {
    const fail = (error) => rejectListen(error);
    server.once('error', fail);
    server.listen(port, host, () => {
      server.removeListener('error', fail);
      resolveListen();
    });
  });
}

async function readOfficeManifest() {
  const path = await realpath(OFFICE_MANIFEST);
  const { data, identity } = await readStableFile(path);
  const xml = new DOMParser().parseFromString(data.toString('utf8'), 'application/xml');
  const id = xml.getElementsByTagName('Id')[0]?.textContent;
  const hosts = Array.from(xml.getElementsByTagName('Host'), (host) => host.getAttribute('Name'));
  const source = xml.getElementsByTagName('SourceLocation')[0]?.getAttribute('DefaultValue');
  if (
    id !== OFFICE_ID ||
    hosts.sort().join() !== 'Document,Workbook' ||
    source !== `https://localhost:3444/acceptance-snapshots/${BUILD_ID}/index.html?host=office`
  )
    throw new Error('Unexpected R18 Office manifest.');
  return { path, id, hosts, source, sha256: identity.sha256 };
}

export async function officeRegistration(action, settings) {
  if (!['office-test', 'office-install', 'office-remove'].includes(action))
    throw new Error('Unexpected Office registration action.');
  const manifest = await readOfficeManifest();
  const isInstalled = async () => {
    const entries = await settings.getRegisteredAddIns();
    const matches = entries.filter(({ id }) => id?.toLowerCase() === OFFICE_ID);
    if (!matches.length) return false;
    if (
      matches.length !== 1 ||
      resolve(matches[0].manifestPath).toLowerCase() !== manifest.path.toLowerCase()
    )
      throw new Error(
        `R18 Office ID already points to another manifest: ${matches[0].manifestPath}`,
      );
    return true;
  };
  const before = await isInstalled();
  const installing = action === 'office-install';
  const changed = action !== 'office-test' && before !== installing;
  if (changed) {
    if (installing) await settings.registerAddIn(manifest.path);
    else await settings.unregisterAddIn(manifest.path);
    if ((await isInstalled()) !== installing)
      throw new Error('Office registration readback mismatch.');
  }
  return { action, ...manifest, changed, r18Installed: changed ? installing : before };
}

export async function main(action = process.argv[2]) {
  if (action === 'wps-test') {
    const source = await readFile(WPS_SHEET_PUBLISH_PATH, 'utf8');
    const entries = parsePublishXml(source);
    const installed = installedWpsEntries(entries);
    console.log(
      JSON.stringify(
        {
          path: WPS_SHEET_PUBLISH_PATH,
          sha256: sha256(Buffer.from(source)),
          entries,
          r18Entries: installed.map(({ name }) => name),
          r18Installed: installed.length === R18_WPS_ENTRIES.length,
        },
        null,
        2,
      ),
    );
    return;
  }
  if (action === 'wps-install' || action === 'wps-remove') {
    const source = await readFile(WPS_SHEET_PUBLISH_PATH, 'utf8');
    const updated = action === 'wps-install' ? addR18WpsEntry(source) : removeR18WpsEntry(source);
    if (updated === source) {
      console.log(`${action}: both R18 WPS entries are already in the requested state.`);
      return;
    }
    const backupDirectory = resolve(ROOT, '.local/wps-registration-backups');
    await mkdir(backupDirectory, { recursive: true });
    const stamp = `${Date.now()}-${randomUUID()}`;
    const backupPath = join(backupDirectory, `publish-r18-${stamp}.xml`);
    const temporaryPath = `${WPS_SHEET_PUBLISH_PATH}.r18-${stamp}.tmp`;
    const originalHash = sha256(Buffer.from(source));
    const backupHash = await writeFile(backupPath, source, { flag: 'wx' }).then(async () =>
      sha256(await readFile(backupPath)),
    );
    if (backupHash !== originalHash)
      throw new Error('WPS backup verification failed; no registration change made.');
    await writeFile(temporaryPath, updated, { flag: 'wx' });
    const current = await readFile(WPS_SHEET_PUBLISH_PATH, 'utf8');
    if (sha256(Buffer.from(current)) !== originalHash)
      throw new Error(
        'WPS publish.xml changed during preparation; backup and temporary file retained.',
      );
    await rename(temporaryPath, WPS_SHEET_PUBLISH_PATH);
    const written = await readFile(WPS_SHEET_PUBLISH_PATH, 'utf8');
    if (written !== updated)
      throw new Error('WPS registration writeback mismatch; backup retained.');
    console.log(
      JSON.stringify(
        {
          action,
          path: WPS_SHEET_PUBLISH_PATH,
          originalSha256: originalHash,
          updatedSha256: sha256(Buffer.from(written)),
          backupPath,
          backupSha256: backupHash,
          r18Entries: installedWpsEntries(parsePublishXml(written)).map(({ name }) => name),
          note: 'Existing non-R18 WPS registrations were preserved.',
        },
        null,
        2,
      ),
    );
    return;
  }
  if (['office-test', 'office-install', 'office-remove'].includes(action)) {
    const state = await officeRegistration(action, await import('office-addin-dev-settings'));
    console.log(JSON.stringify(state, null, 2));
    return;
  }
  if (!['serve', 'verify'].includes(action))
    throw new Error(
      'Usage: node scripts/r18-host-integration.mjs verify|serve|wps-test|wps-install|wps-remove|office-test|office-install|office-remove',
    );

  const { resources, icons, manifest } = await stableRuntimeResources();
  const officeManifest = await readOfficeManifest();
  const wpsRoutes = wpsResponses();
  const identity = {
    buildId: BUILD_ID,
    candidateManifestSha256: MANIFEST_SHA256,
    officeManifest,
    files: Object.fromEntries(
      [...resources, ...icons, ...wpsRoutes].map(([path, value]) => [
        path,
        { bytes: value.bytes, sha256: value.sha256 },
      ]),
    ),
    ports: { wps: 5174, office: 3444 },
    nativeLoaded: false,
  };
  if (action === 'verify') {
    console.log(
      JSON.stringify(
        { ...identity, candidateDir: CANDIDATE_DIR, hostOutput: HOST_OUTPUT },
        null,
        2,
      ),
    );
    return;
  }
  await mkdir(HOST_OUTPUT, { recursive: true });
  const logPath = join(HOST_OUTPUT, `run-${Date.now()}-${randomUUID()}.jsonl`);
  await writeFile(logPath, '', { flag: 'wx' });
  const log = (event) =>
    appendFile(logPath, JSON.stringify({ at: new Date().toISOString(), ...event }) + '\n');
  await log({ event: 'host-server-start', ...identity });
  const respond = (portName) => (request, response) => {
    let url;
    try {
      url = new URL(request.url ?? '/', 'http://localhost');
    } catch {
      response.writeHead(400).end();
      return;
    }
    const method = request.method ?? 'GET';
    if (method === 'POST' && url.pathname === '/__acceptance-event' && portName === 'wps') {
      const chunks = [];
      let length = 0;
      request.on('data', (chunk) => {
        length += chunk.length;
        if (length > 4096) request.destroy();
        else chunks.push(chunk);
      });
      request.on('end', () => {
        try {
          const event = validateEvent(Buffer.concat(chunks));
          void log({
            event: 'wps-client-event',
            ...event,
            userAgent: request.headers['user-agent'],
          });
          response.writeHead(204, { 'Cache-Control': 'no-store' }).end();
        } catch {
          response.writeHead(400, { 'Cache-Control': 'no-store' }).end();
        }
      });
      return;
    }
    if (!['GET', 'HEAD'].includes(method)) {
      response.writeHead(405, { Allow: 'GET, HEAD', 'Cache-Control': 'no-store' }).end();
      return;
    }
    let resource = resources.get(url.pathname) ?? icons.get(url.pathname);
    if (portName === 'wps') resource ??= wpsRoutes.get(url.pathname);
    if (url.pathname === '/health.json') {
      const body = asJson({
        status: 'ready',
        buildId: BUILD_ID,
        manifestSha256: MANIFEST_SHA256,
        mode: manifest.mode,
        nativeLoaded: false,
      });
      resource = { data: body, bytes: body.length, sha256: sha256(body), type: 'application/json' };
    }
    if (!resource) {
      response
        .writeHead(404, { 'Cache-Control': 'no-store', 'X-Content-Type-Options': 'nosniff' })
        .end();
      return;
    }
    const query = Object.fromEntries(
      ['host', 'kind'].map((name) => [name, url.searchParams.get(name)]),
    );
    const entry = {
      event: 'resource-response',
      hostServer: portName,
      method,
      path: url.pathname,
      query,
      userAgent: request.headers['user-agent'] ?? null,
      referer: request.headers.referer?.split('?')[0] ?? null,
      fetchDestination: request.headers['sec-fetch-dest'] ?? null,
      bytes: resource.bytes,
      sha256: resource.sha256,
    };
    response.on(
      'finish',
      () => void log({ ...entry, status: response.statusCode, finished: true }),
    );
    response.on('close', () => {
      if (!response.writableFinished)
        void log({ ...entry, status: response.statusCode, finished: false });
    });
    response.writeHead(200, {
      'Cache-Control': 'no-store',
      'Content-Length': resource.bytes,
      'Content-Type':
        resource.type.startsWith('text/') || resource.type === 'application/xml'
          ? `${resource.type}; charset=utf-8`
          : resource.type,
      'X-Content-Type-Options': 'nosniff',
    });
    response.end(method === 'HEAD' ? undefined : resource.data);
  };

  const keyDirectory = join(homedir(), '.office-addin-dev-certs');
  const tls = {
    key: await readFile(join(keyDirectory, 'localhost.key')),
    cert: await readFile(join(keyDirectory, 'localhost.crt')),
  };
  const servers = [
    { server: createHttpServer(respond('wps')), port: 5174, host: '127.0.0.1', name: 'wps' },
    {
      server: createHttpsServer(tls, respond('office')),
      port: 3444,
      host: 'localhost',
      name: 'office',
    },
  ];
  const started = [];
  try {
    for (const item of servers) {
      await listen(item.server, item.port, item.host);
      started.push(item);
      console.log(
        `${item.name} R18 acceptance server listening at ${item.name === 'office' ? 'https' : 'http'}://${item.name === 'office' ? 'localhost' : '127.0.0.1'}:${item.port}`,
      );
    }
  } catch (error) {
    await Promise.all(started.map(({ server }) => new Promise((done) => server.close(done))));
    await log({ event: 'host-server-start-failed', message: error.message });
    throw error;
  }
  console.log(`R18 build ${BUILD_ID}; manifest ${MANIFEST_SHA256}; log ${logPath}`);
  const close = async (signal) => {
    await Promise.all(servers.map(({ server }) => new Promise((done) => server.close(done))));
    await log({ event: 'host-server-stop', signal });
    console.log(`R18 acceptance servers stopped; log ${logPath}`);
    process.exit(0);
  };
  process.once('SIGINT', () => void close('SIGINT'));
  process.once('SIGTERM', () => void close('SIGTERM'));
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  main().catch((error) => {
    console.error(error.stack ?? error);
    process.exitCode = 1;
  });
}
