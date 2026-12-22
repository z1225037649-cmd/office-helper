import { after, test } from 'node:test';
import assert from 'node:assert/strict';
import http from 'node:http';
import { copyFile, mkdtemp, mkdir, writeFile, rm, symlink } from 'node:fs/promises';
import { spawn } from 'node:child_process';
import { once } from 'node:events';
import { Readable } from 'node:stream';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import JSZip from 'jszip';
import { localOffice } from '../../portable/local-office.mjs';
import { createStaticHandler, startServers } from '../../portable/server.mjs';

// Exercise the real recovery path without inspecting the current user's tasks.
// Desktop app containers may also redirect the logical LOCALAPPDATA path.
const originalLocalAppData = process.env.LOCALAPPDATA;
const testLocalAppData = await mkdtemp(join(tmpdir(), 'office-helper-server-data-'));
process.env.LOCALAPPDATA = testLocalAppData;
after(async () => {
  if (originalLocalAppData === undefined) delete process.env.LOCALAPPDATA;
  else process.env.LOCALAPPDATA = originalLocalAppData;
  await rm(testLocalAppData, { recursive: true, force: true });
});

const offlineCsp =
  "default-src 'self'; connect-src 'self'; img-src 'self' data: blob:; style-src 'self' 'unsafe-inline'; script-src 'self' 'wasm-unsafe-eval'; worker-src 'self' blob:;";

test('local WPS operations check the client, file and options and release the queue after failure', async (t) => {
  const server = http.createServer(createStaticHandler('.'));
  await new Promise((ok) => server.listen(0, '127.0.0.1', ok));
  t.after(() => {
    server.closeAllConnections();
    return new Promise((ok) => server.close(ok));
  });
  const origin = `http://127.0.0.1:${server.address().port}`;
  const send = (action, body, headers = {}) =>
    fetch(`${origin}/local-office/${action}`, {
      method: 'POST',
      headers: {
        origin,
        'x-office-helper': 'local-file',
        'content-type': 'application/octet-stream',
        ...headers,
      },
      body,
    });
  const archive = await new JSZip()
    .file('notes.txt', 'not a document')
    .generateAsync({ type: 'nodebuffer' });
  assert.equal((await send('unknown', archive)).status, 404);
  assert.equal((await fetch(`${origin}/local-office/contents`)).status, 405);
  assert.equal((await send('contents', archive, { origin: 'http://localhost' })).status, 403);
  assert.equal((await send('contents', archive, { 'x-office-helper': '' })).status, 403);
  assert.equal((await send('word-pdf', 'text')).status, 400);
  assert.equal((await send('pages', archive, { 'x-page-settings': '%' })).status, 400);
  const page = { firstNumberedPage: 1, firstNumber: 1, header: '', footer: '' };
  for (const invalid of [
    { firstNumber: 0 },
    { firstNumberedPage: 2.5 },
    { header: 'a\nb' },
    { footer: 'x'.repeat(201) },
  ]) {
    assert.equal(
      (
        await send('pages', archive, {
          'x-page-settings': encodeURIComponent(JSON.stringify({ ...page, ...invalid })),
        })
      ).status,
      400,
    );
  }
  const download = { name: '报表.xlsx', digest: 'a'.repeat(64), size: 12 };
  for (const invalid of [
    { name: '../报表.xlsx' },
    { name: '文档.lnk' },
    { size: -1 },
    { digest: 'bad' },
  ]) {
    assert.equal((await send('reveal', JSON.stringify({ ...download, ...invalid }))).status, 400);
  }
  assert.equal((await send('reveal', 'x'.repeat(4097))).status, 413);
  const malformed = await send('excel-pdf', archive);
  assert.equal(malformed.status, process.platform === 'win32' ? 422 : 503);
  if (process.platform === 'win32') assert.match(await malformed.text(), /不支持的内容/u);
  assert.equal((await send('contents', 'text')).status, 400);
});

test(
  'local Office marks unavailable native automation for the built-in tools prompt',
  { skip: process.platform !== 'win32' },
  async (t) => {
    const server = http.createServer((request, response) => {
      void localOffice(request, response, async () => {
        throw Object.assign(new Error('Native Office automation is unavailable.'), { code: 25 });
      });
    });
    await new Promise((ok) => server.listen(0, '127.0.0.1', ok));
    t.after(
      () =>
        new Promise((ok) => {
          server.closeAllConnections();
          server.close(ok);
        }),
    );

    const origin = `http://127.0.0.1:${server.address().port}`;
    const archive = await new JSZip()
      .file('report.txt', 'Report')
      .generateAsync({ type: 'nodebuffer' });
    const response = await fetch(`${origin}/local-office/word-pdf`, {
      method: 'POST',
      headers: {
        origin,
        'x-office-helper': 'local-file',
        'content-type': 'application/octet-stream',
      },
      body: archive,
    });

    assert.equal(response.status, 503);
    assert.equal(response.headers.get('x-office-helper-error'), 'native-unavailable');
    assert.match(await response.text(), /助手内置的 DOCX\/PDF 工具/u);
  },
);

test('local Office rejects excess request bytes without retaining them', async () => {
  const origin = 'http://127.0.0.1:18765';
  let sent = false;
  const request = new Readable({
    read() {
      if (sent) return;
      sent = true;
      this.push(Buffer.alloc(4096));
    },
  });
  Object.assign(request, {
    url: '/local-office/contents',
    method: 'POST',
    headers: {
      host: '127.0.0.1:18765',
      origin,
      'x-office-helper': 'local-file',
      'content-type': 'application/octet-stream',
      'content-length': '5',
    },
    socket: { encrypted: false },
  });
  const response = {
    status: 0,
    setHeader() {},
    writeHead(status) {
      this.status = status;
      return this;
    },
    end() {
      return this;
    },
  };

  try {
    await localOffice(request, response, async () => {
      assert.fail('oversized input must be rejected before Office is started');
    });
    assert.equal(response.status, 413);
  } finally {
    request.destroy();
  }
});

test('portable server drains an active local Office request before shutdown resolves', async (t) => {
  const root = await mkdtemp(join(tmpdir(), 'office-helper-drain-'));
  await writeFile(join(root, 'index.html'), '<h1>Helper</h1>');
  const probe = http.createServer();
  await new Promise((ok) => probe.listen(0, '127.0.0.1', ok));
  const port = probe.address().port;
  await new Promise((ok) => probe.close(ok));

  let releaseRequest;
  const heldRequest = new Promise((ok) => {
    releaseRequest = ok;
  });
  let startRequest;
  const requestStarted = new Promise((ok) => {
    startRequest = ok;
  });
  const stop = await startServers(
    { siteDirectory: root, httpPort: port },
    async (_request, response) => {
      startRequest();
      await heldRequest;
      response.end('Office result');
    },
  );
  let shutdownFinished = false;
  const responsePromise = fetch(`http://127.0.0.1:${port}/local-office/word-pdf`);
  try {
    await requestStarted;
    const shutdown = stop().then(() => {
      shutdownFinished = true;
    });
    await new Promise((ok) => setImmediate(ok));
    assert.equal(shutdownFinished, false);
    releaseRequest();
    const response = await responsePromise;
    assert.equal(await response.text(), 'Office result');
    await shutdown;
    assert.equal(shutdownFinished, true);
  } finally {
    releaseRequest();
    await stop();
    await rm(root, { recursive: true, force: true });
  }
});

test('concurrent portable shutdown calls both wait for Office cleanup after client disconnect', async () => {
  const root = await mkdtemp(join(tmpdir(), 'office-helper-disconnect-'));
  await writeFile(join(root, 'index.html'), '<h1>Helper</h1>');
  const probe = http.createServer();
  await new Promise((ok) => probe.listen(0, '127.0.0.1', ok));
  const port = probe.address().port;
  await new Promise((ok) => probe.close(ok));

  let releaseOffice;
  const heldOffice = new Promise((ok) => {
    releaseOffice = ok;
  });
  let startOffice;
  const officeStarted = new Promise((ok) => {
    startOffice = ok;
  });
  let closeServerSocket;
  const serverSocketClosed = new Promise((ok) => {
    closeServerSocket = ok;
  });
  const runOffice = async () => {
    startOffice();
    await heldOffice;
    return Buffer.from('%PDF-test');
  };
  const stop = await startServers({ siteDirectory: root, httpPort: port }, (request, response) => {
    request.socket.once('close', closeServerSocket);
    return localOffice(request, response, runOffice);
  });
  let shutdownFinished = false;
  const archive = await new JSZip()
    .file('notes.txt', 'report')
    .generateAsync({ type: 'nodebuffer' });
  const client = http.request({
    hostname: '127.0.0.1',
    port,
    path: '/local-office/word-pdf',
    method: 'POST',
    headers: {
      origin: `http://127.0.0.1:${port}`,
      'x-office-helper': 'local-file',
      'content-type': 'application/octet-stream',
      'content-length': archive.length,
    },
  });
  client.on('error', () => {});
  client.end(archive);
  try {
    await officeStarted;
    client.destroy();
    await serverSocketClosed;
    const firstShutdown = stop().then(() => {
      shutdownFinished = true;
    });
    let secondShutdownFinished = false;
    const secondShutdown = stop().then(() => {
      secondShutdownFinished = true;
    });
    await new Promise((ok) => setImmediate(ok));
    assert.equal(shutdownFinished, false);
    assert.equal(secondShutdownFinished, false);
    releaseOffice();
    await Promise.all([firstShutdown, secondShutdown]);
    assert.equal(shutdownFinished, true);
    assert.equal(secondShutdownFinished, true);
  } finally {
    releaseOffice();
    client.destroy();
    await stop();
    await rm(root, { recursive: true, force: true });
  }
});

test('portable server serves built assets only and rejects hostile requests', async () => {
  const root = await mkdtemp(join(tmpdir(), 'office-helper-server-'));
  await mkdir(join(root, 'assets'));
  await mkdir(join(root, 'assets/readers'));
  const readers = [
    ['pdf-worker.js', 'application/javascript; charset=utf-8'],
    ['ocr-worker.js', 'application/javascript; charset=utf-8'],
    ['ocr-core.js', 'application/javascript; charset=utf-8'],
    ['chi_sim.traineddata.gz', 'application/gzip'],
    ['eng.traineddata.gz', 'application/gzip'],
    ['openjpeg.wasm', 'application/wasm'],
    ['Adobe-GB1-UCS2.bcmap', 'application/octet-stream'],
    ['LiberationSans-Regular.ttf', 'font/ttf'],
  ];
  for (const [name] of readers) await writeFile(join(root, 'assets/readers', name), 'resource');
  await writeFile(join(root, 'index.html'), '<h1>Helper</h1>');
  await writeFile(join(root, 'assets/app.js'), 'window.helper=true');
  await writeFile(join(root, 'private.key'), 'not-served');
  await writeFile(join(root, 'assets/private.key'), 'not-served');
  await writeFile(join(root, 'assets/native-check.js'), 'not-served');
  await writeFile(join(root, 'assets/app.js.map'), 'not-served');
  await mkdir(join(root, 'wps/writer'), { recursive: true });
  await writeFile(join(root, 'wps/writer/native-check.html'), 'not-served');
  await writeFile(join(root, 'wps/writer/index.html'), '<h1>WPS</h1>');
  const server = http.createServer(createStaticHandler(root));
  await new Promise((ok) => server.listen(0, '127.0.0.1', ok));
  const port = server.address().port;
  const request = (path, options = {}) =>
    new Promise((ok, fail) => {
      const req = http.request({ host: '127.0.0.1', port, path, ...options }, (response) => {
        assert.equal(response.headers['content-security-policy'], offlineCsp);
        let body = '';
        response.on('data', (data) => (body += data));
        response.on('end', () =>
          ok({ status: response.statusCode, body, type: response.headers['content-type'] }),
        );
      });
      req.on('error', fail);
      req.end();
    });
  try {
    assert.equal((await request('/?host=wps')).body, '<h1>Helper</h1>');
    assert.equal((await request('/assets/app.js')).status, 200);
    for (const [name, type] of readers) {
      const path = `/assets/readers/${name}`;
      assert.deepEqual(await request(path), { status: 200, body: 'resource', type });
      assert.deepEqual(await request(path, { method: 'HEAD' }), { status: 200, body: '', type });
    }
    assert.equal((await request('/private.key')).status, 404);
    assert.equal((await request('/native-check.html')).status, 404);
    assert.equal((await request('/assets/private.key')).status, 404);
    assert.equal((await request('/assets/native-check.js')).status, 404);
    assert.equal((await request('/assets/app.js.map')).status, 404);
    assert.equal((await request('/wps/writer/native-check.html')).status, 404);
    assert.equal((await request('/wps/writer/')).body, '<h1>WPS</h1>');
    assert.equal((await request('/src/main.tsx')).status, 404);
    assert.equal((await request('/assets/%2e%2e/private.key')).status, 403);
    assert.equal((await request('/assets/%5c..%5cprivate.key')).status, 403);
    assert.equal((await request('/%', {})).status, 400);
    assert.equal((await request('/', { method: 'POST' })).status, 405);
    assert.equal((await request('/', { headers: { Host: 'evil.example' } })).status, 403);
    assert.equal((await request('/', { method: 'HEAD' })).body, '');
  } finally {
    server.closeAllConnections();
    await new Promise((ok) => server.close(ok));
    await rm(root, { recursive: true, force: true });
  }
});

test('portable server refuses an assets junction pointing outside the site', async () => {
  const root = await mkdtemp(join(tmpdir(), 'office-helper-server-link-'));
  const site = join(root, 'site');
  const outside = join(root, 'outside');
  await mkdir(site);
  await mkdir(outside);
  await writeFile(join(outside, 'app.js'), 'outside-site-sentinel');
  await symlink(outside, join(site, 'assets'), process.platform === 'win32' ? 'junction' : 'dir');
  const server = http.createServer(createStaticHandler(site));
  await new Promise((ok) => server.listen(0, '127.0.0.1', ok));
  try {
    const result = await fetch(`http://127.0.0.1:${server.address().port}/assets/app.js`);
    assert.equal(result.status, 404);
    assert.ok(!(await result.text()).includes('outside-site-sentinel'));
  } finally {
    server.closeAllConnections();
    await new Promise((ok) => server.close(ok));
    await rm(root, { recursive: true, force: true });
  }
});

test('a port conflict leaves the existing service intact', async () => {
  const occupied = http.createServer((_req, res) => res.end('existing'));
  await new Promise((ok) => occupied.listen(0, '127.0.0.1', ok));
  const port = occupied.address().port;
  try {
    await assert.rejects(startServers({ siteDirectory: '.', httpPort: port }), {
      code: 'EADDRINUSE',
    });
    assert.equal(await (await fetch(`http://127.0.0.1:${port}`)).text(), 'existing');
  } finally {
    occupied.closeAllConnections();
    await new Promise((ok) => occupied.close(ok));
  }
});

test(
  'portable CLI starts and stops from a Chinese path with no npm on PATH',
  { timeout: 15000 },
  async (t) => {
    const root = await mkdtemp(join(tmpdir(), 'office-helper-cli-中文 空格-'));
    let child;
    t.after(async () => {
      if (child?.pid && child.exitCode === null && child.signalCode === null) {
        const closed = once(child, 'close');
        child.kill();
        await closed;
      }
      await rm(root, { recursive: true, force: true });
    });
    await mkdir(join(root, 'app'));
    await mkdir(join(root, 'site'));
    for (const file of ['server.mjs', 'site-policy.mjs', 'local-office.mjs', 'local-office.ps1'])
      await copyFile(new URL(`../../portable/${file}`, import.meta.url), join(root, 'app', file));
    await writeFile(join(root, 'site/index.html'), '<h1>Isolated helper</h1>');
    const probe = http.createServer();
    await new Promise((ok) => probe.listen(0, '127.0.0.1', ok));
    const port = probe.address().port;
    await new Promise((ok) => probe.close(ok));
    const config = join(root, 'runtime fixture.json');
    await writeFile(
      config,
      JSON.stringify({ siteDirectory: join(root, 'site'), httpPort: port, office: false }),
    );
    const systemPath =
      process.platform === 'win32' ? join(process.env.WINDIR, 'System32') : '/nonexistent';
    child = spawn(process.execPath, [join(root, 'app/server.mjs'), config], {
      cwd: root,
      env: {
        ...process.env,
        PATH: systemPath,
        NODE_PATH: '',
        NODE_OPTIONS: '',
        LOCALAPPDATA: join(root, 'local'),
        APPDATA: join(root, 'roaming'),
      },
      stdio: ['pipe', 'pipe', 'pipe'],
      windowsHide: true,
    });
    const closed = once(child, 'close');
    let stderr = '';
    child.stderr.setEncoding('utf8').on('data', (chunk) => {
      stderr += chunk;
    });
    const ready = await new Promise((ok, fail) => {
      let stdout = '';
      child.once('error', fail);
      child.once('exit', (code) =>
        fail(new Error(`Portable child exited early (${code}): ${stderr}`)),
      );
      child.stdout.setEncoding('utf8').on('data', (chunk) => {
        stdout += chunk;
        if (stdout.includes('\n')) {
          try {
            ok(JSON.parse(stdout.split('\n')[0]));
          } catch (error) {
            fail(error);
          }
        }
      });
    });
    assert.equal(ready.ready, true);
    assert.equal(ready.httpPort, port);
    assert.equal('httpsPort' in ready, false);
    assert.equal(
      (await (await fetch(`http://127.0.0.1:${port}/health`)).json()).product,
      'office-helper-portable',
    );
    assert.equal(
      await (await fetch(`http://127.0.0.1:${port}/`)).text(),
      '<h1>Isolated helper</h1>',
    );
    assert.equal((await fetch(`http://127.0.0.1:${port}/native-check.html`)).status, 404);
    child.stdin.end('stop\n');
    assert.deepEqual(await closed, [0, null]);
    assert.equal(stderr, '');
    const released = http.createServer();
    await new Promise((ok, fail) => {
      released.once('error', fail);
      released.listen(port, '127.0.0.1', ok);
    });
    await new Promise((ok) => released.close(ok));
  },
);
