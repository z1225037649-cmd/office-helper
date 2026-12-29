import assert from 'node:assert/strict';
import { test } from 'node:test';
import { copyFile, mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { build, createServer } from 'vite';
import { inspectPortableSite } from '../../portable/package-policy.mjs';
import { isPortableSitePath, requiredPortableSiteFiles } from '../../portable/site-policy.mjs';
import { productionPublicAssetPaths } from '../../scripts/production-public-assets-plugin.mjs';

const projectRoot = resolve(dirname(fileURLToPath(import.meta.url)), '../..');
const configFile = join(projectRoot, 'vite.config.ts');

test('production public assets follow the portable site allowlist', () => {
  const expected = [
    ...requiredPortableSiteFiles.filter((path) => path !== 'index.html'),
    'assets/icon-80.png',
  ].sort();

  assert.deepEqual(productionPublicAssetPaths, expected);
  for (const path of productionPublicAssetPaths) assert.equal(isPortableSitePath(path), true, path);
});

test('built panels retry failed module URLs and reuse successful imports', async (t) => {
  await mkdir(join(projectRoot, '.local'), { recursive: true });
  const root = await mkdtemp(join(projectRoot, '.local', 'vite-panel-'));
  t.after(() => rm(root, { recursive: true, force: true }));
  await writeFile(
    join(root, 'entry.js'),
    "export const open = () => import('./Panel.tsx'); export const other = () => import('./Other.tsx');",
  );
  // Rejected module evaluations stay cached by URL, as do failed loads in WPS.
  await writeFile(
    join(root, 'Panel.tsx'),
    `export const query = new URL(import.meta.url).search;
     if (query !== '?retry=2') throw new Error('failed' + query);`,
  );
  await writeFile(join(root, 'Other.tsx'), 'export const query = new URL(import.meta.url).search;');
  await build({
    root,
    configFile,
    publicDir: join(projectRoot, 'public'),
    logLevel: 'silent',
    build: {
      lib: { entry: join(root, 'entry.js'), formats: ['es'], fileName: () => 'entry.mjs' },
    },
  });
  const entry = await import(pathToFileURL(join(root, 'dist', 'entry.mjs')).href);
  await assert.rejects(entry.open(), { message: 'failed' });
  assert.equal((await entry.other()).query, '');
  await assert.rejects(entry.open(), { message: 'failed?retry=1' });
  const loaded = await entry.open();
  assert.equal(loaded.query, '?retry=2');
  assert.equal(await entry.open(), loaded);
});

test('a production Vite build excludes DEV evidence while the dev server still serves it', async (t) => {
  await mkdir(join(projectRoot, '.local'), { recursive: true });
  const workRoot = await mkdtemp(join(projectRoot, '.local', 'vite-public-'));
  const previousTemp = process.env.TEMP;
  const previousTmp = process.env.TMP;
  let server;
  process.env.TEMP = workRoot;
  process.env.TMP = workRoot;
  t.after(async () => {
    try {
      // Stop Vite's watcher and dependency scan before removing their files.
      await server?.close();
    } finally {
      if (previousTemp === undefined) delete process.env.TEMP;
      else process.env.TEMP = previousTemp;
      if (previousTmp === undefined) delete process.env.TMP;
      else process.env.TMP = previousTmp;
      await rm(workRoot, { recursive: true, force: true });
    }
  });
  const outDir = join(workRoot, 'dist');
  const publicDir = join(workRoot, 'public');
  for (const fileName of productionPublicAssetPaths) {
    const destination = join(publicDir, fileName);
    await mkdir(dirname(destination), { recursive: true });
    await copyFile(join(projectRoot, 'public', fileName), destination);
  }
  // The release checkout must not depend on another worktree's live acceptance pointer.
  const buildId = '1'.repeat(64);
  const fixtures = {
    'acceptance-current.json': JSON.stringify({ buildId }),
    'acceptance-current.before-5204d0c7.json': JSON.stringify({ buildId }),
    [`acceptance-snapshots/${buildId}/index.html`]: '<title>DEV acceptance fixture</title>',
    [`acceptance-integrity-probes/${buildId}/positive.html`]:
      '<title>DEV integrity fixture</title>',
    'word-body-probes/20261211-r1/index.html': '<title>DEV body fixture</title>',
    'word-package-probes/20261207-r2/index.html': '<title>DEV package fixture</title>',
  };
  for (const [fileName, content] of Object.entries(fixtures)) {
    const destination = join(publicDir, fileName);
    await mkdir(dirname(destination), { recursive: true });
    await writeFile(destination, content);
  }

  const built = await build({
    configFile,
    root: projectRoot,
    publicDir,
    mode: 'production',
    logLevel: 'silent',
    build: { outDir, emptyOutDir: true },
  });

  // A static back-reference would fetch the original, failed URL again,
  // even if the parent has already recovered via a fresh dynamic import.
  const chunks = built.output.filter((item) => item.type === 'chunk');
  for (const name of ['SheetBatchTool', 'SheetTools']) {
    const panel = chunks.find((chunk) => chunk.name === name);
    assert.ok(panel?.isDynamicEntry, name);
    for (const chunk of chunks) {
      assert.ok(!chunk.imports.includes(panel.fileName), `${chunk.name} depends on ${name}`);
    }
  }
  const inspected = await inspectPortableSite(outDir);
  assert.ok(inspected.some((file) => file.path === 'assets/icon-80.png'));
  const styles = inspected.filter((file) => file.path.endsWith('.css'));
  assert.equal(styles.length, 1, 'a panel retry must not depend on a failed CSS preload');
  const html = await readFile(join(outDir, 'index.html'), 'utf8');
  assert.ok(html.includes(styles[0].path));
  const css = await readFile(join(outDir, styles[0].path), 'utf8');
  assert.ok(css.includes('.pdf-edit-panel'));
  assert.ok(css.includes('.word-tools'));
  const fileTools = inspected.find((file) => /^assets\/FileTools-.*\.js$/u.test(file.path));
  assert.ok(fileTools && !html.includes(fileTools.path), 'tool code still loads on demand');
  for (const path of [
    'acceptance-current.json',
    'acceptance-current.before-5204d0c7.json',
    'acceptance-snapshots',
    'acceptance-integrity-probes',
    'word-body-probes',
    'word-package-probes',
  ]) {
    await assert.rejects(readFile(join(outDir, path)));
  }

  server = await createServer({
    configFile,
    root: projectRoot,
    publicDir,
    logLevel: 'silent',
    server: { host: '127.0.0.1', port: 0, strictPort: false },
  });
  await server.listen();
  const address = server.httpServer?.address();
  assert.ok(address && typeof address === 'object');
  const origin = `http://127.0.0.1:${address.port}`;
  const currentResponse = await fetch(`${origin}/acceptance-current.json`);
  assert.equal(currentResponse.status, 200);
  const current = await currentResponse.json();
  assert.match(current.buildId, /^[a-f0-9]{64}$/u);
  for (const path of [
    `/acceptance-snapshots/${current.buildId}/index.html`,
    `/acceptance-integrity-probes/${current.buildId}/positive.html`,
    '/word-body-probes/20261211-r1/index.html',
    '/word-package-probes/20261207-r2/index.html',
    '/wps/sheet/main.js',
  ]) {
    const response = await fetch(new URL(path, origin));
    assert.equal(response.status, 200, path);
  }
});
