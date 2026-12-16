import { before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { cp, mkdir, mkdtemp, readFile, unlink, writeFile } from 'node:fs/promises';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { buildAcceptanceSnapshot } from '../scripts/build-acceptance-snapshot.mjs';
import { buildEntrySource, renderIndexHtml } from '../scripts/acceptance-snapshot-templates.mjs';
import {
  MANIFEST_NAME,
  MANIFEST_SCHEMA,
  EXTERNAL_RUNTIME_DEPENDENCIES,
  canonicalJson,
  captureSources,
  installedToolVersions,
  inventory,
  jsonBytes,
  readStableFile,
  safeRelativePath,
  sha256,
  sourceManifest,
  sourcePaths,
  sri,
  verifyAcceptanceSnapshot,
  writeNewFile,
} from '../scripts/acceptance-snapshot-support.mjs';

const candidate = resolve(dirname(fileURLToPath(import.meta.url)), '..');
let run;
let baseline;
let baselineManifestHash;

async function manifestAt(root) {
  return JSON.parse(await readFile(join(root, MANIFEST_NAME), 'utf8'));
}

async function rewriteManifest(root, change = () => {}) {
  const manifest = await manifestAt(root);
  change(manifest);
  manifest.files = await inventory(root);
  await writeFile(join(root, MANIFEST_NAME), jsonBytes(manifest));
  return manifest;
}

async function fresh(name) {
  const destination = join(run, name);
  await cp(baseline, destination, { recursive: true, errorOnExist: true, force: false });
  return destination;
}

async function replaceBusinessJs(root, mutate) {
  const manifest = await manifestAt(root);
  const path = manifest.javascript.entry;
  const code = mutate(await readFile(join(root, path), 'utf8'));
  await writeFile(join(root, path), code);
  const script = { path, integrity: sri(Buffer.from(code)) };
  const styles = manifest.sri
    .filter((entry) => entry.kind === 'style')
    .map(({ path, integrity }) => ({ path, integrity }));
  await writeFile(
    join(root, 'index.html'),
    renderIndexHtml({ buildId: manifest.buildId, script, styles }),
  );
  await rewriteManifest(root, (value) => {
    value.sri = [
      { kind: 'script', ...script },
      ...styles.map((style) => ({ kind: 'style', ...style })),
    ];
  });
}

before(async () => {
  const work = join(candidate, '.local', 'acceptance-snapshot-tests');
  await mkdir(work, { recursive: true });
  run = await mkdtemp(join(work, 'run-'));
  const project = join(run, 'fixture-project');
  await mkdir(join(project, 'src'), { recursive: true });
  await writeNewFile(project, 'src/main.tsx', 'document.body.textContent = "fixture only";\n');
  await writeNewFile(
    project,
    'package.json',
    '{"name":"snapshot-validation-fixture","private":true}\n',
  );
  await writeNewFile(project, 'package-lock.json', '{"lockfileVersion":3}\n');
  await writeNewFile(project, 'tsconfig.json', '{"compilerOptions":{"target":"ES2022"}}\n');
  const paths = await sourcePaths(project, join(candidate, 'scripts'));
  const before = await captureSources(paths);
  const sources = sourceManifest(before, await installedToolVersions());
  const buildId = sha256(canonicalJson(sources));
  const after = await captureSources(paths);
  baseline = join(run, 'valid-artifact');
  await mkdir(baseline);
  const code = `const buildId=${JSON.stringify(buildId)};document.body.dataset.acceptanceBuildId=buildId;console.log('acceptance-build-information','production');export {};\n`;
  const css = 'body{color:#123456}\n';
  const script = { path: 'assets/product-fixture.js', integrity: sri(Buffer.from(code)) };
  const styles = [{ path: 'assets/product-fixture.css', integrity: sri(Buffer.from(css)) }];
  await writeNewFile(baseline, script.path, code);
  await writeNewFile(baseline, styles[0].path, css);
  await writeNewFile(baseline, 'index.html', renderIndexHtml({ buildId, script, styles }));
  await writeNewFile(baseline, 'source-manifest.json', jsonBytes(sources));
  await writeNewFile(baseline, 'source-snapshot-before.json', jsonBytes(before));
  await writeNewFile(baseline, 'source-snapshot-after.json', jsonBytes(after));
  await writeNewFile(
    baseline,
    'build-info.json',
    jsonBytes({
      schema: 1,
      buildId,
      sourceManifestSha256: buildId,
      mode: 'production',
      sourceVerification: 'stat-read-stat-before-and-after',
      externalRuntimeDependencies: EXTERNAL_RUNTIME_DEPENDENCIES,
    }),
  );
  const manifest = {
    schema: MANIFEST_SCHEMA,
    buildId,
    sourceManifestSha256: buildId,
    mode: 'production',
    immutablePolicy:
      'Unique path; create-new build; do not overwrite after publication. Not a signature or write protection.',
    javascript: { count: 1, entry: script.path, imports: 'none' },
    sri: [{ kind: 'script', ...script }, ...styles.map((style) => ({ kind: 'style', ...style }))],
    externalRuntimeDependencies: EXTERNAL_RUNTIME_DEPENDENCIES,
    files: await inventory(baseline),
  };
  await writeNewFile(baseline, MANIFEST_NAME, jsonBytes(manifest));
  baselineManifestHash = sha256(jsonBytes(manifest));
});

describe('independent acceptance-snapshot validation', () => {
  it('accepts the complete synthetic artifact with an external trusted manifest hash', async () => {
    const result = await verifyAcceptanceSnapshot(baseline, {
      expectedManifestSha256: baselineManifestHash,
    });
    assert.equal(result.pass, true, result.errors.join('\n'));
    assert.ok(result.checks.length >= 20);
    assert.equal(
      (await manifestAt(baseline)).files.some((file) => file.path === MANIFEST_NAME),
      false,
    );
  });

  it('shows a static loading message and rejects an empty root in a new snapshot', async () => {
    const root = await fresh('missing-startup-message');
    const html = await readFile(join(root, 'index.html'), 'utf8');
    assert.match(html, /<div id="root">\s*<div role="status"[^>]*>\s*<strong>正在打开小帮手/u);
    const empty = html.replace(
      /<div id="root">[\s\S]*?<\/div>\s*<\/div>/u,
      '<div id="root"></div>',
    );
    await writeFile(join(root, 'index.html'), empty);
    await rewriteManifest(root);
    const result = await verifyAcceptanceSnapshot(root);
    assert.equal(result.pass, false);
    assert.ok(result.errors.includes('trusted HTML template, local paths and exact SRI'));
  });

  it('detects JavaScript byte tampering', async () => {
    const root = await fresh('tampered-js');
    const manifest = await manifestAt(root);
    await writeFile(join(root, manifest.javascript.entry), '// changed\n', { flag: 'a' });
    const result = await verifyAcceptanceSnapshot(root);
    assert.equal(result.pass, false);
    assert.ok(result.errors.includes('exact artifact inventory and SHA-256'));
    assert.ok(result.errors.includes('SRI bound to actual JS and CSS bytes'));
  });

  it('detects a missing artifact', async () => {
    const root = await fresh('missing-css');
    await unlink(join(root, 'assets/product-fixture.css'));
    const result = await verifyAcceptanceSnapshot(root);
    assert.equal(result.pass, false);
    assert.ok(result.errors.includes('exact artifact inventory and SHA-256'));
  });

  it('detects an additional unlisted artifact', async () => {
    const root = await fresh('extra-file');
    await writeNewFile(root, 'unexpected.txt', 'unlisted');
    const result = await verifyAcceptanceSnapshot(root);
    assert.equal(result.pass, false);
    assert.ok(result.errors.includes('exact artifact inventory and SHA-256'));
  });

  it('detects bad HTML SRI even after its file SHA is refreshed', async () => {
    const root = await fresh('bad-html-sri');
    const html = await readFile(join(root, 'index.html'), 'utf8');
    await writeFile(
      join(root, 'index.html'),
      html.replace(/integrity="sha384-[^"]+"/u, 'integrity="sha384-bad"'),
    );
    await rewriteManifest(root);
    const result = await verifyAcceptanceSnapshot(root);
    assert.equal(result.pass, false);
    assert.ok(result.errors.includes('trusted HTML template, local paths and exact SRI'));
  });

  it('detects changed CSS when the file list is refreshed but SRI remains stale', async () => {
    const root = await fresh('stale-css-sri');
    await writeFile(join(root, 'assets/product-fixture.css'), 'body{display:none}\n');
    await rewriteManifest(root);
    const result = await verifyAcceptanceSnapshot(root);
    assert.equal(result.pass, false);
    assert.ok(result.errors.includes('SRI bound to actual JS and CSS bytes'));
  });

  it('rejects a second JavaScript chunk even if it is added to the file manifest', async () => {
    const root = await fresh('second-js');
    await writeNewFile(root, 'assets/extra.js', 'export const extra = true;\n');
    await rewriteManifest(root);
    const result = await verifyAcceptanceSnapshot(root);
    assert.equal(result.pass, false);
    assert.ok(result.errors.includes('exactly one business JavaScript output'));
  });

  for (const [name, importStatement] of [
    ['external-static-import', 'import "https://example.invalid/external.js";\n'],
    ['local-dynamic-import', 'void import("./unbundled.js");\n'],
    ['computed-dynamic-import', 'void import(globalThis.nextModule);\n'],
  ]) {
    it(`rejects ${name} after recomputing artifact hashes and SRI`, async () => {
      const root = await fresh(name);
      await replaceBusinessJs(root, (code) => importStatement + code);
      const result = await verifyAcceptanceSnapshot(root);
      assert.equal(result.pass, false);
      assert.ok(result.errors.includes('all module imports inlined; no external/dynamic imports'));
    });
  }

  it('rejects buildId inconsistent with the source manifest', async () => {
    const root = await fresh('wrong-build-id');
    await rewriteManifest(root, (manifest) => {
      manifest.buildId = '0'.repeat(64);
    });
    const result = await verifyAcceptanceSnapshot(root);
    assert.equal(result.pass, false);
    assert.ok(result.errors.includes('source-derived 64-hex build ID'));
  });

  it('detects a changed source list even when the file inventory is refreshed', async () => {
    const root = await fresh('changed-source-list');
    const sources = JSON.parse(await readFile(join(root, 'source-manifest.json'), 'utf8'));
    sources.files[0].sha256 = '1'.repeat(64);
    await writeFile(join(root, 'source-manifest.json'), jsonBytes(sources));
    await rewriteManifest(root);
    const result = await verifyAcceptanceSnapshot(root);
    assert.equal(result.pass, false);
    assert.ok(result.errors.includes('source-derived 64-hex build ID'));
    assert.ok(result.errors.includes('source snapshots bound to complete source list'));
  });

  it('rejects source identity drift without treating unchanged content as sufficient', async () => {
    const root = await fresh('source-metadata-drift');
    const after = JSON.parse(await readFile(join(root, 'source-snapshot-after.json'), 'utf8'));
    after.entries[0].ctimeNs = String(BigInt(after.entries[0].ctimeNs) + 1n);
    await writeFile(join(root, 'source-snapshot-after.json'), jsonBytes(after));
    await rewriteManifest(root);
    const result = await verifyAcceptanceSnapshot(root);
    assert.equal(result.pass, false);
    assert.ok(result.errors.includes('source identities unchanged at build end'));
  });

  it('detects changed control manifest against the pinned external SHA', async () => {
    const root = await fresh('changed-control-manifest');
    await rewriteManifest(root, (manifest) => {
      manifest.extra = 'changed';
    });
    const result = await verifyAcceptanceSnapshot(root, {
      expectedManifestSha256: baselineManifestHash,
    });
    assert.equal(result.pass, false);
    assert.ok(result.errors.includes('trusted manifest SHA-256'));
  });

  it('does not overwrite a prior target or create work for that rejected attempt', async () => {
    const workRoot = join(run, 'should-not-be-created');
    await assert.rejects(
      buildAcceptanceSnapshot({
        projectRoot: join(run, 'fixture-project'),
        targetDir: baseline,
        workRoot,
      }),
      { code: 'EEXIST' },
    );
    assert.equal(sha256(await readFile(join(baseline, MANIFEST_NAME))), baselineManifestHash);
  });

  it('rejects intermediates inside the final artifact before any build', async () => {
    const root = join(run, 'not-created');
    await assert.rejects(
      buildAcceptanceSnapshot({
        projectRoot: join(run, 'fixture-project'),
        targetDir: root,
        workRoot: join(root, 'work'),
      }),
      /outside the final target/u,
    );
  });

  it('rejects unsafe manifest/output paths', () => {
    for (const path of [
      '../outside',
      '/absolute',
      'C:/drive',
      'a\\b',
      'a/../b',
      './a',
      'a//b',
      'a\u0000b',
    ])
      assert.equal(safeRelativePath(path), false, path);
    assert.equal(safeRelativePath('assets/product-hash.js'), true);
  });

  it('detects a stat-read-stat race through the real reader contract', async () => {
    const stat = (mtimeNs) => ({
      size: 3n,
      mtimeNs,
      birthtimeNs: 1n,
      ctimeNs: 2n,
      dev: 1n,
      ino: 1n,
      isFile: () => true,
      isSymbolicLink: () => false,
    });
    let reads = 0;
    await assert.rejects(
      readStableFile('synthetic-race', {
        lstat: async () => stat(++reads === 1 ? 10n : 11n),
        readFile: async () => Buffer.from('abc'),
      }),
      /changed during stat-read-stat/u,
    );
  });

  it('keeps the full ID in a normal-flow collapsible UI and imports the unchanged product entry', () => {
    const buildId = 'a'.repeat(64);
    const entry = buildEntrySource(buildId);
    assert.match(entry, /import '\/src\/main\.tsx'/u);
    assert.ok(entry.includes(buildId));
    assert.match(entry, /createElement\('details'\)/u);
    assert.match(entry, /insertBefore/u);
    assert.doesNotMatch(entry, /position\s*:\s*(?:fixed|absolute)/u);
    assert.match(entry, /import\.meta\.env\.PROD/u);
    assert.match(entry, /dataset\.acceptanceMode = 'production'/u);
  });
});
