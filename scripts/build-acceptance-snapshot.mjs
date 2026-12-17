import { mkdir, mkdtemp, writeFile } from 'node:fs/promises';
import { dirname, join, resolve, relative, sep } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { build as viteBuild } from 'vite';
import react from '@vitejs/plugin-react';
import { buildEntrySource, renderIndexHtml } from './acceptance-snapshot-templates.mjs';
import {
  BUILD_CONFIGURATION,
  MANIFEST_SCHEMA,
  MANIFEST_NAME,
  EXTERNAL_RUNTIME_DEPENDENCIES,
  assertOutsideSources,
  canonicalJson,
  captureSources,
  installedToolVersions,
  inventory,
  importReferences,
  jsonBytes,
  sameSourceSnapshots,
  sha256,
  sourceManifest,
  sourcePaths,
  sri,
  verifyAcceptanceSnapshot,
  writeNewFile,
} from './acceptance-snapshot-support.mjs';

export async function buildAcceptanceSnapshot({ projectRoot, targetDir, workRoot }) {
  if (process.env.NODE_ENV && process.env.NODE_ENV !== 'production')
    throw new Error('NODE_ENV must be absent or production; DEV builds are not accepted.');
  projectRoot = resolve(projectRoot);
  targetDir = resolve(targetDir);
  workRoot = resolve(workRoot);
  assertOutsideSources(projectRoot, targetDir);
  assertOutsideSources(projectRoot, workRoot);
  const workFromTarget = relative(targetDir, workRoot);
  if (!workFromTarget || (workFromTarget !== '..' && !workFromTarget.startsWith(`..${sep}`)))
    throw new Error('Intermediate/work files must be outside the final target directory.');
  // EEXIST is intentional. Neither a successful snapshot nor a failed target is reused.
  await mkdir(targetDir);
  await mkdir(workRoot, { recursive: true });
  const workDirectory = await mkdtemp(join(workRoot, 'build-'));
  const temporaryKeys = ['TMP', 'TEMP', 'TMPDIR'];
  const previousTemporaryEnvironment = Object.fromEntries(
    temporaryKeys.map((key) => [key, process.env[key]]),
  );
  try {
    const temporaryDirectory = join(workDirectory, 'temp');
    await mkdir(temporaryDirectory);
    for (const key of temporaryKeys) process.env[key] = temporaryDirectory;
    const toolDirectory = dirname(fileURLToPath(import.meta.url));
    const paths = await sourcePaths(projectRoot, toolDirectory);
    const before = await captureSources(paths);
    await writeNewFile(workDirectory, 'source-snapshot-before.json', jsonBytes(before));
    const toolVersions = await installedToolVersions(projectRoot);
    const sources = sourceManifest(before, toolVersions);
    const buildId = sha256(canonicalJson(sources));
    const entry = join(workDirectory, 'acceptance-entry.ts');
    await writeNewFile(workDirectory, 'acceptance-entry.ts', buildEntrySource(buildId));
    const config = {
      ...BUILD_CONFIGURATION,
      root: projectRoot,
      cacheDir: join(workDirectory, 'vite-cache'),
      plugins: [react({ jsxRuntime: 'automatic' })],
      build: {
        ...BUILD_CONFIGURATION.build,
        outDir: targetDir,
        rollupOptions: {
          ...BUILD_CONFIGURATION.build.rollupOptions,
          input: entry,
          output: { ...BUILD_CONFIGURATION.build.rollupOptions.output },
        },
      },
    };
    const built = await viteBuild(config);
    const outputs = Array.isArray(built) ? built : [built];
    if (outputs.length !== 1 || !Array.isArray(outputs[0]?.output))
      throw new Error('Expected one Rollup output.');
    const chunks = outputs[0].output.filter((item) => item.type === 'chunk');
    if (
      chunks.length !== 1 ||
      !chunks[0].isEntry ||
      chunks[0].imports.length ||
      chunks[0].dynamicImports.length ||
      (await importReferences(chunks[0].code)).length
    )
      throw new Error('All business JavaScript must be inlined into one entry without imports.');
    const currentPaths = await sourcePaths(projectRoot, toolDirectory);
    if (canonicalJson(currentPaths) !== canonicalJson(paths))
      throw new Error('Source inventory changed during build.');
    const after = await captureSources(currentPaths);
    await writeNewFile(workDirectory, 'source-snapshot-after.json', jsonBytes(after));
    if (!sameSourceSnapshots(before, after))
      throw new Error('Source bytes or stat identities changed during build.');
    if (canonicalJson(await installedToolVersions(projectRoot)) !== canonicalJson(toolVersions))
      throw new Error('Tool versions changed during build.');
    const emitted = [];
    for (const item of outputs[0].output) {
      const data = item.type === 'chunk' ? Buffer.from(item.code) : Buffer.from(item.source);
      await writeNewFile(targetDir, item.fileName, data);
      emitted.push({ path: item.fileName, data });
    }
    const script = { path: chunks[0].fileName, integrity: sri(Buffer.from(chunks[0].code)) };
    const styles = emitted
      .filter((item) => /\.css$/iu.test(item.path))
      .sort((a, b) => (a.path < b.path ? -1 : a.path > b.path ? 1 : 0))
      .map(({ path, data }) => ({ path, integrity: sri(data) }));
    await writeNewFile(targetDir, 'index.html', renderIndexHtml({ buildId, script, styles }));
    await writeNewFile(targetDir, 'source-manifest.json', jsonBytes(sources));
    await writeNewFile(targetDir, 'source-snapshot-before.json', jsonBytes(before));
    await writeNewFile(targetDir, 'source-snapshot-after.json', jsonBytes(after));
    await writeNewFile(
      targetDir,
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
      files: await inventory(targetDir),
    };
    await writeNewFile(targetDir, MANIFEST_NAME, jsonBytes(manifest));
    const manifestSha256 = sha256(jsonBytes(manifest));
    const validation = await verifyAcceptanceSnapshot(targetDir, {
      expectedManifestSha256: manifestSha256,
    });
    if (!validation.pass)
      throw new Error(`Snapshot validation failed: ${validation.errors.join('; ')}`);
    const finalPaths = await sourcePaths(projectRoot, toolDirectory);
    const finalSnapshot = await captureSources(finalPaths);
    await writeNewFile(workDirectory, 'source-snapshot-final.json', jsonBytes(finalSnapshot));
    if (
      canonicalJson(finalPaths) !== canonicalJson(paths) ||
      !sameSourceSnapshots(before, finalSnapshot)
    )
      throw new Error(
        'Source inventory, bytes, or stat identities changed before the final build check.',
      );
    if (canonicalJson(await installedToolVersions(projectRoot)) !== canonicalJson(toolVersions))
      throw new Error('Tool versions changed before the final build check.');
    const result = {
      schema: 1,
      status: 'PASS_STATIC_SNAPSHOT_BUILD_AND_VALIDATION',
      projectRoot,
      targetDir,
      workDirectory,
      buildId,
      manifestSha256,
      sourceFiles: paths.length,
      sourceFinalCheck: true,
      validation,
      nativeLoaded: false,
      completeVersionBinding: false,
    };
    await writeNewFile(workDirectory, 'build-result.json', jsonBytes(result));
    return result;
  } catch (error) {
    await writeNewFile(
      workDirectory,
      'build-failure.json',
      jsonBytes({
        schema: 1,
        status: 'FAIL_PRESERVED_NO_RETRY',
        message: error.message,
        projectRoot,
        targetDir,
        workDirectory,
      }),
    );
    error.workDirectory = workDirectory;
    throw error;
  } finally {
    for (const key of temporaryKeys) {
      if (previousTemporaryEnvironment[key] === undefined) delete process.env[key];
      else process.env[key] = previousTemporaryEnvironment[key];
    }
  }
}

function argumentsFor(argv) {
  const known = new Set([
    '--project-root',
    '--out-dir',
    '--work-root',
    '--verify',
    '--expected-manifest-sha256',
    '--report',
  ]);
  const result = {};
  for (let index = 0; index < argv.length; index += 2) {
    const name = argv[index];
    if (!known.has(name) || !argv[index + 1] || argv[index + 1].startsWith('--') || name in result)
      throw new Error(`Unknown, repeated, or incomplete option: ${name}`);
    result[name] = argv[index + 1];
  }
  return result;
}

async function main() {
  let args;
  let result;
  try {
    args = argumentsFor(process.argv.slice(2));
    if (args['--verify']) {
      result = await verifyAcceptanceSnapshot(resolve(args['--verify']), {
        expectedManifestSha256: args['--expected-manifest-sha256'],
      });
      if (!result.pass) process.exitCode = 1;
    } else {
      if (!args['--project-root'] || !args['--out-dir'] || !args['--work-root'])
        throw new Error(
          'Build requires --project-root, --out-dir, and --work-root. Verification uses --verify.',
        );
      result = await buildAcceptanceSnapshot({
        projectRoot: args['--project-root'],
        targetDir: args['--out-dir'],
        workRoot: args['--work-root'],
      });
    }
  } catch (error) {
    process.exitCode = 1;
    result = {
      schema: 1,
      status: 'FAIL_PRESERVED_NO_RETRY',
      message: error.message,
      workDirectory: error.workDirectory ?? null,
    };
  }
  if (args?.['--report']) {
    try {
      await writeFile(resolve(args['--report']), jsonBytes(result), { flag: 'wx' });
    } catch (error) {
      process.exitCode = 1;
      console.error(`Report was not written (create-new only): ${error.message}`);
    }
  }
  console.log(JSON.stringify(result, null, 2));
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href)
  await main();
