import { createHash } from 'node:crypto';
import { mkdir, readFile, stat, writeFile } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { dirname, join, relative, resolve, sep } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { build } from 'vite';

const projectRoot = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const sourceNames = [
  'word-package-probe.html',
  'src/dev/word-package-probe-page.ts',
  'src/dev/word-package-probe-session.ts',
  'src/dev/word-package-probe.ts',
  'scripts/build-word-package-probe.mjs',
  'package.json',
  'package-lock.json',
  'tsconfig.json',
];
const configuration = {
  mode: 'production',
  target: 'es2022',
  base: './',
  minify: 'esbuild',
  configFile: false,
  envDir: false,
  publicDir: false,
  plugins: [],
  entry: 'src/dev/word-package-probe-page.ts',
  inlineDynamicImports: true,
  entryFileNames: 'probe.js',
  sourcemap: false,
  write: false,
};
const hash = (bytes) => createHash('sha256').update(bytes).digest('hex');
const sri = (bytes) => 'sha384-' + createHash('sha384').update(bytes).digest('base64');
const json = (value) => JSON.stringify(value, null, 2) + '\n';

async function sourceSnapshot() {
  return Promise.all(
    sourceNames.map(async (name) => {
      const path = join(projectRoot, name);
      const before = await stat(path, { bigint: true });
      const bytes = await readFile(path);
      const after = await stat(path, { bigint: true });
      const fields = (value) =>
        Object.fromEntries(
          ['size', 'mtimeNs', 'birthtimeNs', 'ctimeNs', 'dev', 'ino'].map((field) => [
            field,
            String(value[field]),
          ]),
        );
      if (
        !before.isFile() ||
        !after.isFile() ||
        json(fields(before)) !== json(fields(after)) ||
        BigInt(bytes.length) !== after.size
      )
        throw new Error(`Source changed during read: ${name}`);
      return { path: name, sha256: hash(bytes), ...fields(after) };
    }),
  );
}

/** Builds only the probe; no root Vite config, business entry, public copy or server is run. */
export async function buildWordPackageProbe({ outDir, workDir }) {
  if (process.env.NODE_ENV && process.env.NODE_ENV !== 'production')
    throw new Error('Probe builds require NODE_ENV to be absent or production.');
  outDir = resolve(outDir);
  workDir = resolve(workDir);
  for (const [parent, child] of [
    [outDir, workDir],
    [workDir, outDir],
  ]) {
    const childPath = relative(parent, child);
    if (!childPath || (childPath !== '..' && !childPath.startsWith(`..${sep}`)))
      throw new Error('Output and work directories must be separate.');
  }
  for (const path of [outDir, workDir]) {
    const fromSources = relative(join(projectRoot, 'src'), path);
    if (!fromSources || (fromSources !== '..' && !fromSources.startsWith(`..${sep}`)))
      throw new Error('Build directories must stay outside src.');
  }
  await mkdir(outDir, { recursive: false }); // Refuse to overwrite any previous build.
  await mkdir(workDir, { recursive: false });
  const before = await sourceSnapshot();
  const require = createRequire(import.meta.url);
  const tools = Object.fromEntries(
    ['vite', 'rollup', 'esbuild'].map((name) => [name, require(`${name}/package.json`).version]),
  );
  const sourceManifest = {
    schema: 'word-package-probe-build/v1',
    configuration,
    tools,
    nodeVersion: process.version,
    sources: before.map(({ path, sha256, size }) => ({ path, sha256, bytes: size })),
  };
  const buildId = hash(json(sourceManifest));
  const result = await build({
    root: projectRoot,
    configFile: false,
    envDir: false,
    envPrefix: [],
    publicDir: false,
    base: './',
    mode: 'production',
    plugins: [],
    logLevel: 'warn',
    cacheDir: join(workDir, 'cache'),
    define: { __WORD_PACKAGE_PROBE_BUILD_ID__: JSON.stringify(buildId) },
    build: {
      target: 'es2022',
      minify: 'esbuild',
      sourcemap: false,
      emptyOutDir: false,
      outDir,
      write: false,
      rollupOptions: {
        input: join(projectRoot, configuration.entry),
        output: { inlineDynamicImports: true, entryFileNames: 'probe.js' },
      },
    },
  });
  if (Array.isArray(result) || !('output' in result) || result.output.length !== 1)
    throw new Error('Expected one standalone probe output.');
  const chunk = result.output[0];
  if (
    chunk.type !== 'chunk' ||
    !chunk.isEntry ||
    chunk.imports.length ||
    chunk.dynamicImports.length
  )
    throw new Error('Probe must be one entry without imported runtime modules.');
  const modules = Object.keys(chunk.modules)
    .map((path) => relative(projectRoot, path).split(sep).join('/'))
    .sort();
  const expected = sourceNames.filter((name) => name.endsWith('.ts')).sort();
  if (json(modules) !== json(expected))
    throw new Error(`Unexpected probe module graph: ${json(modules)}`);
  const scriptBytes = Buffer.from(chunk.code);
  const sourceHtml = await readFile(join(projectRoot, 'word-package-probe.html'), 'utf8');
  const originalScript =
    '<script type="module" src="/src/dev/word-package-probe-page.ts"></script>';
  if (sourceHtml.split(originalScript).length !== 2)
    throw new Error('Expected one probe entry in HTML.');
  const htmlBytes = Buffer.from(
    sourceHtml.replace(
      originalScript,
      `<script type="module" src="./probe.js" integrity="${sri(scriptBytes)}" crossorigin="anonymous"></script>`,
    ),
  );
  const after = await sourceSnapshot();
  if (json(before) !== json(after)) throw new Error('Sources changed during probe build.');
  const manifest = {
    ...sourceManifest,
    buildId,
    sourceIdentities: after,
    modules,
    files: [
      { path: 'index.html', bytes: htmlBytes.length, sha256: hash(htmlBytes) },
      {
        path: 'probe.js',
        bytes: scriptBytes.length,
        sha256: hash(scriptBytes),
        integrity: sri(scriptBytes),
      },
    ],
    externalRuntime: [
      { url: 'https://appsforoffice.microsoft.com/lib/1/hosted/office.js', bound: false },
    ],
    nativeExecuted: false,
  };
  for (const [name, bytes] of [
    ['index.html', htmlBytes],
    ['probe.js', scriptBytes],
    ['build-manifest.json', Buffer.from(json(manifest))],
  ])
    await writeFile(join(outDir, name), bytes, { flag: 'wx' });
  for (const file of manifest.files) {
    const readback = await readFile(join(outDir, file.path));
    if (readback.length !== file.bytes || hash(readback) !== file.sha256)
      throw new Error(`Output readback failed: ${file.path}`);
  }
  return { buildId, outDir, files: manifest.files, modules, nativeExecuted: false };
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  const args = process.argv.slice(2);
  if (args.length !== 4 || args[0] !== '--out-dir' || args[2] !== '--work-dir')
    throw new Error(
      'Usage: node scripts/build-word-package-probe.mjs --out-dir <new directory> --work-dir <new directory>',
    );
  console.log(json(await buildWordPackageProbe({ outDir: args[1], workDir: args[3] })));
}
