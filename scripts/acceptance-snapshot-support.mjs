import { createHash } from 'node:crypto';
import { lstat, readFile, readdir, writeFile, mkdir } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { dirname, join, resolve, relative, sep, posix } from 'node:path';
import { init, parse } from 'es-module-lexer';
import { renderIndexHtml } from './acceptance-snapshot-templates.mjs';

export const SOURCE_SCHEMA = 'office-helper-acceptance-sources-v1';
export const MANIFEST_SCHEMA = 'office-helper-acceptance-snapshot-v1';
export const MANIFEST_NAME = 'acceptance-manifest.json';
export const BUILD_ENVIRONMENT = {
  NODE_ENV: 'production',
  TMP: '<isolated-work>/temp',
  TEMP: '<isolated-work>/temp',
  TMPDIR: '<isolated-work>/temp',
};
export const TOOL_FILENAMES = [
  'acceptance-snapshot-support.mjs',
  'acceptance-snapshot-templates.mjs',
  'build-acceptance-snapshot.mjs',
];
export const BUILD_CONFIGURATION = {
  configFile: false,
  root: '<project-root>',
  publicDir: false,
  base: './',
  mode: 'production',
  logLevel: 'warn',
  envDir: false,
  envPrefix: [],
  plugins: [{ name: '@vitejs/plugin-react', options: { jsxRuntime: 'automatic' } }],
  css: { postcss: { plugins: [] } },
  cacheDir: '<isolated-work>/vite-cache',
  define: { 'process.env.NODE_ENV': '"production"' },
  build: {
    target: 'es2022',
    cssTarget: 'es2022',
    minify: 'esbuild',
    sourcemap: false,
    emptyOutDir: false,
    write: false,
    cssCodeSplit: false,
    assetsInlineLimit: 0,
    outDir: '<new-target>',
    rollupOptions: {
      input: '<isolated-work>/acceptance-entry.ts',
      output: {
        format: 'es',
        inlineDynamicImports: true,
        entryFileNames: 'assets/product-[hash].js',
        assetFileNames: 'assets/[name]-[hash][extname]',
      },
    },
  },
};
export const EXTERNAL_RUNTIME_DEPENDENCIES = [
  {
    name: 'Microsoft Office JavaScript SDK',
    url: 'https://appsforoffice.microsoft.com/lib/1/hosted/office.js',
    bound: false,
    reason: 'Loaded by the unchanged Office adapter; not included in the business bundle or SRI.',
  },
  {
    name: 'Native WPS/Office host and injected native bridge',
    bound: false,
    reason:
      'Host identity, native implementation, and injected globals require separate native evidence.',
  },
];

export function canonicalJson(value) {
  if (value === null || typeof value !== 'object') return JSON.stringify(value);
  if (Array.isArray(value)) return `[${value.map(canonicalJson).join(',')}]`;
  return `{${Object.keys(value)
    .sort()
    .map((key) => `${JSON.stringify(key)}:${canonicalJson(value[key])}`)
    .join(',')}}`;
}

export const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');
export const sri = (bytes) => `sha384-${createHash('sha384').update(bytes).digest('base64')}`;
export const jsonBytes = (value) => Buffer.from(canonicalJson(value) + '\n');

function statFields(stat) {
  return Object.fromEntries(
    ['size', 'mtimeNs', 'birthtimeNs', 'ctimeNs', 'dev', 'ino'].map((key) => [
      key === 'size' ? 'bytes' : key,
      String(stat[key]),
    ]),
  );
}

/** lstat-read-lstat rejects links and a changed identity, rather than trusting an earlier stat. */
export async function readStableFile(path, io = { lstat, readFile }) {
  const before = await io.lstat(path, { bigint: true });
  if (!before.isFile() || before.isSymbolicLink()) throw new Error(`Not a regular file: ${path}`);
  const data = Buffer.from(await io.readFile(path));
  const after = await io.lstat(path, { bigint: true });
  if (
    !after.isFile() ||
    after.isSymbolicLink() ||
    canonicalJson(statFields(before)) !== canonicalJson(statFields(after)) ||
    BigInt(data.length) !== after.size
  )
    throw new Error(`File changed during stat-read-stat: ${path}`);
  return { data, identity: { ...statFields(after), sha256: sha256(data) } };
}

export async function regularFiles(directory, prefix = '') {
  const result = [];
  for (const item of (await readdir(directory, { withFileTypes: true })).sort((a, b) =>
    a.name < b.name ? -1 : a.name > b.name ? 1 : 0,
  )) {
    const name = prefix ? `${prefix}/${item.name}` : item.name;
    if (item.isSymbolicLink()) throw new Error(`Symbolic links are not accepted: ${name}`);
    if (item.isDirectory()) result.push(...(await regularFiles(join(directory, item.name), name)));
    else if (item.isFile()) result.push(name);
    else throw new Error(`Non-regular artifact/source: ${name}`);
  }
  return result.sort();
}

export function safeRelativePath(name) {
  return (
    typeof name === 'string' &&
    !!name &&
    !/[\\\u0000-\u001f<>:"|?*]/u.test(name) &&
    !name.startsWith('/') &&
    name === posix.normalize(name) &&
    name.split('/').every((part) => part !== '.' && part !== '..' && !!part)
  );
}

export function assertOutsideSources(projectRoot, targetDir) {
  const root = resolve(projectRoot);
  const target = resolve(targetDir);
  const rel = relative(root, target);
  if (!rel || rel === '..' || rel.startsWith(`..${sep}`)) {
    // A separate output outside the project is allowed; ancestors are not.
    const rootFromTarget = relative(target, root);
    if (!rootFromTarget || (!rootFromTarget.startsWith(`..${sep}`) && rootFromTarget !== '..'))
      throw new Error('Output must not be the project root or its ancestor.');
  }
  if (['src', 'public', 'node_modules'].some((name) => rel === name || rel.startsWith(name + sep)))
    throw new Error('Output/work directory must not be inside src, public, or node_modules.');
}

export async function sourcePaths(projectRoot, toolDirectory) {
  const result = (await regularFiles(join(projectRoot, 'src'))).map((path) => ({
    path: `product/src/${path}`,
    absolutePath: join(projectRoot, 'src', path),
  }));
  const names = (await readdir(projectRoot)).filter(
    (name) =>
      name === 'package.json' ||
      [
        'package-lock.json',
        'npm-shrinkwrap.json',
        'pnpm-lock.yaml',
        'yarn.lock',
        'bun.lock',
        'bun.lockb',
      ].includes(name) ||
      /^tsconfig(?:\.[^.]+)*\.json$/u.test(name),
  );
  if (!names.includes('package.json') || !names.some((name) => name.includes('lock')))
    throw new Error('package.json and a lockfile are required source inputs.');
  if (!names.some((name) => name.startsWith('tsconfig')))
    throw new Error('A root tsconfig is required as a source input.');
  result.push(
    ...names.map((name) => ({ path: `product/${name}`, absolutePath: join(projectRoot, name) })),
  );
  result.push(
    ...TOOL_FILENAMES.map((name) => ({
      path: `build-tool/${name}`,
      absolutePath: join(toolDirectory, name),
    })),
  );
  return result.sort((a, b) => (a.path < b.path ? -1 : a.path > b.path ? 1 : 0));
}

export async function captureSources(paths) {
  const entries = [];
  for (const item of paths) {
    const { identity } = await readStableFile(item.absolutePath);
    entries.push({ path: item.path, absolutePath: resolve(item.absolutePath), ...identity });
  }
  return { schema: 1, entries };
}

export function sameSourceSnapshots(before, after) {
  return canonicalJson(before) === canonicalJson(after);
}

export function sourceManifest(before, toolVersions) {
  return {
    schema: SOURCE_SCHEMA,
    scope:
      'All regular src files (including tests), root package/lock/tsconfig files, and the three build-tool modules.',
    files: before.entries.map(({ path, bytes, sha256: hash }) => ({
      path,
      bytes: Number(bytes),
      sha256: hash,
    })),
    configuration: BUILD_CONFIGURATION,
    environment: BUILD_ENVIRONMENT,
    toolVersions,
  };
}

export async function installedToolVersions() {
  // Resolve from the actual tool module, rather than a possibly different target project.
  const require = createRequire(import.meta.url);
  const versions = {};
  for (const name of [
    'vite',
    '@vitejs/plugin-react',
    'rollup',
    'esbuild',
    'typescript',
    'es-module-lexer',
  ]) {
    let packagePath;
    try {
      packagePath = require.resolve(`${name}/package.json`);
    } catch {
      let current = dirname(require.resolve(name));
      while (true) {
        try {
          const candidate = JSON.parse(await readFile(join(current, 'package.json'), 'utf8'));
          if (candidate.name === name) {
            packagePath = join(current, 'package.json');
            break;
          }
        } catch {
          /* Continue to the package root. */
        }
        const parent = dirname(current);
        if (parent === current) throw new Error(`Cannot resolve exact tool version: ${name}`);
        current = parent;
      }
    }
    const pkg = JSON.parse(await readFile(packagePath, 'utf8'));
    if (typeof pkg.version !== 'string' || !pkg.version)
      throw new Error(`Missing tool version: ${name}`);
    versions[name] = pkg.version;
  }
  return {
    node: process.version,
    platform: process.platform,
    arch: process.arch,
    nodeRuntime: { ...process.versions },
    packages: versions,
  };
}

export async function writeNewFile(root, name, bytes) {
  if (!safeRelativePath(name)) throw new Error(`Unsafe output name: ${name}`);
  const path = join(root, name);
  await mkdir(dirname(path), { recursive: true });
  await writeFile(path, bytes, { flag: 'wx' });
}

export async function importReferences(code) {
  await init;
  const [imports] = parse(code);
  return imports
    .filter((item) => item.d !== -2)
    .map((item) => ({
      dynamic: item.d >= 0,
      specifier: item.n ?? null,
    }));
}

export async function inventory(root) {
  const entries = [];
  for (const path of await regularFiles(root)) {
    if (path === MANIFEST_NAME) continue;
    const { data } = await readStableFile(join(root, path));
    entries.push({ path, bytes: data.length, sha256: sha256(data) });
  }
  return entries;
}

/** A validator, not a signature: pin expectedManifestSha256 from a trusted external record. */
export async function verifyAcceptanceSnapshot(root, { expectedManifestSha256 } = {}) {
  const errors = [];
  const checks = [];
  const check = (name, valid) => {
    checks.push({ name, pass: !!valid });
    if (!valid) errors.push(name);
  };
  let manifest;
  let manifestSha256;
  try {
    const result = await readStableFile(join(root, MANIFEST_NAME));
    manifestSha256 = sha256(result.data);
    manifest = JSON.parse(result.data.toString('utf8'));
    check('manifest canonical bytes', result.data.equals(jsonBytes(manifest)));
    check(
      'trusted manifest SHA-256',
      !expectedManifestSha256 || manifestSha256 === expectedManifestSha256,
    );
    check(
      'manifest schema and production mode',
      manifest.schema === MANIFEST_SCHEMA && manifest.mode === 'production',
    );
    check(
      'manifest does not self-reference',
      Array.isArray(manifest.files) && !manifest.files.some((file) => file.path === MANIFEST_NAME),
    );
    if (!Array.isArray(manifest.files)) throw new Error('Missing files array.');
    check(
      'manifest file paths safe, unique and sorted',
      manifest.files.every((file) => safeRelativePath(file.path)) &&
        new Set(manifest.files.map((file) => file.path)).size === manifest.files.length &&
        canonicalJson(manifest.files.map((file) => file.path)) ===
          canonicalJson(manifest.files.map((file) => file.path).sort()),
    );
    const actual = await inventory(root);
    check(
      'exact artifact inventory and SHA-256',
      canonicalJson(actual) === canonicalJson(manifest.files),
    );
    // Read only inventory-confirmed, safe paths; the manifest never becomes a shell command.
    const buffers = new Map();
    for (const file of actual)
      buffers.set(file.path, (await readStableFile(join(root, file.path))).data);
    const getJson = (name) => JSON.parse(buffers.get(name)?.toString('utf8') ?? 'null');
    const sources = getJson('source-manifest.json');
    const before = getJson('source-snapshot-before.json');
    const after = getJson('source-snapshot-after.json');
    const info = getJson('build-info.json');
    const sourceHash = sha256(canonicalJson(sources));
    check(
      'source-derived 64-hex build ID',
      /^[a-f0-9]{64}$/u.test(manifest.buildId) &&
        manifest.buildId === sourceHash &&
        manifest.sourceManifestSha256 === sourceHash,
    );
    check(
      'source manifest canonical bytes and schema',
      sources?.schema === SOURCE_SCHEMA &&
        buffers.get('source-manifest.json')?.equals(jsonBytes(sources)),
    );
    check(
      'exact declared build configuration',
      canonicalJson(sources?.configuration) === canonicalJson(BUILD_CONFIGURATION),
    );
    check(
      'isolated temporary directory and production environment declared',
      canonicalJson(sources?.environment) === canonicalJson(BUILD_ENVIRONMENT),
    );
    const sourceFiles = sources?.files;
    check(
      'source list safe, ordered and unique',
      Array.isArray(sourceFiles) &&
        sourceFiles.length > 0 &&
        sourceFiles.every(
          (file) =>
            safeRelativePath(file.path) &&
            /^[a-f0-9]{64}$/u.test(file.sha256) &&
            Number.isSafeInteger(file.bytes) &&
            file.bytes >= 0,
        ) &&
        new Set(sourceFiles.map((file) => file.path)).size === sourceFiles.length &&
        canonicalJson(sourceFiles.map((file) => file.path)) ===
          canonicalJson(sourceFiles.map((file) => file.path).sort()),
    );
    const sourceNames = new Set(sourceFiles?.map((file) => file.path));
    check(
      'mandatory product and build-tool sources present',
      [
        'product/src/main.tsx',
        'product/package.json',
        ...TOOL_FILENAMES.map((name) => `build-tool/${name}`),
      ].every((name) => sourceNames.has(name)) &&
        [...sourceNames].some((name) =>
          /^product\/(?:package-lock\.json|npm-shrinkwrap\.json|pnpm-lock\.yaml|yarn\.lock|bun\.lockb?)$/u.test(
            name,
          ),
        ) &&
        [...sourceNames].some((name) => /^product\/tsconfig(?:\.[^.]+)*\.json$/u.test(name)),
    );
    check(
      'exact tool versions recorded',
      typeof sources?.toolVersions?.node === 'string' &&
        sources.toolVersions.nodeRuntime?.node === sources.toolVersions.node.replace(/^v/u, '') &&
        [
          'vite',
          '@vitejs/plugin-react',
          'rollup',
          'esbuild',
          'typescript',
          'es-module-lexer',
        ].every(
          (name) =>
            typeof sources.toolVersions.packages?.[name] === 'string' &&
            !!sources.toolVersions.packages[name],
        ),
    );
    const projected = before?.entries?.map(({ path, bytes, sha256: hash }) => ({
      path,
      bytes: Number(bytes),
      sha256: hash,
    }));
    check(
      'source snapshots bound to complete source list',
      before?.schema === 1 &&
        after?.schema === 1 &&
        canonicalJson(projected) === canonicalJson(sourceFiles) &&
        before.entries.every(
          (entry) =>
            ['bytes', 'mtimeNs', 'birthtimeNs', 'ctimeNs', 'dev', 'ino'].every((key) =>
              /^\d+$/u.test(entry[key]),
            ) && typeof entry.absolutePath === 'string',
        ),
    );
    check(
      'source identities unchanged at build end',
      before?.schema === 1 && sameSourceSnapshots(before, after),
    );
    check(
      'build-info identity and production mode',
      info?.schema === 1 &&
        info.buildId === sourceHash &&
        info.sourceManifestSha256 === sourceHash &&
        info.mode === 'production' &&
        info.sourceVerification === 'stat-read-stat-before-and-after',
    );
    const scripts = actual.filter((file) => /\.(?:mjs|cjs|js)$/iu.test(file.path));
    const styles = actual
      .filter((file) => /\.css$/iu.test(file.path))
      .map(({ path }) => ({ path, integrity: sri(buffers.get(path)) }));
    check(
      'exactly one business JavaScript output',
      scripts.length === 1 &&
        manifest.javascript?.count === 1 &&
        scripts[0]?.path === manifest.javascript?.entry &&
        /^assets\/product-[a-zA-Z0-9_-]+\.js$/u.test(scripts[0]?.path ?? ''),
    );
    const scriptPath = scripts[0]?.path;
    const code = scriptPath ? buffers.get(scriptPath).toString('utf8') : '';
    check(
      'all module imports inlined; no external/dynamic imports',
      !!code && (await importReferences(code)).length === 0,
    );
    check(
      'production bundle contains its build ID and visible-mode marker',
      code.includes(sourceHash) &&
        code.includes('acceptance-build-information') &&
        code.includes('production'),
    );
    check(
      'no Vite dev/HMR entry',
      !code.includes('/@vite/client') &&
        !code.includes('/@react-refresh') &&
        !code.includes('import.meta.hot'),
    );
    const script = { path: scriptPath, integrity: sri(buffers.get(scriptPath) ?? Buffer.alloc(0)) };
    const expectedSri = [
      { kind: 'script', ...script },
      ...styles.map((style) => ({ kind: 'style', ...style })),
    ];
    check(
      'SRI bound to actual JS and CSS bytes',
      canonicalJson(manifest.sri) === canonicalJson(expectedSri),
    );
    const templateSha256 = sourceFiles?.find(
      (file) => file.path === 'build-tool/acceptance-snapshot-templates.mjs',
    )?.sha256;
    check(
      'trusted HTML template, local paths and exact SRI',
      !!scriptPath &&
        buffers
          .get('index.html')
          ?.equals(
            Buffer.from(renderIndexHtml({ buildId: sourceHash, script, styles, templateSha256 })),
          ),
    );
    check(
      'external SDK and native host explicitly unbound',
      canonicalJson(manifest.externalRuntimeDependencies) ===
        canonicalJson(EXTERNAL_RUNTIME_DEPENDENCIES) &&
        canonicalJson(info?.externalRuntimeDependencies) ===
          canonicalJson(EXTERNAL_RUNTIME_DEPENDENCIES),
    );
    check(
      'immutable is a publication convention, not a signature',
      manifest.immutablePolicy ===
        'Unique path; create-new build; do not overwrite after publication. Not a signature or write protection.',
    );
  } catch (error) {
    errors.push(`validation exception: ${error.message}`);
  }
  return {
    schema: 1,
    pass: errors.length === 0,
    buildId: manifest?.buildId ?? null,
    manifestSha256: manifestSha256 ?? null,
    files: manifest?.files?.length ?? null,
    checks,
    errors,
  };
}
