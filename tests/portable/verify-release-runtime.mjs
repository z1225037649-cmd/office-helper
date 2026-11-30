// Opt-in verification of an already-generated archive. No launcher/controller calls.
import assert from 'node:assert/strict';
import { createHash, X509Certificate } from 'node:crypto';
import { spawn, execFile } from 'node:child_process';
import http from 'node:http';
import https from 'node:https';
import net from 'node:net';
import { readFile, writeFile, mkdtemp, lstat, readdir } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { basename, dirname, join, resolve, delimiter, sep } from 'node:path';
import { fileURLToPath } from 'node:url';
import { parseArgs, promisify } from 'node:util';

const workspace = resolve(dirname(fileURLToPath(import.meta.url)), '../..');
const usage = `Usage: node tests/portable/verify-release-runtime.mjs
  [--version <0.2.2>] [--artifact-report <verified artifact.json>]
  [--baseline <baseline.json>] [--prepackage <prepackage.json>]
  [--report-directory <existing NEW evidence directory>]
Relative paths are repository-relative. New releases require --artifact-report and
--report-directory; baseline/prepackage default to the artifact's recorded paths.
The report uses exclusive creation. Only existing certificates are read; missing
or invalid material fails closed, with no HTTP-only fallback or trust changes.`;
const { values: args, tokens } = parseArgs({
  options: {
    version: { type: 'string', default: '0.2.2' },
    'artifact-report': { type: 'string' },
    baseline: { type: 'string' },
    prepackage: { type: 'string' },
    'report-directory': { type: 'string' },
    help: { type: 'boolean', short: 'h' },
  },
  allowPositionals: false,
  strict: true,
  tokens: true,
});
const seenOptions = new Set();
for (const token of tokens) {
  if (token.kind !== 'option') continue;
  assert.ok(!seenOptions.has(token.name), `Duplicate option: --${token.name}`);
  seenOptions.add(token.name);
}
if (args.help) {
  console.log(usage);
  process.exit(0);
}
const version = args.version;
assert.match(version, /^(?:0|[1-9]\d*)\.(?:0|[1-9]\d*)\.(?:0|[1-9]\d*)$/u);
assert.ok(
  version.split('.').every((part) => Number(part) <= 65535),
  'Invalid release version',
);
if (version !== '0.2.2') {
  assert.ok(args['artifact-report'] && args['report-directory'], usage);
}
const name = `OfficeHelper-${version}-win-x64`;
const artifactPath = resolve(
  workspace,
  args['artifact-report'] ?? 'output/verification/portable-022-artifact.json',
);
const reportDirectory = resolve(workspace, args['report-directory'] ?? 'output/verification');
const reportPath = join(
  reportDirectory,
  args['report-directory'] ? `portable-${version}-runtime.json` : 'portable-022-runtime.json',
);
assert.ok((await lstat(reportDirectory)).isDirectory(), 'Report directory must already exist');
const outputInfo = await lstat(reportPath).catch((error) => {
  if (error.code === 'ENOENT') return null;
  throw error;
});
assert.equal(outputInfo, null, 'Preserve the existing runtime report');
assert.notEqual(reportPath, artifactPath, 'Artifact input and report paths overlap');
const digest = (bytes) => createHash('sha256').update(bytes).digest('hex');
const artifactBytes = await readFile(artifactPath);
const artifact = JSON.parse(artifactBytes);
if (version !== '0.2.2') {
  assert.equal(artifact.schema, 1, 'Unsupported artifact report schema');
  assert.equal(artifact.kind, 'portable-artifact-verification', 'Wrong artifact report kind');
  assert.equal(artifact.version, version, 'Artifact report release version mismatch');
  assert.equal(artifact.frozenInputsChecked, true, 'Frozen source inputs were not checked');
  assert.equal(artifact.preservedReleasesUnchanged, true, 'Older releases were not checked');
}
assert.equal(artifact.buildInfo?.version, version, 'Artifact release version mismatch');
assert.equal(artifact.manifest?.version, `1.${version}`, 'Artifact manifest version mismatch');
for (const flag of [
  'crc32',
  'checksumMatches',
  'zipPathsSafeAndUnique',
  'folderMatchesZip',
  'frozenDistMatchesBeforeAndAfter',
  'buildInfoHashesMatch',
  'excludedDevelopmentAndPrivateMaterial',
]) {
  assert.equal(artifact[flag], true, `Static verification incomplete: ${flag}`);
}
const archivePath = resolve(workspace, artifact.archive);
assert.equal(archivePath, join(workspace, 'output/portable', name + '.zip'));
const archiveHash = digest(await readFile(archivePath));
assert.match(artifact.sha256, /^[a-f0-9]{64}$/u);
assert.equal(archiveHash, artifact.sha256, 'Archive changed after static verification');
const provenance = [];
for (const field of ['baseline', 'prepackage']) {
  const recorded = artifact[field];
  const expectedHash = artifact[`${field}Sha256`];
  if (recorded === undefined && expectedHash === undefined && version === '0.2.2' && !args[field]) {
    continue; // Compatibility with a historical 0.2.2 artifact report.
  }
  assert.equal(typeof recorded, 'string', `Missing artifact ${field}`);
  assert.match(expectedHash, /^[a-f0-9]{64}$/u, `Invalid artifact ${field} hash`);
  const path = resolve(workspace, args[field] ?? recorded);
  assert.equal(path, resolve(workspace, recorded), `Artifact ${field} path mismatch`);
  assert.equal(digest(await readFile(path)), expectedHash, `Artifact ${field} changed`);
  assert.notEqual(path, reportPath, 'Evidence input and runtime report overlap');
  provenance.push({ field, path, sha256: expectedHash });
}
const root = resolve(artifact.extractedRoot);
assert.match(root, /中文 空格/);
assert.equal(basename(root), name, 'Extracted release version mismatch');
assert.ok(root.startsWith(resolve(tmpdir()) + sep), 'Extracted package must be inside TEMP');
async function inventory(directory, prefix = '') {
  const info = await lstat(directory);
  assert.ok(info.isDirectory() && !info.isSymbolicLink(), 'Missing or linked package directory');
  const result = {};
  for (const entry of await readdir(directory)) {
    const path = join(directory, entry);
    const relative = prefix + entry;
    const stat = await lstat(path);
    assert.ok(!stat.isSymbolicLink(), 'Package links are forbidden');
    if (stat.isDirectory()) Object.assign(result, await inventory(path, relative + '/'));
    else {
      assert.ok(stat.isFile(), 'Package must contain ordinary files');
      result[relative] = digest(await readFile(path));
    }
  }
  return result;
}
const packageBefore = await inventory(root);
if (artifact.fileHashes !== undefined || version !== '0.2.2') {
  assert.ok(
    artifact.fileHashes && Object.keys(artifact.fileHashes).length > 0,
    'Missing package hashes',
  );
  assert.deepEqual(packageBefore, artifact.fileHashes, 'Extracted files differ from static report');
}
const executable = join(root, 'runtime/node.exe');
assert.equal(digest(await readFile(executable)), digest(await readFile(process.execPath)));
const env = { ...process.env };
for (const key of Object.keys(env)) {
  if (/^(PATH|NODE_.*|OPENSSL_CONF|SSL_CERT_FILE|SSL_CERT_DIR)$/i.test(key)) delete env[key];
}
env.PATH = [join(process.env.WINDIR, 'System32'), process.env.WINDIR].join(delimiter);
env.NODE_OPTIONS = '';
env.NODE_PATH = '';
const nodeVersion = (
  await promisify(execFile)(executable, ['--version'], { cwd: root, env, windowsHide: true })
).stdout.trim();
assert.equal(nodeVersion, artifact.buildInfo.node);

// Read only pre-existing material; never import certificate/controller code.
const state = join(process.env.LOCALAPPDATA, 'OfficeHelperPortable');
const certificates = join(state, 'certificates');
const certificateManifestPath = join(certificates, 'manifest.json');
const certificateManifest = JSON.parse(await readFile(certificateManifestPath, 'utf8'));
assert.match(certificateManifest.activeId, /^[a-f0-9]{32}$/);
const certificatePath = join(certificates, certificateManifest.activeId, 'localhost.crt');
const privateKeyPath = join(certificates, certificateManifest.activeId, 'localhost.key');
const protectedPaths = [certificateManifestPath, certificatePath, privateKeyPath];
for (const path of protectedPaths) {
  const info = await lstat(path);
  assert.ok(
    info.isFile() && !info.isSymbolicLink(),
    'Certificate material must be an existing ordinary file',
  );
}
const protectedHashes = await Promise.all(
  protectedPaths.map(async (p) => digest(await readFile(p))),
);
const certificateBytes = await readFile(certificatePath);
const certificate = new X509Certificate(certificateBytes);
assert.ok(Date.parse(certificate.validFrom) <= Date.now());
assert.ok(Date.parse(certificate.validTo) > Date.now());
assert.equal(certificate.checkHost('localhost'), 'localhost');
assert.equal(certificate.checkIP('127.0.0.1'), '127.0.0.1');

const bindings = [
  { host: '127.0.0.1', port: 18765 },
  { host: '127.0.0.1', port: 18766 },
  { host: '::1', port: 18766 },
];
async function proveAvailable({ host, port }) {
  const server = net.createServer();
  await new Promise((ok, fail) => {
    server.once('error', fail);
    server.listen({ host, port, exclusive: true, ipv6Only: host === '::1' }, ok);
  });
  await new Promise((ok, fail) => server.close((error) => (error ? fail(error) : ok())));
}
for (const binding of bindings) await proveAvailable(binding);

const configDirectory = await mkdtemp(join(tmpdir(), `OfficeHelper-${version}-运行 配置-`));
const config = join(configDirectory, 'runtime.json');
await writeFile(
  config,
  JSON.stringify({
    siteDirectory: join(root, 'site'),
    httpPort: 18765,
    httpsPort: 18766,
    office: true,
    certificatePath,
    privateKeyPath,
  }),
  { flag: 'wx' },
);

const checks = [];
function request(protocol, hostname, path, expectedStatus, expectedBytes) {
  const encrypted = protocol === 'https';
  return new Promise((ok, fail) => {
    const req = (encrypted ? https : http).request(
      {
        hostname,
        port: encrypted ? 18766 : 18765,
        path,
        agent: false,
        ...(encrypted
          ? {
              ca: certificateBytes,
              rejectUnauthorized: true,
              // The existing cert covers localhost and IPv4; IPv6 connects to
              // loopback while verifying the certificate identity localhost.
              ...(hostname === '::1' ? { servername: 'localhost' } : {}),
            }
          : {}),
      },
      (response) => {
        const chunks = [];
        response.on('data', (chunk) => chunks.push(chunk));
        response.once('error', fail);
        response.once('end', () => {
          try {
            const body = Buffer.concat(chunks);
            assert.equal(response.statusCode, expectedStatus, `${protocol} ${hostname} ${path}`);
            if (expectedBytes) assert.equal(digest(body), digest(expectedBytes));
            if (path === '/health') {
              assert.equal(JSON.parse(body).product, 'office-helper-portable');
            }
            checks.push({
              protocol,
              hostname,
              path,
              status: response.statusCode,
              ...(encrypted
                ? {
                    certificateVerified: response.socket.authorized,
                    verifiedIdentity: hostname === '::1' ? 'localhost' : hostname,
                  }
                : {}),
            });
            if (encrypted) assert.equal(response.socket.authorized, true);
            ok();
          } catch (error) {
            fail(error);
          }
        });
      },
    );
    req.setTimeout(4000, () => req.destroy(new Error('Packaged service request timed out')));
    req.once('error', fail);
    req.end();
  });
}

const withDeadline = async (promise, milliseconds, label) => {
  let timer;
  try {
    return await Promise.race([
      promise,
      new Promise((_, fail) => {
        timer = setTimeout(() => fail(new Error(label)), milliseconds);
      }),
    ]);
  } finally {
    clearTimeout(timer);
  }
};
const child = spawn(executable, [join(root, 'app/server.mjs'), config], {
  cwd: root,
  env,
  stdio: ['pipe', 'pipe', 'pipe'],
  windowsHide: true,
});
let stdout = '';
let stderr = '';
child.stdout.setEncoding('utf8');
child.stderr.setEncoding('utf8').on('data', (chunk) => (stderr += chunk));
const closed = new Promise((ok) => child.once('close', (code, signal) => ok({ code, signal })));
let stopped = false;
try {
  const ready = await withDeadline(
    new Promise((ok, fail) => {
      child.once('error', fail);
      child.once('exit', (code) => fail(new Error(`Packaged server exited early: ${code}`)));
      child.stdout.on('data', (chunk) => {
        stdout += chunk;
        if (!stdout.includes('\n')) return;
        try {
          ok(JSON.parse(stdout.split('\n')[0]));
        } catch (error) {
          fail(error);
        }
      });
    }),
    10000,
    'Packaged server readiness timed out',
  );
  assert.deepEqual(ready, { ready: true, httpPort: 18765, httpsPort: 18766 });
  const publicPages = [
    ['/', 'index.html'],
    ['/?host=office', 'index.html'],
    ['/wps/writer/', 'wps/writer/index.html'],
    ['/wps/sheet/', 'wps/sheet/index.html'],
  ];
  const asset = artifact.buildInfo.siteFiles.find((f) => /^assets\/.+\.js$/.test(f.path)).path;
  publicPages.push(['/' + asset, asset]);
  const forbidden = [
    '/native-check.html',
    '/__native-report',
    '/extended-check.html',
    '/__extended-report',
    '/.local/native-token',
    '/src/main.tsx',
    '/wps/writer/native-check.html',
    '/wps/sheet/native-check.html',
    '/assets/app.js.map',
  ];
  for (const [protocol, hostname] of [
    ['http', '127.0.0.1'],
    ['https', 'localhost'],
  ]) {
    await request(protocol, hostname, '/health', 200);
    for (const [url, file] of publicPages) {
      await request(protocol, hostname, url, 200, await readFile(join(root, 'site', file)));
    }
    for (const url of forbidden) await request(protocol, hostname, url, 404);
  }
  for (const hostname of ['127.0.0.1', '::1']) await request('https', hostname, '/health', 200);
  child.stdin.end('stop\n');
  assert.deepEqual(await withDeadline(closed, 8000, 'Packaged service did not stop'), {
    code: 0,
    signal: null,
  });
  stopped = true;
  assert.equal(stderr, '');
  for (const binding of bindings) await proveAvailable(binding);
  const after = await Promise.all(protectedPaths.map(async (p) => digest(await readFile(p))));
  assert.deepEqual(after, protectedHashes, 'Existing certificate material changed');
  assert.deepEqual(
    await inventory(root),
    packageBefore,
    'Extracted package changed during execution',
  );
  assert.equal(
    digest(await readFile(archivePath)),
    archiveHash,
    'Archive changed during execution',
  );
  assert.equal(
    digest(await readFile(artifactPath)),
    digest(artifactBytes),
    'Artifact report changed',
  );
  for (const input of provenance) {
    assert.equal(
      digest(await readFile(input.path)),
      input.sha256,
      `Evidence input changed: ${input.field}`,
    );
  }
  const result = {
    schema: 1,
    kind: 'portable-runtime-verification',
    version,
    checkedAt: new Date().toISOString(),
    archive: archivePath,
    archiveSha256: archiveHash,
    artifactReport: artifactPath,
    artifactReportSha256: digest(artifactBytes),
    provenance,
    packageFilesUnchanged: true,
    packageRoot: root,
    executable,
    nodeVersion,
    usedBundledNode: true,
    runtimeMatchesPackagingNode: true,
    pathContainsChineseAndSpaces: true,
    systemNodeAndNpmExcludedFromPath: true,
    systemPath: env.PATH,
    started: true,
    healthy: true,
    stopped: true,
    exitCode: 0,
    stderrEmpty: true,
    portsReleased: bindings,
    existingCertificateReusedReadOnly: true,
    certificateMaterialUnchanged: true,
    registrationPerformed: false,
    trustChangesPerformed: false,
    realOfficeOrWpsLaunched: false,
    checks,
    scope: 'Packaged service only. Candidate trial; no real host UI or new-feature acceptance.',
  };
  await writeFile(reportPath, JSON.stringify(result, null, 2), {
    flag: 'wx',
  });
  console.log(
    JSON.stringify({ ...result, checks: `${checks.length} passed; see evidence file` }, null, 2),
  );
} finally {
  if (!stopped && child.exitCode === null && child.signalCode === null) {
    child.kill(); // Only this verifier's own child; never an existing port owner.
    await withDeadline(closed, 5000, 'Verifier child cleanup failed');
  }
}
