// Opt-in smoke verification of an existing WPS-only package. Never calls WPS.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { spawn, execFile } from 'node:child_process';
import http from 'node:http';
import net from 'node:net';
import { readFile, writeFile, mkdtemp, mkdir, lstat, readdir, realpath } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { basename, dirname, join, resolve, delimiter, sep } from 'node:path';
import { fileURLToPath } from 'node:url';
import { parseArgs, promisify } from 'node:util';

const workspace = resolve(dirname(fileURLToPath(import.meta.url)), '../..');
const usage = `Usage: node tests/portable/verify-release-runtime.mjs
  --version <0.3.0> --artifact-report <verified artifact.json>
  [--baseline <baseline.json>] [--prepackage <prepackage.json>]
  --report-directory <existing NEW evidence directory> [--http-port <18765>]
Relative paths are repository-relative. Baseline/prepackage default to the
artifact's recorded paths. Reports use exclusive creation. Windows x64 only.
The packaged server uses HTTP 127.0.0.1; no TLS material or trust changes.
An explicit high --http-port isolates this smoke test from a running release.
Launcher.exe is inspected without constructing its window. Its controller
arguments run only against a TEMP stub, with process-only ExecutionPolicy Bypass.
Real WPS, its controller, COM conversions and user registration are not run.`;
const { values: args, tokens } = parseArgs({
  options: {
    version: { type: 'string' },
    'artifact-report': { type: 'string' },
    baseline: { type: 'string' },
    prepackage: { type: 'string' },
    'report-directory': { type: 'string' },
    'http-port': { type: 'string', default: '18765' },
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
assert.ok(args.version && args['artifact-report'] && args['report-directory'], usage);
assert.equal(process.platform, 'win32', 'Verify this Windows package on Windows x64');
assert.equal(process.arch, 'x64', 'Verify this Windows package on Windows x64');
const version = args.version;
assert.match(version, /^(?:0|[1-9]\d*)\.(?:0|[1-9]\d*)\.(?:0|[1-9]\d*)$/u);
const parts = version.split('.').map(Number);
assert.ok(
  parts.every((part) => part <= 65535),
  'Invalid release version',
);
assert.ok(
  parts[0] > 0 || parts[1] >= 3,
  'Use a historical checkout to verify releases before WPS-only 0.3.0',
);
assert.match(args['http-port'], /^(?:[1-9]\d*)$/u);
const port = Number(args['http-port']);
assert.ok(Number.isInteger(port) && port >= 1024 && port <= 65535, 'Invalid smoke-test HTTP port');
const name = `OfficeHelper-${version}-win-x64`;
const artifactPath = resolve(workspace, args['artifact-report']);
const reportDirectory = resolve(workspace, args['report-directory']);
const reportPath = join(reportDirectory, `portable-${version}-runtime.json`);
const reportDirectoryInfo = await lstat(reportDirectory);
assert.ok(
  reportDirectoryInfo.isDirectory() && !reportDirectoryInfo.isSymbolicLink(),
  'Missing or linked report directory',
);
const outputInfo = await lstat(reportPath).catch((error) => {
  if (error.code === 'ENOENT') return null;
  throw error;
});
assert.equal(outputInfo, null, 'Preserve the existing runtime report');
assert.notEqual(reportPath, artifactPath, 'Artifact input and report paths overlap');
const digest = (bytes) => createHash('sha256').update(bytes).digest('hex');
async function ordinaryFile(path) {
  const info = await lstat(path);
  assert.ok(info.isFile() && !info.isSymbolicLink(), 'Missing or linked input file');
  return readFile(path);
}
const artifactBytes = await ordinaryFile(artifactPath);
const artifact = JSON.parse(artifactBytes);
assert.equal(artifact.schema, 1, 'Unsupported artifact report schema');
assert.equal(artifact.kind, 'portable-artifact-verification', 'Wrong artifact report kind');
assert.equal(artifact.version, version, 'Artifact report release version mismatch');
assert.equal(artifact.productVariant, 'wps-only', 'A WPS-only artifact report is required');
assert.equal(artifact.buildInfo?.version, version, 'Artifact build version mismatch');
assert.deepEqual(artifact.expectedService, { protocol: 'http', host: '127.0.0.1', port: 18765 });
assert.deepEqual(artifact.wps, {
  writerPluginName: 'OfficeHelperPortableWriter',
  sheetPluginName: 'OfficeHelperPortableSheet',
});
for (const flag of [
  'crc32',
  'checksumMatches',
  'zipPathsSafeAndUnique',
  'folderMatchesZip',
  'frozenDistMatchesBeforeAndAfter',
  'frozenInputsChecked',
  'preservedReleasesUnchanged',
  'buildInfoHashesMatch',
  'launcherConfigurationMatches',
  'launcherIconMatches',
  'licenseHashesMatch',
  'excludedDevelopmentAndPrivateMaterial',
])
  assert.equal(artifact[flag], true, `Static verification incomplete: ${flag}`);
const archivePath = resolve(workspace, artifact.archive);
assert.equal(archivePath, join(workspace, 'output/portable', name + '.zip'));
const archiveHash = digest(await ordinaryFile(archivePath));
assert.match(artifact.sha256, /^[a-f0-9]{64}$/u);
assert.equal(archiveHash, artifact.sha256, 'Archive changed after static verification');
const checksumPath = archivePath + '.sha256';
const checksumBytes = await ordinaryFile(checksumPath);
assert.equal(
  checksumBytes.toString('utf8'),
  `${archiveHash}  ${name}.zip\n`,
  'Archive checksum mismatch',
);
const provenance = [];
for (const field of ['baseline', 'prepackage']) {
  const recorded = artifact[field];
  const expectedHash = artifact[`${field}Sha256`];
  assert.equal(typeof recorded, 'string', `Missing artifact ${field}`);
  assert.match(expectedHash, /^[a-f0-9]{64}$/u, `Invalid artifact ${field} hash`);
  const path = resolve(workspace, args[field] ?? recorded);
  assert.equal(path, resolve(workspace, recorded), `Artifact ${field} path mismatch`);
  assert.equal(digest(await ordinaryFile(path)), expectedHash, `Artifact ${field} changed`);
  assert.notEqual(path, reportPath, 'Evidence input and runtime report overlap');
  provenance.push({ field, path, sha256: expectedHash });
}
const root = resolve(artifact.extractedRoot);
assert.match(root, /中文 空格/u);
assert.equal(basename(root), name, 'Extracted release version mismatch');
const tempRoot = await realpath(tmpdir());
assert.ok(
  root.toLowerCase().startsWith(tempRoot.toLowerCase() + sep),
  'Extracted package must be inside TEMP',
);
assert.equal(
  (await realpath(root)).toLowerCase(),
  root.toLowerCase(),
  'Extracted package cannot use linked parent directories',
);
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
      assert.ok(
        !Object.keys(result).some((name) => name.toLowerCase() === relative.toLowerCase()),
        'Case-colliding package files',
      );
      result[relative] = digest(await readFile(path));
    }
  }
  return result;
}
const packageBefore = await inventory(root);
assert.ok(
  artifact.fileHashes && Object.keys(artifact.fileHashes).length > 0,
  'Missing package hashes',
);
assert.deepEqual(packageBefore, artifact.fileHashes, 'Extracted files differ from static report');
for (const required of [
  'Launcher.exe',
  'Launcher.exe.config',
  'app/controller.ps1',
  'app/local-office.ps1',
  'app/local-office.mjs',
  'app/site-policy.mjs',
  'runtime/node.exe',
]) {
  assert.ok(Object.hasOwn(packageBefore, required), `Missing WPS package file: ${required}`);
}
assert.ok(
  !Object.keys(packageBefore).some((path) =>
    /^(?:samples|manifests)\/|^app\/certificates\.ps1$|^办公小帮手\.exe/u.test(path),
  ),
  'Legacy Office payload is forbidden',
);
const executable = join(root, 'runtime/node.exe');
assert.equal(
  digest(await readFile(executable)),
  digest(await readFile(process.execPath)),
  'Run with the Node executable used to package this release',
);
const powershell = join(process.env.WINDIR, 'System32/WindowsPowerShell/v1.0/powershell.exe');
const env = { ...process.env };
for (const key of Object.keys(env)) {
  if (
    /^(PATH|NODE_.*|OPENSSL_CONF|SSL_CERT_FILE|SSL_CERT_DIR|APPDATA|LOCALAPPDATA|PSModulePath)$/i.test(
      key,
    )
  )
    delete env[key];
}
env.PATH = [join(process.env.WINDIR, 'System32'), process.env.WINDIR].join(delimiter);
env.NODE_OPTIONS = '';
env.NODE_PATH = '';
env.PSModulePath = join(dirname(powershell), 'Modules');
const scratch = await mkdtemp(join(tempRoot, `OfficeHelper-${version}-运行 配置-`));
env.APPDATA = join(scratch, 'roaming');
env.LOCALAPPDATA = join(scratch, 'local');
for (const path of [env.APPDATA, env.LOCALAPPDATA]) await mkdir(path);
const run = promisify(execFile);
const nodeVersion = (
  await run(executable, ['--version'], { cwd: root, env, windowsHide: true })
).stdout.trim();
assert.equal(nodeVersion, artifact.buildInfo.node);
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

// Inspect assembly fields without running HelperWindow's constructor or Program.Main.
// Invoke the actual argument factory against a scratch controller, never the real one.
const launcherProbe = String.raw`
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
$env:PSModulePath = Join-Path $PSHOME 'Modules'
Add-Type -AssemblyName System.Windows.Forms
$assembly = [Reflection.Assembly]::LoadFile($env:OFFICE_HELPER_SMOKE_LAUNCHER)
$type = $assembly.GetType('HelperWindow', $true)
$flags = [Reflection.BindingFlags]'NonPublic,Public,Instance,Static'
$constructor = $type.GetConstructor($flags, $null, [type[]]@([string]), $null)
if ($null -eq $constructor) { throw 'Launcher window constructor is missing.' }
$il = $constructor.GetMethodBody().GetILAsByteArray()
$labels = @(foreach ($i in 0..($il.Length - 5)) {
  if ($il[$i] -eq 0x72) { try { $constructor.Module.ResolveString([BitConverter]::ToInt32($il, $i + 1)) } catch {} }
})
foreach ($label in @('开始使用','打开 WPS','本机文件工具','停止并清理挂载')) {
  if ($labels -cnotcontains $label) { throw ('Missing launcher action: ' + $label) }
}
foreach ($name in @('start','openWps','openFiles','stop')) {
  $field = $type.GetField($name, $flags)
  if ($null -eq $field -or $field.FieldType.FullName -cne 'System.Windows.Forms.Button') { throw ('Missing launcher button: ' + $name) }
}
$factory = $type.GetMethod('CreateControllerStartInfo', $flags)
if ($null -eq $factory) { throw 'Launcher controller argument factory is missing.' }
$policyBefore = @(Get-ExecutionPolicy -List | ForEach-Object { [ordered]@{scope=[string]$_.Scope;policy=[string]$_.ExecutionPolicy} })
$checks = @(foreach ($action in @('Inspect','Prepare','Remove','OpenWps')) {
  $info = $factory.Invoke($null, [object[]]@($env:OFFICE_HELPER_SMOKE_STUB, $action))
  $script = [IO.Path]::Combine($env:OFFICE_HELPER_SMOKE_STUB, 'app\controller.ps1')
  $expected = '-NoProfile -NonInteractive -ExecutionPolicy Bypass -File "' + $script + '" -Action ' + $action
  if ($info.Arguments -cne $expected -or $info.UseShellExecute -or -not $info.CreateNoWindow -or -not $info.RedirectStandardOutput -or -not $info.RedirectStandardError) { throw 'Unexpected launcher controller process settings.' }
  $powershell = [IO.Path]::Combine([Environment]::GetFolderPath('System'), 'WindowsPowerShell\v1.0\powershell.exe')
  if ($info.FileName -ine $powershell -or $info.WorkingDirectory.TrimEnd('\') -ine $env:OFFICE_HELPER_SMOKE_STUB.TrimEnd('\')) { throw 'Unexpected launcher controller executable or directory.' }
  $child = [Diagnostics.Process]::Start($info)
  try {
    $output = $child.StandardOutput.ReadToEndAsync(); $errors = $child.StandardError.ReadToEndAsync()
    if (-not $child.WaitForExit(10000)) { $child.Kill(); throw 'Controller stub timed out.' }
    [Threading.Tasks.Task]::WaitAll([Threading.Tasks.Task[]]@($output,$errors))
    if ($child.ExitCode -ne 0 -or $errors.Result) { throw 'Launcher controller stub failed.' }
    $result = $output.Result.Trim() | ConvertFrom-Json
    if (-not $result.ok -or $result.action -cne $action -or $result.policy -cne 'Bypass' -or $result.marker -cne 'isolated-launcher-stub') { throw 'Controller process did not receive process-only Bypass and the action.' }
    if ($result.appData -ine $env:APPDATA -or $result.localAppData -ine $env:LOCALAPPDATA) { throw 'Controller process environment is not isolated.' }
    [ordered]@{action=$action;exitCode=$child.ExitCode;executionPolicy=$result.policy;stubOnly=$true}
  } finally { $child.Dispose() }
})
$policyAfter = @(Get-ExecutionPolicy -List | ForEach-Object { [ordered]@{scope=[string]$_.Scope;policy=[string]$_.ExecutionPolicy} })
if (($policyBefore | ConvertTo-Json -Compress) -cne ($policyAfter | ConvertTo-Json -Compress)) { throw 'Execution policy scopes changed.' }
[ordered]@{fourButtonLabelsPresent=$true;controllerActions=$checks;processOnlyBypass=$true;executionPolicyScopesUnchanged=$true;windowConstructed=$false;realControllerExecuted=$false} | ConvertTo-Json -Depth 6 -Compress
`;
const stubRoot = join(scratch, '启动器 stub 空格');
await mkdir(join(stubRoot, 'app'), { recursive: true });
await writeFile(
  join(stubRoot, 'app/controller.ps1'),
  `param([string]$Action)
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
$ProgressPreference = 'SilentlyContinue'
[ordered]@{ok=$true;action=$Action;policy=[string](Get-ExecutionPolicy -Scope Process);marker='isolated-launcher-stub';appData=$env:APPDATA;localAppData=$env:LOCALAPPDATA}|ConvertTo-Json -Compress
`,
  { flag: 'wx' },
);
let launcher;
try {
  launcher = await run(
    powershell,
    [
      '-NoProfile',
      '-NonInteractive',
      '-ExecutionPolicy',
      'Bypass',
      '-EncodedCommand',
      Buffer.from(launcherProbe, 'utf16le').toString('base64'),
    ],
    {
      cwd: scratch,
      windowsHide: true,
      timeout: 60000,
      maxBuffer: 1024 * 1024,
      env: {
        ...env,
        OFFICE_HELPER_SMOKE_LAUNCHER: join(root, 'Launcher.exe'),
        OFFICE_HELPER_SMOKE_STUB: stubRoot,
      },
    },
  );
} catch (error) {
  throw new Error(
    `Launcher argument smoke failed (exit ${error.code}): ${error.stderr || error.message}`,
  );
}
assert.equal(launcher.stderr, '');
const launcherChecks = JSON.parse(launcher.stdout.trim());
assert.equal(launcherChecks.processOnlyBypass, true);
const localOffice = await readFile(join(root, 'app/local-office.mjs'), 'utf8');
assert.match(
  localOffice,
  /['"`]-ExecutionPolicy['"`],\s*['"`]Bypass['"`]/u,
  'Local WPS helper requires process-only Bypass',
);

const binding = { host: '127.0.0.1', port };
async function proveAvailable() {
  const server = net.createServer();
  await new Promise((ok, fail) => {
    server.once('error', fail);
    server.listen({ ...binding, exclusive: true }, ok);
  });
  await new Promise((ok, fail) => server.close((error) => (error ? fail(error) : ok())));
}
await proveAvailable(); // Never connect to or terminate an existing listener.
const config = join(scratch, 'runtime.json');
await writeFile(config, JSON.stringify({ siteDirectory: join(root, 'site'), httpPort: port }), {
  flag: 'wx',
});
const checks = [];
function request(path, expectedStatus, expectedBytes, options = {}) {
  return new Promise((ok, fail) => {
    const method = options.method ?? 'GET';
    const req = http.request(
      { hostname: binding.host, port, path, method, agent: false, headers: options.headers },
      (response) => {
        const chunks = [];
        response.on('data', (chunk) => chunks.push(chunk));
        response.once('error', fail);
        response.once('end', () => {
          try {
            const body = Buffer.concat(chunks);
            assert.equal(response.statusCode, expectedStatus, `${method} ${path}`);
            assert.equal(response.headers['x-content-type-options'], 'nosniff');
            assert.equal(response.headers['cache-control'], 'no-store');
            assert.match(response.headers['content-security-policy'], /default-src 'self'/u);
            if (expectedBytes !== undefined)
              assert.equal(
                digest(body),
                digest(expectedBytes),
                `Response content differs: ${path}`,
              );
            if (method === 'GET' && path === '/health' && expectedStatus === 200)
              assert.deepEqual(JSON.parse(body), { product: 'office-helper-portable', version: 1 });
            checks.push({
              protocol: 'http',
              hostname: binding.host,
              port,
              method,
              path,
              status: response.statusCode,
            });
            ok();
          } catch (error) {
            fail(error);
          }
        });
      },
    );
    req.setTimeout(4000, () => req.destroy(new Error('Packaged service request timed out')));
    req.once('error', fail);
    req.end(options.body);
  });
}
async function serverSmoke(mode) {
  await proveAvailable();
  const startArgument = mode === 'files' ? '--files' : config;
  const child = spawn(executable, [join(root, 'app/server.mjs'), startArgument], {
    cwd: root,
    env,
    stdio: ['pipe', 'pipe', 'pipe'],
    windowsHide: true,
  });
  let stdout = '';
  let stderr = '';
  let stopped = false;
  child.stdout.setEncoding('utf8');
  child.stderr.setEncoding('utf8').on('data', (chunk) => (stderr += chunk));
  const closed = new Promise((ok, fail) => {
    child.once('close', (code, signal) => ok({ code, signal }));
    child.once('error', fail);
  });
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
    assert.deepEqual(ready, { ready: true, httpPort: port });
    await request('/health', 200);
    const pages = [
      ['/', 'index.html'],
      ['/?host=files', 'index.html'],
      ['/wps/', 'wps/index.html'],
      ['/wps/writer/', 'wps/writer/index.html'],
      ['/wps/sheet/', 'wps/sheet/index.html'],
    ];
    const asset = artifact.buildInfo.siteFiles.find((f) => /^assets\/.+\.js$/u.test(f.path));
    assert.ok(asset, 'Missing compiled UI bundle');
    pages.push(['/' + asset.path, asset.path]);
    for (const [url, file] of pages)
      await request(url, 200, await readFile(join(root, 'site', file)));
    await request('/', 200, Buffer.alloc(0), { method: 'HEAD' });
    for (const path of [
      '/native-check.html',
      '/__native-report',
      '/extended-check.html',
      '/__extended-report',
      '/.local/native-token',
      '/src/main.tsx',
      '/wps/writer/native-check.html',
      '/wps/sheet/native-check.html',
      '/assets/app.js.map',
      '/manifests/office.xml',
    ])
      await request(path, 404);
    await request('/health', 403, undefined, { headers: { host: 'untrusted.example' } });
    await request('/health', 405, undefined, { method: 'POST' });
    await request('/%2e%2e/secret', 403);
    await request('/%zz', 400);
    await request('/local-office/word-pdf', 405);
    await request('/local-office/word-pdf', 403, undefined, { method: 'POST' });
    await request('/local-office/word-pdf', 400, undefined, {
      method: 'POST',
      headers: {
        origin: `http://127.0.0.1:${port}`,
        'x-office-helper': 'local-file',
        'content-type': 'application/octet-stream',
        'content-length': '7',
      },
      body: Buffer.from('invalid'),
    });
    child.stdin.end('stop\n');
    assert.deepEqual(await withDeadline(closed, 8000, 'Packaged service did not stop'), {
      code: 0,
      signal: null,
    });
    stopped = true;
    assert.equal(stderr, '');
    await proveAvailable();
    return { mode, ready, exitCode: 0, stderrEmpty: true, portReleased: true };
  } finally {
    if (!stopped && child.exitCode === null && child.signalCode === null) {
      child.kill();
      await withDeadline(closed, 5000, 'Verifier child cleanup failed');
    }
  }
}
const modes = [await serverSmoke('config')];
// --files deliberately binds the fixed product port. Isolated high-port runs skip it.
if (port === 18765) modes.push(await serverSmoke('files'));
assert.deepEqual(
  await inventory(root),
  packageBefore,
  'Extracted package changed during execution',
);
assert.equal(
  digest(await ordinaryFile(archivePath)),
  archiveHash,
  'Archive changed during execution',
);
assert.deepEqual(
  await ordinaryFile(checksumPath),
  checksumBytes,
  'Checksum file changed during execution',
);
assert.deepEqual(await ordinaryFile(artifactPath), artifactBytes, 'Artifact report changed');
for (const input of provenance)
  assert.equal(
    digest(await ordinaryFile(input.path)),
    input.sha256,
    `Evidence input changed: ${input.field}`,
  );
assert.deepEqual(await inventory(env.APPDATA), {}, 'Smoke test wrote roaming user configuration');
assert.deepEqual(
  await inventory(env.LOCALAPPDATA),
  {},
  'Smoke test wrote local user configuration',
);
const result = {
  schema: 1,
  kind: 'portable-runtime-verification',
  version,
  productVariant: 'wps-only',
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
  expectedService: artifact.expectedService,
  testedService: { protocol: 'http', ...binding },
  isolatedHttpPort: port !== 18765,
  started: true,
  healthy: true,
  stopped: true,
  exitCode: 0,
  modes,
  checks,
  portsReleased: [binding],
  filesCliTested: port === 18765,
  filesCliSkipReason:
    port === 18765
      ? null
      : 'The --files CLI uses fixed port 18765; this isolated run does not access that port.',
  launcher: { executable: 'Launcher.exe', ...launcherChecks },
  localWpsHelperProcessBypassPresent: true,
  tlsRequired: false,
  registrationPerformed: false,
  trustChangesPerformed: false,
  realWpsLaunched: false,
  userConfigurationIsolated: true,
  userConfigurationFilesWritten: false,
  scratchDirectory: scratch,
  scope:
    'Bundled HTTP server and launcher argument smoke checks. Four UI labels are inspected; controller actions use only a TEMP stub. Real WPS UI, mount lifecycle and COM conversions require separate acceptance.',
};
await writeFile(reportPath, JSON.stringify(result, null, 2), { flag: 'wx' });
console.log(
  JSON.stringify({ ...result, checks: `${checks.length} passed; see evidence file` }, null, 2),
);
