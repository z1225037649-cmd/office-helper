import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFile, spawn } from 'node:child_process';
import { once } from 'node:events';
import { randomBytes } from 'node:crypto';
import { mkdtemp, mkdir, readFile, readdir, rm, symlink, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { promisify } from 'node:util';
import { processOffice, recoverLocalOfficeTasks } from '../../portable/local-office.mjs';

const run = promisify(execFile);
const powershell = join(process.env.WINDIR, 'System32/WindowsPowerShell/v1.0/powershell.exe');

// Parse the bundled file without invoking the worker or passing its source through
// a size-limited Windows environment variable. Only selected AST blocks run.
async function runWorkerProbe(code, env = {}) {
  const setup = String.raw`
$ErrorActionPreference = 'Stop'
$tokens = $null; $errors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile($env:OFFICE_HELPER_PS1, [ref]$tokens, [ref]$errors)
if ($errors.Count) { throw $errors[0] }
`;
  await run(powershell, ['-NoProfile', '-NonInteractive', '-Command', setup + code], {
    windowsHide: true,
    env: {
      ...process.env,
      OFFICE_HELPER_PS1: fileURLToPath(new URL('../../portable/local-office.ps1', import.meta.url)),
      ...env,
    },
  });
}

test('another Node cannot reclaim a live writer prepared task, and can recover it after writer exit', async (t) => {
  const { taskRoot } = await fixture(t);
  const childCode = [
    'const { processOffice } = await import(process.env.OFFICE_HELPER_TEST_MODULE);',
    'const keepAlive = setInterval(() => {}, 1000);',
    'await processOffice("word-pdf", Buffer.from("private test copy"), undefined, {',
    'taskRoot: process.env.OFFICE_HELPER_TEST_ROOT,',
    'execute: async () => { console.log("prepared"); await new Promise(() => {}); }',
    '});',
    'clearInterval(keepAlive);',
  ].join('\n');
  const child = spawn(process.execPath, ['--input-type=module', '-e', childCode], {
    windowsHide: true,
    env: {
      ...process.env,
      OFFICE_HELPER_TEST_MODULE: new URL('../../portable/local-office.mjs', import.meta.url).href,
      OFFICE_HELPER_TEST_ROOT: taskRoot,
    },
    stdio: ['ignore', 'pipe', 'pipe'],
  });
  const closed = once(child, 'exit');
  t.after(async () => {
    if (child.exitCode === null && child.signalCode === null) child.kill();
    await closed;
  });
  let stderr = '';
  child.stderr.on('data', (part) => {
    stderr += part;
  });
  const ready = await Promise.race([
    once(child.stdout, 'data').then(([part]) => part.toString()),
    closed.then(() => {
      throw new Error('Writer exited before ready: ' + stderr);
    }),
  ]);
  assert.match(ready, /prepared/u);
  assert.deepEqual(await recoverLocalOfficeTasks({ taskRoot }), {
    pendingCount: 1,
    recoveredCount: 0,
  });
  const [name] = await readdir(taskRoot);
  assert.equal(await readFile(join(taskRoot, name, 'input.docx'), 'utf8'), 'private test copy');
  child.kill();
  await closed;
  assert.deepEqual(await recoverLocalOfficeTasks({ taskRoot }), {
    pendingCount: 0,
    recoveredCount: 1,
  });
  assert.deepEqual(await readdir(taskRoot), []);
});

async function fixture(t) {
  const root = await mkdtemp(join(tmpdir(), 'office-helper-recovery-test-'));
  const taskRoot = join(root, 'tasks');
  await mkdir(taskRoot);
  t.after(() => rm(root, { recursive: true, force: true }));
  return { root, taskRoot };
}

async function task(taskRoot, state = {}, action = 'word-pdf') {
  const id = randomBytes(16).toString('hex');
  const folder = join(taskRoot, 'task-' + id);
  await mkdir(folder);
  await writeFile(
    join(folder, 'task.json'),
    JSON.stringify({
      schema: 1,
      product: 'office-helper-local-office',
      id,
      action,
      ownerProcessId: 2147483647,
      ownerStartTicks: '638000000000000000',
    }),
  );
  await writeFile(
    join(folder, 'automation.json'),
    JSON.stringify({ schema: 1, id, phase: 'pending', ...state }),
  );
  await writeFile(join(folder, 'input.docx'), 'test copy');
  return { id, folder };
}

async function privateProcess(t) {
  const child = spawn(process.execPath, ['-e', 'setInterval(() => {}, 1000)'], {
    windowsHide: true,
    stdio: 'ignore',
  });
  await once(child, 'spawn');
  const closed = once(child, 'exit');
  t.after(async () => {
    if (child.exitCode === null && child.signalCode === null) child.kill();
    await closed;
  });
  const { stdout } = await run(
    powershell,
    [
      '-NoProfile',
      '-NonInteractive',
      '-Command',
      '$process = [Diagnostics.Process]::GetProcessById([int]$env:OFFICE_HELPER_TEST_PID); try { $process.StartTime.ToUniversalTime().Ticks.ToString() } finally { $process.Dispose() }',
    ],
    { windowsHide: true, env: { ...process.env, OFFICE_HELPER_TEST_PID: String(child.pid) } },
  );
  return { child, closed, processId: child.pid, processStartTicks: stdout.trim() };
}

test('recovery preserves a live exact process and reclaims the copy only after it exits', async (t) => {
  const { taskRoot } = await fixture(t);
  const process = await privateProcess(t);
  const { folder } = await task(taskRoot, {
    processId: process.processId,
    processStartTicks: process.processStartTicks,
  });
  assert.deepEqual(await recoverLocalOfficeTasks({ taskRoot }), {
    pendingCount: 1,
    recoveredCount: 0,
  });
  assert.equal(await readFile(join(folder, 'input.docx'), 'utf8'), 'test copy');
  assert.equal(process.child.exitCode, null, 'recovery must never terminate a process');
  process.child.kill();
  await process.closed;
  assert.deepEqual(await recoverLocalOfficeTasks({ taskRoot }), {
    pendingCount: 0,
    recoveredCount: 1,
  });
  assert.deepEqual(await readdir(taskRoot), []);
});

test('PID reuse leaves an unrelated current process intact while reclaiming an exited task', async (t) => {
  const { taskRoot } = await fixture(t);
  const process = await privateProcess(t);
  await task(taskRoot, {
    processId: process.processId,
    processStartTicks: (BigInt(process.processStartTicks) - 10000n).toString(),
  });
  assert.deepEqual(await recoverLocalOfficeTasks({ taskRoot }), {
    pendingCount: 0,
    recoveredCount: 1,
  });
  assert.equal(process.child.exitCode, null);
});

test('unknown activation, invalid receipts and inaccessible process probes remain pending', async (t) => {
  const { taskRoot } = await fixture(t);
  await task(taskRoot, { phase: 'activating' });
  const broken = await task(taskRoot, { phase: 'safe' });
  await writeFile(join(broken.folder, 'task.json'), '{');
  await task(taskRoot, { processId: 123, processStartTicks: '638000000000000000' });
  let probes = 0;
  const summary = await recoverLocalOfficeTasks({
    taskRoot,
    execute: async (file, args, options) => {
      if (args.at(-3) === 'recover-owner') return run(file, args, options);
      probes++;
      throw new Error('Access denied');
    },
  });
  assert.deepEqual(summary, { pendingCount: 3, recoveredCount: 0 });
  assert.equal(probes, 1, 'unknown activation must not guess an identity');
  assert.equal((await readdir(taskRoot)).length, 3);
});

test('a legacy pending record with no WPS identity survives writer exit and blocks activation', async (t) => {
  const { taskRoot } = await fixture(t);
  const { folder } = await task(taskRoot, { processId: 0, processStartTicks: null });
  const initial = await readFile(join(folder, 'automation.json'));
  const calls = [];
  await assert.rejects(
    processOffice('excel-pdf', Buffer.from('second'), undefined, {
      taskRoot,
      execute: async (file, args, options) => {
        calls.push(args.at(-3));
        assert.equal(args.at(-3), 'recover-owner');
        return run(file, args, options);
      },
    }),
    { cleanupPending: true },
  );
  assert.deepEqual(calls, ['recover-owner']);
  assert.deepEqual(await readFile(join(folder, 'automation.json')), initial);
  assert.equal(await readFile(join(folder, 'input.docx'), 'utf8'), 'test copy');
  assert.equal((await readdir(taskRoot)).length, 1);
});

test('revealing a download leaves pending automation alone and cleans up its own settings', async (t) => {
  const { taskRoot } = await fixture(t);
  const { folder, id } = await task(taskRoot, { processId: 0, processStartTicks: null });
  const before = await readFile(join(folder, 'automation.json'));
  const settings = { name: 'result.pdf', size: 123, digest: 'f'.repeat(64) };
  const calls = [];
  await processOffice('reveal', Buffer.alloc(0), settings, {
    taskRoot,
    execute: async (_file, args) => {
      const [action, current] = args.slice(-3);
      calls.push(action);
      assert.notEqual(current, folder);
      assert.deepEqual(
        JSON.parse(await readFile(join(current, 'settings.json'), 'utf8')),
        settings,
      );
      assert.deepEqual((await readdir(current)).sort(), [
        'automation.json',
        'settings.json',
        'task.json',
      ]);
    },
  });
  assert.deepEqual(calls, ['reveal']);
  assert.deepEqual(await readdir(taskRoot), ['task-' + id]);
  assert.deepEqual(await readFile(join(folder, 'automation.json')), before);
});

for (const changed of ['task.json', 'automation.json']) {
  test('recovery retains a task if ' + changed + ' changes during a process probe', async (t) => {
    const { taskRoot } = await fixture(t);
    const { folder } = await task(taskRoot, {
      processId: 123,
      processStartTicks: '638000000000000000',
    });
    const path = join(folder, changed);
    const next = JSON.parse(await readFile(path, 'utf8'));
    if (changed === 'task.json') next.ownerProcessId = 456;
    else next.processId = 456;
    const calls = [];
    const summary = await recoverLocalOfficeTasks({
      taskRoot,
      execute: async (_file, args) => {
        const [action, , id] = args.slice(-3);
        calls.push(action);
        if (action === 'recover') await writeFile(path, JSON.stringify(next));
        return { stdout: JSON.stringify({ id, processState: 'exited' }) };
      },
    });
    assert.deepEqual(calls, ['recover-owner', 'recover']);
    assert.deepEqual(summary, { pendingCount: 1, recoveredCount: 0 });
    assert.equal(await readFile(join(folder, 'input.docx'), 'utf8'), 'test copy');
  });
}

test('recovery rereads activation state after proving the writer exited', async (t) => {
  const { taskRoot } = await fixture(t);
  const { folder, id } = await task(taskRoot, { phase: 'prepared' });
  assert.deepEqual(
    await recoverLocalOfficeTasks({
      taskRoot,
      execute: async (_file, args) => {
        assert.equal(args.at(-3), 'recover-owner');
        await writeFile(
          join(folder, 'automation.json'),
          JSON.stringify({ schema: 1, id, phase: 'activating' }),
        );
        return { stdout: JSON.stringify({ id, processState: 'exited' }) };
      },
    }),
    { pendingCount: 1, recoveredCount: 0 },
  );
  assert.equal(await readFile(join(folder, 'input.docx'), 'utf8'), 'test copy');
});

test('prepared tasks recover without COM while foreign content and junctions are preserved', async (t) => {
  const { root, taskRoot } = await fixture(t);
  await task(taskRoot, { phase: 'prepared' });
  const unexpected = await task(taskRoot, { phase: 'safe' });
  await writeFile(join(unexpected.folder, 'unrelated.txt'), 'keep');
  const outside = join(root, 'outside');
  await mkdir(outside);
  await writeFile(join(outside, 'keep.txt'), 'keep');
  await symlink(outside, join(taskRoot, 'task-' + 'a'.repeat(32)), 'junction');
  assert.deepEqual(
    await recoverLocalOfficeTasks({
      taskRoot,
      execute: async (file, args, options) => {
        assert.equal(args.at(-3), 'recover-owner', 'only a writer identity probe may run');
        return run(file, args, options);
      },
    }),
    { pendingCount: 2, recoveredCount: 1 },
  );
  assert.equal(await readFile(join(outside, 'keep.txt'), 'utf8'), 'keep');
  assert.equal(await readFile(join(unexpected.folder, 'unrelated.txt'), 'utf8'), 'keep');
});

test('a successful conversion reads the result and removes its confirmed safe task', async (t) => {
  const { taskRoot } = await fixture(t);
  const bytes = await processOffice('word-pdf', Buffer.from('input'), undefined, {
    taskRoot,
    execute: async (_file, args) => {
      const [action, folder, id] = args.slice(-3);
      assert.equal(action, 'word-pdf');
      assert.equal(await readFile(join(folder, 'input.docx'), 'utf8'), 'input');
      await writeFile(join(folder, 'result.pdf'), '%PDF-test result');
      await writeFile(
        join(folder, 'automation.json'),
        JSON.stringify({ schema: 1, id, phase: 'safe' }),
      );
      return { stdout: '' };
    },
  });
  assert.equal(bytes.toString(), '%PDF-test result');
  assert.deepEqual(await readdir(taskRoot), []);
});

test('an invalid package fails before COM activation and leaves no task copies', async (t) => {
  const { taskRoot } = await fixture(t);
  await assert.rejects(
    processOffice('word-pdf', Buffer.from('invalid package'), undefined, { taskRoot }),
    (error) => !error.cleanupFailed && !error.cleanupPending,
  );
  assert.deepEqual(await readdir(taskRoot), []);
});

test('PowerShell atomically persists process identity without changing the task receipt', async (t) => {
  const { taskRoot } = await fixture(t);
  const { folder, id } = await task(taskRoot, { phase: 'prepared' });
  const receipt = await readFile(join(folder, 'task.json'), 'utf8');
  const code = String.raw`
$definition = $ast.Find({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Write-TaskState' }, $true)
. ([scriptblock]::Create($definition.Extent.Text))
$Folder = $env:OFFICE_HELPER_STATE_FOLDER; $TaskId = $env:OFFICE_HELPER_STATE_ID
$statePath = Join-Path $Folder 'automation.json'
$script:applicationProcessId = 42; $script:applicationStartTicks = '638000000000000000'
Write-TaskState 'identified'
`;
  await runWorkerProbe(code, {
    OFFICE_HELPER_STATE_FOLDER: folder,
    OFFICE_HELPER_STATE_ID: id,
  });
  assert.deepEqual(JSON.parse(await readFile(join(folder, 'automation.json'), 'utf8')), {
    schema: 1,
    id,
    phase: 'identified',
    processId: 42,
    processStartTicks: '638000000000000000',
  });
  assert.equal(await readFile(join(folder, 'task.json'), 'utf8'), receipt);
  assert.equal((await readdir(folder)).includes('automation.tmp'), false);
});

for (const timeout of [false, true]) {
  test(
    (timeout ? 'timeout' : 'ordinary Close failure') + ' retains a live copy until later recovery',
    async (t) => {
      const { taskRoot } = await fixture(t);
      const process = await privateProcess(t);
      await assert.rejects(
        processOffice('word-pdf', Buffer.from('input'), undefined, {
          taskRoot,
          execute: async (file, args, options) => {
            const [action, folder, id] = args.slice(-3);
            if (action === 'recover') return run(file, args, options);
            await writeFile(
              join(folder, 'automation.json'),
              JSON.stringify({
                schema: 1,
                id,
                phase: 'pending',
                processId: process.processId,
                processStartTicks: process.processStartTicks,
              }),
            );
            throw Object.assign(new Error('Automation failed'), {
              code: timeout ? null : 27,
              killed: timeout,
            });
          },
        }),
        (error) => error.cleanupPending === true && error.cleanupFailed === true,
      );
      const [name] = await readdir(taskRoot);
      assert.equal(await readFile(join(taskRoot, name, 'input.docx'), 'utf8'), 'input');
      assert.equal(process.child.exitCode, null);
      await assert.rejects(
        processOffice('word-pdf', Buffer.from('second'), undefined, {
          taskRoot,
          execute: async (file, args, options) => {
            assert.equal(args.at(-3), 'recover', 'pending recovery must block a new activation');
            return run(file, args, options);
          },
        }),
        (error) => error.cleanupPending === true,
      );
      process.child.kill();
      await process.closed;
      assert.deepEqual(await recoverLocalOfficeTasks({ taskRoot }), {
        pendingCount: 0,
        recoveredCount: 1,
      });
    },
  );
}

test('cleanup ownership guard refuses visible sessions, foreign files and nonempty Quit', async () => {
  await runWorkerProbe(String.raw`
foreach ($name in @('Hold-Com','Release-Com','Test-PrivateApplicationSession')) {
  $definition = $ast.Find({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name }, $true)
  . ([scriptblock]::Create($definition.Extent.Text))
}
function Get-RecordedProcessState { return $script:processState }
function Get-ComApplicationProcessId { return $script:probePid }
$script:processState = 'same'; $script:probePid = 9; $script:applicationProcessId = 9
$script:document = [pscustomobject]@{FullName='C:\Tasks\input.docx'}
$documents = [pscustomobject]@{Count=1}
$documents | Add-Member ScriptMethod Item { param($index) return $script:document }
$application = [pscustomobject]@{Visible=$false;Documents=$documents;Workbooks=$documents}
$source = [IO.Path]::GetFullPath('C:\Tasks\input.docx')
foreach ($excel in @($false,$true)) {
  if (-not (Test-PrivateApplicationSession $application $excel $source $false)) { throw 'Own hidden copy was refused' }
  if (Test-PrivateApplicationSession $application $excel $source $true) { throw 'Quit accepted a nonempty session' }
  $application.Visible = $true
  if (Test-PrivateApplicationSession $application $excel $source $false) { throw 'Visible session accepted' }
  $application.Visible = $false; $documents.Count = 2
  if (Test-PrivateApplicationSession $application $excel $source $false) { throw 'Other user document accepted' }
  $documents.Count = 1; $script:document.FullName = 'C:\Tasks\user.docx'
  if (Test-PrivateApplicationSession $application $excel $source $false) { throw 'Foreign document accepted' }
  $script:document.FullName = $source; $script:probePid = 10
  if (Test-PrivateApplicationSession $application $excel $source $false) { throw 'Changed process accepted' }
  $script:probePid = 9; $script:processState = 'unknown'
  if (Test-PrivateApplicationSession $application $excel $source $false) { throw 'Unknown identity accepted' }
  $script:processState = 'same'; $documents.Count = 0
  if (-not (Test-PrivateApplicationSession $application $excel $source $true)) { throw 'Hidden empty instance refused' }
  if (Test-PrivateApplicationSession $application $excel $source $false $script:document) { throw 'Close accepted a missing copy' }
  foreach ($badCount in @($null, $false, '0', '1')) {
    $documents.Count = $badCount
    if (Test-PrivateApplicationSession $application $excel $source $true) { throw 'Unverified Count accepted for Quit' }
    if (Test-PrivateApplicationSession $application $excel $source $false $script:document) { throw 'Unverified Count accepted for Close' }
  }
  foreach ($bad in @([pscustomobject]@{}, [pscustomobject]@{Visible=$false;Documents=$null;Workbooks=$null},
      [pscustomobject]@{Documents=$documents;Workbooks=$documents},
      [pscustomobject]@{Visible=$false;Documents=$documents;Workbooks=$documents})) {
    if ($bad.PSObject.Properties['Visible'] -and $bad.Documents) {
      $bad | Add-Member ScriptProperty Visible { throw 'failed read' } -Force
    }
    $documents.Count = 0
    if (Test-PrivateApplicationSession $bad $excel $source $true) { throw 'Unreadable session accepted for Quit' }
    $documents.Count = 1
    if (Test-PrivateApplicationSession $bad $excel $source $false $script:document) { throw 'Unreadable session accepted for Close' }
  }
  $documents.Count = 1
}
$raceDocuments = [pscustomobject]@{}
$raceApp = [pscustomobject]@{Visible=$false;Documents=$raceDocuments;Workbooks=$raceDocuments}
$raceDocuments | Add-Member ScriptProperty Count {
  $raceApp.Visible = $true
  return 0
}
if (Test-PrivateApplicationSession $raceApp $false $source $true) { throw 'Visibility race accepted for Quit' }
`);
});

test('only KET may use a matching et.exe from the registered WPS installation', async (t) => {
  const dir = await mkdtemp(join(tmpdir(), 'office-helper-ket-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  await writeFile(join(dir, 'et.exe'), 'fixture');
  await runWorkerProbe(
    String.raw`
$definition = $ast.Find({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Test-ApplicationServer' }, $true)
class FixtureVersion {
  static [object] GetVersionInfo([string] $file) {
    if ([IO.Path]::GetFileName($file) -eq 'wps.exe') { return $global:launcherVersion }
    return $global:sheetVersion
  }
}
. ([scriptblock]::Create($definition.Extent.Text.Replace('[Diagnostics.FileVersionInfo]', '[FixtureVersion]')))
$global:launcherVersion = @{CompanyName='WPS'; ProductVersion='12.1'}
$global:sheetVersion = @{CompanyName='WPS'; ProductVersion='12.1'; OriginalFilename='et.exe'}
$launcher = Join-Path $env:OFFICE_HELPER_KET 'wps.exe'
$sheet = Join-Path $env:OFFICE_HELPER_KET 'et.exe'
if (!(Test-ApplicationServer $launcher $launcher $false)) { throw 'Direct Writer server rejected' }
if (!(Test-ApplicationServer $sheet $sheet $true)) { throw 'Direct KET server rejected' }
if (!(Test-ApplicationServer $sheet $launcher $true)) { throw 'KET sibling rejected' }
if (Test-ApplicationServer $sheet $launcher $false) { throw 'Writer accepted KET' }
if (Test-ApplicationServer $sheet 'C:\Other\wps.exe' $true) { throw 'Foreign directory accepted' }
if (Test-ApplicationServer $launcher $sheet $true) { throw 'Unregistered launcher accepted' }
foreach ($field in 'CompanyName','ProductVersion','OriginalFilename') {
    $old = $sheetVersion[$field]
    foreach ($bad in 'different','',$null) {
        $sheetVersion[$field] = $bad
        if (Test-ApplicationServer $sheet $launcher $true) { throw "Invalid $field accepted" }
    }
    $sheetVersion[$field] = $old
}
`,
    { OFFICE_HELPER_KET: dir },
  );
});

test('Writer window fallback binds the blank and input to one hidden application and process', async () => {
  await runWorkerProbe(String.raw`
foreach ($name in 'Hold-Com','Release-Com','Test-HiddenWriter','Initialize-WriterWindow','Close-WriterProbe','Get-ComApplicationProcessId','Test-PrivateApplicationSession') {
  $definition = $ast.Find({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name }, $true)
  . ([scriptblock]::Create($definition.Extent.Text))
}
function Get-RecordedProcessState { return 'same' }
function Get-WriterWindowProcessId($doc) { return $doc.Owner }
$script:useWriterWindow = $true
$script:applicationProcessId = 12
$script:docs = [pscustomobject]@{Count=0}
$script:wins = [pscustomobject]@{Count=0}
$script:blank = [pscustomobject]@{Saved=$true; Path=''; Owner=12}
$script:blank | Add-Member ScriptMethod Close {
  $script:closed = $true
  $script:docs.Count = $script:wins.Count = 0
}
$script:docs | Add-Member ScriptMethod Add {
  param($template,$newTemplate,$type,$visible)
  if ($visible -isnot [bool] -or $visible) { throw 'Probe must be hidden' }
  $script:docs.Count = $script:wins.Count = 1
  $script:item = $script:blank
  return $script:blank
}
$script:docs | Add-Member ScriptMethod Item { return $script:item }
$app = [pscustomobject]@{Visible=$false; UserControl=$false; Documents=$docs; Windows=$wins}
foreach ($property in 'Visible','UserControl') {
  foreach ($value in $true,$null,0) {
    $app.$property = $value
    try { Initialize-WriterWindow $app } catch { continue }
    throw 'Unsafe window probe accepted'
  }
  $app.$property = $false
}
$wins.Count = 1
if (Test-HiddenWriter $app 0) { throw 'Foreign window accepted' }
$wins.Count = 0
Initialize-WriterWindow $app
if ((Get-ComApplicationProcessId $app) -ne 12) { throw 'Wrong probe owner' }
foreach ($property in 'Saved','Path','Owner') {
  $old = $blank.$property
  $blank.$property = $null
  try { Close-WriterProbe $app } catch { $blank.$property = $old; continue }
  throw 'Changed probe accepted'
}
if ($script:closed) { throw 'Unverified probe closed' }
Close-WriterProbe $app
$path = 'C:\Tasks\input.docx'
if (!$script:closed -or !(Test-PrivateApplicationSession $app $false $path $true)) { throw 'Probe cleanup failed' }
if (Test-PrivateApplicationSession $app.PSObject.Copy() $false $path $true) { throw 'Application switched' }
$script:item = [pscustomobject]@{FullName=$path;Owner=12}
$docs.Count = $wins.Count = 1
if (!(Test-PrivateApplicationSession $app $false $path $false $item)) { throw 'Owned document refused' }
$item.Owner = 13
if (Test-PrivateApplicationSession $app $false $path $false $item) { throw 'Foreign HWND accepted' }
`);
});

const cleanupProbeSetup = String.raw`
# Execute the worker's own finalizer to exercise both the guard and its call sites.
$worker = @($ast.EndBlock.Statements | Where-Object { $_ -is [System.Management.Automation.Language.TryStatementAst] -and $_.Finally })
if ($worker.Count -ne 1) { throw 'Expected one automation finalizer' }
$block = $worker[0].Finally.Extent.Text
$cleanup = [scriptblock]::Create($block.Substring(1, $block.Length - 2))
foreach ($name in @('Hold-Com','Test-PrivateApplicationSession')) {
  $definition = $ast.Find({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name }, $true)
  . ([scriptblock]::Create($definition.Extent.Text))
}
function Get-ComApplicationProcessId { return 9 }
function Release-ComChildren {}
$script:applicationProcessId = 9
$script:applicationStartTicks = '638000000000000000'
$owned = $true; $activationAttempted = $true
`;

test('Writer and Excel cleanup keep a shared document wrapper alive until Close', async () => {
  await runWorkerProbe(String.raw`
${cleanupProbeSetup}
function Get-RecordedProcessState { if ($script:quit) { return 'exited' }; return 'same' }
function Release-Com($value) { $script:events.Add('release-' + $value.Role) }
function Write-TaskState($phase) { $script:events.Add($phase) }
foreach ($excel in $false,$true) {
  foreach ($shared in $false,$true) {
    $code = 0; $script:quit = $false
    $script:events = [Collections.Generic.List[string]]::new()
    $source = if ($excel) { 'C:\Tasks\input.xlsx' } else { 'C:\Tasks\input.docx' }
    $document = [pscustomobject]@{Role='document';FullName=$source}
    $document | Add-Member ScriptMethod Close {
      $script:events.Add('close')
      $script:collection.Count = 0
    }
    $script:item = if ($shared) { $document } else { [pscustomobject]@{Role='item';FullName=$source} }
    $script:collection = [pscustomobject]@{Role='collection';Count=1}
    $script:collection | Add-Member ScriptMethod Item { param($index) return $script:item }
    $application = [pscustomobject]@{Role='app';Visible=$false}
    $property = if ($excel) { 'Workbooks' } else { 'Documents' }
    $application | Add-Member NoteProperty $property $script:collection
    $application | Add-Member ScriptMethod Quit { $script:events.Add('quit'); $script:quit = $true }
    . $cleanup
    $expected = 'release-collection close release-document release-collection quit release-app safe'
    if (-not $shared) { $expected = 'release-item ' + $expected }
    if ($code -ne 0 -or ($script:events -join ' ') -cne $expected) {
      throw "Unexpected cleanup sequence for $property shared=$shared code=$code events=$script:events"
    }
  }
}
`);
});

test('cleanup skips Quit after Close throws and checks the recorded process before marking safe', async () => {
  await runWorkerProbe(String.raw`
${cleanupProbeSetup}
function Get-RecordedProcessState($processId, $startTicks, $waitMilliseconds) {
  if ($processId -ne 9 -or $startTicks -cne '638000000000000000') { throw 'Incorrect process identity' }
  if ($waitMilliseconds -gt 0) {
    $script:events.Add('probe')
    return $finalState
  }
  return 'same'
}
function Release-Com($value) { $script:events.Add('release-' + $value.Role) }
function Write-TaskState($phase) { $script:events.Add($phase) }
function Write-AutomationFailure($exception) { $script:events.Add('failure') }
foreach ($excel in $false,$true) {
  $source = if ($excel) { 'C:\Tasks\input.xlsx' } else { 'C:\Tasks\input.docx' }
  $property = if ($excel) { 'Workbooks' } else { 'Documents' }
  foreach ($shared in $false,$true) {
    foreach ($finalState in 'same','unknown','exited') {
      $code = 0
      $script:events = [Collections.Generic.List[string]]::new()
      $document = [pscustomobject]@{Role='document';FullName=$source}
      $document | Add-Member ScriptMethod Close {
        $script:events.Add('close')
        # A partial Close can empty the collection before reporting failure.
        $script:collection.Count = 0
        throw 'Close failed'
      }
      $script:item = if ($shared) { $document } else { [pscustomobject]@{Role='item';FullName=$source} }
      $script:collection = [pscustomobject]@{Role='collection';Count=1}
      $script:collection | Add-Member ScriptMethod Item { param($index) return $script:item }
      $application = [pscustomobject]@{Role='app';Visible=$false}
      $application | Add-Member NoteProperty $property $script:collection
      $application | Add-Member ScriptMethod Quit { $script:events.Add('quit') }
      . $cleanup
      $phase = if ($finalState -ceq 'exited') { 'safe' } else { 'pending' }
      $expected = "release-collection close release-document release-app failure probe $phase"
      if (-not $shared) { $expected = 'release-item ' + $expected }
      if ($code -ne 27 -or ($script:events -join ' ') -cne $expected) {
        throw "Unsafe cleanup for $property shared=$shared state=$finalState code=$code events=$script:events"
      }
    }
  }
}
`);
});

test('cleanup checks both paths before the last visibility check for Writer and Excel', async () => {
  await runWorkerProbe(String.raw`
${cleanupProbeSetup}
function Get-RecordedProcessState { return 'same' }
function Release-Com($value) {}
function Write-TaskState($phase) { $script:phase = $phase }
function Write-AutomationFailure($exception) { $script:failure = $exception }
foreach ($excel in $false,$true) {
  $source = if ($excel) { 'C:\Tasks\input.xlsx' } else { 'C:\Tasks\input.docx' }
  $property = if ($excel) { 'Workbooks' } else { 'Documents' }
  foreach ($shared in $false,$true) {
    foreach ($fault in 'visible','foreign') {
      foreach ($onRead in 1,2) {
        $code = 0; $script:phase = $null; $script:reads = 0
        $script:closed = $false; $script:quit = $false
        $application = [pscustomobject]@{Visible=$false}
        $collection = [pscustomobject]@{Count=1}
        $document = [pscustomobject]@{}
        $script:item = if ($shared) { $document } else { [pscustomobject]@{} }
        $readPath = {
          $script:reads++
          if ($script:reads -eq $onRead) {
            if ($fault -eq 'foreign') { return 'C:\Tasks\other.docx' }
            $application.Visible = $true
          }
          return $source
        }
        $document | Add-Member ScriptProperty FullName $readPath
        if (-not $shared) { $script:item | Add-Member ScriptProperty FullName $readPath }
        $document | Add-Member ScriptMethod Close { $script:closed = $true }
        $collection | Add-Member ScriptMethod Item { param($index) return $script:item }
        $application | Add-Member NoteProperty $property $collection
        $application | Add-Member ScriptMethod Quit { $script:quit = $true }
        . $cleanup
        if ($script:closed -or $script:quit -or $script:reads -ne 2 -or $code -ne 28 -or $script:phase -cne 'pending') {
          throw "Unsafe cleanup for $property shared=$shared fault=$fault read=$onRead code=$code phase=$script:phase"
        }
      }
    }
  }
}
`);
});
