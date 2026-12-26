import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFile } from 'node:child_process';
import { mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import http from 'node:http';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { promisify } from 'node:util';
import JSZip from 'jszip';
import { localOffice, processOffice } from '../../portable/local-office.mjs';

const run = promisify(execFile);
const source = await readFile(new URL('../../portable/local-office.ps1', import.meta.url), 'utf8');

// Exercise the bundled WinPS script on isolated tasks. Replace both activation sites
// before running any fixture, including the one simulating a compatible provider.
async function fixture(t, contract, activation) {
  const root = await mkdtemp(join(tmpdir(), 'office-helper-preflight-'));
  t.after(() => rm(root, { recursive: true, force: true }));
  const taskRoot = join(root, 'tasks');
  const script = join(root, 'worker.ps1');
  const stub = source
    .replaceAll(/New-Object -ComObject (?:KET|KWPS)\.Application/gu, 'Invoke-TestActivation')
    .replace(
      "$excel = $Action -eq 'excel-pdf'",
      contract +
        '\nfunction Invoke-TestActivation {\n' +
        "[IO.File]::AppendAllText((Join-Path $PSScriptRoot 'activation.txt'), $Action)\n" +
        activation +
        "\n}\n$excel = $Action -eq 'excel-pdf'",
    );
  assert.equal(stub.match(/Invoke-TestActivation/gu)?.length, 3);
  assert.doesNotMatch(stub, /-ComObject\s+(?:KET|KWPS)/iu);
  await writeFile(script, stub);
  const probes = [];
  const execute = async (file, args, options) => {
    probes.push(args.at(-3));
    return run(file, [...args.slice(0, -4), script, ...args.slice(-3)], options);
  };
  const server = http.createServer((request, response) => {
    void localOffice(request, response, (action, body, settings) =>
      processOffice(action, body, settings, { taskRoot, execute }),
    );
  });
  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
  t.after(
    () =>
      new Promise((resolve) => {
        server.closeAllConnections();
        server.close(resolve);
      }),
  );
  const origin = 'http://127.0.0.1:' + server.address().port;
  async function send(action) {
    const zip = new JSZip().file('[Content_Types].xml', '<Types/>');
    zip.file(action === 'excel-pdf' ? 'xl/workbook.xml' : 'word/document.xml', '<sample/>');
    const body = await zip.generateAsync({ type: 'nodebuffer' });
    const response = await fetch(origin + '/local-office/' + action, {
      method: 'POST',
      headers: {
        origin,
        'x-office-helper': 'local-file',
        'content-type': 'application/octet-stream',
        'x-page-settings': encodeURIComponent(
          JSON.stringify({ firstNumberedPage: 1, firstNumber: 1, header: '', footer: '' }),
        ),
      },
      body,
    });
    return {
      status: response.status,
      marker: response.headers.get('x-office-helper-error'),
      text: await response.text(),
      body,
    };
  }
  return { root, taskRoot, send, probes };
}

test('missing application contract declines every native route before activation and reclaims unopened copies', async (t) => {
  const { root, taskRoot, send, probes } = await fixture(
    t,
    'function Get-ApplicationRegistration { return $null }',
    "throw 'unexpected activation'",
  );
  const actions = ['word-pdf', 'contents', 'pages', 'excel-pdf'];
  for (const action of actions) {
    const response = await send(action);
    assert.equal(response.status, 503);
    assert.equal(response.marker, 'native-unavailable');
    assert.match(response.text, /未启动自动处理/u);
    assert.deepEqual(await readdir(taskRoot), []);
  }
  assert.deepEqual(probes, actions);
  assert.ok(!(await readdir(root)).includes('activation.txt'));
});

for (const action of ['word-pdf', 'excel-pdf']) {
  test(action + ' refuses ownership when visibility is unavailable', async (t) => {
    // The test runner stands in for a live server. Only the worker's COM entry
    // points and process discovery are replaced. Never activate a real app.
    const contract = String.raw`
function Get-VerifiedApplicationServer { return [Diagnostics.Process]::GetProcessById($receipt.ownerProcessId).MainModule.FileName }
function Get-ProcessIdSnapshot { return ,([Collections.Generic.HashSet[int]]::new()) }
function Get-ComApplicationProcessId { return $receipt.ownerProcessId }
`;
    const activation = String.raw`
$collection = [pscustomobject]@{Count=0}
$app = [pscustomobject]@{Documents=$collection;Workbooks=$collection}
$app | Add-Member ScriptProperty Visible { return $null }
$app | Add-Member ScriptProperty AutomationSecurity { 0 } {
    [IO.File]::WriteAllText((Join-Path $PSScriptRoot 'modified.txt'), 'modified')
}
$app | Add-Member ScriptMethod Quit {
    [IO.File]::WriteAllText((Join-Path $PSScriptRoot 'quit.txt'), 'quit')
}
return $app
`;
    const { root, taskRoot, send } = await fixture(t, contract, activation);
    const response = await send(action);
    assert.equal(response.status, 503);
    assert.equal(response.marker, 'cleanup-pending');
    const files = await readdir(root);
    assert.ok(!files.includes('modified.txt'), 'unverified session was modified');
    assert.ok(!files.includes('quit.txt'), 'unverified session was asked to quit');
    assert.match(response.text, /无法确认 WPS 是否为独立实例/u);
    const [name] = await readdir(taskRoot);
    const state = JSON.parse(await readFile(join(taskRoot, name, 'automation.json'), 'utf8'));
    assert.equal(state.phase, 'pending');
    assert.equal(state.failureStage, 'session-check');
    assert.equal(state.processId, process.pid);
  });
}

for (const [action, activation, stage, detail] of [
  ['word-pdf', "throw 'private-document-name'", 'activation', /启动失败/u],
  [
    'excel-pdf',
    'return [pscustomobject]@{Hwnd=0}',
    'application-window',
    /无法确认 WPS 是否为独立实例/u,
  ],
]) {
  test(
    'unidentified ' + stage + ' failure keeps its copy and blocks the next native operation',
    async (t) => {
      const contract = "function Get-VerifiedApplicationServer { return 'fixture' }";
      const { root, taskRoot, send, probes } = await fixture(t, contract, activation);
      const first = await send(action);
      assert.equal(first.status, 503);
      assert.equal(first.marker, 'cleanup-pending');
      assert.match(first.text, detail);
      assert.doesNotMatch(first.text, /private-document-name/u);
      const names = await readdir(taskRoot);
      assert.equal(names.length, 1);
      const folder = join(taskRoot, names[0]);
      const raw = await readFile(join(folder, 'automation.json'), 'utf8');
      const state = JSON.parse(raw);
      assert.equal(state.phase, 'pending');
      assert.equal(state.processId, 0);
      assert.equal(state.processStartTicks, null);
      assert.equal(state.failureStage, stage);
      assert.match(state.failureHResult, /^0x[0-9A-F]{8}$/u);
      assert.doesNotMatch(raw, /private-document-name/u);
      const second = await send('contents');
      assert.equal(second.marker, 'cleanup-pending');
      assert.doesNotMatch(second.text, detail);
      assert.deepEqual(probes, [action]);
      assert.equal(await readFile(join(root, 'activation.txt'), 'utf8'), action);
      assert.deepEqual(await readdir(taskRoot), names);
      assert.equal(await readFile(join(folder, 'automation.json'), 'utf8'), raw);
      assert.deepEqual(
        await readFile(join(folder, action === 'excel-pdf' ? 'input.xlsx' : 'input.docx')),
        first.body,
      );
    },
  );
}
