import { test } from 'node:test';
import assert from 'node:assert/strict';
import http from 'node:http';
import { readFile } from 'node:fs/promises';
import { join } from 'node:path';
import { execFile } from 'node:child_process';
import { promisify } from 'node:util';
import JSZip from 'jszip';
import { localOffice } from '../../portable/local-office.mjs';

const execFileAsync = promisify(execFile);

test('Hold-Com preserves a collection as one tracked value', async () => {
  const source = await readFile(
    new URL('../../portable/local-office.ps1', import.meta.url),
    'utf8',
  );
  const powershell = join(process.env.WINDIR, 'System32/WindowsPowerShell/v1.0/powershell.exe');
  const script = [
    '$ErrorActionPreference = "Stop"',
    '$tokens = $null; $errors = $null',
    '$ast = [System.Management.Automation.Language.Parser]::ParseInput($env:HOLD_COM_SOURCE, [ref]$tokens, [ref]$errors)',
    'if ($errors.Count) { throw $errors[0] }',
    '$function = $ast.Find({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq "Hold-Com" }, $true)',
    'if ($null -eq $function) { throw "Hold-Com not found" }',
    '. ([scriptblock]::Create($function.Extent.Text))',
    '$value = New-Object System.Collections.ArrayList',
    '[void]$value.Add("first"); [void]$value.Add("second")',
    '$result = @(Hold-Com $value)',
    'if ($result.Count -ne 1 -or -not [object]::ReferenceEquals($result[0], $value)) { throw "Hold-Com enumerated its input" }',
  ].join('; ');
  await execFileAsync(powershell, ['-NoProfile', '-NonInteractive', '-Command', script], {
    windowsHide: true,
    env: { ...process.env, HOLD_COM_SOURCE: source },
  });
});

test('a killed PowerShell timeout reports that WPS state is unknown and the copy was retained', async (t) => {
  const server = http.createServer((request, response) => {
    void localOffice(request, response, async () => {
      throw Object.assign(new Error('Timed out'), {
        killed: true,
        cleanupFailed: true,
        cleanupPending: true,
        signal: 'SIGTERM',
      });
    });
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
  const archive = await new JSZip()
    .file('report.txt', 'Report')
    .generateAsync({ type: 'nodebuffer' });
  const response = await fetch(origin + '/local-office/word-pdf', {
    method: 'POST',
    headers: {
      origin,
      'x-office-helper': 'local-file',
      'content-type': 'application/octet-stream',
    },
    body: archive,
  });

  assert.equal(response.status, 504);
  assert.equal(response.headers.get('x-office-helper-error'), 'cleanup-pending');
  assert.match(await response.text(), /无法确认 WPS 是否退出/u);
});

test('ordinary pending cleanup blocks another native task with a recoverable status', async (t) => {
  const server = http.createServer((request, response) => {
    void localOffice(request, response, async () => {
      throw Object.assign(new SyntaxError('Damaged recovery record'), {
        cleanupPending: true,
        cleanupFailed: true,
      });
    });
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
  const archive = await new JSZip()
    .file('report.txt', 'Report')
    .generateAsync({ type: 'nodebuffer' });
  const response = await fetch(origin + '/local-office/word-pdf', {
    method: 'POST',
    headers: {
      origin,
      'x-office-helper': 'local-file',
      'content-type': 'application/octet-stream',
    },
    body: archive,
  });
  assert.equal(response.status, 503);
  assert.equal(response.headers.get('x-office-helper-error'), 'cleanup-pending');
  assert.match(await response.text(), /尚未安全清理/u);
});
