import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFile } from 'node:child_process';
import { copyFile, mkdtemp, mkdir, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { basename, dirname, join, resolve } from 'node:path';
import { promisify } from 'node:util';

const run = promisify(execFile);

test(
  'Launcher shutdown retains failed process handles and safely retries isolated cleanup',
  { skip: process.platform !== 'win32', timeout: 120_000 },
  async (t) => {
    const root = await mkdtemp(join(tmpdir(), 'office-helper-launcher-中文 空格-'));
    t.after(async () => {
      assert.equal(dirname(resolve(root)), resolve(tmpdir()));
      assert.ok(basename(root).startsWith('office-helper-launcher-'));
      await rm(root, { recursive: true, force: true });
    });
    await mkdir(join(root, 'app'));
    await copyFile(
      'tests/portable/launcher-controller.fixture.ps1',
      join(root, 'app/controller.ps1'),
    );
    const executable = join(root, 'LifecycleTests.exe');
    const compiler = join(process.env.WINDIR, 'Microsoft.NET/Framework64/v4.0.30319/csc.exe');
    await run(compiler, [
      '/nologo',
      '/target:winexe',
      '/platform:anycpu',
      '/optimize+',
      '/utf8output',
      '/reference:System.Windows.Forms.dll',
      '/reference:System.Drawing.dll',
      '/reference:System.Web.Extensions.dll',
      '/win32manifest:' + resolve('portable/launcher.manifest'),
      '/out:' + join(root, 'Launcher.exe'),
      resolve('portable/Launcher.cs'),
    ]);
    await run(compiler, [
      '/nologo',
      '/target:exe',
      '/main:LauncherLifecycleTests',
      '/utf8output',
      '/reference:System.Windows.Forms.dll',
      '/reference:System.Drawing.dll',
      '/reference:System.Web.Extensions.dll',
      '/out:' + executable,
      resolve('portable/Launcher.cs'),
      resolve('tests/portable/launcher.tests.cs'),
    ]);
    await mkdir(join(root, 'runtime'));
    await copyFile(executable, join(root, 'runtime/node.exe'));
    await writeFile(join(root, 'app/server.mjs'), 'fixture');
    const { stdout, stderr } = await run(executable, [root], {
      timeout: 90_000,
      env: { ...process.env, APPDATA: join(root, 'roaming'), LOCALAPPDATA: join(root, 'local') },
      encoding: 'utf8',
    });
    assert.equal(stderr, '');
    assert.match(stdout, /PASS: 18 launcher lifecycle cases/);
    t.diagnostic(stdout.trim().split(/\r?\n/).at(-1));
  },
);
