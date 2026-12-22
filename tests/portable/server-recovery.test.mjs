import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFile, spawn } from 'node:child_process';
import { once } from 'node:events';
import { mkdtemp, mkdir, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { promisify } from 'node:util';

const run = promisify(execFile);

test(
  'CLI shutdown reports retained work and standalone recovery leaves unknown activation intact',
  { timeout: 30000 },
  async (t) => {
    const root = await mkdtemp(join(tmpdir(), 'office-helper-stop-recovery-'));
    let child;
    t.after(async () => {
      if (child && child.exitCode === null && child.signalCode === null) {
        const closed = once(child, 'close');
        child.kill();
        await closed;
      }
      assert.ok(root.startsWith(tmpdir()));
      await rm(root, { recursive: true, force: true });
    });
    const local = join(root, 'local');
    const id = 'a'.repeat(32);
    const folder = join(local, 'OfficeHelperWpsPortable/local-office-tasks/task-' + id);
    await mkdir(folder, { recursive: true });
    await writeFile(
      join(folder, 'task.json'),
      JSON.stringify({ schema: 1, product: 'office-helper-local-office', id, action: 'word-pdf' }),
    );
    await writeFile(
      join(folder, 'automation.json'),
      JSON.stringify({ schema: 1, id, phase: 'activating' }),
    );
    await writeFile(join(folder, 'input.docx'), 'keep synthetic copy');
    const config = join(root, 'config.json');
    await writeFile(config, JSON.stringify({ siteDirectory: root, httpPort: 0 }));
    const env = { ...process.env, LOCALAPPDATA: local };
    child = spawn(process.execPath, [resolve('portable/server.mjs'), config], {
      env,
      windowsHide: true,
      stdio: ['pipe', 'pipe', 'pipe'],
    });
    const closed = once(child, 'close');
    let stdout = '';
    let stderr = '';
    child.stderr.setEncoding('utf8').on('data', (chunk) => {
      stderr += chunk;
    });
    await new Promise((ok, fail) => {
      child.once('error', fail);
      child.once('exit', (code) => fail(new Error('server exited before ready: ' + code + stderr)));
      child.stdout.setEncoding('utf8').on('data', (chunk) => {
        stdout += chunk;
        if (stdout.includes('\n') && JSON.parse(stdout.split('\n')[0]).ready) ok();
      });
    });
    child.stdin.end('stop\n');
    assert.deepEqual(await closed, [28, null]);
    assert.equal(stderr, '');
    assert.deepEqual(JSON.parse(stdout.trim().split('\n').at(-1)), {
      stopped: true,
      pendingCount: 1,
      recoveredCount: 0,
    });
    await assert.rejects(
      run(process.execPath, [resolve('portable/server.mjs'), '--recover-only'], {
        env,
        windowsHide: true,
      }),
      (error) => {
        assert.equal(error.code, 28);
        assert.deepEqual(JSON.parse(error.stdout), {
          recovered: true,
          pendingCount: 1,
          recoveredCount: 0,
        });
        return true;
      },
    );
    assert.equal(await readFile(join(folder, 'input.docx'), 'utf8'), 'keep synthetic copy');
  },
);
