import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFile } from 'node:child_process';
import { mkdtemp, mkdir, readFile, rm, symlink, writeFile, lstat } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve, sep } from 'node:path';
import { promisify } from 'node:util';
import JSZip from 'jszip';

const run = promisify(execFile);
const windowsOnly = { skip: process.platform !== 'win32' };
const builder = await readFile(
  new URL('../../scripts/build-portable.mjs', import.meta.url),
  'utf8',
);
// Exercise the exact embedded ZIP writer without running any package build.
const scripts = [...builder.matchAll(/const portableZipScript = String\.raw`([\s\S]*?)`;/gu)];
assert.equal(scripts.length, 1, 'The package must contain one isolated ZIP writer.');
const encodedScript = Buffer.from(scripts[0][1], 'utf16le').toString('base64');

async function fixture(t) {
  const directory = await mkdtemp(join(tmpdir(), 'office-helper-zip-中文 空格-'));
  t.after(async () => {
    const absolute = resolve(directory);
    assert.ok(absolute.startsWith(resolve(tmpdir()) + sep));
    assert.ok(absolute.includes('office-helper-zip-中文 空格-'));
    await rm(absolute, { recursive: true, force: true });
  });
  const source = join(directory, "OfficeHelper-fixture-中文 空格 '&");
  await mkdir(source);
  return { directory, source, archive: source + '.zip' };
}

async function writeZip({ directory, source, archive }) {
  return run(
    join(process.env.WINDIR, 'System32/WindowsPowerShell/v1.0/powershell.exe'),
    [
      '-NoProfile',
      '-NonInteractive',
      '-ExecutionPolicy',
      'Bypass',
      '-EncodedCommand',
      encodedScript,
    ],
    {
      env: {
        ...process.env,
        OFFICE_HELPER_ZIP_ROOT: directory,
        OFFICE_HELPER_ZIP_SOURCE: source,
        OFFICE_HELPER_ZIP_DESTINATION: archive,
      },
      maxBuffer: 1024 * 1024,
    },
  );
}

function centralNames(bytes) {
  let end = bytes.length - 22;
  while (end >= 0 && bytes.readUInt32LE(end) !== 0x06054b50) end--;
  assert.ok(end >= 0, 'ZIP has an end record');
  let at = bytes.readUInt32LE(end + 16);
  const names = [];
  for (let i = 0; i < bytes.readUInt16LE(end + 10); i++) {
    assert.equal(bytes.readUInt32LE(at), 0x02014b50);
    const nameLength = bytes.readUInt16LE(at + 28);
    names.push(bytes.subarray(at + 46, at + 46 + nameLength).toString('utf8'));
    at += 46 + nameLength + bytes.readUInt16LE(at + 30) + bytes.readUInt16LE(at + 32);
  }
  return names;
}

test(
  'Windows ZIP writer preserves Unicode/binary content with standard slash nodes and CRC',
  windowsOnly,
  async (t) => {
    const f = await fixture(t);
    await mkdir(join(f.source, 'nested'));
    await mkdir(join(f.source, '空目录'));
    const binary = Buffer.from(Array.from({ length: 4096 }, (_, i) => i % 256));
    await writeFile(join(f.source, 'nested', 'payload.bin'), binary);
    await writeFile(join(f.source, '说明.txt'), '原样保留：中文、空格、单引号和 &。\r\n');
    await writeZip(f);
    const bytes = await readFile(f.archive);
    const prefix = f.source.slice(f.directory.length + 1) + '/';
    const names = centralNames(bytes);
    assert.deepEqual(
      names.sort(),
      [prefix + 'nested/payload.bin', prefix + '空目录/', prefix + '说明.txt'].sort(),
    );
    assert.ok(names.every((name) => !name.includes('\\') && name.startsWith(prefix)));
    assert.equal(new Set(names).size, names.length);
    const zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
    assert.deepEqual(await zip.file(prefix + 'nested/payload.bin').async('nodebuffer'), binary);
    assert.equal(
      await zip.file(prefix + '说明.txt').async('string'),
      '原样保留：中文、空格、单引号和 &。\r\n',
    );
    assert.equal(zip.files[prefix + '空目录/'].dir, true);
    assert.deepEqual(await readFile(join(f.source, 'nested', 'payload.bin')), binary);
  },
);

test(
  'Windows ZIP writer refuses an existing destination without replacing its bytes',
  windowsOnly,
  async (t) => {
    const f = await fixture(t);
    await writeFile(join(f.source, 'input.txt'), 'new content');
    await writeFile(f.archive, 'preserve-existing-zip');
    await assert.rejects(writeZip(f));
    assert.equal(await readFile(f.archive, 'utf8'), 'preserve-existing-zip');
    assert.equal(await readFile(join(f.source, 'input.txt'), 'utf8'), 'new content');
  },
);

test(
  'Windows ZIP writer rejects output outside its root before creating a file',
  windowsOnly,
  async (t) => {
    const f = await fixture(t);
    await mkdir(join(f.directory, 'outside'));
    const archive = join(f.directory, 'outside', 'rejected.zip');
    await assert.rejects(writeZip({ ...f, archive }));
    await assert.rejects(lstat(archive), { code: 'ENOENT' });
  },
);

test('Windows ZIP writer rejects junctions before creating the archive', windowsOnly, async (t) => {
  const f = await fixture(t);
  const target = join(f.directory, 'outside');
  await mkdir(target);
  await writeFile(join(target, 'keep.txt'), 'outside sentinel');
  await symlink(target, join(f.source, 'linked'), 'junction');
  await assert.rejects(writeZip(f));
  await assert.rejects(lstat(f.archive), { code: 'ENOENT' });
  assert.equal(await readFile(join(target, 'keep.txt'), 'utf8'), 'outside sentinel');
});
