import { afterAll, describe, expect, it } from 'vitest';
import { execFile } from 'node:child_process';
import { mkdtemp, mkdir, readFile, readdir, rm, unlink, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { basename, dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { promisify } from 'node:util';
import JSZip from 'jszip';

const execute = promisify(execFile);
const script = fileURLToPath(new URL('../../scripts/prepare-native-check.mjs', import.meta.url));
const temporary = [];
const token = 'a'.repeat(48);
const uuid = /^[a-f0-9]{8}-[a-f0-9]{4}-4[a-f0-9]{3}-[89ab][a-f0-9]{3}-[a-f0-9]{12}$/;

async function setup() {
  const root = await mkdtemp(join(tmpdir(), 'office-helper-native-run-'));
  temporary.push(root);
  await mkdir(join(root, '.local'));
  await mkdir(join(root, 'manifests/office'), { recursive: true });
  await mkdir(join(root, 'output/native/word-format'), { recursive: true });
  const originalManifest = await readFile('manifests/office/manifest.xml', 'utf8');
  await writeFile(join(root, 'manifests/office/manifest.xml'), originalManifest);
  const existing = new Map([
    ['.local/native-token', token],
    ['.local/office-word-format-check.xml', 'old-word-manifest'],
    ['.local/word-format-check-url.txt', 'old-word-url'],
    ['.local/office-native-check.xml', 'old-common-manifest'],
    ['output/native/word-format/OfficeHelper-Native-Test.docx', 'old-word-fixture'],
    ['output/native/OfficeHelper-Native-Test.docx', 'old-common-fixture'],
  ]);
  for (const [path, contents] of existing) await writeFile(join(root, path), contents);
  return { root, existing, originalManifest };
}

function run(root, ...args) {
  return execute(process.execPath, [script, ...args], { cwd: root, timeout: 15000 });
}

async function expectExistingUnchanged(root, existing) {
  for (const [path, contents] of existing)
    expect(await readFile(join(root, path), 'utf8')).toBe(contents);
}

afterAll(async () => {
  for (const path of temporary) {
    if (
      dirname(resolve(path)).toLowerCase() !== resolve(tmpdir()).toLowerCase() ||
      !basename(path).startsWith('office-helper-native-run-')
    )
      throw new Error('Unsafe test cleanup');
    await rm(path, { recursive: true, force: true });
  }
});

describe('Word 原生格式专项的新目录准备（仅文件生成，不运行宿主）', () => {
  it('两次准备具有独立 UUID/run 和可用固定名样本，旧入口与旧样本不变', async () => {
    const { root, existing, originalManifest } = await setup();
    const identities = [];
    for (const name of ['fresh-one', 'fresh-two']) {
      const relative = `output/native/${name}`;
      const directory = join(root, relative);
      const result = await run(root, '--word-format', '--run-directory', relative);
      expect(result.stdout).not.toContain(token);
      expect(result.stderr).toBe('');
      expect((await readdir(directory)).sort()).toEqual([
        'OfficeHelper-Native-Test.docx',
        'office-word-format-check.xml',
        'word-format-check-url.txt',
      ]);
      const manifest = await readFile(join(directory, 'office-word-format-check.xml'), 'utf8');
      const id = manifest.match(/<Id>([^<]+)<\/Id>/)[1];
      const url = new URL(
        (await readFile(join(directory, 'word-format-check-url.txt'), 'utf8')).trim(),
      );
      const runId = url.searchParams.get('run');
      expect(id).toMatch(uuid);
      expect(originalManifest).not.toContain(`<Id>${id}</Id>`);
      expect(runId).toMatch(uuid);
      expect(url.searchParams.get('check')).toBe('paragraph-format');
      expect(url.searchParams.get('token')).toBe(token);
      expect(manifest).toContain(url.href.replaceAll('&', '&amp;'));
      identities.push({ id, runId });

      const zip = await JSZip.loadAsync(
        await readFile(join(directory, 'OfficeHelper-Native-Test.docx')),
        { checkCRC32: true },
      );
      const document = await zip.file('word/document.xml').async('string');
      expect(document.match(/<w:p>/g)).toHaveLength(3);
      for (const text of ['OFFICE_HELPER_NATIVE_TEST', '第二段：居中验收', '第三段：保持原样'])
        expect(document).toContain(text);
      const extension = Object.keys(zip.files).find((path) =>
        /^word\/webextensions\/webextension[^/]*\.xml$/.test(path),
      );
      expect(await zip.file(extension).async('string')).toContain(id);
    }
    expect(identities[0].id).not.toBe(identities[1].id);
    expect(identities[0].runId).not.toBe(identities[1].runId);
    await expectExistingUnchanged(root, existing);
  }, 15000);

  it.each(['directory', 'file'])('目标已是%s时拒绝覆盖，所有旧文件保持不变', async (kind) => {
    const { root, existing } = await setup();
    const target = join(root, 'output/native/existing');
    if (kind === 'directory') await mkdir(target);
    else await writeFile(target, 'keep-target');

    await expect(run(root, '--word-format', '--run-directory', target)).rejects.toMatchObject({
      code: 1,
    });
    if (kind === 'directory') expect(await readdir(target)).toEqual([]);
    else expect(await readFile(target, 'utf8')).toBe('keep-target');
    await expectExistingUnchanged(root, existing);
  });

  it.each([
    ['--run-directory', 'fresh'],
    ['--word-format', '--run-directory'],
    ['--word-format', '--sheet-average', '--run-directory', 'fresh'],
    ['--word-format', '--run-directory', 'fresh', '--run-directory', 'other'],
  ])('无效参数 %j 在任何写入前失败', async (...args) => {
    const { root, existing } = await setup();
    await expect(run(root, ...args)).rejects.toMatchObject({ code: 1 });
    expect((await readdir(root)).sort()).toEqual(['.local', 'manifests', 'output']);
    expect(await readdir(join(root, 'output/native'))).toEqual([
      'OfficeHelper-Native-Test.docx',
      'word-format',
    ]);
    await expectExistingUnchanged(root, existing);
  });

  it.each(['missing', 'invalid'])('现有 token %s 时不创建新目录或改写入口', async (kind) => {
    const { root, existing } = await setup();
    if (kind === 'missing') {
      await unlink(join(root, '.local/native-token'));
      existing.delete('.local/native-token');
    } else {
      await writeFile(join(root, '.local/native-token'), 'invalid');
      existing.set('.local/native-token', 'invalid');
    }
    const target = join(root, 'output/native/fresh');
    await expect(run(root, '--word-format', '--run-directory', target)).rejects.toMatchObject({
      code: 1,
    });
    await expect(readdir(target)).rejects.toMatchObject({ code: 'ENOENT' });
    await expectExistingUnchanged(root, existing);
  });

  it('省略新参数仍使用旧默认入口和路径，保留现有 token 与共用样本', async () => {
    const { root, existing, originalManifest } = await setup();
    await run(root, '--word-format');
    const manifest = await readFile(join(root, '.local/office-word-format-check.xml'), 'utf8');
    const originalId = originalManifest.match(/<Id>([^<]+)<\/Id>/)[1];
    expect(manifest).toContain(`<Id>${originalId}</Id>`);
    const url = new URL(
      (await readFile(join(root, '.local/word-format-check-url.txt'), 'utf8')).trim(),
    );
    expect(url.searchParams.get('check')).toBe('paragraph-format');
    expect(url.searchParams.has('run')).toBe(false);
    expect(await readFile(join(root, '.local/native-token'), 'utf8')).toBe(token);
    for (const path of [
      '.local/office-native-check.xml',
      'output/native/OfficeHelper-Native-Test.docx',
    ])
      expect(await readFile(join(root, path), 'utf8')).toBe(existing.get(path));
    const zip = await JSZip.loadAsync(
      await readFile(join(root, 'output/native/word-format/OfficeHelper-Native-Test.docx')),
    );
    expect(await zip.file('word/document.xml').async('string')).toContain(
      'OFFICE_HELPER_NATIVE_TEST',
    );
  });
});
