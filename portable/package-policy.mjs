// Build-time helpers only; deliberately excluded from the distributed app/.
import { createHash } from 'node:crypto';
import { lstat, mkdir, readFile, readdir, writeFile } from 'node:fs/promises';
import { dirname, join, resolve } from 'node:path';
import { isPortableSitePath, requiredPortableSiteFiles } from './site-policy.mjs';

export function portablePackagePaths(output, version) {
  if (
    typeof version !== 'string' ||
    !/^(?:0|[1-9]\d*)\.(?:0|[1-9]\d*)\.(?:0|[1-9]\d*)$/.test(version) ||
    version.split('.').some((part) => Number(part) > 65535)
  ) {
    throw new Error('Portable release version must be three integers between 0 and 65535.');
  }
  const name = `OfficeHelper-${version}-win-x64`;
  const destination = join(resolve(output), name);
  return {
    name,
    destination,
    archive: destination + '.zip',
    checksum: destination + '.zip.sha256',
  };
}

export async function assertPortableOutputsAbsent(paths, { includeDirectory = true } = {}) {
  const outputs = includeDirectory
    ? [paths.destination, paths.archive, paths.checksum]
    : [paths.archive, paths.checksum];
  for (const path of outputs) {
    try {
      await lstat(path);
    } catch (error) {
      if (error.code === 'ENOENT') continue;
      throw error;
    }
    throw new Error(
      `Portable output already exists; preserve it and choose a new version: ${path}`,
    );
  }
}

export function assertSafePortableContent(bytes, label) {
  for (const encoding of ['utf8', 'utf16le']) {
    const text = Buffer.from(bytes).toString(encoding);
    if (
      /native-check\.html|__native-report|x-helper-test|OFFICE_HELPER_NATIVE_TEST|native-token|sourceMappingURL\s*=/i.test(
        text,
      ) ||
      /-----BEGIN (?:[A-Z0-9]+ )*PRIVATE KEY-----/i.test(text) ||
      /(?:^|[^a-f0-9])[a-f0-9]{48}(?![a-f0-9])/i.test(text) ||
      /[?&]token\s*=/i.test(text)
    ) {
      // Never echo the matched data: a diagnostic token or private key may be present.
      throw new Error(
        `Diagnostics, credentials or source maps are forbidden in portable file: ${label}`,
      );
    }
  }
}

const digest = (bytes) => createHash('sha256').update(bytes).digest('hex');

export async function inspectPortableSite(root) {
  const files = [];
  const allowedDirectories = new Set([
    '',
    'assets',
    'assets/readers',
    'wps',
    'wps/writer',
    'wps/sheet',
  ]);
  async function visit(relative) {
    const path = join(root, relative);
    const info = await lstat(path);
    if (info.isSymbolicLink())
      throw new Error(`Portable site cannot contain links: ${relative || '.'}`);
    if (info.isDirectory()) {
      if (!allowedDirectories.has(relative))
        throw new Error(`Unexpected portable site directory: ${relative}`);
      const children = await readdir(path);
      for (const child of children.sort()) await visit(relative ? `${relative}/${child}` : child);
      return;
    }
    if (!info.isFile() || !isPortableSitePath(relative))
      throw new Error(`Unexpected portable site file: ${relative}`);
    const bytes = await readFile(path);
    assertSafePortableContent(bytes, relative);
    files.push({ path: relative, sha256: digest(bytes) });
  }
  await visit('');
  for (const path of requiredPortableSiteFiles) {
    if (!files.some((file) => file.path === path))
      throw new Error(`Missing portable site entry: ${path}`);
  }
  if (!files.some((file) => /^assets\/.+\.js$/.test(file.path)))
    throw new Error('The portable site has no compiled JavaScript bundle.');
  return files;
}

export async function copyInspectedPortableSite(source, destination, files) {
  for (const file of files) {
    const sourcePath = join(source, file.path);
    const info = await lstat(sourcePath);
    if (!info.isFile() || info.isSymbolicLink())
      throw new Error(`Portable site changed after preflight: ${file.path}`);
    const bytes = await readFile(sourcePath);
    if (digest(bytes) !== file.sha256)
      throw new Error(`Portable site changed after preflight: ${file.path}`);
    const target = join(destination, file.path);
    await mkdir(dirname(target), { recursive: true });
    await writeFile(target, bytes, { flag: 'wx' });
  }
}
