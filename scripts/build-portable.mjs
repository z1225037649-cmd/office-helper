import { mkdir, readFile, writeFile, copyFile } from 'node:fs/promises';
import { resolve, join, dirname } from 'node:path';
import { promisify } from 'node:util';
import { execFile } from 'node:child_process';
import { createHash } from 'node:crypto';
import {
  assertPortableOutputsAbsent,
  assertSafePortableContent,
  copyInspectedPortableSite,
  inspectPortableSite,
  portablePackagePaths,
} from '../portable/package-policy.mjs';

const run = promisify(execFile);
if (process.platform !== 'win32' || process.arch !== 'x64')
  throw new Error('Build the Windows x64 portable package on Windows x64.');
const pkg = JSON.parse(await readFile('package.json', 'utf8'));
const output = resolve('output/portable');
const paths = portablePackagePaths(output, pkg.version);
const { name, destination, archive } = paths;
// Check before writing anything. Never remove or replace an earlier deliverable.
await assertPortableOutputsAbsent(paths);
const siteFiles = await inspectPortableSite('dist');
for (const file of [
  'server.mjs',
  'local-office.mjs',
  'local-office.ps1',
  'site-policy.mjs',
  'controller.ps1',
  'Launcher.cs',
  'launcher.manifest',
  'Launcher.exe.config',
  '使用说明.txt',
]) {
  assertSafePortableContent(await readFile(join('portable', file)), `portable/${file}`);
}
await mkdir(output, { recursive: true });
await mkdir(destination);
for (const part of ['app', 'runtime', 'site', 'licenses'])
  await mkdir(join(destination, part), { recursive: true });
await copyInspectedPortableSite('dist', join(destination, 'site'), siteFiles);
for (const file of [
  'server.mjs',
  'local-office.mjs',
  'local-office.ps1',
  'site-policy.mjs',
  'controller.ps1',
]) {
  const bytes = await readFile(join('portable', file));
  assertSafePortableContent(bytes, `app/${file}`);
  await writeFile(join(destination, 'app', file), bytes, { flag: 'wx' });
}
await copyFile(process.execPath, join(destination, 'runtime/node.exe'));
const nodeLicense = join(dirname(process.execPath), 'LICENSE');
try {
  await copyFile(nodeLicense, join(destination, 'licenses/Node-LICENSE.txt'));
} catch (error) {
  if (error.code !== 'ENOENT') throw error;
  const license = await fetch(
    `https://raw.githubusercontent.com/nodejs/node/${process.version}/LICENSE`,
  );
  if (!license.ok) throw new Error('Cannot obtain matching Node.js license: ' + license.status);
  await writeFile(join(destination, 'licenses/Node-LICENSE.txt'), await license.text());
}
for (const dependency of ['react', 'react-dom', 'scheduler', 'lucide-react']) {
  await copyFile(
    join('node_modules', dependency, 'LICENSE'),
    join(destination, 'licenses', dependency + '-LICENSE.txt'),
  );
}

const readerLicenses = [];
for (const source of [
  '@e965/xlsx/LICENSE',
  'jszip/LICENSE.markdown',
  'pdf-lib/LICENSE.md',
  'pdfjs-dist/LICENSE',
  'pdfjs-dist/cmaps/LICENSE',
  'pdfjs-dist/standard_fonts/LICENSE_FOXIT',
  'pdfjs-dist/standard_fonts/LICENSE_LIBERATION',
  'pdfjs-dist/wasm/LICENSE_JBIG2',
  'pdfjs-dist/wasm/LICENSE_OPENJPEG',
  'pdfjs-dist/wasm/LICENSE_QCMS',
  'pdfjs-dist/wasm/LICENSE_PDFJS_JBIG2',
  'pdfjs-dist/wasm/LICENSE_PDFJS_OPENJPEG',
  'pdfjs-dist/wasm/LICENSE_PDFJS_QCMS',
  'tesseract.js/LICENSE.md',
  'tesseract.js-core/LICENSE',
]) {
  readerLicenses.push(`\n${source}\n${await readFile(join('node_modules', source), 'utf8')}\n`);
}
const mitLicense = [
  'MIT License',
  '',
  'Copyright (c) Balearica and contributors.',
  '',
  'Permission is hereby granted, free of charge, to any person obtaining a copy',
  'of this software and associated documentation files (the \"Software\"), to deal',
  'in the Software without restriction, including without limitation the rights',
  'to use, copy, modify, merge, publish, distribute, sublicense, and/or sell',
  'copies of the Software, and to permit persons to whom the Software is',
  'furnished to do so, subject to the following conditions:',
  '',
  'The above copyright notice and this permission notice shall be included in all',
  'copies or substantial portions of the Software.',
  '',
  'THE SOFTWARE IS PROVIDED \"AS IS\", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR',
  'IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,',
  'FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE',
  'AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER',
  'LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,',
  'OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE',
  'SOFTWARE.',
].join('\n');
for (const dependency of ['@tesseract.js-data/chi_sim', '@tesseract.js-data/eng']) {
  const metadata = JSON.parse(
    await readFile(join('node_modules', dependency, 'package.json'), 'utf8'),
  );
  if (metadata.license !== 'MIT')
    throw new Error(`Unsupported license for ${metadata.name}: ${metadata.license}`);
  readerLicenses.push(`\n${metadata.name} ${metadata.version}\n${mitLicense}\n`);
}
for (const [component, hostName] of [
  ['writer', 'OfficeHelperPortableWriter'],
  ['sheet', 'OfficeHelperPortableSheet'],
]) {
  const sourceName = hostName.replace('Portable', '');
  const folder = join(destination, 'site/wps', component);
  const ribbon = await readFile(join(folder, 'ribbon.xml'), 'utf8');
  await writeFile(
    join(folder, 'ribbon.xml'),
    ribbon.replaceAll(sourceName, hostName).replace('label="小帮手"', 'label="小帮手（便携版）"'),
  );
  await writeFile(
    join(folder, 'manifest.xml'),
    `<?xml version="1.0" encoding="UTF-8"?><JsPlugin><ApiVersion>1.0.0</ApiVersion><Name>${hostName}</Name><Description>办公小帮手便携版</Description></JsPlugin>`,
  );
}
const compiler = join(process.env.WINDIR, 'Microsoft.NET/Framework64/v4.0.30319/csc.exe');
const iconImage = await readFile(join(destination, 'site/assets/icon-64.png'));
const iconHeader = Buffer.alloc(22);
iconHeader.writeUInt16LE(1, 2);
iconHeader.writeUInt16LE(1, 4);
iconHeader[6] = 64;
iconHeader[7] = 64;
iconHeader.writeUInt16LE(1, 10);
iconHeader.writeUInt16LE(32, 12);
iconHeader.writeUInt32LE(iconImage.length, 14);
iconHeader.writeUInt32LE(22, 18);
const iconPath = join(destination, 'app/helper.ico');
await writeFile(iconPath, Buffer.concat([iconHeader, iconImage]));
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
  '/win32icon:' + iconPath,
  '/out:' + join(destination, 'Launcher.exe'),
  resolve('portable/Launcher.cs'),
]);
await copyFile('portable/Launcher.exe.config', join(destination, 'Launcher.exe.config'));
await copyFile('portable/使用说明.txt', join(destination, '使用说明.txt'));
const quickStartImage = join('docs', 'office-helper-quick-start.png');
await writeFile(join(destination, '快速上手.png'), await readFile(quickStartImage), { flag: 'wx' });
await writeFile(
  join(destination, 'build-info.json'),
  JSON.stringify(
    {
      version: pkg.version,
      node: process.version,
      platform: 'win32-x64',
      builtAt: new Date().toISOString(),
      siteFiles: await inspectPortableSite(join(destination, 'site')),
    },
    null,
    2,
  ),
);
const notices = [
  `Runtime: Node.js ${process.version}`,
  'UI bundles: React, React DOM, scheduler, lucide-react.',
  'File tools: SheetJS, JSZip, pdf-lib, PDF.js, Tesseract.js and Tesseract.js Core.',
  'Tesseract Chinese (Simplified) and English language data packages declare MIT licenses; their notices and license terms are included below.',
  'See accompanying license files. The portable server and launcher do not require npm.',
];
// Include the browser document libraries and the helpers bundled by JSZip.
for (const [dependency, filename] of [
  ['@e965/xlsx', 'LICENSE'],
  ['jszip', 'LICENSE.markdown'],
  ['pako', 'LICENSE'],
  ['lie', 'license.md'],
  ['immediate', 'LICENSE.txt'],
  ['setimmediate', 'LICENSE.txt'],
]) {
  const folder = join('node_modules', dependency);
  const { version } = JSON.parse(await readFile(join(folder, 'package.json'), 'utf8'));
  const license = await readFile(join(folder, filename), 'utf8');
  if (!license.trim()) throw new Error(`Empty license for ${dependency}`);
  notices.push('', `${dependency} ${version}`, license);
}
notices.push(...readerLicenses);
await writeFile(join(destination, 'licenses/THIRD-PARTY.txt'), notices.join('\n') + '\n');
const powershell = join(process.env.WINDIR, 'System32/WindowsPowerShell/v1.0/powershell.exe');
// Windows PowerShell 5.1's CreateFromDirectory can emit backslash ZIP names.
// Name each entry explicitly, and let CreateNew reject even a late output race.
const portableZipScript = String.raw`
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$separator = [IO.Path]::DirectorySeparatorChar
$root = [IO.Path]::GetFullPath($env:OFFICE_HELPER_ZIP_ROOT).TrimEnd($separator)
$source = [IO.Path]::GetFullPath($env:OFFICE_HELPER_ZIP_SOURCE).TrimEnd($separator)
$destination = [IO.Path]::GetFullPath($env:OFFICE_HELPER_ZIP_DESTINATION)
if ([IO.Path]::GetDirectoryName($source) -ne $root -or [IO.Path]::GetDirectoryName($destination) -ne $root) {
  throw 'ZIP source and destination must be direct children of the portable output root.'
}
$prefix = [IO.Path]::GetFileName($source)
$entries = New-Object 'Collections.Generic.List[object]'
function Add-Directory([string]$path, [string]$relative) {
  $directory = Get-Item -LiteralPath $path -Force
  if (-not $directory.PSIsContainer -or ($directory.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
    throw 'ZIP input must not contain links or non-directory parents.'
  }
  $children = @(Get-ChildItem -LiteralPath $path -Force)
  if ($children.Count -eq 0) {
    $name = if ($relative) { $prefix + '/' + $relative + '/' } else { $prefix + '/' }
    $entries.Add([PSCustomObject]@{ Name = $name; Path = $path; IsDirectory = $true })
  }
  foreach ($child in $children) {
    if ($child.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw 'ZIP input must not contain links.' }
    $name = if ($relative) { $relative + '/' + $child.Name } else { $child.Name }
    if ($child.PSIsContainer) { Add-Directory $child.FullName $name }
    elseif ($child -is [IO.FileInfo]) {
      $entries.Add([PSCustomObject]@{ Name = $prefix + '/' + $name; Path = $child.FullName; IsDirectory = $false })
    } else { throw 'ZIP input must contain only ordinary files and directories.' }
  }
}
Add-Directory $source ''
$stream = $null
$zip = $null
try {
  $stream = [IO.File]::Open($destination, [IO.FileMode]::CreateNew, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
  $zip = [IO.Compression.ZipArchive]::new($stream, [IO.Compression.ZipArchiveMode]::Create, $true, [Text.Encoding]::UTF8)
  foreach ($entry in ($entries | Sort-Object Name)) {
    if ($entry.IsDirectory) { $null = $zip.CreateEntry($entry.Name) }
    else { $null = [IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, $entry.Path, $entry.Name, [IO.Compression.CompressionLevel]::Optimal) }
  }
} finally {
  try { if ($zip) { $zip.Dispose() } }
  finally { if ($stream) { $stream.Dispose() } }
}
`;
await assertPortableOutputsAbsent(paths, { includeDirectory: false });
// Paths use a child-only environment, never PowerShell source interpolation.
await run(
  powershell,
  [
    '-NoProfile',
    '-NonInteractive',
    '-EncodedCommand',
    Buffer.from(portableZipScript, 'utf16le').toString('base64'),
  ],
  {
    maxBuffer: 1024 * 1024,
    env: {
      ...process.env,
      OFFICE_HELPER_ZIP_ROOT: output,
      OFFICE_HELPER_ZIP_SOURCE: destination,
      OFFICE_HELPER_ZIP_DESTINATION: archive,
    },
  },
);
const hash = createHash('sha256')
  .update(await readFile(archive))
  .digest('hex');
await writeFile(paths.checksum, hash + '  ' + name + '.zip\n', { flag: 'wx' });
console.log(JSON.stringify({ folder: destination, zip: archive, sha256: hash }, null, 2));
