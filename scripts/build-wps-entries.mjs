import { mkdir, copyFile, readFile, writeFile } from 'node:fs/promises';

const wrapper = await readFile('public/wps/index.html', 'utf8');
const runtime = 'src="./main.js"';
if (wrapper.split(runtime).length !== 2)
  throw new Error('Expected exactly one WPS runtime script in public/wps/index.html');

for (const [host, name] of [
  ['writer', 'OfficeHelperWriter'],
  ['sheet', 'OfficeHelperSheet'],
]) {
  const destination = `public/wps/${host}`;
  await mkdir(destination, { recursive: true });
  // The server rewrite leaves the browser at /wps/{host} with or without a trailing slash.
  await writeFile(
    `${destination}/index.html`,
    wrapper.replace(runtime, `src="/wps/${host}/main.js"`),
  );
  for (const file of ['main.js', 'ribbon.xml'])
    await copyFile(`public/wps/${file}`, `${destination}/${file}`);
  await writeFile(
    `${destination}/manifest.xml`,
    `<?xml version="1.0" encoding="UTF-8"?><JsPlugin><ApiVersion>1.0.0</ApiVersion><Name>${name}</Name><Description>办公小帮手</Description></JsPlugin>`,
  );
}
