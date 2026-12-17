import { createHash, randomUUID } from 'node:crypto';
import { mkdir, writeFile } from 'node:fs/promises';
import { resolve } from 'node:path';

const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');
const sri = (bytes) => `sha384-${createHash('sha384').update(bytes).digest('base64')}`;

/** Separate from the business snapshot; this probe only changes its own DOM. */
export async function buildAcceptanceIntegrityProbe({ buildId, manifestSha256, outDir }) {
  if (!/^[a-f0-9]{64}$/.test(buildId) || !/^[a-f0-9]{64}$/.test(manifestSha256))
    throw new Error('Full lowercase SHA-256 identities are required.');
  const directory = resolve(outDir);
  await mkdir(directory); // create-new: never overwrite a prior probe
  const runId = randomUUID();
  const targetModule = Buffer.from(
    `const marker = document.getElementById('module-marker');\nmarker.textContent = ${JSON.stringify(`目标模块已执行 · ${runId}`)};\nmarker.dataset.executed = ${JSON.stringify(runId)};\n`,
  );
  const targetCss = Buffer.from(`#css-marker { --acceptance-sri-marker: probe-${runId}; }\n`);
  const goodModuleSri = sri(targetModule);
  const goodCssSri = sri(targetCss);
  // A single valid sha384 digest of the correct length, guaranteed different.
  const badSri = `sha384-${Buffer.alloc(48).toString('base64')}`;
  if (badSri === goodModuleSri || badSri === goodCssSri) throw new Error('Bad control collided.');
  const observer = `(() => {
  const events = { module: 'pending', css: 'pending' };
  const documentId = Date.now().toString(36) + '-' + Math.random().toString(36).slice(2);
  function render() {
    if (!document.getElementById('document-id')) return;
    document.getElementById('document-id').textContent = documentId;
    document.getElementById('page-path').textContent = location.pathname + location.search;
    document.getElementById('observer-ready').textContent = 'ready';
    document.getElementById('document-state').textContent = document.readyState;
    document.getElementById('module-event').textContent = events.module;
    document.getElementById('css-event').textContent = events.css;
    document.getElementById('css-value').textContent = getComputedStyle(document.getElementById('css-marker')).getPropertyValue('--acceptance-sri-marker').trim() || '(empty)';
    const params = new URLSearchParams(location.search);
    const host = params.get('host');
    const kind = params.get('kind');
    if (params.getAll('host').length !== 1 || params.getAll('kind').length > 1 || !['mock', 'wps', 'office'].includes(host) || (host === 'wps' && !['text', 'sheet'].includes(kind))) return;
    const next = new URLSearchParams({ host });
    if (host === 'wps') next.set('kind', kind);
    document.getElementById('negative-link').href = './negative.html?' + next.toString() + '&round=2';
    document.getElementById('positive-link').href = './positive.html?' + next.toString() + '&round=3';
    document.getElementById('snapshot-link').href = '/acceptance-snapshots/${buildId}/index.html?' + next.toString();
  }
  for (const type of ['load', 'error']) document.addEventListener(type, (event) => {
    if (event.target?.id === 'target-module') events.module = type;
    if (event.target?.id === 'target-css') events.css = type;
    render();
  }, true);
  document.addEventListener('DOMContentLoaded', render);
  document.addEventListener('readystatechange', render);
  window.addEventListener('load', render);
})();`;
  const html = (moduleSri, cssSri) => `<!doctype html>
<html lang="zh-CN"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>非业务资源完整性探针</title>
<style>body{font:14px/1.6 system-ui,sans-serif;padding:14px;color:#183d31}code,output{overflow-wrap:anywhere}dt{font-weight:600;margin-top:8px}dd{margin-left:0}a{display:block;margin:14px 0}h1{font-size:20px}</style>
<script>${observer}</script>
<link id="target-css" rel="stylesheet" href="./target.css" integrity="${cssSri}" crossorigin="anonymous">
</head><body>
<h1>非业务资源完整性探针</h1>
<p>此页只更新自身标记，不调用宿主接口。按正例→反例→正例观察。</p>
<p>构建：<code>${buildId}</code></p><p>运行：<code>${runId}</code></p>
<dl>
<dt>页面</dt><dd><output id="page-path"></output></dd>
<dt>文档标识</dt><dd><output id="document-id"></output></dd>
<dt>观察器</dt><dd><output id="observer-ready">pending</output></dd>
<dt>文档状态</dt><dd><output id="document-state">pending</output></dd>
<dt>目标模块事件</dt><dd><output id="module-event">pending</output></dd>
<dt>目标模块标记</dt><dd id="module-marker">目标模块尚未执行</dd>
<dt>目标样式事件</dt><dd><output id="css-event">pending</output></dd>
<dt id="css-marker">目标样式值</dt><dd><output id="css-value">pending</output></dd>
</dl>
<a id="negative-link">前往反例（摘要不匹配）</a>
<a id="positive-link">再次打开正例（新文档）</a>
<a id="snapshot-link">打开固定验收版本</a>
<script id="target-module" type="module" src="./target.js" integrity="${moduleSri}" crossorigin="anonymous"></script>
</body></html>
`;
  const files = new Map([
    ['target.js', targetModule],
    ['target.css', targetCss],
    ['positive.html', Buffer.from(html(goodModuleSri, goodCssSri))],
    ['negative.html', Buffer.from(html(badSri, badSri))],
  ]);
  const manifest = {
    schema: 1,
    kind: 'non-business-native-sri-probe',
    buildId,
    snapshotManifestSha256: manifestSha256,
    runId,
    identities: { goodModuleSri, goodCssSri, badSri },
    requiredSequence: ['positive', 'negative', 'positive'],
    sameResourceUrls: ['./target.js', './target.css'],
    expectations: {
      positive: {
        moduleEvent: 'load',
        moduleMarker: runId,
        cssEvent: 'load',
        cssValue: `probe-${runId}`,
      },
      negative: {
        moduleEvent: 'error',
        moduleMarker: 'absent',
        cssEvent: 'error',
        cssValue: '(empty)',
      },
      everyPage: { observer: 'ready', documentState: 'complete', freshDocument: true },
    },
    nativePass: false,
    entries: [...files].map(([path, bytes]) => ({
      path,
      bytes: bytes.length,
      sha256: sha256(bytes),
    })),
  };
  for (const [path, bytes] of files)
    await writeFile(resolve(directory, path), bytes, { flag: 'wx' });
  const manifestBytes = Buffer.from(JSON.stringify(manifest, null, 2) + '\n');
  await writeFile(resolve(directory, 'probe-manifest.json'), manifestBytes, { flag: 'wx' });
  return { directory, runId, manifestSha256: sha256(manifestBytes), ...manifest };
}
