/** These templates are source inputs to the build ID; no root UI files are changed. */
export function buildEntrySource(buildId) {
  return `import '/src/main.tsx';
if (!import.meta.env.PROD || import.meta.env.DEV) {
  throw new Error('Acceptance snapshots require production mode.');
}
const info = document.createElement('details');
info.id = 'acceptance-build-information';
info.dataset.acceptanceBuildId = ${JSON.stringify(buildId)};
info.dataset.acceptanceMode = 'production';
info.style.cssText = 'box-sizing:border-box;padding:4px 12px;font:11px/1.5 system-ui,sans-serif;color:#405449;background:#f0f5f1;border-bottom:1px solid #d7e3d9;';
const summary = document.createElement('summary');
summary.textContent = '验收构建 · production · ' + ${JSON.stringify(buildId.slice(0, 12))};
summary.style.cursor = 'pointer';
const label = document.createElement('p');
label.textContent = '完整构建 ID（来源清单 SHA-256）';
label.style.margin = '6px 0 2px';
const code = document.createElement('code');
code.textContent = ${JSON.stringify(buildId)};
code.style.cssText = 'display:block;overflow-wrap:anywhere;user-select:text;';
const mode = document.createElement('p');
mode.textContent = 'production；独立验收快照。此路径按发布约定不覆盖。';
mode.style.margin = '4px 0';
info.append(summary, label, code, mode);
document.body.insertBefore(info, document.getElementById('root'));
`;
}

// Only already-built snapshots from the old template had an empty root. Match the
// exact source digest (LF or CRLF) when verifying, never infer it from the HTML.
const emptyRootTemplates = new Set([
  'bdbeae2d7c082821d28bca68d3b320ad4d4898df651fb3b924fb8658cd0dcdfc',
  '697323c15e49142291a11b7355f0c254cd927423cc808a54a3cbcb49838b760a',
]);

export function renderIndexHtml({ buildId, script, styles, templateSha256 }) {
  const loading = emptyRootTemplates.has(templateSha256)
    ? ''
    : `
      <div role="status" style="padding: 20px; font: 15px/1.6 system-ui; color: #254f43">
        <strong>正在打开小帮手…</strong>
        <p>如果一直停在这里，请确认小帮手服务正在运行，再重新加载窗格。</p>
      </div>
    `;
  const links = styles
    .map(
      ({ path, integrity }) =>
        `    <link rel="stylesheet" href="./${path}" integrity="${integrity}" crossorigin="anonymous" />`,
    )
    .join('\n');
  return `<!doctype html>
<html lang="zh-CN">
  <head>
    <meta charset="UTF-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1.0" />
    <meta name="acceptance-build-id" content="${buildId}" />
    <meta name="acceptance-build-mode" content="production" />
    <title>小帮手 · 验收生产快照</title>
${links ? links + '\n' : ''}  </head>
  <body>
    <div id="root">${loading}</div>
    <script type="module" src="./${script.path}" integrity="${script.integrity}" crossorigin="anonymous"></script>
  </body>
</html>
`;
}
