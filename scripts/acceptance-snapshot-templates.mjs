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

export function renderIndexHtml({ buildId, script, styles }) {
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
    <div id="root"></div>
    <script type="module" src="./${script.path}" integrity="${script.integrity}" crossorigin="anonymous"></script>
  </body>
</html>
`;
}
