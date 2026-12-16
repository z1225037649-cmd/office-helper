import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

// WPS retains the original pane (and its current production page) after it is
// hidden. Only the explicitly started acceptance server offers a second pane.
function installSheetAcceptanceButton() {
  var pane;
  var attempted = false;
  window.OnOpenSheetAcceptance = function () {
    try {
      if (pane) {
        pane.Visible = true;
        return true;
      }
      if (attempted) {
        window.alert('已尝试打开验收窗格，请先检查 WPS 中已有的窗格。');
        return false;
      }
      var api = window.wps;
      var app = window.Application || (api && api.Application) || api;
      var owner = app && typeof app.CreateTaskPane === 'function' ? app : api;
      if (!app || !owner || typeof owner.CreateTaskPane !== 'function' || !app.ActiveWorkbook) {
        window.alert('请在支持加载项的 WPS 表格中打开工作簿。');
        return false;
      }
      // Avoid duplicate panes on a double click, re-entry, or an ambiguous
      // native result. Never navigate or close the normal helper's pane.
      attempted = true;
      var handle = owner.CreateTaskPane(window.location.origin + '/?host=wps&kind=sheet');
      if (typeof handle === 'number' || typeof handle === 'string') {
        var lookup = typeof owner.GetTaskPane === 'function' ? owner : api;
        handle = lookup && typeof lookup.GetTaskPane === 'function' && lookup.GetTaskPane(handle);
      }
      if (!handle || typeof handle !== 'object') {
        window.alert('WPS 未返回可用的验收窗格，请检查是否已经打开。');
        return false;
      }
      pane = handle;
      pane.Width = 400;
      pane.Visible = true;
      return true;
    } catch (_) {
      window.alert('无法显示验收窗格，请保留当前工作并检查 WPS 加载项。');
      return false;
    }
  };
}

export function wpsAcceptanceEntryPlugin() {
  const read = (name) =>
    readFileSync(new URL(`../public/wps/sheet/${name}`, import.meta.url), 'utf8');
  const ribbon = read('ribbon.xml');
  const group = '</group>';
  if (ribbon.split(group).length !== 2 || !ribbon.includes('onAction="OnOpenHelper"')) {
    throw new Error('无法确认 WPS 表格的原功能区，未添加验收入口。');
  }
  const button =
    '<button id="OpenSheetAcceptance" label="独立验收窗格" onAction="OnOpenSheetAcceptance" />';
  const routes = new Map([
    ['/wps/sheet/ribbon.xml', ['application/xml', ribbon.replace(group, button + group)]],
    [
      '/wps/sheet/main.js',
      [
        'application/javascript',
        `${read('main.js')}\n;(${installSheetAcceptanceButton.toString()})();\n`,
      ],
    ],
  ]);
  return {
    name: 'wps-sheet-acceptance-entry',
    apply: 'serve',
    enforce: 'pre',
    configureServer(server) {
      server.middlewares.use((request, response, next) => {
        const route = routes.get(request.url?.split('?', 1)[0]);
        if (!route) return next();
        response.setHeader('Cache-Control', 'no-store');
        if (request.method !== 'GET' && request.method !== 'HEAD') {
          response.setHeader('Allow', 'GET, HEAD');
          response.statusCode = 405;
          response.end();
          return;
        }
        const [type, body] = route;
        response.setHeader('Content-Type', `${type}; charset=utf-8`);
        response.setHeader('Content-Length', Buffer.byteLength(body));
        response.end(request.method === 'HEAD' ? undefined : body);
      });
    },
  };
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  if (process.argv.length !== 2) throw new Error('用法：node scripts/wps-acceptance-entry.mjs');
  const { createServer } = await import('vite');
  const server = await createServer({
    root: fileURLToPath(new URL('../', import.meta.url)),
    mode: 'development',
    server: { host: '127.0.0.1', port: 5173, strictPort: true },
    plugins: [wpsAcceptanceEntryPlugin()],
  });
  try {
    await server.listen();
    console.log('WPS 表格验收入口已就绪，请在“小帮手”中选择“独立验收窗格”。');
  } catch (error) {
    await server.close();
    throw error;
  }
}
