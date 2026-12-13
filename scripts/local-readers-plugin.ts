import { readFileSync, readdirSync } from 'node:fs';
import { resolve } from 'node:path';
import type { Plugin } from 'vite';

/** Workers resolve their companion files by name, both in Vite and in the portable site. */
export function localReadersPlugin(): Plugin {
  const assets = new Map<string, string>();
  function add(name: string, source: string) {
    assets.set(`/assets/readers/${name}`, resolve('node_modules', source));
  }
  add('ocr-worker.js', 'tesseract.js/dist/worker.min.js');
  add('ocr-core.js', 'tesseract.js-core/tesseract-core-lstm.wasm.js');
  for (const code of ['chi_sim', 'eng']) {
    const name = `${code}.traineddata.gz`;
    add(name, `@tesseract.js-data/${code}/4.0.0_best_int/${name}`);
  }
  add('pdf-worker.js', 'pdfjs-dist/legacy/build/pdf.worker.min.mjs');
  for (const folder of ['cmaps', 'standard_fonts', 'wasm']) {
    for (const name of readdirSync(resolve('node_modules/pdfjs-dist', folder))) {
      if (/\.(?:bcmap|pfb|ttf|wasm)$/.test(name)) add(name, `pdfjs-dist/${folder}/${name}`);
    }
  }
  return {
    name: 'office-helper-local-readers',
    configureServer(server) {
      server.middlewares.use((request, response, next) => {
        const path = request.url?.split('?')[0] ?? '';
        const source = assets.get(path);
        if (!source) return next();
        const type = path.endsWith('.js')
          ? 'text/javascript'
          : path.endsWith('.wasm')
            ? 'application/wasm'
            : 'application/octet-stream';
        response.setHeader('Content-Type', type);
        response.end(readFileSync(source));
      });
    },
    generateBundle() {
      for (const [url, source] of assets) {
        const bytes = url.endsWith('.js')
          ? readFileSync(source, 'utf8').replace(/^\/\/# sourceMappingURL=.*$/gmu, '')
          : readFileSync(source);
        this.emitFile({ type: 'asset', fileName: url.slice(1), source: bytes });
      }
    },
  };
}
