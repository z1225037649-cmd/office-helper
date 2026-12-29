import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';
import { nativeReportPlugin } from './scripts/native-report-plugin';
import { productionPublicAssetsPlugin } from './scripts/production-public-assets-plugin.mjs';
import { wpsDevEntryPlugin } from './scripts/wps-dev-entry-plugin';
import { localReadersPlugin } from './scripts/local-readers-plugin';
import { localOffice } from './portable/local-office.mjs';
import type { PreviewServer, ViteDevServer } from 'vite';

function officeFileRoutes(server: ViteDevServer | PreviewServer) {
  server.middlewares.use((request, response, next) => {
    if (!request.url?.startsWith('/local-office/')) return next();
    void localOffice(request, response).catch(next);
  });
}

export default defineConfig({
  plugins: [
    {
      name: 'local-office',
      configureServer: officeFileRoutes,
      configurePreviewServer: officeFileRoutes,
    },
    {
      name: 'retry-panel-imports',
      apply: 'build',
      // WPS keeps a failed module URL in its module map even after the file
      // becomes available. Only use paths resolved by Rollup, never error text.
      renderDynamicImport({ format, targetModuleId }) {
        if (format === 'es' && targetModuleId?.endsWith('.tsx'))
          return { left: '__importPanel(', right: ')' };
      },
      intro(chunk) {
        const importsPanel = chunk.moduleIds.some((id) =>
          this.getModuleInfo(id)?.dynamicallyImportedIds.some((target) => target.endsWith('.tsx')),
        );
        if (!importsPanel) return '';
        return `
          const panelFailures = new Map();
          async function __importPanel(path) {
            const attempt = panelFailures.get(path) ?? 0;
            try {
              return await import(attempt ? path + '?retry=' + attempt : path);
            } catch (error) {
              panelFailures.set(path, attempt + 1);
              throw error;
            }
          }
        `;
      },
    },
    wpsDevEntryPlugin(),
    productionPublicAssetsPlugin(),
    localReadersPlugin(),
    react(),
    nativeReportPlugin(),
  ],
  server: {
    watch: { ignored: ['**/output/**', '**/.local/**'] },
    port: 5173,
    strictPort: true,
  },
  preview: { port: 4173, strictPort: true },
  build: {
    target: 'es2022',
    // Vite caches a failed stylesheet preload. Retrying a panel can then load
    // its JS without styles. Keep the small panel styles in the entry sheet.
    cssCodeSplit: false,
    copyPublicDir: false,
    rollupOptions: {
      output: {
        manualChunks(id) {
          // Nested tools and workbook exports must not statically import a
          // failed panel's original URL after it has loaded under ?retry=.
          if (
            id.endsWith('/sheet-batch/xlsx-mapping.ts') ||
            id.endsWith('/sheet-tools/statistics.ts') ||
            id.endsWith('/lucide-react/dist/esm/icons/download.js')
          )
            return 'sheet-shared';
          if (id.includes('/node_modules/react-dom/')) return 'react-dom';
          if (
            id.includes('/node_modules/pdf-lib/') ||
            id.includes('/node_modules/@pdf-lib/') ||
            id.includes('/node_modules/pako/')
          )
            return 'pdf-lib';
        },
      },
    },
  },
});
