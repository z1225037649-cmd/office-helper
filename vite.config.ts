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
