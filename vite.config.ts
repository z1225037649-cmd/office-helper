import { defineConfig, type Plugin } from 'vite';
import react from '@vitejs/plugin-react';
import { readFileSync, readdirSync } from 'node:fs';
import { homedir } from 'node:os';
import { join, relative } from 'node:path';
import { nativeReportPlugin } from './scripts/native-report-plugin';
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

// Word diagnostic probes under public/ belong to the development server only.
function releaseAssets(): Plugin {
  return {
    name: 'office-helper-release-assets',
    apply: 'build',
    generateBundle() {
      for (const entry of readdirSync('public', { recursive: true, withFileTypes: true })) {
        if (!entry.isFile()) continue;
        const path = join(entry.parentPath, entry.name);
        const fileName = relative('public', path).replaceAll('\\', '/');
        if (fileName === 'favicon.svg' || /^(?:wps|assets)\//u.test(fileName)) {
          this.emitFile({ type: 'asset', fileName, source: readFileSync(path) });
        }
      }
    },
  };
}

export default defineConfig(({ mode }) => ({
  plugins: [
    {
      name: 'local-office',
      configureServer: officeFileRoutes,
      configurePreviewServer: officeFileRoutes,
    },
    wpsDevEntryPlugin(),
    releaseAssets(),
    localReadersPlugin(),
    react(),
    nativeReportPlugin(),
  ],
  server: {
    watch: { ignored: ['**/output/**', '**/.local/**'] },
    port: mode === 'office' ? 3443 : 5173,
    strictPort: true,
    ...(mode === 'office'
      ? {
          https: {
            key: readFileSync(join(homedir(), '.office-addin-dev-certs', 'localhost.key')),
            cert: readFileSync(join(homedir(), '.office-addin-dev-certs', 'localhost.crt')),
          },
        }
      : {}),
  },
  preview: { port: 4173, strictPort: true },
  build: { target: 'es2022', copyPublicDir: false },
}));
