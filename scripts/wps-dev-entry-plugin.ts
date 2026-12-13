import type { Plugin } from 'vite';

type WpsDevEntryRequest = {
  method?: string;
  url?: string;
};

const WPS_ENTRY_PATH = /^\/wps\/(writer|sheet)\/?(\?.*)?$/u;

export function wpsDevEntryMiddleware(
  request: WpsDevEntryRequest,
  _response: unknown,
  next: (error?: unknown) => void,
): void {
  if (request.method === 'GET' || request.method === 'HEAD') {
    const match = request.url?.match(WPS_ENTRY_PATH);
    if (match) request.url = `/wps/${match[1]}/index.html${match[2] ?? ''}`;
  }

  next();
}

export function wpsDevEntryPlugin(): Plugin {
  return {
    name: 'wps-dev-entry-routes',
    configureServer(server) {
      // Vite calls configureServer before installing its internal SPA fallback.
      server.middlewares.use(wpsDevEntryMiddleware);
    },
  };
}
