import { readFileSync } from 'node:fs';
import { describe, expect, it, vi } from 'vitest';
import { wpsDevEntryMiddleware } from '../../scripts/wps-dev-entry-plugin';

describe('WPS development entry routes', () => {
  it.each([
    ['GET', '/wps/writer', '/wps/writer/index.html'],
    ['GET', '/wps/writer/', '/wps/writer/index.html'],
    ['GET', '/wps/sheet', '/wps/sheet/index.html'],
    ['GET', '/wps/sheet/', '/wps/sheet/index.html'],
    ['HEAD', '/wps/writer', '/wps/writer/index.html'],
    ['HEAD', '/wps/writer/', '/wps/writer/index.html'],
    ['HEAD', '/wps/sheet', '/wps/sheet/index.html'],
    ['HEAD', '/wps/sheet/', '/wps/sheet/index.html'],
  ])('rewrites %s %s to its public wrapper page', (method, url, expected) => {
    const request = { method, url };
    const next = vi.fn();

    wpsDevEntryMiddleware(request, undefined, next);

    expect(request.url).toBe(expected);
    expect(next).toHaveBeenCalledOnce();
    expect(next).toHaveBeenCalledWith();
  });

  it.each(['GET', 'HEAD'])('preserves the query string for %s', (method) => {
    const request = { method, url: '/wps/sheet/?host=wps&kind=sheet&x=%2F' };
    const next = vi.fn();

    wpsDevEntryMiddleware(request, undefined, next);

    expect(request.url).toBe('/wps/sheet/index.html?host=wps&kind=sheet&x=%2F');
    expect(next).toHaveBeenCalledOnce();
  });

  it.each(['writer', 'sheet'])(
    'loads the %s runtime from a stable URL with either slash form',
    (kind) => {
      const html = readFileSync(
        new URL(`../../public/wps/${kind}/index.html`, import.meta.url),
        'utf8',
      );
      const scriptPath = html.match(/<script src="([^"]+)"/u)?.[1];

      expect(scriptPath).toBe(`/wps/${kind}/main.js`);
      for (const entryUrl of [
        `http://127.0.0.1:5173/wps/${kind}`,
        `http://127.0.0.1:5173/wps/${kind}/`,
      ]) {
        expect(new URL(scriptPath!, entryUrl).pathname).toBe(`/wps/${kind}/main.js`);
      }
    },
  );

  it.each(['GET', 'HEAD'])('rewrites a no-slash route for %s', (method) => {
    const request = { method, url: '/wps/writer?host=wps' };
    const next = vi.fn();

    wpsDevEntryMiddleware(request, undefined, next);

    expect(request.url).toBe('/wps/writer/index.html?host=wps');
    expect(next).toHaveBeenCalledOnce();
  });

  it.each(['POST', 'PUT', 'OPTIONS'])('leaves %s routes unchanged', (method) => {
    const request = { method, url: '/wps/sheet/?host=wps' };
    const next = vi.fn();

    wpsDevEntryMiddleware(request, undefined, next);

    expect(request.url).toBe('/wps/sheet/?host=wps');
    expect(next).toHaveBeenCalledOnce();
  });

  it.each(['/', '/other/', '/wps/sheet/main.js', '/wps/sheet/index.html'])(
    'leaves unrelated URL %s unchanged',
    (url) => {
      const request = { method: 'GET', url };
      const next = vi.fn();

      wpsDevEntryMiddleware(request, undefined, next);

      expect(request.url).toBe(url);
      expect(next).toHaveBeenCalledOnce();
    },
  );

  it('leaves requests without a matching method or URL unchanged', () => {
    for (const request of [{ url: '/wps/sheet/' }, { method: 'GET' }]) {
      const next = vi.fn();

      wpsDevEntryMiddleware(request, undefined, next);

      expect(next).toHaveBeenCalledOnce();
    }
  });
});
