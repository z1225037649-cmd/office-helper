import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { AcceptanceSnapshotLink, parseAcceptanceSnapshotLink } from './AcceptanceSnapshotLink';

const buildId = 'a'.repeat(64);
const metadata = {
  schema: 1,
  buildId,
  manifestSha256: 'b'.repeat(64),
  url: `/acceptance-snapshots/${buildId}/index.html`,
};

afterEach(() => {
  vi.unstubAllEnvs();
  vi.unstubAllGlobals();
});

describe('fixed acceptance snapshot navigation', () => {
  it('preserves the selected native host but drops stale run and diagnostic parameters', () => {
    expect(
      parseAcceptanceSnapshotLink(metadata, '?host=wps&kind=sheet&run=old&optin=1')?.href,
    ).toBe(`${metadata.url}?host=wps&kind=sheet`);
    expect(parseAcceptanceSnapshotLink(metadata, '?host=wps&kind=text')?.href).toBe(
      `${metadata.url}?host=wps&kind=text`,
    );
    expect(parseAcceptanceSnapshotLink(metadata, '?host=wps&kind=sheet&run=old')?.href).toBe(
      `${metadata.url}?host=wps&kind=sheet`,
    );
    expect(parseAcceptanceSnapshotLink(metadata, '')?.href).toBe(`${metadata.url}?host=mock`);
    expect(
      parseAcceptanceSnapshotLink(metadata, '?host=wps&kind=sheet&run=old')?.integrityProbeHref,
    ).toBe(`/acceptance-integrity-probes/${buildId}/positive.html?host=wps&kind=sheet`);
  });

  it.each([
    'https://example.com/index.html',
    '//example.com/index.html',
    'javascript:alert(1)',
    `/acceptance-snapshots/${buildId}/../index.html`,
    `/acceptance-snapshots/${'c'.repeat(64)}/index.html`,
    `${metadata.url}?host=mock`,
    `${metadata.url}#other`,
  ])('rejects an external, mismatched or noncanonical target: %s', (url) => {
    expect(
      parseAcceptanceSnapshotLink({ ...metadata, url }, '?host=wps&kind=sheet'),
    ).toBeUndefined();
  });

  it.each([
    null,
    {},
    { ...metadata, schema: 2 },
    { ...metadata, buildId: buildId.toUpperCase() },
    { ...metadata, manifestSha256: 'bad' },
  ])('rejects malformed identity metadata', (value) => {
    expect(parseAcceptanceSnapshotLink(value, '')).toBeUndefined();
  });

  it.each([
    '?host=other',
    '?host=wps',
    '?host=wps&kind=other',
    '?host=wps&kind=sheet&host=mock',
    '?host=wps&kind=sheet&kind=text',
  ])('does not silently switch an invalid native connection to demo: %s', (search) => {
    expect(parseAcceptanceSnapshotLink(metadata, search)).toBeUndefined();
  });

  it('has no production markup (SSR does not exercise effects)', () => {
    vi.stubEnv('DEV', false);
    const fetch = vi.fn();
    vi.stubGlobal('fetch', fetch);
    expect(renderToStaticMarkup(createElement(AcceptanceSnapshotLink))).toBe('');
    expect(fetch).not.toHaveBeenCalled();
  });
});
