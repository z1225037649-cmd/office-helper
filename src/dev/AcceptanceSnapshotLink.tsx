import { useEffect, useState } from 'react';

type SnapshotLink = {
  buildId: string;
  manifestSha256: string;
  href: string;
  integrityProbeHref: string;
};

/** Only the local, content-addressed snapshot route can become a navigation target. */
export function parseAcceptanceSnapshotLink(
  value: unknown,
  currentSearch: string,
): SnapshotLink | undefined {
  if (!value || typeof value !== 'object') return;
  const metadata = value as Record<string, unknown>;
  const digest = /^[a-f0-9]{64}$/;
  if (
    metadata.schema !== 1 ||
    typeof metadata.buildId !== 'string' ||
    !digest.test(metadata.buildId) ||
    typeof metadata.manifestSha256 !== 'string' ||
    !digest.test(metadata.manifestSha256) ||
    metadata.url !== `/acceptance-snapshots/${metadata.buildId}/index.html`
  )
    return;

  const current = new URLSearchParams(currentSearch);
  if (current.getAll('host').length > 1 || current.getAll('kind').length > 1) return;
  const host = current.get('host') ?? 'mock';
  const kind = current.get('kind');
  if (!['mock', 'wps'].includes(host)) return;
  if (host === 'wps' && kind !== 'text' && kind !== 'sheet') return;
  const next = new URLSearchParams({ host });
  if (host === 'wps') next.set('kind', kind!);
  return {
    buildId: metadata.buildId,
    manifestSha256: metadata.manifestSha256,
    href: `${metadata.url}?${next.toString()}`,
    integrityProbeHref: `/acceptance-integrity-probes/${metadata.buildId}/positive.html?${next.toString()}`,
  };
}

/** A development-only, explicit link; mounting never navigates or calls a host API. */
export function AcceptanceSnapshotLink() {
  const [snapshot, setSnapshot] = useState<SnapshotLink>();
  const [attempt, setAttempt] = useState(0);
  useEffect(() => {
    if (!import.meta.env.DEV) return;
    const controller = new AbortController();
    setSnapshot(undefined);
    void fetch('/acceptance-current.json', { cache: 'no-store', signal: controller.signal })
      .then(async (response) => {
        if (!response.ok) return;
        const text = await response.text();
        if (text.length > 2048) return;
        const link = parseAcceptanceSnapshotLink(JSON.parse(text), location.search);
        if (!controller.signal.aborted) setSnapshot(link);
      })
      .catch(() => {
        // This optional development entry has no effect when no snapshot is published.
      });
    return () => controller.abort();
  }, [attempt]);
  if (!import.meta.env.DEV) return null;
  return (
    <div
      aria-label="验收版本入口"
      style={{
        display: 'flex',
        flexWrap: 'wrap',
        alignItems: 'center',
        justifyContent: 'space-between',
        gap: 8,
        padding: '6px 16px',
        background: '#ebf0ed',
        borderBottom: '1px solid #d9e2dd',
        fontSize: 12,
        color: '#4e6158',
      }}
    >
      {snapshot && (
        <div>
          <a
            href={snapshot.href}
            title={`构建 ${snapshot.buildId}；清单 SHA-256 ${snapshot.manifestSha256}`}
            style={{ textDecoration: 'underline', color: '#166549', fontWeight: 500 }}
          >
            打开固定验收版本 · {snapshot.buildId.slice(0, 12)}
          </a>
          <div style={{ color: '#62746b', marginTop: 2 }}>切换会清空当前窗格的预览和临时来源。</div>
          <a href={snapshot.integrityProbeHref} style={{ display: 'block', marginTop: 2 }}>
            检查此窗格的资源完整性校验
          </a>
        </div>
      )}
      <button
        type="button"
        onClick={() => setAttempt((current) => current + 1)}
        style={{
          marginLeft: 'auto',
          padding: '4px 10px',
          borderRadius: 7,
          border: '1px solid #cfd9d3',
          background: '#ffffff',
          color: '#3e5048',
          fontSize: 12,
          fontWeight: 500,
        }}
      >
        刷新验收入口
      </button>
    </div>
  );
}
