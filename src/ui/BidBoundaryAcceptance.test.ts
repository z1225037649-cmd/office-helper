import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { MockAdapter } from '../adapters/mock/adapter';
import type { HostAdapter } from '../core/contracts';
import { BidBoundaryAcceptance, downloadBidBoundary } from './BidBoundaryAcceptance';
import {
  BID_BOUNDARY_FEATURE,
  bidBoundaryObserver,
  getBidBoundaryView,
  readBidBoundarySelection,
  startBidBoundary,
} from '../dev/bid-boundary';

function render(host: HostAdapter) {
  return renderToStaticMarkup(
    createElement(BidBoundaryAcceptance, {
      host,
      documentName: 'bid.docx',
      busy: false,
      onBusyChange: vi.fn(),
    }),
  );
}

afterEach(() => {
  vi.unstubAllGlobals();
  vi.unstubAllEnvs();
  vi.restoreAllMocks();
});

describe('BID 边界手动验收面板', () => {
  it('只在DEV Office/WPS文字显示；渲染不读取宿主、不启用采集', () => {
    vi.stubEnv('DEV', true);
    for (const id of ['office', 'wps'] as const) {
      const host = new MockAdapter('text');
      host.info.id = id;
      const read = vi.spyOn(host, 'readSelection');
      const markup = render(host);
      expect(markup).toContain('默认关闭');
      expect(markup).toContain('精确文档名');
      expect(markup).toContain('独立只读补采 before');
      expect(markup).toContain('独立只读补采 afterCancel');
      expect(markup).toContain('独立只读补采 afterResult');
      expect(markup).toContain('business-input');
      expect(markup).toContain('independent-read');
      expect(markup).toContain('session：');
      expect(markup).toContain('event count：0 / 32');
      expect(markup).toContain('business-state count：0 / 32');
      expect(markup).toContain('不会自动判定验收通过');
      expect(markup).toContain('<textarea');
      expect(read).not.toHaveBeenCalled();
      expect(getBidBoundaryView(host).enabled).toBe(false);
    }
    expect(render(new MockAdapter('text'))).toBe('');
    const sheet = new MockAdapter('sheet');
    sheet.info.id = 'office';
    expect(render(sheet)).toBe('');
    vi.stubEnv('DEV', false);
    const host = new MockAdapter('text');
    host.info.id = 'office';
    expect(render(host)).toBe('');
  });

  it('textarea与下载Blob使用同一个完整JSON，生产下载关闭', async () => {
    vi.stubEnv('DEV', true);
    const host = new MockAdapter('text');
    host.info.id = 'wps';
    const snapshot = { ...(await host.readSelection()), documentName: 'bid.docx' };
    vi.spyOn(host, 'readSelection').mockImplementation(async (options) => {
      bidBoundaryObserver(options)?.({
        documentFullName: 'C:\\docs\\bid.docx',
        text: '\r😀\u0007',
      });
      return snapshot;
    });
    startBidBoundary(host, 'run-r1', 'bid.docx', 'bid.docx');
    await readBidBoundarySelection(host, BID_BOUNDARY_FEATURE, 'form-entry', {
      includeDocumentTextParagraphs: true,
    });
    const view = getBidBoundaryView(host);
    const markup = render(host);
    const escaped = view.json
      .replaceAll('&', '&amp;')
      .replaceAll('<', '&lt;')
      .replaceAll('>', '&gt;')
      .replaceAll('"', '&quot;')
      .replaceAll("'", '&#x27;');
    expect(markup).toContain(`>${escaped}</textarea>`);
    let blob: Blob | undefined;
    const create = vi.fn((value: Blob) => {
      blob = value;
      return 'blob:bid';
    });
    vi.stubGlobal('URL', { createObjectURL: create, revokeObjectURL: vi.fn() });
    const anchor = { href: '', download: '', click: vi.fn(), remove: vi.fn() };
    vi.stubGlobal('document', {
      createElement: () => anchor,
      body: { appendChild: vi.fn() },
    });
    vi.stubGlobal('window', { setTimeout: vi.fn() });
    downloadBidBoundary(host, view.json, view.run);
    expect(await blob!.text()).toBe(view.json);
    expect(anchor.download).toBe('bid-boundary-run-r1.json');
    expect(anchor.click).toHaveBeenCalledTimes(1);
    expect(anchor.remove).toHaveBeenCalledTimes(1);
    vi.stubEnv('DEV', false);
    downloadBidBoundary(host, view.json, view.run);
    expect(create).toHaveBeenCalledTimes(1);
  });
});
