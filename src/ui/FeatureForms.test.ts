import { parseHTML } from 'linkedom';
import { act } from 'react';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { createRoot, type Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { HostId, SelectionSnapshot } from '../core/contracts';
import { exportPdf } from '../features/save-copy/feature';
import { FeatureForms } from './FeatureForms';
import { bidChecklist } from '../features/bid-checklist/feature';

const selection: SelectionSnapshot = {
  documentId: 'source',
  documentName: '原稿.xlsx',
  kind: 'sheet',
  targetId: 'A1',
  targetLabel: 'A1',
  revision: 'v1',
  values: [['文本']],
};
const render = (hostId: HostId, documentName = '原稿.xlsx', printCopy = false) =>
  renderToStaticMarkup(
    createElement(FeatureForms, {
      context: { feature: exportPdf, selection: { ...selection, documentName } },
      hostId,
      busy: false,
      initialParameters: printCopy ? { pdfExportMode: 'printCopy' } : undefined,
      onSubmit: vi.fn(),
      onCancel: vi.fn(),
    }),
  );
describe('独立打印副本显式入口', () => {
  it('WPS xlsx 显示可选择模式但默认当前排版', () => {
    const markup = render('wps');
    expect(markup).toContain('PDF 导出方式');
    expect(markup).toContain('value="direct" selected=""');
    expect(markup).toContain('独立打印副本');
    expect(markup).toContain('仅当前选区');
  });
  it('复核打印副本模式时显示整个工作簿与中间副本保留说明', () => {
    const markup = render('wps', '原稿.xlsx', true);
    expect(markup).toContain('value="printCopy" selected=""');
    expect(markup).toContain('保留两份 .xlsx');
    expect(markup).toContain('排版前的工作副本和调整后的打印副本');
    expect(markup).not.toContain('仅当前选区');
  });
  it.each(['office', 'mock'] as const)('%s 不显示此入口，旧参数也不能选择它', (hostId) => {
    expect(render(hostId, '原稿.xlsx', true)).not.toContain('独立打印副本');
  });
  it('xlsm 不显示入口', () => expect(render('wps', '原稿.xlsm')).not.toContain('独立打印副本'));
});

it('BID服务端渲染不调用诊断回调，观察只在提交后的生命周期触发', () => {
  const onBidDiagnostic = vi.fn();
  renderToStaticMarkup(
    createElement(FeatureForms, {
      context: {
        feature: bidChecklist,
        selection: {
          ...selection,
          kind: 'text',
          documentName: '标书.docx',
          documentTextParagraphs: [{ index: 0, text: '必须提交响应文件。', inTable: false }],
        },
      },
      busy: false,
      onSubmit: vi.fn(),
      onCancel: vi.fn(),
      onBidDiagnostic,
    }),
  );
  expect(onBidDiagnostic).not.toHaveBeenCalled();
});

describe('BID材料导入拒绝', () => {
  let root: Root;

  beforeEach(() => {
    const window = parseHTML('<html><body><main></main></body></html>');
    vi.stubGlobal('window', window);
    vi.stubGlobal('document', window.document);
    vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
    root = createRoot(document.querySelector('main')!);
    act(() =>
      root.render(
        createElement(FeatureForms, {
          context: {
            feature: bidChecklist,
            selection: {
              ...selection,
              kind: 'text',
              documentName: '招标文件.docx',
              targetId: 'document-body',
              targetLabel: '全文',
              documentTextParagraphs: [{ index: 0, text: '必须提交营业执照。', inTable: false }],
            },
          },
          hostId: 'office',
          busy: false,
          initialParameters: {
            bidMaterials: [
              { id: 'existing-material', fileName: 'existing.txt', text: '旧材料正文' },
            ],
          },
          onSubmit: vi.fn(),
          onCancel: vi.fn(),
        }),
      ),
    );
  });

  afterEach(() => {
    act(() => root.unmount());
    vi.unstubAllGlobals();
  });

  it('a later invalid file keeps the existing materials and rejects the whole batch', async () => {
    const input = document.querySelector<HTMLInputElement>('input[type="file"]')!;
    Object.defineProperty(input, 'files', {
      value: [new File(['新材料正文'], 'new.txt'), new File(['无效文件'], 'invalid.pdf')],
      configurable: true,
    });

    await act(async () => {
      input.dispatchEvent(new window.Event('change', { bubbles: true }));
      await new Promise((resolve) => setTimeout(resolve, 0));
    });

    const materials = document.querySelector<HTMLElement>('[aria-label="已导入材料"]')!;
    expect(materials.textContent).toContain('existing.txt');
    expect(materials.textContent).toContain('旧材料正文');
    expect(materials.textContent).not.toContain('new.txt');
    expect(document.querySelector('[role="alert"]')?.textContent).toContain('目前支持 DOCX 和 TXT');
  });
});
