import { parseHTML } from 'linkedom';
import { act } from 'react';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { createRoot, type Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type {
  FeatureDefinition,
  FeatureParameters,
  HostId,
  SelectionSnapshot,
  SheetFormulaInput,
} from '../core/contracts';
import { exportPdf } from '../features/save-copy/feature';
import { FeatureForms } from './FeatureForms';
import { bidChecklist } from '../features/bid-checklist/feature';
import { cleanValues, writeFormula } from '../features/sheet-finance/feature';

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
  it.each(['mock'] as const)('%s 不显示此入口，旧参数也不能选择它', (hostId) => {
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
          hostId: 'wps',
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

describe('当前选区公式与金额表单', () => {
  let root: Root;
  const onSubmit = vi.fn();
  const onCancel = vi.fn();
  beforeEach(() => {
    const window = parseHTML('<html><body><main></main></body></html>');
    vi.stubGlobal('window', window);
    vi.stubGlobal('document', window.document);
    vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
    root = createRoot(document.querySelector('main')!);
    onSubmit.mockClear();
    onCancel.mockClear();
  });
  afterEach(() => {
    act(() => root.unmount());
    vi.unstubAllGlobals();
  });
  function mount(feature: FeatureDefinition, initialParameters?: FeatureParameters, busy = false) {
    act(() =>
      root.render(
        createElement(FeatureForms, {
          context: {
            feature,
            selection: {
              ...selection,
              values: [
                ['项目', '金额'],
                ['甲', '￥ 1,000.00'],
              ],
            },
          },
          hostId: 'wps',
          busy,
          initialParameters,
          onSubmit,
          onCancel,
        }),
      ),
    );
  }
  function submit() {
    act(() => {
      document
        .querySelector('form')!
        .dispatchEvent(new window.Event('submit', { bubbles: true, cancelable: true }));
    });
  }
  const inputs: SheetFormulaInput[] = [
    { mode: 'aggregate', operation: 'SUM', range: 'B2:B20' },
    { mode: 'lookup', key: 'A2', searchRange: '名单!A2:A20', returnRange: '名单!C2:C20' },
    { mode: 'sumifs', sumRange: 'D2:D20', conditions: [{ range: 'B2:B20', condition: '大于 80' }] },
    { mode: 'countifs', conditions: [{ range: 'B2:B20', condition: '等于 A2' }] },
    { mode: 'duplicate', key: 'A2', range: 'A2:A20' },
    { mode: 'phrase', request: '求和 B2:B20' },
  ];
  it.each(inputs)('$mode 模式保留复核参数并提交公式要求', (input) => {
    mount(writeFormula, { formula: input });
    expect(document.querySelectorAll('option')).toHaveLength(input.mode === 'aggregate' ? 11 : 6);
    expect(document.querySelector('form')?.textContent).toContain('预览公式后确认写入');
    submit();
    expect(onSubmit).toHaveBeenCalledExactlyOnceWith({ formula: input });
    expect(onSubmit.mock.calls[0]![0]).not.toHaveProperty('fileName');
  });
  it('条件可以增至五条并移除，修改后的完整要求参与提交', () => {
    mount(writeFormula, { formula: inputs[2] });
    const add = () =>
      [...document.querySelectorAll<HTMLButtonElement>('button')].find(
        (button) => button.textContent === '增加条件',
      )!;
    for (let i = 0; i < 4; i++)
      act(() => {
        add().dispatchEvent(new window.Event('click', { bubbles: true }));
      });
    expect(add().disabled).toBe(true);
    expect(document.querySelectorAll('[aria-label^=移除条件]')).toHaveLength(5);
    act(() => {
      document
        .querySelector('[aria-label="移除条件 2"]')!
        .dispatchEvent(new window.Event('click', { bubbles: true }));
    });
    expect(add().disabled).toBe(false);
    submit();
    expect(onSubmit.mock.calls[0]![0].formula.conditions).toHaveLength(4);
    expect(onSubmit.mock.calls[0]![0].formula.conditions[0]).toEqual({
      range: 'B2:B20',
      condition: '大于 80',
    });
  });
  it('金额清洗默认覆盖当前选区所有列，并可复核选定列与表头', () => {
    mount(cleanValues);
    submit();
    expect(onSubmit).toHaveBeenLastCalledWith({
      cleanValues: { columns: [0, 1], hasHeader: false },
    });
    act(() => root.unmount());
    root = createRoot(document.querySelector('main')!);
    mount(cleanValues, { cleanValues: { columns: [1], hasHeader: true } });
    expect(
      document.querySelector<HTMLInputElement>('[aria-label="选区第 1 列为金额"]')!.checked,
    ).toBe(false);
    expect(
      document.querySelector<HTMLInputElement>('[aria-label="选区第 2 列为金额"]')!.checked,
    ).toBe(true);
    submit();
    expect(onSubmit).toHaveBeenLastCalledWith({ cleanValues: { columns: [1], hasHeader: true } });
  });
  it.each([writeFormula, cleanValues])('$id 忙碌时不提交，取消不触发写入要求', (feature) => {
    mount(feature, { formula: inputs[0] }, true);
    submit();
    expect(onSubmit).not.toHaveBeenCalled();
    mount(feature, { formula: inputs[0] }, false);
    const cancel = [...document.querySelectorAll<HTMLButtonElement>('button')].find(
      (button) => button.textContent === '取消',
    )!;
    act(() => {
      cancel.dispatchEvent(new window.Event('click', { bubbles: true }));
    });
    expect(onCancel).toHaveBeenCalledOnce();
    expect(onSubmit).not.toHaveBeenCalled();
  });
});
