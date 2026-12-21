import { parseHTML } from 'linkedom';
import { act, createElement } from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { convertPdf } from '../features/file-tools/outputs';
import { NativeOfficeUnavailableError } from '../services/native-office';
import { FileTools } from './FileTools';

vi.mock('../features/file-tools/outputs', async (importOriginal) => {
  const actual = await importOriginal<typeof import('../features/file-tools/outputs')>();
  return { ...actual, convertPdf: vi.fn() };
});

vi.mock('../services/local-files', () => ({
  backupFiles: vi.fn(),
  downloadFile: vi.fn(),
}));

describe('批量转 PDF 的内置工具切换', () => {
  let root: Root;
  let dom: ReturnType<typeof parseHTML>;

  beforeEach(() => {
    dom = parseHTML('<html><head></head><body><main></main></body></html>');
    vi.stubGlobal('window', dom);
    vi.stubGlobal('document', dom.document);
    vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
    vi.mocked(convertPdf).mockReset();
    root = createRoot(document.querySelector('main')!);
    act(() => root.render(createElement(FileTools, { busy: false })));
  });

  afterEach(() => {
    act(() => root.unmount());
    vi.unstubAllGlobals();
  });

  async function chooseDocx() {
    const operation = document.querySelector<HTMLSelectElement>('.tool-stack > label select')!;
    for (const option of Array.from(operation.options)) option.removeAttribute('selected');
    operation.querySelector('option[value="convert"]')!.setAttribute('selected', '');
    act(() => {
      operation.dispatchEvent(new dom.Event('change', { bubbles: true }));
    });

    const file = new File(['report body'], 'report.docx');
    const input = document.querySelector<HTMLInputElement>('input[type="file"]')!;
    Object.defineProperty(input, 'files', { configurable: true, value: [file] });
    act(() => input.dispatchEvent(new dom.Event('change', { bubbles: true })));
  }

  function runButton(label: string) {
    const button = Array.from(document.querySelectorAll('button')).find(
      (candidate) => candidate.textContent?.trim() === label,
    );
    expect(button, label).toBeDefined();
    return button!;
  }

  it('保留所选文件，并在确认切换后使用内置转换生成预览', async () => {
    vi.mocked(convertPdf)
      .mockRejectedValueOnce(new NativeOfficeUnavailableError('当前 WPS 无法提供自动处理功能。'))
      .mockResolvedValueOnce({ name: 'report.pdf', blob: new Blob(['PDF']) });
    await chooseDocx();
    expect(runButton('生成预览').disabled).toBe(false);

    await act(async () => {
      runButton('生成预览').click();
      await vi.waitFor(() => expect(convertPdf).toHaveBeenCalledOnce());
    });
    expect(document.body.textContent).toContain('插图、图表和打印布局可能变化');
    expect(document.body.textContent).toContain('report.docx');

    await act(async () => {
      runButton('改用内置 DOCX/PDF 工具生成预览').click();
      await vi.waitFor(() => expect(convertPdf).toHaveBeenCalledTimes(2));
    });
    expect(vi.mocked(convertPdf).mock.calls.map((call) => call[3])).toEqual([false, false]);
    expect(document.body.textContent).toContain('使用助手内置工具转换，无需调用本机 WPS。');
  });

  it('WPS 正忙时保留错误信息，且不显示自动切换按钮', async () => {
    vi.mocked(convertPdf).mockRejectedValue(
      new Error('WPS 返回了正在使用的实例。请保存文档后重试。'),
    );
    await chooseDocx();
    expect(runButton('生成预览').disabled).toBe(false);

    await act(async () => {
      runButton('生成预览').click();
      await vi.waitFor(() => expect(convertPdf).toHaveBeenCalledOnce());
    });
    expect(document.querySelector('[role="alert"]')?.textContent).toContain(
      'WPS 返回了正在使用的实例。',
    );

    expect(document.querySelector('[role="alert"]')?.textContent).not.toContain(
      '改用内置 DOCX/PDF 工具生成预览',
    );
  });
});
