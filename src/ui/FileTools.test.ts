import { downloadFile } from '../services/local-files';
import JSZip from 'jszip';
import { parseHTML } from 'linkedom';
import { act, createElement } from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { convertPdf } from '../features/file-tools/outputs';
import { NativeOfficeUnavailableError, renderOfficePdf } from '../services/native-office';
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
    vi.mocked(downloadFile).mockClear();
    root = createRoot(document.querySelector('main')!);
    act(() => root.render(createElement(FileTools, { busy: false })));
  });

  afterEach(() => {
    act(() => root.unmount());
    vi.unstubAllGlobals();
  });

  async function chooseDocx(
    files = [new File(['report body'], 'report.docx')],
    operationId = 'convert',
  ) {
    const operation = document.querySelector<HTMLSelectElement>('.tool-stack > label select')!;
    for (const option of Array.from(operation.options)) option.removeAttribute('selected');
    operation.querySelector('option[value="' + operationId + '"]')!.setAttribute('selected', '');
    act(() => {
      operation.dispatchEvent(new dom.Event('change', { bubbles: true }));
    });

    const input = document.querySelector<HTMLInputElement>('input[type="file"]')!;
    Object.defineProperty(input, 'files', { configurable: true, value: files });
    act(() => input.dispatchEvent(new dom.Event('change', { bubbles: true })));
  }

  function runButton(label: string) {
    const button = Array.from(document.querySelectorAll('button')).find(
      (candidate) => candidate.textContent?.trim() === label,
    );
    expect(button, label).toBeDefined();
    return button!;
  }

  it('20 份转换仅重试失败文件，ZIP 按原顺序收录每个成功项一次', async () => {
    const files = Array.from(
      { length: 20 },
      (_, index) => new File([String(index)], index + '.docx'),
    );
    let fail = true;
    vi.mocked(convertPdf).mockImplementation(async (file) => {
      if (file === files[5] && fail) throw new Error('临时失败');
      return { name: file.name + '.pdf', blob: new Blob([file.name]) };
    });
    await chooseDocx(files);
    await act(async () => runButton('生成预览').click());
    expect(document.body.textContent).toContain('成功 19');
    expect(document.body.textContent).toContain('失败 1');
    expect(document.body.textContent).toContain('临时失败');
    expect(runButton('下载 19.docx.pdf')).toBeDefined();
    fail = false;
    await act(async () => runButton('仅重试失败项').click());
    expect(convertPdf).toHaveBeenCalledTimes(21);
    expect(vi.mocked(convertPdf).mock.calls.at(-1)?.[0]).toBe(files[5]);
    expect(document.body.textContent).toContain('成功 20');
    expect(document.body.textContent).not.toContain('临时失败');
    await act(async () => {
      runButton('打包下载成功项（20）').click();
      await vi.waitFor(() => expect(downloadFile).toHaveBeenCalledOnce());
    });
    const archive = vi.mocked(downloadFile).mock.calls.at(-1)![1];
    const zip = await JSZip.loadAsync(await archive.arrayBuffer());
    expect(Object.keys(zip.files)).toEqual(files.map((file) => file.name + '.pdf'));
    expect(convertPdf).toHaveBeenCalledTimes(21);
  });
  it('重命名跳过不支持的文件，保留原始编号和下载项', async () => {
    await chooseDocx(
      ['甲.txt', '乙.unknown', '丙.txt'].map((name) => new File(['内容'], name)),
      'rename',
    );
    await act(async () => runButton('生成预览').click());
    expect(document.body.textContent).toContain('成功 2');
    expect(document.body.textContent).toContain('003-丙.txt');
    expect(document.body.textContent).toContain('不支持该文件格式');
    await act(async () => runButton('重试').click());
    expect(document.body.textContent).toContain('003-丙.txt');
  });
  it('仅对 WPS 不可用的项目回退，不重跑普通失败项或已完成项', async () => {
    const files = ['已完成.docx', '不可用.docx', '损坏.docx'].map(
      (name) => new File(['内容'], name),
    );
    vi.mocked(convertPdf).mockImplementation(async (file, _used, _repeat, native) => {
      if (file === files[1] && native) throw new NativeOfficeUnavailableError('未安装 WPS');
      if (file === files[2]) throw new Error('损坏文件');
      return { name: file.name + '.pdf', blob: new Blob(['结果']) };
    });
    await chooseDocx(files);
    const layout = document.querySelector<HTMLInputElement>('.tool-option input[type="checkbox"]')!;
    Object.defineProperty(layout, 'checked', { configurable: true, writable: true, value: true });
    act(() => layout.dispatchEvent(new dom.Event('click', { bubbles: true })));
    await act(async () => runButton('生成预览').click());
    expect(document.body.textContent).toContain('失败 2');
    await act(async () => runButton('改用内置 DOCX/PDF 工具生成预览').click());
    expect(vi.mocked(convertPdf).mock.calls.map((call) => [call[0].name, call[3]])).toEqual([
      ['已完成.docx', true],
      ['不可用.docx', true],
      ['损坏.docx', true],
      ['不可用.docx', false],
    ]);
    expect(document.body.textContent).toContain('成功 2');
    expect(document.body.textContent).toContain('损坏文件');
    expect(document.body.textContent).not.toContain('未安装 WPS');
  });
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

  it('WPS 待清理时保留警告，用户选择内置预览后不重复请求原生导出', async () => {
    const message = '本机任务尚未安全清理，临时副本已保留。';
    vi.stubGlobal(
      'fetch',
      vi.fn(
        async () =>
          new Response(message, {
            status: 503,
            headers: {
              'X-Office-Helper': 'local-file',
              'X-Office-Helper-Error': 'cleanup-pending',
            },
          }),
      ),
    );
    vi.mocked(convertPdf).mockImplementation(async (file, _used, _repeat, native) => ({
      name: 'report.pdf',
      blob: native ? await renderOfficePdf(file) : new Blob(['builtin']),
    }));
    await chooseDocx();
    const layout = document.querySelector<HTMLInputElement>('.tool-option input[type="checkbox"]')!;
    Object.defineProperty(layout, 'checked', { configurable: true, writable: true, value: true });
    act(() => layout.dispatchEvent(new dom.Event('click', { bubbles: true })));
    await act(async () => {
      runButton('生成预览').click();
      await vi.waitFor(() => expect(fetch).toHaveBeenCalledOnce());
    });
    expect(document.querySelector('[role="alert"]')?.textContent).toContain(message);
    expect(convertPdf).toHaveBeenCalledOnce();
    await act(async () => {
      runButton('改用内置 DOCX/PDF 工具生成预览').click();
      await vi.waitFor(() => expect(convertPdf).toHaveBeenCalledTimes(2));
    });
    const calls = vi.mocked(convertPdf).mock.calls;
    expect(calls.map((call) => call[3])).toEqual([true, false]);
    expect(calls[1]![0]).toBe(calls[0]![0]);
    expect(fetch).toHaveBeenCalledOnce();
    expect(runButton('下载 report.pdf').disabled).toBe(false);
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
