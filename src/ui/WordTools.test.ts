import { createElement } from 'react';
import { parseHTML } from 'linkedom';
import { act } from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { renderToStaticMarkup } from 'react-dom/server';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { NativeOfficeUnavailableError } from '../services/native-office';
import { checkWordFiles, previewWordAction, tools } from '../features/word-tools';
import { WordTools } from './WordTools';

vi.mock('../features/word-tools', () => ({
  cancelWordPreview: vi.fn(),
  checkWordFiles: vi.fn(),
  confirmWordPreview: vi.fn(),
  previewWordAction: vi.fn(),
  templates: { 会议纪要: ['日期'] },
  tools: {
    structure: '识别文档结构',
    audit: '检查全文格式',
    clean: '清洗中文标点和空格',
    residuals: '交标前占位与残留扫描',
    contents: '生成或核对标题目录',
    pages: '设置页眉、页脚和页码',
    compare: '对比原稿与新稿',
    format: '批量统一排版',
    replace: '批量替换文字',
    text: '批量转为 TXT',
    compose: '按模板写文书',
    layout: '调整图片和表格',
    merge: '合并多份文档',
    split: '按章节拆分',
  },
}));

vi.mock('../services/local-files', () => ({
  backupFiles: vi.fn(),
  downloadFile: vi.fn(),
}));

describe('Word 本地工具入口', () => {
  it('列出所有操作，初始只允许选择 DOCX 并预览', () => {
    const html = renderToStaticMarkup(createElement(WordTools, { busy: false }));
    for (const title of Object.values(tools)) expect(html).toContain(title);
    expect(html).toContain('accept=".docx"');
    expect(html).toContain('预览处理结果');
    expect(html).not.toContain('确认下载');
    expect(html).not.toContain('<fieldset disabled');
  });
  it('主任务处理中禁用操作表单', () => {
    const html = renderToStaticMarkup(createElement(WordTools, { busy: true }));
    expect(html).toContain('<fieldset disabled');
  });
});

describe('本机 WPS 不可用时切换到内置文档工具', () => {
  let root: Root;
  let dom: ReturnType<typeof parseHTML>;

  beforeEach(() => {
    dom = parseHTML('<html><head></head><body><main></main></body></html>');
    vi.stubGlobal('window', dom);
    vi.stubGlobal('document', dom.document);
    vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
    root = createRoot(document.querySelector('main')!);
    act(() => root.render(createElement(WordTools, { busy: false })));
  });

  afterEach(() => {
    Reflect.deleteProperty(dom.HTMLTextAreaElement.prototype, 'defaultValue');
    act(() => root.unmount());
    vi.unstubAllGlobals();
    vi.mocked(checkWordFiles).mockReset();
    vi.mocked(previewWordAction).mockReset();
  });

  async function chooseOperation(kind: 'contents' | 'pages' | 'audit') {
    const operation = document.querySelector<HTMLSelectElement>('.word-tools select')!;
    for (const option of Array.from(operation.options)) option.removeAttribute('selected');
    operation.querySelector('option[value="' + kind + '"]')!.setAttribute('selected', '');
    act(() => {
      operation.dispatchEvent(new dom.Event('change', { bubbles: true }));
    });

    const fileInput = document.querySelector<HTMLInputElement>('.word-tools input[type="file"]')!;
    Object.defineProperty(fileInput, 'files', {
      configurable: true,
      value: [new File(['docx bytes'], 'report.docx')],
    });
    act(() => fileInput.dispatchEvent(new dom.Event('change', { bubbles: true })));
  }

  function selectValue(name: string, value: string) {
    const selector = '.word-tools select[name="' + name + '"]';
    const select = document.querySelector<HTMLSelectElement>(selector)!;
    for (const option of Array.from(select.options)) option.removeAttribute('selected');
    select.querySelector('option[value="' + value + '"]')!.setAttribute('selected', '');
    act(() => {
      select.dispatchEvent(new dom.Event('change', { bubbles: true }));
    });
  }

  it('文档方案应用时恢复扫描词；引用不存在的个人模板时明确提示', async () => {
    const presets = [
      { id: 'one', name: '核查', baseline: 'common', previousTerms: ['旧名称'] },
      { id: 'two', name: '个人', baseline: 'personal:missing', previousTerms: null },
    ].map((item) => ({ ...item, createdAt: new Date().toISOString() }));
    vi.stubGlobal('localStorage', {
      getItem: (key: string) => (key.includes('audit-presets') ? JSON.stringify(presets) : null),
    });
    Object.defineProperty(dom.HTMLTextAreaElement.prototype, 'defaultValue', {
      configurable: true,
      get(this: HTMLTextAreaElement) {
        return this.textContent;
      },
      set(this: HTMLTextAreaElement, value: string) {
        this.textContent = value;
      },
    });
    await chooseOperation('audit');
    function apply(id: string) {
      const picker = document.querySelector<HTMLSelectElement>('.preset-library select')!;
      for (const option of Array.from(picker.options)) option.removeAttribute('selected');
      picker.querySelector('option[value="' + id + '"]')!.setAttribute('selected', '');
      act(() => picker.dispatchEvent(new dom.Event('change', { bubbles: true })));
      const button = Array.from(document.querySelectorAll('button')).find(
        (item) => item.textContent === '应用方案',
      )!;
      act(() => button.click());
    }
    apply('one');
    expect(
      document.querySelector<HTMLTextAreaElement>('textarea[name="previousTerms"]')?.value,
    ).toBe('旧名称');
    await submit();
    expect(vi.mocked(previewWordAction).mock.calls[0]?.[0]).toMatchObject({
      kind: 'audit',
      previousTerms: ['旧名称'],
    });
    apply('two');
    expect(document.querySelector('.preset-library [role="alert"]')?.textContent).toContain(
      '个人模板已不可用',
    );
  });
  function checkUseWord() {
    const checkbox = document.querySelector<HTMLInputElement>('.word-tools input[name="useWord"]')!;
    Object.defineProperty(checkbox, 'checked', { configurable: true, value: true });
    act(() => {
      checkbox.dispatchEvent(new dom.Event('click', { bubbles: true }));
    });
  }

  async function submit() {
    const form = document.querySelector<HTMLFormElement>('.word-tools form')!;
    class FormDataStub {
      constructor(readonly element: HTMLFormElement) {}
      get(name: string) {
        if (name === 'firstPage') return '1';
        if (name === 'firstNumber') return '1';
        if (name === 'header' || name === 'footer') return '';
        const field = this.element.querySelector<HTMLInputElement | HTMLSelectElement>(
          '[name="' + name + '"]',
        );
        return field?.value ?? null;
      }
      has(name: string) {
        if (name === 'useWord')
          return Boolean(this.element.querySelector<HTMLInputElement>('[name="useWord"]')?.checked);
        const field = this.element.querySelector<HTMLInputElement>('[name="' + name + '"]');
        return Boolean(field?.checked);
      }
    }
    vi.stubGlobal('FormData', FormDataStub);
    vi.mocked(previewWordAction).mockImplementationOnce(async (_action, _files) => {
      throw new NativeOfficeUnavailableError('当前 WPS 无法提供自动处理功能。');
    });
    await act(async () => {
      form.dispatchEvent(new dom.Event('submit', { bubbles: true, cancelable: true }));
      await vi.waitFor(() => expect(previewWordAction).toHaveBeenCalledOnce());
    });
  }

  function continueButton() {
    const button = Array.from(document.querySelectorAll('button')).find(
      (candidate) => candidate.textContent?.trim() === '改用内置文档工具继续',
    );
    expect(button).toBeDefined();
    return button!;
  }

  it('动态目录失败后保留文件并重新预览内置目录处理', async () => {
    vi.mocked(previewWordAction)
      .mockRejectedValueOnce(new NativeOfficeUnavailableError('当前 WPS 无法提供自动处理功能。'))
      .mockResolvedValueOnce({
        lines: ['动态目录已写入。'],
        filenames: ['report.目录.docx'],
        downloadName: '目录处理结果.zip',
      });
    await chooseOperation('contents');
    selectValue('contentsMode', 'word');
    await submit();

    expect(document.body.textContent).toContain('打开副本后再更新页码');
    expect(continueButton()).toBeDefined();

    await act(async () => {
      continueButton().click();
      await vi.waitFor(() => expect(previewWordAction).toHaveBeenCalledTimes(2));
    });
    expect(vi.mocked(previewWordAction).mock.calls.map(([action]) => action)).toEqual([
      { kind: 'contents', mode: 'word' },
      { kind: 'contents', mode: 'dynamic' },
    ]);
    expect(document.querySelector<HTMLSelectElement>('[name="contentsMode"]')?.value).toBe(
      'dynamic',
    );
    expect(document.body.textContent).toContain('动态目录已写入。');
  });

  it('内置目录回退的文件校验失败时保留原来的模式选项', async () => {
    vi.mocked(previewWordAction).mockRejectedValueOnce(
      new NativeOfficeUnavailableError('当前 WPS 无法提供自动处理功能。'),
    );
    await chooseOperation('contents');
    selectValue('contentsMode', 'word');
    await submit();

    vi.mocked(checkWordFiles).mockImplementationOnce(() => {
      throw new Error('文件校验失败。');
    });
    await act(async () => {
      continueButton().click();
      await vi.waitFor(() => expect(checkWordFiles).toHaveBeenCalledTimes(2));
    });
    expect(document.querySelector<HTMLSelectElement>('[name="contentsMode"]')?.value).toBe('word');
    expect(document.body.textContent).toContain('文件校验失败。');
    expect(previewWordAction).toHaveBeenCalledOnce();
  });

  it('实际分页失败后重新预览内置页码处理', async () => {
    vi.mocked(previewWordAction)
      .mockRejectedValueOnce(new NativeOfficeUnavailableError('当前 WPS 无法提供自动处理功能。'))
      .mockResolvedValueOnce({
        lines: ['页码已写入。'],
        filenames: ['report.页码.docx'],
        downloadName: '页码处理结果.zip',
      });
    await chooseOperation('pages');
    checkUseWord();
    await submit();

    expect(document.body.textContent).toContain('按文档已有分页标记定位');
    await act(async () => {
      continueButton().click();
      await vi.waitFor(() => expect(previewWordAction).toHaveBeenCalledTimes(2));
    });
    expect(vi.mocked(previewWordAction).mock.calls.at(-1)?.[0]).toMatchObject({
      kind: 'pages',
      useWord: false,
    });
    expect(document.querySelector<HTMLInputElement>('[name="useWord"]')?.checked).toBe(false);
    expect(document.body.textContent).toContain('页码已写入。');
  });
});
