import { parseHTML } from 'linkedom';
import { act, createElement } from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { VoiceInput } from './AssistantSupport';

describe('设备端中文语音输入', () => {
  let root: Root;
  const options = { langs: ['zh-CN'], processLocally: true };
  const onInput = vi.fn();
  const start = vi.fn();
  class Recognition {
    static available = vi.fn();
    static install = vi.fn();
    lang = '';
    get processLocally() {
      return this.local;
    }
    set processLocally(value: boolean) {
      this.local = value;
    }
    private local = false;
    start() {
      start(this.lang, this.processLocally);
    }
    abort() {}
  }

  beforeEach(() => {
    vi.resetAllMocks();
    const window = parseHTML('<html><body><main></main></body></html>');
    vi.stubGlobal('window', window);
    vi.stubGlobal('document', window.document);
    vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
    vi.stubGlobal('SpeechRecognition', Recognition);
    Recognition.available.mockResolvedValue('downloadable');
    root = createRoot(document.querySelector('main')!);
    act(() => root.render(createElement(VoiceInput, { busy: false, onInput })));
  });

  afterEach(() => {
    act(() => root.unmount());
    vi.unstubAllGlobals();
  });

  async function click(label: string) {
    const button = Array.from(document.querySelectorAll('button')).find(
      (item) => item.textContent === label,
    );
    expect(button?.disabled).toBe(false);
    await act(async () => button!.click());
  }

  it('检查和安装均指定本机识别，安装成功后再次点击才开始听写', async () => {
    Recognition.install.mockResolvedValue(true);
    await click('语音输入');
    expect(Recognition.available).toHaveBeenCalledWith(options);
    expect(Recognition.install).not.toHaveBeenCalled();
    await click('下载中文语音包');
    expect(Recognition.install).toHaveBeenCalledWith(options);
    expect(start).not.toHaveBeenCalled();
    Recognition.available.mockResolvedValue('available');
    await click('语音输入');
    expect(start).toHaveBeenCalledWith('zh-CN', true);
  });

  it('浏览器拒绝安装时允许重试，并保留原来的输入', async () => {
    Recognition.install.mockResolvedValueOnce(false).mockResolvedValueOnce(true);
    await click('语音输入');
    await click('下载中文语音包');
    expect(document.body.textContent).toContain('语音包安装未完成');
    await click('下载中文语音包');
    expect(document.body.textContent).toContain('中文语音包已安装');
    expect(Recognition.install).toHaveBeenCalledTimes(2);
    expect(start).not.toHaveBeenCalled();
    expect(onInput).not.toHaveBeenCalled();
  });
});
