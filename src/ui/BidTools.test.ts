import { parseHTML } from 'linkedom';
import { act, createElement } from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { BidTools } from './BidTools';

describe('标书本地核对面板', () => {
  let root: Root;
  const values = new Map<string, string>();
  beforeEach(() => {
    const window = parseHTML('<html><body><main></main></body></html>');
    values.clear();
    vi.stubGlobal('window', window);
    vi.stubGlobal('document', window.document);
    vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
    vi.stubGlobal('localStorage', {
      getItem: (key: string) => values.get(key) ?? null,
      setItem: (key: string, value: string) => values.set(key, value),
      removeItem: (key: string) => values.delete(key),
    });
    root = createRoot(document.querySelector('main')!);
    act(() => root.render(createElement(BidTools, { busy: false })));
  });
  afterEach(() => {
    act(() => root.unmount());
    vi.unstubAllGlobals();
  });
  function click(name: string) {
    const button = Array.from(document.querySelectorAll('button')).find(
      (element) => element.textContent === name,
    );
    expect(button).toBeDefined();
    act(() => button!.click());
  }
  async function load(index: number, ...files: File[]) {
    const field = document.querySelectorAll('input[type="file"]')[index]!;
    Object.defineProperty(field, 'files', { value: files, configurable: true });
    await act(async () => {
      field.dispatchEvent(new window.Event('change', { bubbles: true }));
    });
  }
  it('同屏比对三个来源，失败保留结果，成功换源后清除旧复核', async () => {
    await load(0, new File(['须提交营业执照。'], '招标.txt'));
    await load(1, new File(['附营业执照。'], '应答.txt'));
    await load(2, new File(['证明\n营业执照'], '附件.txt'));
    click('开始核对');
    const results = () => document.querySelector('[aria-label="标书核对结果"]');
    expect(results()?.textContent).toContain('应答.txt 第 1 行');
    expect(results()?.textContent).toContain('附件.txt 第 2 行');
    expect(results()?.querySelectorAll('.bid-actions button')).toHaveLength(4);
    await load(2, new File(['有效'], '有效.txt'), new File(['损坏'], '错误.pdf'));
    expect(document.querySelector('[role="alert"]')?.textContent).toContain('支持 DOCX');
    expect(results()).not.toBeNull();
    expect(document.body.textContent).not.toContain('有效.txt');
    await load(1, new File(['新应答'], '新.txt'));
    expect(results()).toBeNull();
    expect(values.size).toBe(0);
  });
  it('显式保存、移出、再加入和确认删除材料库内容', async () => {
    await load(2, new File(['敏感的模拟内容'], '资质.txt'));
    expect(values.size).toBe(0);
    click('保存到本机');
    expect(values.size).toBe(1);
    click('移出本次核对');
    expect(document.body.textContent).toContain('共 0 / 10 份');
    click('加入本次核对');
    expect(document.body.textContent).toContain('共 1 / 10 份');
    click('从库中删除');
    expect(values.size).toBe(1);
    click('确认从本机删除');
    expect(values.size).toBe(0);
    expect(document.body.textContent).toContain('共 1 / 10 份');
  });
});
