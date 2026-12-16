import { parseHTML } from 'linkedom';
import { act, createElement } from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { SheetBatchTool } from './SheetBatchTool';

const presetStorageKey = 'office-helper.sheet-batch-presets.v1';

describe('批次重复与漏填检查的缺失列保护', () => {
  let root: Root;
  const storedValues = new Map<string, string>();

  beforeEach(() => {
    const window = parseHTML('<html><head></head><body><main></main></body></html>');
    storedValues.clear();
    vi.stubGlobal('window', window);
    vi.stubGlobal('document', window.document);
    vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
    vi.stubGlobal('localStorage', {
      getItem: (key: string) => storedValues.get(key) ?? null,
      setItem: (key: string, value: string) => storedValues.set(key, value),
    });
    root = createRoot(document.querySelector('main')!);
    act(() => root.render(createElement(SheetBatchTool, { busy: false, onClose: vi.fn() })));
  });

  afterEach(() => {
    act(() => root.unmount());
    vi.unstubAllGlobals();
  });

  async function loadFiles(...files: File[]) {
    const input = document.querySelector<HTMLInputElement>('input[type="file"]')!;
    Object.defineProperty(input, 'files', { value: files, configurable: true });
    await act(async () => {
      input.dispatchEvent(new window.Event('change', { bubbles: true }));
    });
  }

  function clickButton(label: string) {
    const button = Array.from(document.querySelectorAll('button')).find(
      (candidate) => candidate.textContent?.trim() === label,
    );
    expect(button).toBeDefined();
    act(() => button!.click());
  }

  function checkColumn(fieldsetIndex: number, name: string) {
    const fieldset = document.querySelectorAll<HTMLElement>(
      '[aria-label="重复与漏填检查"] fieldset',
    )[fieldsetIndex]!;
    const label = Array.from(fieldset.querySelectorAll('label')).find(
      (candidate) => candidate.textContent?.trim() === name,
    );
    expect(label).toBeDefined();
    const checkbox = label!.querySelector<HTMLInputElement>('input[type="checkbox"]')!;
    act(() => checkbox.click());
  }

  function recordCheck(): HTMLElement {
    return document.querySelector<HTMLElement>('[aria-label="重复与漏填检查"]')!;
  }

  it('移除来源后若有部分已选列缺失，暂停检查并显示可取消的缺失选择', async () => {
    await loadFiles(
      new File(['Name,Status\nAlice,\n'], 'with-status.csv'),
      new File(['Name\nCara\n'], 'without-status.csv'),
    );
    checkColumn(0, 'Name');
    checkColumn(1, 'Status');

    expect(recordCheck().textContent).toContain('疑似漏填 2 格');

    const removeSource = document.querySelector<HTMLButtonElement>(
      '[aria-label="移除 with-status.csv"]',
    )!;
    act(() => removeSource.click());

    const section = recordCheck();
    expect(section.querySelector('[role="alert"]')?.textContent).toContain('必填列「Status」');
    expect(section.textContent).not.toContain('疑似漏填 2 格');
    expect(
      Array.from(section.querySelectorAll('label'))
        .find((label) => label.textContent?.includes('Status（已选，当前批次缺失）'))
        ?.querySelector('input')?.checked,
    ).toBe(true);
  });

  it('应用方案时保留批次中缺失的判重列与必填列', async () => {
    act(() => root.unmount());
    storedValues.set(
      presetStorageKey,
      JSON.stringify([
        {
          id: 'saved-checks',
          name: '保存的检查列',
          createdAt: '2026-12-14T00:00:00.000Z',
          mappings: [],
          recordOptions: {
            keyColumns: ['Name', 'MissingKey'],
            requiredColumns: ['MissingRequired'],
            trimWhitespace: true,
            ignoreCase: false,
            hasHeader: true,
          },
          cleaningRules: [],
        },
      ]),
    );
    root = createRoot(document.querySelector('main')!);
    act(() => root.render(createElement(SheetBatchTool, { busy: false, onClose: vi.fn() })));
    await loadFiles(new File(['Name\nAda\n'], 'people.csv'));

    const preset = document.querySelector<HTMLSelectElement>('[aria-label="表格处理方案"] select')!;
    const savedPreset = preset.querySelector<HTMLOptionElement>('option[value="saved-checks"]')!;
    savedPreset.selected = true;
    act(() => preset.dispatchEvent(new window.Event('change', { bubbles: true })));
    clickButton('应用方案');

    const section = recordCheck();
    expect(section.querySelector('[role="alert"]')?.textContent).toContain('判重列「MissingKey」');
    expect(section.querySelector('[role="alert"]')?.textContent).toContain(
      '必填列「MissingRequired」',
    );
    expect(
      Array.from(section.querySelectorAll('label'))
        .find((label) => label.textContent?.includes('MissingKey（已选，当前批次缺失）'))
        ?.querySelector('input')?.checked,
    ).toBe(true);
    expect(
      Array.from(section.querySelectorAll('label'))
        .find((label) => label.textContent?.includes('MissingRequired（已选，当前批次缺失）'))
        ?.querySelector('input')?.checked,
    ).toBe(true);
  });
});
