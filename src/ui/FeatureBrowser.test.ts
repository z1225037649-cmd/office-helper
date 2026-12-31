import { readFileSync } from 'node:fs';
import { parseHTML } from 'linkedom';
import { act, createElement } from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { features } from '../features';
import { readPinnedFeatureIds } from '../services/pinned-features';
import { FeatureBrowser } from './FeatureBrowser';

describe('常用功能管理', () => {
  let root: Root;
  const onPrepare = vi.fn();

  beforeEach(() => {
    const window = parseHTML('<html><head></head><body><main></main></body></html>');
    const values = new Map<string, string>();
    vi.stubGlobal('window', window);
    vi.stubGlobal('document', window.document);
    vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
    vi.stubGlobal('localStorage', {
      getItem: (key: string) => values.get(key) ?? null,
      setItem: (key: string, value: string) => values.set(key, value),
    });
    onPrepare.mockClear();
    root = createRoot(document.querySelector('main')!);
  });

  afterEach(() => {
    act(() => root.unmount());
    vi.unstubAllGlobals();
  });

  function render(kind: 'sheet' | 'text', unavailable: string[] = []) {
    act(() => {
      root.render(
        createElement(FeatureBrowser, {
          features: features.filter((feature) => feature.kinds.includes(kind)),
          busy: false,
          unavailableReason: (feature) =>
            unavailable.includes(feature.id) ? '宿主不支持' : undefined,
          onPrepare,
          onOpenBatchTool: vi.fn(),
        }),
      );
    });
    document.querySelector('details')!.open = true;
  }

  function clickStar(area: 'feature-catalog' | 'quick-features', label: string) {
    const button = document.querySelector<HTMLButtonElement>(`.${area} [aria-label="${label}"]`);
    expect(button).toBeTruthy();
    act(() => button!.click());
  }

  function quickLabels() {
    return Array.from(document.querySelectorAll('.quick-feature'), (item) => item.textContent);
  }

  it('按宿主显示四个快捷操作，点击后进入原有准备流程', () => {
    render('text');
    expect(quickLabels()).toEqual(['清理标点与空格', '调整字号', '设置行距', '查看选区']);
    act(() => document.querySelector<HTMLButtonElement>('.quick-feature')!.click());
    expect(onPrepare).toHaveBeenCalledWith('text.cleanPunctuation');
    render('sheet');
    expect(quickLabels()).toEqual(['文本金额转数值', '当前格写公式', '计算合计', '查看选区']);
    act(() => document.querySelector<HTMLButtonElement>('.quick-feature')!.click());
    expect(onPrepare).toHaveBeenLastCalledWith('sheet.cleanValues');
  });

  it('跳过当前不可用的固定项与默认项，恢复能力后保留原固定顺序', () => {
    render('sheet');
    clickStar('feature-catalog', '固定到常用功能：打印前检查');
    render('sheet', ['sheet.print', 'sheet.writeFormula']);
    expect(quickLabels()).toHaveLength(4);
    expect(quickLabels()).not.toContain('打印前检查');
    expect(quickLabels()).not.toContain('当前格写公式');
    const print = document.querySelector('.catalog-item[aria-label="打印前检查"]');
    expect(print?.getAttribute('title')).toBe('宿主不支持');
    render('sheet');
    expect(quickLabels()[0]).toBe('打印前检查');
  });

  it('固定五项后只显示前四项，可在目录中取消第五项', () => {
    render('sheet');
    const labels = ['计算合计', '计算平均值', '自动调整列宽', '单元格自动换行', '打印前检查'];
    for (const label of labels) clickStar('feature-catalog', `固定到常用功能：${label}`);
    expect(quickLabels()).toEqual(labels.slice(0, 4));
    expect(document.querySelector('[role="status"]')?.textContent).toContain(
      '已固定 5 项，这里显示前 4 项。展开“全部功能”，点击实心星号可取消固定。',
    );
    expect(readPinnedFeatureIds(localStorage)).toContain('sheet.print');
    clickStar('feature-catalog', '从常用功能移除：打印前检查');
    expect(document.querySelector('[role="status"]')).toBeNull();
    expect(readPinnedFeatureIds(localStorage)).not.toContain('sheet.print');
    expect(quickLabels()).toEqual(labels.slice(0, 4));
    expect(onPrepare).not.toHaveBeenCalled();
  });

  it('切换类型只统计当前可见的固定项，取消首项后第五项自动补入', () => {
    render('sheet');
    for (const label of [
      '计算合计',
      '计算平均值',
      '自动调整列宽',
      '单元格自动换行',
      '打印前检查',
    ]) {
      clickStar('feature-catalog', `固定到常用功能：${label}`);
    }
    render('text');
    expect(document.querySelector('[role="status"]')).toBeNull();
    expect(quickLabels()).not.toContain('计算合计');
    render('sheet');
    expect(document.querySelector('[role="status"]')?.textContent).toContain('已固定 5 项');
    clickStar('quick-features', '从常用功能移除：计算合计');
    expect(quickLabels()).toEqual(['计算平均值', '自动调整列宽', '单元格自动换行', '打印前检查']);
    expect(document.querySelector('[role="status"]')).toBeNull();
  });

  it('窄窗采用单列布局，常用区和目录里的星号都保留 44 × 44 点击目标', () => {
    render('sheet');
    const style = document.createElement('style');
    style.textContent = readFileSync(new URL('./styles.css', import.meta.url), 'utf8');
    document.head.append(style);
    const rules = Array.from(style.sheet!.cssRules);
    const narrow = rules.find(
      (rule): rule is CSSMediaRule =>
        'media' in rule && (rule as CSSMediaRule).media.mediaText === '(max-width: 380px)',
    );
    const layout = Array.from(narrow!.cssRules).find(
      (rule): rule is CSSStyleRule =>
        'selectorText' in rule && rule.selectorText === '.quick-features',
    );
    expect(layout?.style.getPropertyValue('grid-template-columns')).toBe('minmax(0, 1fr)');
    const star = rules.find(
      (rule): rule is CSSStyleRule =>
        'selectorText' in rule && rule.selectorText === '.feature-pin-button',
    );
    expect(star?.style.width).toBe('44px');
    expect(star?.style.getPropertyValue('min-height')).toBe('44px');
    expect(star?.style.getPropertyValue('flex-shrink')).toBe('0');
    for (const area of ['.quick-features', '.feature-catalog']) {
      expect(document.querySelector(`${area} ${star!.selectorText}`)).toBeTruthy();
    }
  });
});
