import { readFileSync } from 'node:fs';
import { parseHTML } from 'linkedom';
import { describe, expect, it } from 'vitest';

describe('助手界面可读性样式契约', () => {
  function stylesheetRules() {
    const { document } = parseHTML('<html><head></head><body></body></html>');
    const style = document.createElement('style');
    style.textContent = readFileSync(new URL('./styles.css', import.meta.url), 'utf8');
    document.head.append(style);
    return Array.from(style.sheet!.cssRules);
  }

  function styleRule(rules: CSSRule[], selector: string, property?: string) {
    return rules.find(
      (rule): rule is CSSStyleRule =>
        'selectorText' in rule &&
        splitSelectors((rule as CSSStyleRule).selectorText).includes(selector) &&
        (!property || !!(rule as CSSStyleRule).style.getPropertyValue(property)),
    );
  }

  function splitSelectors(selectorText: string) {
    const selectors: string[] = [];
    let depth = 0;
    let start = 0;
    for (let index = 0; index < selectorText.length; index += 1) {
      const character = selectorText[index];
      if (character === '(') depth += 1;
      if (character === ')') depth -= 1;
      if (character === ',' && depth === 0) {
        selectors.push(selectorText.slice(start, index).trim());
        start = index + 1;
      }
    }
    selectors.push(selectorText.slice(start).trim());
    return selectors;
  }

  function mediaRule(rules: CSSRule[], mediaText: string) {
    return rules.find(
      (rule): rule is CSSMediaRule =>
        'media' in rule && (rule as CSSMediaRule).media.mediaText === mediaText,
    );
  }

  it('uses 18px body copy and keeps actual feature panels readable', () => {
    const rules = stylesheetRules();
    const root = styleRule(rules, ':root');

    expect(root?.style.getPropertyValue('--body-copy-size')).toBe('18px');
    expect(root?.style.getPropertyValue('font-size')).toBe('var(--body-copy-size)');
    for (const selector of [
      '.assistant-body .sheet-batch-tool',
      '.assistant-body .sheet-reconcile',
      '.assistant-body .document-template-tool',
      '.assistant-body .workflow-controls',
    ]) {
      expect(styleRule(rules, selector, 'font-size')?.style.getPropertyValue('font-size')).toBe(
        'var(--body-copy-size)',
      );
    }
    expect(
      styleRule(
        rules,
        '.assistant-body .sheet-batch-heading p',
        'font-size',
      )?.style.getPropertyValue('font-size'),
    ).toBe('var(--body-copy-size)');
    expect(
      styleRule(
        rules,
        '.assistant-body .document-template-tool li details > p',
        'font-size',
      )?.style.getPropertyValue('font-size'),
    ).toBe('14px');
    expect(
      styleRule(
        rules,
        '.large-text .assistant-body .sheet-batch-tool',
        'font-size',
      )?.style.getPropertyValue('font-size'),
    ).toBe('20px');
    expect(
      styleRule(
        rules,
        '.large-text .assistant-body .document-template-tool li details > p',
        'font-size',
      )?.style.getPropertyValue('font-size'),
    ).toBe('16px');
    expect(
      styleRule(
        rules,
        '.assistant-body .sheet-batch-tool .sheet-batch-table-wrap table',
        'font-size',
      )?.style.getPropertyValue('font-size'),
    ).toBe('16px');
    expect(
      styleRule(
        rules,
        '.large-text .assistant-body .sheet-batch-tool .sheet-batch-table-wrap table',
        'font-size',
      )?.style.getPropertyValue('font-size'),
    ).toBe('18px');
  });

  it('keeps common actions and form controls at least 44px high', () => {
    const rules = stylesheetRules();

    expect(
      styleRule(rules, '.assistant-body .quick-feature', 'min-height')?.style.getPropertyValue(
        'min-height',
      ),
    ).toBe('56px');
    for (const selector of [
      '.assistant-body .feature-search input',
      '.assistant-body .primary-button',
      '.assistant-body .feature-form button',
    ]) {
      expect(styleRule(rules, selector, 'min-height')?.style.getPropertyValue('min-height')).toBe(
        '44px',
      );
    }
    expect(
      rules
        .find(
          (rule): rule is CSSStyleRule =>
            'selectorText' in rule &&
            (rule as CSSStyleRule).selectorText.includes(
              '.assistant-body .feature-form :is(input:not(',
            ) &&
            !!(rule as CSSStyleRule).style.getPropertyValue('font-size'),
        )
        ?.style.getPropertyValue('font-size'),
    ).toBe('18px');
  });

  it('preserves the narrow layouts and native task-pane width', () => {
    const rules = stylesheetRules();
    const at800 = mediaRule(rules, '(max-width: 800px)');
    const at380 = mediaRule(rules, '(max-width: 380px)');
    const narrowLayout = styleRule(Array.from(at800!.cssRules), '.app-layout');
    const narrowQuickFeatures = styleRule(Array.from(at380!.cssRules), '.quick-features');
    const nativeLayout = styleRule(rules, '.native-mode .app-layout');

    expect(narrowLayout?.style.getPropertyValue('grid-template-columns')).toBe('1fr');
    expect(narrowQuickFeatures?.style.getPropertyValue('grid-template-columns')).toBe(
      'minmax(0, 1fr)',
    );
    expect(nativeLayout?.style.getPropertyValue('max-width')).toBe('480px');
  });
});
