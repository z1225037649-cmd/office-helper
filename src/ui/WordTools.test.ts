import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it } from 'vitest';
import { tools } from '../features/word-tools';
import { WordTools } from './WordTools';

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
