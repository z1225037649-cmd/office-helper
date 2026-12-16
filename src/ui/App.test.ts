import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it } from 'vitest';
import { MockAdapter } from '../adapters/mock/adapter';
import { createRuntime } from '../app/runtime';
import { App } from './App';

describe('App', () => {
  it('does not render speech input and keeps local image/PDF recognition tools', () => {
    const markup = renderToStaticMarkup(
      createElement(App, {
        runtime: createRuntime(new MockAdapter()),
        onDemoSwitch: () => undefined,
      }),
    );

    expect(markup).not.toMatch(/语音输入|停止录音|下载中文语音包/u);
    expect(markup).toContain('PDF、图片识别与文件处理');
  });
});
