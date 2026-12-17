import { describe, expect, it, vi } from 'vitest';
import { WpsAdapter } from './adapter';
import type { WpsApplication } from './bridge';

function writer(list: unknown[]) {
  const fonts = { Count: list.length, Item: vi.fn((index: number) => list[index - 1]) };
  const app: WpsApplication = { FontNames: fonts };
  const application = vi.fn(() => app);
  const host = new WpsAdapter('text', application);
  const controller = new AbortController();
  const check = (names: string[]) => host.checkTemplateFonts!(names, controller.signal);
  return { host, check, controller, application, fonts };
}

describe('WPS 文字模板字体', () => {
  it('按完整名称核对到最后一项，不把相似字体视为同名，也不重复报告', async () => {
    const { check } = writer([
      '仿宋',
      ...Array.from({ length: 98 }, (_, i) => `Font ${i}`),
      '黑体',
    ]);
    expect(await check(['仿宋', '黑体'])).toEqual([]);
    expect(await check(['黑体', '仿宋_GB2312', '楷体_GB2312', '仿宋_GB2312'])).toEqual([
      '仿宋_GB2312',
      '楷体_GB2312',
    ]);
  });

  it('表格无入口，空请求和已取消的请求不连接宿主', async () => {
    const { check, application, controller } = writer(['黑体']);
    expect(new WpsAdapter('sheet', application).checkTemplateFonts).toBeUndefined();
    expect(await check([])).toEqual([]);
    controller.abort();
    expect(await check(['黑体'])).toBeUndefined();
    expect(application).not.toHaveBeenCalled();
  });

  it.each(
    [[], ['黑体', '黑体'], ['黑体', undefined], [null], ['  '], Array(8193).fill('a')].map(
      (list) => ({ list }),
    ),
  )('列表异常时不能报告存在或缺失 #%#', async ({ list }) => {
    const { check } = writer(list);
    expect(await check(['黑体', '仿宋'])).toBeUndefined();
  });

  it('列表不可用或读取中断时不使用部分结果', async () => {
    const { application, fonts, check } = writer(['黑体', '仿宋']);
    application.mockReturnValueOnce({});
    expect(await check(['黑体'])).toBeUndefined();
    fonts.Item.mockImplementationOnce(() => {
      throw new Error('WPS 连接中断');
    });
    expect(await check(['黑体'])).toBeUndefined();
  });

  it.each(['取消', '断开', '切换宿主', '数量改变'])(
    '分批读取期间%s，停止枚举并丢弃读数',
    async (action) => {
      const list = Array.from({ length: 200 }, (_, i) => `Font ${i}`);
      const { check, controller, host, fonts, application } = writer(list);
      const result = check(['Font 0', '黑体']);
      const firstBatch = fonts.Item.mock.calls.length;
      expect(firstBatch).toBeGreaterThan(0);
      expect(firstBatch).toBeLessThan(list.length);
      if (action === '取消') controller.abort();
      if (action === '断开') host.dispose();
      if (action === '切换宿主') application.mockReturnValue({ FontNames: fonts });
      if (action === '数量改变') fonts.Count++;
      expect(await result).toBeUndefined();
      expect(fonts.Item).toHaveBeenCalledTimes(firstBatch);
    },
  );
});
