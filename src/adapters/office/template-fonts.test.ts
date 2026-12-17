import { afterEach, describe, expect, it, vi } from 'vitest';
import { OfficeAdapter } from './adapter';

function mockWord(list: unknown[], finalCount = list.length) {
  const isSetSupported = vi.fn(() => true);
  const getCount = vi
    .fn()
    .mockReturnValueOnce({ value: list.length })
    .mockReturnValue({ value: finalCount });
  const getItemAt = vi.fn((index: number) => ({ value: list[index] }));
  const sync = vi.fn(async () => {});
  const run = vi.fn((read) => read({ application: { fontNames: { getCount, getItemAt } }, sync }));
  vi.stubGlobal('Office', { context: { requirements: { isSetSupported } } });
  vi.stubGlobal('Word', { run });
  const host = new OfficeAdapter('text');
  const controller = new AbortController();
  const check = (names: string[]) => host.checkTemplateFonts!(names, controller.signal);
  return { host, check, controller, run, isSetSupported, sync, getItemAt };
}

afterEach(() => vi.unstubAllGlobals());

describe('Word 模板字体列表', () => {
  it('仅按同名匹配，多批读取到最后一项，不返回其他字体名称', async () => {
    const fonts = ['仿宋', ...Array.from({ length: 310 }, (_, i) => `Font ${i}`), '黑体'];
    const { check, sync, isSetSupported } = mockWord(fonts);
    expect(await check(['黑体', '仿宋_GB2312', '仿宋', '仿宋_GB2312'])).toEqual(['仿宋_GB2312']);
    expect(isSetSupported).toHaveBeenCalledWith('WordApiDesktop', '1.4');
    expect(sync.mock.calls.length).toBeGreaterThan(2);
    expect(await check(['黑体', '仿宋'])).toEqual([]);
  });

  it('Excel 不提供入口，Word 不支持时不读列表', async () => {
    const { check, isSetSupported, run } = mockWord([]);
    expect(new OfficeAdapter('sheet').checkTemplateFonts).toBeUndefined();
    isSetSupported.mockReturnValue(false);
    expect(await check(['黑体'])).toBeUndefined();
    expect(run).not.toHaveBeenCalled();
  });

  it.each(
    [[], ['黑体', '黑体'], [null], [' '], ['黑体', undefined], Array(8193).fill('a')].map(
      (list) => ({ list }),
    ),
  )('列表不完整或越界时不能推断缺字 #%#', async ({ list }) => {
    const { check } = mockWord(list);
    expect(await check(['仿宋'])).toBeUndefined();
  });

  it('核对时字体数量改变或同步失败，结果均未知', async () => {
    const { check, sync } = mockWord(['黑体'], 2);
    expect(await check(['黑体'])).toBeUndefined();
    sync.mockRejectedValueOnce(new Error('Office unavailable'));
    expect(await check(['黑体'])).toBeUndefined();
  });

  it.each(['cancel', 'dispose'])('在读取过程中 %s 后不继续枚举', async (action) => {
    const { check, sync, getItemAt, controller, host } = mockWord(['黑体']);
    sync.mockImplementationOnce(async () => {
      if (action === 'cancel') controller.abort();
      else host.dispose();
    });
    expect(await check(['仿宋'])).toBeUndefined();
    expect(getItemAt).not.toHaveBeenCalled();
  });
});
