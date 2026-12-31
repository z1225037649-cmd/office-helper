import { describe, it, expect } from 'vitest';
import { edgeStampPosition, stampSlice, thumbnailPages } from './pdf-preview';
import { stampPageNumbers } from './layout';

describe('PDF 多页位置核对', () => {
  it('最多预览三页，首尾不越界', () => {
    expect(thumbnailPages(1, 2)).toEqual([1, 2]);
    expect(thumbnailPages(1, 500)).toEqual([1, 2, 3]);
    expect(thumbnailPages(250, 500)).toEqual([249, 250, 251]);
    expect(thumbnailPages(500, 500)).toEqual([498, 499, 500]);
  });
  it('按指定页序切分非整除像素，不重叠且不漏像素', () => {
    const order = stampPageNumbers('4,3,1', 4, 'crossPage');
    expect(stampSlice(10, order.indexOf(4), 3)).toMatchObject({ start: 0, pixels: 3 });
    expect(stampSlice(10, order.indexOf(3), 3)).toMatchObject({ start: 3, pixels: 4 });
    expect(stampSlice(10, order.indexOf(1), 3)).toMatchObject({ start: 7, pixels: 3 });
    expect(() => stampSlice(2, 0, 3)).toThrow('像素不足');
  });
  it('骑缝章贴边并限制上下边界，预览与 PDF 坐标共用尺寸', () => {
    expect(edgeStampPosition(600, 800, 120, 0.25, 0.5, 'right', 0)).toEqual({
      x: 570,
      y: 740,
      width: 30,
      height: 60,
    });
    expect(edgeStampPosition(600, 800, 120, 0.25, 0.5, 'left', 1)).toEqual({
      x: 0,
      y: 0,
      width: 30,
      height: 60,
    });
  });
});
