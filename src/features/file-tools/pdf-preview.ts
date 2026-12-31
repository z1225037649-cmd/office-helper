export function thumbnailPages(current: number, total: number) {
  const start = Math.max(1, Math.min(current - 1, total - 2));
  return Array.from({ length: Math.min(total, 3) }, (_, index) => start + index);
}

export function stampSlice(width: number, index: number, count: number) {
  if (width < count) throw new Error('印章图片宽度像素不足以切分给 ' + count + ' 页骑缝章。');
  const start = Math.round((index * width) / count);
  const pixels = Math.round(((index + 1) * width) / count) - start;
  return { start, pixels, ratio: pixels / width };
}

export function edgeStampPosition(
  width: number,
  height: number,
  fullWidth: number,
  ratio: number,
  aspect: number,
  edge: 'left' | 'right',
  center: number,
) {
  const drawWidth = fullWidth * ratio;
  const drawHeight = fullWidth * aspect;
  const x = edge === 'left' ? 0 : width - drawWidth;
  const y = Math.max(0, Math.min(height - drawHeight, height * (1 - center) - drawHeight / 2));
  return { x, y, width: drawWidth, height: drawHeight };
}
