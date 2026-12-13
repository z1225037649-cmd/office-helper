import type { ChartKind, ChartPoint } from './statistics';

export interface GroupChart {
  kind: ChartKind;
  title: string;
  points: readonly ChartPoint[];
}

/** Draw at double resolution so the preview and the PNG share the same labels and scale. */
export function drawGroupChart(canvas: HTMLCanvasElement, { kind, title, points }: GroupChart) {
  const context = canvas.getContext('2d');
  if (!context) throw new TypeError('当前窗口无法绘制图表，请下载统计明细。');
  const width = kind === 'pie' ? 640 : Math.max(400, points.length * 104 + 40);
  const height = kind === 'pie' ? Math.max(360, points.length * 30 + 76) : 380;
  canvas.width = width * 2;
  canvas.height = height * 2;
  canvas.style.width = `${width}px`;
  context.scale(2, 2);
  context.fillStyle = 'white';
  context.fillRect(0, 0, width, height);
  context.fillStyle = '#263e35';
  context.font = 'bold 18px sans-serif';
  context.fillText(title, 20, 30, width - 40);
  context.font = '15px sans-serif';
  const values = points.map(({ value }) => value);
  if (kind === 'pie') {
    const total = values.reduce((acc, value) => acc + value, 0);
    let start = -Math.PI / 2;
    const center = height / 2 + 18;
    points.forEach(({ label, value }, index) => {
      const end = start + 2 * Math.PI * (value / total);
      context.fillStyle = `hsl(${(156 + index * 137.5) % 360}, 54%, 40%)`;
      context.beginPath();
      context.moveTo(158, center);
      context.arc(158, center, 132, start, end);
      context.closePath();
      context.fill();
      const y = center + (index - (points.length - 1) / 2) * 30;
      context.fillRect(322, y - 12, 14, 14);
      context.fillStyle = '#263e35';
      context.fillText(`${label}  ${value}  (${((value / total) * 100).toFixed(1)}%)`, 346, y, 276);
      start = end;
    });
    return;
  }
  const high = Math.max(0, ...values);
  const low = Math.min(0, ...values);
  const scale = Math.max(Math.abs(low), high) || 1;
  const y = (number: number) =>
    300 - (222 * (number / scale - low / scale)) / (high / scale - low / scale || 1);
  const stride = (width - 40) / points.length;
  const x = (index: number) => 20 + stride * (index + 0.5);
  context.fillStyle = '#99afa3';
  context.fillRect(16, y(0), width - 32, 1);
  context.strokeStyle = '#22654f';
  context.lineWidth = 3;
  if (kind === 'line') {
    context.beginPath();
    values.forEach((value, index) => context.lineTo(x(index), y(value)));
    context.stroke();
  }
  context.textAlign = 'center';
  points.forEach(({ value, label }, index) => {
    const center = x(index);
    const top = y(value);
    context.fillStyle = '#22654f';
    if (kind === 'bar') context.fillRect(center - 24, top, 48, y(0) - top);
    else {
      context.beginPath();
      context.arc(center, top, 5, 0, Math.PI * 2);
      context.fill();
    }
    context.fillStyle = '#263e35';
    context.fillText(String(value), center, top + (value < 0 ? 22 : -13), stride - 6);
    context.fillText(label, center, 352, stride - 6);
  });
}
