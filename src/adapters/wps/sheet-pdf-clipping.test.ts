import { expect, it } from 'vitest';
import { wpsSheetPdfClipWarning } from './sheet-pdf-clipping';
import { etCells, etPdf } from './sheet-pdf-clipping.test-support';

const clipped = etCells([7.8, 7.8, 7.8, 7.8]);

it('提示横向等宽文字末字疑似被裁切，保留后页严重缺字的优先级', async () => {
  // Observed WPS selection export. The text layer still contains the last glyph.
  const row =
    '\rq\r201.96 90.227 50.277 11.985 re\rW* n\r0.042 w\r2 M\r2 J\r2 j\r0 0 0 RG\rq\rBT\r0 0 0 rg\r/FT8 220 Tf\r/GS13 gs\r0.042 0 0 -0.042 203.532 99.875 Tm\r<253F>Tj 216 -0 TD<0E9B>Tj 216 -0 TD<3684>Tj 216 -0 TD<332B>Tj 216 -0 TD<1BE9>Tj 216 -0 TD<153F>Tj\nET\rQ\rQ';
  const wide = row.replace('50.277', '57.277');
  const fullBook = row.replaceAll('216 -0', '221 -0');
  expect(await wpsSheetPdfClipWarning(etPdf(wide, row))).toMatch(/第 2 页.*末字.*裁切/u);
  expect(await wpsSheetPdfClipWarning(etPdf(fullBook))).toMatch(/第 1 页.*末字/u);
  expect(await wpsSheetPdfClipWarning(etPdf(row, clipped))).toContain('第 2 页有多行');
  const variableWidth = row.replace('216 -0', '180 -0').replace('50.277', '48.765');
  const lineBreak = row.replace('216 -0', '216 -220');
  const mixedCodes = row.replace('<0E9B>', '<0E9B0000>');
  const newMatrix = row.replace('216 -0 TD', '0.042 0 0 -0.042 212.604 99.875 Tm');
  expect(
    await wpsSheetPdfClipWarning(etPdf(wide, variableWidth, lineBreak, mixedCodes, newMatrix)),
  ).toBeUndefined();
});

it('识别整簿打印副本中单行多列基线越界，排除正常窄列和单格重复绘制', async () => {
  const narrow = (x: number, baseline: number) =>
    `\rq\r${x} 72.25 10.7 14.4 re\rW* n\r0.05 w\r2 M\r2 J\r2 j\r0 0 0 RG\rq\rBT\r0 0 0 rg\r/FT8 220 Tf\r/GS13 gs\r0.05 0 0 -0.05 ${x + 1.8} ${baseline} Tm\r<004B>Tj\rET\rQ\rQ`;
  const row = (baseline: number) => [54.35, 65.15, 75.95].map((x) => narrow(x, baseline)).join('');
  const normal = row(83.2);
  const clippedRow = row(69.4);
  expect(
    await wpsSheetPdfClipWarning(etPdf(normal, narrow(54.35, 69.4).repeat(3))),
  ).toBeUndefined();
  expect(await wpsSheetPdfClipWarning(etPdf(normal, clippedRow))).toContain('第 2 页有多列');
});

it('按页树顺序定位连续裁切，忽略页面之外的文本流、单行和实际缩小的字体', async () => {
  const normal = etCells([39, 39, 39, 39]);
  const scaled = etCells([7.8, 7.8, 7.8, 7.8], 0.5);
  const oneRow = clipped.replaceAll(' 50 66 ', ' 10 66 ');
  expect(await wpsSheetPdfClipWarning(etPdf(normal, scaled, oneRow))).toBeUndefined();
  expect(await wpsSheetPdfClipWarning(etPdf(normal, scaled, oneRow, clipped))).toContain('第 4 页');
});

it('损坏的索引、无法解压的页面或超出检查预算时不推断后续页面的内容', async () => {
  const pdf = etPdf(clipped);
  expect(wpsSheetPdfClipWarning(pdf.replace(/startxref\r\d+/u, 'startxref\r0'))).toBeUndefined();
  expect(await wpsSheetPdfClipWarning(pdf.replace(/stream\r\n./u, 'stream\r\n!'))).toBeUndefined();
  expect(
    await wpsSheetPdfClipWarning(etPdf(' '.repeat(2 * 1024 * 1024 + 1), clipped)),
  ).toBeUndefined();
  expect(wpsSheetPdfClipWarning(etPdf(...Array<string>(33).fill(clipped)))).toBeUndefined();
});
