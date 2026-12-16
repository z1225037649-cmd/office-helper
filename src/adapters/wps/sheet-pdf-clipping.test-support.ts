import { deflateSync } from 'node:zlib';

// Build a byte-addressed ET-style page tree. A non-page stream always contains
// clipped text so that a broad search of embedded objects fails the control.
export function etCells(heights: number[], scale = 1) {
  return heights
    .map(
      (h, i) =>
        `\rq\r${10 + (i % 2) * 70} ${10 + Math.floor(i / 2) * 40} 66 ${h} re\rW* n\r1 w\r10 M\r0 J\r0 j\r0 0 0 RG\rq\rBT\r0 0 0 rg\r/FT1 12 Tf\r/GS1 gs\r1 0 0 -${scale} 10 15 Tm\r<4E00>Tj\rET\rQ\rQ`,
    )
    .join('');
}

export function etPdf(...pages: string[]) {
  const stream = (text: string) => {
    const data = deflateSync(text).toString('latin1');
    return `<</Filter /FlateDecode /Length ${data.length}>>\r\nstream\r\n${data}\r\nendstream`;
  };
  const objects = [
    '<</Pages 2 0 R /Type /Catalog>>',
    `<</Count ${pages.length} /Kids [${pages.map((_, i) => `${3 + i * 2} 0 R`).join(' ')}] /Type /Pages>>`,
    ...pages.flatMap((p, i) => [
      `<</Contents ${4 + i * 2} 0 R /Parent 2 0 R /Type /Page>>`,
      stream(p),
    ]),
    stream(etCells([4, 4, 4, 4])),
  ];
  let pdf = '%PDF-1.7\r';
  let xref = `xref\r\n0 ${objects.length + 1}\r\n0000000000 65535 f\r\n`;
  for (const [i, body] of objects.entries()) {
    xref += `${String(pdf.length).padStart(10, '0')} 00000 n\r\n`;
    pdf += `${i + 1} 0 obj\r${body}\rendobj\r`;
  }
  return `${pdf}${xref}trailer<</Size ${objects.length + 1} /Root 1 0 R >>\rstartxref\r${pdf.length}\r%%EOF\r`;
}
