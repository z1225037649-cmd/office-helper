// A warning for a specific desktop ET rendering fault. This is not a PDF validator.
// Follow only the classic cross-reference table, flat page tree and single Flate
// content stream emitted by ET. Never scan font, image or attachment streams as text.
const maxPages = 32;
const maxStream = 512 * 1024;
const maxInflated = 2 * 1024 * 1024;

function pageStreams(pdf: string) {
  const start = /startxref\r(\d{1,9})\r%%EOF\s*$/u.exec(pdf.slice(-80));
  if (!start) return;
  const offset = Number(start[1]);
  const header = /^xref\r\n0 (\d{1,5})\r\n/u.exec(pdf.slice(offset, offset + 32));
  if (!header) return;
  const table = offset + header[0].length;
  const count = Number(header[1]);
  const trailer = table + count * 20;
  const root = /^trailer<<\/Size (\d+) \/Root (\d+) 0 R /u.exec(pdf.slice(trailer, trailer + 96));
  if (!root || Number(root[1]) !== count) return;
  function object(id: string) {
    const position = table + 20 * Number(id);
    if (position >= trailer) return;
    const row = /^(\d{10}) 00000 n\r\n$/u.exec(pdf.slice(position, position + 20));
    if (!row) return;
    const at = Number(row[1]);
    const prefix = `${id} 0 obj\r`;
    if (at < offset && pdf.startsWith(prefix, at)) return at + prefix.length;
  }
  function dictionary(id: string) {
    const at = object(id);
    if (at === undefined) return '';
    return /^(<<[^\r\n]*>>)\rendobj\r/u.exec(pdf.slice(at, at + 8192))?.[1] ?? '';
  }
  const parent = /\/Pages (\d+) 0 R \/Type \/Catalog>>$/u.exec(dictionary(root[2]!));
  if (!parent) return;
  const pages = /^<<\/Count (\d+) \/Kids \[([\d R]+)\] \/Type \/Pages>>$/u.exec(
    dictionary(parent[1]!),
  );
  if (!pages || Number(pages[1]) > maxPages) return;
  if (!/^(?:\d+ 0 R ?)+$/u.test(pages[2]!)) return;
  const ids = pages[2]!
    .split(' 0 R')
    .slice(0, -1)
    .map((id) => id.trim());
  if (ids.length !== Number(pages[1])) return;
  const streams: string[] = [];
  let total = 0;
  for (const id of ids) {
    const page = dictionary(id);
    const content = /^<<\/Contents (\d+) 0 R /u.exec(page);
    if (!content || !page.endsWith('/Type /Page>>')) return;
    const at = object(content[1]!);
    if (at === undefined) return;
    const stream = /^<<\/Filter \/FlateDecode \/Length (\d+)>>\r\nstream\r\n/u.exec(
      pdf.slice(at, at + 96),
    );
    if (!stream) return;
    const length = Number(stream[1]);
    const from = at + stream[0].length;
    total += length;
    if (
      !length ||
      total > maxStream ||
      from + length >= offset ||
      !pdf.startsWith('\r\nendstream\rendobj', from + length)
    )
      return;
    streams.push(pdf.slice(from, from + length));
  }
  return streams;
}

async function decode(compressed: string, budget: number) {
  const bytes = new Uint8Array(compressed.length);
  for (let i = 0; i < bytes.length; i++) bytes[i] = compressed.charCodeAt(i);
  const reader = new Blob([bytes])
    .stream()
    .pipeThrough(new DecompressionStream('deflate'))
    .getReader();
  const decoder = new TextDecoder('latin1');
  let commands = '';
  for (;;) {
    const { done, value } = await reader.read();
    if (done) return commands;
    if (commands.length + value.length > budget) {
      await reader.cancel();
      return;
    }
    commands += decoder.decode(value);
  }
}

// ET sometimes draws an entire string but clips most of its last glyph. Only
// estimate the advance for a complete horizontal run of near-em single glyphs.
function lastGlyphAtEdge(
  commands: string,
  at: number,
  size: number,
  scale: number,
  available: number,
): boolean {
  const advance = / ([\d.]+) -?0 TD<[\dA-Fa-f]{4}>Tj/uy;
  let steps = 0;
  while (true) {
    advance.lastIndex = at;
    const match = advance.exec(commands);
    if (!match) break;
    const dx = Number(match[1]);
    if (!(dx >= 0.95 * size && dx <= 1.05 * size)) return false;
    available -= scale * dx;
    at = advance.lastIndex;
    steps++;
  }
  return (
    steps >= 4 &&
    available > 0 &&
    available < 0.4 * size * scale &&
    commands.startsWith('\nET\r', at)
  );
}

// ET uses a separate cell clip followed by a font size and an axis-aligned text
// matrix. Its page transform puts the origin at the top, with y increasing down.
function repeatedClipping(commands: string) {
  const rows = new Set<number>();
  const narrowRows = new Map<number, Set<number>>();
  let cells = 0;
  let short = 0;
  let edge = false;
  const cell =
    /\rq\r([\d.]+) ([\d.]+) ([\d.]+) ([\d.]+) re\rW\* n\r[\d.]+ w\r\d+ M\r\d+ J\r\d+ j\r[\d. ]+ RG\rq\rBT\r[\d. ]+ rg\r\/FT\d+ ([\d.]+) Tf\r\/GS\d+ gs\r([\d.]+) 0 0 -([\d.]+) ([\d.]+) ([\d.]+) Tm\r<([\dA-Fa-f]+)>Tj/gu;
  for (const match of commands.matchAll(cell)) {
    const [, x, y, width, height, size, scaleX, scaleY, start, baseline, glyph] = match;
    const em = Number(size) * Number(scaleY);
    if (!Number.isFinite(em) || em <= 0 || !(Number(height) > 0)) continue;
    cells++;
    if (Number(height) < em * 0.75) {
      short++;
      rows.add(Number(y));
    }
    // Some single-row sheets shrink to one glyph per cell. The first baseline
    // is then above its clip even when the row is taller than the font. Require
    // distinct narrow columns in the same row to rule out an isolated superscript.
    if (
      Number(width) > 0 &&
      Number(width) <= Number(size) * Number(scaleX) &&
      Number(y) - Number(baseline) > em * 0.2
    ) {
      const columns = narrowRows.get(Number(y)) ?? new Set<number>();
      columns.add(Number(x));
      narrowRows.set(Number(y), columns);
      if (columns.size >= 3) return 'narrow';
    }
    if (!edge && glyph?.length === 4 && Number(start) >= Number(x)) {
      edge = lastGlyphAtEdge(
        commands,
        match.index + match[0].length,
        Number(size),
        Number(scaleX),
        Number(x) + Number(width) - Number(start),
      );
    }
  }
  if (rows.size >= 2 && short >= 4 && short * 2 > cells) return 'short';
  if (edge) return 'edge';
}

async function inspectStreams(streams: string[]): Promise<string | undefined> {
  let edgeWarning: string | undefined;
  try {
    let budget = maxInflated;
    for (const [index, stream] of streams.entries()) {
      const commands = await decode(stream, budget);
      if (commands === undefined) break;
      budget -= commands.length;
      const issue = repeatedClipping(commands);
      if (issue === 'narrow')
        return `第 ${index + 1} 页有多列文字超出单元格显示区域，可能只剩几个字符。请保留首次导出件，核对这页各列的文字是否完整。`;
      if (issue === 'short')
        return `第 ${index + 1} 页有多行文字的显示区域过小，可能发生裁切。请保留首次导出件，逐页核对表头、正文和末行。`;
      if (issue === 'edge' && !edgeWarning)
        edgeWarning = `第 ${index + 1} 页有文字紧贴单元格右边界，末字可能被裁切。请保留首次导出件，放大对照原表核对各列末字。`;
    }
  } catch {
    // Host versions without streaming decompression still require visual review.
  }
  return edgeWarning;
}

/** No match does not establish legibility. Skip the async gap for unrelated formats. */
export function wpsSheetPdfClipWarning(pdf: string) {
  if (typeof DecompressionStream !== 'function') return;
  const streams = pageStreams(pdf);
  if (streams?.length) return inspectStreams(streams);
}
