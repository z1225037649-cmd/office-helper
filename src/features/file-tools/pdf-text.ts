import {
  beginText,
  endText,
  PDFHexString,
  type PDFPage,
  type PDFRef,
  popGraphicsState,
  pushGraphicsState,
  setFontAndSize,
  setTextMatrix,
  setTextRenderingMode,
  showText,
  TextRenderingMode,
} from 'pdf-lib';

export interface PrintedLine {
  text: string;
  x: number;
  baseline: number;
}

function hexByte(value: number) {
  return value.toString(16).padStart(2, '0');
}

function unicodeMap(characters: string[]) {
  const mappings = characters.map((character, index) => {
    // ToUnicode destinations use UTF-16BE without the byte-order mark.
    const unicode = PDFHexString.fromText(character).asString().slice(4);
    return `<${hexByte(index + 1)}> <${unicode}>`;
  });
  const blocks: string[] = [];
  for (let i = 0; i < mappings.length; i += 100) {
    const block = mappings.slice(i, i + 100);
    blocks.push(`${block.length} beginbfchar\n${block.join('\n')}\nendbfchar`);
  }
  return `/CIDInit /ProcSet findresource begin
12 dict begin
begincmap
/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def
/CMapName /OfficeHelper-UCS def
/CMapType 2 def
1 begincodespacerange
<01> <ff>
endcodespacerange
${blocks.join('\n')}
endcmap
CMapName currentdict /CMap defineresource pop
end
end`;
}

/** The canvas already supplies the visible glyphs. A Type 3 font with empty glyph
 * programs adds selectable Unicode text without depending on installed PDF fonts. */
function registerFont(page: PDFPage, characters: string[], widths: number[]) {
  const { context } = page.doc;
  const programs = new Map<number, PDFRef>();
  const glyphs: Record<string, PDFRef> = {};
  widths.forEach((width, index) => {
    let ref = programs.get(width);
    if (!ref) {
      ref = context.register(context.stream(`${width} 0 0 -200 ${width} 800 d1\n`));
      programs.set(width, ref);
    }
    glyphs[`glyph${index + 1}`] = ref;
  });
  const font = context.obj({
    Type: 'Font',
    Subtype: 'Type3',
    FontBBox: [0, -200, Math.max(...widths), 800],
    FontMatrix: [0.001, 0, 0, 0.001, 0, 0],
    CharProcs: glyphs,
    Encoding: { Type: 'Encoding', Differences: [1, ...Object.keys(glyphs)] },
    FirstChar: 1,
    LastChar: characters.length,
    Widths: widths,
    Resources: {},
    ToUnicode: context.register(context.flateStream(unicodeMap(characters))),
  });
  return page.node.newFontDictionary('Text', context.register(font));
}

export function addPdfText(
  placement: { page: PDFPage; scale: number; left: number; top: number },
  lines: PrintedLine[],
  measure: (text: string) => number,
  fontSize: number,
) {
  const { page, scale, left, top } = placement;
  const codes = new Map<string, number>();
  const runs: { x: number; baseline: number; hex: string }[] = [];
  const flush = () => {
    if (!runs.length) return;
    const characters = [...codes.keys()];
    const widths = characters.map((char) => Math.round((1000 * measure(char)) / fontSize));
    const font = registerFont(page, characters, widths);
    page.pushOperators(setFontAndSize(font, fontSize * scale));
    for (const { x, baseline, hex } of runs) {
      page.pushOperators(
        setTextMatrix(1, 0, 0, 1, left + x * scale, top - baseline * scale),
        showText(PDFHexString.of(hex)),
      );
    }
    codes.clear();
    runs.length = 0;
  };
  page.pushOperators(
    pushGraphicsState(),
    beginText(),
    setTextRenderingMode(TextRenderingMode.Invisible),
  );
  for (const line of lines) {
    let x = line.x;
    let text = '';
    let hex = '';
    for (const char of line.text) {
      // Simple fonts have one-byte codes. Keep surrogate pairs together at subset boundaries.
      if (codes.size === 255 && !codes.has(char)) {
        if (hex) runs.push({ x, baseline: line.baseline, hex });
        flush();
        x += measure(text);
        text = '';
        hex = '';
      }
      if (!codes.has(char)) codes.set(char, codes.size + 1);
      text += char;
      hex += hexByte(codes.get(char)!);
    }
    if (hex) runs.push({ x, baseline: line.baseline, hex });
  }
  flush();
  page.pushOperators(endText(), popGraphicsState());
}
