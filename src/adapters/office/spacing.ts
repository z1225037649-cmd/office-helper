function spacingContextBody(xml: string): string | undefined {
  if (/<!DOCTYPE|<!ENTITY/i.test(xml)) return undefined;
  const document = xml.match(/<w:document\b[^>]*>([\s\S]*?)<\/w:document>/)?.[1];
  const body = document?.match(/<w:body\b[^>]*>([\s\S]*?)<\/w:body>/)?.[1];
  if (!body || /<w:(?:tbl|sdt|ins|del|pPrChange|moveFrom|moveTo)\b/.test(body)) return undefined;
  return body;
}

/** Context gate only; complete paragraph XML must still prove each spacing rule. */
export function hasSupportedSpacingContext(xml: string): boolean {
  return spacingContextBody(xml) !== undefined;
}

function hasWordRangeBoundary(body: string, paragraphs: readonly RegExpMatchArray[]): boolean {
  const boundary = paragraphs.at(-1)?.[0];
  // Word getOoxml() adds this metadata-only paragraph immediately before the
  // final sectPr. Never treat an arbitrary empty/native paragraph as a marker.
  if (
    !boundary ||
    !/^<w:p(?:\s+(?:w14:paraId|w14:textId|w:rsidR|w:rsidRDefault)="[0-9A-Fa-f]{8}"){4}\s*\/>$/.test(
      boundary,
    )
  )
    return false;
  const metadata = new Map(
    [...boundary.matchAll(/\s+([^=\s]+)="([^"]*)"/g)].map(([, name, value]) => [name, value]),
  );
  if (
    metadata.size !== 4 ||
    metadata.get('w14:textId') !== '77777777' ||
    metadata.get('w:rsidR') !== metadata.get('w:rsidRDefault')
  )
    return false;

  // Establish direct body siblings, with no wrappers or unknown intervening
  // content, rather than dropping every self-closing paragraph from the XML.
  let end = 0;
  for (const paragraph of paragraphs) {
    if (paragraph.index === undefined || body.slice(end, paragraph.index).trim()) return false;
    end = paragraph.index + paragraph[0].length;
  }
  const section = body.slice(end).trim();
  const opening = section.match(/^<w:sectPr(?:\s[^<>]*)?\/?>/)?.[0];
  if (!opening || section.match(/<w:sectPr\b/g)?.length !== 1) return false;
  return opening.endsWith('/>')
    ? section === opening
    : section.endsWith('</w:sectPr>') && section.match(/<\/w:sectPr>/g)?.length === 1;
}

/**
 * Conservative proof of *explicit* multiple line spacing in canonical Word OOXML.
 * This only gates a native property write; it never modifies or reinserts XML.
 * Unknown namespaces, style-inherited rules, tables and revision markup fail closed.
 */
export function explicitMultipleSpacing(xml: string, values: readonly number[]): boolean[] {
  const unsupported = values.map(() => false);
  const body = spacingContextBody(xml);
  if (body === undefined) return unsupported;
  const paragraphs = [...body.matchAll(/<w:p(?:\s[^>]*)?(?:\/>|>[\s\S]*?<\/w:p>)/g)];
  if (
    values.length > 0 &&
    paragraphs.length === values.length + 1 &&
    hasWordRangeBoundary(body, paragraphs)
  )
    paragraphs.pop();
  if (paragraphs.length !== values.length) return unsupported;
  return paragraphs.map(([p], i) => {
    const properties = p.match(/^<w:p\b[^>]*>\s*<w:pPr\b[^>]*>([\s\S]*?)<\/w:pPr>/)?.[1];
    const spacing = properties?.match(/<w:spacing\b[^>]*\/>/g);
    if (spacing?.length !== 1) return false;
    const rule = spacing[0]!.match(/\bw:lineRule="([^"]*)"/)?.[1];
    const line = spacing[0]!.match(/\bw:line="(\d+)"/)?.[1];
    return (
      rule === 'auto' &&
      !!line &&
      Number(line) > 0 &&
      Math.abs(Number(line) / 20 - values[i]!) < 0.001
    );
  });
}
