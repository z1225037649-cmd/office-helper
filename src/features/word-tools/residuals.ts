export interface ResidualMatch {
  text: string;
  startOffset: number;
  endOffset: number;
  kind: 'placeholder' | 'previous-project';
}

export function parseResidualTerms(input: string | readonly string[] = []): string[] {
  const terms = typeof input === 'string' ? input.split(/\r?\n/u) : [...input];
  const result = [...new Set(terms.map((term) => term.trim()).filter(Boolean))];
  if (
    result.length > 30 ||
    result.some((term) => term.length < 2 || term.length > 100 || /[\r\n\p{Cc}]/u.test(term))
  )
    throw new TypeError('旧项目残留词每行填写一项，每项 2–100 字，最多 30 项。');
  return result;
}

/** Literal user terms are never interpreted as executable regular expressions. */
export function scanResidualText(
  text: string,
  previousTerms: readonly string[] = [],
): ResidualMatch[] {
  const terms = parseResidualTerms(previousTerms);
  const results: ResidualMatch[] = [];
  const seen = new Set<string>();
  function add(startOffset: number, value: string, kind: ResidualMatch['kind']) {
    const key = startOffset + ':' + value.length;
    if (seen.has(key)) return;
    if (results.length >= 1000) throw new TypeError('单段残留候选超过 1,000 处，请拆分后核对。');
    seen.add(key);
    results.push({ text: value, startOffset, endOffset: startOffset + value.length, kind });
  }
  const markers =
    /【(?:请)?(?:填写|填入|待填|待补充)[^】\r\n]{0,80}】?|(?:X{2,}|Ｘ{2,}|某某)\s*(?:有限(?:责任)?公司|公司|单位|项目)|待补充|待填写|待完善|\b(?:TODO|TBD)\b/giu;
  for (const match of text.matchAll(markers)) add(match.index, match[0], 'placeholder');
  for (const term of terms)
    for (let at = text.indexOf(term); at >= 0; at = text.indexOf(term, at + term.length))
      add(at, term, 'previous-project');
  return results.sort(
    (left, right) => left.startOffset - right.startOffset || right.endOffset - left.endOffset,
  );
}
