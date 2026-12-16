const horizontal = /[ \t\u00a0\u3000]/u;
const han = /\p{Script=Han}/u;
const punctuation = new Map([
  [',', '，'],
  [';', '；'],
  [':', '：'],
  ['!', '！'],
  ['?', '？'],
]);

/** One output chunk per original UTF-16 code unit keeps run boundaries stable. */
export function normalizePunctuationAndWhitespace(original: string) {
  const chunks = original.split('');
  const protectedAt = new Uint8Array(original.length);
  const tokens =
    /(?:[a-z][a-z\d+.-]*:\/\/|www\.)[^\s<>【】「」，。！？；：]+|[\w.!#$%&'*+\/=?^\x60{|}~-]+@[\w-]+(?:\.[\w-]+)+|[A-Za-z]:[\\/][^\s<>]+/giu;
  for (const match of original.matchAll(tokens))
    protectedAt.fill(1, match.index, match.index + match[0].length);
  const leftContext = new Uint8Array(original.length);
  const rightContext = new Uint8Array(original.length);
  for (const [context, direction] of [
    [leftContext, 1],
    [rightContext, -1],
  ] as const) {
    let nearbyHan = false;
    for (
      let at = direction > 0 ? 0 : original.length - 1;
      at >= 0 && at < original.length;
      at += direction
    ) {
      context[at] = Number(nearbyHan);
      const char = original[at]!;
      if (!horizontal.test(char) && !/[,;:!?，；：！？]/u.test(char)) nearbyHan = han.test(char);
    }
  }
  for (let at = 0; at < chunks.length; at++) {
    const replacement = punctuation.get(original[at]!);
    if (!protectedAt[at] && replacement && (leftContext[at] || rightContext[at]))
      chunks[at] = replacement;
  }
  const normalized = chunks.join('');
  for (const match of normalized.matchAll(/[ \t\u00a0\u3000]+/gu)) {
    const start = match.index;
    const end = start + match[0].length;
    if (protectedAt.slice(start, end).some(Boolean)) continue;
    const before = normalized[start - 1] ?? '';
    const after = normalized[end] ?? '';
    const chineseGap = han.test(before) && han.test(after);
    const beforePunctuation = /[，。；：！？、）】》]/u.test(after);
    const edge =
      (!before && han.test(after)) || (!after && /[\p{Script=Han}，。；：！？]/u.test(before));
    if (chineseGap || beforePunctuation || edge)
      for (let at = start; at < end; at++) chunks[at] = '';
  }
  return { text: chunks.join(''), chunks };
}
