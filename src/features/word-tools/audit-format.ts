import { all, attr, child, children, W, type WordDocument } from './package';

export const missing = '无法确定（需复核）';
const scripts = ['eastAsia', 'ascii', 'hAnsi', 'cs'] as const;
const indentKeys = [
  'firstLine',
  'firstLineChars',
  'hanging',
  'hangingChars',
  'left',
  'right',
  'start',
  'end',
] as const;
type RunFormat = Partial<Record<(typeof scripts)[number] | 'size', string>>;
type ParagraphFormat = Partial<
  Record<(typeof indentKeys)[number] | 'alignment' | 'line' | 'rule', string>
>;
type StyleType = 'paragraph' | 'character';
interface Format {
  paragraph: ParagraphFormat;
  run: RunFormat;
}

function unknown<T extends string>(keys: readonly T[]) {
  return Object.fromEntries(keys.map((key) => [key, missing])) as Record<T, string>;
}
const broken: Format = {
  paragraph: unknown([...indentKeys, 'alignment', 'line', 'rule']),
  run: unknown([...scripts, 'size']),
};

function positive(value: string) {
  return /^\d+$/u.test(value) && Number.isSafeInteger(Number(value)) && Number(value) > 0
    ? String(Number(value))
    : missing;
}

function runProperties(props?: Element) {
  const result: RunFormat = {};
  const fonts = child(props, 'rFonts');
  if (fonts)
    for (const script of scripts) {
      if (
        fonts.hasAttributeNS(W, script + 'Theme') ||
        (script === 'cs' && fonts.hasAttributeNS(W, 'cstheme'))
      )
        result[script] = missing;
      else if (fonts.hasAttributeNS(W, script))
        result[script] = attr(fonts, script).trim() || missing;
    }
  const size = child(props, 'sz');
  if (size) result.size = positive(attr(size));
  return result;
}

function paragraphProperties(props?: Element) {
  const result: ParagraphFormat = {};
  const alignment = child(props, 'jc');
  if (alignment)
    result.alignment = ['left', 'right', 'center', 'both'].includes(attr(alignment))
      ? attr(alignment)
      : missing;
  const spacing = child(props, 'spacing');
  if (spacing?.hasAttributeNS(W, 'line')) result.line = positive(attr(spacing, 'line'));
  if (spacing?.hasAttributeNS(W, 'lineRule')) {
    const rule = attr(spacing, 'lineRule');
    result.rule = ['auto', 'exact', 'atLeast'].includes(rule) ? rule : missing;
  }
  const indent = child(props, 'ind');
  if (indent)
    for (const key of indentKeys) {
      if (indent.hasAttributeNS(W, key))
        result[key] = /^-?\d+$/u.test(attr(indent, key)) ? attr(indent, key) : missing;
    }
  return result;
}

export function auditFormat(doc: WordDocument) {
  const styles = new Map<string, Element | undefined>();
  const defaults = new Map<string, string>();
  const root = doc.stylesRoot;
  if (root)
    for (const style of children(root, 'style')) {
      const id = attr(style, 'styleId');
      const type = attr(style, 'type');
      if (id) styles.set(id, styles.has(id) ? undefined : style);
      if (['1', 'true', 'on'].includes(attr(style, 'default')))
        defaults.set(type, defaults.has(type) ? '' : id);
    }
  const base = child(root, 'docDefaults');
  const paragraphDefault = paragraphProperties(child(child(base, 'pPrDefault'), 'pPr'));
  const runDefault = runProperties(child(child(base, 'rPrDefault'), 'rPr'));
  const cache = new Map<string, Format>();
  function resolve(type: StyleType, reference?: Element): Format {
    let id = reference ? attr(reference) : defaults.get(type);
    if (id === undefined) return { paragraph: {}, run: {} };
    const key = type + ':' + id;
    const cached = cache.get(key);
    if (cached) return cached;
    const seen = new Set<string>();
    const chain: Element[] = [];
    while (true) {
      const style = styles.get(id);
      if (!style || attr(style, 'type') !== type || seen.has(id) || seen.size >= 128) {
        cache.set(key, broken);
        return broken;
      }
      seen.add(id);
      chain.push(style);
      const parent = child(style, 'basedOn');
      if (!parent) break;
      id = attr(parent);
    }
    const format: Format = { paragraph: {}, run: {} };
    for (const style of chain.reverse()) {
      if (type === 'paragraph')
        Object.assign(format.paragraph, paragraphProperties(child(style, 'pPr')));
      Object.assign(format.run, runProperties(child(style, 'rPr')));
    }
    cache.set(key, format);
    return format;
  }

  return (node: Element) => {
    const props = child(node, 'pPr');
    const style = resolve('paragraph', child(props, 'pStyle'));
    const paragraph = { ...paragraphDefault, ...style.paragraph, ...paragraphProperties(props) };
    const runs = all(node, 'r')
      .filter((run) => all(run, 't').some((text) => text.textContent))
      .map((run) => {
        const direct = child(run, 'rPr');
        const character = resolve('character', child(direct, 'rStyle'));
        return { ...runDefault, ...style.run, ...character.run, ...runProperties(direct) };
      });
    const lineSpacing =
      paragraph.line && paragraph.line !== missing && paragraph.rule !== missing
        ? (paragraph.rule ?? 'auto') + ':' + paragraph.line
        : missing;
    const indent = indentKeys.some((key) => paragraph[key] === missing)
      ? missing
      : indentKeys
          .filter((key) => paragraph[key])
          .map((key) => key + '=' + paragraph[key])
          .join('，');
    return {
      runs,
      lineSpacing,
      alignment: paragraph.alignment ?? missing,
      indent: indent || missing,
    };
  };
}
export type AuditFormat = ReturnType<ReturnType<typeof auditFormat>>;
