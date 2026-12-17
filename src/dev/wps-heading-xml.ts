/** A read-only comparison. A matching package does not establish native ownership,
 * write eligibility, a working undo mechanism, or the contents of a saved DOCX. */
export interface WpsDocumentXmlReads {
  scope: 'Document.WordOpenXML';
  reads: readonly [string, string];
}

export interface WpsHeadingXmlTarget {
  /** Zero based, in the initial run of direct body paragraphs before any table. */
  paragraphIndex: number;
  /** Complete text, with or without the native final CR. Never pass an excerpt. */
  text: string;
  style: 'Heading1' | 'Heading2' | 'Heading3';
}

/** Only paragraph properties explicitly present on the paragraph. An absent
 * property must stay absent even if the native effective value happens to be zero. */
export interface WpsHeadingDirectFormat {
  pageBreakBefore?: boolean;
  alignment?: 'left' | 'center' | 'right' | 'justify';
  spaceAfter?: number;
}

export type WpsHeadingXmlExpectation =
  { kind: 'apply'; targets: readonly WpsHeadingXmlTarget[] } | { kind: 'restore' };

type PreservationChange = 'references' | 'rowMargins' | 'rowBorders';

export type WpsHeadingXmlComparison =
  | { matches: true; kind: 'apply' | 'restore'; targetCount: number }
  | {
      matches: false;
      changes?: PreservationChange[];
      reason:
        | 'unsupported'
        | 'unstable-before'
        | 'unstable-after'
        | 'invalid-target'
        | 'unexpected-change';
    };

const pkg = 'http://schemas.microsoft.com/office/2006/xmlPackage';
const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const rel = 'http://schemas.openxmlformats.org/package/2006/relationships';
const officeRel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const wordType = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
export const maxWriterXmlLength = 4_000_000;
const maxNodes = 100_000;
const maxDepth = 80;
const maxTargets = 1000;

function check(value: unknown): asserts value {
  if (!value) throw new Error('Unsupported Writer XML');
}

function stablePair(value: WpsDocumentXmlReads): readonly [string, string] {
  check(value.scope === 'Document.WordOpenXML');
  const pair = value.reads;
  check(Array.isArray(pair) && pair.length === 2);
  const [first, second] = pair;
  for (const item of [first, second])
    check(typeof item === 'string' && item.length > 0 && item.length <= maxWriterXmlLength);
  return [first, second];
}

function is(node: Element, ns: string, name: string): boolean {
  return node.namespaceURI === ns && node.localName === name;
}

function elements(node: Element): Element[] {
  const result: Element[] = [];
  for (const child of Array.from(node.childNodes)) {
    if (child.nodeType === 1) result.push(child as Element);
    else check(child.nodeType === 3 && /^[\t\r\n ]*$/u.test(child.nodeValue ?? ''));
  }
  return result;
}

function only(list: Element[]): Element {
  check(list.length === 1);
  return list[0]!;
}

function attr(node: Element, name: string, ns = w): string {
  const value = node.getAttributeNS(ns, name);
  check(value);
  return value;
}

// Offsets belong to the original JS string. DOM serialization would lose details
// such as CRLF, quote style, entity spelling and the original XML declaration.
function parse(xml: string) {
  check(typeof DOMParser !== 'undefined');
  const prolog =
    /^(?:<\?xml version="1\.0" encoding="UTF-8" standalone="yes"\?>)?[\t\r\n ]*(?:<\?mso-application progid="Word\.Document"\?>)?[\t\r\n ]*/u.exec(
      xml,
    )![0];
  const source = xml.slice(prolog.length);
  check(!/<!|<\?|[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffe\uffff]/u.test(source));
  const starts: { name: string; end: number; depth: number; empty: boolean }[] = [];
  const stack: string[] = [];
  let next = prolog.length;
  while ((next = xml.indexOf('<', next)) !== -1) {
    let end = next + 1;
    let quote = '';
    for (; end < xml.length; end++) {
      const ch = xml[end]!;
      check(ch !== '<');
      if (quote) {
        if (quote === ch) quote = '';
      } else if (ch === '"' || ch === "'") quote = ch;
      else if (ch === '>') break;
    }
    check(end < xml.length && end - next <= 65_536);
    const tag = xml.slice(next, end + 1);
    const name = /^<\/?([^\s/>]+)/u.exec(tag)?.[1];
    check(name);
    if (tag.startsWith('</')) check(stack.pop() === name);
    else {
      check(starts.length < maxNodes && stack.length < maxDepth);
      const empty = tag.endsWith('/>');
      starts.push({ name, end: end + 1, depth: stack.length, empty });
      if (!empty) stack.push(name);
    }
    next = end + 1;
  }
  check(!stack.length);
  const doc = new DOMParser().parseFromString(source, 'application/xml');
  const root = doc.documentElement;
  check(root && is(root, pkg, 'package') && !doc.getElementsByTagNameNS('*', 'parsererror').length);
  const openingEnds = new Map<Element, number>();
  let count = 0;
  let index = 0;
  function visit(node: Element, depth: number): void {
    const tag = starts[index++];
    check(tag && tag.name === node.nodeName && tag.depth === depth && depth < maxDepth);
    check(node.namespaceURI && node.attributes.length <= 128 && ++count <= maxNodes);
    if (!tag.empty) openingEnds.set(node, tag.end);
    const expanded = new Set<string>();
    for (const a of Array.from(node.attributes)) {
      const key = `${a.namespaceURI ?? ''}\n${a.localName}`;
      check(!expanded.has(key) && (!a.prefix || a.namespaceURI));
      expanded.add(key);
    }
    for (const child of Array.from(node.childNodes)) {
      if (child.nodeType === 1) visit(child as Element, depth + 1);
      else check(child.nodeType === 3 && ++count <= maxNodes);
    }
  }
  visit(root, 0);
  check(index === starts.length);
  return { root, openingEnds };
}

function packageContents(root: Element) {
  const parts = new Map<string, { type: string; xml: Element }>();
  const names = new Set<string>();
  for (const part of elements(root)) {
    check(is(part, pkg, 'part') && parts.size < 256);
    const name = attr(part, 'name', pkg);
    const type = attr(part, 'contentType', pkg);
    check(/^\/(?:[\w-]+\/)*(?:[\w-]+(?:\.[\w-]+)*\.xml|document\.xml\.rels|\.rels)$/u.test(name));
    check(!names.has(name.toLowerCase()));
    names.add(name.toLowerCase());
    const data = only(elements(part));
    check(is(data, pkg, 'xmlData'));
    const xml = only(elements(data));
    if (type === wordType + 'document.main+xml' || is(xml, w, 'document'))
      check(name === '/word/document.xml');
    if (type === wordType + 'styles+xml' || is(xml, w, 'styles'))
      check(name === '/word/styles.xml');
    parts.set(name, { type, xml });
  }
  function required(name: string, type: string, ns: string, tag: string): Element {
    const part = parts.get(name);
    check(part && part.type === type && is(part.xml, ns, tag));
    return part.xml;
  }
  function bound(name: string, base: string, role: string, filename: string): void {
    const root = required(
      name,
      'application/vnd.openxmlformats-package.relationships+xml',
      rel,
      'Relationships',
    );
    const ids = new Set<string>();
    let matches = 0;
    for (const relation of elements(root)) {
      const id = relation.getAttribute('Id');
      const type = relation.getAttribute('Type');
      const target = relation.getAttribute('Target');
      check(is(relation, rel, 'Relationship') && id && type && target && !ids.has(id));
      ids.add(id);
      check(
        !relation.hasAttribute('TargetMode') &&
          !elements(relation).length &&
          parts.has(base + target),
      );
      if (type === officeRel + role || target === filename) {
        check(type === officeRel + role && target === filename);
        matches++;
      }
    }
    check(matches === 1);
  }
  bound('/_rels/.rels', '/', 'officeDocument', 'word/document.xml');
  bound('/word/_rels/document.xml.rels', '/word/', 'styles', 'styles.xml');
  const document = required('/word/document.xml', wordType + 'document.main+xml', w, 'document');
  const body = only(elements(document));
  check(is(body, w, 'body'));
  const styles = required('/word/styles.xml', wordType + 'styles+xml', w, 'styles');
  return { body, styles };
}

function headingIds(styles: Element): Map<string, string> {
  const seen = new Set<string>();
  const definitions = new Map<string, { id: string; style: Element }>();
  const defaults: string[] = [];
  for (const style of elements(styles)) {
    if (is(style, w, 'docDefaults') || is(style, w, 'latentStyles')) continue;
    check(is(style, w, 'style'));
    for (const a of Array.from(style.attributes))
      check(
        a.namespaceURI === w && ['styleId', 'type', 'default', 'customStyle'].includes(a.localName),
      );
    const id = attr(style, 'styleId');
    check(/^(?:0|[1-9][0-9]{0,8})$/u.test(id) && !seen.has(id));
    seen.add(id);
    const type = attr(style, 'type');
    check(['paragraph', 'character', 'table', 'numbering'].includes(type));
    if (type !== 'paragraph') continue;
    const props = elements(style);
    const nameNode = only(props.filter((x) => is(x, w, 'name')));
    const name = attr(nameNode, 'val').toLowerCase();
    check(!nameNode.childNodes.length && name === name.trim() && !definitions.has(name));
    const isDefault = style.hasAttributeNS(w, 'default') ? attr(style, 'default') : '0';
    check(['1', '0', 'true', 'false', 'on', 'off'].includes(isDefault));
    if (['1', 'true', 'on'].includes(isDefault)) defaults.push(name);
    definitions.set(name, { id, style });
  }
  check(defaults.length === 1 && defaults[0] === 'normal');
  const normal = definitions.get('normal')!;
  const ids = new Map<string, string>();
  for (const [level, name] of ['normal', 'heading 1', 'heading 2', 'heading 3'].entries()) {
    const def = definitions.get(name);
    check(
      def &&
        (!def.style.hasAttributeNS(w, 'customStyle') ||
          ['0', 'false', 'off'].includes(attr(def.style, 'customStyle'))),
    );
    const properties = elements(def.style);
    const base = properties.filter((x) => is(x, w, 'basedOn'));
    check(!properties.some((x) => is(x, w, 'aliases')));
    const pPrs = properties.filter((x) => is(x, w, 'pPr'));
    check(pPrs.length <= 1);
    if (pPrs[0]) {
      const paragraphProperties = elements(pPrs[0]);
      check(!paragraphProperties.some((x) => is(x, w, 'numPr') || is(x, w, 'pStyle')));
      const outline = paragraphProperties.filter((x) => is(x, w, 'outlineLvl'));
      if (outline.length) check(level > 0 && attr(only(outline), 'val') === String(level - 1));
    }
    if (level === 0) check(base.length === 0);
    else {
      check(attr(only(base), 'val') === normal.id);
      ids.set('Heading' + level, def.id);
    }
  }
  return ids;
}

function validateRunProperties(props: Element): void {
  const seen = new Set<string>();
  for (const item of elements(props)) {
    check(item.namespaceURI === w && ['rFonts', 'b', 'sz'].includes(item.localName));
    check(!seen.has(item.localName) && !item.childNodes.length);
    seen.add(item.localName);
  }
}

function textOf(run: Element): string {
  const children = elements(run);
  if (children[0] && is(children[0], w, 'rPr')) validateRunProperties(children.shift()!);
  check(children.length && children.every((item) => is(item, w, 't')));
  return children
    .map((item) => {
      check(Array.from(item.childNodes).every((node) => node.nodeType === 3));
      return item.textContent ?? '';
    })
    .join('');
}

function readDirectProperty(property: Element, direct: WpsHeadingDirectFormat) {
  check(!property.childNodes.length);
  if (is(property, w, 'pageBreakBefore')) {
    const value = property.attributes.length === 0 ? '1' : attr(property, 'val');
    check(
      property.attributes.length <= 1 && ['0', '1', 'true', 'false', 'on', 'off'].includes(value),
    );
    direct.pageBreakBefore = ['1', 'true', 'on'].includes(value);
    return;
  }
  // A second unit, auto-spacing, contextual or relative alignment needs its own
  // native contract. Do not translate it to an absolute value.
  check(property.attributes.length === 1);
  if (is(property, w, 'jc')) {
    const value = attr(property, 'val');
    check(value === 'left' || value === 'right' || value === 'center' || value === 'both');
    direct.alignment = value === 'both' ? 'justify' : value;
    return;
  }
  check(is(property, w, 'spacing'));
  const twips = attr(property, 'after');
  check(/^(?:0|[1-9][0-9]{0,4})$/u.test(twips) && Number(twips) <= 31680);
  direct.spaceAfter = Number(twips) / 20;
}

function insertion(paragraph: Element, text: string, id: string, ends: Map<Element, number>) {
  const children = elements(paragraph);
  const props = children[0] && is(children[0], w, 'pPr') ? children.shift() : undefined;
  const direct: WpsHeadingDirectFormat = {};
  if (props) {
    const seen = new Set<string>();
    for (const property of elements(props)) {
      check(
        property.namespaceURI === w &&
          ['rPr', 'spacing', 'jc', 'pageBreakBefore'].includes(property.localName),
      );
      check(!seen.has(property.localName));
      if (is(property, w, 'rPr')) validateRunProperties(property);
      else readDirectProperty(property, direct);
      seen.add(property.localName);
    }
  }
  // WPS sometimes emits an empty navigation bookmark before the first run.
  if (children[0] && is(children[0], w, 'bookmarkStart')) {
    const start = children.shift()!;
    const end = children.shift();
    check(attr(start, 'name') === '_GoBack' && end && is(end, w, 'bookmarkEnd'));
    check(
      attr(start, 'id') === attr(end, 'id') && !start.childNodes.length && !end.childNodes.length,
    );
  }
  check(children.every((item) => is(item, w, 'r')));
  check(
    typeof text === 'string' &&
      text.length <= maxWriterXmlLength &&
      text.trim().length &&
      children.map(textOf).join('') === text.replace(/\r$/u, ''),
  );
  const container = props ?? paragraph;
  const offset = ends.get(container);
  check(offset && container.lookupNamespaceURI('w') === w);
  const style = `<w:pStyle w:val="${id}"/>`;
  return { offset, addition: props ? style : `<w:pPr>${style}</w:pPr>`, direct };
}

/** Construct the expected readback in memory. This module never sends XML to Writer. */
function expectedXml(
  before: WpsDocumentXmlReads,
  expected: WpsHeadingXmlExpectation,
):
  | { xml: string; formats: Map<number, WpsHeadingDirectFormat>; body: Element }
  | Extract<WpsHeadingXmlComparison, { matches: false }> {
  try {
    const [original, repeat] = stablePair(before);
    if (original !== repeat) return { matches: false, reason: 'unstable-before' };
    const { root, openingEnds } = parse(original);
    const { body, styles } = packageContents(root);
    const ids = headingIds(styles);
    const paragraphs: Element[] = [];
    for (const child of elements(body)) {
      if (!is(child, w, 'p')) break;
      // A text box or a nested story can shift the native ordinal.
      if (child.getElementsByTagNameNS(w, 'p').length) break;
      paragraphs.push(child);
    }
    check(paragraphs.length);
    const formats = new Map<number, WpsHeadingDirectFormat>();
    if (expected.kind === 'restore') {
      check(!('targets' in expected));
      return { xml: original, formats, body };
    }
    check(expected.kind === 'apply');
    const edits: { offset: number; addition: string }[] = [];
    try {
      const targets = expected.targets;
      check(Array.isArray(targets) && targets.length && targets.length <= maxTargets);
      for (const { paragraphIndex, text, style } of targets) {
        const paragraph = paragraphs[paragraphIndex];
        const id = ids.get(style);
        check(
          Number.isSafeInteger(paragraphIndex) && paragraph && id && !formats.has(paragraphIndex),
        );
        const edit = insertion(paragraph, text, id, openingEnds);
        formats.set(paragraphIndex, edit.direct);
        edits.push(edit);
      }
    } catch {
      return { matches: false, reason: 'invalid-target' };
    }
    // The only allowed additions are fixed elements in a proven Word namespace,
    // with a numeric ID from the original package. No normalization or ignored areas.
    const pieces: string[] = [];
    let cursor = 0;
    for (const { offset, addition } of edits.sort((a, b) => a.offset - b.offset)) {
      check(offset > cursor);
      pieces.push(original.slice(cursor, offset), addition);
      cursor = offset;
    }
    pieces.push(original.slice(cursor));
    return { xml: pieces.join(''), formats, body };
  } catch {
    return { matches: false, reason: 'unsupported' };
  }
}

export function readWpsHeadingDirectFormats(
  before: WpsDocumentXmlReads,
  targets: readonly WpsHeadingXmlTarget[],
) {
  const prepared = expectedXml(before, { kind: 'apply', targets });
  return 'formats' in prepared ? prepared.formats : undefined;
}

export function canCompareWpsHeadings(before: WpsDocumentXmlReads, targets: WpsHeadingXmlTarget[]) {
  return readWpsHeadingDirectFormats(before, targets) !== undefined;
}

// Heading edits never touch these nodes. Compare against the original DOM only
// after the strict comparison failed. Never return document data to the UI.
function preservationChanges(before: Element, actual: string): PreservationChange[] {
  try {
    const after = packageContents(parse(actual).root).body;
    const changes: PreservationChange[] = [];
    const markers = (body: Element) =>
      Array.from(body.getElementsByTagNameNS(w, '*')).filter((node) =>
        ['bookmarkStart', 'bookmarkEnd', 'commentReference'].includes(node.localName),
      );
    const original = markers(before);
    const current = markers(after);
    if (original.length !== current.length || original.some((m, i) => !m.isEqualNode(current[i]!)))
      changes.push('references');

    const overrides = (body: Element, name: string) =>
      Array.from(body.getElementsByTagNameNS(w, 'tr')).flatMap((row, index) =>
        Array.from(row.children)
          .filter((item) => is(item, w, 'tblPrEx'))
          .flatMap((item) => Array.from(item.children))
          .filter((item) => is(item, w, name))
          .map((item) => ({ index, item })),
      );
    for (const [tag, label] of [
      ['tblCellMar', 'rowMargins'],
      ['tblBorders', 'rowBorders'],
    ] as const) {
      const a = overrides(before, tag);
      const b = overrides(after, tag);
      if (
        a.length !== b.length ||
        a.some(({ index, item }, i) => index !== b[i]!.index || !item.isEqualNode(b[i]!.item))
      )
        changes.push(label);
    }
    return changes;
  } catch {
    return [];
  }
}

/** Compare all parts, including unreferenced ones. Partial restores specify remaining targets. */
export function compareWpsHeadingXml(
  before: WpsDocumentXmlReads,
  after: WpsDocumentXmlReads,
  expected: WpsHeadingXmlExpectation,
): WpsHeadingXmlComparison {
  try {
    const [original, repeat] = stablePair(before);
    const [actual, second] = stablePair(after);
    if (original !== repeat) return { matches: false, reason: 'unstable-before' };
    if (actual !== second) return { matches: false, reason: 'unstable-after' };
    const wanted = expectedXml(
      { scope: 'Document.WordOpenXML', reads: [original, repeat] },
      expected,
    );
    if (!('xml' in wanted)) return wanted;
    if (wanted.xml !== actual) {
      const changes = preservationChanges(wanted.body, actual);
      return changes.length
        ? { matches: false, reason: 'unexpected-change', changes }
        : { matches: false, reason: 'unexpected-change' };
    }
    return {
      matches: true,
      kind: expected.kind,
      targetCount: expected.kind === 'restore' ? 0 : expected.targets.length,
    };
  } catch {
    return { matches: false, reason: 'unsupported' };
  }
}
