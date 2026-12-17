import type {
  NativeTemplatePropertyObservation,
  TemplateEastAsiaOrigins,
} from '../../features/document-styles/template-native-contract';
import { fingerprintTemplateParagraphObservation } from './template-ooxml';
import { inspectTemplateSectionOoxml } from './template-section-ooxml';

const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const word14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const pkg = 'http://schemas.microsoft.com/office/2006/xmlPackage';
const rel = 'http://schemas.openxmlformats.org/package/2006/relationships';
const officeRelationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const officeDocument = `${officeRelationships}/officeDocument`;
const mainType = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';
const customXml = 'http://schemas.openxmlformats.org/officeDocument/2006/customXml';
const customPropertiesType =
  'application/vnd.openxmlformats-officedocument.customXmlProperties+xml';
const relationshipsType = 'application/vnd.openxmlformats-package.relationships+xml';
const xmlns = 'http://www.w3.org/2000/xmlns/';
const xmlNamespace = 'http://www.w3.org/XML/1998/namespace';
const compatibility = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const hex = /^[\da-f]{8}$/iu;
const invalidCharacters = /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffe\uffff]/u;

// Parsing is optional evidence. Nothing thrown here crosses the collector boundary.
function requireShape(condition: unknown): asserts condition {
  if (!condition) throw new Error('Unsupported Word body evidence');
}
function is(element: Element | undefined, namespace: string, name: string): boolean {
  return element?.namespaceURI === namespace && element.localName === name;
}
function children(element: Element): Element[] {
  const result: Element[] = [];
  for (const child of Array.from(element.childNodes)) {
    if (child.nodeType === 1) result.push(child as Element);
    else requireShape(child.nodeType === 3 && !child.nodeValue?.trim());
  }
  return result;
}
function onlyChild(element: Element): Element {
  const nodes = children(element);
  requireShape(nodes.length === 1);
  return nodes[0]!;
}
function attributes(element: Element, namespace = '', allowed: string[] = []): void {
  for (const attr of Array.from(element.attributes)) {
    if (attr.namespaceURI === xmlns) continue;
    requireShape((attr.namespaceURI ?? '') === namespace && allowed.includes(attr.localName));
  }
}

interface XmlPart {
  type: string;
  content: Element;
}

function parsePackage(xml: string) {
  requireShape(
    xml.length <= 1_000_000 &&
      typeof DOMParser !== 'undefined' &&
      typeof XMLSerializer !== 'undefined',
  );
  const source = xml
    .replace(
      /^<\?xml[\t\r\n ]+version=(["'])1\.0\1(?:[\t\r\n ]+encoding=(["'])(?:UTF-8|utf-8)\2)?(?:[\t\r\n ]+standalone=(["'])(?:yes|no)\3)?[\t\r\n ]*\?>/u,
      '',
    )
    .replace(
      /^[\t\r\n ]*<\?mso-application[\t\r\n ]+progid=(["'])Word\.Document\1[\t\r\n ]*\?>/u,
      '',
    );
  requireShape(!/<!|<\?/u.test(source) && !invalidCharacters.test(source));
  const document = new DOMParser().parseFromString(source, 'application/xml');
  const root = document.documentElement;
  requireShape(
    is(root, pkg, 'package') &&
      Array.from(document.childNodes).every(
        (node) => node === root || (node.nodeType === 3 && !node.nodeValue?.trim()),
      ),
  );
  // Limit work even in unrelated support parts. Never use their paragraphs as evidence.
  const pending: Array<{ node: Element; depth: number }> = [{ node: root, depth: 0 }];
  let count = 0;
  while (pending.length) {
    const { node, depth } = pending.pop()!;
    requireShape(
      ++count <= 25_000 &&
        depth <= 32 &&
        node.attributes.length <= 64 &&
        node.localName !== 'parsererror',
    );
    requireShape(
      node.namespaceURI &&
        (!node.prefix || node.lookupNamespaceURI(node.prefix) === node.namespaceURI),
    );
    const names = new Set<string>();
    for (const attr of Array.from(node.attributes)) {
      const name = `${attr.namespaceURI ?? ''}|${attr.localName}`;
      requireShape(
        !names.has(name) &&
          (!attr.prefix || attr.namespaceURI) &&
          !invalidCharacters.test(attr.value),
      );
      names.add(name);
      if (attr.namespaceURI === xmlns) {
        const prefix = attr.name === 'xmlns' ? '' : attr.localName;
        requireShape(
          prefix !== 'xmlns' &&
            attr.value !== xmlns &&
            (prefix === 'xml') === (attr.value === xmlNamespace) &&
            (!prefix || attr.value),
        );
      } else if (attr.prefix) {
        const namespace =
          attr.prefix === 'xml' ? xmlNamespace : node.lookupNamespaceURI(attr.prefix);
        requireShape(namespace === attr.namespaceURI);
      }
    }
    for (const child of Array.from(node.childNodes)) {
      if (child.nodeType === 1) pending.push({ node: child as Element, depth: depth + 1 });
      else
        requireShape(
          child.nodeType === 3 &&
            ++count <= 25_000 &&
            !invalidCharacters.test(child.nodeValue ?? ''),
        );
    }
  }
  attributes(root);
  const parts = children(root);
  requireShape(parts.length <= 64);
  const names = new Set<string>();
  const byName = new Map<string, XmlPart>();
  let main: Element | undefined;
  let relationships: Element | undefined;
  for (const part of parts) {
    requireShape(is(part, pkg, 'part'));
    attributes(part, pkg, ['name', 'contentType', 'padding']);
    const name = part.getAttributeNS(pkg, 'name');
    const type = part.getAttributeNS(pkg, 'contentType');
    requireShape(
      name &&
        /^\/(?:[\w.-]+\/)*[\w.-]+$/u.test(name) &&
        !name.split('/').some((segment) => segment === '.' || segment === '..') &&
        !names.has(name.toLowerCase()) &&
        type,
    );
    names.add(name.toLowerCase());
    if (part.hasAttributeNS(pkg, 'padding'))
      requireShape(/^\d{1,6}$/u.test(part.getAttributeNS(pkg, 'padding')!));
    const data = onlyChild(part);
    requireShape(is(data, pkg, 'xmlData'));
    const content = onlyChild(data);
    // Word preserves the original XML declaration on custom properties. Keep
    // the full package in the proof, including that declaration.
    if (data.hasAttributeNS(pkg, 'originalXmlStandalone')) {
      attributes(data, pkg, ['originalXmlStandalone']);
      const standalone = data.getAttributeNS(pkg, 'originalXmlStandalone');
      requireShape(
        /^\/customXml\/itemProps[1-9][0-9]*\.xml$/u.test(name) &&
          type === customPropertiesType &&
          is(content, customXml, 'datastoreItem') &&
          (standalone === 'yes' || standalone === 'no'),
      );
    } else attributes(data);
    byName.set(name, { type, content });
    if (name === '/word/document.xml') {
      requireShape(type === mainType && is(content, word, 'document'));
      main = content;
    } else {
      requireShape(type !== mainType && !is(content, word, 'document'));
      if (name === '/_rels/.rels') {
        requireShape(type === relationshipsType && is(content, rel, 'Relationships'));
        relationships = content;
      }
    }
  }
  requireShape(main && relationships);
  attributes(relationships);
  const ids = new Set<string>();
  let found = false;
  for (const link of children(relationships)) {
    requireShape(is(link, rel, 'Relationship') && !link.childNodes.length);
    attributes(link, '', ['Id', 'Type', 'Target']);
    const id = link.getAttribute('Id');
    const type = link.getAttribute('Type');
    const target = link.getAttribute('Target');
    requireShape(id && !ids.has(id) && type && target);
    ids.add(id);
    const path = target.startsWith('/') ? target : `/${target}`;
    requireShape(names.has(path.toLowerCase()));
    if (type === officeDocument) {
      requireShape(!found && path === '/word/document.xml');
      found = true;
    } else requireShape(path.toLowerCase() !== '/word/document.xml');
  }
  requireShape(found);
  attributes(main, compatibility, ['Ignorable']);
  if (main.hasAttributeNS(compatibility, 'Ignorable')) {
    const prefixes = main
      .getAttributeNS(compatibility, 'Ignorable')!
      .trim()
      .split(/[\t\n\r ]+/u);
    requireShape(
      prefixes.every((prefix) => {
        const namespace = main.lookupNamespaceURI(prefix);
        return prefix && namespace && namespace !== word;
      }),
    );
  }
  const body = onlyChild(main);
  requireShape(is(body, word, 'body'));
  attributes(body);
  return { body, byName };
}

function terminalBoundary(node: Element): boolean {
  return (
    is(node, word, 'p') &&
    !node.childNodes.length &&
    node.attributes.length === 4 &&
    Array.from(node.attributes).every((attr) => hex.test(attr.value)) &&
    node.getAttributeNS(word14, 'textId') === '77777777' &&
    node.hasAttributeNS(word14, 'paraId') &&
    node.hasAttributeNS(word, 'rsidR') &&
    node.getAttributeNS(word, 'rsidR') === node.getAttributeNS(word, 'rsidRDefault')
  );
}

function bodyParts(xml: string, expected: number, bodyIds?: ReadonlySet<string>) {
  const { body, byName } = parsePackage(xml);
  const nodes = children(body);
  const section = is(nodes.at(-1), word, 'sectPr') ? nodes.pop() : undefined;
  // A nested paragraph/section, table, or alternate body would invalidate the index.
  requireShape(
    body.getElementsByTagNameNS(word, 'p').length === nodes.length &&
      body.getElementsByTagNameNS(word, 'sectPr').length === Number(!!section) &&
      !body.getElementsByTagNameNS(word, 'tbl').length &&
      !body.getElementsByTagNameNS(word, 'body').length,
  );
  const ids = new Set<string>();
  for (const node of nodes) {
    requireShape(is(node, word, 'p'));
    if (node.hasAttributeNS(word14, 'paraId')) {
      const id = node.getAttributeNS(word14, 'paraId')!.toUpperCase();
      requireShape(hex.test(id) && !ids.has(id));
      ids.add(id);
    }
  }
  // A metadata-only range terminator can be excluded only when the count proves
  // one extra node. Its shape says nothing about a replaceable native carrier.
  if (section && nodes.length === expected + 1 && terminalBoundary(nodes.at(-1)!)) {
    const boundary = nodes.pop()!;
    requireShape(!bodyIds?.has(boundary.getAttributeNS(word14, 'paraId')!.toUpperCase()));
  }
  requireShape(nodes.length === expected);
  return { paragraphs: nodes, section, byName };
}

function paragraphText(paragraph: Element): string {
  return Array.from(paragraph.getElementsByTagNameNS(word, 't'), (node) => node.textContent).join(
    '',
  );
}

function fingerprint(paragraph: Element): string {
  return fingerprintTemplateParagraphObservation(new XMLSerializer().serializeToString(paragraph));
}

type ReadSpacing = (
  index: number,
  wholeXml: string,
  text: string,
  points: number | null,
) => NativeTemplatePropertyObservation | undefined;

interface ParagraphGetters {
  lineSpacing: number | null;
  fontEastAsia?: string | null;
  fontSize?: number | null;
  alignment?: NativeTemplatePropertyObservation;
}
type DirectProperties = Partial<
  Record<keyof ParagraphGetters, NativeTemplatePropertyObservation>
> & {
  eastAsiaOrigins?: TemplateEastAsiaOrigins;
};

function childOf(element: Element, name: string) {
  return children(element).find((child) => is(child, word, name));
}

// These are only candidates until both complete paragraph fragments have been
// validated and compared. Never infer direct formatting from a style or a theme.
function matchingProperties(paragraph: Element, getters: ParagraphGetters): DirectProperties {
  const matches: DirectProperties = {};
  const properties = childOf(paragraph, 'pPr');
  if (!properties) return matches;
  const { lineSpacing, alignment, fontEastAsia, fontSize } = getters;
  const spacing = childOf(properties, 'spacing');
  if (
    lineSpacing !== null &&
    lineSpacing > 0 &&
    lineSpacing <= 1584 &&
    Number.isSafeInteger(lineSpacing * 20) &&
    (lineSpacing * 20) / 20 === lineSpacing &&
    spacing?.getAttributeNS(word, 'lineRule') === 'exact' &&
    spacing.getAttributeNS(word, 'line') === String(lineSpacing * 20)
  ) {
    matches.lineSpacing = {
      status: 'known',
      value: { mode: 'exact', unit: 'pt', value: lineSpacing },
      directOrigin: 'captured',
    };
  }
  if (
    alignment?.status === 'known' &&
    childOf(properties, 'jc')?.getAttributeNS(word, 'val') === alignment.value
  ) {
    matches.alignment = { ...alignment, directOrigin: 'captured' };
  }
  if (fontEastAsia === undefined && fontSize === undefined) return matches;

  // The XML transform covers the paragraph mark and every run, including empty
  // runs. A single effective native value cannot prove their individual origins.
  const runs = children(paragraph).filter((node) => is(node, word, 'r'));
  const containers = [properties, ...runs];
  if (containers.length < 2) return matches;
  const formats: Element[] = [];
  for (const container of containers) {
    const format = childOf(container, 'rPr');
    if (!format) return matches;
    formats.push(format);
  }
  // Preserve a conflict even if Word returns one effective value (or null).
  // Only a complete set of explicit values can establish a mixed observation.
  // Its individual origins are not part of the scalar read model.
  if (fontEastAsia !== undefined) {
    const names = formats.map((format) => {
      const fonts = childOf(format, 'rFonts');
      return fonts && !fonts.hasAttributeNS(word, 'eastAsiaTheme')
        ? fonts.getAttributeNS(word, 'eastAsia')
        : undefined;
    });
    if (names.every(Boolean)) {
      if (new Set(names).size > 1) {
        matches.fontEastAsia = { status: 'mixed', directOrigin: 'unproven' };
        const [mark, text] = names;
        if (
          mark &&
          text &&
          mark !== text &&
          names.slice(1).every((name) => name === text) &&
          runs.every((run) => paragraphText(run).length > 0)
        )
          matches.eastAsiaOrigins = { mark, text, runCount: runs.length };
      } else if (fontEastAsia && names[0] === fontEastAsia)
        matches.fontEastAsia = { status: 'known', value: fontEastAsia, directOrigin: 'captured' };
    }
  }
  if (fontSize !== undefined) {
    const sizes = formats.flatMap((format) => [
      childOf(format, 'sz')?.getAttributeNS(word, 'val'),
      childOf(format, 'szCs')?.getAttributeNS(word, 'val'),
    ]);
    if (sizes.every(Boolean)) {
      if (new Set(sizes).size > 1) matches.fontSize = { status: 'mixed', directOrigin: 'unproven' };
      else if (fontSize && Number.isSafeInteger(fontSize * 2) && sizes[0] === String(fontSize * 2))
        matches.fontSize = {
          status: 'known',
          value: { unit: 'pt', value: fontSize },
          directOrigin: 'captured',
        };
    }
  }
  return matches;
}

// A locally well-formed pair may still share its ID or name with another paragraph.
function ambiguousBookmarks(paragraphs: Element[]): Set<Element> {
  const owners = new Map<string, Element>();
  const ambiguous = new Set<Element>();
  const remember = (key: string, paragraph: Element) => {
    const previous = owners.get(key);
    if (previous) {
      ambiguous.add(previous);
      ambiguous.add(paragraph);
    } else owners.set(key, paragraph);
  };
  for (const paragraph of paragraphs) {
    for (const kind of ['bookmarkStart', 'bookmarkEnd']) {
      for (const marker of Array.from(paragraph.getElementsByTagNameNS(word, kind))) {
        remember(`${kind}:${marker.getAttributeNS(word, 'id')}`, paragraph);
        if (kind === 'bookmarkStart')
          remember(`name:${marker.getAttributeNS(word, 'name')?.toLowerCase()}`, paragraph);
      }
    }
  }
  return ambiguous;
}

function paragraphReader(paragraphs: Element[]) {
  const bodyIds = new Set<string>();
  const repeated = new Set<string>();
  const ambiguous = ambiguousBookmarks(paragraphs);
  try {
    // Some imported documents omit paraId. Require unique visible text at the
    // indexed position as well as an equal full fragment in that case.
    for (const node of paragraphs) {
      if (node.hasAttributeNS(word14, 'paraId'))
        bodyIds.add(node.getAttributeNS(word14, 'paraId')!.toUpperCase());
    }
    if (bodyIds.size !== paragraphs.length) {
      const seen = new Set<string>();
      for (const node of paragraphs) {
        const content = paragraphText(node);
        if (seen.has(content)) repeated.add(content);
        seen.add(content);
      }
    }
  } catch {
    return undefined;
  }
  return (index: number, wholeXml: string, text: string, getters: ParagraphGetters) => {
    try {
      const paragraph = paragraphs[index];
      if (!paragraph || ambiguous.has(paragraph)) return undefined;
      const matches = matchingProperties(paragraph, getters);
      if (!Object.keys(matches).length) return undefined;
      // The fragment validator excludes tracked changes, fields, lists, duplicate
      // properties and noncanonical values. Require matching, text-only runs.
      if (
        paragraph.getElementsByTagNameNS(word, 'tab').length ||
        paragraph.getElementsByTagNameNS(word, 'br').length
      )
        return undefined;
      const content = paragraphText(paragraph);
      if (!paragraph.hasAttributeNS(word14, 'paraId') && repeated.has(content)) return undefined;
      if (
        !content.trim() ||
        /[\r\n\t]/u.test(content) ||
        (content !== text && `${content}\r` !== text)
      )
        return undefined;
      const expected = fingerprint(paragraph);
      const whole = bodyParts(wholeXml, 1, bodyIds).paragraphs[0]!;
      if (fingerprint(whole) !== expected) return undefined;
      return matches;
    } catch {
      return undefined;
    }
  };
}

function resolveReferences(
  references: ReturnType<typeof inspectTemplateSectionOoxml>['references'],
  parts: ReadonlyMap<string, XmlPart>,
) {
  if (!references.length) return;
  const relationships = parts.get('/word/_rels/document.xml.rels');
  requireShape(
    relationships?.type === relationshipsType && is(relationships.content, rel, 'Relationships'),
  );
  attributes(relationships.content);
  const links = new Map<string, Element>();
  for (const link of children(relationships.content)) {
    requireShape(is(link, rel, 'Relationship') && !link.childNodes.length);
    attributes(link, '', ['Id', 'Type', 'Target', 'TargetMode']);
    const id = link.getAttribute('Id');
    requireShape(id && !links.has(id) && link.getAttribute('Type') && link.getAttribute('Target'));
    links.set(id, link);
  }
  const targets = new Set<string>();
  for (const { kind, id } of references) {
    const link = links.get(id);
    requireShape(link && link.getAttribute('Type') === `${officeRelationships}/${kind}`);
    requireShape(
      !link.hasAttribute('TargetMode') || link.getAttribute('TargetMode') === 'Internal',
    );
    const target = link.getAttribute('Target')!;
    // Resolve only this document's referenced parts. Other relationships, e.g.
    // ../customXml/item1.xml, do not follow the header/footer naming convention.
    requireShape(/^(?:\/word\/)?(?:header|footer)[1-9][0-9]*\.xml$/u.test(target));
    const path = target.startsWith('/') ? target : `/word/${target}`;
    requireShape(path.startsWith(`/word/${kind}`) && !targets.has(path));
    targets.add(path);
    const part = parts.get(path);
    requireShape(
      part?.type === `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml` &&
        is(part.content, word, kind === 'header' ? 'hdr' : 'ftr'),
    );
  }
}

function sectionTwips(section: Element, parts: ReadonlyMap<string, XmlPart>) {
  try {
    const observed = inspectTemplateSectionOoxml(new XMLSerializer().serializeToString(section));
    resolveReferences(observed.references, parts);
    return observed.twips;
  } catch {
    // A section outside the supported grammar does not invalidate paragraph evidence.
    return undefined;
  }
}

/** One transient index for this body read. Whole-range terminators never supply page settings. */
export function indexWordTemplateBody(bodyXml: string, count: number) {
  if (!count) return undefined;
  const paragraphCandidates = /exact|:jc\b|:szCs\b|:eastAsia\b/u.test(bodyXml);
  if (!paragraphCandidates && !bodyXml.includes('pgMar')) return undefined;
  try {
    const { paragraphs, section, byName } = bodyParts(bodyXml, count);
    return {
      readParagraph: paragraphCandidates ? paragraphReader(paragraphs) : undefined,
      sectionTwips: section && sectionTwips(section, byName),
    };
  } catch {
    return undefined;
  }
}

export function indexWordTemplateSpacing(bodyXml: string, count: number): ReadSpacing | undefined {
  if (!bodyXml.includes('exact')) return undefined;
  const read = indexWordTemplateBody(bodyXml, count)?.readParagraph;
  if (read)
    return (index, xml, text, lineSpacing) => read(index, xml, text, { lineSpacing })?.lineSpacing;
}
