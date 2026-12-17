import { HelperError } from '../../core/errors';
import type { DocumentStyleReadRejectionReason } from '../../core/contracts';

const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const packageNs = 'http://schemas.microsoft.com/office/2006/xmlPackage';
const relationships = 'http://schemas.openxmlformats.org/package/2006/relationships';
const officeRelationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const xmlns = 'http://www.w3.org/2000/xmlns/';
const xmlNs = 'http://www.w3.org/XML/1998/namespace';
const word14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const taskpanes = 'http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11';
const webextension = 'http://schemas.microsoft.com/office/webextensions/webextension/2010/11';
const extensionRelationships = 'http://schemas.microsoft.com/office/2011/relationships/';
const canonicalWebextensionPart = '/word/webextensions/webextension.xml';
// Trust only the observed repository developer manifest, never a catalog/store
// guess or a portable/sideloaded instance with a different reference tuple.
const inertDeveloperReference = {
  id: '26b5f5ec-853a-4c06-9c1c-8ac9ea33421a',
  version: '1.0.0.0',
  storeType: 'Registry',
  store: 'developer',
} as const;
const maximumXmlLength = 1_000_000;
const rejectionReasons = new WeakMap<HelperError, DocumentStyleReadRejectionReason>();
type ReportRejectionStage = (reason: DocumentStyleReadRejectionReason) => void;
type EmptySnapshotProofs = ReadonlyMap<Element, Element | null>;

function isWebextensionPart(name: string): boolean {
  return /^\/word\/webextensions\/webextension(?:[1-9]\d*)?\.xml$/u.test(name);
}

/** Read only the fixed DEV stage associated with the original parser error. */
export function headingOoxmlRejectionReason(error: unknown): DocumentStyleReadRejectionReason {
  return import.meta.env.DEV && error instanceof HelperError
    ? (rejectionReasons.get(error) ?? 'unexpected')
    : 'unexpected';
}

export type SafeHeadingStyle = 'Normal' | 'Heading1' | 'Heading2' | 'Heading3';
export interface HeadingStyleOrigin {
  styleId: string | null;
  hadParagraphProperties: boolean;
}
export interface HeadingOoxmlState {
  xml: string;
  origin: HeadingStyleOrigin;
  /** Namespace-aware structure excluding pStyle and proven session/UI serialization data. */
  fingerprint: string;
  styleIds: Partial<Record<SafeHeadingStyle, string>>;
}

function unsupported(): never {
  throw new HelperError(
    'UNAVAILABLE',
    '标题段落包含尚不能可靠保留的 XML、字段、书签、批注、修订、节或关系；本组没有开始写入。',
  );
}

function elements(node: Node): Element[] {
  const result: Element[] = [];
  for (let i = 0; i < node.childNodes.length; i += 1) {
    const child = node.childNodes.item(i)!;
    if (child.nodeType === 1) result.push(child as Element);
    else if (child.nodeType !== 3 || child.nodeValue?.trim()) unsupported();
  }
  return result;
}

function is(node: Element, ns: string, name: string): boolean {
  return node.namespaceURI === ns && node.localName === name;
}

function attr(node: Element, name: string): string | null {
  return node.hasAttributeNS(word, name) ? node.getAttributeNS(word, name) : null;
}

function direct(node: Element, ns: string, name: string): Element[] {
  return elements(node).filter((child) => is(child, ns, name));
}

function one(node: Element, ns: string, name: string): Element {
  const found = direct(node, ns, name);
  if (found.length !== 1) unsupported();
  return found[0]!;
}

function flag(value: string | null): boolean {
  if (value !== null && !['0', 'false', 'off', '1', 'true', 'on'].includes(value)) unsupported();
  return value === '1' || value === 'true' || value === 'on';
}

// These IDs record serialization/edit sessions, not document formatting or anchors.
// No bookmark, comment, relationship, field or revision identifier is ignored.
function volatileAttribute(node: Element, attribute: Attr): boolean {
  return (
    (node.namespaceURI === word &&
      attribute.namespaceURI === word &&
      ['rsidR', 'rsidRDefault', 'rsidP', 'rsidRPr', 'rsidDel'].includes(attribute.localName)) ||
    (is(node, word, 'p') &&
      attribute.namespaceURI === word14 &&
      ['paraId', 'textId'].includes(attribute.localName))
  );
}

function canonical(
  node: Node,
  omitStyle = false,
  sessionValues?: ReadonlySet<Attr>,
  packageAliases?: ReadonlyMap<Attr, string>,
  emptySnapshotProofs?: EmptySnapshotProofs,
  inertTaskpaneNodes?: ReadonlySet<Element>,
  defaultZoomNodes?: ReadonlySet<Element>,
): unknown {
  if (node.nodeType === 3) return node.nodeValue;
  if (node.nodeType !== 1) unsupported();
  const element = node as Element;
  const attributes: [string, string, string | null][] = [];
  for (let i = 0; i < element.attributes.length; i += 1) {
    const attribute = element.attributes.item(i)!;
    // An invalid rsids collection must keep every attribute visible, including
    // names that are volatile on ordinary paragraph serialization metadata.
    const sessionContainer =
      is(element, word, 'rsids') || is(element, word, 'rsid') || is(element, word, 'rsidRoot');
    if (
      attribute.namespaceURI === xmlns ||
      (!sessionContainer && volatileAttribute(element, attribute))
    )
      continue;
    // Word may regenerate this section edit-session ID on every read. Keep the
    // attribute's presence and all actual section properties in the proof.
    const sessionValue =
      sessionValues?.has(attribute) ||
      (is(element, word, 'sectPr') &&
        attribute.namespaceURI === word &&
        attribute.localName === 'rsidSect' &&
        /^[a-f0-9]{8}$/iu.test(attribute.value));
    attributes.push([
      attribute.namespaceURI ?? '',
      attribute.localName,
      sessionValue ? null : (packageAliases?.get(attribute) ?? attribute.value),
    ]);
  }
  attributes.sort((a, b) => JSON.stringify(a).localeCompare(JSON.stringify(b)));
  const children: unknown[] = [];
  const emptySnapshot = emptySnapshotProofs?.get(element);
  for (let i = 0; i < element.childNodes.length; i += 1) {
    const child = element.childNodes.item(i)!;
    if (
      child === emptySnapshot ||
      inertTaskpaneNodes?.has(child as Element) ||
      defaultZoomNodes?.has(child as Element)
    )
      continue;
    if (
      child.nodeType === 3 &&
      !is(element, word, 't') &&
      (is(element, webextension, 'snapshot')
        ? /^[\t\n\r ]*$/u.test(child.nodeValue ?? '')
        : !child.nodeValue?.trim())
    )
      continue;
    if (child.nodeType === 1 && is(element, word, 'rsids')) {
      const record = child as Element;
      const value = record.getAttributeNodeNS(word, 'val');
      // The set contains this exact Attr only after the complete settings
      // collection passes strict validation. Session records may be appended
      // or removed by native save; retain the group and rsidRoot unchanged.
      if (is(record, word, 'rsid') && value && sessionValues?.has(value)) continue;
    }
    if (omitStyle && child.nodeType === 1) {
      const childElement = child as Element;
      if (is(element, word, 'pPr') && is(childElement, word, 'pStyle')) continue;
      // Adding pStyle may create an otherwise empty pPr. Its original presence
      // is stored separately and is restored precisely on undo.
      if (is(element, word, 'p') && is(childElement, word, 'pPr')) {
        const value = canonical(
          child,
          true,
          sessionValues,
          packageAliases,
          emptySnapshotProofs,
          inertTaskpaneNodes,
          defaultZoomNodes,
        ) as unknown[];
        if (!(value[2] as unknown[]).length && !(value[3] as unknown[]).length) continue;
      }
    }
    children.push(
      canonical(
        child,
        omitStyle,
        sessionValues,
        packageAliases,
        emptySnapshotProofs,
        inertTaskpaneNodes,
        defaultZoomNodes,
      ),
    );
  }
  if (emptySnapshotProofs?.has(element)) {
    // A complete package graph proved this exact owner has zero or one empty
    // snapshot. Keep its empty subtree in a fixed schema position, adding the
    // same tuple when Word omits the marker. Never mutate the original DOM.
    children.push(
      emptySnapshot
        ? canonical(emptySnapshot, false, sessionValues, packageAliases)
        : [webextension, 'snapshot', [], []],
    );
  }
  return [element.namespaceURI ?? '', element.localName, attributes, children];
}

function plainElementChildren(node: Element): Element[] | undefined {
  const children: Element[] = [];
  for (let index = 0; index < node.childNodes.length; index++) {
    const child = node.childNodes.item(index)!;
    if (child.nodeType === 1) children.push(child as Element);
    else if (child.nodeType !== 3 || child.nodeValue?.trim()) return undefined;
  }
  return children;
}

/** Word may serialize the omitted default zoom as this exact empty setting.
 * Prove its package location and complete shape before omitting only that node
 * from fingerprints. Keep the original DOM and every write payload unchanged.
 */
function packageDefaultZoomNodes(root: Element): ReadonlySet<Element> {
  const omit = new Set<Element>();
  if (!is(root, packageNs, 'package')) return omit;
  const parts = plainElementChildren(root)?.filter(
    (node) =>
      is(node, packageNs, 'part') &&
      node.getAttributeNS(packageNs, 'name') === '/word/settings.xml',
  );
  if (parts?.length !== 1) return omit;
  const part = parts[0]!;
  if (
    part.getAttributeNS(packageNs, 'contentType') !==
    'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml'
  )
    return omit;
  const data = plainElementChildren(part);
  if (data?.length !== 1 || !is(data[0]!, packageNs, 'xmlData')) return omit;
  const roots = plainElementChildren(data[0]!);
  if (roots?.length !== 1 || !is(roots[0]!, word, 'settings')) return omit;
  const settings = roots[0]!;
  const zooms = plainElementChildren(settings)?.filter((node) => is(node, word, 'zoom'));
  if (zooms?.length !== 1 || settings.getElementsByTagNameNS(word, 'zoom').length !== 1)
    return omit;
  const zoom = zooms[0]!;
  const attributes = Array.from(zoom.attributes).filter(
    (attribute) => attribute.namespaceURI !== xmlns,
  );
  const percent = attributes[0];
  if (
    attributes.length !== 1 ||
    !percent ||
    percent.namespaceURI !== word ||
    percent.localName !== 'percent' ||
    percent.value !== '100' ||
    zoom.childNodes.length !== 0
  )
    return omit;
  omit.add(zoom);
  return omit;
}

/** Normalize only proven settings-session records in fingerprints, never in the DOM.
 * Keep the collection's presence, rsidRoot and every other setting/attribute visible.
 * An abnormal container disables normalization for the whole record collection.
 */
function packageSessionValues(root: Element): ReadonlySet<Attr> {
  const empty = new Set<Attr>();
  const parts = plainElementChildren(root)?.filter(
    (node) =>
      is(node, packageNs, 'part') &&
      node.getAttributeNS(packageNs, 'name') === '/word/settings.xml',
  );
  if (parts?.length !== 1) return empty;
  const part = parts[0]!;
  if (
    part.getAttributeNS(packageNs, 'contentType') !==
    'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml'
  )
    return empty;
  const data = plainElementChildren(part);
  if (data?.length !== 1 || !is(data[0]!, packageNs, 'xmlData')) return empty;
  const roots = plainElementChildren(data[0]!);
  if (roots?.length !== 1 || !is(roots[0]!, word, 'settings')) return empty;
  const groups = plainElementChildren(roots[0]!)?.filter((node) => is(node, word, 'rsids'));
  if (groups?.length !== 1 || roots[0]!.getElementsByTagNameNS(word, 'rsids').length !== 1)
    return empty;
  const group = groups[0]!;
  if (Array.from(group.attributes).some((attribute) => attribute.namespaceURI !== xmlns))
    return empty;
  const records = plainElementChildren(group);
  if (!records) return empty;
  const values = new Set<Attr>();
  const seen = new Set<string>();
  let hadRoot = false;
  for (const record of records) {
    const original = is(record, word, 'rsidRoot');
    if ((!original && !is(record, word, 'rsid')) || (original && (hadRoot || values.size > 0)))
      return empty;
    const attributes = Array.from(record.attributes).filter(
      (attribute) => attribute.namespaceURI !== xmlns,
    );
    const value = attributes[0];
    if (
      attributes.length !== 1 ||
      !value ||
      value.namespaceURI !== word ||
      value.localName !== 'val' ||
      !/^[a-f0-9]{8}$/iu.test(value.value) ||
      plainElementChildren(record)?.length !== 0
    )
      return empty;
    if (original) hadRoot = true;
    else {
      const id = value.value.toUpperCase();
      if (seen.has(id)) return empty;
      seen.add(id);
      values.add(value);
    }
  }
  return values;
}

const paragraphProperties = new Set(
  'pStyle keepNext keepLines pageBreakBefore widowControl spacing ind jc textAlignment contextualSpacing suppressLineNumbers suppressAutoHyphens snapToGrid bidi adjustRightInd mirrorIndents textDirection outlineLvl tabs shd pBdr rPr'.split(
    ' ',
  ),
);
const runProperties = new Set(
  'rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish'.split(
    ' ',
  ),
);
const borderProperties = new Set('top left bottom right between bar'.split(' '));

function validateAttributes(element: Element): void {
  for (let i = 0; i < element.attributes.length; i += 1) {
    const attribute = element.attributes.item(i)!;
    if (
      attribute.namespaceURI !== xmlns &&
      attribute.namespaceURI !== word &&
      attribute.namespaceURI !== xmlNs &&
      !volatileAttribute(element, attribute)
    )
      unsupported();
  }
}

function validateProperties(element: Element, container: 'pPr' | 'rPr' | 'tabs' | 'pBdr'): void {
  if (!is(element, word, container)) unsupported();
  validateAttributes(element);
  const allowed =
    container === 'pPr'
      ? paragraphProperties
      : container === 'rPr'
        ? runProperties
        : container === 'pBdr'
          ? borderProperties
          : new Set(['tab']);
  const seen = new Set<string>();
  for (const child of elements(element)) {
    if (
      child.namespaceURI !== word ||
      !allowed.has(child.localName) ||
      (container !== 'tabs' && seen.has(child.localName))
    )
      unsupported();
    seen.add(child.localName);
    if (container === 'pPr' && ['rPr', 'tabs', 'pBdr'].includes(child.localName)) {
      validateProperties(child, child.localName as 'rPr' | 'tabs' | 'pBdr');
    } else {
      validateAttributes(child);
      if (elements(child).length) unsupported();
    }
  }
}

function paragraphText(paragraph: Element): string {
  validateAttributes(paragraph);
  let result = '';
  let propertiesSeen = false;
  let runSeen = false;
  for (const child of elements(paragraph)) {
    if (is(child, word, 'pPr')) {
      if (propertiesSeen || runSeen) unsupported();
      propertiesSeen = true;
      validateProperties(child, 'pPr');
      const styles = direct(child, word, 'pStyle');
      if (styles.length > 1 || (styles[0] && !attr(styles[0], 'val'))) unsupported();
      continue;
    }
    if (!is(child, word, 'r')) unsupported();
    runSeen = true;
    validateAttributes(child);
    let runPropertiesSeen = false;
    let contentSeen = false;
    for (const item of elements(child)) {
      validateAttributes(item);
      if (is(item, word, 'rPr')) {
        if (runPropertiesSeen || contentSeen) unsupported();
        runPropertiesSeen = true;
        validateProperties(item, 'rPr');
      } else if (is(item, word, 't')) {
        contentSeen = true;
        for (let i = 0; i < item.childNodes.length; i += 1)
          if (item.childNodes.item(i)!.nodeType !== 3) unsupported();
        result += item.textContent ?? '';
      } else if (is(item, word, 'tab') || is(item, word, 'cr') || is(item, word, 'br')) {
        contentSeen = true;
        if (
          elements(item).length ||
          (is(item, word, 'br') && ![null, 'textWrapping'].includes(attr(item, 'type')))
        )
          unsupported();
        result += is(item, word, 'tab') ? '\t' : '\n';
      } else unsupported();
    }
  }
  return result;
}

function knownBoundary(paragraph: Element, reportStage?: ReportRejectionStage): boolean {
  const reject = (reason: DocumentStyleReadRejectionReason) => {
    reportStage?.(reason);
    return false;
  };
  if (!is(paragraph, word, 'p')) return reject('body-boundary-element');
  if (paragraph.childNodes.length) return reject('body-boundary-content');
  if (paragraph.attributes.length !== 4) return reject('body-boundary-attribute-count');
  const names = new Set<string>();
  for (let i = 0; i < paragraph.attributes.length; i += 1) {
    const attribute = paragraph.attributes.item(i)!;
    if (!/^[\dA-F]{8}$/iu.test(attribute.value)) return reject('body-boundary-attribute-value');
    names.add(`${attribute.namespaceURI}|${attribute.localName}`);
  }
  if (!(
    names.has(`${word14}|paraId`) &&
    names.has(`${word14}|textId`) &&
    names.has(`${word}|rsidR`) &&
    names.has(`${word}|rsidRDefault`)
  ))
    return reject('body-boundary-attribute-names');
  if (paragraph.getAttributeNS(word14, 'textId') !== '77777777')
    return reject('body-boundary-text-id');
  if (attr(paragraph, 'rsidR') !== attr(paragraph, 'rsidRDefault'))
    return reject('body-boundary-session-ids');
  return true;
}

interface ParsedHeading {
  document: Document;
  body: Element;
  paragraph: Element;
  state: HeadingOoxmlState;
}

interface ParsedHeadingPackage {
  root: Element;
  parts: Map<string, Element>;
  main: Element;
  styles: Element;
  extensionPartName: string | undefined;
  aliases: ReadonlyMap<Attr, string>;
  emptySnapshotProofs: EmptySnapshotProofs;
  inertTaskpaneNodes: ReadonlySet<Element>;
}

function parseDocument(xml: string): Document {
  if (
    !xml ||
    xml.length > maximumXmlLength ||
    /<!DOCTYPE|<!ENTITY|<\?/iu.test(
      // Permit only Word's standard pre-root PI in the scan copy; retain the
      // original prolog in the parsed document and subsequent serialization.
      xml
        .replace(/^\s*<\?xml\s[^?]*\?>/u, '')
        .replace(
          /^[\t\n\r ]*<\?mso-application[\t\n\r ]+progid=(["'])Word\.Document\1[\t\n\r ]*\?>/u,
          '',
        ),
    ) ||
    typeof DOMParser === 'undefined' ||
    typeof XMLSerializer === 'undefined'
  )
    unsupported();
  let document: Document;
  try {
    document = new DOMParser().parseFromString(xml, 'application/xml');
  } catch {
    unsupported();
  }
  if (!document!.documentElement || document!.getElementsByTagNameNS('*', 'parsererror').length)
    unsupported();
  // Bound subsequent structural recursion even for unreferenced style metadata.
  const pending: { node: Node; depth: number }[] = [{ node: document!, depth: 0 }];
  let nodeCount = 0;
  while (pending.length) {
    const { node, depth } = pending.pop()!;
    if (depth > 80 || ++nodeCount > 100_000) unsupported();
    if (node.nodeType !== 1 && node.nodeType !== 9) continue;
    for (let index = 0; index < node.childNodes.length; index += 1)
      pending.push({ node: node.childNodes.item(index)!, depth: depth + 1 });
  }
  return document!;
}

/** Read-only proof for an unrelated complex paragraph; never authorizes a write. */
export function fingerprintHeadingContext(xml: string): string {
  const document = parseDocument(xml);
  if (!is(document.documentElement, packageNs, 'package')) unsupported();
  let aliases: ReadonlyMap<Attr, string> | undefined;
  let emptySnapshotProofs: EmptySnapshotProofs | undefined;
  let inertTaskpaneNodes: ReadonlySet<Element> | undefined;
  try {
    // Only a fully validated package graph can prove these two names are
    // aliases. Complex/unknown packages retain every raw name in their proof.
    const packageProof = inspectHeadingPackage(document);
    aliases = packageProof.aliases;
    emptySnapshotProofs = packageProof.emptySnapshotProofs;
    inertTaskpaneNodes = packageProof.inertTaskpaneNodes;
  } catch {
    // This remains a read-only proof and never authorizes a paragraph write.
  }
  return JSON.stringify(
    canonical(
      document.documentElement,
      false,
      packageSessionValues(document.documentElement),
      aliases,
      emptySnapshotProofs,
      inertTaskpaneNodes,
      packageDefaultZoomNodes(document.documentElement),
    ),
  );
}

function validateNoteSeparators(root: Element, kind: 'footnote' | 'endnote'): void {
  if (!is(root, word, `${kind}s`)) unsupported();
  for (let index = 0; index < root.attributes.length; index += 1) {
    const attribute = root.attributes.item(index)!;
    if (
      attribute.namespaceURI !== xmlns &&
      !(
        attribute.namespaceURI === 'http://schemas.openxmlformats.org/markup-compatibility/2006' &&
        attribute.localName === 'Ignorable'
      )
    )
      unsupported();
  }
  const seen = new Set<string>();
  for (const note of elements(root)) {
    const type = attr(note, 'type');
    if (
      !is(note, word, kind) ||
      !['separator', 'continuationSeparator'].includes(type ?? '') ||
      attr(note, 'id') !== (type === 'separator' ? '-1' : '0') ||
      seen.has(type!)
    )
      unsupported();
    seen.add(type!);
    validateAttributes(note);
    const paragraph = one(note, word, 'p');
    if (elements(note).length !== 1) unsupported();
    validateAttributes(paragraph);
    let markerCount = 0;
    for (const child of elements(paragraph)) {
      if (is(child, word, 'pPr')) {
        validateProperties(child, 'pPr');
        continue;
      }
      if (!is(child, word, 'r')) unsupported();
      validateAttributes(child);
      for (const item of elements(child)) {
        if (is(item, word, 'rPr')) validateProperties(item, 'rPr');
        else {
          if (!is(item, word, type!) || elements(item).length) unsupported();
          validateAttributes(item);
          markerCount += 1;
        }
      }
    }
    if (markerCount !== 1) unsupported();
  }
}

function plainAttributes(element: Element, allowed: string[], required: string[] = []): void {
  for (let index = 0; index < element.attributes.length; index += 1) {
    const attribute = element.attributes.item(index)!;
    if (
      attribute.namespaceURI !== xmlns &&
      (attribute.namespaceURI || !allowed.includes(attribute.localName))
    )
      unsupported();
  }
  if (required.some((name) => !element.getAttribute(name))) unsupported();
}

function validateWebextension(
  parts: Map<string, Element>,
  extensionPartName: string | undefined,
  reportStage?: ReportRejectionStage,
): { root: Element; emptySnapshot: Element | null } | undefined {
  const panes = parts.get('/word/webextensions/taskpanes.xml');
  const extension = extensionPartName ? parts.get(extensionPartName) : undefined;
  const relations = parts.get('/word/webextensions/_rels/taskpanes.xml.rels');
  if (!panes && !extension && !relations) return;
  reportStage?.('webextension-parts');
  if (!panes || !extension || !relations) unsupported();
  reportStage?.('webextension-taskpanes-root');
  if (!is(panes, taskpanes, 'taskpanes')) unsupported();
  reportStage?.('webextension-taskpanes-attributes');
  plainAttributes(panes, []);
  reportStage?.('webextension-taskpane-count');
  const pane = one(panes, taskpanes, 'taskpane');
  if (elements(panes).length !== 1) unsupported();
  reportStage?.('webextension-taskpane-attributes');
  plainAttributes(pane, ['dockstate', 'visibility', 'width', 'row']);
  reportStage?.('webextension-reference-shape');
  const reference = one(pane, taskpanes, 'webextensionref');
  if (elements(pane).length !== 1 || elements(reference).length) unsupported();
  reportStage?.('webextension-reference-id');
  const relationshipId = reference.getAttributeNS(officeRelationships.slice(0, -1), 'id');
  if (!relationshipId) unsupported();
  reportStage?.('webextension-reference-attributes');
  for (let index = 0; index < reference.attributes.length; index += 1) {
    const attribute = reference.attributes.item(index)!;
    if (
      attribute.namespaceURI !== xmlns &&
      !(attribute.namespaceURI === officeRelationships.slice(0, -1) && attribute.localName === 'id')
    )
      unsupported();
  }
  reportStage?.('webextension-relationship');
  const relation = one(relations, relationships, 'Relationship');
  if (elements(relations).length !== 1 || relation.getAttribute('Id') !== relationshipId)
    unsupported();
  reportStage?.('webextension-root');
  if (!is(extension, webextension, 'webextension')) unsupported();
  reportStage?.('webextension-attributes');
  plainAttributes(extension, ['id'], ['id']);
  reportStage?.('webextension-child-count');
  const children = elements(extension);
  const snapshots = children.filter((child) => is(child, webextension, 'snapshot'));
  if (snapshots.length > 1) {
    reportStage?.('webextension-snapshot-count');
    unsupported();
  }
  if (children.length !== 4 + snapshots.length) {
    // A fixed child category is enough to identify an absent/duplicate known
    // container without recording any input names or values. This branch
    // preserves the original rejection regardless of the diagnostic result.
    if (reportStage) {
      for (const [name, reason] of [
        ['reference', 'webextension-source-count'],
        ['alternateReferences', 'webextension-alternate-references-count'],
        ['bindings', 'webextension-bindings-count'],
        ['properties', 'webextension-properties-count'],
      ] as const) {
        if (children.filter((child) => is(child, webextension, name)).length !== 1) {
          reportStage(reason);
          break;
        }
      }
    }
    unsupported();
  }
  reportStage?.('webextension-source-count');
  const source = one(extension, webextension, 'reference');
  reportStage?.('webextension-source-attributes');
  plainAttributes(
    source,
    ['id', 'version', 'store', 'storeType'],
    ['id', 'version', 'store', 'storeType'],
  );
  reportStage?.('webextension-source-content');
  if (elements(source).length) unsupported();
  for (const [name, countReason, attributesReason, contentReason] of [
    [
      'alternateReferences',
      'webextension-alternate-references-count',
      'webextension-alternate-references-attributes',
      'webextension-alternate-references-content',
    ],
    [
      'bindings',
      'webextension-bindings-count',
      'webextension-bindings-attributes',
      'webextension-bindings-content',
    ],
  ] as const) {
    reportStage?.(countReason);
    const child = one(extension, webextension, name);
    reportStage?.(attributesReason);
    plainAttributes(child, []);
    reportStage?.(contentReason);
    if (elements(child).length) unsupported();
  }
  reportStage?.('webextension-properties-count');
  const properties = one(extension, webextension, 'properties');
  reportStage?.('webextension-properties-attributes');
  plainAttributes(properties, []);
  reportStage?.('webextension-property-shape');
  for (const property of elements(properties)) {
    reportStage?.('webextension-property-shape');
    if (!is(property, webextension, 'property') || elements(property).length) unsupported();
    reportStage?.('webextension-property-attributes');
    plainAttributes(property, ['name', 'value'], ['name']);
  }
  const emptySnapshot = snapshots[0] ?? null;
  if (emptySnapshot) {
    reportStage?.('webextension-snapshot-attributes');
    // Inspect the original DOM. Canonical proofs intentionally omit xmlns and
    // Word session metadata and cannot establish this attribute boundary.
    plainAttributes(emptySnapshot, []);
    reportStage?.('webextension-snapshot-content');
    for (let index = 0; index < emptySnapshot.childNodes.length; index += 1) {
      const child = emptySnapshot.childNodes.item(index)!;
      // Only XML whitespace text may accompany this empty optional marker.
      // Elements, CDATA, comments and other content are not proven empty.
      if (child.nodeType !== 3 || !/^[\t\n\r ]*$/u.test(child.nodeValue ?? '')) unsupported();
    }
  }
  return { root: extension, emptySnapshot };
}

/** Prove the complete original sidecar is this developer add-in's inert UI.
 * This runs only after the whole package relationship graph is validated. A
 * failed proof keeps the old fingerprints; it never broadens writable XML.
 * Omit exact nodes from proofs only, leaving the live DOM and writer untouched.
 */
function inertDeveloperTaskpaneNodes(
  packageRoot: Element,
  parts: Map<string, Element>,
  extensionPartName: string | undefined,
  extensionProof: ReturnType<typeof validateWebextension>,
): ReadonlySet<Element> {
  const keep = new Set<Element>();
  if (!extensionProof || !extensionPartName) return keep;
  // A .trim() emptiness test would also discard NBSP and other possible data.
  // Comments, CDATA (including empty CDATA) and non-XML whitespace never prove
  // these discarded wrappers or containers empty.
  const rawChildren = (node: Element): Element[] | undefined => {
    const children: Element[] = [];
    for (let index = 0; index < node.childNodes.length; index++) {
      const child = node.childNodes.item(index)!;
      if (child.nodeType === 1) children.push(child as Element);
      else if (child.nodeType !== 3 || !/^[\t\n\r ]*$/u.test(child.nodeValue ?? ''))
        return undefined;
    }
    return children;
  };
  const onlyAttributes = (node: Element, namespace: string, names: string[]) =>
    Array.from(node.attributes).every(
      (attribute) =>
        attribute.namespaceURI === xmlns ||
        (attribute.namespaceURI === namespace && names.includes(attribute.localName)),
    );
  const extension = extensionProof.root;
  const source = one(extension, webextension, 'reference');
  if (
    !Object.entries(inertDeveloperReference).every(
      ([name, value]) => source.getAttribute(name) === value,
    ) ||
    !/^\{[\da-f]{8}-[\da-f]{4}-[\da-f]{4}-[\da-f]{4}-[\da-f]{12}\}$/iu.test(
      extension.getAttribute('id') ?? '',
    )
  )
    return keep;
  for (const name of ['properties', 'bindings', 'alternateReferences'])
    if (rawChildren(one(extension, webextension, name))?.length !== 0) return keep;

  const panes = parts.get('/word/webextensions/taskpanes.xml')!;
  const pane = one(panes, taskpanes, 'taskpane');
  // The two dock strings were observed in the native fixtures. Other values
  // keep their old proof even though dockstate's schema type is a string.
  // Width/visibility/row accept only finite positive decimal, XML boolean and
  // unsigned-int UI values; arbitrary strings are not UI evidence.
  const width = pane.getAttribute('width') ?? '';
  const row = pane.getAttribute('row') ?? '';
  if (
    ['dockstate', 'visibility', 'width', 'row'].some((name) => !pane.hasAttribute(name)) ||
    !['', 'right'].includes(pane.getAttribute('dockstate')!) ||
    !['0', '1', 'false', 'true'].includes(pane.getAttribute('visibility')!) ||
    !/^(?:0|[1-9]\d*)(?:\.\d+)?$/u.test(width) ||
    !Number.isFinite(Number(width)) ||
    Number(width) <= 0 ||
    !/^(?:0|[1-9]\d*)$/u.test(row) ||
    Number(row) > 4_294_967_295
  )
    return keep;

  const rootRelations = parts.get('/_rels/.rels')!;
  const rootChildren = rawChildren(rootRelations);
  const rootEdge = rootChildren?.find(
    (node) => node.getAttribute('Type') === `${extensionRelationships}webextensiontaskpanes`,
  );
  const paneRelations = parts.get('/word/webextensions/_rels/taskpanes.xml.rels')!;
  const paneEdge = one(paneRelations, relationships, 'Relationship');
  if (
    rootChildren?.length !== 2 ||
    !rootEdge ||
    rawChildren(rootEdge)?.length !== 0 ||
    [rootEdge, paneEdge].some(
      (edge) => !/^[A-Za-z_][A-Za-z\d_.-]*$/u.test(edge.getAttribute('Id') ?? ''),
    )
  )
    return keep;

  const wrappers = rawChildren(packageRoot);
  if (!wrappers) return keep;
  const names = [
    '/word/webextensions/taskpanes.xml',
    extensionPartName,
    '/word/webextensions/_rels/taskpanes.xml.rels',
  ];
  const omit = new Set<Element>([rootEdge]);
  for (const name of names) {
    const wrapper = wrappers.find((node) => node.getAttributeNS(packageNs, 'name') === name);
    if (!wrapper || !onlyAttributes(wrapper, packageNs, ['name', 'contentType'])) return keep;
    const data = rawChildren(wrapper);
    if (
      data?.length !== 1 ||
      !is(data[0]!, packageNs, 'xmlData') ||
      !onlyAttributes(data[0]!, '', [])
    )
      return keep;
    const roots = rawChildren(data[0]!);
    if (roots?.length !== 1 || roots[0] !== parts.get(name)) return keep;
    // The prior strict schema validation checked every content element's
    // attributes and edges. Recheck all original child-node types and text,
    // rather than trusting canonical's filtered/whitespace-free tuples.
    const pending = [roots[0]!];
    while (pending.length) {
      const children = rawChildren(pending.pop()!);
      if (!children) return keep;
      pending.push(...children);
    }
    omit.add(wrapper);
    omit.add(roots[0]!);
  }
  return omit;
}

function inspectHeadingPackage(
  document: Document,
  reportStage?: ReportRejectionStage,
): ParsedHeadingPackage {
  reportStage?.('package-root');
  const root = document!.documentElement;
  if (!is(root, packageNs, 'package')) unsupported();
  const parts = new Map<string, Element>();
  let extensionPartName: string | undefined;
  let extensionNameAttribute: Attr | null = null;
  reportStage?.('package-element');
  for (const part of elements(root)) {
    reportStage?.('package-element');
    if (!is(part, packageNs, 'part')) unsupported();
    const name = part.getAttributeNS(packageNs, 'name');
    reportStage?.('package-name-missing');
    if (!name) unsupported();
    reportStage?.('package-name-duplicate');
    if (parts.has(name!)) unsupported();
    if (
      !/^\/(?:_rels\/\.rels|word\/(?:document\.xml|styles\.xml|settings\.xml|fontTable\.xml|webSettings\.xml|numbering\.xml|footnotes\.xml|endnotes\.xml|theme\/theme1\.xml|_rels\/document\.xml\.rels|webextensions\/(?:taskpanes\.xml|webextension(?:[1-9]\d*)?\.xml|_rels\/taskpanes\.xml\.rels)))$/u.test(
        name!,
      )
    ) {
      // Diagnostic categories are fixed tokens only. Invalid decimal aliases
      // (zero or leading zeros) remain outside the package-name allowlist.
      if (reportStage)
        reportStage(
          /^\/word\/webextensions\/webextension\d+\.xml$/u.test(name!)
            ? 'package-name-webextension-numbered'
            : /^\/word\/theme\/theme\d+\.xml$/u.test(name!)
              ? 'package-name-theme-numbered'
              : 'package-name-other',
        );
      unsupported();
    }
    if (isWebextensionPart(name!)) {
      reportStage?.('package-webextension-count');
      if (extensionPartName) unsupported();
      extensionPartName = name!;
      extensionNameAttribute = part.getAttributeNodeNS(packageNs, 'name');
      if (!extensionNameAttribute) unsupported();
    }
    const contentTypes: Record<string, string> = {
      '/_rels/.rels': 'application/vnd.openxmlformats-package.relationships+xml',
      '/word/_rels/document.xml.rels': 'application/vnd.openxmlformats-package.relationships+xml',
      '/word/document.xml':
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
      '/word/styles.xml':
        'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml',
      '/word/settings.xml':
        'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml',
      '/word/fontTable.xml':
        'application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml',
      '/word/webSettings.xml':
        'application/vnd.openxmlformats-officedocument.wordprocessingml.webSettings+xml',
      '/word/numbering.xml':
        'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml',
      '/word/theme/theme1.xml': 'application/vnd.openxmlformats-officedocument.theme+xml',
      '/word/footnotes.xml':
        'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
      '/word/endnotes.xml':
        'application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml',
      '/word/webextensions/taskpanes.xml': 'application/vnd.ms-office.webextensiontaskpanes+xml',
      '/word/webextensions/webextension.xml': 'application/vnd.ms-office.webextension+xml',
      '/word/webextensions/_rels/taskpanes.xml.rels':
        'application/vnd.openxmlformats-package.relationships+xml',
    };
    reportStage?.('package-content-type');
    if (
      part.getAttributeNS(packageNs, 'contentType') !==
      contentTypes[isWebextensionPart(name!) ? canonicalWebextensionPart : name!]
    )
      unsupported();
    reportStage?.('package-data-shape');
    const data = one(part, packageNs, 'xmlData');
    if (elements(part).length !== 1 || elements(data).length !== 1) unsupported();
    parts.set(name!, elements(data)[0]!);
  }
  const main = parts.get('/word/document.xml');
  const styles = parts.get('/word/styles.xml');
  const rootRelations = parts.get('/_rels/.rels');
  reportStage?.('package-required-document');
  if (!main) unsupported();
  reportStage?.('package-required-styles');
  if (!styles) unsupported();
  reportStage?.('package-required-root-relationships');
  if (!rootRelations) unsupported();
  reportStage?.('package-required-document-relationships');
  if (!parts.has('/word/_rels/document.xml.rels')) unsupported();
  reportStage?.('package-document-root');
  if (!is(main!, word, 'document')) unsupported();
  reportStage?.('package-styles-root');
  if (!is(styles!, word, 'styles')) unsupported();
  reportStage?.('relationships');
  const linkedParts = new Set<string>(['/_rels/.rels']);
  for (const [name, part] of parts) {
    if (!name.endsWith('.rels')) continue;
    if (!is(part, relationships, 'Relationships')) unsupported();
    const ids = new Set<string>();
    const types = new Set<string>();
    plainAttributes(part, []);
    for (const relation of elements(part)) {
      if (!is(relation, relationships, 'Relationship')) unsupported();
      plainAttributes(relation, ['Id', 'Type', 'Target'], ['Id', 'Type', 'Target']);
      if (elements(relation).length) unsupported();
      const id = relation.getAttribute('Id');
      const type = relation.getAttribute('Type');
      const target = relation.getAttribute('Target');
      if (!id || !type || ids.has(id) || types.has(type) || relation.hasAttribute('TargetMode'))
        unsupported();
      ids.add(id);
      types.add(type);
      if (name === '/_rels/.rels') {
        if (
          type === `${officeRelationships}officeDocument` &&
          ['word/document.xml', '/word/document.xml'].includes(target ?? '')
        ) {
          linkedParts.add('/word/document.xml');
        } else if (
          type === `${extensionRelationships}webextensiontaskpanes` &&
          ['word/webextensions/taskpanes.xml', '/word/webextensions/taskpanes.xml'].includes(
            target ?? '',
          )
        ) {
          linkedParts.add('/word/webextensions/taskpanes.xml');
        } else unsupported();
      } else if (name === '/word/webextensions/_rels/taskpanes.xml.rels') {
        if (
          !extensionPartName ||
          type !== `${extensionRelationships}webextension` ||
          ![extensionPartName.slice('/word/webextensions/'.length), extensionPartName].includes(
            target ?? '',
          ) ||
          elements(part).length !== 1
        )
          unsupported();
        linkedParts.add(extensionPartName!);
      } else {
        const allowed: Record<string, string> = {
          styles: 'styles.xml',
          settings: 'settings.xml',
          fontTable: 'fontTable.xml',
          webSettings: 'webSettings.xml',
          numbering: 'numbering.xml',
          theme: 'theme/theme1.xml',
          footnotes: 'footnotes.xml',
          endnotes: 'endnotes.xml',
        };
        const kind = type?.startsWith(officeRelationships)
          ? type.slice(officeRelationships.length)
          : '';
        const relative = allowed[kind];
        if (
          !relative ||
          ![relative, `/word/${relative}`].includes(target ?? '') ||
          !parts.has(`/word/${relative}`)
        )
          unsupported();
        linkedParts.add(`/word/${relative}`);
      }
    }
    if (name === '/word/_rels/document.xml.rels' && !types.has(`${officeRelationships}styles`))
      unsupported();
    if (name === '/_rels/.rels' && !types.has(`${officeRelationships}officeDocument`))
      unsupported();
  }
  for (const name of [
    '/word/footnotes.xml',
    '/word/endnotes.xml',
    '/word/webextensions/taskpanes.xml',
    ...(extensionPartName ? [extensionPartName] : []),
  ])
    if (parts.has(name) !== linkedParts.has(name)) unsupported();
  reportStage?.('note-separators');
  for (const kind of ['footnote', 'endnote'] as const) {
    const notes = parts.get(`/word/${kind}s.xml`);
    if (notes) validateNoteSeparators(notes, kind);
  }
  reportStage?.('webextension');
  const extensionProof = validateWebextension(parts, extensionPartName, reportStage);
  reportStage?.('support-roots');
  for (const [name, localName] of [
    ['/word/settings.xml', 'settings'],
    ['/word/fontTable.xml', 'fonts'],
    ['/word/webSettings.xml', 'webSettings'],
    ['/word/numbering.xml', 'numbering'],
  ] as const) {
    const root = parts.get(name);
    if (root && !is(root, word, localName)) unsupported();
  }
  const theme = parts.get('/word/theme/theme1.xml');
  if (theme && !is(theme, 'http://schemas.openxmlformats.org/drawingml/2006/main', 'theme'))
    unsupported();
  reportStage?.('document-settings');
  const settings = parts.get('/word/settings.xml');
  if (
    settings &&
    ['trackRevisions', 'documentProtection', 'writeProtection'].some(
      (name) => settings.getElementsByTagNameNS(word, name).length,
    )
  )
    unsupported();
  const aliases = new Map<Attr, string>();
  const emptySnapshotProofs = new Map<Element, Element | null>();
  if (extensionProof) emptySnapshotProofs.set(extensionProof.root, extensionProof.emptySnapshot);
  if (extensionNameAttribute) {
    // The unique sidecar, exact content type, pane reference and sole resolved
    // relationship have all been validated. Normalize only these exact Attr
    // instances; keep IDs, extension data, other targets and the DOM unchanged.
    const relation = one(
      parts.get('/word/webextensions/_rels/taskpanes.xml.rels')!,
      relationships,
      'Relationship',
    );
    const target = relation.getAttributeNode('Target');
    if (!target) unsupported();
    aliases.set(extensionNameAttribute, canonicalWebextensionPart);
    aliases.set(target, canonicalWebextensionPart);
  }
  return {
    root,
    parts,
    main: main!,
    styles: styles!,
    extensionPartName,
    aliases,
    emptySnapshotProofs,
    inertTaskpaneNodes: inertDeveloperTaskpaneNodes(root, parts, extensionPartName, extensionProof),
  };
}

function parse(
  xml: string,
  expectedText?: string,
  expectedStyle?: SafeHeadingStyle,
  reportStage?: ReportRejectionStage,
): ParsedHeading {
  const document = parseDocument(xml);
  const {
    root,
    parts,
    main,
    styles,
    extensionPartName,
    aliases,
    emptySnapshotProofs,
    inertTaskpaneNodes,
  } = inspectHeadingPackage(document, reportStage);
  reportStage?.('body-structure');
  const body = one(main!, word, 'body');
  if (elements(main!).length !== 1) unsupported();
  const contents = elements(body);
  const paragraph = contents[0];
  reportStage?.('body-first-paragraph');
  if (!paragraph || !is(paragraph, word, 'p')) unsupported();
  // Range getOoxml can append this exact metadata-only boundary and final
  // section context. Neither belongs to the paragraph range being replaced.
  if (contents.length !== 1) {
    reportStage?.('body-child-count');
    if (contents.length !== 3) unsupported();
    if (!knownBoundary(contents[1]!, reportStage)) unsupported();
    reportStage?.('body-terminal-section');
    if (!is(contents[2]!, word, 'sectPr')) unsupported();
  }
  reportStage?.('paragraph-structure');
  const text = paragraphText(paragraph!);
  reportStage?.('expected-text');
  if (expectedText !== undefined && expectedText !== text && expectedText !== `${text}\r`)
    unsupported();

  reportStage?.('style-definitions');
  const definitions = new Map<string, Element>();
  const styleIds: Partial<Record<SafeHeadingStyle, string>> = {};
  let defaultId: string | undefined;
  for (const style of direct(styles!, word, 'style')) {
    const id = attr(style, 'styleId');
    if (!id || definitions.has(id)) unsupported();
    definitions.set(id!, style);
    if (attr(style, 'type') !== 'paragraph') continue;
    const names = direct(style, word, 'name');
    if (names.length !== 1) unsupported();
    const name = attr(names[0]!, 'val')?.toLowerCase();
    const builtin: SafeHeadingStyle | undefined =
      name === 'normal'
        ? 'Normal'
        : /^heading [123]$/u.test(name ?? '')
          ? (`Heading${name!.at(-1)}` as SafeHeadingStyle)
          : undefined;
    if (flag(attr(style, 'default'))) {
      if (defaultId) unsupported();
      defaultId = id!;
    }
    if (!builtin || flag(attr(style, 'customStyle'))) continue;
    if (styleIds[builtin]) unsupported();
    styleIds[builtin] = id!;
  }
  if (!defaultId || defaultId !== styleIds.Normal) unsupported();
  const pPr = direct(paragraph!, word, 'pPr')[0];
  const pStyle = pPr ? direct(pPr, word, 'pStyle')[0] : undefined;
  const originalStyleId = pStyle ? attr(pStyle, 'val') : null;
  reportStage?.('expected-style');
  if (expectedStyle && (originalStyleId ?? defaultId) !== styleIds[expectedStyle]) unsupported();

  reportStage?.('style-closure');
  const referenced = new Set<string>(Object.values(styleIds));
  if (originalStyleId) referenced.add(originalStyleId);
  // Separator styles can depend on ordinary definitions too; importing an
  // unchanged sidecar must not hide changes to its explicit style ancestry.
  for (const container of [
    paragraph!,
    parts.get('/word/footnotes.xml'),
    parts.get('/word/endnotes.xml'),
  ]) {
    if (!container) continue;
    for (const name of ['pStyle', 'rStyle']) {
      const links = container.getElementsByTagNameNS(word, name);
      for (let i = 0; i < links.length; i += 1) {
        const id = attr(links.item(i)!, 'val');
        if (!id) unsupported();
        referenced.add(id!);
      }
    }
  }
  for (const id of referenced) {
    const definition = definitions.get(id);
    if (
      !definition ||
      ['numPr', 'sectPr', 'pPrChange', 'rPrChange'].some(
        (name) => definition.getElementsByTagNameNS(word, name).length,
      )
    )
      unsupported();
    for (const name of ['basedOn', 'link', 'next']) {
      const links = direct(definition!, word, name);
      if (links.length > 1) unsupported();
      const linkedId = links[0] ? attr(links[0], 'val') : null;
      if (links[0] && !linkedId) unsupported();
      if (linkedId) referenced.add(linkedId);
    }
  }
  reportStage?.('fingerprint');
  const sessionValues = packageSessionValues(root);
  const defaultZoomNodes = packageDefaultZoomNodes(root);
  const support = [...parts]
    .filter(
      ([name, node]) =>
        name !== '/word/document.xml' &&
        name !== '/word/styles.xml' &&
        !inertTaskpaneNodes.has(node),
    )
    .sort(([a], [b]) => a.localeCompare(b))
    .map(([name, node]) => [
      name === extensionPartName ? canonicalWebextensionPart : name,
      canonical(
        node,
        false,
        sessionValues,
        aliases,
        emptySnapshotProofs,
        inertTaskpaneNodes,
        defaultZoomNodes,
      ),
    ]);
  const styleSupport = [...referenced].sort().map((id) => [id, canonical(definitions.get(id)!)]);
  const defaults = direct(styles!, word, 'docDefaults').map((node) => canonical(node));
  return {
    document: document!,
    body,
    paragraph: paragraph!,
    state: {
      xml,
      origin: { styleId: originalStyleId, hadParagraphProperties: !!pPr },
      styleIds,
      fingerprint: JSON.stringify([canonical(paragraph!, true), styleSupport, defaults, support]),
    },
  };
}

export function inspectHeadingOoxml(
  xml: string,
  expectedText?: string,
  expectedStyle?: SafeHeadingStyle,
): HeadingOoxmlState {
  let reason: DocumentStyleReadRejectionReason = 'xml-document';
  try {
    return parse(
      xml,
      expectedText,
      expectedStyle,
      import.meta.env.DEV
        ? (stage) => {
            reason = stage;
          }
        : undefined,
    ).state;
  } catch (error) {
    if (import.meta.env.DEV && error instanceof HelperError) rejectionReasons.set(error, reason);
    throw error;
  }
}

function rewriteHeadingStyle(
  parsed: ParsedHeading,
  style: HeadingStyleOrigin,
  mergeCarrier?: Element,
): string {
  const { document, paragraph, body } = parsed;
  let pPr = direct(paragraph, word, 'pPr')[0];
  if (!pPr && style.styleId !== null) {
    pPr = document.createElementNS(word, 'w:pPr');
    paragraph.insertBefore(pPr, paragraph.firstChild);
  }
  const existing = pPr ? direct(pPr, word, 'pStyle')[0] : undefined;
  if (style.styleId === null) {
    if (existing) pPr!.removeChild(existing);
  } else {
    if (!Object.values(parsed.state.styleIds).includes(style.styleId)) unsupported();
    const node = existing ?? document.createElementNS(word, 'w:pStyle');
    node.setAttributeNS(word, 'w:val', style.styleId);
    if (!existing) pPr!.insertBefore(node, pPr!.firstChild);
  }
  if (pPr && !style.hadParagraphProperties && !elements(pPr).length) paragraph.removeChild(pPr);
  for (const child of elements(body).slice(1)) if (child !== mergeCarrier) body.removeChild(child);
  return new XMLSerializer().serializeToString(document);
}

/** Rebuilds no body text: produces the existing single-paragraph planning form. */
export function replaceHeadingStyle(xml: string, style: HeadingStyleOrigin): string {
  return rewriteHeadingStyle(parse(xml), style);
}

/**
 * Writer-only form: Word can merge the last incoming paragraph with its
 * destination and retain the destination style. Retain only the already
 * recognized export boundary as that last paragraph; never synthesize one,
 * replay sectPr, expand the host range, or delete a host paragraph. The normal
 * reader deliberately does not accept this two-paragraph insertion form.
 */
export function replaceHeadingStyleForWrite(xml: string, style: HeadingStyleOrigin): string {
  const parsed = parse(xml);
  const contents = elements(parsed.body);
  if (contents.length !== 3 || !knownBoundary(contents[1]!) || !is(contents[2]!, word, 'sectPr'))
    throw new HelperError('UNAVAILABLE', '宿主未提供可验证的标题范围边界，无法安全写入。');
  return rewriteHeadingStyle(parsed, style, contents[1]);
}
