import type { TemplateParagraphProperties } from '../../features/document-styles/template-spec';
import {
  applyTemplateParagraphOoxml,
  fingerprintTemplateParagraphOoxml,
  planTemplateParagraphOoxml,
  restoreTemplateParagraphOoxml,
  type TemplateParagraphOoxmlPlan,
  type TemplateParagraphOoxmlReceipt,
} from './template-ooxml';

const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const word14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const packageNs = 'http://schemas.microsoft.com/office/2006/xmlPackage';
const relationships = 'http://schemas.openxmlformats.org/package/2006/relationships';
const officeRelationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const xmlns = 'http://www.w3.org/2000/xmlns/';
const xmlNamespace = 'http://www.w3.org/XML/1998/namespace';
const compatibility = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const mainPart = '/word/document.xml' as const;

/** Pure package transforms only; no XML shape proves a native range or carrier. */
export const templateNativeParagraphOoxmlScope = Object.freeze({
  status: 'pure-flat-opc-paragraph-bridge-only' as const,
  nativeVerified: false as const,
  writePermission: false as const,
  restorePermission: false as const,
});

export const templateNativeParagraphOoxmlLimits = Object.freeze({
  maximumXmlLength: 1_000_000,
  maximumNodes: 25_000,
  maximumDepth: 32,
  maximumParts: 6,
  maximumAttributes: 64,
  maximumNamespaces: 64,
  maximumStyles: 128,
  maximumFonts: 128,
});

export class TemplateNativeParagraphOoxmlError extends Error {
  constructor(
    readonly code: 'UNSUPPORTED_PACKAGE' | 'INVALID_HANDLE' | 'CONFLICT' | 'CARRIER_UNPROVEN',
    message: string,
  ) {
    super(message);
    this.name = 'TemplateNativeParagraphOoxmlError';
  }
}

type Scope = typeof templateNativeParagraphOoxmlScope;
type BodyShape =
  'single-paragraph' | 'paragraph-and-section-context' | 'paragraph-boundary-and-section-context';
const target = Object.freeze({ partName: mainPart, bodyElementIndex: 0 as const });

export interface TemplateNativeParagraphOoxmlObservation extends Scope {
  readonly kind: 'template-native-paragraph-observation';
  readonly target: typeof target;
  readonly bodyShape: BodyShape;
  readonly carrier: 'missing' | 'unverified-terminal-boundary';
  readonly paragraphXml: string;
  readonly paragraphFingerprint: string;
  readonly packageFingerprint: string;
  readonly contextFingerprint: string;
}

export interface TemplateNativeParagraphOoxmlPlan extends Scope {
  readonly kind: 'template-native-paragraph-plan';
  readonly target: typeof target;
  readonly bodyShape: BodyShape;
  readonly beforePackageFingerprint: string;
  readonly afterPackageFingerprint: string;
  readonly beforeParagraphFingerprint: string;
  readonly afterParagraphFingerprint: string;
  readonly contextFingerprint: string;
  readonly properties: Readonly<TemplateParagraphProperties>;
}

export interface TemplateNativeParagraphOoxmlReceipt extends Scope {
  readonly kind: 'template-native-paragraph-receipt';
  readonly target: typeof target;
  readonly beforePackageFingerprint: string;
  readonly afterPackageFingerprint: string;
  readonly contextFingerprint: string;
}

export interface TemplateNativeParagraphOoxmlResult extends Scope {
  /** Complete proof package, retaining section context. Never pass to insertOoxml. */
  readonly kind: 'template-native-paragraph-proof-package';
  readonly xml: string;
  readonly packageFingerprint: string;
  readonly paragraphFingerprint: string;
  readonly contextFingerprint: string;
}

interface ParsedPackage {
  document: Document;
  root: Element;
  body: Element;
  paragraph: Element;
  prolog: string;
  epilog: string;
  bodyShape: BodyShape;
  fragment: string;
  injectedNamespaces: ReadonlyMap<string, string>;
}
const plans = new WeakMap<TemplateNativeParagraphOoxmlPlan, TemplateParagraphOoxmlPlan>();
const receipts = new WeakMap<TemplateNativeParagraphOoxmlReceipt, TemplateParagraphOoxmlReceipt>();

function unsupported(message: string): never {
  throw new TemplateNativeParagraphOoxmlError('UNSUPPORTED_PACKAGE', message);
}
function conflict(): never {
  throw new TemplateNativeParagraphOoxmlError('CONFLICT', 'The complete Flat OPC package changed.');
}
const whitespace = (value: string) => /^[\t\n\r ]*$/u.test(value);
function validCharacters(value: string): boolean {
  for (const character of value) {
    const code = character.codePointAt(0)!;
    if (
      (code < 32 && ![9, 10, 13].includes(code)) ||
      (code >= 0xd800 && code <= 0xdfff) ||
      code === 0xfffe ||
      code === 0xffff
    )
      return false;
  }
  return true;
}
function is(element: Element, ns: string, name: string): boolean {
  return element.namespaceURI === ns && element.localName === name;
}
function children(element: Element): Element[] {
  const result: Element[] = [];
  for (const child of Array.from(element.childNodes)) {
    if (child.nodeType === 1) result.push(child as Element);
    else if (child.nodeType !== 3 || !whitespace(child.nodeValue ?? ''))
      unsupported('Expected element children and XML whitespace only.');
  }
  return result;
}
type Rule = (value: string) => boolean;
const values =
  (...allowed: string[]): Rule =>
  (value) =>
    allowed.includes(value);
const integer =
  (minimum: number, maximum: number): Rule =>
  (value) =>
    /^(?:0|[1-9]\d*|-[1-9]\d*)$/u.test(value) &&
    Number.isSafeInteger(Number(value)) &&
    Number(value) >= minimum &&
    Number(value) <= maximum;
const label: Rule = (value) =>
  value.length > 0 &&
  value.length <= 200 &&
  value === value.trim() &&
  !/[\u0000-\u001f]/u.test(value);
const hexId: Rule = (value) => /^[\da-f]{8}$/iu.test(value);
const onOff = values('0', '1', 'true', 'false', 'on', 'off');
function attributes(
  element: Element,
  rules: Readonly<Record<string, Rule>>,
  required: readonly string[] = [],
  ns: string | null = word,
): void {
  for (const attribute of Array.from(element.attributes)) {
    if (attribute.namespaceURI === xmlns) continue;
    if (
      (attribute.namespaceURI ?? null) !== ns ||
      !Object.hasOwn(rules, attribute.localName) ||
      !rules[attribute.localName]!(attribute.value)
    )
      unsupported('Unknown, malformed or foreign attribute.');
  }
  if (required.some((name) => !element.hasAttributeNS(ns, name)))
    unsupported('Missing required attribute.');
}
function leaf(element: Element): void {
  if (element.childNodes.length) unsupported('Expected an empty property element.');
}
function rootAttributes(element: Element): void {
  for (const attribute of Array.from(element.attributes)) {
    if (attribute.namespaceURI === xmlns) continue;
    if (
      attribute.namespaceURI !== compatibility ||
      attribute.localName !== 'Ignorable' ||
      !attribute.value ||
      attribute.value !== attribute.value.trim()
    )
      unsupported('Unsupported root attribute.');
    const prefixes = attribute.value.split(/[\t\n\r ]+/u);
    if (
      new Set(prefixes).size !== prefixes.length ||
      prefixes.some(
        (prefix) => !/^[A-Za-z_][\w.-]*$/u.test(prefix) || !element.lookupNamespaceURI(prefix),
      )
    )
      unsupported('Invalid compatibility namespace list.');
  }
}

function parseXml(xml: string): { document: Document; prolog: string; epilog: string } {
  if (
    typeof xml !== 'string' ||
    !xml ||
    xml.length > templateNativeParagraphOoxmlLimits.maximumXmlLength ||
    !validCharacters(xml) ||
    typeof DOMParser === 'undefined' ||
    typeof XMLSerializer === 'undefined'
  )
    unsupported('Expected bounded XML and a real XML DOM.');
  let source = xml;
  let prolog = '';
  // Retain these exact pre-root bytes ourselves: browsers omit XML declarations.
  for (const pattern of [
    /^<\?xml[\t\n\r ]+version=(["'])1\.0\1(?:[\t\n\r ]+encoding=(["'])(?:UTF-8|utf-8)\2)?(?:[\t\n\r ]+standalone=(["'])(?:yes|no)\3)?[\t\n\r ]*\?>/u,
    /^[\t\n\r ]*<\?mso-application[\t\n\r ]+progid=(["'])Word\.Document\1[\t\n\r ]*\?>/u,
    /^[\t\n\r ]*/u,
  ]) {
    const match = pattern.exec(source);
    if (match) {
      prolog += match[0];
      source = source.slice(match[0].length);
    }
  }
  const epilog = /[\t\n\r ]*$/u.exec(source)![0];
  source = source.slice(0, source.length - epilog.length);
  if (/<!|<\?/u.test(source))
    unsupported('Declarations, comments, CDATA and other PI are unsupported.');
  let document: Document;
  try {
    document = new DOMParser().parseFromString(source, 'application/xml');
  } catch {
    unsupported('Malformed XML.');
  }
  const root = document!.documentElement;
  if (
    !root ||
    document!.getElementsByTagNameNS('*', 'parsererror').length ||
    Array.from(document!.childNodes).some((node) => node !== root)
  )
    unsupported('Expected exactly one XML root.');
  const pending: Array<{ node: Node; depth: number }> = [{ node: root, depth: 0 }];
  let count = 0;
  while (pending.length) {
    const { node, depth } = pending.pop()!;
    if (
      ++count > templateNativeParagraphOoxmlLimits.maximumNodes ||
      depth > templateNativeParagraphOoxmlLimits.maximumDepth
    )
      unsupported('XML node or depth budget exceeded.');
    if (node.nodeType === 3) {
      if (!validCharacters(node.nodeValue ?? '')) unsupported('Invalid decoded XML characters.');
      continue;
    }
    if (node.nodeType !== 1) unsupported('Only elements and text are supported.');
    const element = node as Element;
    if (
      !element.namespaceURI ||
      element.lookupNamespaceURI(element.prefix) !== element.namespaceURI ||
      element.attributes.length > templateNativeParagraphOoxmlLimits.maximumAttributes
    )
      unsupported('Invalid namespace binding or attribute budget.');
    const names = new Set<string>();
    for (const attribute of Array.from(element.attributes)) {
      const name = JSON.stringify([attribute.namespaceURI ?? '', attribute.localName]);
      if (names.has(name) || !validCharacters(attribute.value))
        unsupported('Duplicate expanded attribute or invalid decoded value.');
      names.add(name);
      if (attribute.namespaceURI === xmlns) {
        const prefix = attribute.name === 'xmlns' ? '' : attribute.localName;
        if (
          prefix === 'xmlns' ||
          attribute.value === xmlns ||
          (prefix === 'xml') !== (attribute.value === xmlNamespace) ||
          (prefix !== '' && !attribute.value)
        )
          unsupported('Invalid namespace declaration.');
      } else if (
        (attribute.prefix &&
          (!attribute.namespaceURI ||
            (attribute.prefix === 'xml'
              ? attribute.namespaceURI !== xmlNamespace
              : element.lookupNamespaceURI(attribute.prefix) !== attribute.namespaceURI))) ||
        (!attribute.prefix && attribute.namespaceURI)
      )
        unsupported('Invalid attribute namespace binding.');
    }
    for (const child of Array.from(node.childNodes))
      pending.push({ node: child, depth: depth + 1 });
  }
  return { document: document!, prolog, epilog };
}

function namespaces(element: Element): Map<string, string> {
  const ancestors: Element[] = [];
  for (let node: Node | null = element; node?.nodeType === 1; node = node.parentNode)
    ancestors.unshift(node as Element);
  const result = new Map<string, string>();
  for (const ancestor of ancestors)
    for (const attribute of Array.from(ancestor.attributes))
      if (attribute.namespaceURI === xmlns) result.set(attribute.name, attribute.value);
  if (result.size > templateNativeParagraphOoxmlLimits.maximumNamespaces)
    unsupported('In-scope namespace budget exceeded.');
  return new Map([...result].sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0)));
}
function standalone(element: Element): { xml: string; injected: ReadonlyMap<string, string> } {
  const copy = element.cloneNode(true) as Element;
  const injected = new Map<string, string>();
  for (const [name, value] of namespaces(element))
    if (!copy.hasAttribute(name)) {
      copy.setAttributeNS(xmlns, name, value);
      injected.set(name, value);
    }
  return { xml: new XMLSerializer().serializeToString(copy), injected };
}
function validateFormatting(property: Element): void {
  const prefix = property.prefix;
  if (!prefix || !['pPr', 'rPr'].includes(property.localName))
    unsupported('Unknown style formatting.');
  const paragraph = property.ownerDocument.createElementNS(word, `${prefix}:p`);
  for (const [name, value] of namespaces(property)) paragraph.setAttributeNS(xmlns, name, value);
  const parent =
    property.localName === 'pPr'
      ? paragraph
      : paragraph.appendChild(property.ownerDocument.createElementNS(word, `${prefix}:r`));
  parent.appendChild(property.cloneNode(true));
  validateParagraph(new XMLSerializer().serializeToString(paragraph));
}

function validateParagraph(xml: string): void {
  try {
    fingerprintTemplateParagraphOoxml(xml);
  } catch {
    unsupported('The target or style formatting exceeds the paragraph profile.');
  }
}

function validateStyles(root: Element, main: Element): void {
  if (!is(root, word, 'styles')) unsupported('Wrong styles part root.');
  rootAttributes(root);
  const definitions = new Map<
    string,
    { type: string; basedOn: string | null; link: string | null }
  >();
  const defaultTypes = new Set<string>();
  let defaultsSeen = false;
  for (const child of children(root)) {
    if (is(child, word, 'docDefaults') && !defaultsSeen && !definitions.size) {
      defaultsSeen = true;
      attributes(child, {});
      let previous = -1;
      for (const container of children(child)) {
        const index = ['rPrDefault', 'pPrDefault'].indexOf(container.localName);
        if (container.namespaceURI !== word || index <= previous || index < 0)
          unsupported('Unsupported default formatting container.');
        previous = index;
        attributes(container, {});
        const properties = children(container);
        if (properties.length !== 1 || !is(properties[0]!, word, index === 0 ? 'rPr' : 'pPr'))
          unsupported('Unsupported default formatting.');
        validateFormatting(properties[0]!);
      }
      continue;
    }
    if (!is(child, word, 'style')) unsupported('Unknown styles child.');
    attributes(
      child,
      {
        type: values('paragraph', 'character'),
        styleId: label,
        default: onOff,
        customStyle: onOff,
      },
      ['type', 'styleId'],
    );
    const id = child.getAttributeNS(word, 'styleId')!;
    const type = child.getAttributeNS(word, 'type')!;
    if (definitions.has(id) || definitions.size >= templateNativeParagraphOoxmlLimits.maximumStyles)
      unsupported('Duplicate style or style budget exceeded.');
    if (['1', 'true', 'on'].includes(child.getAttributeNS(word, 'default') ?? '')) {
      if (defaultTypes.has(type)) unsupported('Duplicate default style.');
      defaultTypes.add(type);
    }
    const seen = new Set<string>();
    let basedOn: string | null = null;
    let link: string | null = null;
    for (const property of children(child)) {
      const name = property.localName;
      if (property.namespaceURI !== word || seen.has(name))
        unsupported('Duplicate or foreign style property.');
      seen.add(name);
      if (['pPr', 'rPr'].includes(name)) {
        if (type === 'character' && name === 'pPr')
          unsupported('Character style paragraph properties are outside the profile.');
        validateFormatting(property);
      } else if (['name', 'basedOn', 'next', 'link'].includes(name)) {
        attributes(property, { val: label }, ['val']);
        leaf(property);
        if (name === 'basedOn') basedOn = property.getAttributeNS(word, 'val');
        if (name === 'link') link = property.getAttributeNS(word, 'val');
      } else if (name === 'uiPriority') {
        attributes(property, { val: integer(0, 99) }, ['val']);
        leaf(property);
      } else if (['qFormat', 'semiHidden', 'unhideWhenUsed'].includes(name)) {
        attributes(property, { val: onOff });
        leaf(property);
      } else unsupported('Unknown style property.');
    }
    if (!seen.has('name')) unsupported('Missing explicit style name.');
    definitions.set(id, { type, basedOn, link });
  }
  for (const style of children(root).filter((element) => is(element, word, 'style'))) {
    const id = style.getAttributeNS(word, 'styleId')!;
    const owner = definitions.get(id)!;
    for (const reference of children(style).filter((element) =>
      ['basedOn', 'next', 'link'].includes(element.localName),
    )) {
      const linked = definitions.get(reference.getAttributeNS(word, 'val')!);
      if (
        !linked ||
        (reference.localName === 'basedOn' && linked.type !== owner.type) ||
        (reference.localName === 'next' &&
          (owner.type !== 'paragraph' || linked.type !== 'paragraph')) ||
        (reference.localName === 'link' && (linked.type === owner.type || linked.link !== id))
      )
        unsupported('Dangling or incompatible style dependency.');
    }
    const ancestry = new Set<string>();
    let ancestor: string | null = id;
    while (ancestor !== null) {
      if (ancestry.has(ancestor)) unsupported('Cyclic basedOn style dependency.');
      ancestry.add(ancestor);
      const definition = definitions.get(ancestor);
      if (!definition) unsupported('Dangling basedOn style dependency.');
      ancestor = definition.basedOn;
    }
  }
  for (const owner of [root, main])
    for (const [name, type] of [
      ['pStyle', 'paragraph'],
      ['rStyle', 'character'],
    ] as const)
      for (const reference of Array.from(owner.getElementsByTagNameNS(word, name)))
        if (definitions.get(reference.getAttributeNS(word, 'val')!)?.type !== type)
          unsupported('Unresolved paragraph/run style.');
}

function validateSettings(root: Element): void {
  if (!is(root, word, 'settings')) unsupported('Wrong settings part root.');
  rootAttributes(root);
  const seen = new Set<string>();
  for (const property of children(root)) {
    const name = property.localName;
    if (property.namespaceURI !== word || seen.has(name))
      unsupported('Duplicate or foreign setting.');
    seen.add(name);
    if (name === 'rsids') {
      attributes(property, {});
      const ids = new Set<string>();
      let rootSeen = false;
      for (const entry of children(property)) {
        if (entry.namespaceURI !== word || !['rsidRoot', 'rsid'].includes(entry.localName))
          unsupported('Unknown session record.');
        attributes(entry, { val: hexId }, ['val']);
        leaf(entry);
        const id = entry.getAttributeNS(word, 'val')!;
        if (entry.localName === 'rsidRoot') {
          if (rootSeen || ids.size) unsupported('Duplicate or misplaced session root.');
          rootSeen = true;
        } else {
          if (ids.has(id) || ids.size >= 128)
            unsupported('Duplicate session ID or session budget exceeded.');
          ids.add(id);
        }
      }
      continue;
    }
    if (name === 'zoom')
      attributes(
        property,
        { percent: integer(10, 500), val: values('none', 'fullPage', 'bestFit', 'textFit') },
        ['percent'],
      );
    else if (name === 'view')
      attributes(
        property,
        { val: values('none', 'print', 'outline', 'masterPages', 'normal', 'web') },
        ['val'],
      );
    else if (name === 'proofState')
      attributes(property, {
        spelling: values('clean', 'dirty'),
        grammar: values('clean', 'dirty'),
      });
    else if (name === 'defaultTabStop') attributes(property, { val: integer(1, 31680) }, ['val']);
    else if (name === 'characterSpacingControl')
      attributes(
        property,
        {
          val: values('doNotCompress', 'compressPunctuation', 'compressPunctuationAndJapaneseKana'),
        },
        ['val'],
      );
    else if (name === 'compat') attributes(property, {});
    else unsupported('Unknown, protected or revision setting.');
    leaf(property);
  }
}

function validateFonts(root: Element): void {
  if (!is(root, word, 'fonts')) unsupported('Wrong font table part root.');
  rootAttributes(root);
  const names = new Set<string>();
  for (const font of children(root)) {
    if (!is(font, word, 'font')) unsupported('Unknown font table child.');
    attributes(font, { name: label }, ['name']);
    const name = font.getAttributeNS(word, 'name')!;
    if (names.has(name) || names.size >= templateNativeParagraphOoxmlLimits.maximumFonts)
      unsupported('Duplicate font or font budget exceeded.');
    names.add(name);
    const seen = new Set<string>();
    for (const property of children(font)) {
      const kind = property.localName;
      if (property.namespaceURI !== word || seen.has(kind))
        unsupported('Duplicate or foreign font property.');
      seen.add(kind);
      if (kind === 'altName') attributes(property, { val: label }, ['val']);
      else if (kind === 'panose1')
        attributes(property, { val: (value) => /^[\da-f]{20}$/iu.test(value) }, ['val']);
      else if (kind === 'charset')
        attributes(property, { val: (value) => /^[\da-f]{2}$/iu.test(value) }, ['val']);
      else if (kind === 'family')
        attributes(
          property,
          { val: values('auto', 'decorative', 'modern', 'roman', 'script', 'swiss') },
          ['val'],
        );
      else if (kind === 'pitch')
        attributes(property, { val: values('default', 'fixed', 'variable') }, ['val']);
      else if (kind === 'sig')
        attributes(
          property,
          Object.fromEntries(
            ['usb0', 'usb1', 'usb2', 'usb3', 'csb0', 'csb1'].map((key) => [key, hexId]),
          ),
          ['usb0', 'usb1', 'usb2', 'usb3', 'csb0', 'csb1'],
        );
      else unsupported('Unknown font property or embedded font.');
      leaf(property);
    }
  }
}

function validateSection(section: Element): void {
  if (!is(section, word, 'sectPr')) unsupported('Missing terminal section context.');
  attributes(section, { rsidR: hexId, rsidRPr: hexId, rsidSect: hexId });
  const order = ['type', 'pgSz', 'pgMar', 'cols', 'docGrid'];
  let previous = -1;
  for (const property of children(section)) {
    const name = property.localName;
    const index = order.indexOf(name);
    if (property.namespaceURI !== word || index < 0 || index <= previous)
      unsupported('Unsupported, duplicate or unordered section context.');
    previous = index;
    if (name === 'type')
      attributes(property, { val: values('nextPage', 'continuous', 'evenPage', 'oddPage') }, [
        'val',
      ]);
    else if (name === 'pgSz')
      attributes(
        property,
        { w: integer(1, 31680), h: integer(1, 31680), orient: values('portrait', 'landscape') },
        ['w', 'h'],
      );
    else if (name === 'pgMar')
      attributes(
        property,
        Object.fromEntries(
          ['top', 'right', 'bottom', 'left', 'header', 'footer', 'gutter'].map((key) => [
            key,
            integer(0, 31680),
          ]),
        ),
        ['top', 'right', 'bottom', 'left', 'header', 'footer'],
      );
    else if (name === 'cols')
      attributes(property, {
        num: values('1'),
        space: integer(0, 31680),
        equalWidth: values('1', 'true', 'on'),
        sep: onOff,
      });
    else
      attributes(property, {
        type: values('default', 'lines', 'linesAndChars', 'snapToChars'),
        linePitch: integer(1, 31680),
        charSpace: integer(-31680, 31680),
      });
    leaf(property);
  }
}

/** A known heading-export shape is only a candidate, not template carrier proof. */
function terminalBoundary(element: Element): boolean {
  if (!is(element, word, 'p') || element.childNodes.length || element.attributes.length !== 4)
    return false;
  const names = new Set(
    Array.from(element.attributes).map((attribute) =>
      JSON.stringify([attribute.namespaceURI, attribute.localName]),
    ),
  );
  return (
    Array.from(element.attributes).every((attribute) => hexId(attribute.value)) &&
    [
      [word14, 'paraId'],
      [word14, 'textId'],
      [word, 'rsidR'],
      [word, 'rsidRDefault'],
    ].every((name) => names.has(JSON.stringify(name))) &&
    element.getAttributeNS(word14, 'textId') === '77777777' &&
    element.getAttributeNS(word, 'rsidR') === element.getAttributeNS(word, 'rsidRDefault')
  );
}

const contentTypes: Readonly<Record<string, string>> = {
  '/_rels/.rels': 'application/vnd.openxmlformats-package.relationships+xml',
  '/word/_rels/document.xml.rels': 'application/vnd.openxmlformats-package.relationships+xml',
  '/word/document.xml':
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
  '/word/styles.xml': 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml',
  '/word/settings.xml':
    'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml',
  '/word/fontTable.xml':
    'application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml',
};

function parsePackage(xml: string): ParsedPackage {
  const { document, prolog, epilog } = parseXml(xml);
  const root = document.documentElement;
  if (!is(root, packageNs, 'package')) unsupported('Expected a Flat OPC package.');
  attributes(root, {}, [], null);
  const wrappers = children(root);
  if (wrappers.length > templateNativeParagraphOoxmlLimits.maximumParts)
    unsupported('Part budget exceeded.');
  const parts = new Map<string, Element>();
  for (const part of wrappers) {
    if (!is(part, packageNs, 'part')) unsupported('Unknown package child.');
    attributes(
      part,
      { name: (value) => Object.hasOwn(contentTypes, value), contentType: label },
      ['name', 'contentType'],
      packageNs,
    );
    const name = part.getAttributeNS(packageNs, 'name')!;
    if (parts.has(name) || part.getAttributeNS(packageNs, 'contentType') !== contentTypes[name])
      unsupported('Duplicate part or wrong content type.');
    const data = children(part);
    if (data.length !== 1 || !is(data[0]!, packageNs, 'xmlData'))
      unsupported('Only a single XML data wrapper is supported.');
    attributes(data[0]!, {}, [], null);
    const contents = children(data[0]!);
    if (contents.length !== 1) unsupported('Expected exactly one part root.');
    parts.set(name, contents[0]!);
  }
  for (const name of [
    '/_rels/.rels',
    mainPart,
    '/word/_rels/document.xml.rels',
    '/word/styles.xml',
  ])
    if (!parts.has(name)) unsupported('Missing required package part.');

  const linked = new Set<string>(['/_rels/.rels', '/word/_rels/document.xml.rels']);
  for (const name of ['/_rels/.rels', '/word/_rels/document.xml.rels']) {
    const relationRoot = parts.get(name)!;
    if (!is(relationRoot, relationships, 'Relationships')) unsupported('Wrong relationship root.');
    attributes(relationRoot, {}, [], null);
    const ids = new Set<string>();
    const kinds = new Set<string>();
    for (const relation of children(relationRoot)) {
      if (!is(relation, relationships, 'Relationship'))
        unsupported('Unknown relationship element.');
      attributes(
        relation,
        { Id: label, Type: label, Target: label },
        ['Id', 'Type', 'Target'],
        null,
      );
      leaf(relation);
      const id = relation.getAttribute('Id')!;
      const type = relation.getAttribute('Type')!;
      const destination = relation.getAttribute('Target')!;
      if (ids.has(id) || kinds.has(type)) unsupported('Duplicate relationship ID or type.');
      ids.add(id);
      kinds.add(type);
      const allowed: Readonly<Record<string, string>> =
        name === '/_rels/.rels'
          ? { officeDocument: 'word/document.xml' }
          : {
              styles: 'word/styles.xml',
              settings: 'word/settings.xml',
              fontTable: 'word/fontTable.xml',
            };
      const kind = type.startsWith(officeRelationships)
        ? type.slice(officeRelationships.length)
        : '';
      const destinationName = Object.hasOwn(allowed, kind) ? allowed[kind]! : '';
      const relativeName =
        name === '/_rels/.rels' ? destinationName : destinationName.slice('word/'.length);
      if (
        !destinationName ||
        ![relativeName, `/${destinationName}`].includes(destination) ||
        !parts.has(`/${destinationName}`)
      )
        unsupported('External, unknown, aliased or dangling relationship.');
      linked.add(`/${destinationName}`);
    }
    if (
      !kinds.has(`${officeRelationships}${name === '/_rels/.rels' ? 'officeDocument' : 'styles'}`)
    )
      unsupported('Missing main document or styles relationship.');
  }
  if ([...parts.keys()].some((name) => !linked.has(name)))
    unsupported('Unreferenced support part.');

  const main = parts.get(mainPart)!;
  if (!is(main, word, 'document')) unsupported('Wrong main document root.');
  rootAttributes(main);
  const mainChildren = children(main);
  if (mainChildren.length !== 1 || !is(mainChildren[0]!, word, 'body'))
    unsupported('Expected one main document body owner.');
  const body = mainChildren[0]!;
  attributes(body, {});
  const contents = children(body);
  const paragraph = contents[0];
  if (!paragraph || !is(paragraph, word, 'p'))
    unsupported('Expected a direct main-body paragraph.');
  let bodyShape: BodyShape = 'single-paragraph';
  if (contents.length === 2) {
    validateSection(contents[1]!);
    bodyShape = 'paragraph-and-section-context';
  } else if (contents.length === 3) {
    if (!terminalBoundary(contents[1]!))
      unsupported('Extra paragraph is not the exact terminal candidate shape.');
    validateSection(contents[2]!);
    if (
      paragraph.hasAttributeNS(word14, 'paraId') &&
      paragraph.getAttributeNS(word14, 'paraId')!.toUpperCase() ===
        contents[1]!.getAttributeNS(word14, 'paraId')!.toUpperCase()
    )
      unsupported('Target and terminal candidate reuse paragraph identity.');
    bodyShape = 'paragraph-boundary-and-section-context';
  } else if (contents.length !== 1)
    unsupported('Adjacent paragraphs, tables and writer-only two-paragraph forms are unsupported.');

  validateStyles(parts.get('/word/styles.xml')!, main);
  const settings = parts.get('/word/settings.xml');
  if (settings) validateSettings(settings);
  const fonts = parts.get('/word/fontTable.xml');
  if (fonts) validateFonts(fonts);
  const fragment = standalone(paragraph);
  validateParagraph(fragment.xml);
  return {
    document,
    root,
    body,
    paragraph,
    prolog,
    epilog,
    bodyShape,
    fragment: fragment.xml,
    injectedNamespaces: fragment.injected,
  };
}

function canonical(node: Node, selected?: Element): unknown {
  if (node === selected) return ['selected-main-body-paragraph'];
  if (node.nodeType === 3) return ['text', node.nodeValue];
  const element = node as Element;
  const attrs = Array.from(element.attributes).map((attribute) => [
    attribute.namespaceURI ?? '',
    attribute.localName,
    attribute.name,
    attribute.value,
  ]);
  attrs.sort((a, b) => {
    const left = JSON.stringify(a);
    const right = JSON.stringify(b);
    return left < right ? -1 : left > right ? 1 : 0;
  });
  return [
    'element',
    element.namespaceURI,
    element.localName,
    element.prefix,
    attrs,
    Array.from(element.childNodes).map((child) => canonical(child, selected)),
  ];
}
function packageFingerprint(parsed: ParsedPackage, context = false): string {
  // No lossy hash, metadata masking, path aliases or support-part normalization.
  return JSON.stringify([
    'flat-opc-package',
    parsed.prolog,
    canonical(parsed.root, context ? parsed.paragraph : undefined),
    parsed.epilog,
  ]);
}
function replaceParagraph(parsed: ParsedPackage, fragment: string): void {
  const beforeContext = packageFingerprint(parsed, true);
  const expectedParagraph = fingerprintTemplateParagraphOoxml(fragment);
  const replacement = parsed.document.importNode(parseXml(fragment).document.documentElement, true);
  // Only remove declarations added for standalone extraction, never original ones.
  for (const [name, value] of parsed.injectedNamespaces) {
    if (!replacement.hasAttribute(name) || replacement.getAttribute(name) !== value)
      unsupported('The fragment changed an inherited namespace declaration.');
    replacement.removeAttributeNS(xmlns, name === 'xmlns' ? 'xmlns' : name.slice('xmlns:'.length));
  }
  parsed.body.replaceChild(replacement, parsed.paragraph);
  parsed.paragraph = replacement;
  const extracted = standalone(replacement);
  parsed.fragment = extracted.xml;
  parsed.injectedNamespaces = extracted.injected;
  if (
    fingerprintTemplateParagraphOoxml(parsed.fragment) !== expectedParagraph ||
    packageFingerprint(parsed, true) !== beforeContext
  )
    unsupported('Paragraph reinsertion changed namespace semantics or non-target context.');
}
function serializePackage(parsed: ParsedPackage): { xml: string; parsed: ParsedPackage } {
  const expected = packageFingerprint(parsed);
  const xml = parsed.prolog + new XMLSerializer().serializeToString(parsed.root) + parsed.epilog;
  const roundtrip = parsePackage(xml);
  if (packageFingerprint(roundtrip) !== expected)
    unsupported('The serializer changed complete package semantics.');
  return { xml, parsed: roundtrip };
}
function result(xml: string, parsed: ParsedPackage): TemplateNativeParagraphOoxmlResult {
  return Object.freeze({
    ...templateNativeParagraphOoxmlScope,
    kind: 'template-native-paragraph-proof-package',
    xml,
    packageFingerprint: packageFingerprint(parsed),
    paragraphFingerprint: fingerprintTemplateParagraphOoxml(parsed.fragment),
    contextFingerprint: packageFingerprint(parsed, true),
  });
}

/** Package-local ownership only. XML cannot prove document identity or location. */
export function inspectTemplateNativeParagraphOoxml(
  xml: string,
): TemplateNativeParagraphOoxmlObservation {
  const parsed = parsePackage(xml);
  return Object.freeze({
    ...templateNativeParagraphOoxmlScope,
    kind: 'template-native-paragraph-observation',
    target,
    bodyShape: parsed.bodyShape,
    carrier:
      parsed.bodyShape === 'paragraph-boundary-and-section-context'
        ? 'unverified-terminal-boundary'
        : 'missing',
    paragraphXml: parsed.fragment,
    paragraphFingerprint: fingerprintTemplateParagraphOoxml(parsed.fragment),
    packageFingerprint: packageFingerprint(parsed),
    contextFingerprint: packageFingerprint(parsed, true),
  });
}

/** Immutable, module-owned proof plan. Nothing here is a native insertion payload. */
export function planTemplateNativeParagraphOoxml(
  beforeXml: string,
  properties: TemplateParagraphProperties,
): TemplateNativeParagraphOoxmlPlan {
  const parsed = parsePackage(beforeXml);
  const beforePackageFingerprint = packageFingerprint(parsed);
  const contextFingerprint = packageFingerprint(parsed, true);
  const paragraphPlan = planTemplateParagraphOoxml(parsed.fragment, properties);
  const changed = applyTemplateParagraphOoxml(paragraphPlan, parsed.fragment);
  replaceParagraph(parsed, changed.xml);
  const after = serializePackage(parsed).parsed;
  const plan: TemplateNativeParagraphOoxmlPlan = Object.freeze({
    ...templateNativeParagraphOoxmlScope,
    kind: 'template-native-paragraph-plan',
    target,
    bodyShape: parsed.bodyShape,
    beforePackageFingerprint,
    afterPackageFingerprint: packageFingerprint(after),
    beforeParagraphFingerprint: paragraphPlan.beforeFingerprint,
    afterParagraphFingerprint: paragraphPlan.afterFingerprint,
    contextFingerprint,
    properties: paragraphPlan.properties,
  });
  plans.set(plan, paragraphPlan);
  return plan;
}

/** Transform only the newly supplied package after its complete before proof matches. */
export function applyTemplateNativeParagraphOoxml(
  plan: TemplateNativeParagraphOoxmlPlan,
  freshBeforeXml: string,
): TemplateNativeParagraphOoxmlResult & { readonly receipt: TemplateNativeParagraphOoxmlReceipt } {
  const paragraphPlan = plans.get(plan);
  if (!paragraphPlan)
    throw new TemplateNativeParagraphOoxmlError(
      'INVALID_HANDLE',
      'Unknown or copied package plan.',
    );
  const parsed = parsePackage(freshBeforeXml);
  if (
    packageFingerprint(parsed) !== plan.beforePackageFingerprint ||
    packageFingerprint(parsed, true) !== plan.contextFingerprint
  )
    conflict();
  const changed = applyTemplateParagraphOoxml(paragraphPlan, parsed.fragment);
  replaceParagraph(parsed, changed.xml);
  const after = serializePackage(parsed);
  if (
    packageFingerprint(after.parsed) !== plan.afterPackageFingerprint ||
    packageFingerprint(after.parsed, true) !== plan.contextFingerprint
  )
    conflict();
  const receipt: TemplateNativeParagraphOoxmlReceipt = Object.freeze({
    ...templateNativeParagraphOoxmlScope,
    kind: 'template-native-paragraph-receipt',
    target,
    beforePackageFingerprint: plan.beforePackageFingerprint,
    afterPackageFingerprint: plan.afterPackageFingerprint,
    contextFingerprint: plan.contextFingerprint,
  });
  receipts.set(receipt, changed.receipt);
  return Object.freeze({ ...result(after.xml, after.parsed), receipt });
}

/** Restore target properties in the fresh after package, never replay an old package. */
export function restoreTemplateNativeParagraphOoxml(
  receipt: TemplateNativeParagraphOoxmlReceipt,
  freshAfterXml: string,
): TemplateNativeParagraphOoxmlResult {
  const paragraphReceipt = receipts.get(receipt);
  if (!paragraphReceipt)
    throw new TemplateNativeParagraphOoxmlError(
      'INVALID_HANDLE',
      'Unknown or copied package receipt.',
    );
  const parsed = parsePackage(freshAfterXml);
  if (
    packageFingerprint(parsed) !== receipt.afterPackageFingerprint ||
    packageFingerprint(parsed, true) !== receipt.contextFingerprint
  )
    conflict();
  const restored = restoreTemplateParagraphOoxml(paragraphReceipt, parsed.fragment);
  replaceParagraph(parsed, restored.xml);
  const before = serializePackage(parsed);
  if (
    packageFingerprint(before.parsed) !== receipt.beforePackageFingerprint ||
    packageFingerprint(before.parsed, true) !== receipt.contextFingerprint
  )
    conflict();
  return result(before.xml, before.parsed);
}

/**
 * Deliberately returns no writer-only XML. The heading metadata shape alone
 * cannot prove a template carrier's native ownership or merge behavior. A later
 * adapter needs its own verified export profile and native readback/restore.
 */
export function createTemplateNativeParagraphWriter(
  plan: TemplateNativeParagraphOoxmlPlan,
  freshBeforeXml: string,
): never {
  if (!plans.has(plan))
    throw new TemplateNativeParagraphOoxmlError(
      'INVALID_HANDLE',
      'Unknown or copied package plan.',
    );
  const parsed = parsePackage(freshBeforeXml);
  if (packageFingerprint(parsed) !== plan.beforePackageFingerprint) conflict();
  throw new TemplateNativeParagraphOoxmlError(
    'CARRIER_UNPROVEN',
    'No template-native insertion carrier is verified. The proof package must not be inserted.',
  );
}
