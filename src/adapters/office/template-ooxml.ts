import {
  templateRecord,
  type TemplateParagraphProperties,
} from '../../features/document-styles/template-spec';

const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const word14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const xmlns = 'http://www.w3.org/2000/xmlns/';
const xmlNamespace = 'http://www.w3.org/XML/1998/namespace';
const maximumXmlLength = 200_000;

/**
 * A paragraph-fragment transformer only. This proves neither native paragraph
 * replacement/structure preservation nor document/location identity. Keep its
 * opaque plans/receipts adapter-private; it grants no host write permission.
 * Flat OPC, complete documents, sections and complex content are unsupported.
 */
export const templateParagraphOoxmlScope = Object.freeze({
  status: 'pure-paragraph-xml-only' as const,
  nativeVerified: false as const,
  writePermission: false as const,
  restorePermission: false as const,
});

export class TemplateParagraphOoxmlError extends Error {
  constructor(
    readonly code: 'UNSUPPORTED_XML' | 'INVALID_PROPERTIES' | 'INVALID_PLAN' | 'CONFLICT',
    message: string,
  ) {
    super(message);
    this.name = 'TemplateParagraphOoxmlError';
  }
}

interface PureXmlProof {
  readonly nativeVerified: false;
  readonly writePermission: false;
  readonly restorePermission: false;
}

export interface TemplateParagraphOoxmlPlan extends PureXmlProof {
  readonly kind: 'template-paragraph-plan';
  readonly beforeFingerprint: string;
  readonly afterFingerprint: string;
  readonly properties: Readonly<TemplateParagraphProperties>;
}

export interface TemplateParagraphOoxmlReceipt extends PureXmlProof {
  readonly kind: 'template-paragraph-receipt';
  readonly beforeFingerprint: string;
  readonly afterFingerprint: string;
}

export interface TemplateParagraphOoxmlResult extends PureXmlProof {
  readonly xml: string;
  readonly fingerprint: string;
}

interface ParsedParagraph {
  document: Document;
  paragraph: Element;
  runs: Element[];
  prefix: string;
}

interface Patch {
  properties: Readonly<TemplateParagraphProperties>;
  eastAsia?: string;
  size?: string;
  line?: string;
  alignment?: string;
}

type ContainerPath = 'paragraph' | 'mark' | number;
interface AttributeOrigin {
  localName: string;
  qualifiedName: string | null;
  value: string | null;
}
interface PropertyOrigin {
  container: ContainerPath;
  property: string;
  existed: boolean;
  attributes: AttributeOrigin[];
}
interface Origins {
  properties: PropertyOrigin[];
  createdContainers: ContainerPath[];
}
interface PlanState {
  patch: Patch;
}
interface ReceiptState {
  origins: Origins;
}
const plans = new WeakMap<TemplateParagraphOoxmlPlan, PlanState>();
const receipts = new WeakMap<TemplateParagraphOoxmlReceipt, ReceiptState>();

function unsupported(reason: string): never {
  throw new TemplateParagraphOoxmlError('UNSUPPORTED_XML', reason);
}
function invalid(reason: string): never {
  throw new TemplateParagraphOoxmlError('INVALID_PROPERTIES', reason);
}
function conflict(): never {
  throw new TemplateParagraphOoxmlError('CONFLICT', 'The complete paragraph fingerprint changed.');
}

type AttributeRule = (value: string) => boolean;
type AttributeRules = Readonly<Record<string, AttributeRule>>;
const values =
  (...allowed: string[]): AttributeRule =>
  (value) =>
    allowed.includes(value);
const integer =
  (minimum: number, maximum: number): AttributeRule =>
  (value) =>
    /^(?:0|[1-9]\d*|-[1-9]\d*)$/u.test(value) &&
    Number.isSafeInteger(Number(value)) &&
    Number(value) >= minimum &&
    Number(value) <= maximum;
function validXmlCharacters(value: string): boolean {
  for (let index = 0; index < value.length; index++) {
    const code = value.charCodeAt(index);
    if ((code < 32 && ![9, 10, 13].includes(code)) || code === 0xfffe || code === 0xffff)
      return false;
    if (code >= 0xd800 && code <= 0xdbff) {
      const next = value.charCodeAt(++index);
      if (!(next >= 0xdc00 && next <= 0xdfff)) return false;
    } else if (code >= 0xdc00 && code <= 0xdfff) return false;
  }
  return true;
}
const text: AttributeRule = (value) =>
  value.length > 0 &&
  value.length <= 200 &&
  value === value.trim() &&
  !/[\u0000-\u001f]/u.test(value) &&
  validXmlCharacters(value);
const onOff = values('0', '1', 'false', 'true', 'off', 'on');
const theme = values(
  'majorEastAsia',
  'minorEastAsia',
  'majorBidi',
  'minorBidi',
  'majorAscii',
  'minorAscii',
  'majorHAnsi',
  'minorHAnsi',
);
const themeColor = values(
  'dark1',
  'light1',
  'dark2',
  'light2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
  'hyperlink',
  'followedHyperlink',
  'none',
  'background1',
  'text1',
  'background2',
  'text2',
);
const colorRules: AttributeRules = {
  val: (value) => value === 'auto' || /^[0-9a-f]{6}$/iu.test(value),
  themeColor,
  themeTint: (value) => /^[0-9a-f]{2}$/iu.test(value),
  themeShade: (value) => /^[0-9a-f]{2}$/iu.test(value),
};
const paragraphOrder = [
  'pStyle',
  'keepNext',
  'keepLines',
  'pageBreakBefore',
  'widowControl',
  'suppressLineNumbers',
  'tabs',
  'suppressAutoHyphens',
  'kinsoku',
  'wordWrap',
  'overflowPunct',
  'topLinePunct',
  'autoSpaceDE',
  'autoSpaceDN',
  'bidi',
  'adjustRightInd',
  'snapToGrid',
  'spacing',
  'ind',
  'contextualSpacing',
  'mirrorIndents',
  'suppressOverlap',
  'jc',
  'textDirection',
  'textAlignment',
  'outlineLvl',
  'rPr',
] as const;
const runOrder = [
  'rStyle',
  'rFonts',
  'b',
  'bCs',
  'i',
  'iCs',
  'caps',
  'smallCaps',
  'strike',
  'dstrike',
  'outline',
  'shadow',
  'emboss',
  'imprint',
  'noProof',
  'snapToGrid',
  'vanish',
  'webHidden',
  'color',
  'spacing',
  'w',
  'kern',
  'position',
  'sz',
  'szCs',
  'highlight',
  'u',
  'vertAlign',
  'rtl',
  'cs',
  'lang',
  'specVanish',
] as const;
const paragraphFlags = new Set([
  'keepNext',
  'keepLines',
  'pageBreakBefore',
  'widowControl',
  'suppressLineNumbers',
  'suppressAutoHyphens',
  'kinsoku',
  'wordWrap',
  'overflowPunct',
  'topLinePunct',
  'autoSpaceDE',
  'autoSpaceDN',
  'bidi',
  'adjustRightInd',
  'snapToGrid',
  'contextualSpacing',
  'mirrorIndents',
  'suppressOverlap',
]);
const runFlags = new Set([
  'b',
  'bCs',
  'i',
  'iCs',
  'caps',
  'smallCaps',
  'strike',
  'dstrike',
  'outline',
  'shadow',
  'emboss',
  'imprint',
  'noProof',
  'snapToGrid',
  'vanish',
  'webHidden',
  'rtl',
  'cs',
  'specVanish',
]);
const paragraphRules: Readonly<Record<string, AttributeRules>> = {
  pStyle: { val: text },
  spacing: {
    before: integer(0, 31680),
    after: integer(0, 31680),
    beforeLines: integer(0, 31680),
    afterLines: integer(0, 31680),
    beforeAutospacing: onOff,
    afterAutospacing: onOff,
    line: integer(1, 31680),
    lineRule: values('auto', 'exact', 'atLeast'),
  },
  ind: {
    left: integer(-31680, 31680),
    right: integer(-31680, 31680),
    start: integer(-31680, 31680),
    end: integer(-31680, 31680),
    leftChars: integer(-31680, 31680),
    rightChars: integer(-31680, 31680),
    startChars: integer(-31680, 31680),
    endChars: integer(-31680, 31680),
    firstLine: integer(0, 31680),
    hanging: integer(0, 31680),
    firstLineChars: integer(0, 31680),
    hangingChars: integer(0, 31680),
  },
  jc: {
    val: values(
      'left',
      'center',
      'right',
      'both',
      'distribute',
      'start',
      'end',
      'mediumKashida',
      'numTab',
      'highKashida',
      'lowKashida',
      'thaiDistribute',
    ),
  },
  textDirection: { val: values('lrTb', 'tbRl', 'btLr', 'lrTbV', 'tbRlV', 'tbLrV') },
  textAlignment: { val: values('top', 'center', 'baseline', 'bottom', 'auto') },
  outlineLvl: { val: integer(0, 9) },
};
const runRules: Readonly<Record<string, AttributeRules>> = {
  rStyle: { val: text },
  rFonts: {
    ascii: text,
    hAnsi: text,
    eastAsia: text,
    cs: text,
    asciiTheme: theme,
    hAnsiTheme: theme,
    eastAsiaTheme: theme,
    cstheme: theme,
    hint: values('default', 'eastAsia', 'cs'),
  },
  color: colorRules,
  spacing: { val: integer(-31680, 31680) },
  w: { val: integer(1, 600) },
  kern: { val: integer(0, 3276) },
  position: { val: integer(-31680, 31680) },
  sz: { val: integer(1, 3276) },
  szCs: { val: integer(1, 3276) },
  highlight: {
    val: values(
      'black',
      'blue',
      'cyan',
      'green',
      'magenta',
      'red',
      'yellow',
      'white',
      'darkBlue',
      'darkCyan',
      'darkGreen',
      'darkMagenta',
      'darkRed',
      'darkYellow',
      'darkGray',
      'lightGray',
      'none',
    ),
  },
  u: {
    color: colorRules.val!,
    themeColor,
    themeTint: colorRules.themeTint!,
    themeShade: colorRules.themeShade!,
    val: values(
      'single',
      'words',
      'double',
      'thick',
      'dotted',
      'dottedHeavy',
      'dash',
      'dashedHeavy',
      'dashLong',
      'dashLongHeavy',
      'dotDash',
      'dashDotHeavy',
      'dotDotDash',
      'dashDotDotHeavy',
      'wave',
      'wavyHeavy',
      'wavyDouble',
      'none',
    ),
  },
  vertAlign: { val: values('baseline', 'superscript', 'subscript') },
  lang: { val: text, eastAsia: text, bidi: text },
};

function children(element: Element): Element[] {
  const result: Element[] = [];
  for (const node of Array.from(element.childNodes)) {
    if (node.nodeType === 1) result.push(node as Element);
    else if (node.nodeType !== 3 || node.nodeValue?.trim())
      unsupported('Only elements and formatting whitespace are supported here.');
  }
  return result;
}
function direct(element: Element, name: string): Element | undefined {
  return children(element).find((child) => child.namespaceURI === word && child.localName === name);
}
function attribute(element: Element, name: string): string | null {
  return element.hasAttributeNS(word, name) ? element.getAttributeNS(word, name) : null;
}
function attributes(
  element: Element,
  rules: AttributeRules,
  required: readonly string[] = [],
): void {
  for (const attr of Array.from(element.attributes)) {
    if (attr.namespaceURI === xmlns) continue;
    if (
      attr.namespaceURI !== word ||
      !Object.hasOwn(rules, attr.localName) ||
      !rules[attr.localName]!(attr.value)
    )
      unsupported('Unsupported or noncanonical property attribute.');
  }
  if (required.some((name) => attribute(element, name) === null))
    unsupported('A required property attribute is missing.');
}
function leaf(element: Element): void {
  if (children(element).length) unsupported('Nested property content is unsupported.');
}
function validateProperties(element: Element, runProperties: boolean): void {
  attributes(element, {});
  const order: readonly string[] = runProperties ? runOrder : paragraphOrder;
  let previous = -1;
  for (const property of children(element)) {
    const name = property.localName;
    const position = order.indexOf(name);
    if (property.namespaceURI !== word || position <= previous)
      unsupported('Unsupported, duplicate or out-of-order paragraph/run property.');
    previous = position;
    if (!runProperties && name === 'rPr') {
      validateProperties(property, true);
      continue;
    }
    if (!runProperties && name === 'tabs') {
      attributes(property, {});
      for (const tab of children(property)) {
        if (tab.namespaceURI !== word || tab.localName !== 'tab')
          unsupported('Unsupported tab declaration.');
        attributes(
          tab,
          {
            val: values('clear', 'left', 'center', 'right', 'decimal', 'bar', 'num'),
            leader: values('none', 'dot', 'hyphen', 'underscore', 'heavy', 'middleDot'),
            pos: integer(-31680, 31680),
          },
          ['val', 'pos'],
        );
        leaf(tab);
      }
      continue;
    }
    const flags = runProperties ? runFlags : paragraphFlags;
    if (flags.has(name)) attributes(property, { val: onOff });
    else {
      const rules = (runProperties ? runRules : paragraphRules)[name];
      if (!rules) unsupported('Unsupported paragraph/run property.');
      const optionalValue = runProperties ? ['rFonts', 'lang', 'u'] : ['spacing', 'ind'];
      attributes(property, rules, optionalValue.includes(name) ? [] : ['val']);
      if (
        !runProperties &&
        name === 'spacing' &&
        attribute(property, 'lineRule') !== null &&
        attribute(property, 'line') === null
      )
        unsupported('A line rule without a line value is unsupported.');
    }
    leaf(property);
  }
}

function parse(xml: string, mode: 'plain' | 'observe' = 'plain'): ParsedParagraph {
  if (
    typeof xml !== 'string' ||
    !xml ||
    xml.length > maximumXmlLength ||
    /<!|<\?/u.test(xml) ||
    !validXmlCharacters(xml) ||
    typeof DOMParser === 'undefined' ||
    typeof XMLSerializer === 'undefined'
  )
    unsupported('Expected a bounded, declaration-free paragraph XML fragment and a real XML DOM.');
  let document: Document;
  try {
    document = new DOMParser().parseFromString(xml, 'application/xml');
  } catch {
    unsupported('Malformed XML.');
  }
  const paragraph = document!.documentElement;
  if (
    !paragraph ||
    paragraph.namespaceURI !== word ||
    paragraph.localName !== 'p' ||
    !paragraph.prefix ||
    document!.getElementsByTagNameNS('*', 'parsererror').length
  )
    unsupported('Only one explicitly prefixed Word paragraph fragment is supported.');
  for (const node of Array.from(document!.childNodes)) {
    if (node !== paragraph && (node.nodeType !== 3 || node.nodeValue?.trim()))
      unsupported('Only one paragraph root is supported.');
  }
  const prefix = paragraph.prefix!;
  const pending: Array<{ element: Element; depth: number }> = [{ element: paragraph, depth: 0 }];
  let count = 0;
  while (pending.length) {
    const { element, depth } = pending.pop()!;
    if (++count > 10_000 || depth > 8 || element.lookupNamespaceURI(prefix) !== word)
      unsupported('Unsupported paragraph size, nesting or namespace shadowing.');
    const attributeNames = new Set<string>();
    for (const attr of Array.from(element.attributes)) {
      const expandedName = JSON.stringify([attr.namespaceURI ?? '', attr.localName]);
      if (attributeNames.has(expandedName) || !validXmlCharacters(attr.value))
        unsupported('Duplicate expanded attribute name or invalid decoded XML characters.');
      attributeNames.add(expandedName);
    }
    for (const node of Array.from(element.childNodes)) {
      if (node.nodeType === 1) pending.push({ element: node as Element, depth: depth + 1 });
      else if (node.nodeType !== 3 || !validXmlCharacters(node.nodeValue ?? ''))
        unsupported('Comments, instructions and non-text nodes are unsupported.');
    }
  }
  for (const attr of Array.from(paragraph.attributes)) {
    if (attr.namespaceURI === xmlns) continue;
    const session =
      attr.namespaceURI === word &&
      ['rsidR', 'rsidRDefault', 'rsidP', 'rsidRPr', 'rsidDel'].includes(attr.localName);
    const identity = attr.namespaceURI === word14 && ['paraId', 'textId'].includes(attr.localName);
    if ((!session && !identity) || !/^[0-9a-f]{8}$/iu.test(attr.value))
      unsupported('Unsupported paragraph attribute.');
  }
  const runs: Element[] = [];
  let propertiesSeen = false;
  const ids = new Set<string>();
  const names = new Set<string>();
  let bookmark: { id: string; start: number } | undefined;
  for (const child of children(paragraph)) {
    if (child.namespaceURI !== word) unsupported('Foreign paragraph content is unsupported.');
    if (child.localName === 'pPr' && !propertiesSeen && !runs.length && !ids.size) {
      propertiesSeen = true;
      validateProperties(child, false);
    } else if (mode === 'observe' && child.localName === 'bookmarkStart') {
      attributes(
        child,
        {
          id: integer(0, 2147483647),
          name: (value) => /^[A-Za-z_][A-Za-z0-9_]{0,39}$/u.test(value),
        },
        ['id', 'name'],
      );
      const id = attribute(child, 'id')!;
      const name = attribute(child, 'name')!.toLowerCase();
      if (child.childNodes.length || bookmark || ids.has(id) || names.has(name))
        unsupported('A bookmark must have a unique, non-overlapping range.');
      ids.add(id);
      names.add(name);
      bookmark = { id, start: runs.length };
    } else if (mode === 'observe' && child.localName === 'bookmarkEnd') {
      attributes(child, { id: integer(0, 2147483647) }, ['id']);
      if (
        child.childNodes.length ||
        !bookmark ||
        bookmark.id !== attribute(child, 'id') ||
        !runs.slice(bookmark.start).some((run) => run.textContent?.trim())
      )
        unsupported('Expected a matching end after the bookmarked text.');
      bookmark = undefined;
    } else if (child.localName === 'r') {
      runs.push(child);
      for (const attr of Array.from(child.attributes)) {
        if (
          attr.namespaceURI !== xmlns &&
          (attr.namespaceURI !== word ||
            !['rsidR', 'rsidRPr', 'rsidDel'].includes(attr.localName) ||
            !/^[0-9a-f]{8}$/iu.test(attr.value))
        )
          unsupported('Unsupported run attribute.');
      }
      let runPropertiesSeen = false;
      let contentSeen = false;
      for (const content of children(child)) {
        if (content.namespaceURI !== word) unsupported('Foreign run content is unsupported.');
        if (content.localName === 'rPr' && !runPropertiesSeen && !contentSeen) {
          runPropertiesSeen = true;
          validateProperties(content, true);
        } else if (content.localName === 't') {
          contentSeen = true;
          for (const attr of Array.from(content.attributes)) {
            if (
              attr.namespaceURI !== xmlns &&
              (attr.namespaceURI !== xmlNamespace ||
                attr.localName !== 'space' ||
                !['default', 'preserve'].includes(attr.value))
            )
              unsupported('Unsupported text attribute.');
          }
          if (Array.from(content.childNodes).some((node) => node.nodeType !== 3))
            unsupported('Text cannot contain nested XML.');
        } else if (content.localName === 'tab' || content.localName === 'br') {
          contentSeen = true;
          attributes(
            content,
            content.localName === 'tab'
              ? {}
              : {
                  type: values('textWrapping'),
                  clear: values('none', 'left', 'right', 'all'),
                },
          );
          leaf(content);
        } else
          unsupported('Only plain runs with text, tabs and text-wrapping breaks are supported.');
      }
    } else unsupported('Complex or misplaced paragraph content is unsupported.');
  }
  if (bookmark) unsupported('An open bookmark cannot be observed in a single paragraph.');
  return { document: document!, paragraph, runs, prefix };
}

/** All attributes, namespace declarations, text and session IDs remain visible. */
function canonical(node: Node): unknown {
  if (node.nodeType === 3) return ['text', node.nodeValue];
  const element = node as Element;
  const attrs = Array.from(element.attributes).map((attr) => [
    attr.namespaceURI ?? '',
    attr.localName,
    attr.name,
    attr.value,
  ]);
  attrs.sort((a, b) => {
    const left = JSON.stringify(a);
    const right = JSON.stringify(b);
    return left < right ? -1 : left > right ? 1 : 0;
  });
  return [
    element.namespaceURI,
    element.localName,
    element.prefix,
    attrs,
    Array.from(element.childNodes).map(canonical),
  ];
}
function fingerprint(parsed: ParsedParagraph): string {
  // A bounded, collision-free canonical witness, rather than a lossy short hash.
  return JSON.stringify(canonical(parsed.paragraph));
}
function serialize(parsed: ParsedParagraph): string {
  const xml = new XMLSerializer().serializeToString(parsed.paragraph);
  if (fingerprint(parse(xml)) !== fingerprint(parsed))
    unsupported('The XML serializer changed paragraph semantics.');
  return xml;
}

function exactUnits(input: unknown, multiplier: number, maximum: number): string {
  if (
    typeof input !== 'number' ||
    !Number.isFinite(input) ||
    input <= 0 ||
    !Number.isSafeInteger(input * multiplier) ||
    input * multiplier > maximum ||
    (input * multiplier) / multiplier !== input
  )
    invalid(
      'Expected an exactly representable positive half-point/twips value in the supported range.',
    );
  return String(input * multiplier);
}

/**
 * Do not read values back through caller objects after descriptor validation.
 * A Proxy may return a different value for every ordinary get. Snapshot each
 * own data descriptor once, then validate/read only the detached record. This
 * does not claim to identify arbitrary Proxies or make their traps trustworthy.
 */
function dataRecord(
  input: unknown,
  allowedKeys: readonly string[],
  requiredKeys: readonly string[],
  path: string,
): Record<string, unknown> {
  if (
    !input ||
    typeof input !== 'object' ||
    Array.isArray(input) ||
    ![Object.prototype, null].includes(Object.getPrototypeOf(input))
  )
    invalid('Properties must contain only supported plain data records.');
  const snapshot: Record<string, unknown> = Object.create(null);
  for (const key of Reflect.ownKeys(input)) {
    const descriptor = Object.getOwnPropertyDescriptor(input, key);
    if (typeof key !== 'string' || !descriptor?.enumerable || !('value' in descriptor))
      invalid('Properties must contain only enumerable own data fields.');
    Object.defineProperty(snapshot, key, { value: descriptor.value, enumerable: true });
  }
  return templateRecord(Object.freeze(snapshot), allowedKeys, requiredKeys, path);
}

function patchFor(properties: TemplateParagraphProperties): Patch {
  try {
    const record = dataRecord(
      properties,
      ['fontEastAsia', 'fontSize', 'lineSpacing', 'alignment'],
      [],
      'properties',
    );
    if (!Object.keys(record).length) invalid('At least one supported property is required.');
    const normalized: TemplateParagraphProperties = {};
    const patch: Patch = { properties: normalized };
    if (Object.hasOwn(record, 'fontEastAsia')) {
      if (typeof record.fontEastAsia !== 'string' || !text(record.fontEastAsia))
        invalid('Expected an exact non-empty East Asian font name without surrounding whitespace.');
      normalized.fontEastAsia = patch.eastAsia = record.fontEastAsia;
    }
    if (Object.hasOwn(record, 'fontSize')) {
      const size = dataRecord(record.fontSize, ['unit', 'value'], ['unit', 'value'], 'fontSize');
      if (size.unit !== 'pt') invalid('Font size must use points.');
      patch.size = exactUnits(size.value, 2, 3276);
      normalized.fontSize = Object.freeze({ unit: 'pt', value: size.value as number });
    }
    if (Object.hasOwn(record, 'lineSpacing')) {
      const line = dataRecord(
        record.lineSpacing,
        ['mode', 'unit', 'value'],
        ['mode', 'unit', 'value'],
        'lineSpacing',
      );
      if (line.mode !== 'exact' || line.unit !== 'pt')
        invalid('Only exact line spacing in points is supported.');
      patch.line = exactUnits(line.value, 20, 31680);
      normalized.lineSpacing = Object.freeze({
        mode: 'exact',
        unit: 'pt',
        value: line.value as number,
      });
    }
    if (Object.hasOwn(record, 'alignment')) {
      if (!['left', 'center', 'right', 'both'].includes(record.alignment as string))
        invalid('Unsupported paragraph alignment.');
      normalized.alignment = patch.alignment = record.alignment as NonNullable<
        TemplateParagraphProperties['alignment']
      >;
    }
    Object.freeze(normalized);
    return patch;
  } catch (error) {
    if (error instanceof TemplateParagraphOoxmlError) throw error;
    invalid('Properties must contain only supported plain data records.');
  }
}

function insertProperty(parsed: ParsedParagraph, parent: Element, name: string): Element {
  const element = parsed.document.createElementNS(word, `${parsed.prefix}:${name}`);
  const order: readonly string[] = parent.localName === 'pPr' ? paragraphOrder : runOrder;
  const successor = children(parent).find(
    (child) => order.indexOf(child.localName) > order.indexOf(name),
  );
  parent.insertBefore(element, successor ?? null);
  return element;
}
function container(parsed: ParsedParagraph, path: ContainerPath): Element | undefined {
  const pPr = direct(parsed.paragraph, 'pPr');
  return path === 'paragraph'
    ? pPr
    : path === 'mark'
      ? pPr && direct(pPr, 'rPr')
      : parsed.runs[path] && direct(parsed.runs[path]!, 'rPr');
}
function ensureContainer(parsed: ParsedParagraph, path: ContainerPath, origins: Origins): Element {
  const existing = container(parsed, path);
  if (existing) return existing;
  const parent =
    path === 'paragraph'
      ? parsed.paragraph
      : path === 'mark'
        ? ensureContainer(parsed, 'paragraph', origins)
        : parsed.runs[path]!;
  const created = parsed.document.createElementNS(
    word,
    `${parsed.prefix}:${path === 'paragraph' ? 'pPr' : 'rPr'}`,
  );
  if (path === 'mark') {
    const successor = children(parent).find(
      (child) =>
        paragraphOrder.indexOf(child.localName as (typeof paragraphOrder)[number]) >
        paragraphOrder.indexOf('rPr'),
    );
    parent.insertBefore(created, successor ?? null);
  } else parent.insertBefore(created, parent.firstChild);
  origins.createdContainers.push(path);
  return created;
}
function changeProperty(
  parsed: ParsedParagraph,
  origins: Origins,
  path: ContainerPath,
  name: string,
  changes: Readonly<Record<string, string | null>>,
): void {
  const parent = ensureContainer(parsed, path, origins);
  const existing = direct(parent, name);
  const element = existing ?? insertProperty(parsed, parent, name);
  origins.properties.push({
    container: path,
    property: name,
    existed: Boolean(existing),
    attributes: Object.keys(changes).map((localName) => {
      const attr = element.getAttributeNodeNS(word, localName);
      return { localName, qualifiedName: attr?.name ?? null, value: attr?.value ?? null };
    }),
  });
  for (const [localName, value] of Object.entries(changes)) {
    if (value === null) element.removeAttributeNS(word, localName);
    else
      element.setAttributeNS(
        word,
        element.getAttributeNodeNS(word, localName)?.name ?? `${parsed.prefix}:${localName}`,
        value,
      );
  }
}
function applyPatch(parsed: ParsedParagraph, patch: Patch): Origins {
  const origins: Origins = { properties: [], createdContainers: [] };
  if (patch.line !== undefined)
    changeProperty(parsed, origins, 'paragraph', 'spacing', {
      line: patch.line,
      lineRule: 'exact',
    });
  if (patch.alignment !== undefined)
    changeProperty(parsed, origins, 'paragraph', 'jc', { val: patch.alignment });
  if (patch.eastAsia !== undefined || patch.size !== undefined) {
    const paths: ContainerPath[] = ['mark', ...parsed.runs.map((_, index) => index)];
    for (const path of paths) {
      if (patch.eastAsia !== undefined)
        changeProperty(parsed, origins, path, 'rFonts', {
          eastAsia: patch.eastAsia,
          eastAsiaTheme: null,
        });
      if (patch.size !== undefined) {
        changeProperty(parsed, origins, path, 'sz', { val: patch.size });
        changeProperty(parsed, origins, path, 'szCs', { val: patch.size });
      }
    }
  }
  return origins;
}

export function fingerprintTemplateParagraphOoxml(xml: string): string {
  return fingerprint(parse(xml));
}

/** Read-only witness. Boundaries, IDs, names and every intervening run stay in the comparison. */
export function fingerprintTemplateParagraphObservation(xml: string): string {
  return fingerprint(parse(xml, 'observe'));
}

/**
 * Supported targets: eastAsia font, size (0.5..1638 pt, exact half-points),
 * exact line spacing (0.05..1584 pt, exact twips), and left/center/right/both.
 * No coercion or rounding; fontLatin, multiple/atLeast and unknown keys fail.
 * Returned objects are immutable, module-owned handles, not serializable plans.
 */
export function planTemplateParagraphOoxml(
  beforeXml: string,
  properties: TemplateParagraphProperties,
): TemplateParagraphOoxmlPlan {
  const patch = patchFor(properties);
  const parsed = parse(beforeXml);
  const beforeFingerprint = fingerprint(parsed);
  applyPatch(parsed, patch);
  const afterFingerprint = fingerprint(parse(serialize(parsed)));
  const plan: TemplateParagraphOoxmlPlan = Object.freeze({
    ...templateParagraphOoxmlScope,
    kind: 'template-paragraph-plan',
    beforeFingerprint,
    afterFingerprint,
    properties: patch.properties,
  });
  plans.set(plan, { patch });
  return plan;
}

/** Reacquire the fragment immediately before calling; stale input is refused. */
export function applyTemplateParagraphOoxml(
  plan: TemplateParagraphOoxmlPlan,
  freshBeforeXml: string,
): TemplateParagraphOoxmlResult & { readonly receipt: TemplateParagraphOoxmlReceipt } {
  const state = plans.get(plan);
  if (!state) throw new TemplateParagraphOoxmlError('INVALID_PLAN', 'Unknown or copied XML plan.');
  const parsed = parse(freshBeforeXml);
  if (fingerprint(parsed) !== plan.beforeFingerprint) conflict();
  const origins = applyPatch(parsed, state.patch);
  const xml = serialize(parsed);
  const afterFingerprint = fingerprint(parse(xml));
  if (afterFingerprint !== plan.afterFingerprint) conflict();
  const receipt: TemplateParagraphOoxmlReceipt = Object.freeze({
    ...templateParagraphOoxmlScope,
    kind: 'template-paragraph-receipt',
    beforeFingerprint: plan.beforeFingerprint,
    afterFingerprint,
  });
  receipts.set(receipt, { origins });
  return Object.freeze({
    ...templateParagraphOoxmlScope,
    xml,
    fingerprint: afterFingerprint,
    receipt,
  });
}

/** Restore target attributes/created containers only, never replay an old paragraph. */
export function restoreTemplateParagraphOoxml(
  receipt: TemplateParagraphOoxmlReceipt,
  freshAfterXml: string,
): TemplateParagraphOoxmlResult {
  const state = receipts.get(receipt);
  if (!state)
    throw new TemplateParagraphOoxmlError('INVALID_PLAN', 'Unknown or copied XML receipt.');
  const parsed = parse(freshAfterXml);
  if (fingerprint(parsed) !== receipt.afterFingerprint) conflict();
  for (const origin of state.origins.properties) {
    const parent = container(parsed, origin.container)!;
    const property = direct(parent, origin.property)!;
    for (const attr of origin.attributes) {
      property.removeAttributeNS(word, attr.localName);
      if (attr.value !== null) property.setAttributeNS(word, attr.qualifiedName!, attr.value);
    }
    if (!origin.existed) parent.removeChild(property);
  }
  for (const path of [...state.origins.createdContainers].reverse()) {
    const created = container(parsed, path)!;
    if (created.attributes.length || created.childNodes.length)
      unsupported('A created container was not restored to empty.');
    created.parentNode!.removeChild(created);
  }
  const xml = serialize(parsed);
  const restoredFingerprint = fingerprint(parse(xml));
  if (restoredFingerprint !== receipt.beforeFingerprint) conflict();
  return Object.freeze({ ...templateParagraphOoxmlScope, xml, fingerprint: restoredFingerprint });
}
