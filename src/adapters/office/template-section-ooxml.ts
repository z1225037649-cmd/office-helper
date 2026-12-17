import type { TemplateSectionProperties } from '../../features/document-styles/template-spec';

const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const officeRelationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const xmlns = 'http://www.w3.org/2000/xmlns/';
const xmlNamespace = 'http://www.w3.org/XML/1998/namespace';
const maximumXmlLength = 20_000;
const maximumAttributes = 32;
const maximumTwips = 31_680;

/** No native document identity, native write, or native restoration is proved here. */
export const templateSectionOoxmlScope = Object.freeze({
  status: 'pure-section-xml-only' as const,
  nativeVerified: false as const,
  writePermission: false as const,
  restorePermission: false as const,
});
type PureXmlProof = typeof templateSectionOoxmlScope;
type SectionProperty = keyof TemplateSectionProperties;
const marginNames = Object.freeze({
  marginTop: 'top',
  marginRight: 'right',
  marginBottom: 'bottom',
  marginLeft: 'left',
  headerDistance: 'header',
  footerDistance: 'footer',
} as const);
const properties = Object.keys(marginNames) as SectionProperty[];

export class TemplateSectionOoxmlError extends Error {
  constructor(
    readonly code:
      'UNSUPPORTED_XML' | 'INVALID_PROPERTIES' | 'INVALID_OWNER' | 'INVALID_PLAN' | 'CONFLICT',
    message: string,
  ) {
    super(message);
    this.name = 'TemplateSectionOoxmlError';
  }
}
function unsupported(message: string): never {
  throw new TemplateSectionOoxmlError('UNSUPPORTED_XML', message);
}
function invalid(message: string): never {
  throw new TemplateSectionOoxmlError('INVALID_PROPERTIES', message);
}
function invalidPlan(): never {
  throw new TemplateSectionOoxmlError(
    'INVALID_PLAN',
    'Unknown, copied, expired or foreign handle.',
  );
}
function conflict(): never {
  throw new TemplateSectionOoxmlError('CONFLICT', 'The complete section fingerprint changed.');
}

interface XmlAttribute {
  name: string;
  prefix: string;
  localName: string;
  namespace: string;
  value: string;
  valueStart: number;
  valueEnd: number;
}
interface XmlElement {
  name: string;
  prefix: string;
  localName: string;
  namespace: string;
  attributes: XmlAttribute[];
  children: Array<XmlElement | string>;
}
interface SectionReference {
  readonly kind: 'header' | 'footer';
  readonly role: 'default' | 'even' | 'first';
  readonly id: string;
}
interface ParsedSection {
  xml: string;
  root: XmlElement;
  margin: XmlElement;
  references: readonly SectionReference[];
  leading: string;
  trailing: string;
}

function validCharacters(value: string): boolean {
  for (let index = 0; index < value.length; index++) {
    const code = value.charCodeAt(index);
    if ((code < 32 && code !== 9 && code !== 10 && code !== 13) || code >= 0xfffe) return false;
    if (code >= 0xd800 && code <= 0xdbff) {
      const next = value.charCodeAt(++index);
      if (!(next >= 0xdc00 && next <= 0xdfff)) return false;
    } else if (code >= 0xdc00 && code <= 0xdfff) return false;
  }
  return true;
}
const xmlSpace = (character: string | undefined) =>
  character !== undefined && /^[\t\n\r ]$/u.test(character);
const normalizeLines = (value: string) => value.replace(/\r\n?/gu, '\n');

/** Decode only XML's predefined/numeric entities, preserving reference whitespace semantics. */
function attributeValue(raw: string): string {
  const entities: Readonly<Record<string, string>> = {
    amp: '&',
    lt: '<',
    gt: '>',
    quot: '"',
    apos: "'",
  };
  let value = '';
  for (let index = 0; index < raw.length; index++) {
    const character = raw[index]!;
    if (character === '<') unsupported('An attribute contains an unescaped less-than sign.');
    if (character !== '&') {
      if (character === '\r' && raw[index + 1] === '\n') index++;
      value += xmlSpace(character) ? ' ' : character;
      continue;
    }
    const end = raw.indexOf(';', index + 1);
    if (end < 0) unsupported('An attribute has an unterminated entity.');
    const entity = raw.slice(index + 1, end);
    if (Object.hasOwn(entities, entity)) value += entities[entity];
    else {
      const hex = /^#x[0-9a-f]+$/iu.test(entity) && entity.startsWith('#x');
      if (!hex && !/^#[0-9]+$/u.test(entity)) unsupported('An XML entity is unsupported.');
      const point = Number.parseInt(entity.slice(hex ? 2 : 1), hex ? 16 : 10);
      if (!Number.isSafeInteger(point) || point < 0 || point > 0x10ffff)
        unsupported('An XML character reference is outside Unicode.');
      const decoded = String.fromCodePoint(point);
      if (!validCharacters(decoded))
        unsupported('An XML reference decodes to an illegal character.');
      value += decoded;
    }
    index = end;
  }
  return value;
}

/**
 * A deliberately small XML grammar, independent of DOMParser recovery behavior.
 * Only ASCII QNames, declarations on elements, quoted attributes, elements and
 * literal formatting whitespace are accepted. No DTD, PI, comment, CDATA or text.
 * The grammar validates every token before schema validation; it never repairs XML.
 */
function parseSyntax(xml: string): Omit<ParsedSection, 'margin' | 'references'> {
  if (typeof xml !== 'string' || !xml || xml.length > maximumXmlLength || !validCharacters(xml))
    unsupported('Expected a bounded, valid XML section fragment.');
  let cursor = 0;
  let nodeCount = 0;
  const whitespace = () => {
    const start = cursor;
    while (xmlSpace(xml[cursor])) cursor++;
    return xml.slice(start, cursor);
  };
  const name = () => {
    const start = cursor;
    while (cursor < xml.length && /^[A-Za-z0-9_.:\-]$/u.test(xml[cursor]!)) cursor++;
    const result = xml.slice(start, cursor);
    if (!/^[A-Za-z_][A-Za-z0-9_.\-]*(?::[A-Za-z_][A-Za-z0-9_.\-]*)?$/u.test(result))
      unsupported('Expected an ASCII XML QName.');
    const pieces = result.split(':');
    return {
      name: result,
      prefix: pieces.length === 2 ? pieces[0]! : '',
      localName: pieces.at(-1)!,
    };
  };
  const element = (inherited: ReadonlyMap<string, string>, depth: number): XmlElement => {
    if (depth > 1 || ++nodeCount > 32 || xml[cursor++] !== '<')
      unsupported('Nested or oversized section content is unsupported.');
    const tag = name();
    const rawAttributes: Array<Omit<XmlAttribute, 'namespace'>> = [];
    const lexicalNames = new Set<string>();
    let empty = false;
    while (true) {
      const separated = whitespace().length > 0;
      if (xml.startsWith('/>', cursor)) {
        cursor += 2;
        empty = true;
        break;
      }
      if (xml[cursor] === '>') {
        cursor++;
        break;
      }
      if (!separated || rawAttributes.length >= maximumAttributes)
        unsupported('Attributes need whitespace separation and a bounded count.');
      const attr = name();
      if (lexicalNames.has(attr.name)) unsupported('Duplicate lexical attribute name.');
      lexicalNames.add(attr.name);
      whitespace();
      if (xml[cursor++] !== '=') unsupported('Expected an attribute assignment.');
      whitespace();
      const quote = xml[cursor++];
      if (quote !== '"' && quote !== "'") unsupported('Attribute values must be quoted.');
      const valueStart = cursor;
      while (cursor < xml.length && xml[cursor] !== quote) cursor++;
      if (cursor === xml.length) unsupported('Unterminated attribute value.');
      rawAttributes.push({
        ...attr,
        value: attributeValue(xml.slice(valueStart, cursor)),
        valueStart,
        valueEnd: cursor,
      });
      cursor++;
    }
    const bindings = new Map(inherited);
    for (const attr of rawAttributes) {
      if (attr.name !== 'xmlns' && attr.prefix !== 'xmlns') continue;
      const prefix = attr.name === 'xmlns' ? '' : attr.localName;
      const uri = attr.value;
      if (
        prefix === 'xmlns' ||
        uri === xmlns ||
        (prefix === 'xml' ? uri !== xmlNamespace : uri === xmlNamespace) ||
        (prefix !== '' && uri === '') ||
        (uri !== '' && (!/^[A-Za-z][A-Za-z0-9+.\-]*:/u.test(uri) || /[\s<>"{}|\\^`]/u.test(uri)))
      )
        unsupported('Reserved, empty or unsupported namespace declaration.');
      bindings.set(prefix, uri);
    }
    const resolve = (prefix: string, attribute: boolean) => {
      if (prefix === 'xmlns') unsupported('The xmlns prefix is reserved for declarations.');
      if (!prefix && attribute) return '';
      const uri = bindings.get(prefix);
      if (prefix && !uri) unsupported('An XML prefix is unbound.');
      return uri ?? '';
    };
    const expandedNames = new Set<string>();
    const attributes = rawAttributes.map((attr): XmlAttribute => {
      const namespace =
        attr.name === 'xmlns' || attr.prefix === 'xmlns' ? xmlns : resolve(attr.prefix, true);
      const expanded = JSON.stringify([namespace, attr.localName]);
      if (expandedNames.has(expanded)) unsupported('Duplicate expanded attribute name.');
      expandedNames.add(expanded);
      return { ...attr, namespace };
    });
    const result: XmlElement = {
      ...tag,
      namespace: resolve(tag.prefix, false),
      attributes,
      children: [],
    };
    if (empty) return result;
    while (cursor < xml.length) {
      if (xml.startsWith('</', cursor)) {
        cursor += 2;
        if (name().name !== tag.name) unsupported('Mismatched closing element.');
        whitespace();
        if (xml[cursor++] !== '>') unsupported('Malformed closing element.');
        return result;
      }
      if (xml[cursor] === '<') result.children.push(element(bindings, depth + 1));
      else {
        const text = whitespace();
        if (!text) unsupported('Only literal formatting whitespace is allowed in section content.');
        result.children.push(normalizeLines(text));
      }
    }
    return unsupported('An XML element is not closed.');
  };
  const leading = normalizeLines(whitespace());
  const root = element(new Map([['xml', xmlNamespace]]), 0);
  const trailing = normalizeLines(whitespace());
  if (cursor !== xml.length) unsupported('Only one XML root is supported.');
  return { xml, root, leading, trailing };
}

type AttributeRule = (value: string) => boolean;
interface ElementRules {
  attributes: Readonly<Record<string, AttributeRule>>;
  required?: readonly string[];
}
const integer =
  (minimum: number, maximum: number): AttributeRule =>
  (value) =>
    /^(?:0|[1-9][0-9]*|-[1-9][0-9]*)$/u.test(value) &&
    Number.isSafeInteger(Number(value)) &&
    Number(value) >= minimum &&
    Number(value) <= maximum;
const values =
  (...allowed: string[]): AttributeRule =>
  (value) =>
    allowed.includes(value);
const twips = integer(0, maximumTwips);
const onOff = values('0', '1', 'true', 'false', 'on', 'off');
const sectionRules: Readonly<Record<string, ElementRules>> = {
  type: {
    attributes: { val: values('nextPage', 'nextColumn', 'continuous', 'evenPage', 'oddPage') },
    required: ['val'],
  },
  pgSz: {
    attributes: {
      w: integer(1, maximumTwips),
      h: integer(1, maximumTwips),
      orient: values('portrait', 'landscape'),
      code: integer(0, 65535),
    },
    required: ['w', 'h'],
  },
  pgMar: {
    attributes: {
      top: twips,
      right: twips,
      bottom: twips,
      left: twips,
      header: twips,
      footer: twips,
      gutter: twips,
    },
    required: Object.values(marginNames),
  },
  pgNumType: {
    attributes: { fmt: values('numberInDash', 'decimal'), start: integer(0, 32767) },
  },
  cols: {
    attributes: {
      num: values('1'),
      space: twips,
      sep: onOff,
      equalWidth: values('1', 'true', 'on'),
    },
  },
  formProt: { attributes: { val: onOff } },
  vAlign: { attributes: { val: values('top', 'center', 'both', 'bottom') }, required: ['val'] },
  noEndnote: { attributes: { val: onOff } },
  titlePg: { attributes: { val: onOff } },
  textDirection: {
    attributes: { val: values('lrTb', 'tbRl', 'btLr', 'lrTbV', 'tbRlV', 'tbLrV') },
    required: ['val'],
  },
  bidi: { attributes: { val: onOff } },
  rtlGutter: { attributes: { val: onOff } },
  docGrid: {
    attributes: {
      type: values('default', 'lines', 'linesAndChars', 'snapToChars'),
      linePitch: twips,
      charSpace: integer(-2147483648, 2147483647),
    },
  },
};
const sectionOrder = Object.keys(sectionRules);
function validateAttributes(element: XmlElement, rules: ElementRules): void {
  for (const attr of element.attributes) {
    if (attr.namespace === xmlns) continue;
    if (
      attr.namespace !== word ||
      !Object.hasOwn(rules.attributes, attr.localName) ||
      !rules.attributes[attr.localName]!(attr.value)
    )
      unsupported('Unsupported, noncanonical or out-of-range section attribute.');
  }
  if (
    rules.required?.some(
      (name) =>
        !element.attributes.some((attr) => attr.namespace === word && attr.localName === name),
    )
  )
    unsupported('An explicit section attribute is missing.');
}
function readReference(element: XmlElement, kind: SectionReference['kind']): SectionReference {
  const attributes = element.attributes.filter((attr) => attr.namespace !== xmlns);
  const role = attributes.find((a) => a.namespace === word && a.localName === 'type')?.value;
  const id = attributes.find(
    (a) => a.namespace === officeRelationships && a.localName === 'id',
  )?.value;
  if (
    attributes.length !== 2 ||
    (role !== 'default' && role !== 'even' && role !== 'first') ||
    !id ||
    !/^[A-Za-z_][A-Za-z0-9_.-]{0,127}$/u.test(id)
  )
    unsupported('Invalid header or footer reference.');
  return Object.freeze({ kind, role, id });
}
function parse(xml: string): ParsedSection {
  const parsed = parseSyntax(xml);
  const { root } = parsed;
  if (root.namespace !== word || root.localName !== 'sectPr' || !root.prefix)
    unsupported('Expected one explicitly prefixed Word sectPr fragment.');
  const hex: AttributeRule = (value) => /^[0-9a-f]{8}$/iu.test(value);
  validateAttributes(root, {
    attributes: { rsidR: hex, rsidDel: hex, rsidRPr: hex, rsidSect: hex },
  });
  let previous = -1;
  let margin: XmlElement | undefined;
  const references: SectionReference[] = [];
  for (const child of root.children) {
    if (typeof child === 'string') continue;
    if (
      child.namespace !== word ||
      !child.prefix ||
      child.children.some((n) => typeof n !== 'string')
    )
      unsupported('Expected a prefixed Word section property without nested elements.');
    // Word can interleave the two kinds in one leading reference group.
    if (child.localName === 'headerReference' || child.localName === 'footerReference') {
      const ref = readReference(child, child.localName === 'headerReference' ? 'header' : 'footer');
      if (
        previous !== -1 ||
        references.some(
          (other) => other.id === ref.id || (other.kind === ref.kind && other.role === ref.role),
        )
      )
        unsupported('Duplicate or misplaced header or footer reference.');
      references.push(ref);
      continue;
    }
    const position = sectionOrder.indexOf(child.localName);
    if (position <= previous)
      unsupported('Unsupported, duplicate or out-of-order section property.');
    previous = position;
    validateAttributes(child, sectionRules[child.localName]!);
    if (child.localName === 'pgMar') margin = child;
  }
  if (!margin) unsupported('A unique pgMar with all six explicit values is required.');
  return { ...parsed, margin, references: Object.freeze(references) };
}
function canonical(element: XmlElement): unknown {
  const attributes = element.attributes.map((attr) => [
    attr.namespace,
    attr.localName,
    attr.name,
    attr.value,
  ]);
  attributes.sort((left, right) => {
    const a = JSON.stringify(left);
    const b = JSON.stringify(right);
    return a < b ? -1 : a > b ? 1 : 0;
  });
  return [
    element.namespace,
    element.localName,
    element.name,
    attributes,
    element.children.map((child) =>
      typeof child === 'string' ? ['text', child] : canonical(child),
    ),
  ];
}
function fingerprint(parsed: ParsedSection): string {
  // A complete bounded canonical witness; no short-hash collision or metadata masking.
  return JSON.stringify([parsed.leading, canonical(parsed.root), parsed.trailing]);
}
function marginAttribute(parsed: ParsedSection, property: SectionProperty): XmlAttribute {
  return parsed.margin.attributes.find(
    (attr) => attr.namespace === word && attr.localName === marginNames[property],
  )!;
}
interface AttributeEdit {
  property: SectionProperty;
  rawValue: string;
}
function edit(parsed: ParsedSection, changes: readonly AttributeEdit[]): string {
  const edits = changes.map((change) => ({
    ...change,
    attribute: marginAttribute(parsed, change.property),
  }));
  edits.sort((left, right) => right.attribute.valueStart - left.attribute.valueStart);
  let xml = parsed.xml;
  for (const { attribute, rawValue } of edits)
    xml = xml.slice(0, attribute.valueStart) + rawValue + xml.slice(attribute.valueEnd);
  return xml;
}

/** Snapshot each caller descriptor once; never read back through the caller object. */
function dataRecord(
  input: unknown,
  allowed: readonly string[],
  required: readonly string[],
): Record<string, unknown> {
  if (
    !input ||
    typeof input !== 'object' ||
    Array.isArray(input) ||
    ![Object.prototype, null].includes(Object.getPrototypeOf(input))
  )
    invalid('Expected supported plain data records.');
  const snapshot: Record<string, unknown> = Object.create(null);
  for (const key of Reflect.ownKeys(input)) {
    const descriptor = Object.getOwnPropertyDescriptor(input, key);
    if (
      typeof key !== 'string' ||
      !allowed.includes(key) ||
      !descriptor?.enumerable ||
      !('value' in descriptor)
    )
      invalid('Only supported enumerable own data fields are accepted.');
    Object.defineProperty(snapshot, key, { value: descriptor.value, enumerable: true });
  }
  if (required.some((key) => !Object.hasOwn(snapshot, key)))
    invalid('A required field is missing.');
  return Object.freeze(snapshot);
}
interface Patch {
  properties: Readonly<TemplateSectionProperties>;
  edits: AttributeEdit[];
}
function patchFor(input: TemplateSectionProperties): Patch {
  try {
    const record = dataRecord(input, properties, []);
    if (!Object.keys(record).length) invalid('At least one section property is required.');
    const normalized: TemplateSectionProperties = {};
    const edits: AttributeEdit[] = [];
    for (const property of properties) {
      if (!Object.hasOwn(record, property)) continue;
      const point = dataRecord(record[property], ['unit', 'value'], ['unit', 'value']);
      const value = point.value;
      if (
        point.unit !== 'pt' ||
        typeof value !== 'number' ||
        !Number.isFinite(value) ||
        value < 0 ||
        Object.is(value, -0) ||
        !Number.isSafeInteger(value * 20) ||
        value * 20 > maximumTwips ||
        (value * 20) / 20 !== value
      )
        invalid('Expected exact non-negative points representing integer twips in 0..31680.');
      normalized[property] = Object.freeze({ unit: 'pt', value });
      edits.push({ property, rawValue: String(value * 20) });
    }
    return { properties: Object.freeze(normalized), edits };
  } catch (error) {
    if (error instanceof TemplateSectionOoxmlError) throw error;
    return invalid('Expected supported plain data records.');
  }
}

export interface TemplateSectionOoxmlOwner extends PureXmlProof {
  readonly kind: 'section-xml-owner';
}
export interface TemplateSectionOoxmlPlan extends PureXmlProof {
  readonly kind: 'section-xml-plan';
  readonly beforeFingerprint: string;
  readonly afterFingerprint: string;
  readonly properties: Readonly<TemplateSectionProperties>;
}
export interface TemplateSectionOoxmlReceipt extends PureXmlProof {
  readonly kind: 'section-xml-receipt';
  readonly beforeFingerprint: string;
  readonly afterFingerprint: string;
}
export interface TemplateSectionOoxmlResult extends PureXmlProof {
  readonly xml: string;
  readonly fingerprint: string;
}
interface OwnerState {
  generation: number;
  receipt?: TemplateSectionOoxmlReceipt;
}
interface PlanState {
  owner: TemplateSectionOoxmlOwner;
  generation: number;
  patch: Patch;
}
interface ReceiptState {
  owner: TemplateSectionOoxmlOwner;
  generation: number;
  origins: AttributeEdit[];
}
const owners = new WeakMap<TemplateSectionOoxmlOwner, OwnerState>();
const plans = new WeakMap<TemplateSectionOoxmlPlan, PlanState>();
const receipts = new WeakMap<TemplateSectionOoxmlReceipt, ReceiptState>();
function ownerState(owner: TemplateSectionOoxmlOwner): OwnerState {
  const state = owners.get(owner);
  if (!state)
    throw new TemplateSectionOoxmlError('INVALID_OWNER', 'Unknown, copied or disposed XML owner.');
  return state;
}

/** One owner per caller-managed XML copy. This cannot prove a real native document's identity. */
export function createTemplateSectionOoxmlOwner(): TemplateSectionOoxmlOwner {
  const owner = Object.freeze({ ...templateSectionOoxmlScope, kind: 'section-xml-owner' as const });
  owners.set(owner, { generation: 0 });
  return owner;
}
/** Invalidate every plan/receipt from this owner and release its current receipt. */
export function disposeTemplateSectionOoxmlOwner(owner: TemplateSectionOoxmlOwner): void {
  ownerState(owner);
  owners.delete(owner);
}
export function fingerprintTemplateSectionOoxml(xml: string): string {
  return fingerprint(parse(xml));
}
export function inspectTemplateSectionOoxml(xml: string): PureXmlProof & {
  readonly fingerprint: string;
  /** Syntactic references only. The enclosing document must resolve each relationship. */
  readonly references: readonly SectionReference[];
  readonly twips: Readonly<Record<SectionProperty, number>>;
} {
  const parsed = parse(xml);
  const twipValues = Object.fromEntries(
    properties.map((property) => [property, Number(marginAttribute(parsed, property).value)]),
  ) as Record<SectionProperty, number>;
  return Object.freeze({
    ...templateSectionOoxmlScope,
    fingerprint: fingerprint(parsed),
    references: parsed.references,
    twips: Object.freeze(twipValues),
  });
}
export function planTemplateSectionOoxml(
  owner: TemplateSectionOoxmlOwner,
  beforeXml: string,
  input: TemplateSectionProperties,
): TemplateSectionOoxmlPlan {
  const state = ownerState(owner);
  const patch = patchFor(input);
  const before = parse(beforeXml);
  const after = parse(edit(before, patch.edits));
  const plan = Object.freeze({
    ...templateSectionOoxmlScope,
    kind: 'section-xml-plan' as const,
    beforeFingerprint: fingerprint(before),
    afterFingerprint: fingerprint(after),
    properties: patch.properties,
  });
  plans.set(plan, { owner, generation: state.generation, patch });
  return plan;
}
/** A successful apply consumes this plan and expires older plans/receipts for the owner. */
export function applyTemplateSectionOoxml(
  owner: TemplateSectionOoxmlOwner,
  plan: TemplateSectionOoxmlPlan,
  freshBeforeXml: string,
): TemplateSectionOoxmlResult & { readonly receipt: TemplateSectionOoxmlReceipt } {
  const currentOwner = ownerState(owner);
  const state = plans.get(plan);
  if (!state || state.owner !== owner || state.generation !== currentOwner.generation)
    invalidPlan();
  const before = parse(freshBeforeXml);
  if (fingerprint(before) !== plan.beforeFingerprint) conflict();
  const origins = state.patch.edits.map(({ property }) => {
    const attr = marginAttribute(before, property);
    return { property, rawValue: before.xml.slice(attr.valueStart, attr.valueEnd) };
  });
  const xml = edit(before, state.patch.edits);
  const afterFingerprint = fingerprint(parse(xml));
  if (afterFingerprint !== plan.afterFingerprint) conflict();
  const receipt = Object.freeze({
    ...templateSectionOoxmlScope,
    kind: 'section-xml-receipt' as const,
    beforeFingerprint: plan.beforeFingerprint,
    afterFingerprint,
  });
  currentOwner.generation++;
  currentOwner.receipt = receipt;
  receipts.set(receipt, { owner, generation: currentOwner.generation, origins });
  plans.delete(plan);
  return Object.freeze({
    ...templateSectionOoxmlScope,
    xml,
    fingerprint: afterFingerprint,
    receipt,
  });
}
/** Restore requested attribute values only, using the freshly supplied after fragment. */
export function restoreTemplateSectionOoxml(
  owner: TemplateSectionOoxmlOwner,
  receipt: TemplateSectionOoxmlReceipt,
  freshAfterXml: string,
): TemplateSectionOoxmlResult {
  const currentOwner = ownerState(owner);
  const state = receipts.get(receipt);
  if (
    !state ||
    state.owner !== owner ||
    state.generation !== currentOwner.generation ||
    currentOwner.receipt !== receipt
  )
    invalidPlan();
  const after = parse(freshAfterXml);
  if (fingerprint(after) !== receipt.afterFingerprint) conflict();
  const xml = edit(after, state.origins);
  const beforeFingerprint = fingerprint(parse(xml));
  if (beforeFingerprint !== receipt.beforeFingerprint) conflict();
  currentOwner.generation++;
  currentOwner.receipt = undefined;
  receipts.delete(receipt);
  return Object.freeze({ ...templateSectionOoxmlScope, xml, fingerprint: beforeFingerprint });
}
