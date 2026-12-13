import type JSZip from 'jszip';
import {
  all,
  attr,
  ensure,
  CT,
  elements,
  mainPath,
  parseXml,
  R,
  REL,
  setWordAttr,
  typesPath,
  W,
  word,
  wordMime,
  writeXml,
} from './package';

const sectionOrder = [
  'type',
  'pgSz',
  'pgMar',
  'paperSrc',
  'pgBorders',
  'lnNumType',
  'pgNumType',
  'cols',
  'formProt',
  'vAlign',
  'noEndnote',
  'titlePg',
  'textDirection',
  'bidi',
  'rtlGutter',
  'docGrid',
  'printerSettings',
];

export function sectionProperty(section: Element, name: 'type' | 'titlePg' | 'pgNumType') {
  return ensure(section, name, sectionOrder.slice(sectionOrder.indexOf(name) + 1));
}

export async function hasEvenHeaders(zip: JSZip) {
  const settings = zip.file('word/settings.xml');
  return (
    !!settings &&
    all(parseXml(await settings.async('string')), 'evenAndOddHeaders').some(
      (node) => !['0', 'false', 'off'].includes(attr(node)),
    )
  );
}

export async function enableEvenHeaders(parts: PackageParts) {
  const file = parts.zip.file('word/settings.xml');
  const xml = parseXml(file ? await file.async('string') : `<w:settings xmlns:w="${W}"/>`);
  const settings = xml.documentElement;
  const option = ensure(settings, 'evenAndOddHeaders', [
    'bookFoldRevPrinting',
    'bookFoldPrinting',
    'bookFoldPrintingSheets',
    'drawingGridHorizontalSpacing',
    'drawingGridVerticalSpacing',
    'displayHorizontalDrawingGridEvery',
    'displayVerticalDrawingGridEvery',
    'doNotUseMarginsForDrawingGridOrigin',
    'drawingGridHorizontalOrigin',
    'drawingGridVerticalOrigin',
    'doNotShadeFormData',
    'noPunctuationKerning',
    'characterSpacingControl',
    'printTwoOnOne',
    'strictFirstAndLastChars',
    'noLineBreaksAfter',
    'noLineBreaksBefore',
    'savePreviewPicture',
    'doNotValidateAgainstSchema',
    'saveInvalidXml',
    'ignoreMixedContent',
    'alwaysShowPlaceholderText',
    'doNotDemarcateInvalidXml',
    'saveXmlDataOnly',
    'useXSLTWhenSaving',
    'saveThroughXslt',
    'showXMLTags',
    'alwaysMergeEmptyNamespace',
    'updateFields',
    'hdrShapeDefaults',
    'footnotePr',
    'endnotePr',
    'compat',
    'docVars',
    'rsids',
    'mathPr',
    'themeFontLang',
    'clrSchemeMapping',
    'shapeDefaults',
    'decimalSymbol',
    'listSeparator',
  ]);
  setWordAttr(option, 'val', 1);
  if (
    !elements(parts.rels.documentElement).some(
      (item) => item.getAttribute('Type') === `${R}/settings`,
    )
  )
    addRelationship(parts.rels, `${R}/settings`, 'settings.xml');
  setPartType(parts.types, 'word/settings.xml', `${wordMime}.settings+xml`);
  writeXml(parts.zip, 'word/settings.xml', xml);
}

export function relsFor(part: string) {
  const i = part.lastIndexOf('/') + 1;
  return `${part.slice(0, i)}_rels/${part.slice(i)}.rels`;
}

export async function readRels(zip: JSZip, part = mainPath) {
  const file = zip.file(relsFor(part));
  const xml = parseXml(file ? await file.async('string') : `<Relationships xmlns="${REL}"/>`);
  const root = xml.documentElement;
  if (root.namespaceURI !== REL || root.localName !== 'Relationships')
    throw new Error('无法读取文档部件关系。');
  const ids = new Set<string>();
  for (const rel of elements(root)) {
    const id = rel.getAttribute('Id');
    if (!id || ids.has(id)) throw new Error('文档部件关系缺失或重复。');
    ids.add(id);
  }
  return xml;
}

export function resolvePart(owner: string, target: string) {
  const segments = target.startsWith('/') ? [] : owner.split('/').slice(0, -1);
  for (const item of target.split('/')) {
    if (!item || item === '.') continue;
    if (item === '..') {
      if (!segments.pop()) throw new Error('部件路径超出了文档包。');
    } else {
      const name = decodeURIComponent(item);
      if (/[\\/:\0]/u.test(name) || name === '..' || name === '.')
        throw new Error('文档部件路径无效。');
      segments.push(name);
    }
  }
  return segments.join('/');
}

export function addRelationship(xml: Document, type: string, target: string, external = false) {
  const used = new Set(elements(xml.documentElement).map((item) => item.getAttribute('Id')));
  let i = used.size + 1;
  while (used.has(`rIdOH${i}`)) i++;
  const rel = xml.createElementNS(REL, 'Relationship');
  rel.setAttribute('Id', `rIdOH${i}`);
  rel.setAttribute('Type', type);
  rel.setAttribute('Target', target);
  if (external) rel.setAttribute('TargetMode', 'External');
  xml.documentElement.appendChild(rel);
  return `rIdOH${i}`;
}

export function setPartType(types: Document, path: string, mime: string) {
  const name = `/${path}`;
  const found = elements(types.documentElement).find(
    (node) => node.getAttribute('PartName') === name,
  );
  const type = found ?? types.documentElement.appendChild(types.createElementNS(CT, 'Override'));
  type.setAttribute('PartName', name);
  type.setAttribute('ContentType', mime);
}

export async function openParts(zip: JSZip) {
  const rels = await readRels(zip);
  const types = parseXml(await zip.file(typesPath)!.async('string'));
  const used = new Set(Object.keys(zip.files).map((path) => path.toLowerCase()));
  function uniquePath(path: string) {
    let candidate = path;
    let i = 1;
    const split = path.lastIndexOf('/') + 1;
    while (used.has(candidate.toLowerCase()))
      candidate = `${path.slice(0, split)}oh${++i}-${path.slice(split)}`;
    used.add(candidate.toLowerCase());
    return candidate;
  }
  function headerOrFooter(part: 'header' | 'footer', p?: Element) {
    const path = uniquePath(`word/${part}OfficeHelper.xml`);
    const id = addRelationship(rels, `${R}/${part}`, path.slice(5));
    setPartType(types, path, `${wordMime}.${part}+xml`);
    const xml = parseXml(`<w:${part === 'header' ? 'hdr' : 'ftr'} xmlns:w="${W}"/>`);
    xml.documentElement.appendChild(p ? xml.importNode(p, true) : word(xml, 'p'));
    writeXml(zip, path, xml);
    return id;
  }
  function save() {
    writeXml(zip, typesPath, types);
    writeXml(zip, relsFor(mainPath), rels);
  }
  return { zip, rels, types, uniquePath, headerOrFooter, save };
}

export type PackageParts = Awaited<ReturnType<typeof openParts>>;

export function addSectionReference(
  section: Element,
  part: 'header' | 'footer',
  variant: string,
  id: string,
) {
  const reference = word(section.ownerDocument, `${part}Reference`, { type: variant });
  reference.setAttributeNS(R, 'r:id', id);
  const before = elements(section).find(
    (node) =>
      node.localName !== 'headerReference' &&
      (part === 'header' || node.localName !== 'footerReference'),
  );
  section.insertBefore(reference, before ?? null);
}
