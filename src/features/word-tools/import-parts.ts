import {
  all,
  attr,
  child,
  children,
  elements,
  ensure,
  mainPath,
  paragraphStyle,
  parseXml,
  R,
  serialize,
  setWordAttr,
  typesPath,
  W,
  word,
  wordMime,
  writeXml,
  type WordDocument,
} from './package';
import {
  addRelationship,
  readRels,
  relsFor,
  resolvePart,
  setPartType,
  type PackageParts,
} from './parts';

const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const styleReferences = [
  'pStyle',
  'rStyle',
  'tblStyle',
  'basedOn',
  'next',
  'link',
  'styleLink',
  'numStyleLink',
];

function relationshipAttributes(root: Element) {
  return [root, ...all(root, '*', '*')].flatMap((node) =>
    Array.from(node.attributes).filter(
      (attribute) =>
        attribute.namespaceURI === R ||
        (attribute.namespaceURI === 'urn:schemas-microsoft-com:office:office' &&
          attribute.localName === 'relid'),
    ),
  );
}

export async function checkNumbering(doc: WordDocument) {
  const used = doc.paragraphs
    .map((p) => paragraphStyle(doc, child(p, 'pPr')))
    .filter((style) => style.numbered);
  if (!used.length) return;
  const file = doc.zip.file('word/numbering.xml');
  if (file) {
    const xml = parseXml(await file.async('string'));
    const abstract = new Set(all(xml, 'abstractNum').map((item) => attr(item, 'abstractNumId')));
    const complete = all(xml, 'num').filter((node) =>
      abstract.has(attr(child(node, 'abstractNumId'))),
    );
    const ids = new Set(complete.map((node) => attr(node, 'numId')));
    if (used.every((style) => ids.has(style.numId))) return;
  }
  throw new Error(`${doc.source.name} 中使用的编号列表缺少编号定义，请在原软件中另存为完整 DOCX。`);
}

function mapIds(target: Document, source: Document, name: string, key: string) {
  const ids = new Map<string, string>();
  let next =
    all(target, name).reduce(
      (highest, node) => Math.max(highest, Number(attr(node, key)) || 0),
      0,
    ) + 1;
  for (const node of all(source, name)) {
    const original = attr(node, key);
    if (!original || ids.has(original)) throw new Error('编号定义缺失或重复。');
    ids.set(original, String(next));
    setWordAttr(node, key, next++);
  }
  return ids;
}

function remap(root: Element, references: string[], ids: Map<string, string>) {
  for (const name of references) {
    for (const ref of all(root, name)) {
      const mapped = ids.get(attr(ref));
      if (mapped) setWordAttr(ref, 'val', mapped);
    }
  }
}

async function sharedPart(parts: PackageParts, doc: WordDocument, kind: 'styles' | 'numbering') {
  const path = `word/${kind}.xml`;
  const original = doc.zip.file(path);
  if (!original) return;
  const source = parseXml(await original.async('string'));
  const existing = parts.zip.file(path);
  const target = existing
    ? parseXml(await existing.async('string'))
    : parseXml(`<w:${kind} xmlns:w="${W}"/>`);
  if (
    !elements(parts.rels.documentElement).some((rel) => rel.getAttribute('Type') === `${R}/${kind}`)
  )
    addRelationship(parts.rels, `${R}/${kind}`, `${kind}.xml`);
  setPartType(parts.types, path, `${wordMime}.${kind}+xml`);
  return { source, target, path };
}

// Word uses one shared styles.xml and numbering.xml. A paragraph may inherit a
// number through its style, and a numbering level can refer back to that style.
async function prepareDefinitions(parts: PackageParts, doc: WordDocument, index: number) {
  const styles = await sharedPart(parts, doc, 'styles');
  const numbering = await sharedPart(parts, doc, 'numbering');
  const styleMap = new Map<string, string>();
  const added: Element[] = [];
  let numMap = new Map<string, string>();
  if (numbering) {
    const { source, target } = numbering;
    const pictureMap = mapIds(target, source, 'numPicBullet', 'numPicBulletId');
    const abstracts = mapIds(target, source, 'abstractNum', 'abstractNumId');
    numMap = mapIds(target, source, 'num', 'numId');
    remap(source.documentElement, ['abstractNumId'], abstracts);
    remap(source.documentElement, ['lvlPicBulletId'], pictureMap);
  }
  if (styles) {
    const existing = new Map(
      all(styles.target, 'style').map((node) => [attr(node, 'styleId'), node]),
    );
    const names = new Set(all(styles.target, 'name').map((node) => attr(node).toLowerCase()));
    const incoming = all(styles.source, 'style');
    // Reuse identical sets in common same-template merges. If the definitions
    // differ, isolate even apparently equal children of a changed parent style.
    const same =
      !numbering &&
      incoming.every((style) => {
        const old = existing.get(attr(style, 'styleId'));
        return old && serialize(old) === serialize(style);
      });
    const importedIds = new Set(incoming.map((style) => attr(style, 'styleId')));
    for (const style of incoming) {
      const id = attr(style, 'styleId');
      if (!id || styleMap.has(id)) throw new Error('样式标识缺失或重复。');
      let mapped = id;
      if (!same && existing.has(id)) {
        mapped = `OH${index}_${id}`;
        while (existing.has(mapped) || importedIds.has(mapped)) mapped = `_${mapped}`;
      }
      styleMap.set(id, mapped);
      if (same) continue;
      setWordAttr(style, 'styleId', mapped);
      // An imported default must never change unstyled paragraphs in earlier documents.
      if (attr(style, 'default')) style.removeAttributeNS(W, 'default');
      const name = child(style, 'name');
      if (name && names.has(attr(name).toLowerCase())) {
        const level = /^(?:heading|标题)\s*([1-9])$/iu.exec(attr(name))?.[1];
        if (level) {
          const props = ensure(style, 'pPr', ['rPr', 'tblPr', 'trPr', 'tcPr', 'tblStylePr']);
          if (!child(props, 'outlineLvl'))
            setWordAttr(ensure(props, 'outlineLvl', ['rPr', 'sectPr']), 'val', Number(level) - 1);
        }
        let value = `${attr(name)} · ${index}`;
        while (names.has(value.toLowerCase())) value += '_';
        setWordAttr(name, 'val', value);
      }
      names.add(attr(name).toLowerCase());
      added.push(style);
      existing.set(mapped, style);
    }
  }
  const styleIds = new Set([
    ...(styles ? all(styles.target, 'style').map((node) => attr(node, 'styleId')) : []),
    ...styleMap.keys(),
  ]);
  if (!styles) {
    const old = parts.zip.file('word/styles.xml');
    if (old)
      for (const style of all(parseXml(await old.async('string')), 'style'))
        styleIds.add(attr(style, 'styleId'));
  }
  for (const name of ['pStyle', 'rStyle', 'tblStyle']) {
    if (all(doc.body, name).some((ref) => !styleIds.has(attr(ref))))
      throw new Error(`${doc.source.name} 存在缺少定义的样式，请先修复样式。`);
  }
  function update(root: Element) {
    if (doc.defaultParagraphStyle) {
      for (const p of all(root, 'p')) {
        const props = child(p, 'pPr') ?? p.insertBefore(word(p.ownerDocument, 'pPr'), p.firstChild);
        if (!child(props, 'pStyle'))
          props.insertBefore(
            word(p.ownerDocument, 'pStyle', { val: doc.defaultParagraphStyle }),
            props.firstChild,
          );
      }
    }
    remap(root, styleReferences, styleMap);
    remap(root, ['numId'], numMap);
  }
  if (styles && added.length) {
    for (const style of added) {
      update(style);
      styles.target.documentElement.appendChild(styles.target.importNode(style, true));
    }
    writeXml(parts.zip, styles.path, styles.target);
  }
  if (numbering) update(numbering.source.documentElement);
  return { update, numbering };
}

export async function importDocument(
  parts: PackageParts,
  doc: WordDocument,
  index: number,
  existing: Element,
) {
  const { update, numbering } = await prepareDefinitions(parts, doc, index);
  const sourceTypes = elements(
    parseXml(await doc.zip.file(typesPath)!.async('string')).documentElement,
  );
  const copied = new Map<string, string>();
  let drawingId = all(existing, 'docPr', WP).reduce(
    (max, node) => Math.max(max, Number(node.getAttribute('id')) || 0),
    0,
  );
  function prepareContent(root: Element) {
    update(root);
    for (const p of all(root, 'p')) {
      p.removeAttributeNS(W14, 'paraId');
      p.removeAttributeNS(W14, 'textId');
    }
    for (const node of all(root, 'docPr', WP)) node.setAttribute('id', String(++drawingId));
  }
  async function copyPart(path: string): Promise<string> {
    const mapped = copied.get(path);
    if (mapped) return mapped;
    const file = doc.zip.file(path);
    if (!file || path === mainPath || path.endsWith('.rels') || path === typesPath)
      throw new Error(`缺少或无法合并文档部件 ${path}。`);
    const pathTarget = parts.uniquePath(path);
    copied.set(path, pathTarget);
    const extension = path.split('.').at(-1)!.toLowerCase();
    const type =
      sourceTypes.find((node) => node.getAttribute('PartName') === `/${path}`) ??
      sourceTypes.find((node) => node.getAttribute('Extension')?.toLowerCase() === extension);
    const mime = type?.getAttribute('ContentType');
    if (!mime) throw new Error(`部件 ${path} 缺少内容类型。`);
    setPartType(parts.types, pathTarget, mime);
    if (/\.(?:header|footer)\+xml$/iu.test(mime)) {
      const xml = parseXml(await file.async('string'));
      prepareContent(xml.documentElement);
      writeXml(parts.zip, pathTarget, xml);
    } else parts.zip.file(pathTarget, await file.async('uint8array'), { createFolders: false });
    if (doc.zip.file(relsFor(path))) {
      const xml = await readRels(doc.zip, path);
      for (const rel of elements(xml.documentElement)) {
        if (rel.getAttribute('TargetMode') === 'External') continue;
        const referenced = resolvePart(path, rel.getAttribute('Target') ?? '');
        rel.setAttribute('Target', `/${await copyPart(referenced)}`);
      }
      writeXml(parts.zip, relsFor(pathTarget), xml);
    }
    return pathTarget;
  }
  async function importReferences(root: Element, owner: string, rels: Document) {
    const attributes = relationshipAttributes(root);
    if (!attributes.length) return;
    const original = elements((await readRels(doc.zip, owner)).documentElement);
    const mapped = new Map<string, string>();
    for (const attribute of attributes) {
      const id = attribute.value;
      if (!mapped.has(id)) {
        const rel = original.find((node) => node.getAttribute('Id') === id);
        const type = rel?.getAttribute('Type');
        const target = rel?.getAttribute('Target');
        if (!rel || !type || !target) throw new Error(`文档缺少关系 ${id} 对应的部件。`);
        const external = rel.getAttribute('TargetMode') === 'External';
        const rewritten = external ? target : `/${await copyPart(resolvePart(owner, target))}`;
        mapped.set(id, addRelationship(rels, type, rewritten, external));
      }
      attribute.ownerElement!.setAttributeNS(
        attribute.namespaceURI,
        attribute.name,
        mapped.get(id)!,
      );
    }
  }
  prepareContent(doc.body);
  await importReferences(doc.body, mainPath, parts.rels);
  if (numbering) {
    const { source, target, path } = numbering;
    const rels = await readRels(parts.zip, path);
    await importReferences(source.documentElement, path, rels);
    if (elements(rels.documentElement).length) writeXml(parts.zip, relsFor(path), rels);
    const order = ['numPicBullet', 'abstractNum', 'num', 'numIdMacAtCleanup'];
    for (const [i, name] of order.slice(0, 3).entries()) {
      const later = elements(target.documentElement).find(
        (item) => order.indexOf(item.localName) > i,
      );
      for (const node of children(source.documentElement, name))
        target.documentElement.insertBefore(target.importNode(node, true), later ?? null);
    }
    writeXml(parts.zip, path, target);
  }
}

// Keep resources still reachable from any part, including shared images used by
// headers, charts and picture bullet lists in otherwise independent chapters.
export async function pruneChapterParts(doc: WordDocument) {
  const rels = await readRels(doc.zip);
  const used = new Set(relationshipAttributes(doc.body).map((ref) => ref.value));
  const owners = new Set<string>();
  async function visit(path: string) {
    if (owners.has(path)) return;
    owners.add(path);
    const childRels =
      path === mainPath ? rels : doc.zip.file(relsFor(path)) && (await readRels(doc.zip, path));
    if (!childRels) return;
    for (const link of elements(childRels.documentElement)) {
      if (link.getAttribute('TargetMode') !== 'External')
        await visit(resolvePart(path, link.getAttribute('Target') ?? ''));
    }
  }
  for (const rel of elements(rels.documentElement)) {
    const type = rel.getAttribute('Type')?.split('/').at(-1) ?? '';
    if (
      [
        'image',
        'hyperlink',
        'header',
        'footer',
        'chart',
        'oleObject',
        'package',
        'diagramData',
        'diagramColors',
        'diagramLayout',
        'diagramQuickStyle',
      ].includes(type) &&
      !used.has(rel.getAttribute('Id') ?? '')
    )
      rels.documentElement.removeChild(rel);
  }
  await visit(mainPath);
  writeXml(doc.zip, relsFor(mainPath), rels);
  const types = parseXml(await doc.zip.file(typesPath)!.async('string'));
  for (const path of Object.keys(doc.zip.files)) {
    if (
      owners.has(path) ||
      !/^word\/(?:media\/|charts\/|embeddings\/|diagrams\/|[^/]*(?:header|footer)[^/]*\.xml$)/iu.test(
        path,
      )
    )
      continue;
    if (path.endsWith('/') || path.endsWith('.rels')) continue;
    doc.zip.remove(path);
    doc.zip.remove(relsFor(path));
    for (const type of elements(types.documentElement)) {
      if (type.getAttribute('PartName') === `/${path}`) types.documentElement.removeChild(type);
    }
  }
  writeXml(doc.zip, typesPath, types);
}
