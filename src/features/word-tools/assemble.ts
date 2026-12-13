import JSZip from 'jszip';
import { analyze } from './analysis';
import { checkNumbering, importDocument, pruneChapterParts } from './import-parts';
import {
  addSectionReference,
  openParts,
  type PackageParts,
  hasEvenHeaders,
  enableEvenHeaders,
  sectionProperty,
} from './parts';
import {
  all,
  attr,
  child,
  CT,
  elements,
  mainPath,
  packWord,
  paragraph,
  paragraphStyle,
  paragraphText,
  parseXml,
  R,
  REL,
  requireText,
  safeName,
  saveDocument,
  children,
  documentSections,
  ensure,
  serialize,
  setWordAttr,
  typesPath,
  validateNumber,
  W,
  word,
  wordMime,
  writeXml,
  type WordDocument,
  type WordFile,
} from './package';

export const templates = {
  会议纪要: ['会议时间', '会议地点', '参会人员', '会议议题', '议定事项与分工', '记录人'],
  工作总结: ['总结时段', '主要工作', '工作成果', '存在问题', '下一步安排', '汇报人', '日期'],
  申请书: ['受理单位', '申请事项', '申请理由', '申请人', '日期'],
  情况说明: ['致送单位', '基本情况', '事情经过', '处理情况', '说明人', '日期'],
  证明: ['被证明人', '证明事项', '证明用途', '出具单位', '日期'],
} as const;

export interface WritingOptions {
  template: keyof typeof templates;
  title: string;
  fields: Record<string, string>;
}

export async function compose(options: WritingOptions) {
  const { template, title, fields } = options;
  if (!Object.hasOwn(templates, template)) throw new Error('请重新选择文书类型。');
  requireText(title, 100, '文书标题');
  const lines = [title];
  const zip = new JSZip();
  zip.file(
    typesPath,
    `<Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${wordMime}.document.main+xml"/></Types>`,
    { createFolders: false },
  );
  zip.file(
    '_rels/.rels',
    `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
    { createFolders: false },
  );
  const xml = parseXml(`<w:document xmlns:w="${W}"><w:body/></w:document>`);
  const body = child(xml.documentElement, 'body')!;
  const heading = paragraph(xml, title, 'center');
  const run = child(heading, 'r')!;
  const props = run.insertBefore(word(xml, 'rPr'), run.firstChild);
  props.appendChild(word(xml, 'b'));
  props.appendChild(word(xml, 'sz', { val: 40 }));
  body.appendChild(heading);
  for (const label of templates[template]) {
    const value = fields[label] ?? '';
    requireText(value, 5000, label);
    const parts = value.split(/\r\n|\r|\n/u);
    const align = ['申请人', '出具单位', '说明人', '汇报人', '日期', '记录人'].includes(label)
      ? 'right'
      : 'left';
    for (const [index, part] of parts.entries()) {
      const line = index === 0 ? `${label}：${part}` : part;
      lines.push(line);
      const p = paragraph(xml, line, align);
      const pPr = child(p, 'pPr')!;
      pPr.insertBefore(
        word(xml, 'spacing', { line: 360, lineRule: 'auto', after: 120 }),
        pPr.firstChild,
      );
      body.appendChild(p);
    }
  }
  body.appendChild(word(xml, 'sectPr'));
  writeXml(zip, mainPath, xml);
  return { lines, file: { name: `${safeName(title)}.文书.docx`, bytes: await packWord(zip) } };
}

const unsupported = new Set([
  'altChunk',
  'ins',
  'del',
  'moveFrom',
  'moveTo',
  'customXml',
  'footnoteReference',
  'endnoteReference',
  'commentReference',
  'commentRangeStart',
  'commentRangeEnd',
  'permStart',
  'permEnd',
]);

function checkRanges(blocks: Element[]) {
  const bookmarks = new Set<string>();
  let fields = 0;
  for (const block of blocks) {
    for (const node of all(block, '*')) {
      if (unsupported.has(node.localName) || node.localName.endsWith('Change'))
        throw new Error('文档含批注、修订或脚注等跨段引用，请先在副本中核对。');
      if (node.localName === 'bookmarkStart') bookmarks.add(attr(node, 'id'));
      if (node.localName === 'bookmarkEnd' && !bookmarks.delete(attr(node, 'id')))
        throw new Error('分章边界有跨段引用，请核对书签。');
      if (node.localName === 'fldChar') {
        const type = attr(node, 'fldCharType');
        if (type === 'begin') fields++;
        if (type === 'end' && --fields < 0) throw new Error('跨段引用中的域不完整。');
      }
    }
  }
  if (fields || bookmarks.size) throw new Error('文档或章节含未配对的跨段引用，请核对书签和域。');
}

async function documentBlocks(doc: WordDocument) {
  const sections = documentSections(doc);
  const blocks = elements(doc.body).slice(0, -1);
  if (!blocks.length) throw new Error(`${doc.source.name} 没有可处理的段落或表格。`);
  if (
    blocks.some(
      (block) => block.namespaceURI !== W || !['p', 'tbl', 'sdt'].includes(block.localName),
    )
  )
    throw new Error('主文档含无法移动的跨段引用或特殊内容。');
  checkRanges(blocks);
  await checkNumbering(doc);
  return { sections, blocks };
}

function isolateBookmarks(base: WordDocument, doc: WordDocument, index: number) {
  const names = new Set(
    all(base.body, 'bookmarkStart').map((node) => attr(node, 'name').toLowerCase()),
  );
  let next =
    all(base.body, 'bookmarkStart').reduce(
      (largest, node) => Math.max(largest, Number(attr(node, 'id')) || 0),
      0,
    ) + 1;
  const ids = new Map<string, number>();
  const targets = new Map<string, string>();
  for (const start of all(doc.body, 'bookmarkStart')) {
    const id = attr(start, 'id');
    if (ids.has(id)) throw new Error('文档包含重复书签标识。');
    ids.set(id, next);
    setWordAttr(start, 'id', next++);
    const old = attr(start, 'name');
    if (!names.has(old.toLowerCase())) continue;
    const name = `_OH${index}_${next}`;
    targets.set(old, name);
    setWordAttr(start, 'name', name);
  }
  for (const end of all(doc.body, 'bookmarkEnd')) setWordAttr(end, 'id', ids.get(attr(end, 'id'))!);
  for (const link of all(doc.body, 'hyperlink')) {
    const target = targets.get(attr(link, 'anchor'));
    if (target) setWordAttr(link, 'anchor', target);
  }
  const rename = (code: string) =>
    code.replace(
      /\b(REF|PAGEREF|NOTEREF)(\s+"?)([\p{L}\d_]+)/giu,
      (_match, op, space, name) => `${op}${space}${targets.get(name) ?? name}`,
    );
  for (const code of all(doc.body, 'instrText')) code.textContent = rename(code.textContent ?? '');
  for (const field of all(doc.body, 'fldSimple'))
    setWordAttr(field, 'instr', rename(attr(field, 'instr')));
}

function isolateSections(parts: PackageParts, previous: Element[], next: Element[]) {
  const first = next[0]!;
  for (const part of ['header', 'footer'] as const) {
    const prior = new Set(
      previous.flatMap((section) =>
        children(section, `${part}Reference`).map((ref) => attr(ref, 'type')),
      ),
    );
    for (const ref of children(first, `${part}Reference`)) prior.delete(attr(ref, 'type'));
    if (prior.size) {
      const blank = parts.headerOrFooter(part);
      for (const variant of prior) addSectionReference(first, part, variant, blank);
    }
  }
  setWordAttr(sectionProperty(first, 'type'), 'val', 'nextPage');
  if (children(first, 'footerReference').length || children(first, 'headerReference').length) {
    const page = sectionProperty(first, 'pgNumType');
    if (!attr(page, 'start')) setWordAttr(page, 'start', 1);
  }
}

export async function mergeDocuments(base: WordDocument, rest: WordDocument[]) {
  await documentBlocks(base);
  const parts = await openParts(base.zip);
  // The even-page switch is document-wide. Give documents that shared their
  // headers an explicit even-page copy before enabling it for the whole merge.
  const separate = await Promise.all([base, ...rest].map((doc) => hasEvenHeaders(doc.zip)));
  if (separate.some(Boolean)) {
    for (const [i, doc] of [base, ...rest].entries()) {
      if (separate[i]) continue;
      for (const section of documentSections(doc)) {
        for (const type of ['header', 'footer'] as const) {
          const refs = children(section, `${type}Reference`);
          for (const ref of refs) if (attr(ref, 'type') === 'even') section.removeChild(ref);
          const standard = refs.find((item) => attr(item, 'type') === 'default');
          if (standard)
            addSectionReference(section, type, 'even', standard.getAttributeNS(R, 'id')!);
        }
      }
    }
    if (!separate[0]) await enableEvenHeaders(parts);
  }
  const defaultNumbering = paragraphStyle(base).numbered;
  const lines = [
    '按下列顺序分页合并，保留分节、页眉页脚、插图、样式和编号，主题沿用第一份。',
    base.source.name,
  ];
  const originalText = [...base.paragraphs.map(paragraphText)];
  for (const [index, doc] of rest.entries()) {
    const { blocks, sections } = await documentBlocks(doc);
    const previous = documentSections(base);
    const section = previous.at(-1)!;
    const distinct =
      previous.length > 1 ||
      sections.length > 1 ||
      serialize(section) !== serialize(sections[0]!) ||
      children(section, 'headerReference').length ||
      children(section, 'footerReference').length;
    isolateBookmarks(base, doc, index + 2);
    await importDocument(parts, doc, index + 2, base.body);
    const separator = word(base.xml, 'p');
    if (defaultNumbering) {
      const props = separator.appendChild(word(base.xml, 'pPr'));
      props.appendChild(word(base.xml, 'numPr')).appendChild(word(base.xml, 'numId', { val: 0 }));
    }
    base.body.removeChild(section);
    if (distinct) {
      isolateSections(parts, previous, sections);
      const last = elements(base.body).at(-1)!;
      if (last.localName === 'p' && !child(child(last, 'pPr'), 'sectPr')) {
        const props =
          child(last, 'pPr') ?? last.insertBefore(word(base.xml, 'pPr'), last.firstChild);
        props.appendChild(section);
      } else {
        ensure(separator, 'pPr').appendChild(section);
        base.body.appendChild(separator);
        originalText.push('');
      }
    } else {
      separator
        .appendChild(word(base.xml, 'r'))
        .appendChild(word(base.xml, 'br', { type: 'page' }));
      base.body.appendChild(separator);
      originalText.push('\n');
    }
    originalText.push(...doc.paragraphs.map(paragraphText));
    for (const block of blocks) base.body.appendChild(base.xml.importNode(block, true));
    base.body.appendChild(distinct ? base.xml.importNode(sections.at(-1)!, true) : section);
    lines.push(doc.source.name);
  }
  if (JSON.stringify(all(base.body, 'p').map(paragraphText)) !== JSON.stringify(originalText))
    throw new Error('合并后段落核对失败。');
  parts.save();
  return {
    lines,
    file: { name: `${safeName(base.source.name)}.合并.docx`, bytes: await saveDocument(base) },
  };
}

function inheritReferences(sections: Element[]) {
  const active = new Map<string, Element>();
  for (const section of sections) {
    for (const ref of elements(section).filter((node) =>
      ['headerReference', 'footerReference'].includes(node.localName),
    ))
      active.set(`${ref.localName}:${attr(ref, 'type')}`, ref);
    for (const ref of active.values()) {
      if (ref.parentNode !== section)
        addSectionReference(
          section,
          ref.localName === 'headerReference' ? 'header' : 'footer',
          attr(ref, 'type'),
          ref.getAttributeNS(R, 'id')!,
        );
    }
  }
}

export async function splitDocument(doc: WordDocument, level: number) {
  validateNumber(level, 1, 9, '标题级别');
  const { blocks, sections } = await documentBlocks(doc);
  inheritReferences(sections);
  const headings = new Map(
    analyze(doc)
      .filter((info) => info.level === level)
      .map((info) => [info.node, info.text]),
  );
  if (!headings.size) throw new Error(`没有识别到 ${level} 级标题，请核对标题级别。`);
  const groups: { title: string; items: Element[]; section: Element }[] = [];
  let running = 0;
  for (const block of blocks) {
    const title = headings.get(block);
    if (title || !groups.length)
      groups.push({ title: title ?? '前言', items: [], section: sections[running]! });
    const current = groups.at(-1)!;
    current.items.push(block);
    current.section = sections[running]!;
    if (child(child(block, 'pPr'), 'sectPr')) running++;
  }
  if (groups.length < 2) throw new Error('所选级别只有一章，无法拆分为多份文档。');
  if (groups.length > 40 || doc.source.bytes.length * groups.length > 40 * 1024 * 1024)
    throw new Error('拆分上限为 40 章，原件大小乘以章节数最多 40 MB，请选择更高的标题级别。');
  const outputs: WordFile[] = [];
  const lines = [
    `按 ${level} 级标题拆成 ${groups.length} 份，沿用各章的分节、页眉页脚、图片、编号及样式。`,
  ];
  for (const [index, group] of groups.entries()) {
    checkRanges(group.items);
    const xml = doc.xml.cloneNode(true) as Document;
    const body = child(xml.documentElement, 'body')!;
    while (body.firstChild) body.removeChild(body.firstChild);
    for (const node of group.items) body.appendChild(xml.importNode(node, true));
    const ending = child(child(elements(body).at(-1), 'pPr'), 'sectPr');
    if (ending) ending.parentNode!.removeChild(ending);
    body.appendChild(xml.importNode(group.section, true));
    const name = `${String(index + 1).padStart(2, '0')}-${safeName(group.title)}.docx`;
    const zip = await JSZip.loadAsync(doc.source.bytes, { createFolders: false });
    const chapter = { ...doc, xml, body, zip };
    await pruneChapterParts(chapter);
    outputs.push({ name, bytes: await saveDocument(chapter) });
    lines.push(`${name} · ${group.items.length} 个正文段落或表格`);
  }
  return { lines, outputs };
}
