import JSZip from 'jszip';
import { analyze } from './analysis';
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
  singleSection,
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

// Do not move content with document-local references into another package.
// Restrict splitting too: a field, bookmark or comment can cross a chapter boundary.
const dependent = new Set([
  'hyperlink',
  'drawing',
  'pict',
  'object',
  'altChunk',
  'sdt',
  'ins',
  'del',
  'moveFrom',
  'moveTo',
  'fldChar',
  'fldSimple',
  'instrText',
  'customXml',
  'bookmarkStart',
  'bookmarkEnd',
  'footnoteReference',
  'endnoteReference',
  'commentReference',
  'commentRangeStart',
  'commentRangeEnd',
  'headerReference',
  'footerReference',
  'permStart',
  'permEnd',
]);

function standaloneBlocks(doc: WordDocument, target = doc) {
  const section = singleSection(doc);
  const blocks = elements(doc.body).filter((item) => item !== section);
  const complex = all(doc.body, '*', '*').some(
    (node) =>
      node.namespaceURI !== W ||
      dependent.has(node.localName) ||
      (node.localName === 'numPr' && !attr(child(node, 'numId'))) ||
      node.localName.endsWith('Change') ||
      Array.from(node.attributes).some((attribute) => attribute.namespaceURI === R),
  );
  const numbered = doc.paragraphs.some((p) => {
    const props = child(p, 'pPr');
    return (
      paragraphStyle(doc, props).numbered ||
      (doc !== target && paragraphStyle(target, props).numbered)
    );
  });
  if (complex || numbered || blocks.some((block) => !['p', 'tbl'].includes(block.localName)))
    throw new Error(
      `${doc.source.name} 含跨段引用、编号列表、图片、页眉页脚或其他复杂对象。合并和拆分支持单节普通段落与表格。`,
    );
  if (!blocks.length) throw new Error(`${doc.source.name} 没有可处理的段落或表格。`);
  return { section, blocks };
}

export async function mergeDocuments(base: WordDocument, rest: WordDocument[]) {
  const { section } = standaloneBlocks(base);
  const defaultNumbering = paragraphStyle(base).numbered;
  const lines = [`按下列顺序分页合并，统一采用首份文档的页面、样式定义和主题。`, base.source.name];
  const originalText = [...base.paragraphs.map(paragraphText)];
  for (const doc of rest) {
    const { blocks } = standaloneBlocks(doc, base);
    if (
      ['pStyle', 'rStyle', 'tblStyle'].some((name) =>
        all(doc.body, name).some((node) => !base.styles.has(attr(node))),
      )
    )
      throw new Error(`${doc.source.name} 使用了首份文档没有的样式，请先统一样式再合并。`);
    const separator = word(base.xml, 'p');
    if (defaultNumbering) {
      const props = separator.appendChild(word(base.xml, 'pPr'));
      props.appendChild(word(base.xml, 'numPr')).appendChild(word(base.xml, 'numId', { val: 0 }));
    }
    separator.appendChild(word(base.xml, 'r')).appendChild(word(base.xml, 'br', { type: 'page' }));
    base.body.insertBefore(separator, section);
    originalText.push('\n', ...doc.paragraphs.map(paragraphText));
    for (const p of doc.paragraphs) {
      // These optional IDs are unique only within their source document.
      for (const name of ['paraId', 'textId'])
        p.removeAttributeNS('http://schemas.microsoft.com/office/word/2010/wordml', name);
    }
    for (const block of blocks) base.body.insertBefore(base.xml.importNode(block, true), section);
    lines.push(doc.source.name);
  }
  if (JSON.stringify(all(base.body, 'p').map(paragraphText)) !== JSON.stringify(originalText))
    throw new Error('合并后段落核对失败。');
  return {
    lines,
    file: { name: `${safeName(base.source.name)}.合并.docx`, bytes: await saveDocument(base) },
  };
}

export async function splitDocument(doc: WordDocument, level: number) {
  validateNumber(level, 1, 9, '标题级别');
  const { blocks, section } = standaloneBlocks(doc);
  if (
    Object.keys(doc.zip.files).some((name) =>
      /^word\/(?:media\/|embeddings\/|comments|header|footer)/iu.test(name),
    )
  )
    throw new Error('该文档包含媒体、批注或页眉页脚部件，请先使用普通正文副本。');
  const headings = new Map(
    analyze(doc)
      .filter((info) => info.level === level)
      .map((info) => [info.node, info.text]),
  );
  if (!headings.size) throw new Error(`没有识别到 ${level} 级标题，请核对标题级别。`);
  const groups: { title: string; items: Element[] }[] = [];
  for (const block of blocks) {
    const title = headings.get(block);
    if (title || !groups.length) groups.push({ title: title ?? '前言', items: [] });
    groups.at(-1)!.items.push(block);
  }
  if (groups.length < 2) throw new Error('所选级别只有一章，无法拆分为多份文档。');
  if (groups.length > 40 || doc.source.bytes.length * groups.length > 40 * 1024 * 1024)
    throw new Error('拆分上限为 40 章，原件大小乘以章节数最多 40 MB，请选择更高的标题级别。');
  const outputs: WordFile[] = [];
  const lines = [
    `按 ${level} 级标题拆成 ${groups.length} 份，章节沿用源文件的页面设置、样式和文档属性。`,
  ];
  for (const block of blocks) doc.body.removeChild(block);
  for (const [index, group] of groups.entries()) {
    for (const node of group.items) doc.body.insertBefore(node, section);
    const name = `${String(index + 1).padStart(2, '0')}-${safeName(group.title)}.docx`;
    outputs.push({ name, bytes: await saveDocument(doc) });
    lines.push(`${name} · ${group.items.length} 个正文段落或表格`);
    for (const node of group.items) doc.body.removeChild(node);
  }
  return { lines, outputs };
}
