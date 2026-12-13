import {
  all,
  attr,
  child,
  children,
  CT,
  elements,
  ensure,
  paragraph,
  parseXml,
  R,
  REL,
  relationsPath,
  requireText,
  setWordAttr,
  singleSection,
  typesPath,
  validateNumber,
  W,
  word,
  wordMime,
  writeXml,
  type WordDocument,
} from './package';

export interface PageOptions {
  header: string;
  footer: string;
  firstNumberedPage: number;
  firstNumber: number;
}

function insertPageBreakSection(doc: WordDocument, section: Element, page: number) {
  const breaks = all(doc.body, 'br').filter((node) => attr(node, 'type') === 'page');
  const marker = breaks[page - 2];
  const run = marker?.parentNode as Element | undefined;
  const p = run?.parentNode as Element | undefined;
  const nested = breaks.slice(0, page - 1).some((item) => {
    const run = item.parentElement ?? (item.parentNode as Element);
    const paragraph = run.parentNode as Element;
    return (
      run.localName !== 'r' || paragraph.localName !== 'p' || paragraph.parentNode !== doc.body
    );
  });
  if (
    !marker ||
    !p ||
    !run ||
    nested ||
    elements(run).at(-1) !== marker ||
    elements(p).at(-1) !== run ||
    all(doc.body, 'pageBreakBefore').length ||
    all(p, 'sectPrChange').length ||
    all(p, 'pPrChange').length ||
    all(p, 'rPrChange').length
  )
    throw new Error(
      `从第 ${page} 页编号需要前 ${page - 1} 个手动分页符，目标分页符需位于普通段落末尾。请先检查分页位置。`,
    );
  const type = ensure(section, 'type', [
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
  ]);
  setWordAttr(type, 'val', 'nextPage');
  const leading = section.cloneNode(true) as Element;
  const pPr = child(p, 'pPr') ?? p.insertBefore(word(doc.xml, 'pPr'), p.firstChild);
  run.removeChild(marker);
  pPr.appendChild(leading);
}

export async function setPageNumbers(doc: WordDocument, options: PageOptions) {
  const { header, footer, firstNumber, firstNumberedPage } = options;
  validateNumber(firstNumberedPage, 1, 9999, '开始页');
  validateNumber(firstNumber, 1, 9999, '起始编号');
  requireText(header, 160, '页眉', true);
  requireText(footer, 160, '页脚', true);
  const section = singleSection(doc);
  if (
    children(section, 'footerReference').length ||
    (header && children(section, 'headerReference').length)
  )
    throw new Error('选定的页眉或页脚已有内容，请在 Word 中核对后使用没有这些内容的副本。');
  const titleSetting = child(section, 'titlePg');
  const titleEnabled = titleSetting && !['0', 'false', 'off'].includes(attr(titleSetting));
  if (titleEnabled && firstNumberedPage !== 2)
    throw new Error('已有“首页不同”设置，请选择从第 2 页编号，或先在副本中取消该设置。');
  if (firstNumberedPage === 2 && !titleEnabled && children(section, 'headerReference').length)
    throw new Error('隐藏首页页码会同时改变现有首页页眉，请先在 Word 中设置“首页不同”并核对页眉。');
  const settings = doc.zip.file('word/settings.xml');
  if (
    settings &&
    all(parseXml(await settings.async('string')), 'evenAndOddHeaders').some(
      (node) => !['0', 'false', 'off'].includes(attr(node)),
    )
  )
    throw new Error('已有奇偶页设置，请先在副本中改用统一的页眉页脚。');
  if (firstNumberedPage > 2) insertPageBreakSection(doc, section, firstNumberedPage);
  if (firstNumberedPage === 2)
    setWordAttr(
      ensure(section, 'titlePg', [
        'textDirection',
        'bidi',
        'rtlGutter',
        'docGrid',
        'printerSettings',
      ]),
      'val',
      1,
    );
  const numbering = ensure(section, 'pgNumType', [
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
  ]);
  setWordAttr(numbering, 'start', firstNumber - (firstNumberedPage === 2 ? 1 : 0));
  setWordAttr(numbering, 'fmt', 'decimal');
  numbering.removeAttributeNS(W, 'chapStyle');
  numbering.removeAttributeNS(W, 'chapSep');
  const relFile = doc.zip.file(relationsPath);
  const rels = parseXml(
    relFile ? await relFile.async('string') : `<Relationships xmlns="${REL}"/>`,
  );
  if (
    rels.documentElement.namespaceURI !== REL ||
    rels.documentElement.localName !== 'Relationships'
  )
    throw new Error('文档关系表无法读取。');
  const types = parseXml(await doc.zip.file(typesPath)!.async('string'));
  for (const part of header ? ['footer', 'header'] : ['footer']) {
    const path = `${part}OfficeHelper.xml`;
    const id = `rIdOfficeHelper${part}`;
    if (
      doc.zip.file(`word/${path}`) ||
      elements(rels.documentElement).some((el) => el.getAttribute('Id') === id) ||
      elements(types.documentElement).some((el) => el.getAttribute('PartName') === `/word/${path}`)
    )
      throw new Error('文档已含同名页眉页脚部件，请检查已有内容。');
    const rel = rels.createElementNS(REL, 'Relationship');
    rel.setAttribute('Id', id);
    rel.setAttribute('Type', `${R}/${part}`);
    rel.setAttribute('Target', path);
    rels.documentElement.appendChild(rel);
    const type = types.createElementNS(CT, 'Override');
    type.setAttribute('PartName', `/word/${path}`);
    type.setAttribute('ContentType', `${wordMime}.${part}+xml`);
    types.documentElement.appendChild(type);
    const reference = word(doc.xml, `${part}Reference`, { type: 'default' });
    reference.setAttributeNS(R, 'r:id', id);
    section.insertBefore(reference, section.firstChild);
    const xml = parseXml(`<w:${part === 'header' ? 'hdr' : 'ftr'} xmlns:w="${W}"/>`);
    const p = paragraph(xml, part === 'header' ? header : footer ? `${footer}  ` : '', 'center');
    if (part === 'footer') {
      const field = p.appendChild(word(xml, 'fldSimple', { instr: ' PAGE ', dirty: 'true' }));
      field.appendChild(word(xml, 'r')).appendChild(word(xml, 't')).textContent =
        String(firstNumber);
    }
    xml.documentElement.appendChild(p);
    writeXml(doc.zip, `word/${path}`, xml);
  }
  writeXml(doc.zip, typesPath, types);
  writeXml(doc.zip, relationsPath, rels);
  return [
    `从第 ${firstNumberedPage} 页开始显示页码，首个编号为 ${firstNumber}。${firstNumberedPage > 2 ? '按手动分页符计页，自动换页可能改变实际位置。' : ''}请在 Word 中核对分页。`,
    `编号区域的页眉 ${header || '沿用原设置'}，页脚 ${footer || '仅页码'}，页码居中。`,
  ];
}
