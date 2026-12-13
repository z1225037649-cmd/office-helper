import {
  all,
  attr,
  child,
  children,
  documentSections,
  elements,
  ensure,
  paragraph,
  requireText,
  setWordAttr,
  validateNumber,
  W,
  word,
  type WordDocument,
} from './package';
import { addSectionReference, openParts, hasEvenHeaders, sectionProperty } from './parts';

export interface PageOptions {
  header: string;
  footer: string;
  firstNumberedPage: number;
  firstNumber: number;
  replaceExisting?: boolean;
  useWord?: boolean;
}

function enabled(node?: Element) {
  return !!node && !['0', 'false', 'off'].includes(attr(node));
}

interface Boundary {
  section: number;
  marker?: Element;
  paragraph?: Element;
}

// Word often emits lastRenderedPageBreak immediately after a manual or section
// break. Count the physical boundary only once, even when it spans two runs.
function pageBoundaries(doc: WordDocument, sections: Element[]) {
  const boundaries: Boundary[] = [];
  let section = 0;
  let previousExplicit = false;
  for (const [index, block] of elements(doc.body).entries()) {
    if (block.localName === 'sectPr') continue;
    const props = child(block, 'pPr');
    const before = child(props, 'pageBreakBefore');
    if (enabled(before) && index > 0 && !previousExplicit) {
      boundaries.push({ section, marker: before, paragraph: block });
      previousExplicit = true;
    }
    for (const node of all(block, '*')) {
      if (node.localName === 'lastRenderedPageBreak') {
        if (!previousExplicit) boundaries.push({ section, marker: node, paragraph: block });
        previousExplicit = false;
      } else if (node.localName === 'br' && attr(node, 'type') === 'page') {
        boundaries.push({ section, marker: node, paragraph: block });
        previousExplicit = true;
      } else if (['t', 'tab', 'drawing', 'pict'].includes(node.localName)) previousExplicit = false;
    }
    if (child(props, 'sectPr')) {
      const next = sections[++section];
      const type = attr(child(next, 'type'));
      if (type === 'continuous' || type === 'nextColumn') continue;
      if (type === 'oddPage' || type === 'evenPage') {
        const nextPage = boundaries.length + 2;
        if (nextPage % 2 !== (type === 'oddPage' ? 1 : 0))
          boundaries.push({ section, paragraph: block });
      }
      boundaries.push({ section });
      previousExplicit = true;
    }
  }
  return boundaries;
}

function splitAtBreak(doc: WordDocument, target: Boundary, current: Element) {
  const { paragraph: p, marker } = target;
  const unsupported = '此页位于表格、特殊分节或复杂段落中，请选用本机 Word 实际分页。';
  if (
    !p ||
    p.localName !== 'p' ||
    !marker ||
    all(p, 'pPrChange').length ||
    all(p, 'rPrChange').length
  )
    throw new Error(unsupported);
  const xml = doc.xml;
  const leading = current.cloneNode(true) as Element;
  let last: Element | undefined;
  if (marker.localName === 'pageBreakBefore') {
    setWordAttr(marker, 'val', 0);
  } else {
    const run = marker.parentNode as Element;
    if (run.localName !== 'r' || run.parentNode !== p || all(p, 'fldChar').length)
      throw new Error(unsupported);
    const precedingRun = run.cloneNode(false) as Element;
    const rPr = child(run, 'rPr');
    if (rPr) precedingRun.appendChild(rPr.cloneNode(true));
    for (const item of elements(run)) {
      if (item === marker) break;
      if (item !== rPr) precedingRun.appendChild(item);
    }
    run.removeChild(marker);
    if (elements(precedingRun).some((node) => node.localName !== 'rPr'))
      p.insertBefore(precedingRun, run);
    const prefix = word(xml, 'p');
    const props = child(p, 'pPr');
    if (props) {
      const copy = props.cloneNode(true) as Element;
      const ending = child(copy, 'sectPr');
      if (ending) copy.removeChild(ending);
      prefix.appendChild(copy);
    }
    for (const item of elements(p)) {
      if (item === run) break;
      if (item !== props) prefix.appendChild(item);
    }
    if (!elements(run).some((node) => node.localName !== 'rPr')) p.removeChild(run);
    if (elements(prefix).some((node) => node.localName !== 'pPr')) {
      doc.body.insertBefore(prefix, p);
      last = prefix;
      if (!elements(p).some((node) => node.localName !== 'pPr') && !child(props, 'sectPr'))
        doc.body.removeChild(p);
      else {
        const trailing = props ?? p.insertBefore(word(xml, 'pPr'), p.firstChild);
        const numbering = ensure(trailing, 'numPr', [
          'pBdr',
          'tabs',
          'spacing',
          'ind',
          'jc',
          'outlineLvl',
          'rPr',
          'sectPr',
        ]);
        setWordAttr(ensure(numbering, 'numId'), 'val', 0);
        const pageBefore = child(trailing, 'pageBreakBefore');
        if (pageBefore) setWordAttr(pageBefore, 'val', 0);
      }
    }
  }
  if (!last) {
    const blocks = elements(doc.body);
    const previous = blocks[blocks.indexOf(p) - 1];
    if (previous?.localName === 'p' && !child(child(previous, 'pPr'), 'sectPr')) last = previous;
    else last = doc.body.insertBefore(word(xml, 'p'), p);
  }
  const props = child(last, 'pPr') ?? last.insertBefore(word(xml, 'pPr'), last.firstChild);
  props.appendChild(leading);
  setWordAttr(sectionProperty(current, 'type'), 'val', 'nextPage');
}

export function validatePages(doc: WordDocument, options: PageOptions) {
  const { header, footer, firstNumber, firstNumberedPage } = options;
  validateNumber(firstNumberedPage, 1, 9999, '开始页');
  validateNumber(firstNumber, 1, 9999, '起始编号');
  requireText(header, 160, '页眉', true);
  requireText(footer, 160, '页脚', true);
  if (
    !options.replaceExisting &&
    (all(doc.body, 'footerReference').length || (header && all(doc.body, 'headerReference').length))
  )
    throw new Error('选定的页眉或页脚已有内容，请勾选允许替换后再预览。');
}

export async function setPageNumbers(doc: WordDocument, options: PageOptions) {
  validatePages(doc, options);
  const { header, footer, firstNumber, firstNumberedPage } = options;
  const sections = documentSections(doc);
  const hiddenFirst = firstNumberedPage === 2 && sections.length === 1;
  let startSection = 0;
  if (firstNumberedPage > 1 && !hiddenFirst) {
    const boundary = pageBoundaries(doc, sections)[firstNumberedPage - 2];
    if (!boundary)
      throw new Error(
        `找不到第 ${firstNumberedPage} 页的分节、手动分页或上次排版标记，请用本机 Word 实际分页。`,
      );
    startSection = boundary.section;
    if (boundary.paragraph) {
      splitAtBreak(doc, boundary, sections[startSection]!);
      sections.splice(startSection, 0, documentSections(doc)[startSection]!);
      startSection++;
    }
  }
  const evenOdd = await hasEvenHeaders(doc.zip);
  const parts = await openParts(doc.zip);
  const footerText = paragraph(doc.xml, footer ? `${footer}  ` : '', 'center');
  const field = footerText.appendChild(
    word(doc.xml, 'fldSimple', { instr: ' PAGE ', dirty: 'true' }),
  );
  field.appendChild(word(doc.xml, 'r')).appendChild(word(doc.xml, 't')).textContent =
    String(firstNumber);
  const footerId = parts.headerOrFooter('footer', footerText);
  const headerId = header && parts.headerOrFooter('header', paragraph(doc.xml, header, 'center'));
  for (const [index, section] of sections.entries()) {
    for (const ref of children(section, 'footerReference')) section.removeChild(ref);
    if (index < startSection) continue;
    if (headerId) for (const ref of children(section, 'headerReference')) section.removeChild(ref);
    if (hiddenFirst) {
      if (!headerId && !enabled(child(section, 'titlePg'))) {
        const original = children(section, 'headerReference').find(
          (ref) => attr(ref, 'type') === 'default',
        );
        if (
          original &&
          !children(section, 'headerReference').some((ref) => attr(ref, 'type') === 'first')
        ) {
          const copy = original.cloneNode(true) as Element;
          setWordAttr(copy, 'type', 'first');
          section.insertBefore(copy, original);
        }
      }
      setWordAttr(sectionProperty(section, 'titlePg'), 'val', 1);
    }
    const variants = ['default'];
    if (evenOdd) variants.push('even');
    if (enabled(child(section, 'titlePg')) && !hiddenFirst) variants.push('first');
    for (const variant of variants) {
      if (headerId) addSectionReference(section, 'header', variant, headerId);
      addSectionReference(section, 'footer', variant, footerId);
    }
    const numbering = sectionProperty(section, 'pgNumType');
    if (index === startSection)
      setWordAttr(numbering, 'start', firstNumber - (hiddenFirst ? 1 : 0));
    else numbering.removeAttributeNS(W, 'start');
    setWordAttr(numbering, 'fmt', 'decimal');
    numbering.removeAttributeNS(W, 'chapStyle');
    numbering.removeAttributeNS(W, 'chapSep');
  }
  parts.save();
  return [
    `从第 ${firstNumberedPage} 页开始显示页码，首个编号为 ${firstNumber}，连续编号 ${sections.length - startSection} 节。${startSection ? '按分节、手动分页和文件保存时的排版标记定位，请核对实际分页。' : ''}`,
    `编号区域的页眉 ${header || '沿用原设置'}，页脚 ${footer || '仅页码'}，页码居中。`,
  ];
}
