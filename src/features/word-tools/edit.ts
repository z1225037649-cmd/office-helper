import {
  applyDocxTemplate,
  prepareDocxTemplate,
  type DocxTemplateBinding,
} from '../document-template/docx';
import { genericReportRequestProfile } from '../document-template/generic-profile';
import { analyze, roleLabel } from './analysis';
import {
  all,
  child,
  children,
  elements,
  ensure,
  paragraph,
  paragraphText,
  putText,
  requireText,
  setWordAttr,
  validateNumber,
  W,
  word,
  type WordDocument,
} from './package';
import { normalizePunctuationAndWhitespace } from './text-cleaning';

export async function formatDocument(doc: WordDocument) {
  const roles = new Set(genericReportRequestProfile.specification.rules.map((rule) => rule.role));
  const structure = analyze(doc);
  const lines: string[] = [];
  const bindings: DocxTemplateBinding[] = [
    ...doc.inspection.paragraphs,
    ...doc.inspection.sections,
  ].map((location) => {
    const { kind, index, sha256 } = location;
    const info = structure[index];
    const role =
      kind === 'paragraph' && info && location.writable && roles.has(info.role)
        ? info.role
        : 'preserve';
    if (kind === 'paragraph' && info)
      lines.push(
        `第 ${index + 1} 段 · ${role === 'preserve' ? '保留' : roleLabel(info)} · ${info.text.slice(0, 70)}`,
      );
    return { kind, index, role, expectedSha256: sha256 };
  });
  const plan = await prepareDocxTemplate(doc.source.bytes, genericReportRequestProfile, bindings);
  const changed = bindings.filter((binding) => binding.role !== 'preserve').length;
  const result = await applyDocxTemplate(doc.source.bytes, plan);
  return {
    bytes: result.bytes,
    lines: [`按通用报告格式处理 ${changed} 段，保留 ${structure.length - changed} 段。`, ...lines],
  };
}

export function replaceText(doc: WordDocument, find: string, replacement: string) {
  requireText(find, 200, '查找内容');
  requireText(replacement, 1000, '替换内容', true);
  if (find === replacement || /[\r\n\t]/u.test(find + replacement))
    throw new Error('请填写不同的单行文字。');
  let changes = 0;
  let skipped = 0;
  const lines: string[] = [];
  for (const [index, p] of doc.paragraphs.entries()) {
    const location = doc.inspection.paragraphs[index]!;
    if (!location.text.includes(find)) continue;
    const textNodes = all(p, 't');
    // An ordinary paragraph may split a word over multiple runs. Retain each run's
    // untouched characters and give the new text the first matched run's style.
    if (
      !location.writable ||
      [
        'br',
        'tab',
        'cr',
        'bookmarkStart',
        'bookmarkEnd',
        'commentRangeStart',
        'commentRangeEnd',
      ].some((name) => all(p, name).length)
    ) {
      skipped++;
      lines.push(`第 ${index + 1} 段含复杂结构，保留原文。`);
      continue;
    }
    const parts = textNodes.map((node) => node.textContent ?? '');
    const original = parts.join('');
    const hits: number[] = [];
    for (
      let pos = original.indexOf(find);
      pos >= 0;
      pos = original.indexOf(find, pos + find.length)
    )
      hits.push(pos);
    changes += hits.length;
    if (changes * Math.max(0, replacement.length - find.length) > 250_000)
      throw new Error('替换后正文过长，请缩小范围。');
    let offset = 0;
    let current = 0;
    for (const [i, part] of parts.entries()) {
      const end = offset + part.length;
      let cursor = offset;
      const output: string[] = [];
      while (current < hits.length && hits[current]! < end) {
        const start = hits[current]!;
        if (start >= offset) output.push(original.slice(cursor, start), replacement);
        cursor = Math.min(end, start + find.length);
        if (cursor < start + find.length) break;
        current++;
      }
      output.push(original.slice(cursor, end));
      const updated = output.join('');
      if (updated !== part) putText(textNodes[i]!, updated);
      offset = end;
    }
    const after = textNodes.map((node) => node.textContent ?? '').join('');
    if (after !== original.replaceAll(find, () => replacement))
      throw new Error('替换后文字核对失败。');
    lines.push(`第 ${index + 1} 段 · ${hits.length} 处\n原文 ${original}\n新文 ${after}`);
  }
  return {
    changed: changes > 0,
    lines: [`替换 ${changes} 处，跳过 ${skipped} 个复杂段落。`, ...lines],
  };
}

/** Change text nodes only; retain runs, formatting and all other XML. */
export function cleanPunctuationAndWhitespace(doc: WordDocument) {
  let changedParagraphs = 0;
  let removedEmpty = 0;
  let skipped = 0;
  const lines: string[] = [];
  let previousEmpty: Element | undefined;
  for (const [index, p] of doc.paragraphs.entries()) {
    const original = paragraphText(p);
    const safeEmpty =
      !original.trim() &&
      p.parentNode === doc.body &&
      !all(p, 'rPrChange').length &&
      elements(p).every(
        (node) =>
          node.namespaceURI === W &&
          (node.localName === 'r'
            ? elements(node).every(
                (part) => part.namespaceURI === W && ['rPr', 't'].includes(part.localName),
              )
            : node.localName === 'pPr' &&
              elements(node).every(
                (part) =>
                  part.namespaceURI === W &&
                  ['rPr', 'spacing', 'ind', 'jc'].includes(part.localName),
              )),
      );
    if (safeEmpty) {
      let previous = p.previousSibling;
      while (previous && previous.nodeType !== 1) previous = previous.previousSibling;
      if (previousEmpty && previous === previousEmpty) {
        p.parentNode!.removeChild(p);
        removedEmpty++;
        lines.push('第 ' + (index + 1) + ' 段 · 移除连续的空白段落。');
      } else previousEmpty = p;
      continue;
    }
    previousEmpty = undefined;
    const protectedNames = [
      'br',
      'tab',
      'cr',
      'bookmarkStart',
      'bookmarkEnd',
      'commentRangeStart',
      'commentRangeEnd',
      'commentReference',
      'ins',
      'del',
      'moveFrom',
      'moveTo',
      'moveFromRangeStart',
      'moveFromRangeEnd',
      'moveToRangeStart',
      'moveToRangeEnd',
      'pPrChange',
      'rPrChange',
      'fldChar',
      'fldSimple',
      'instrText',
    ];
    const cleaned = normalizePunctuationAndWhitespace(original);
    if (cleaned.text === original) continue;
    if (
      !doc.inspection.paragraphs[index]!.writable ||
      protectedNames.some((name) => all(p, name).length)
    ) {
      skipped++;
      lines.push('第 ' + (index + 1) + ' 段含复杂结构或修订，保留原文。');
      continue;
    }
    const textNodes = all(p, 't');
    if (textNodes.map((node) => node.textContent ?? '').join('') !== original) {
      skipped++;
      lines.push('第 ' + (index + 1) + ' 段文字节点无法可靠对应，保留原文。');
      continue;
    }
    let offset = 0;
    for (const node of textNodes) {
      const length = node.textContent?.length ?? 0;
      const text = cleaned.chunks.slice(offset, offset + length).join('');
      if (text !== node.textContent) putText(node, text);
      offset += length;
    }
    if (paragraphText(p) !== cleaned.text) throw new Error('清洗后正文核对失败，未生成副本。');
    changedParagraphs++;
    lines.push('第 ' + (index + 1) + ' 段\n原文 ' + original + '\n新文 ' + cleaned.text);
  }
  return {
    changed: changedParagraphs + removedEmpty > 0,
    lines: [
      '清洗 ' +
        changedParagraphs +
        ' 段，移除 ' +
        removedEmpty +
        ' 个连续空白段，保留 ' +
        skipped +
        ' 个复杂段落。',
      ...lines,
    ],
  };
}

export interface LayoutOptions {
  imageWidthMm?: number;
  centerImages: boolean;
  caption: string;
  tableWidthPercent?: number;
  tableAlign: 'left' | 'center' | 'right';
  repeatHeaderRow?: boolean;
  preventRowSplit?: boolean;
}

const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';

function resizePicture(image: Element, widthMm: number) {
  const extent = child(image, 'extent', WP);
  const transform = child(child(all(image, 'pic', PIC)[0], 'spPr', PIC), 'xfrm', A);
  const size = child(transform, 'ext', A);
  const originalWidth = Number(extent?.getAttribute('cx'));
  const originalHeight = Number(extent?.getAttribute('cy'));
  if (!extent || !(originalWidth > 0 && originalHeight > 0)) return false;
  const width = widthMm * 36000;
  const height = Math.round((width * originalHeight) / originalWidth);
  if (!Number.isSafeInteger(height) || height <= 0 || height > 20_000_000)
    throw new Error('图片比例异常，请减小宽度。');
  for (const box of [extent, size]) {
    if (!box) continue;
    box.setAttribute('cx', String(width));
    box.setAttribute('cy', String(height));
  }
  // A relative width/height takes precedence over the absolute extent in Word.
  for (const relative of elements(image).filter((node) =>
    ['sizeRelH', 'sizeRelV'].includes(node.localName),
  ))
    image.removeChild(relative);
  return true;
}

function centerPicture(image: Element, p: Element) {
  const xml = p.ownerDocument;
  if (image.localName === 'anchor') {
    const horizontal =
      child(image, 'positionH', WP) ??
      image.insertBefore(
        xml.createElementNS(WP, 'wp:positionH'),
        child(image, 'positionV', WP) ?? child(image, 'extent', WP) ?? null,
      );
    image.setAttribute('simplePos', '0');
    horizontal.setAttribute('relativeFrom', 'column');
    horizontal.textContent = '';
    horizontal.appendChild(xml.createElementNS(WP, 'wp:align')).textContent = 'center';
    return;
  }
  const props = child(p, 'pPr') ?? p.insertBefore(word(xml, 'pPr'), p.firstChild);
  const align = ensure(props, 'jc', [
    'textDirection',
    'textAlignment',
    'outlineLvl',
    'rPr',
    'sectPr',
  ]);
  setWordAttr(align, 'val', 'center');
}

function addCaptions(p: Element, labels: string[]) {
  const parent = p.parentNode!;
  let after = p;
  for (const label of labels) {
    let next = after.nextSibling;
    while (next && next.nodeType !== 1) next = next.nextSibling;
    const following = next as Element | null;
    if (following?.localName === 'p' && following.textContent === label) after = following;
    else
      after = parent.insertBefore(paragraph(p.ownerDocument, label, 'center'), after.nextSibling);
  }
  // A paragraph's section boundary must follow its last caption.
  const section = child(child(p, 'pPr'), 'sectPr');
  if (section && after !== p) {
    const props =
      child(after, 'pPr') ?? after.insertBefore(word(p.ownerDocument, 'pPr'), after.firstChild);
    if (!child(props, 'sectPr')) props.appendChild(section);
  }
}

export function layoutObjects(doc: WordDocument, options: LayoutOptions) {
  const {
    imageWidthMm,
    centerImages,
    caption,
    tableWidthPercent,
    tableAlign,
    repeatHeaderRow,
    preventRowSplit,
  } = options;
  if (imageWidthMm !== undefined) validateNumber(imageWidthMm, 1, 400, '图片宽度（毫米）');
  if (tableWidthPercent !== undefined) validateNumber(tableWidthPercent, 1, 100, '表格宽度（%）');
  if (!['left', 'center', 'right'].includes(tableAlign)) throw new Error('请选择表格对齐方式。');
  requireText(caption, 30, '题注前缀', true);
  let pictures = 0;
  let tables = 0;
  const lines: string[] = [];
  if (imageWidthMm !== undefined || centerImages || caption) {
    for (const [index, p] of doc.paragraphs.entries()) {
      if (all(p, 'pPrChange').length || all(p, 'rPrChange').length) continue;
      const labels: string[] = [];
      for (const drawing of all(p, 'drawing')) {
        // A text box may contain additional paragraphs and drawings of its own.
        let owner = drawing.parentNode as Element;
        while (owner && owner !== p && !['p', 'del', 'moveFrom'].includes(owner.localName))
          owner = owner.parentNode as Element;
        if (owner !== p) continue;
        const image = child(drawing, 'inline', WP) ?? child(drawing, 'anchor', WP);
        if (!image || all(image, 'pic', PIC).length !== 1) continue;
        if (imageWidthMm !== undefined && !resizePicture(image, imageWidthMm)) continue;
        if (centerImages) centerPicture(image, p);
        pictures++;
        const label = caption ? `${caption} ${pictures}` : '';
        if (label) labels.push(label);
        const kind = image.localName === 'anchor' ? '浮动图片' : '嵌入图片';
        lines.push(
          `第 ${index + 1} 段 · ${kind}${imageWidthMm ? `等比缩放至 ${imageWidthMm} 毫米宽` : ''}${centerImages ? ' 居中' : ''} ${label}`,
        );
      }
      if (labels.length) addCaptions(p, labels);
    }
    const skipped = all(doc.body, 'drawing').length - pictures;
    if (skipped) lines.push(`保留 ${skipped} 个带修订或无法识别的绘图对象。`);
  }
  if (tableWidthPercent !== undefined || repeatHeaderRow || preventRowSplit) {
    let repeated = 0;
    let unsplit = 0;
    let skippedRows = 0;
    for (const table of all(doc.body, 'tbl')) {
      const props =
        child(table, 'tblPr') ?? table.insertBefore(word(doc.xml, 'tblPr'), table.firstChild);
      if (child(props, 'tblPrChange')) continue;
      if (tableWidthPercent !== undefined) {
        const floating = child(props, 'tblpPr');
        if (floating) {
          floating.removeAttributeNS(W, 'tblpX');
          setWordAttr(floating, 'tblpXSpec', tableAlign);
        }
        const later = [
          'tblCellSpacing',
          'tblInd',
          'tblBorders',
          'shd',
          'tblLayout',
          'tblCellMar',
          'tblLook',
          'tblCaption',
          'tblDescription',
        ];
        const width = ensure(props, 'tblW', ['jc', ...later]);
        setWordAttr(width, 'w', tableWidthPercent * 50);
        setWordAttr(width, 'type', 'pct');
        setWordAttr(ensure(props, 'jc', later), 'val', tableAlign);
      }
      for (const [index, row] of children(table, 'tr').entries()) {
        if (!(preventRowSplit || (repeatHeaderRow && index === 0))) continue;
        if (all(row, 'trPrChange').length) {
          skippedRows++;
          continue;
        }
        const trPr = child(row, 'trPr') ?? row.insertBefore(word(doc.xml, 'trPr'), row.firstChild);
        if (repeatHeaderRow && index === 0) {
          setWordAttr(
            ensure(trPr, 'tblHeader', [
              'tblCellSpacing',
              'jc',
              'hidden',
              'ins',
              'del',
              'trPrChange',
            ]),
            'val',
            '1',
          );
          repeated++;
        }
        if (preventRowSplit) {
          setWordAttr(
            ensure(trPr, 'cantSplit', [
              'trHeight',
              'tblHeader',
              'tblCellSpacing',
              'jc',
              'hidden',
              'ins',
              'del',
              'trPrChange',
            ]),
            'val',
            '1',
          );
          unsplit++;
        }
      }
      tables++;
    }
    if (repeatHeaderRow || preventRowSplit)
      lines.push(
        '跨页重复表头 ' +
          repeated +
          ' 行，禁止行跨页 ' +
          unsplit +
          ' 行，保留 ' +
          skippedRows +
          ' 个含行属性修订的行。',
      );
    if (tableWidthPercent !== undefined)
      lines.push(
        `设置 ${tables} 张表格，首选宽度 ${tableWidthPercent}%，${{ left: '左对齐', center: '居中', right: '右对齐' }[tableAlign]}。保留合并单元格和带属性修订的表格。`,
      );
  }
  if (!pictures && !tables) throw new Error('没有适用的图片或表格，请核对文档和所选设置。');
  return lines;
}
