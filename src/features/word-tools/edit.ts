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
  putText,
  requireText,
  setWordAttr,
  validateNumber,
  word,
  type WordDocument,
} from './package';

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

export interface LayoutOptions {
  imageWidthMm?: number;
  centerImages: boolean;
  caption: string;
  tableWidthPercent?: number;
  tableAlign: 'left' | 'center' | 'right';
}

const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';

export function layoutObjects(doc: WordDocument, options: LayoutOptions) {
  const { imageWidthMm, centerImages, caption, tableWidthPercent, tableAlign } = options;
  if (imageWidthMm !== undefined) validateNumber(imageWidthMm, 1, 400, '图片宽度（毫米）');
  if (tableWidthPercent !== undefined) validateNumber(tableWidthPercent, 1, 100, '表格宽度（%）');
  if (!['left', 'center', 'right'].includes(tableAlign)) throw new Error('请选择表格对齐方式。');
  requireText(caption, 30, '题注前缀', true);
  let pictures = 0;
  let tables = 0;
  const lines: string[] = [];
  if (imageWidthMm !== undefined || centerImages || caption) {
    for (const [index, p] of doc.paragraphs.entries()) {
      const images = all(p, 'inline', WP);
      if (!images.length) continue;
      const image = images[0]!;
      const drawing = image.parentNode;
      if (
        images.length !== 1 ||
        all(p, 'drawing').length !== 1 ||
        p.parentNode !== doc.body ||
        drawing?.parentNode?.parentNode !== p ||
        all(image, 'pic', PIC).length !== 1 ||
        all(p, 't').some((text) => text.textContent?.trim()) ||
        all(p, 'pPrChange').length ||
        all(p, 'sectPr').length
      )
        continue;
      if (imageWidthMm !== undefined) {
        const extent = child(image, 'extent', WP);
        const transforms = all(image, 'xfrm', A);
        const size = child(transforms[0], 'ext', A);
        const originalWidth = Number(extent?.getAttribute('cx'));
        const originalHeight = Number(extent?.getAttribute('cy'));
        if (
          !extent ||
          !size ||
          transforms.length !== 1 ||
          !(originalWidth > 0 && originalHeight > 0)
        )
          continue;
        const width = imageWidthMm * 36000;
        const height = Math.round((width * originalHeight) / originalWidth);
        if (!Number.isSafeInteger(height) || height <= 0 || height > 20_000_000)
          throw new Error('图片比例异常，请减小宽度。');
        for (const box of [extent, size]) {
          box.setAttribute('cx', String(width));
          box.setAttribute('cy', String(height));
        }
      }
      if (centerImages) {
        const props = child(p, 'pPr') ?? p.insertBefore(word(doc.xml, 'pPr'), p.firstChild);
        const align = ensure(props, 'jc', ['textDirection', 'textAlignment', 'outlineLvl', 'rPr']);
        setWordAttr(align, 'val', 'center');
      }
      pictures++;
      let label = '';
      if (caption) {
        label = `${caption} ${pictures}`;
        const next = elements(doc.body)[elements(doc.body).indexOf(p) + 1];
        if (next?.localName !== 'p' || next.textContent !== label)
          doc.body.insertBefore(paragraph(doc.xml, label, 'center'), p.nextSibling);
      }
      lines.push(
        `第 ${index + 1} 段 · 图片${imageWidthMm ? `等比缩放至 ${imageWidthMm} 毫米宽` : ''}${centerImages ? ' 居中' : ''} ${label}`,
      );
    }
    const skipped = all(doc.body, 'drawing').length - pictures;
    if (skipped) lines.push(`保留 ${skipped} 个浮动、混排或不支持的绘图对象。`);
  }
  if (tableWidthPercent !== undefined) {
    for (const table of children(doc.body, 'tbl')) {
      if (all(table, 'tblPrChange').length || all(table, 'tblpPr').length) continue;
      const props =
        child(table, 'tblPr') ?? table.insertBefore(word(doc.xml, 'tblPr'), table.firstChild);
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
      tables++;
    }
    lines.push(
      `设置 ${tables} 张正文表格，首选宽度 ${tableWidthPercent}%，${{ left: '左对齐', center: '居中', right: '右对齐' }[tableAlign]}。嵌套、浮动或带修订的表格保留。`,
    );
  }
  if (!pictures && !tables)
    throw new Error('没有适用的独立嵌入图片或正文表格，请核对文档和所选设置。');
  return lines;
}
