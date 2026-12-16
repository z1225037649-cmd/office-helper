import { suggestDocxTemplateRole } from '../document-template/authoring';
import type { DocxTemplateProfile } from '../document-template/generic-profile';
import { auditAgainstTemplate } from './baseline-audit';
import { all, attr, child, paragraphStyle, paragraphText, type WordDocument } from './package';
import { parseResidualTerms, scanResidualText } from './residuals';
import { normalizePunctuationAndWhitespace } from './text-cleaning';

export interface ParagraphInfo {
  node: Element;
  index: number;
  text: string;
  role: string;
  level: number;
  reason: string;
}

const roleLabels: Record<string, string> = {
  title: '文档标题',
  body: '正文',
  signature: '落款',
  date: '日期',
  attachment: '附件',
  preserve: '保留',
};

export function roleLabel(info: ParagraphInfo) {
  return info.level ? `${info.level} 级标题` : roleLabels[info.role];
}

export function analyze(doc: WordDocument): ParagraphInfo[] {
  const texts = doc.paragraphs.map(paragraphText);
  const first = doc.paragraphs.findIndex(
    (node, index) => node.parentNode === doc.body && !!texts[index]?.trim(),
  );
  const date =
    /^(?:[〇零一二三四五六七八九十\d]{4}年\s*[一二三四五六七八九十\d]{1,3}月\s*[一二三四五六七八九十廿\d]{1,3}日|\d{4}[-./]\d{1,2}[-./]\d{1,2})$/u;
  return doc.paragraphs.map((node, index) => {
    const text = texts[index]!;
    const value = text.trim();
    function result(role: string, reason: string, level = 0): ParagraphInfo {
      return { node, index, text, role, reason, level };
    }
    if (node.parentNode !== doc.body) return result('preserve', '表格、文本框或内容控件内的段落');
    if (!value) return result('preserve', '空段或图形');
    const { name: style, outline } = paragraphStyle(doc, child(node, 'pPr'));
    if (/^(?:toc|目录)\s*\d+$/iu.test(style)) return result('preserve', '目录条目');
    if (/^[0-8]$/u.test(outline)) {
      const level = Number(outline) + 1;
      return result(`level${level}-heading`, '段落样式或大纲级别', level);
    }
    if (/^(?:附件|附录)(?:\s*[\d一二三四五六七八九十A-Z]+)?(?:\s*[:：、.]|\s|$)/u.test(value))
      return result('attachment', '附件标记');
    if (date.test(value)) return result('date', '独立日期');
    if (/^(?:签名|落款|签发人|申请人|证明人|申请单位|出具单位)\s*[:：]/u.test(value))
      return result('signature', '署名标记');
    if (/^(?:title|标题)$/iu.test(style)) return result('title', '标题样式');
    if (outline === '9') return result('body', '大纲级别为正文');
    if (/^\d{1,3}(?:[、．]|\.\s+|\s+)\S/u.test(value))
      return result('level1-heading', '数字编号', 1);
    const suggestion = suggestDocxTemplateRole(value, index === first ? 0 : 1, () => true, true);
    const level = Number(/^level(\d)-/u.exec(suggestion.role)?.[1] ?? 0);
    if (
      !level &&
      index !== first &&
      value.length <= 45 &&
      !/[，。！？；：]/u.test(value) &&
      date.test(texts[index + 1]?.trim() ?? '')
    )
      return result('signature', '日期前的短署名，请复核');
    return result(suggestion.role, suggestion.reason, level);
  });
}

export function structureReport(doc: WordDocument) {
  return analyze(doc).map((info) => {
    const preserve = !doc.inspection.paragraphs[info.index]!.writable && info.role !== 'preserve';
    return `第 ${info.index + 1} 段 · ${roleLabel(info)}（${info.reason}${preserve ? '，排版时保留' : ''}） ${info.text}`;
  });
}

function formatAttributes(info: ParagraphInfo) {
  const pPr = child(info.node, 'pPr');
  const spacing = child(pPr, 'spacing');
  const indent = child(pPr, 'ind');
  const runs = all(info.node, 'r').filter((run) => all(run, 't').length > 0);
  const fonts = new Set<string>();
  const sizes = new Set<string>();
  for (const run of runs) {
    const properties = child(run, 'rPr');
    const names = child(properties, 'rFonts');
    const size = attr(child(properties, 'sz'));
    fonts.add(attr(names, 'eastAsia') || attr(names, 'ascii') || '未直接指定');
    sizes.add(size ? `${Number(size) / 2} 磅` : '未直接指定');
  }
  const line = attr(spacing, 'line');
  const lineRule = attr(spacing, 'lineRule') || 'auto';
  const indentValues = [
    'firstLine',
    'firstLineChars',
    'hanging',
    'hangingChars',
    'left',
    'right',
    'start',
    'end',
  ]
    .map((name) => (attr(indent, name) ? `${name}=${attr(indent, name)}` : ''))
    .filter(Boolean);
  const lineText =
    lineRule === 'auto'
      ? `${Number(line) / 240} 倍`
      : `${lineRule === 'exact' ? '固定' : '最小'} ${Number(line) / 20} 磅`;
  return {
    字体: [...fonts].join('、') || '未直接指定',
    字号: [...sizes].join('、') || '未直接指定',
    行距: line ? lineText : '未直接指定',
    缩进: indentValues.join('，') || '未直接指定',
  };
}

export function auditReport(doc: WordDocument, profile?: DocxTemplateProfile) {
  const rows = analyze(doc)
    .filter((row) => row.text.trim())
    .map((info) => ({ info, attrs: formatAttributes(info) }));
  const counts = new Map<string, Map<string, number>>();
  for (const { info, attrs } of rows) {
    for (const [name, value] of Object.entries(attrs)) {
      const key = `${info.role}/${name}`;
      const values = counts.get(key) ?? new Map<string, number>();
      values.set(value, (values.get(value) ?? 0) + 1);
      counts.set(key, values);
    }
  }
  const common = new Map(
    [...counts].map(([key, values]) => [key, [...values].sort((a, b) => b[1] - a[1])[0]![0]]),
  );
  const findings: string[] = [];
  for (const { info, attrs } of rows) {
    const issues: string[] = [];
    for (const [name, value] of Object.entries(profile ? {} : attrs)) {
      const expected = common.get(`${info.role}/${name}`);
      if (value.includes('、')) issues.push(`段内${name}混用（${value}）`);
      else if (value !== expected) issues.push(`${name}为 ${value}，同类常见 ${expected}`);
    }
    if (
      /[\p{Script=Han}][,;:!?]|[，。！？，；：][，。！？，；：]|[。！？；，：][,.;:!?]/u.test(
        info.text,
      )
    )
      issues.push('标点混用或连续标点');
    const cleaned = normalizePunctuationAndWhitespace(info.text);
    // Empty chunks are whitespace deletions; English spacing stays protected.
    if (cleaned.chunks.includes('')) issues.push('开头、末尾、连续或标点前空格');
    if (cleaned.text !== info.text) issues.push('可预览清洗中文标点或多余空格');
    if (issues.length)
      findings.push(
        `第 ${info.index + 1} 段 · ${roleLabel(info)} · ${issues.join('；')}\n${info.text}`,
      );
  }
  return [
    ...(profile
      ? auditAgainstTemplate(
          doc,
          rows.map(({ info }) => info),
          profile,
        )
      : []),
    `核对 ${rows.length} 个非空段落，${findings.length} 段需复核。${profile ? '另查标点与空格问题。' : '按同类段落的直接属性比较，出现次数相同取首项。'}继承样式和实际字体请在 WPS 核对。`,
    ...findings,
  ];
}

export function residualReport(doc: WordDocument, previousTerms: readonly string[] = []) {
  const terms = parseResidualTerms(previousTerms);
  const findings: string[] = [];
  for (const [index, paragraph] of doc.paragraphs.entries()) {
    const text = paragraphText(paragraph);
    for (const hit of scanResidualText(text, terms))
      findings.push(
        '第 ' +
          (index + 1) +
          ' 段，第 ' +
          (hit.startOffset + 1) +
          '–' +
          hit.endOffset +
          ' 字符 · ' +
          (hit.kind === 'placeholder' ? '占位符' : '旧项目残留词') +
          '“' +
          hit.text +
          '”\n' +
          text,
      );
  }
  return [
    '交标残留扫描：' +
      findings.length +
      ' 处候选。仅检查主文档正文及表格文字，不修改文件；页眉、页脚、图片及修订删除内容请另行核对。',
    ...findings,
  ];
}

/** Align paragraph text using LCS. Pair only unmatched rows between consecutive anchors. */
export function compareParagraphs(before: string[], after: string[]) {
  const length = Array.from({ length: before.length + 1 }, () => new Uint16Array(after.length + 1));
  for (let left = before.length - 1; left >= 0; left--) {
    for (let right = after.length - 1; right >= 0; right--) {
      length[left]![right] =
        before[left] === after[right]
          ? 1 + length[left + 1]![right + 1]!
          : Math.max(length[left + 1]![right]!, length[left]![right + 1]!);
    }
  }
  let left = 0;
  let right = 0;
  let added = 0;
  let removed = 0;
  let modified = 0;
  const differences: string[] = [];
  while (left < before.length || right < after.length) {
    if (left < before.length && right < after.length && before[left] === after[right]) {
      left++;
      right++;
      continue;
    }
    const firstLeft = left;
    const firstRight = right;
    while ((left < before.length || right < after.length) && before[left] !== after[right]) {
      if (
        right === after.length ||
        (left < before.length && length[left + 1]![right]! >= length[left]![right + 1]!)
      )
        left++;
      else right++;
    }
    for (let offset = 0; offset < Math.max(left - firstLeft, right - firstRight); offset++) {
      const oldIndex = firstLeft + offset;
      const newIndex = firstRight + offset;
      if (oldIndex >= left) {
        added++;
        differences.push(`新增 · 新稿第 ${newIndex + 1} 段\n${after[newIndex]}`);
      } else if (newIndex >= right) {
        removed++;
        differences.push(`删除 · 原稿第 ${oldIndex + 1} 段\n${before[oldIndex]}`);
      } else {
        modified++;
        differences.push(
          `修改 · 原稿第 ${oldIndex + 1} 段 → 新稿第 ${newIndex + 1} 段\n原文 ${before[oldIndex]}\n新文 ${after[newIndex]}`,
        );
      }
    }
  }
  return [
    `按正文段落文字对齐，新增 ${added} 段、删除 ${removed} 段、修改 ${modified} 段。连续差异按顺序匹配，移动段落可能计作增删。`,
    ...differences,
  ];
}
