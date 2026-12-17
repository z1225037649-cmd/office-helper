import type {
  DocumentParagraphSnapshot,
  FeatureDefinition,
  TextActionPlan,
} from '../../core/contracts';
import { HelperError } from '../../core/errors';
import { analyzeDocumentStyles, headingExcerpt } from './analyze';

const headingNames = {
  Heading1: '一级标题（Heading 1）',
  Heading2: '二级标题（Heading 2）',
  Heading3: '三级标题（Heading 3）',
} as const;

function skippedReason(paragraph: DocumentParagraphSnapshot): string {
  if (paragraph.styleUnavailable) return '无法读取原有样式，请手动核对';
  if (paragraph.inTable) return '表格内段落';
  if (paragraph.isListItem) return '列表项';
  if (!paragraph.text.trim()) return '空段落';
  if (paragraph.style.startsWith('Heading')) return '已有标题样式';
  if (paragraph.style !== 'Normal') return '使用了其他样式';
  return '未识别出明确的标题编号';
}

function formatNote(paragraph: DocumentParagraphSnapshot): string {
  const format = paragraph.headingFormat;
  if (!format) return '';
  const { pageBreakBefore, alignment, spaceAfter, fontSize, bold } = format;
  const labels = { left: '左对齐', center: '居中', right: '右对齐', justify: '两端对齐' };
  const current = [
    pageBreakBefore === undefined ? '' : pageBreakBefore ? '段前分页' : '段前不分页',
    alignment ? labels[alignment] : '',
    spaceAfter === undefined ? '' : `段后 ${spaceAfter} 磅`,
    fontSize === undefined ? '' : fontSize === 'mixed' ? '字号混合' : `字号 ${fontSize} 磅`,
    bold === undefined ? '' : bold === 'mixed' ? '粗细混合' : bold ? '加粗' : '未加粗',
  ].filter(Boolean);
  if (!current.length) return '请手动核对分页、对齐、段后间距、字号和加粗';
  return `当前${current.join('、')}${current.length < 5 ? '，部分格式需手动核对' : ''}`;
}

/** An explicit report, separate from the command that can write heading styles. */
export const previewDocumentStyles: FeatureDefinition = {
  id: 'text.previewDocumentStyles',
  title: '预览全文标题（只读）',
  description: '逐段查看编号标题的建议级别和跳过原因。请在 WPS 中手动应用样式。',
  icon: 'text',
  kinds: ['text'],
  requires: ['text.documentStyleRead'],
  readOptions: { includeDocumentStylePreview: true },
  phrases: ['预览全文标题', '检查全文标题', '统一全文标题', '整理全文标题'],
  prepare(selection) {
    const paragraphs = selection.documentParagraphs;
    if (selection.kind !== 'text' || selection.targetId !== 'document-body' || !paragraphs)
      throw new HelperError('UNAVAILABLE', '请打开文字文档，重新检查全文段落和样式。');
    const { assignments } = analyzeDocumentStyles(paragraphs);
    const byIndex = new Map(assignments.map((item) => [item.paragraphIndex, item]));
    const counts = { Heading1: 0, Heading2: 0, Heading3: 0 };
    for (const { style } of assignments) counts[style] += 1;
    const rowEnds = paragraphs.filter((item) => item.tableRowEnd).length;
    const paragraphCount = paragraphs.length - rowEnds;
    const unreadable = paragraphs.filter((item) => item.styleUnavailable && !item.tableRowEnd);
    const warning = unreadable.length
      ? `其中 ${unreadable.length} 段无法读取原有样式，请手动核对第 ${unreadable
          .slice(0, 8)
          .map((item) => item.index + 1)
          .join('、')} 段${unreadable.length > 8 ? '等' : ''}。`
      : '';
    const structure = rowEnds ? `另有 ${rowEnds} 个表格行结束标记，明细保留 WPS 原序号。` : '';
    const recommendations: string[] = [];
    const reminder = assignments.length
      ? '手动套用标题可能改变分页、对齐、间距和局部字形，请对照明细复查。'
      : '';
    const summary = `全文 ${paragraphCount} 段，建议一级标题 ${counts.Heading1} 个、二级标题 ${counts.Heading2} 个、三级标题 ${counts.Heading3} 个。其余 ${paragraphCount - assignments.length} 段跳过。${structure}${warning}${reminder}仅供核对，原文和样式保持不变。`;
    const previewDetails = paragraphs.map((paragraph) => {
      if (paragraph.tableRowEnd)
        return {
          id: `paragraph-${paragraph.index}`,
          label: `第 ${paragraph.index + 1} 条 · 表格行结束标记`,
          description: '此处为表格行尾，无需核对标题样式。',
        };
      const candidate = byIndex.get(paragraph.index);
      const reason = candidate
        ? `建议${headingNames[candidate.style]}`
        : `跳过 · ${skippedReason(paragraph)}`;
      const label = `第 ${paragraph.index + 1} 段 · ${reason}`;
      const description = candidate
        ? [candidate.excerpt, formatNote(paragraph)].filter(Boolean).join(' · ')
        : headingExcerpt(paragraph.text.replace(/\u0007/gu, '')) || '（空段落）';
      if (candidate) recommendations.push(`${label} · ${description}`);
      return {
        id: `paragraph-${paragraph.index}`,
        label,
        description,
      };
    });
    return {
      summary,
      previewDetails,
      confirmLabel: '查看核对结果',
      plan: {
        type: 'report',
        message: [`《${selection.documentName}》标题核对结果`, summary, ...recommendations].join(
          '\n',
        ),
      },
    };
  },
};

export const normalizeDocumentStyles: FeatureDefinition = {
  id: 'text.documentStyles',
  title: '统一全文标题样式',
  description: '检查全文的编号标题，只调整能明确识别的标题层级，保留正文、列表和表格',
  icon: 'text',
  kinds: ['text'],
  requires: ['text.documentStyles'],
  readOptions: { includeDocumentParagraphs: true },
  phrases: ['统一全文标题样式', '整理全文标题', '统一标书标题格式'],
  prepare(selection) {
    if (selection.kind !== 'text' || selection.targetId !== 'document-body')
      throw new HelperError('UNAVAILABLE', '请在 Word 文字文档中检查全文标题样式。');
    const paragraphs = selection.documentParagraphs;
    if (!paragraphs) throw new HelperError('UNAVAILABLE', '当前 Word 版本没有提供全文段落信息。');

    const analysis = analyzeDocumentStyles(paragraphs);
    const counts = { Heading1: 0, Heading2: 0, Heading3: 0 };
    for (const assignment of analysis.assignments) counts[assignment.style] += 1;
    const summary = [
      `全文共读取 ${paragraphs.length} 个段落。`,
      `可明确识别并规范的标题：一级 ${counts.Heading1} 个、二级 ${counts.Heading2} 个、三级 ${counts.Heading3} 个。`,
      `已有标题样式 ${analysis.existingHeadingCount} 个；列表和表格中的 ${analysis.skippedCount} 个段落会跳过。`,
      '预览明细逐段列出 Normal 到内置标题样式的变化；本次只计划修改列出的段落样式，字体、字号和行距等外观继承当前文档的内置标题样式。单位专用模板的字体、字号、行距和页边距尚不支持，应用后请检查分页和版面。',
    ].join('\n');

    if (!analysis.assignments.length) {
      return {
        summary,
        plan: {
          type: 'report',
          message:
            '没有发现可安全自动识别的编号标题。当前只按明确的编号样式判断；未编号的标题、自定义样式、列表和表格不会自动猜测。',
        },
      };
    }

    const eligibility = selection.documentStyleWriteEligibility;
    if (
      !Array.isArray(eligibility) ||
      analysis.assignments.some(({ paragraphIndex, style }) => {
        const matches = eligibility.filter((entry) => entry?.index === paragraphIndex);
        return (
          matches.length !== 1 ||
          !Array.isArray(matches[0]?.styles) ||
          !matches[0].styles.includes(style)
        );
      })
    )
      throw new HelperError(
        'UNAVAILABLE',
        '部分目标标题无法验证可安全写入或缺少内置标题定义，本组尚未写入。请使用宿主的原生样式功能。',
      );

    const plan: TextActionPlan = {
      type: 'text.documentStyles',
      assignments: analysis.assignments.map(({ paragraphIndex, style }) => ({
        paragraphIndex,
        style,
      })),
    };
    const previewDetails = analysis.assignments.map(({ paragraphIndex, style, excerpt }) => ({
      id: `paragraph-${paragraphIndex}`,
      label: `第 ${paragraphIndex + 1} 段 · ${headingNames[style]}`,
      description: `Normal → ${style}；${excerpt}`,
    }));
    return { summary, plan, confirmLabel: '确认统一标题样式', previewDetails };
  },
};
