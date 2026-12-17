import type { FeatureDefinition } from '../../core/contracts';
import { HelperError } from '../../core/errors';
import { prepareBidAssociationFindings } from './association';
import type { BidChecklistCategory } from './analyze';
import { analyzeBidParagraphs, bidChecklistDisplayLimit } from './scope';

const categoryLabels = {
  qualification: '资格与资质',
  technical: '技术要求',
  commercial: '商务与报价',
  submission: '文件提交',
  deadline: '时间节点',
  other: '其他要求',
} as const;

const displayLimit = bidChecklistDisplayLimit;
const excerptLimit = 500;
const statusLabels = {
  found: '已找到',
  missing: '缺失',
  'manual-review': '待人工核对',
} as const;

function excerptForDisplay(text: string): string {
  let end = Math.min(text.length, excerptLimit);
  if (
    end < text.length &&
    end > 0 &&
    text.charCodeAt(end - 1) >= 0xd800 &&
    text.charCodeAt(end - 1) <= 0xdbff &&
    text.charCodeAt(end) >= 0xdc00 &&
    text.charCodeAt(end) <= 0xdfff
  ) {
    end -= 1;
  }
  return text.slice(0, end);
}

export const bidChecklist: FeatureDefinition = {
  id: 'document.bidChecklist',
  title: '检查标书要求',
  description: '扫描 Word 正文中疑似资格、技术、商务、提交和时间要求，保留原文供人工核对',
  icon: 'inspect',
  kinds: ['text'],
  requires: ['selection.read', 'text.documentRead'],
  readOptions: { includeDocumentTextParagraphs: true },
  form: 'bid-associations',
  phrases: ['检查标书要求', '提取标书要求', '整理投标要求', '生成投标核对清单'],
  prepare(selection, parameters) {
    if (selection.kind !== 'text' || selection.targetId !== 'document-body')
      throw new HelperError('UNAVAILABLE', '请在 Word 文字文档中检查标书要求。');
    const paragraphs = selection.documentTextParagraphs;
    if (!paragraphs) throw new HelperError('UNAVAILABLE', '当前 Word 版本没有提供全文段落信息。');

    const { entries, scopeDescription } = analyzeBidParagraphs(paragraphs);
    const candidateCount = entries.length;
    const visibleEntries = entries.slice(0, displayLimit);
    const { findings, statusCounts } = prepareBidAssociationFindings(
      visibleEntries,
      parameters?.bidAssociations,
      parameters?.bidMaterials,
    );
    const displayFindings = findings.map((finding) => {
      const sourceText = finding.sourceExcerpt ?? '';
      const isTruncated = sourceText.length > excerptLimit;
      const category = finding.category as BidChecklistCategory;
      const status = finding.status as keyof typeof statusLabels;
      return {
        ...finding,
        label: `${categoryLabels[category]} · ${statusLabels[status]}`,
        description: `${finding.description}${isTruncated ? '要求原文显示片段已截短，请以原文为准。' : ''}`,
        sourceExcerpt: excerptForDisplay(sourceText),
      };
    });

    const displaySummary =
      candidateCount > displayLimit
        ? `共发现 ${candidateCount} 条候选要求，结果只显示前 ${displayLimit} 条；其余条目需要拆分文档后再检查。`
        : `共发现 ${candidateCount} 条候选要求，结果已全部显示。`;
    return {
      summary: `只读扫描「${selection.documentName}」。${scopeDescription}${displaySummary}当前关联统计：已找到 ${statusCounts.found} 条、缺失 ${statusCounts.missing} 条、待人工核对 ${statusCounts.manualReview} 条。状态来自人工填写，不是自动合规结论。`,
      plan: {
        type: 'report',
        message: `${displaySummary}本报告列出逐条响应摘录、材料来源和人工核对状态，不自动替用户断言合规或材料真实性；材料内容、签章、真实性、有效期以及采购要求是否满足均须人工确认。${scopeDescription}`,
        findings: displayFindings,
      },
    };
  },
};
