import type { FeatureDefinition, ReportFinding } from '../../core/contracts';
import { HelperError } from '../../core/errors';
import { parseResidualTerms, scanResidualText } from './residuals';

const displayLimit = 200;
const excerptLimit = 500;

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

export const checkResiduals: FeatureDefinition = {
  id: 'document.checkResiduals',
  title: '检查交标残留词',
  description: '只读扫描全文中的【填写】、XX公司、待补充、TODO 及指定旧项目关键词',
  icon: 'inspect',
  kinds: ['text'],
  requires: ['selection.read', 'text.documentRead'],
  readOptions: { includeDocumentTextParagraphs: true },
  form: 'residuals',
  phrases: ['检查交标残留', '检查残留词', '扫描占位符', '标书残留检查'],
  prepare(selection, parameters) {
    if (selection.kind !== 'text' || selection.targetId !== 'document-body')
      throw new HelperError('UNAVAILABLE', '请在 WPS 文字文档中检查交标残留词。');
    const paragraphs = selection.documentTextParagraphs;
    if (!paragraphs) throw new HelperError('UNAVAILABLE', '当前 WPS 版本没有提供全文段落信息。');
    let terms: string[];
    try {
      terms = parseResidualTerms(parameters?.residualTerms ?? '');
    } catch (error) {
      throw new HelperError(
        'INVALID_PLAN',
        error instanceof Error ? error.message : '残留词列表无效，请重新填写。',
      );
    }

    const findings: ReportFinding[] = [];
    let totalMatches = 0;
    let scannedParagraphs = 0;
    for (const paragraph of paragraphs) {
      if (paragraph.tableRowEnd || !paragraph.text.trim()) continue;
      scannedParagraphs++;
      let matches;
      try {
        matches = scanResidualText(paragraph.text, terms);
      } catch (error) {
        throw new HelperError(
          'INVALID_PLAN',
          error instanceof Error ? error.message : '残留词扫描超过上限，请缩小检查范围。',
        );
      }
      for (const match of matches) {
        totalMatches++;
        if (findings.length >= displayLimit) continue;
        const kindLabel = match.kind === 'placeholder' ? '占位符' : '旧项目残留词';
        const truncated = paragraph.text.length > excerptLimit;
        findings.push({
          id: `residual-${paragraph.index}-${match.startOffset}-${match.endOffset}`,
          label: `第 ${paragraph.index + 1} 段${paragraph.inTable ? '（表格内）' : ''} · ${kindLabel}`,
          description: `命中「${match.text}」${truncated ? '（段落较长，摘要已截短）' : ''}`,
          row: paragraph.index,
          column: 0,
          sourceExcerpt: excerptForDisplay(paragraph.text),
          category: match.kind,
          status: 'manual-review',
          startOffset: match.startOffset,
          endOffset: match.endOffset,
        });
      }
    }

    const termNote = terms.length ? `已包含 ${terms.length} 项自定义旧项目词。` : '';
    const message =
      totalMatches === 0
        ? `已扫描 ${scannedParagraphs} 个正文段落，未发现常见占位符${terms.length ? '或指定旧项目残留词' : ''}。${termNote}页眉、页脚、批注和图片扫描件不在只读扫描范围内，交标前仍须人工复核。`
        : totalMatches > displayLimit
          ? `已扫描 ${scannedParagraphs} 个正文段落，共发现 ${totalMatches} 处疑似残留（已显示前 ${displayLimit} 处）。${termNote}请逐项回到原文核对修改。`
          : `已扫描 ${scannedParagraphs} 个正文段落，共发现 ${totalMatches} 处疑似残留。${termNote}请逐项回到原文核对修改。`;
    return {
      summary: `只读扫描「${selection.documentName}」中的占位符与残留词。${message}`,
      plan: {
        type: 'report',
        message,
        ...(findings.length ? { findings } : {}),
      },
      confirmLabel: '开始只读检查',
    };
  },
};
