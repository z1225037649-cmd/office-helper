import type { DocumentTextParagraphSnapshot } from '../../core/contracts';
import { analyzeBidChecklist } from './analyze';
import type { BidRequirementEntry } from './association';

export const bidChecklistDisplayLimit = 200;

export function analyzeBidParagraphs(paragraphs: readonly DocumentTextParagraphSnapshot[]) {
  const entries: BidRequirementEntry[] = [];
  let tableParagraphCount = 0;
  for (const paragraph of paragraphs) {
    if (paragraph.inTable) tableParagraphCount += 1;
    for (const candidate of analyzeBidChecklist(paragraph.text)) {
      entries.push({ paragraphIndex: paragraph.index, inTable: paragraph.inTable, candidate });
    }
  }
  const scopeDescription = `本次读取宿主返回的主文档段落 ${paragraphs.length} 个，其中非表格段落 ${paragraphs.length - tableParagraphCount} 个、表格内段落 ${tableParagraphCount} 个；以上段落均参与候选提取。页眉、页脚、文本框和附件未纳入本次扫描；宿主未返回的内容不在本次结果范围内。`;
  return { entries, scopeDescription };
}
