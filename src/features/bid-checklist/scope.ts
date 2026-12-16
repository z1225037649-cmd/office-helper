import type { DocumentTextParagraphSnapshot } from '../../core/contracts';
import { analyzeBidChecklist } from './analyze';
import type { BidRequirementEntry } from './association';

export const bidChecklistDisplayLimit = 200;

export function analyzeBidParagraphs(paragraphs: readonly DocumentTextParagraphSnapshot[]) {
  const entries: BidRequirementEntry[] = [];
  let tableParagraphCount = 0;
  let rowEnds = 0;
  for (const paragraph of paragraphs) {
    if (paragraph.tableRowEnd && paragraph.inTable && paragraph.text === '\r\u0007') {
      rowEnds += 1;
      continue;
    }
    if (paragraph.inTable) tableParagraphCount += 1;
    for (const candidate of analyzeBidChecklist(paragraph.text)) {
      entries.push({ paragraphIndex: paragraph.index, inTable: paragraph.inTable, candidate });
    }
  }
  const count = paragraphs.length - rowEnds;
  const structure = rowEnds
    ? `WPS 共返回 ${paragraphs.length} 条，含 ${rowEnds} 个表格行结束标记。明细保留 WPS 原序号。`
    : '';
  const scopeDescription = `${structure}本次读取宿主返回的主文档段落 ${count} 个，其中非表格段落 ${count - tableParagraphCount} 个、表格内段落 ${tableParagraphCount} 个；以上段落均参与候选提取。页眉、页脚、文本框和附件未纳入本次扫描；宿主未返回的内容不在本次结果范围内。`;
  return { entries, scopeDescription };
}
