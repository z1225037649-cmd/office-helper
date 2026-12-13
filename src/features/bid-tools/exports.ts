import { evidenceTextExcerpt } from '../bid-checklist/materials';
import {
  categories,
  emptyReview,
  position,
  type InspectionItem,
  type Reviews,
  type SourceLine,
} from './model';

export const exportNames = {
  technical: '技术响应表',
  commercial: '商务响应表',
  materials: '材料清单',
  report: '标书检查报告',
};

export type ExportKind = keyof typeof exportNames;

function excerpt(line: SourceLine) {
  return `${position(line)}\n${evidenceTextExcerpt(line.text, 800)}`;
}

export function bidExport(kind: ExportKind, items: InspectionItem[], reviews: Reviews) {
  const columns = [
    '类型',
    '原文位置',
    '原文',
    '关联位置及原文',
    '应答候选位置',
    '应答候选摘录',
    '人工填写的响应',
    '疑似证明材料及位置',
    '人工关联材料',
    '检查依据及提示',
    '人工复核状态',
    '核对说明',
  ];
  const rows: string[][] = [];
  items.forEach((item, index) => {
    const review = reviews[index] ?? emptyReview;
    if (
      kind === 'materials' &&
      !(item.materialRequired || review.materials.length || item.category === 'expiry')
    )
      return;
    if ((kind === 'technical' || kind === 'commercial') && item.category !== kind) return;
    const row = [
      categories[item.category],
      position(item.original),
      item.original.text,
      item.related ? excerpt(item.related) : '',
      item.response ? position(item.response) : '',
      item.response ? evidenceTextExcerpt(item.response.text, 4000) : '',
      review.response,
      item.evidence?.map(excerpt).join('\n') ?? '',
      review.materials.join('\n'),
      item.reason,
      review.status,
      review.note,
    ];
    if (row.some((value) => value.length > 32767))
      throw new TypeError(
        `${position(item.original)} 的导出内容超过 Excel 单元格长度上限，请分行后再试。`,
      );
    rows.push(row);
  });
  return { fileName: `${exportNames[kind]}.xlsx`, columns, rows };
}
