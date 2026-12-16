export interface BidSource {
  fileName: string;
  text: string;
}

export interface SourceLine {
  source: string;
  line: number;
  endLine?: number;
  text: string;
}

export function sourceLines(source: BidSource, role: string): SourceLine[] {
  const name = `${role} · ${source.fileName}`;
  return source.text
    .split(/\r\n|\r|\n/u)
    .map((text, index) => ({ source: name, line: index + 1, text }))
    .filter(({ text }) => text.trim());
}

export function position(line: SourceLine): string {
  const range = line.endLine ? `${line.line}–${line.endLine}` : line.line;
  return `${line.source} 第 ${range} 行`;
}

export function lineRange(first: SourceLine, last: SourceLine): SourceLine {
  return {
    ...first,
    endLine: last.endLine ?? last.line,
    text: `${first.text}\n${last.text}`,
  };
}

export function materialName(material: BidSource, index: number): string {
  return `材料 ${index + 1} · ${material.fileName}`;
}

export const categories = {
  qualification: '资格条件',
  technical: '技术参数',
  commercial: '商务要求',
  scoring: '评分标准',
  deadline: '时间节点',
  submission: '提交要求',
  other: '其他条款',
  consistency: '信息一致性',
  amount: '报价与金额',
  expiry: '证书有效期',
  residual: '交标占位与残留',
};

export type Category = keyof typeof categories;
export interface InspectionItem {
  category: Category;
  subject?: string;
  original: SourceLine;
  reason: string;
  attention: boolean;
  related?: SourceLine;
  critical?: boolean;
  materialRequired?: boolean;
  possibleOmission?: boolean;
  response?: SourceLine;
  evidence?: SourceLine[];
}

export const reviewStatuses = ['待人工核对', '已核实', '缺失', '需修改', '不适用'] as const;

export interface BidReview {
  status: (typeof reviewStatuses)[number];
  response: string;
  materials: string[];
  note: string;
}

export const emptyReview: BidReview = {
  status: '待人工核对',
  response: '',
  materials: [],
  note: '',
};
export type Reviews = Partial<Record<number, BidReview>>;
