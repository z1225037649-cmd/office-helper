import { describe, expect, it } from 'vitest';
import type { FeatureParameters, SelectionSnapshot } from '../../core/contracts';
import { initializeBidAssociations } from './association';
import { reopenBidDraft } from './draft';
import { analyzeBidParagraphs } from './scope';

const paragraphs = [
  { index: 0, text: '必须支持离线运行。', inTable: false },
  { index: 2, text: '必须提交响应文件。', inTable: true },
];
const source: SelectionSnapshot = {
  documentId: 'A/标书.docx',
  documentName: '标书.docx',
  targetId: 'document-body',
  targetLabel: '全文',
  kind: 'text',
  revision: '1',
  documentTextParagraphs: paragraphs,
};
const decisions = initializeBidAssociations(analyzeBidParagraphs(paragraphs).entries, undefined);
const draft: FeatureParameters = {
  bidMaterials: [{ id: 'a', fileName: 'A.txt', text: '证明材料全文' }],
  bidAssociations: [
    {
      ...decisions[0]!,
      status: 'found',
      responseText: '离线可用',
      materialIds: ['a'],
      note: '已核对',
    },
    { ...decisions[1]!, status: 'missing', note: '缺响应文件' },
  ],
};

describe('标书预览失效后重开草稿', () => {
  it.each([
    { documentId: 'B/标书.docx' },
    { targetId: 'selection' },
    { documentName: '另存的标书.docx' },
    { documentTextParagraphs: undefined },
  ])('拒绝将原材料和人工判断带入其他来源，切回后仍可填写 %j', (different) => {
    expect(() => reopenBidDraft(source, { ...source, ...different }, draft)).toThrow('切回原标书');
    const reopened = reopenBidDraft(source, source, draft);
    expect(reopened).toEqual(draft);
    reopened.bidAssociations![0]!.materialIds.length = 0;
    expect(draft.bidAssociations![0]!.materialIds).toEqual(['a']);
  });

  it.each([{ text: '必须支持在线运行。' }, { inTable: true }, { index: 1 }])(
    '原文、表格归属或段号变化时，仅保留仍匹配的核对记录 %j',
    (change) => {
      const current = {
        ...source,
        documentTextParagraphs: [{ ...paragraphs[0]!, ...change }, paragraphs[1]!],
      };
      const result = reopenBidDraft(source, current, draft);
      expect(result.bidMaterials).toEqual(draft.bidMaterials);
      expect(result.bidAssociations).toEqual([draft.bidAssociations![1]]);
    },
  );
});
