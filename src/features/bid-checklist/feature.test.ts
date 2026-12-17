import { describe, expect, it } from 'vitest';
import type { DocumentTextParagraphSnapshot, SelectionSnapshot } from '../../core/contracts';
import { bidChecklist } from './feature';

function prepareParagraph(text: string) {
  const paragraph: DocumentTextParagraphSnapshot = {
    index: 0,
    text,
    inTable: false,
  };
  const selection: SelectionSnapshot = {
    documentId: 'long-notice',
    documentName: '招标文件.docx',
    kind: 'text',
    targetId: 'document-body',
    targetLabel: '全文',
    revision: 'test-revision',
    documentTextParagraphs: [paragraph],
  };
  const prepared = bidChecklist.prepare(selection);
  if (prepared.plan.type !== 'report') throw new Error('Expected a read-only report');
  return { prepared, findings: prepared.plan.findings ?? [] };
}

describe('bidChecklist finding display boundaries', () => {
  it('reports instructions to explain exemptions without treating exemptions as duties', () => {
    const requirement = '  投标人必须说明无需提供授权书的原因。  ';
    const text = [
      '🌏 背景说明',
      requirement,
      'The bidder is not required to confirm that no further permits are required.',
      'No bidder shall be required to submit paper copies.',
    ].join('\r\n');
    const { prepared, findings } = prepareParagraph(text);

    expect(prepared.plan.type).toBe('report');
    expect(prepared.summary).toContain('共发现 1 条候选要求');
    expect(findings).toEqual([
      expect.objectContaining({
        row: 0,
        sourceExcerpt: requirement,
        startOffset: text.indexOf(requirement),
        endOffset: text.indexOf(requirement) + requirement.length,
        status: 'manual-review',
      }),
    ]);
    expect(findings[0]?.description).toContain('未关联证明材料');
  });

  it('caps excerpts without splitting a surrogate pair and preserves full source offsets', () => {
    const text = `${'x'.repeat(499)}😀 必须提交投标文件。`;
    const { findings } = prepareParagraph(text);
    const [finding] = findings;

    expect(findings).toHaveLength(1);
    expect(finding?.sourceExcerpt).toBe('x'.repeat(499));
    expect(finding?.sourceExcerpt).not.toContain('\ud83d');
    expect(finding?.startOffset).toBe(0);
    expect(finding?.endOffset).toBe(text.length);
    expect(finding?.description).toContain('显示片段已截短');
  });

  it('limits displayed candidates while reporting the full candidate count', () => {
    const text = Array.from({ length: 205 }, (_, index) => `${index + 1}. 必须提供证明。`).join(
      '\n',
    );
    const { prepared, findings } = prepareParagraph(text);

    expect(findings).toHaveLength(200);
    expect(prepared.summary).toContain('共发现 205 条候选要求');
    expect(prepared.summary).toContain('只显示前 200 条');
    expect(findings[0]?.startOffset).toBe(0);
    expect(findings[199]?.endOffset).toBe(text.split('\n').slice(0, 200).join('\n').length);
  });

  it('discloses returned body and table coverage and marks table-origin findings', () => {
    const prepared = bidChecklist.prepare({
      documentId: 'scope-notice',
      documentName: '范围样本.docx',
      kind: 'text',
      targetId: 'document-body',
      targetLabel: '全文',
      revision: 'scope-revision',
      documentTextParagraphs: [
        {
          index: 0,
          text: '投标人必须具备有效营业执照。',
          inTable: false,
        },
        { index: 4, text: '必须提交盖章附件。', inTable: true },
        { index: 5, text: '普通背景说明。', inTable: true },
      ],
    });
    if (prepared.plan.type !== 'report') throw new Error('Expected a read-only report');

    expect(prepared.summary).toContain('主文档段落 3 个，其中非表格段落 1 个、表格内段落 2 个');
    expect(prepared.plan.message).toContain('以上段落均参与候选提取');
    expect(prepared.plan.message).toContain('页眉、页脚、文本框和附件未纳入');
    expect(prepared.plan.message).toContain('宿主未返回的内容不在本次结果范围内');
    expect(prepared.plan.findings).toEqual([
      expect.objectContaining({ row: 0, description: expect.stringContaining('（非表格正文）') }),
      expect.objectContaining({ row: 4, description: expect.stringContaining('（表格内）') }),
    ]);
  });
});
