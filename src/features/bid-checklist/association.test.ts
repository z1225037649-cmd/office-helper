import { describe, expect, it } from 'vitest';
import type { BidRequirementAssociation } from '../../core/contracts';
import { analyzeBidChecklist } from './analyze';
import {
  bidRequirementId,
  initializeBidAssociations,
  prepareBidAssociationFindings,
} from './association';

const entries = [
  {
    paragraphIndex: 3,
    candidate: analyzeBidChecklist('投标人必须提供有效营业执照。')[0]!,
  },
];

describe('bid response and proof associations', () => {
  it('keeps unfilled associations in manual review instead of claiming they are missing', () => {
    const result = prepareBidAssociationFindings(entries, undefined, undefined);

    expect(result.statusCounts).toEqual({ found: 0, missing: 0, manualReview: 1 });
    expect(result.findings[0]).toEqual(
      expect.objectContaining({
        status: 'manual-review',
        description: expect.stringContaining('尚未提交'),
      }),
    );
  });

  it('records a manually confirmed response, selected evidence, and a separate check note', () => {
    const result = prepareBidAssociationFindings(
      entries,
      [
        {
          requirementId: bidRequirementId(entries[0]!),
          status: 'found',
          responseText: '已提供有效营业执照。',
          materialIds: ['license'],
          note: '已核对证照内容，真实性仍由经办人确认。',
        },
      ],
      [{ id: 'license', fileName: '营业执照.docx', text: '营业期限：2020-01-01 至 2035-12-31。' }],
    );

    expect(result.statusCounts).toEqual({ found: 1, missing: 0, manualReview: 0 });
    expect(result.findings[0]).toEqual(
      expect.objectContaining({
        status: 'found',
        description: expect.stringContaining('营业执照.docx'),
      }),
    );
    expect(result.findings[0]?.description).toContain('已提供有效营业执照');
  });

  it('rejects a found status without a response and refuses stale evidence links', () => {
    const entry = entries[0]!;
    expect(() =>
      prepareBidAssociationFindings(
        entries,
        [
          {
            requirementId: bidRequirementId(entry),
            status: 'found',
            responseText: ' ',
            materialIds: [],
            note: '已核对材料',
          },
        ],
        [],
      ),
    ).toThrow('填写对应的响应内容');
    expect(() =>
      prepareBidAssociationFindings(
        entries,
        [
          {
            requirementId: 'stale-requirement',
            status: 'missing',
            responseText: '',
            materialIds: [],
            note: '当前未找到响应',
          },
        ],
        [],
      ),
    ).toThrow('要求清单已变化');
  });

  it('rejects malformed association entries with the validation message', () => {
    expect(() =>
      prepareBidAssociationFindings(entries, [null as unknown as BidRequirementAssociation], []),
    ).toThrow('每条要求都需要有效状态、核对说明及已导入的材料来源。');
  });

  it('keeps Unicode intact when response and review-note excerpts are shortened', () => {
    const result = prepareBidAssociationFindings(
      entries,
      [
        {
          requirementId: bidRequirementId(entries[0]!),
          status: 'found',
          responseText: `${'a'.repeat(499)}😀响应末尾`,
          materialIds: [],
          note: `${'b'.repeat(299)}😀说明末尾`,
        },
      ],
      [],
    );

    expect(result.findings[0]?.description).toContain(`响应摘录：${'a'.repeat(499)}…`);
    expect(result.findings[0]?.description).toContain(`核对说明：${'b'.repeat(299)}…`);
    expect(result.findings[0]?.description).not.toContain('\ud83d');
  });

  it('refuses a previous decision when a requirement changes to different text of the same length', () => {
    const before = { paragraphIndex: 0, candidate: analyzeBidChecklist('必须支持离线运行。')[0]! };
    const after = { paragraphIndex: 0, candidate: analyzeBidChecklist('必须支持在线运行。')[0]! };
    expect(before.candidate.endOffset).toBe(after.candidate.endOffset);
    expect(bidRequirementId(before)).not.toBe(bidRequirementId(after));
    expect(() =>
      prepareBidAssociationFindings(
        [after],
        [
          {
            requirementId: bidRequirementId(before),
            status: 'found',
            responseText: '支持离线运行。',
            materialIds: [],
            note: '此前已核对。',
          },
        ],
        [],
      ),
    ).toThrow('要求清单已变化');
  });

  it('retains only matching source decisions when reopening the current requirement list', () => {
    const previous = {
      requirementId: bidRequirementId(entries[0]!),
      status: 'found' as const,
      responseText: '已提供有效营业执照。',
      materialIds: [],
      note: '已核对。',
    };
    const changed = {
      paragraphIndex: 3,
      candidate: analyzeBidChecklist('投标人必须提供盖章响应文件。')[0]!,
    };

    expect(initializeBidAssociations(entries, [previous])).toEqual([previous]);
    expect(initializeBidAssociations([changed], [previous])).toEqual([
      {
        requirementId: bidRequirementId(changed),
        status: 'manual-review',
        responseText: '',
        materialIds: [],
        note: '尚未完成逐条核对',
      },
    ]);
  });
});
