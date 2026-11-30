import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import type { BidAssociationStatus, BidRequirementAssociation } from '../../src/core/contracts';
import { analyzeBidChecklist } from '../../src/features/bid-checklist/analyze';
import {
  bidRequirementId,
  prepareBidAssociationFindings,
} from '../../src/features/bid-checklist/association';
import oracle from '../../docs/acceptance-fixtures/s1-v1/oracle.json';
import associationInput from '../../docs/acceptance-fixtures/s1-v1/bid-response-materials.json';

const source = readFileSync(
  new URL('../../docs/acceptance-fixtures/s1-v1/bid-requirements.txt', import.meta.url),
  'utf8',
);
const candidates = analyzeBidChecklist(source);
const entries = candidates.map((candidate) => ({
  paragraphIndex: source.slice(0, candidate.startOffset).split(/\r\n|\r|\n/u).length - 1,
  candidate,
}));

describe('fixed bid acceptance oracle', () => {
  it('matches candidate categories and exact source locations without changing the input', () => {
    expect(candidates).toHaveLength(oracle.bid.candidateCount);
    expect(
      entries.map(({ paragraphIndex, candidate }) => ({
        line: paragraphIndex + 1,
        category: candidate.category,
      })),
    ).toEqual(oracle.bid.candidates);
    for (const { paragraphIndex, candidate } of entries) {
      expect(oracle.bid.notCandidates).not.toContain(paragraphIndex + 1);
      expect(source.slice(candidate.startOffset, candidate.endOffset)).toBe(
        candidate.originalExcerpt,
      );
    }
  });

  it('records the synthetic manual decisions without promoting incomplete evidence to compliance', () => {
    // This fixture describes manual form input; JSON import is not a product capability.
    const decisions: { line: number; status: BidAssociationStatus; note: string }[] = [
      { line: 2, status: 'found', note: '已对照模拟营业执照有效期，真实性仍须人工核验。' },
      { line: 3, status: 'manual-review', note: '模拟技术说明未列明离线可用范围。' },
      { line: 4, status: 'found', note: '响应明确包含税费，该条未要求单独证明材料。' },
      { line: 5, status: 'missing', note: '尚未提供盖章响应文件。' },
      { line: 6, status: 'manual-review', note: '尚无实际提交时间证据。' },
      { line: 7, status: 'manual-review', note: '模拟摘录不能证明材料真实性。' },
      { line: 10, status: 'missing', note: '尚无运行日志保留响应。' },
    ];
    const associations: BidRequirementAssociation[] = decisions.map((decision) => {
      const entry = entries.find(({ paragraphIndex }) => paragraphIndex + 1 === decision.line)!;
      const response = associationInput.responses.find(
        ({ requirementLine }) => requirementLine === decision.line,
      );
      return {
        requirementId: bidRequirementId(entry),
        status: decision.status,
        responseText: response?.text ?? '',
        materialIds: response?.materialIds ?? [],
        note: decision.note,
      };
    });
    const result = prepareBidAssociationFindings(
      entries,
      associations,
      associationInput.materials.map(({ id, source: label, text }) => ({
        id,
        fileName: `${label}.txt`,
        text,
      })),
    );

    expect(result.findings.map(({ row, status }) => ({ line: row + 1, status }))).toEqual(
      oracle.bid.associationExpected.map(({ line, status }) => ({ line, status })),
    );
    expect(result.statusCounts).toEqual({ found: 2, missing: 2, manualReview: 3 });
    expect(result.findings[0]?.description).toContain('模拟营业执照摘录.txt');
    expect(result.findings[1]?.description).toContain('模拟技术说明.txt');
  });
});
