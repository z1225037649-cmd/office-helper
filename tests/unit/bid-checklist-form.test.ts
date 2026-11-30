import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it } from 'vitest';
import type { SelectionSnapshot } from '../../src/core/contracts';
import { analyzeBidChecklist } from '../../src/features/bid-checklist/analyze';
import { bidRequirementId } from '../../src/features/bid-checklist/association';
import { bidChecklist } from '../../src/features/bid-checklist/feature';
import { FeatureForms } from '../../src/ui/FeatureForms';

describe('bid association source review', () => {
  it('makes the complete long requirement and imported material available for review', () => {
    const requirement = `必须提交响应文件。${'要求'.repeat(200)}要求末尾😀`;
    const material = `材料开头\n${'材料'.repeat(2000)}\n材料末尾😀`;
    const selection: SelectionSnapshot = {
      documentId: 'long-bid',
      documentName: '长标书.docx',
      kind: 'text',
      targetId: 'document-body',
      targetLabel: '全文',
      revision: 'source-review',
      documentParagraphs: [
        {
          index: 6,
          text: requirement,
          style: 'Normal',
          isListItem: false,
          inTable: true,
        },
      ],
    };
    const markup = renderToStaticMarkup(
      createElement(FeatureForms, {
        context: { feature: bidChecklist, selection },
        initialParameters: {
          bidMaterials: [{ id: 'proof', fileName: '完整材料.txt', text: material }],
        },
        busy: false,
        onSubmit: () => undefined,
        onCancel: () => undefined,
      }),
    );

    expect(markup).toContain('非表格段落 0 个、表格内段落 1 个');
    expect(markup).toContain('第 7 段（表格内）');
    expect(markup).toContain('aria-label="第 7 段要求完整原文"');
    expect(markup).toContain(requirement);
    expect(markup).toContain('aria-label="完整材料.txt完整正文"');
    expect(markup).toContain(material);
  });

  it('reopens an edited requirement in manual review without an old found decision', () => {
    const before = { paragraphIndex: 0, candidate: analyzeBidChecklist('必须支持离线运行。')[0]! };
    const selection: SelectionSnapshot = {
      documentId: 'edited-bid',
      documentName: '变更标书.docx',
      kind: 'text',
      targetId: 'document-body',
      targetLabel: '全文',
      revision: 'after-edit',
      documentParagraphs: [
        {
          index: 0,
          text: '必须支持在线运行。',
          style: 'Normal',
          isListItem: false,
          inTable: false,
        },
      ],
    };
    const markup = renderToStaticMarkup(
      createElement(FeatureForms, {
        context: { feature: bidChecklist, selection },
        initialParameters: {
          bidAssociations: [
            {
              requirementId: bidRequirementId(before),
              status: 'found',
              responseText: '旧的离线运行响应',
              materialIds: [],
              note: '此前已核对。',
            },
          ],
        },
        busy: false,
        onSubmit: () => undefined,
        onCancel: () => undefined,
      }),
    );

    expect(markup).toContain('value="manual-review" selected=""');
    expect(markup).not.toContain('value="found" selected=""');
    expect(markup).not.toContain('旧的离线运行响应');
  });
});
