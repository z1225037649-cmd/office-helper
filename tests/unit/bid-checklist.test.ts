import { describe, expect, it } from 'vitest';
import { MockAdapter } from '../../src/adapters/mock/adapter';
import { FeatureRegistry } from '../../src/core/registry';
import { TaskRunner } from '../../src/core/runner';
import type { DocumentTextParagraphSnapshot, SelectionSnapshot } from '../../src/core/contracts';
import { features } from '../../src/features';
import { analyzeBidChecklist } from '../../src/features/bid-checklist/analyze';
import { bidRequirementId } from '../../src/features/bid-checklist/association';
import { bidChecklist } from '../../src/features/bid-checklist/feature';

describe('标书要求候选清单工作流', () => {
  it('只读正文能力可运行BID，不要求或开放标题写入能力', async () => {
    const host = new MockAdapter('text');
    host.info.capabilities = host.info.capabilities.filter(
      (capability) => capability !== 'text.documentStyles',
    );
    const registry = new FeatureRegistry(features);
    expect(host.info.capabilities).toContain('text.documentRead');
    expect(registry.unavailableReason(bidChecklist, host.info)).toBeUndefined();
    expect(
      registry.unavailableReason(registry.get('text.documentStyles'), host.info),
    ).toBeDefined();
    const before = await host.readSelection({ includeDocumentTextParagraphs: true });
    const runner = new TaskRunner(host, registry);
    const prepared = await runner.prepare('document.bidChecklist');
    expect(prepared.changesDocument).toBe(false);
    expect((await runner.execute(prepared.id)).canUndo).toBe(false);
    expect(await host.readSelection({ includeDocumentTextParagraphs: true })).toEqual(before);
  });

  it('注册为文字文档只读报告，保留来源段落、原文和偏移', async () => {
    const host = new MockAdapter('text');
    const documentTextParagraphs: DocumentTextParagraphSnapshot[] = [
      {
        index: 0,
        text: '投标人必须提供有效营业执照。',
        inTable: false,
      },
      {
        index: 1,
        text: '响应方案应满足技术参数。',
        inTable: false,
      },
    ];
    const selection: SelectionSnapshot = {
      documentId: 'demo-notice',
      documentName: '招标文件.docx',
      kind: 'text',
      targetId: 'document-body',
      targetLabel: '全文（2 个段落）',
      revision: JSON.stringify(documentTextParagraphs),
      documentTextParagraphs,
    };
    const readSelection = host.readSelection.bind(host);
    host.readSelection = async (options) =>
      options?.includeDocumentTextParagraphs ? structuredClone(selection) : readSelection(options);
    const runner = new TaskRunner(host, new FeatureRegistry(features));
    const before = await host.readSelection({ includeDocumentTextParagraphs: true });
    const requirementEntries = documentTextParagraphs.flatMap((paragraph) =>
      analyzeBidChecklist(paragraph.text).map((candidate) => ({
        paragraphIndex: paragraph.index,
        candidate,
      })),
    );
    const prepared = await runner.prepare('document.bidChecklist', {
      bidMaterials: [
        { id: 'license', fileName: '营业执照.docx', text: '营业执照有效期至 2035 年。' },
      ],
      bidAssociations: [
        {
          requirementId: bidRequirementId(requirementEntries[0]!),
          status: 'found',
          responseText: '已提供有效营业执照。',
          materialIds: ['license'],
          note: '已对照附件营业执照。',
        },
        {
          requirementId: bidRequirementId(requirementEntries[1]!),
          status: 'manual-review',
          responseText: '响应方案满足技术参数。',
          materialIds: [],
          note: '需技术人员确认每项参数。',
        },
      ],
    });

    expect(prepared.changesDocument).toBe(false);
    expect(prepared.summary).toContain('已找到 1 条');
    const result = await runner.execute(prepared.id);

    expect(result.canUndo).toBe(false);
    expect(result.message).toContain('不自动替用户断言合规');
    expect(result.findings).toEqual([
      expect.objectContaining({
        label: '资格与资质 · 已找到',
        sourceExcerpt: '投标人必须提供有效营业执照。',
        category: 'qualification',
        status: 'found',
        row: 0,
        column: 0,
        startOffset: 0,
        endOffset: '投标人必须提供有效营业执照。'.length,
        description: expect.stringContaining('营业执照.docx'),
      }),
      expect.objectContaining({
        label: '技术要求 · 待人工核对',
        sourceExcerpt: '响应方案应满足技术参数。',
        category: 'technical',
        status: 'manual-review',
        row: 1,
      }),
    ]);
    expect(await host.readSelection({ includeDocumentTextParagraphs: true })).toEqual(before);
  });

  it('目录和本地短句可以找到入口', async () => {
    expect(features).toContain(bidChecklist);
    const { LocalIntentProvider } = await import('../../src/services/intent');
    await expect(new LocalIntentProvider().resolve('请检查标书要求', features)).resolves.toEqual({
      type: 'match',
      featureId: 'document.bidChecklist',
    });
  });

  it('对不带全文快照的文字范围不猜测或扫描选区以外内容', () => {
    expect(() =>
      bidChecklist.prepare({
        documentId: 'doc',
        documentName: '稿件.docx',
        kind: 'text',
        targetId: 'selection',
        targetLabel: '选中文字',
        revision: '1',
        text: '必须提供证明。',
      }),
    ).toThrow('请在 Word');
  });
});
