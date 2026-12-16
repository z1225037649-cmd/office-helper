import { afterEach, describe, expect, it, vi } from 'vitest';
import { MockAdapter } from '../../src/adapters/mock/adapter';
import { FeatureRegistry } from '../../src/core/registry';
import { TaskRunner } from '../../src/core/runner';
import { assertSameSelection, selectionKey } from '../../src/core/selection';
import { projectTextPlan } from '../../src/core/text-format';
import { features } from '../../src/features';
import { normalizeDocumentStyles } from '../../src/features/document-styles/feature';

afterEach(() => {
  vi.unstubAllEnvs();
  vi.unstubAllGlobals();
});

describe('全文标题样式工作流', () => {
  it.each([
    'absent',
    'missing-entry',
    'missing-style',
    'missing-styles',
    'duplicate-entry',
  ] as const)('写资格 %s 时 prepare fail closed，不生成确认或调用宿主写入', async (kind) => {
    const host = new MockAdapter('text');
    const snapshot = await host.readSelection({ includeDocumentParagraphs: true });
    const entry = snapshot.documentStyleWriteEligibility!.find(({ index }) => index === 2)!;
    if (kind === 'absent') delete snapshot.documentStyleWriteEligibility;
    else if (kind === 'missing-entry')
      snapshot.documentStyleWriteEligibility = snapshot.documentStyleWriteEligibility!.filter(
        ({ index }) => index !== 2,
      );
    else if (kind === 'missing-style') entry.styles = ['Heading1', 'Heading3'];
    else if (kind === 'missing-styles') Reflect.deleteProperty(entry, 'styles');
    else snapshot.documentStyleWriteEligibility!.push(structuredClone(entry));
    vi.spyOn(host, 'readSelection').mockResolvedValueOnce(snapshot);
    const apply = vi.spyOn(host, 'apply');
    const runner = new TaskRunner(host, new FeatureRegistry(features));

    await expect(runner.prepare('text.documentStyles')).rejects.toMatchObject({
      code: 'UNAVAILABLE',
    });
    expect(apply).not.toHaveBeenCalled();
    expect(runner.history).toEqual([]);
    expect(runner.canUndo).toBe(false);
  });

  it('没有 assignments 时即使没有资格 provider 仍返回只读报告', async () => {
    const host = new MockAdapter('text');
    const snapshot = await host.readSelection({ includeDocumentParagraphs: true });
    snapshot.documentParagraphs = snapshot.documentParagraphs!.map((paragraph) => ({
      ...paragraph,
      text: '普通正文。',
    }));
    delete snapshot.documentStyleWriteEligibility;

    const result = normalizeDocumentStyles.prepare(snapshot);

    expect(result.plan.type).toBe('report');
    expect(result.confirmLabel).toBeUndefined();
  });

  it('完整写资格参与 selectionKey，标题读回投影保留资格而不解析 revision', async () => {
    const host = new MockAdapter('text');
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    const changed = structuredClone(before);
    changed.documentStyleWriteEligibility![0]!.styles.pop();

    expect(changed.revision).toBe(before.revision);
    expect(selectionKey(changed)).not.toBe(selectionKey(before));
    expect(() => assertSameSelection(before, changed)).toThrowError(
      expect.objectContaining({ code: 'STALE_SELECTION' }),
    );
    const projected = projectTextPlan(before, {
      type: 'text.documentStyles',
      assignments: [{ paragraphIndex: 0, style: 'Heading1' }],
    });
    expect(projected.documentStyleWriteEligibility).toEqual(before.documentStyleWriteEligibility);
    expect(projected.documentStyleWriteEligibility).not.toBe(before.documentStyleWriteEligibility);
    expect(projected.documentParagraphs![0]!.style).toBe('Heading1');
  });

  it('先展示范围和识别结果，确认修改后可恢复', async () => {
    const host = new MockAdapter('text');
    const runner = new TaskRunner(host, new FeatureRegistry(features));
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    const preview = await runner.prepare('text.documentStyles');

    expect(preview.target).toContain('全文');
    expect(preview.summary).toContain('一级 2 个');
    expect(preview.previewDetails).toEqual([
      expect.objectContaining({
        label: '第 1 段 · 一级标题（Heading 1）',
        description: 'Normal → Heading1；第一章 项目概况',
      }),
      expect.objectContaining({
        label: '第 2 段 · 一级标题（Heading 1）',
        description: 'Normal → Heading1；一、项目说明',
      }),
      expect.objectContaining({
        label: '第 3 段 · 二级标题（Heading 2）',
        description: 'Normal → Heading2；（一）服务范围',
      }),
    ]);
    expect(await host.readSelection({ includeDocumentParagraphs: true })).toEqual(before);

    const result = await runner.execute(preview.id);
    expect(result.canUndo).toBe(true);
    expect(
      (await host.readSelection({ includeDocumentParagraphs: true })).documentParagraphs?.map(
        (paragraph) => paragraph.style,
      ),
    ).toEqual(['Heading1', 'Heading1', 'Heading2', 'Normal', 'Heading1', 'Normal', 'Normal']);

    await runner.undo();
    expect(await host.readSelection({ includeDocumentParagraphs: true })).toEqual(before);
  });
});
