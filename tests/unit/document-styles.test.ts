import { afterEach, describe, expect, it, vi } from 'vitest';
import { MockAdapter } from '../../src/adapters/mock/adapter';
import { OfficeAdapter } from '../../src/adapters/office/adapter';
import {
  boundary,
  headingPackage,
  installXmlDom,
  paragraphXml,
  part,
  section,
} from '../../src/adapters/office/heading-ooxml.test-support';
import { HelperError } from '../../src/core/errors';
import { FeatureRegistry } from '../../src/core/registry';
import { TaskRunner } from '../../src/core/runner';
import { features } from '../../src/features';

// Only pre-write rejection is exercised here. Native write/readback and undo
// behavior retain their existing Office adapter regression suite.
function setupOfficeComparison() {
  installXmlDom();
  const source = ['第一章 项目概况', '正文 PRIVATE token=SECRET'].map((text) => ({
    text,
    hasParagraphProperties: false,
    extraParts: part('/word/settings.xml', '<w:settings><w:zoom w:percent="100"/></w:settings>'),
  }));
  const reads: number[] = [];
  const insert = vi.fn();
  const hooks: { onRead?: (index: number, count: number) => void } = {};
  const paragraphs = source.map((item, index) => ({
    get text() {
      return item.text;
    },
    styleBuiltIn: 'Normal',
    isListItem: false,
    tableNestingLevel: 0,
    load: vi.fn(),
    getRange: vi.fn(() => ({
      getOoxml: vi.fn(() => {
        reads.push(index);
        hooks.onRead?.(index, reads.length);
        return {
          value: headingPackage(
            paragraphXml(item.text, '', undefined, item.hasParagraphProperties),
            {
              suffix: boundary + section,
              extraParts: item.extraParts,
            },
          ),
        };
      }),
      insertOoxml: insert,
    })),
  }));
  const context = {
    document: {
      body: { paragraphs: { items: paragraphs, load: vi.fn() } },
      changeTrackingMode: 'Off',
      load: vi.fn(),
    },
    sync: vi.fn(async () => undefined),
  };
  const run = vi.fn(async (callback: (value: typeof context) => Promise<unknown>) =>
    callback(context),
  );
  vi.stubGlobal('Office', {
    context: { document: { url: 'C:\\PRIVATE\\source.docx?token=SECRET' } },
  });
  vi.stubGlobal('Word', {
    run,
    RangeLocation: { whole: 'Whole' },
    InsertLocation: { replace: 'Replace' },
  });
  return { host: new OfficeAdapter('text', true), source, reads, insert, hooks, run };
}

afterEach(() => {
  vi.unstubAllEnvs();
  vi.unstubAllGlobals();
});

describe('全文标题样式工作流', () => {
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

  it('DEV runner 比较通过后严格读取发生 support 差异，定位 adapter-before-apply 且零写入', async () => {
    vi.stubEnv('DEV', true);
    const { host, source, reads, insert, hooks, run } = setupOfficeComparison();
    const runner = new TaskRunner(host, new FeatureRegistry(features));
    const read = vi.spyOn(host, 'readSelection');
    const apply = vi.spyOn(host, 'apply');
    const preview = await runner.prepare('text.documentStyles');
    hooks.onRead = (_index, count) => {
      if (count === 5)
        source[0]!.extraParts = part(
          '/word/settings.xml',
          '<w:settings><w:zoom w:percent="83"/></w:settings>',
        );
    };
    let failure: HelperError | undefined;
    try {
      await runner.execute(preview.id);
    } catch (error) {
      if (!(error instanceof HelperError)) throw error;
      failure = error;
    }

    expect(failure?.code).toBe('STALE_SELECTION');
    const message = failure!.message;
    const diagnostic = JSON.parse(message.split(' [DEV heading-selection ')[1]!.slice(0, -1));
    expect(diagnostic).toMatchObject({
      phase: 'adapter-before-apply',
      firstField: 'revision',
      firstRevisionField: 'xml',
      documentIdEqual: true,
      textEqual: true,
      styleEqual: true,
      firstProof: {
        source: 'xml',
        index: 0,
        originEqual: true,
        fingerprintEqual: false,
        fingerprintRegion: 'support',
        support: {
          part: '/word/settings.xml',
          firstNode: {
            kind: 'attribute',
            expectedElement: 'zoom',
            actualElement: 'zoom',
            expectedAttribute: 'percent',
            actualAttribute: 'percent',
            attributeValueEqual: false,
          },
        },
      },
    });
    expect(message).not.toMatch(/PRIVATE|SECRET|token|source\.docx|100|83|<w:/u);
    expect(message.length).toBeLessThan(2000);
    expect(read).toHaveBeenCalledTimes(2);
    expect(apply).toHaveBeenCalledTimes(1);
    expect(run).toHaveBeenCalledTimes(3);
    expect(reads).toEqual([0, 1, 0, 1, 0, 1]);
    expect(insert).not.toHaveBeenCalled();
    expect(runner.history).toEqual([]);
    expect(runner.canUndo).toBe(false);
    await expect(runner.execute(preview.id)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
    expect(run).toHaveBeenCalledTimes(3);
    expect(reads).toEqual([0, 1, 0, 1, 0, 1]);
    expect(insert).not.toHaveBeenCalled();
  });

  it.each([true, false])('DEV=%s 严格读取的 origin 差异仍拒绝且零新增读取或写入', async (dev) => {
    vi.stubEnv('DEV', dev);
    const { host, source, reads, insert, run } = setupOfficeComparison();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    source[0]!.hasParagraphProperties = true;
    let failure: HelperError | undefined;
    try {
      await host.apply(
        { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
        before,
      );
    } catch (error) {
      if (!(error instanceof HelperError)) throw error;
      failure = error;
    }
    expect(failure?.code).toBe('STALE_SELECTION');
    if (dev) {
      const diagnostic = JSON.parse(
        failure!.message.split(' [DEV heading-selection ')[1]!.slice(0, -1),
      );
      expect(diagnostic).toMatchObject({
        phase: 'adapter-before-apply',
        firstField: 'revision',
        firstRevisionField: 'xml',
        firstProof: {
          index: 0,
          originEqual: false,
          fingerprintEqual: true,
          fingerprintRegion: null,
        },
      });
      expect(failure!.message).not.toMatch(/PRIVATE|SECRET|token|source\.docx/u);
    } else expect(failure!.message).toBe('文件内容或选中范围变了，请重新预览后再操作。');
    expect(run).toHaveBeenCalledTimes(2);
    expect(reads).toEqual([0, 1, 0, 1]);
    expect(insert).not.toHaveBeenCalled();
  });
});
