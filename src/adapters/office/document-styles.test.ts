import { afterEach, describe, expect, it, vi } from 'vitest';
import { OfficeAdapter } from './adapter';
import type { BuiltInParagraphStyle, ChangeReceipt, SelectionSnapshot } from '../../core/contracts';
import { FeatureRegistry } from '../../core/registry';
import { TaskRunner } from '../../core/runner';
import { bidChecklist } from '../../features/bid-checklist/feature';
import { normalizeDocumentStyles } from '../../features/document-styles/feature';
import { assertSameSelection, selectionKey } from '../../core/selection';
import {
  BID_BOUNDARY_FEATURE,
  getBidBoundaryView,
  readBidBoundarySelection,
  startBidBoundary,
} from '../../dev/bid-boundary';
import {
  headingPackage,
  installXmlDom,
  paragraphXml,
  parseXml,
  serializeXml,
  W,
  defaultStyles,
  boundary,
  section,
  incidentalWordParts,
  part,
} from './heading-ooxml.test-support';

function setup({
  preamble = '',
  withTable = false,
}: { preamble?: string; withTable?: boolean } = {}) {
  installXmlDom();
  const source = [
    {
      text: '第一章 项目概况',
      style: 'Normal' as BuiltInParagraphStyle,
      isListItem: false,
      tableNestingLevel: 0,
    },
    {
      text: '一、项目说明',
      style: 'Normal' as BuiltInParagraphStyle,
      isListItem: false,
      tableNestingLevel: 0,
    },
    {
      text: '（一）服务范围',
      style: 'Normal' as BuiltInParagraphStyle,
      isListItem: false,
      tableNestingLevel: 0,
    },
    {
      text: '正文内容。',
      style: 'Normal' as BuiltInParagraphStyle,
      isListItem: false,
      tableNestingLevel: 0,
    },
    {
      text: withTable ? '第四章 表格内标题' : '第四章 另一列表内标题',
      style: 'Normal' as BuiltInParagraphStyle,
      isListItem: !withTable,
      tableNestingLevel: withTable ? 1 : 0,
    },
    {
      text: '第五章 列表内标题',
      style: 'Normal' as BuiltInParagraphStyle,
      isListItem: true,
      tableNestingLevel: 0,
    },
  ].map((item) => ({
    ...item,
    properties: '',
    hasPPr: false,
    runs: undefined as string | undefined,
    styles: defaultStyles,
    suffix: boundary + section,
    packageOptions: {} as Parameters<typeof headingPackage>[1],
  }));
  const insertions: { index: number; xml: string }[] = [];
  const hooks: {
    beforeInsert?: (index: number, count: number) => void;
    afterInsert?: (index: number, count: number) => void;
    onRead?: (index: number) => void;
  } = {};
  const styleSetter = vi.fn((item: (typeof source)[number], style: BuiltInParagraphStyle) => {
    item.style = style;
    item.properties = ''; // Reproduce the legacy setter's destructive behavior.
  });
  const packageFor = (index: number) => {
    const item = source[index]!;
    return (
      preamble +
      headingPackage(paragraphXml(item.text, item.properties, item.runs, item.hasPPr), {
        ...item.packageOptions,
        styles: item.styles,
        suffix: item.suffix,
      })
    );
  };
  const paragraphs = source.map((item, index) => ({
    get text() {
      return item.text;
    },
    get styleBuiltIn() {
      return item.style;
    },
    set styleBuiltIn(style: BuiltInParagraphStyle) {
      styleSetter(item, style);
    },
    get isListItem() {
      return item.isListItem;
    },
    get tableNestingLevel() {
      return item.tableNestingLevel;
    },
    getRange: vi.fn((location: string) => {
      expect(location).toBe('Whole');
      return {
        getOoxml: vi.fn(() => {
          hooks.onRead?.(index);
          return { value: packageFor(index) };
        }),
        insertOoxml: vi.fn((xml: string, location: string) => {
          expect(location).toBe('Replace');
          const count = insertions.length + 1;
          hooks.beforeInsert?.(index, count);
          insertions.push({ index, xml });
          const paragraph = parseXml(xml).getElementsByTagNameNS(W, 'p').item(0)!;
          const properties = Array.from(paragraph.childNodes).find(
            (node) => node.nodeType === 1 && (node as Element).localName === 'pPr',
          ) as Element | undefined;
          item.hasPPr = !!properties;
          item.properties = properties
            ? Array.from(properties.childNodes).map(serializeXml).join('')
            : '';
          item.runs = Array.from(paragraph.childNodes)
            .filter((node) => node.nodeType === 1 && (node as Element).localName === 'r')
            .map(serializeXml)
            .join('');
          const id = properties
            ?.getElementsByTagNameNS(W, 'pStyle')
            .item(0)
            ?.getAttributeNS(W, 'val');
          item.style =
            id === '标题一ID'
              ? 'Heading1'
              : id === '标题二ID'
                ? 'Heading2'
                : id === '标题三ID'
                  ? 'Heading3'
                  : 'Normal';
          hooks.afterInsert?.(index, count);
        }),
      };
    }),
    load: vi.fn(),
  }));
  const collection = { items: paragraphs, load: vi.fn() };
  const extraTables: object[] = [];
  const tables = {
    get items() {
      return source.some(({ tableNestingLevel }) => tableNestingLevel > 0)
        ? [{}, ...extraTables]
        : extraTables;
    },
    load: vi.fn(),
  };
  const wordContext = {
    document: {
      body: { paragraphs: collection, tables },
      load: vi.fn(),
      changeTrackingMode: 'Off',
    },
    sync: vi.fn(async () => undefined),
  };
  const run = vi.fn(async (...args: unknown[]) => {
    const callback = args.at(-1) as (requestContext: typeof wordContext) => Promise<unknown>;
    return callback(wordContext);
  });
  vi.stubGlobal('Office', {
    context: {
      document: { url: 'https://example.test/bid.docx' },
    },
  });
  vi.stubGlobal('Word', {
    run,
    RangeLocation: { whole: 'Whole' },
    InsertLocation: { replace: 'Replace' },
  });
  const host = new OfficeAdapter('text', true);
  return {
    host,
    source,
    run,
    insertions,
    styleSetter,
    hooks,
    wordContext,
    packageFor,
    tables,
    extraTables,
    paragraphs,
  };
}

async function undoFailure(host: OfficeAdapter, receipt: ChangeReceipt): Promise<Error> {
  try {
    await host.undo(receipt);
  } catch (error) {
    if (error instanceof Error) return error;
    throw error;
  }
  throw new Error('Expected undo to reject.');
}

afterEach(() => {
  vi.unstubAllGlobals();
  vi.unstubAllEnvs();
});

describe('Office 全文标题样式', () => {
  it('DEV采集不把缺失的原生数值嵌套级补成0或记为完整；原业务返回保持不变', async () => {
    vi.stubEnv('DEV', true);
    const { host, paragraphs } = setup();
    Object.defineProperty(paragraphs[0], 'tableNestingLevel', { get: () => undefined });
    const baseline = await host.readSelection({ includeDocumentTextParagraphs: true });
    startBidBoundary(host, 'office-invalid-level', 'bid.docx', 'bid.docx');
    expect(
      await readBidBoundarySelection(host, BID_BOUNDARY_FEATURE, 'prepare', {
        includeDocumentTextParagraphs: true,
      }),
    ).toEqual(baseline);
    expect(getBidBoundaryView(host).eventCount).toBe(0);
    expect(getBidBoundaryView(host).status).toContain('原生边界未完整提供');
  });

  it('DEV BID采集绑定真实表单/prepare/preflight，原生text与数值嵌套级只读一次', async () => {
    vi.stubEnv('DEV', true);
    const { host, source, paragraphs, insertions, styleSetter } = setup({ withTable: true });
    source[0]!.text = '';
    source[1]!.text = '必须提交证明😀\r\u0007';
    source[4]!.tableNestingLevel = 2;
    const reads = paragraphs.map((paragraph) => ({
      text: vi.spyOn(paragraph, 'text', 'get'),
      level: vi.spyOn(paragraph, 'tableNestingLevel', 'get'),
    }));
    const read = vi.spyOn(host, 'readSelection');
    startBidBoundary(host, 'office-r1', 'bid.docx', 'bid.docx');
    const form = await readBidBoundarySelection(host, BID_BOUNDARY_FEATURE, 'form-entry', {
      includeDocumentTextParagraphs: true,
    });
    const runner = new TaskRunner(host, new FeatureRegistry([bidChecklist]));
    const preview = await runner.prepare(BID_BOUNDARY_FEATURE, undefined, form);
    await runner.execute(preview.id);
    expect(read).toHaveBeenCalledTimes(3);
    const events = JSON.parse(getBidBoundaryView(host).json).events;
    expect(events.map(({ stage }: { stage: string }) => stage)).toEqual([
      'form-entry',
      'prepare',
      'execute-preflight',
    ]);
    expect(events[0].snapshot).toEqual(form);
    for (const event of events) {
      expect(event.native).toMatchObject({
        host: 'office',
        paragraphCount: 6,
        documentUrl: 'https://example.test/bid.docx',
      });
      expect(event.native.paragraphs).toEqual(
        source.map(({ text, tableNestingLevel }, order) => ({ order, text, tableNestingLevel })),
      );
    }
    for (const { text, level } of reads) {
      expect(text).toHaveBeenCalledTimes(3);
      expect(level).toHaveBeenCalledTimes(3);
    }
    expect(insertions).toEqual([]);
    expect(styleSetter).not.toHaveBeenCalled();
    for (const paragraph of paragraphs) expect(paragraph.getRange).not.toHaveBeenCalled();
  });

  it('BID预览、取消与报告只读取文字和表格范围，不触发标题格式或OOXML读取', async () => {
    const { host, source, paragraphs, tables, wordContext, insertions, styleSetter } = setup({
      withTable: true,
    });
    source[4]!.text = '投标人须提供营业执照。';
    const formattingRead = vi.fn(() => {
      throw new Error('BID_MUST_NOT_READ_FORMATTING');
    });
    for (const paragraph of paragraphs) {
      Object.defineProperty(paragraph, 'styleBuiltIn', { get: formattingRead });
      Object.defineProperty(paragraph, 'isListItem', { get: formattingRead });
      paragraph.getRange.mockImplementation(formattingRead);
    }
    tables.load.mockImplementation(formattingRead);
    wordContext.document.load.mockImplementation(formattingRead);
    const before = structuredClone(source);
    const runner = new TaskRunner(host, new FeatureRegistry([bidChecklist]));

    const cancelled = await runner.prepare('document.bidChecklist');
    runner.cancel(cancelled.id);
    await expect(runner.execute(cancelled.id)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
    const prepared = await runner.prepare('document.bidChecklist');
    const result = await runner.execute(prepared.id);

    expect(result.findings).toHaveLength(1);
    expect(source).toEqual(before);
    expect(formattingRead).not.toHaveBeenCalled();
    expect(insertions).toEqual([]);
    expect(styleSetter).not.toHaveBeenCalled();
    for (const paragraph of paragraphs)
      expect(paragraph.load.mock.calls).toEqual([
        [['text', 'tableNestingLevel']],
        [['text', 'tableNestingLevel']],
        [['text', 'tableNestingLevel']],
      ]);
  });

  it.each(['text', 'table-scope', 'order'] as const)(
    'BID文字快照在%s变化后仍拒绝旧预览，且不读取OOXML',
    async (change) => {
      const { host, source, paragraphs, insertions, styleSetter } = setup();
      source[3]!.text = '投标人须提供营业执照。';
      const runner = new TaskRunner(host, new FeatureRegistry([bidChecklist]));
      const prepared = await runner.prepare('document.bidChecklist');
      if (change === 'text') source[3]!.text = '投标人须提供新的营业执照。';
      else if (change === 'table-scope') source[3]!.tableNestingLevel = 1;
      else [paragraphs[0], paragraphs[1]] = [paragraphs[1]!, paragraphs[0]!];

      await expect(runner.execute(prepared.id)).rejects.toMatchObject({ code: 'STALE_SELECTION' });

      expect(runner.history).toEqual([]);
      expect(runner.canUndo).toBe(false);
      expect(insertions).toEqual([]);
      expect(styleSetter).not.toHaveBeenCalled();
      for (const paragraph of paragraphs) expect(paragraph.getRange).not.toHaveBeenCalled();
    },
  );

  it.each(['characters', 'paragraphs'] as const)(
    'BID独立文字读取保留%s上限，超限不读取OOXML',
    async (limit) => {
      const { host, source, paragraphs } = setup();
      if (limit === 'characters') source[0]!.text = '字'.repeat(120001);
      else while (paragraphs.length <= 1500) paragraphs.push(paragraphs[0]!);

      await expect(
        host.readSelection({ includeDocumentTextParagraphs: true }),
      ).rejects.toMatchObject({ code: 'SELECTION_TOO_LARGE' });

      for (const paragraph of paragraphs) expect(paragraph.getRange).not.toHaveBeenCalled();
    },
  );

  it('同时请求正文和样式时保留完整标题证明，单独文字读取不授予样式资格', async () => {
    const { host, paragraphs } = setup();
    const styleSnapshot = await host.readSelection({ includeDocumentParagraphs: true });
    const combined = await host.readSelection({
      includeDocumentParagraphs: true,
      includeDocumentTextParagraphs: true,
    });
    expect(combined).toEqual({
      ...styleSnapshot,
      documentTextParagraphs: styleSnapshot.documentParagraphs!.map(({ index, text, inTable }) => ({
        index,
        text,
        inTable,
      })),
    });
    for (const paragraph of paragraphs) paragraph.getRange.mockClear();

    const textOnly = await host.readSelection({ includeDocumentTextParagraphs: true });

    expect(textOnly.documentTextParagraphs).toEqual(combined.documentTextParagraphs);
    expect(textOnly).not.toHaveProperty('documentParagraphs');
    expect(textOnly).not.toHaveProperty('documentStyleWriteEligibility');
    expect(textOnly).not.toHaveProperty('documentStyleReadDiagnostics');
    for (const paragraph of paragraphs) expect(paragraph.getRange).not.toHaveBeenCalled();
  });

  it('含表格的BID只读正文不依赖标题写入声明，也不读取表格结构或调用格式setter', async () => {
    const { host, source, insertions, styleSetter, tables } = setup({ withTable: true });
    source[4]!.text = '投标人须提供营业执照。';
    tables.load.mockImplementation(() => {
      throw new Error('PRIVATE_TABLE_READ_FAILURE');
    });
    host.info.capabilities = host.info.capabilities.filter(
      (capability) => capability !== 'text.documentStyles',
    );
    const registry = new FeatureRegistry([bidChecklist, normalizeDocumentStyles]);
    const runner = new TaskRunner(host, registry);
    const prepared = await runner.prepare('document.bidChecklist');
    expect(prepared.changesDocument).toBe(false);
    expect((await runner.execute(prepared.id)).findings).toHaveLength(1);
    await expect(runner.prepare('text.documentStyles')).rejects.toMatchObject({
      code: 'UNAVAILABLE',
    });
    expect(insertions).toEqual([]);
    expect(styleSetter).not.toHaveBeenCalled();
    expect(tables.load).not.toHaveBeenCalled();
  });

  it.each(['paragraph', 'empty'] as const)(
    '原生%s表格即使不提供行例外XML，全文标题应用仍整组零写入拒绝',
    async (kind) => {
      const { host, source, insertions, styleSetter, tables, extraTables } = setup({
        withTable: kind === 'paragraph',
      });
      if (kind === 'empty') extraTables.push({});
      const before = await host.readSelection({ includeDocumentParagraphs: true });
      const original = structuredClone(source);

      await expect(
        host.apply(
          { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
          before,
        ),
      ).rejects.toMatchObject({
        code: 'UNAVAILABLE',
        message: expect.stringContaining('包含表格'),
      });

      expect(source).toEqual(original);
      expect(tables.load).toHaveBeenCalledWith('items');
      expect(insertions).toEqual([]);
      expect(styleSetter).not.toHaveBeenCalled();
    },
  );

  it('已有表格文档的旧恢复凭据即使快照仍匹配，也在首次恢复写入前拒绝', async () => {
    const { host, source, insertions, styleSetter } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    const receipt = await host.apply(
      { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
      before,
    );
    source[4]!.isListItem = false;
    source[4]!.tableNestingLevel = 1;
    const current = await host.readSelection({ includeDocumentParagraphs: true });
    // Model a receipt produced by the earlier adapter which allowed table
    // documents: its saved post-apply snapshot still matches the current host.
    (host as unknown as { change: { after: SelectionSnapshot } }).change.after = current;
    const original = structuredClone(source);
    const writes = insertions.length;

    await expect(host.undo(receipt)).rejects.toMatchObject({
      code: 'UNAVAILABLE',
      message: expect.stringContaining('包含表格'),
    });

    expect(source).toEqual(original);
    expect(source[0]!.style).toBe('Heading1');
    expect(insertions).toHaveLength(writes);
    expect(styleSetter).not.toHaveBeenCalled();
  });

  it.each(['load', 'sync', 'missing', 'items'] as const)(
    '表格%s状态无法可靠读取时应用零写入拒绝，BID只读仍可用',
    async (failure) => {
      const { host, source, insertions, styleSetter, tables, wordContext } = setup();
      source[3]!.text = '投标人须提供营业执照。';
      const before = await host.readSelection({ includeDocumentParagraphs: true });
      if (failure === 'load')
        tables.load.mockImplementation(() => {
          throw new Error('PRIVATE_TABLE_READ_FAILURE');
        });
      else if (failure === 'sync')
        tables.load.mockImplementation(() => {
          wordContext.sync.mockRejectedValueOnce(new Error('PRIVATE_TABLE_READ_FAILURE'));
        });
      else if (failure === 'missing') Reflect.deleteProperty(wordContext.document.body, 'tables');
      else Object.defineProperty(tables, 'items', { get: () => undefined });

      await expect(
        host.apply(
          { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
          before,
        ),
      ).rejects.toMatchObject({
        code: 'UNAVAILABLE',
        message: expect.stringContaining('无法可靠读取全文表格状态'),
      });
      const runner = new TaskRunner(host, new FeatureRegistry([bidChecklist]));
      const prepared = await runner.prepare('document.bidChecklist');
      expect((await runner.execute(prepared.id)).findings).toHaveLength(1);
      expect(source[0]!.style).toBe('Normal');
      expect(insertions).toEqual([]);
      expect(styleSetter).not.toHaveBeenCalled();
    },
  );

  it('恢复前表格读取失败时零写入且不消耗凭据，读取恢复后可正常撤回', async () => {
    const { host, source, insertions, styleSetter, tables } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    const receipt = await host.apply(
      { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
      before,
    );
    const writes = insertions.length;
    tables.load.mockImplementationOnce(() => {
      throw new Error('PRIVATE_TABLE_READ_FAILURE');
    });

    await expect(host.undo(receipt)).rejects.toMatchObject({ code: 'UNAVAILABLE' });
    expect(insertions).toHaveLength(writes);
    expect(source[0]!.style).toBe('Heading1');
    await host.undo(receipt);
    expect(await host.readSelection({ includeDocumentParagraphs: true })).toEqual(before);
    expect(insertions).toHaveLength(writes + 1);
    expect(styleSetter).not.toHaveBeenCalled();
  });

  it('DEV 拒绝原因使用同次读取，仅含 index 与固定枚举且不改变 revision 或比较', async () => {
    const { host, source, hooks, insertions, wordContext } = setup();
    source[0]!.suffix = boundary.replace('77777777', '88888888') + section;
    const reads: number[] = [];
    hooks.onRead = (index) => reads.push(index);
    vi.stubEnv('DEV', false);
    const production = await host.readSelection({ includeDocumentParagraphs: true });
    expect(production).not.toHaveProperty('documentStyleReadDiagnostics');
    const syncs = wordContext.sync.mock.calls.length;
    reads.length = 0;

    vi.stubEnv('DEV', true);
    const development = await host.readSelection({ includeDocumentParagraphs: true });
    expect(reads).toEqual([0, 1, 2, 3]);
    expect(wordContext.sync.mock.calls.length).toBe(syncs * 2);
    expect(development.documentStyleReadDiagnostics).toEqual([
      { index: 0, reason: 'body-boundary-text-id' },
    ]);
    expect(structuredClone(development).documentStyleReadDiagnostics).toEqual(
      development.documentStyleReadDiagnostics,
    );
    expect(development.revision).toBe(production.revision);
    expect(production.documentStyleWriteEligibility).toEqual(
      [1, 2, 3].map((index) => ({ index, styles: ['Heading1', 'Heading2', 'Heading3'] })),
    );
    expect(development.documentStyleWriteEligibility).toEqual(
      production.documentStyleWriteEligibility,
    );
    expect(structuredClone(development).documentStyleWriteEligibility).toEqual(
      development.documentStyleWriteEligibility,
    );
    expect(selectionKey(development)).toBe(selectionKey(production));
    expect(() => assertSameSelection(production, development)).not.toThrow();
    expect(insertions).toEqual([]);
  });

  it.each([true, false])(
    'DEV=%s 候选已是 context 时 prepare 整组拒绝，不因随后变为可写而提供确认',
    async (dev) => {
      vi.stubEnv('DEV', dev);
      const { host, source, hooks, insertions, styleSetter } = setup();
      source[2]!.suffix =
        boundary.replace('w:rsidRDefault="00C55FD4"', 'w:rsidRDefault="12345678"') + section;
      const reads: number[] = [];
      hooks.onRead = (index) => reads.push(index);
      const apply = vi.spyOn(host, 'apply');
      const runner = new TaskRunner(host, new FeatureRegistry([normalizeDocumentStyles]));

      await expect(runner.prepare('text.documentStyles')).rejects.toMatchObject({
        code: 'UNAVAILABLE',
      });
      source[2]!.suffix = boundary + section;

      expect(reads).toEqual([0, 1, 2, 3]);
      expect(apply).not.toHaveBeenCalled();
      expect(insertions).toEqual([]);
      expect(styleSetter).not.toHaveBeenCalled();
      expect(source.every(({ style }) => style === 'Normal')).toBe(true);
      expect(runner.history).toEqual([]);
      expect(runner.canUndo).toBe(false);
    },
  );

  it.each([true, false])(
    'DEV=%s 有效 preview 后迁入 context，runner 仍以 stale 拒绝且零写入',
    async (dev) => {
      vi.stubEnv('DEV', dev);
      const { host, source, hooks, insertions, styleSetter } = setup();
      const invalid =
        boundary.replace('w:rsidRDefault="00C55FD4"', 'w:rsidRDefault="12345678"') + section;
      const reads: number[] = [];
      hooks.onRead = (index) => reads.push(index);
      const runner = new TaskRunner(host, new FeatureRegistry([normalizeDocumentStyles]));
      const prepared = await runner.prepare('text.documentStyles');
      expect(reads).toEqual([0, 1, 2, 3]);
      source[0]!.suffix = invalid;
      reads.length = 0;

      let failure: unknown;
      try {
        await runner.execute(prepared.id);
      } catch (error) {
        failure = error;
      }
      expect(failure).toMatchObject({ code: 'STALE_SELECTION' });
      const message = (failure as Error).message;
      if (dev) {
        const diagnostic = JSON.parse(message.split(' [DEV heading-selection ')[1]!.slice(0, -1));
        expect(diagnostic).toMatchObject({
          phase: 'runner-pre-execute',
          firstProof: {
            source: 'xml',
            index: 0,
            contextSummary: {
              side: 'actual',
              expectedRejectionReason: null,
              actualRejectionReason: 'body-boundary-session-ids',
            },
          },
        });
      } else expect(message).toBe('文件内容或选中范围变了，请重新预览后再操作。');
      expect(message).not.toMatch(/第一章|00C55FD4|12345678|rsidRDefault|<w:/u);
      expect(reads).toEqual([0, 1, 2, 3]);
      expect(insertions).toEqual([]);
      expect(styleSetter).not.toHaveBeenCalled();
    },
  );

  it.each([true, false])('DEV=%s 同次 XML 缺少目标样式定义时 prepare 整组零写入', async (dev) => {
    vi.stubEnv('DEV', dev);
    const { host, source, insertions, styleSetter } = setup();
    source[2]!.styles = defaultStyles.replace(
      'w:styleId="标题二ID"',
      'w:styleId="标题二ID" w:customStyle="1"',
    );
    const snapshot = await host.readSelection({ includeDocumentParagraphs: true });
    expect(
      snapshot.documentStyleWriteEligibility?.find(({ index }) => index === 2)?.styles,
    ).toEqual(['Heading1', 'Heading3']);
    const apply = vi.spyOn(host, 'apply');
    const runner = new TaskRunner(host, new FeatureRegistry([normalizeDocumentStyles]));

    await expect(runner.prepare('text.documentStyles')).rejects.toMatchObject({
      code: 'UNAVAILABLE',
    });
    expect(apply).not.toHaveBeenCalled();
    expect(insertions).toEqual([]);
    expect(styleSetter).not.toHaveBeenCalled();
    expect(source.every(({ style }) => style === 'Normal')).toBe(true);
    expect(runner.history).toEqual([]);
  });

  it('仅按确认计划给安全候选套用内置标题，并能冲突安全恢复', async () => {
    const { host, source, run } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    const plan = {
      type: 'text.documentStyles' as const,
      assignments: [
        { paragraphIndex: 0, style: 'Heading1' as const },
        { paragraphIndex: 1, style: 'Heading1' as const },
        { paragraphIndex: 2, style: 'Heading2' as const },
      ],
    };

    const receipt = await host.apply(plan, before);

    expect(receipt.canUndo).toBe(true);
    expect(source.map(({ style }) => style)).toEqual([
      'Heading1',
      'Heading1',
      'Heading2',
      'Normal',
      'Normal',
      'Normal',
    ]);
    const after = await host.readSelection({ includeDocumentParagraphs: true });
    expect(after.documentStyleWriteEligibility).toEqual(before.documentStyleWriteEligibility);
    await host.undo(receipt);
    expect(await host.readSelection({ includeDocumentParagraphs: true })).toEqual(before);
    expect(source.every(({ style }) => style === 'Normal')).toBe(true);
    expect(run).toHaveBeenCalled();
  });

  it('确认前正文变化时拒绝写入', async () => {
    const { host, source } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    source[0]!.text = '第一章 新内容';

    await expect(
      host.apply(
        { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
        before,
      ),
    ).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(source[0]!.style).toBe('Normal');
  });

  it('有后续全文修改时拒绝恢复，不覆盖新内容', async () => {
    const { host, source } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    const receipt = await host.apply(
      { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
      before,
    );
    source[3]!.text = '用户后来编辑的正文。';

    await expect(host.undo(receipt)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(source[0]!.style).toBe('Heading1');
    expect(source[3]!.text).toBe('用户后来编辑的正文。');
  });

  it('分页、混合字符格式和段落直接格式在应用及恢复后完整保留，不调用破坏性样式 setter', async () => {
    const { host, source, styleSetter, packageFor, insertions } = setup();
    const properties =
      '<w:pageBreakBefore/><w:keepNext/><w:spacing w:line="360" w:lineRule="auto"/><w:ind w:firstLine="420"/>';
    source[0]!.properties = properties;
    source[0]!.hasPPr = true;
    source[0]!.runs =
      '<w:r><w:rPr><w:b/><w:sz w:val="30"/></w:rPr><w:t>第一章 </w:t></w:r><w:r><w:rPr><w:i/><w:color w:val="123456"/></w:rPr><w:t>项目概况</w:t></w:r>';
    const original = packageFor(0);
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    const receipt = await host.apply(
      { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
      before,
    );
    expect(source[0]!.style).toBe('Heading1');
    expect(source[0]!.properties).toContain('pageBreakBefore');
    expect(source[0]!.runs).toContain('w:val="123456"');
    await host.undo(receipt);
    const { inspectHeadingOoxml } = await import('./heading-ooxml');
    expect(inspectHeadingOoxml(packageFor(0)).fingerprint).toBe(
      inspectHeadingOoxml(original).fingerprint,
    );
    expect(inspectHeadingOoxml(packageFor(0)).origin).toEqual(inspectHeadingOoxml(original).origin);
    expect(styleSetter).not.toHaveBeenCalled();
    expect(insertions).toHaveLength(2);
  });

  it.each([0, 1, 3])(
    '首、中、末安全目标只替换 Whole 范围，写入载体不重放节或改动邻段：%i',
    async (index) => {
      const { host, source, insertions } = setup();
      source[index]!.suffix = boundary + section;
      const original = source.map((item) => ({ ...item }));
      const before = await host.readSelection({ includeDocumentParagraphs: true });
      const receipt = await host.apply(
        {
          type: 'text.documentStyles',
          assignments: [{ paragraphIndex: index, style: 'Heading1' }],
        },
        before,
      );
      await host.undo(receipt);
      expect(
        insertions.every(({ xml }) => {
          const body = parseXml(xml).getElementsByTagNameNS(W, 'body').item(0)!;
          return (
            body.getElementsByTagNameNS(W, 'p').length === 2 &&
            body.getElementsByTagNameNS(W, 'sectPr').length === 0
          );
        }),
      ).toBe(true);
      expect(source).toHaveLength(6);
      expect(source.every(({ style }) => style === 'Normal')).toBe(true);
      expect(source.filter((_item, itemIndex) => itemIndex !== index)).toEqual(
        original.filter((_item, itemIndex) => itemIndex !== index),
      );
    },
  );

  it('相邻目标及真正末段在 mock 载体合并后保持段落数，应用和恢复保留各自格式', async () => {
    const { host, source, insertions, styleSetter } = setup();
    source[5]!.isListItem = false;
    source[5]!.hasPPr = true;
    source[5]!.properties = '<w:pageBreakBefore/><w:spacing w:before="180"/>';
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    const receipt = await host.apply(
      {
        type: 'text.documentStyles',
        assignments: [
          { paragraphIndex: 0, style: 'Heading1' },
          { paragraphIndex: 1, style: 'Heading2' },
          { paragraphIndex: 5, style: 'Heading3' },
        ],
      },
      before,
    );
    expect(source).toHaveLength(6);
    expect(source[5]!.style).toBe('Heading3');
    expect(source[5]!.properties).toContain('pageBreakBefore');
    await host.undo(receipt);
    expect(await host.readSelection({ includeDocumentParagraphs: true })).toEqual(before);
    expect(insertions.map(({ index }) => index)).toEqual([0, 1, 5, 0, 1, 5]);
    expect(styleSetter).not.toHaveBeenCalled();
  });

  it.each([
    '',
    '<w:p/>' + section,
    boundary.replace('77777777', '00000000') + section,
    boundary.replace('/>', '><w:pPr/></w:p>') + section,
  ])('后续目标缺失或伪造载体时全组预检零写拒绝：%s', async (suffix) => {
    const { host, source, insertions, styleSetter } = setup();
    source[1]!.suffix = suffix;
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    await expect(
      host.apply(
        {
          type: 'text.documentStyles',
          assignments: [
            { paragraphIndex: 0, style: 'Heading1' },
            { paragraphIndex: 1, style: 'Heading2' },
          ],
        },
        before,
      ),
    ).rejects.toMatchObject({ code: 'UNAVAILABLE' });
    expect(insertions).toHaveLength(0);
    expect(source[0]!.style).toBe('Normal');
    expect(styleSetter).not.toHaveBeenCalled();
  });

  it('写前重新取包丢失载体时拒绝，不把预检包当实时写入依据', async () => {
    const { host, source, hooks, insertions } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    let reads = 0;
    hooks.onRead = (index) => {
      if (index === 0 && ++reads === 2) source[0]!.suffix = '';
    };
    await expect(
      host.apply(
        { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
        before,
      ),
    ).rejects.toMatchObject({ code: 'INVALID_PLAN' });
    expect(insertions).toHaveLength(0);
    expect(source[0]!.style).toBe('Normal');
  });

  it('恢复预检发现后续目标不再有载体时全组零写，保留已应用样式', async () => {
    const { host, source, insertions } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    const receipt = await host.apply(
      {
        type: 'text.documentStyles',
        assignments: [
          { paragraphIndex: 0, style: 'Heading1' },
          { paragraphIndex: 1, style: 'Heading2' },
        ],
      },
      before,
    );
    source[1]!.suffix = '';
    await expect(host.undo(receipt)).rejects.toMatchObject({ code: 'UNAVAILABLE' });
    expect(insertions).toHaveLength(2);
    expect(source[0]!.style).toBe('Heading1');
    expect(source[1]!.style).toBe('Heading2');
  });

  it('宿主把载体保留为真实空段时最终计数拒绝，不清理任何段或发成功凭证', async () => {
    const { host, source, hooks, insertions, wordContext } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    hooks.afterInsert = () => {
      const carrier = { ...source[3]!, text: '', runs: undefined };
      source.push(carrier);
      wordContext.document.body.paragraphs.items.push({
        ...wordContext.document.body.paragraphs.items[3]!,
        text: '',
      });
    };
    await expect(
      host.apply(
        { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
        before,
      ),
    ).rejects.toMatchObject({ code: 'INVALID_PLAN' });
    expect(insertions).toHaveLength(1);
    expect(source).toHaveLength(7);
    expect(wordContext.document.body.paragraphs.items).toHaveLength(7);
    await expect(host.undo({ token: 'unknown', canUndo: true, message: '' })).rejects.toMatchObject(
      { code: 'EXPIRED_TASK' },
    );
  });

  it('载体写入若改变原有下一目标，重取比较立即停止，不继续替换错误段落', async () => {
    const { host, source, hooks, insertions } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    hooks.afterInsert = () => {
      source[1]!.text = '';
    };
    await expect(
      host.apply(
        {
          type: 'text.documentStyles',
          assignments: [
            { paragraphIndex: 0, style: 'Heading1' },
            { paragraphIndex: 1, style: 'Heading2' },
          ],
        },
        before,
      ),
    ).rejects.toMatchObject({ code: 'INVALID_PLAN' });
    expect(insertions).toHaveLength(1);
    expect(source[1]!.style).toBe('Normal');
    await expect(host.undo({ token: 'unknown', canUndo: true, message: '' })).rejects.toMatchObject(
      { code: 'EXPIRED_TASK' },
    );
  });

  it('确认前只有直接格式变化也会拒绝，零写入', async () => {
    const { host, source, insertions } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    source[0]!.hasPPr = true;
    source[0]!.properties = '<w:pageBreakBefore/>';
    await expect(
      host.apply(
        { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
        before,
      ),
    ).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(insertions).toHaveLength(0);
  });

  it('恢复前只有直接格式变化也会拒绝，不覆盖用户新格式', async () => {
    const { host, source, insertions } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    const receipt = await host.apply(
      { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
      before,
    );
    source[0]!.properties += '<w:pageBreakBefore/>';
    await expect(host.undo(receipt)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(source[0]!.properties).toContain('pageBreakBefore');
    expect(insertions).toHaveLength(1);
  });

  it('所有目标先预检；后面的目标缺少安全样式时第一段也不写入', async () => {
    const { host, source, insertions } = setup();
    source[1]!.styles = defaultStyles.replace(
      'w:styleId="标题二ID"',
      'w:styleId="标题二ID" w:customStyle="1"',
    );
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    await expect(
      host.apply(
        {
          type: 'text.documentStyles',
          assignments: [
            { paragraphIndex: 0, style: 'Heading1' },
            { paragraphIndex: 1, style: 'Heading2' },
          ],
        },
        before,
      ),
    ).rejects.toMatchObject({ code: 'UNAVAILABLE' });
    expect(insertions).toHaveLength(0);
    expect(source[0]!.style).toBe('Normal');
  });

  it('复杂正文仍可供 BID 只读提取，不阻断其他安全标题的应用与恢复', async () => {
    const { host, source, insertions, styleSetter } = setup();
    source[3]!.text = '投标人须提供营业执照。';
    source[3]!.runs =
      '<w:r><w:t>投标人须提供营业执照。</w:t><w:fldChar w:fldCharType="begin"/></w:r><w:bookmarkStart w:id="1" w:name="anchor"/><w:commentRangeStart w:id="2"/>';
    const snapshot = await host.readSelection({ includeDocumentParagraphs: true });
    const textSnapshot = await host.readSelection({ includeDocumentTextParagraphs: true });
    expect(textSnapshot.documentTextParagraphs?.[3]?.text).toBe('投标人须提供营业执照。');
    expect(textSnapshot.documentParagraphs).toBeUndefined();
    expect(textSnapshot.documentStyleWriteEligibility).toBeUndefined();
    expect(textSnapshot.documentStyleReadDiagnostics).toBeUndefined();
    const result = await bidChecklist.prepare(textSnapshot);
    expect(result.plan.type).toBe('report');
    expect(result.summary).toContain('1 条');
    expect(snapshot.documentStyleWriteEligibility?.some(({ index }) => index === 3)).toBe(false);
    const preview = normalizeDocumentStyles.prepare(snapshot);
    expect(preview.plan.type).toBe('text.documentStyles');
    expect(preview.confirmLabel).toBe('确认统一标题样式');
    const complex = source[3]!.runs;
    const receipt = await host.apply(
      { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
      snapshot,
    );
    expect(source[3]!.runs).toBe(complex);
    await host.undo(receipt);
    expect(source[3]!.runs).toBe(complex);
    expect(insertions).toHaveLength(2);
    expect(styleSetter).not.toHaveBeenCalled();
  });

  it('标准 Word PI 下仍能保留复杂正文和附带部件，应用与恢复安全标题', async () => {
    const preamble =
      '<?xml version="1.0" encoding="UTF-8"?>\r\n<?mso-application progid="Word.Document"?>';
    const { host, source, insertions, styleSetter, packageFor } = setup({ preamble });
    for (const item of source) item.packageOptions = incidentalWordParts;
    source[0]!.hasPPr = true;
    source[0]!.properties = '<w:pageBreakBefore/><w:spacing w:before="180"/>';
    source[0]!.runs =
      '<w:r><w:rPr><w:b/></w:rPr><w:t>第一章 </w:t></w:r><w:r><w:t>项目概况</w:t></w:r>';
    source[3]!.runs =
      '<w:r><w:t>正文内容。</w:t><w:fldChar w:fldCharType="begin"/></w:r><w:bookmarkStart w:id="1" w:name="anchor"/><w:commentRangeStart w:id="2"/>';
    const complex = packageFor(3);
    const snapshot = await host.readSelection({ includeDocumentParagraphs: true });
    const receipt = await host.apply(
      { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
      snapshot,
    );
    expect(receipt.canUndo).toBe(true);
    expect(source[0]!.style).toBe('Heading1');
    expect(packageFor(3)).toBe(complex);
    await host.undo(receipt);
    expect(await host.readSelection({ includeDocumentParagraphs: true })).toEqual(snapshot);
    expect(packageFor(3)).toBe(complex);
    expect(insertions).toHaveLength(2);
    for (const insertion of insertions)
      expect(insertion.xml.match(/<\?mso-application progid="Word\.Document"\?>/gu)).toHaveLength(
        1,
      );
    expect(styleSetter).not.toHaveBeenCalled();
  });

  it('每次读取 settings 与 sectPr 会话值漂移仍可稳定预览、严格应用和恢复，复杂上下文保持只读', async () => {
    const { host, source, hooks, insertions, styleSetter } = setup({
      preamble: '<?mso-application progid="Word.Document"?>',
    });
    source[3]!.runs =
      '<w:r><w:t>正文内容。</w:t><w:fldChar w:fldCharType="begin"/></w:r><w:bookmarkStart w:id="1" w:name="anchor"/><w:commentRangeStart w:id="2"/>';
    const complex = source[3]!.runs;
    let reads = 0;
    hooks.onRead = (index) => {
      reads += 1;
      if (index === 3)
        source[index]!.suffix =
          `<w:sectPr w:rsidSect="${reads.toString(16).padStart(8, '0')}"><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440"/></w:sectPr>`;
      source[index]!.packageOptions = {
        ...incidentalWordParts,
        extraParts:
          incidentalWordParts.extraParts +
          part(
            '/word/settings.xml',
            `<w:settings><w:rsids><w:rsidRoot w:val="00000001"/><w:rsid w:val="${reads.toString(16).padStart(8, '0')}"/></w:rsids><w:zoom w:percent="100"/></w:settings>`,
          ),
      };
    };
    const snapshot = await host.readSelection({ includeDocumentParagraphs: true });
    const repeated = await host.readSelection({ includeDocumentParagraphs: true });
    expect(repeated).toEqual(snapshot);
    const receipt = await host.apply(
      {
        type: 'text.documentStyles',
        assignments: [
          { paragraphIndex: 0, style: 'Heading1' },
          { paragraphIndex: 1, style: 'Heading2' },
        ],
      },
      snapshot,
    );
    expect(receipt.canUndo).toBe(true);
    expect(source[0]!.style).toBe('Heading1');
    expect(source[1]!.style).toBe('Heading2');
    expect(source[3]!.runs).toBe(complex);
    await host.undo(receipt);
    expect(await host.readSelection({ includeDocumentParagraphs: true })).toEqual(snapshot);
    expect(source[3]!.runs).toBe(complex);
    expect(insertions).toHaveLength(4);
    expect(insertions.every(({ index }) => index < 2)).toBe(true);
    expect(styleSetter).not.toHaveBeenCalled();
    expect(reads).toBeGreaterThan(8);
    const sessionValues = insertions.map(({ xml }) =>
      parseXml(xml).getElementsByTagNameNS(W, 'rsid').item(0)!.getAttributeNS(W, 'val'),
    );
    expect(new Set(sessionValues).size).toBe(insertions.length);
    expect(sessionValues.every((value) => /^[a-f0-9]{8}$/u.test(value!))).toBe(true);
  });

  it('runner 首次预览与确认每次合法 rsid 数量增长仍可直接成功并安全恢复，预览零写入', async () => {
    const { host, source, hooks, insertions, styleSetter } = setup();
    source[3]!.runs =
      '<w:r><w:t>正文内容。</w:t><w:fldChar w:fldCharType="begin"/></w:r><w:bookmarkStart w:id="1" w:name="anchor"/>';
    let reads = 0;
    hooks.onRead = (index) => {
      reads += 1;
      const records = Array.from(
        { length: reads },
        (_, offset) => `<w:rsid w:val="${(offset + 2).toString(16).padStart(8, '0')}"/>`,
      ).join('');
      source[index]!.packageOptions = {
        extraParts: part(
          '/word/settings.xml',
          `<w:settings><w:rsids><w:rsidRoot w:val="00000001"/>${records}</w:rsids><w:zoom w:percent="100"/></w:settings>`,
        ),
      };
    };
    const runner = new TaskRunner(host, new FeatureRegistry([normalizeDocumentStyles]));
    const preview = await runner.prepare('text.documentStyles');
    expect(insertions).toHaveLength(0);
    expect(styleSetter).not.toHaveBeenCalled();
    const result = await runner.execute(preview.id);
    expect(result.canUndo).toBe(true);
    expect(source.slice(0, 3).map(({ style }) => style)).toEqual([
      'Heading1',
      'Heading1',
      'Heading2',
    ]);
    expect(insertions).toHaveLength(3);
    await runner.undo();
    expect(source.every(({ style }) => style === 'Normal')).toBe(true);
    expect(insertions).toHaveLength(6);
    expect(insertions.every(({ index }) => index < 3)).toBe(true);
    expect(reads).toBeGreaterThan(20);
    expect(styleSetter).not.toHaveBeenCalled();
  });

  it.each(['writable', 'context'] as const)(
    '原生确认或恢复前插入默认 100% zoom 时 %s 首次确认与恢复成功，原设置载荷保留',
    async (kind) => {
      for (const phase of ['confirm', 'undo'] as const) {
        const { host, source, insertions, packageFor, styleSetter } = setup();
        if (kind === 'context')
          source[3]!.runs = '<w:r><w:t>正文内容。</w:t><w:fldChar w:fldCharType="begin"/></w:r>';
        const settings = (zoom: string) => ({
          extraParts: part(
            '/word/settings.xml',
            `<w:settings><w:view w:val="web"/>${zoom}<w:proofState w:spelling="clean"/></w:settings>`,
          ),
        });
        for (const item of source) item.packageOptions = settings('');
        const before = await host.readSelection({ includeDocumentParagraphs: true });
        const runner = new TaskRunner(host, new FeatureRegistry([normalizeDocumentStyles]));
        const preview = await runner.prepare('text.documentStyles');
        expect(insertions).toHaveLength(0);
        if (phase === 'confirm')
          for (const item of source) item.packageOptions = settings('<w:zoom w:percent="100"/>');
        const result = await runner.execute(preview.id);
        expect(result.canUndo).toBe(true);
        expect(source.slice(0, 3).map(({ style }) => style)).toEqual([
          'Heading1',
          'Heading1',
          'Heading2',
        ]);
        expect(insertions).toHaveLength(3);
        expect(insertions.every(({ xml }) => xml.includes('<w:zoom w:percent="100"/>'))).toBe(
          phase === 'confirm',
        );
        if (phase === 'undo')
          for (const item of source) item.packageOptions = settings('<w:zoom w:percent="100"/>');
        const savedContext = packageFor(3);
        await runner.undo();
        expect(source.every(({ style }) => style === 'Normal')).toBe(true);
        expect(await host.readSelection({ includeDocumentParagraphs: true })).toEqual(before);
        expect(packageFor(3)).toBe(savedContext);
        expect(insertions).toHaveLength(6);
        expect(insertions.every(({ index }) => index < 3)).toBe(true);
        for (const { xml } of insertions.slice(3))
          expect(serializeXml(parseXml(xml).getElementsByTagNameNS(W, 'settings').item(0)!)).toBe(
            serializeXml(parseXml(savedContext).getElementsByTagNameNS(W, 'settings').item(0)!),
          );
        expect(styleSetter).not.toHaveBeenCalled();
      }
    },
  );

  it.each(['writable', 'context'] as const)(
    '默认 zoom 归一仍拒绝 %s 的实际设置和异常 zoom 漂移，确认与恢复前零新增写入',
    async (kind) => {
      const zoom = '<w:zoom w:percent="100"/>';
      const settings = `<w:settings><w:view w:val="web"/>${zoom}<w:proofState w:spelling="clean"/></w:settings>`;
      for (const changed of [
        settings.replace('w:val="web"', 'w:val="print"'),
        settings.replace('w:percent="100"', 'w:percent="90"'),
        settings.replace(zoom, '<w:zoom w:percent="100" w:val="none"/>'),
        settings.replace(zoom, '<w:zoom percent="100"/>'),
        settings.replace(zoom, zoom + zoom),
        settings.replace(zoom, `<w:compat>${zoom}</w:compat>`),
        settings.replace('w:spelling="clean"', 'w:spelling="dirty"'),
      ]) {
        const { host, source, insertions, packageFor } = setup();
        if (kind === 'context')
          source[3]!.runs = '<w:r><w:t>正文内容。</w:t><w:fldChar w:fldCharType="begin"/></w:r>';
        const original = {
          extraParts: part('/word/settings.xml', settings.replace(zoom, '')),
        };
        const drift = { extraParts: part('/word/settings.xml', changed) };
        source[3]!.packageOptions = original;
        const before = await host.readSelection({ includeDocumentParagraphs: true });
        const plan = {
          type: 'text.documentStyles' as const,
          assignments: [{ paragraphIndex: 0, style: 'Heading1' as const }],
        };
        source[3]!.packageOptions = drift;
        await expect(host.apply(plan, before)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
        expect(insertions).toHaveLength(0);
        source[3]!.packageOptions = original;
        const receipt = await host.apply(plan, before);
        source[3]!.packageOptions = drift;
        const savedContext = packageFor(3);
        await expect(host.undo(receipt)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
        expect(insertions).toHaveLength(1);
        expect(source[0]!.style).toBe('Heading1');
        expect(packageFor(3)).toBe(savedContext);
      }
    },
  );

  it.each(['writable', 'context'] as const)(
    '合法 rsid 数量增长不会掩盖 %s 的畸形集合、根值或真实设置变化，应用及恢复前零新增写入',
    async (kind) => {
      const cases = [
        (xml: string) => xml.replace('w:val="00000001"', 'w:val="00000009"'),
        (xml: string) => xml.replace('<w:rsids>', '<w:rsids w:extra="1">'),
        (xml: string) =>
          xml.replace('<w:rsid w:val="12345678"', '<w:rsid w:extra="1" w:val="12345678"'),
        (xml: string) => xml.replace('</w:rsids>', '<w:other/></w:rsids>'),
        (xml: string) => xml.replace('12345678', 'invalid'),
        (xml: string) => xml.replace('</w:rsids>', '<w:rsid w:val="ABCDEF01"/></w:rsids>'),
        (xml: string) => xml.replace('w:percent="100"', 'w:percent="90"'),
      ];
      for (const mutate of cases) {
        const { host, source, insertions } = setup();
        if (kind === 'context')
          source[3]!.runs = '<w:r><w:t>正文内容。</w:t><w:fldChar w:fldCharType="begin"/></w:r>';
        const settings =
          '<w:settings><w:rsids><w:rsidRoot w:val="00000001"/><w:rsid w:val="12345678"/></w:rsids><w:zoom w:percent="100"/></w:settings>';
        const original = { extraParts: part('/word/settings.xml', settings) };
        const changed = {
          extraParts: part(
            '/word/settings.xml',
            mutate(settings.replace('</w:rsids>', '<w:rsid w:val="ABCDEF01"/></w:rsids>')),
          ),
        };
        source[3]!.packageOptions = original;
        const before = await host.readSelection({ includeDocumentParagraphs: true });
        const plan = {
          type: 'text.documentStyles' as const,
          assignments: [{ paragraphIndex: 0, style: 'Heading1' as const }],
        };
        source[3]!.packageOptions = changed;
        await expect(host.apply(plan, before)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
        expect(insertions).toHaveLength(0);
        source[3]!.packageOptions = original;
        const receipt = await host.apply(plan, before);
        source[3]!.packageOptions = changed;
        await expect(host.undo(receipt)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
        expect(insertions).toHaveLength(1);
        expect(source[0]!.style).toBe('Heading1');
        expect(source[3]!.packageOptions).toEqual(changed);
      }
    },
  );

  it.each([
    [
      '异常会话值',
      (xml: string) => xml.replace(/w:rsidSect="[a-f0-9]{8}"/u, 'w:rsidSect="bad"'),
      'w:rsidSect="bad"',
    ],
    ['纸张宽度', (xml: string) => xml.replace('w:w="11906"', 'w:w="12240"'), 'w:w="12240"'],
    ['页边距', (xml: string) => xml.replace('w:top="1440"', 'w:top="1200"'), 'w:top="1200"'],
    ['分节属性', (xml: string) => xml.replace('<w:sectPr ', '<w:sectPr w:bidi="1" '), 'w:bidi="1"'],
  ] as const)(
    '节会话漂移不掩盖上下文的%s变化，应用与恢复仍安全拒绝',
    async (_name, change, expected) => {
      const { host, source, hooks, insertions } = setup();
      source[3]!.runs =
        '<w:r><w:t>正文内容。</w:t><w:fldChar w:fldCharType="begin"/></w:r><w:bookmarkStart w:id="1" w:name="anchor"/>';
      let reads = 0;
      let mutated = false;
      hooks.onRead = (index) => {
        if (index !== 3) return;
        reads += 1;
        const suffix = `<w:sectPr w:rsidSect="${reads.toString(16).padStart(8, '0')}"><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440"/></w:sectPr>`;
        source[index]!.suffix = mutated ? change(suffix) : suffix;
      };
      const snapshot = await host.readSelection({ includeDocumentParagraphs: true });
      const plan = {
        type: 'text.documentStyles' as const,
        assignments: [{ paragraphIndex: 0, style: 'Heading1' as const }],
      };
      mutated = true;
      await expect(host.apply(plan, snapshot)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
      expect(insertions).toHaveLength(0);
      mutated = false;
      const receipt = await host.apply(plan, snapshot);
      expect(insertions).toHaveLength(1);
      mutated = true;
      await expect(host.undo(receipt)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
      expect(insertions).toHaveLength(1);
      expect(source[0]!.style).toBe('Heading1');
      expect(source[3]!.suffix).toContain(expected);
    },
  );

  it.each(['writable', 'context'] as const)(
    '会话值漂移不掩盖 %s 的真实设置变化，确认前零写拒绝且恢复前保留用户变化',
    async (kind) => {
      const { host, source, hooks, insertions } = setup();
      const index = kind === 'writable' ? 0 : 3;
      if (kind === 'context')
        source[index]!.runs = '<w:r><w:t>正文内容。</w:t><w:fldChar w:fldCharType="begin"/></w:r>';
      let reads = 0;
      let zoom = 100;
      hooks.onRead = (readIndex) => {
        reads += 1;
        source[readIndex]!.packageOptions = {
          extraParts: part(
            '/word/settings.xml',
            `<w:settings><w:rsids><w:rsid w:val="${reads.toString(16).padStart(8, '0')}"/></w:rsids><w:zoom w:percent="${readIndex === index ? zoom : 100}"/></w:settings>`,
          ),
        };
      };
      const snapshot = await host.readSelection({ includeDocumentParagraphs: true });
      const plan = {
        type: 'text.documentStyles' as const,
        assignments: [{ paragraphIndex: 0, style: 'Heading1' as const }],
      };
      zoom = 90;
      await expect(host.apply(plan, snapshot)).rejects.toMatchObject({
        code: 'STALE_SELECTION',
      });
      expect(insertions).toHaveLength(0);
      zoom = 100;
      const receipt = await host.apply(plan, snapshot);
      expect(insertions).toHaveLength(1);
      zoom = 80;
      await expect(host.undo(receipt)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
      expect(insertions).toHaveLength(1);
      expect(source[0]!.style).toBe('Heading1');
      expect(source[index]!.packageOptions?.extraParts).toContain('w:percent="80"');
    },
  );

  it('会话值漂移时附带部件变化仍在确认前零写拒绝', async () => {
    const { host, source, hooks, insertions } = setup();
    let reads = 0;
    let width = '350';
    hooks.onRead = (index) => {
      reads += 1;
      source[index]!.packageOptions = {
        ...incidentalWordParts,
        extraParts:
          incidentalWordParts.extraParts.replace('width="350"', `width="${width}"`) +
          part(
            '/word/settings.xml',
            `<w:settings><w:rsids><w:rsid w:val="${reads.toString(16).padStart(8, '0')}"/></w:rsids></w:settings>`,
          ),
      };
    };
    const snapshot = await host.readSelection({ includeDocumentParagraphs: true });
    width = '351';
    await expect(
      host.apply(
        { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
        snapshot,
      ),
    ).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(insertions).toHaveLength(0);
  });

  it.each([
    '<?mso-application progid="Word.Document"?><?mso-application progid="Word.Document"?>',
    '<?mso-application progid="Word.Document"?><?unsafe instruction?>',
  ])('异常 PI 不阻断只读正文提取，但全文标题始终首写前拒绝：%s', async (preamble) => {
    const { host, source, insertions, styleSetter } = setup({ preamble });
    const original = source.map((item) => ({ ...item }));
    const snapshot = await host.readSelection({ includeDocumentParagraphs: true });
    expect(snapshot.documentParagraphs?.map(({ text }) => text)).toEqual(
      source.map(({ text }) => text),
    );
    await expect(
      host.apply(
        {
          type: 'text.documentStyles',
          assignments: [
            { paragraphIndex: 0, style: 'Heading1' },
            { paragraphIndex: 1, style: 'Heading2' },
          ],
        },
        snapshot,
      ),
    ).rejects.toMatchObject({ code: 'UNAVAILABLE' });
    expect(insertions).toHaveLength(0);
    expect(styleSetter).not.toHaveBeenCalled();
    expect(source).toEqual(original);
  });

  it('所有目标预检仍拒绝含脚注引用的后续目标，首目标也不写', async () => {
    const { host, source, insertions } = setup();
    source[1]!.runs = '<w:r><w:t>一、项目说明</w:t><w:footnoteReference w:id="1"/></w:r>';
    const snapshot = await host.readSelection({ includeDocumentParagraphs: true });
    await expect(
      host.apply(
        {
          type: 'text.documentStyles',
          assignments: [
            { paragraphIndex: 0, style: 'Heading1' },
            { paragraphIndex: 1, style: 'Heading2' },
          ],
        },
        snapshot,
      ),
    ).rejects.toMatchObject({ code: 'UNAVAILABLE' });
    expect(insertions).toHaveLength(0);
  });

  it('原生附带脚尾注分隔符和加载项链可应用恢复，附带状态漂移仍零写拒绝', async () => {
    const { host, source, insertions } = setup();
    for (const item of source) item.packageOptions = incidentalWordParts;
    const snapshot = await host.readSelection({ includeDocumentParagraphs: true });
    const plan = {
      type: 'text.documentStyles' as const,
      assignments: [{ paragraphIndex: 0, style: 'Heading1' as const }],
    };
    const receipt = await host.apply(plan, snapshot);
    await host.undo(receipt);
    expect(insertions).toHaveLength(2);
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    source[0]!.packageOptions = {
      ...incidentalWordParts,
      extraParts: incidentalWordParts.extraParts.replace('width="350"', 'width="351"'),
    };
    await expect(host.apply(plan, before)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(insertions).toHaveLength(2);
  });

  it('无关复杂正文只变锚点时确认前零写拒绝，写后变化不返回成功凭证', async () => {
    const { host, source, hooks, insertions } = setup();
    source[3]!.runs = '<w:r><w:t>正文内容。</w:t></w:r><w:bookmarkStart w:id="1" w:name="anchor"/>';
    const snapshot = await host.readSelection({ includeDocumentParagraphs: true });
    source[3]!.runs = source[3]!.runs!.replace('w:id="1"', 'w:id="2"');
    const plan = {
      type: 'text.documentStyles' as const,
      assignments: [{ paragraphIndex: 0, style: 'Heading1' as const }],
    };
    await expect(host.apply(plan, snapshot)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(insertions).toHaveLength(0);
    const fresh = await host.readSelection({ includeDocumentParagraphs: true });
    hooks.afterInsert = () => {
      source[3]!.runs = source[3]!.runs!.replace('w:id="2"', 'w:id="3"');
    };
    await expect(host.apply(plan, fresh)).rejects.toMatchObject({
      code: 'INVALID_PLAN',
      message: expect.stringContaining('可能已部分修改'),
    });
    expect(insertions).toHaveLength(1);
  });

  it('开启修订不阻断全文只读读取，不会修改原修订设置', async () => {
    const { host, wordContext, insertions } = setup();
    wordContext.document.changeTrackingMode = 'TrackAll';
    const snapshot = await host.readSelection({ includeDocumentParagraphs: true });
    expect(snapshot.documentParagraphs).toHaveLength(6);
    expect(wordContext.document.changeTrackingMode).toBe('TrackAll');
    expect(insertions).toHaveLength(0);
  });

  it('宿主不能提供 OOXML 也不阻断只读提取，但严格写入预检仍拒绝', async () => {
    const { host, hooks, insertions } = setup();
    hooks.onRead = () => {
      throw new Error('XML unavailable');
    };
    const snapshot = await host.readSelection({ includeDocumentParagraphs: true });
    expect(snapshot.documentParagraphs).toHaveLength(6);
    await expect(
      host.apply(
        { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
        snapshot,
      ),
    ).rejects.toMatchObject({ code: 'UNAVAILABLE' });
    expect(insertions).toHaveLength(0);
  });

  it('写入后直接格式被宿主丢失时核验失败，不发成功恢复凭证，不自动覆盖回滚', async () => {
    const { host, source, insertions, hooks } = setup();
    source[0]!.properties = '<w:pageBreakBefore/>';
    source[0]!.hasPPr = true;
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    hooks.afterInsert = () => {
      source[0]!.properties = '<w:pStyle w:val="标题一ID"/>';
    };
    await expect(
      host.apply(
        { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
        before,
      ),
    ).rejects.toMatchObject({ code: 'INVALID_PLAN' });
    expect(insertions).toHaveLength(1);
    await expect(host.undo({ token: 'unknown', canUndo: true, message: '' })).rejects.toMatchObject(
      { code: 'EXPIRED_TASK' },
    );
  });

  it('写入期间其他安全正文段落的直接格式发生变化，也不发成功恢复凭证', async () => {
    const { host, source, hooks, insertions } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    hooks.afterInsert = () => {
      source[3]!.hasPPr = true;
      source[3]!.properties = '<w:pageBreakBefore/>';
    };
    await expect(
      host.apply(
        { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
        before,
      ),
    ).rejects.toMatchObject({ code: 'INVALID_PLAN' });
    expect(insertions).toHaveLength(1);
    expect(source[3]!.properties).toContain('pageBreakBefore');
  });

  it('部分写入失败不自动回滚或保留旧凭证', async () => {
    const { host, source, insertions, hooks } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    const receipt = await host.apply(
      { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
      before,
    );
    const next = await host.readSelection({ includeDocumentParagraphs: true });
    hooks.beforeInsert = (_index, count) => {
      if (count === 3) throw new Error('native write failed');
    };
    await expect(
      host.apply(
        {
          type: 'text.documentStyles',
          assignments: [
            { paragraphIndex: 1, style: 'Heading1' },
            { paragraphIndex: 2, style: 'Heading2' },
          ],
        },
        next,
      ),
    ).rejects.toMatchObject({ code: 'INVALID_PLAN' });
    expect(insertions).toHaveLength(2);
    expect(source[1]!.style).toBe('Heading1');
    expect(source[2]!.style).toBe('Normal');
    await expect(host.undo(receipt)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
  });

  it('DEV 诊断区分原生写入排队异常，保留安全错码且不泄露错误正文', async () => {
    vi.stubEnv('DEV', true);
    const { host, hooks, insertions } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    const privateMessage = 'PRIVATE_BODY C:\\private\\document.docx <w:t>SECRET</w:t> token=secret';
    hooks.beforeInsert = () => {
      throw Object.assign(new Error(privateMessage), {
        code: 'InvalidArgument',
        debugInfo: { errorLocation: 'Range.insertOoxml', statement: privateMessage },
      });
    };
    const failure = await host
      .apply(
        { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
        before,
      )
      .catch((error: Error) => error);
    expect(failure).toMatchObject({ code: 'INVALID_PLAN' });
    expect(failure.message).toContain(
      'phase=insert-queue paragraphIndex=0 insertQueued=false insertSyncCompleted=false code=InvalidArgument errorLocation=Range.insertOoxml',
    );
    expect(failure.message).not.toMatch(/PRIVATE_BODY|private|document\.docx|SECRET|token=secret/u);
    expect(insertions).toHaveLength(0);
  });

  it('DEV 诊断区分原生同步失败与排队失败', async () => {
    vi.stubEnv('DEV', true);
    const { host, wordContext, insertions } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    wordContext.sync.mockImplementation(async () => {
      if (insertions.length)
        throw { code: 'GeneralException', debugInfo: { errorLocation: 'RequestContext.sync' } };
    });
    await expect(
      host.apply(
        { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
        before,
      ),
    ).rejects.toMatchObject({
      code: 'INVALID_PLAN',
      message: expect.stringContaining(
        'phase=insert-sync paragraphIndex=0 insertQueued=true insertSyncCompleted=false code=GeneralException errorLocation=RequestContext.sync',
      ),
    });
    expect(insertions).toHaveLength(1);
  });

  it('DEV 诊断定位写前读回与比较失败，尚未排队', async () => {
    vi.stubEnv('DEV', true);
    const { host, hooks, source, insertions } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    let firstParagraphReads = 0;
    hooks.onRead = (index) => {
      if (index === 0 && ++firstParagraphReads === 2) {
        source[0]!.hasPPr = true;
        source[0]!.properties = '<w:pageBreakBefore/>';
      }
    };
    await expect(
      host.apply(
        { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
        before,
      ),
    ).rejects.toMatchObject({
      code: 'INVALID_PLAN',
      message: expect.stringContaining(
        'phase=write-compare paragraphIndex=0 insertQueued=false insertSyncCompleted=false code=STALE_SELECTION',
      ),
    });
    expect(insertions).toHaveLength(0);
  });

  it('DEV 诊断定位首目标写前读取失败，尚未排队', async () => {
    vi.stubEnv('DEV', true);
    const { host, hooks, insertions } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    let firstParagraphReads = 0;
    hooks.onRead = (index) => {
      if (index === 0 && ++firstParagraphReads === 2)
        throw { code: 'InvalidObjectPath', debugInfo: { errorLocation: 'Range.getOoxml' } };
    };
    await expect(
      host.apply(
        { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
        before,
      ),
    ).rejects.toMatchObject({
      code: 'INVALID_PLAN',
      message: expect.stringContaining(
        'phase=write-pre-read paragraphIndex=0 insertQueued=false insertSyncCompleted=false code=InvalidObjectPath errorLocation=Range.getOoxml',
      ),
    });
    expect(insertions).toHaveLength(0);
  });

  it('DEV 诊断定位全部写入后的重新读取失败', async () => {
    vi.stubEnv('DEV', true);
    const { host, hooks, insertions } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    hooks.onRead = () => {
      if (insertions.length) throw new Error('PRIVATE_XML_READ_FAILURE');
    };
    await expect(
      host.apply(
        { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
        before,
      ),
    ).rejects.toMatchObject({
      code: 'INVALID_PLAN',
      message: expect.stringContaining(
        'phase=readback paragraphIndex=null insertQueued=true insertSyncCompleted=true code=UNAVAILABLE',
      ),
    });
    expect(insertions).toHaveLength(1);
  });

  it('DEV 诊断定位最终核验失败，不发成功凭证', async () => {
    vi.stubEnv('DEV', true);
    const { host, source, hooks, insertions } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    hooks.afterInsert = () => {
      source[3]!.hasPPr = true;
      source[3]!.properties = '<w:pageBreakBefore/>';
    };
    await expect(
      host.apply(
        { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
        before,
      ),
    ).rejects.toMatchObject({
      code: 'INVALID_PLAN',
      message: expect.stringContaining(
        'phase=final-assert paragraphIndex=3 insertQueued=true insertSyncCompleted=true code=INVALID_PLAN',
      ),
    });
    expect(insertions).toHaveLength(1);
    await expect(host.undo({ token: 'unknown', canUndo: true, message: '' })).rejects.toMatchObject(
      { code: 'EXPIRED_TASK' },
    );
  });

  it('DEV 最终差异识别同步成功但目标全部无效果，摘要最多三个目标', async () => {
    vi.stubEnv('DEV', true);
    const { host, source, hooks, insertions } = setup();
    const original = source.map((paragraph) => ({ ...paragraph }));
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    hooks.afterInsert = (index) => {
      Object.assign(source[index]!, original[index]);
    };
    const failure = await host
      .apply(
        {
          type: 'text.documentStyles',
          assignments: [
            { paragraphIndex: 0, style: 'Heading1' },
            { paragraphIndex: 1, style: 'Heading2' },
            { paragraphIndex: 2, style: 'Heading3' },
            { paragraphIndex: 3, style: 'Heading1' },
          ],
        },
        before,
      )
      .catch((error: Error) => error);
    expect(failure).toMatchObject({ code: 'INVALID_PLAN' });
    expect(failure.message).toContain(
      'phase=final-assert paragraphIndex=null insertQueued=true insertSyncCompleted=true code=STALE_SELECTION',
    );
    const diagnostic = JSON.parse(failure.message.split(' [DEV heading-final ')[1]!.slice(0, -1));
    expect(diagnostic).toMatchObject({
      firstField: 'documentParagraphs.style',
      firstParagraphIndex: 0,
      documentIdEqual: true,
      expectedCount: 6,
      actualCount: 6,
      textEqual: true,
      listEqual: true,
      tableEqual: true,
      omittedTargets: 1,
    });
    expect(diagnostic.targets).toHaveLength(3);
    expect(diagnostic.targets[0]).toEqual({
      index: 0,
      expected: 'Heading1',
      actual: 'Normal',
      readback: 'writable',
      originMatchesPlanned: false,
      originUnchanged: true,
    });
    expect(failure.message.length).toBeLessThan(1600);
    expect(insertions).toHaveLength(4);
    await expect(host.undo({ token: 'unknown', canUndo: true, message: '' })).rejects.toMatchObject(
      { code: 'EXPIRED_TASK' },
    );
  });

  it('DEV 最终差异识别仅部分目标生效，不把同步完成当成功', async () => {
    vi.stubEnv('DEV', true);
    const { host, source, hooks, insertions } = setup();
    const original = { ...source[1]! };
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    hooks.afterInsert = (index) => {
      if (index === 1) Object.assign(source[index]!, original);
    };
    const failure = await host
      .apply(
        {
          type: 'text.documentStyles',
          assignments: [
            { paragraphIndex: 0, style: 'Heading1' },
            { paragraphIndex: 1, style: 'Heading2' },
            { paragraphIndex: 2, style: 'Heading3' },
          ],
        },
        before,
      )
      .catch((error: Error) => error);
    expect(failure).toMatchObject({ code: 'INVALID_PLAN' });
    const diagnostic = JSON.parse(failure.message.split(' [DEV heading-final ')[1]!.slice(0, -1));
    expect(diagnostic.firstParagraphIndex).toBe(1);
    expect(diagnostic.targets).toMatchObject([
      { index: 0, actual: 'Heading1', originMatchesPlanned: true, originUnchanged: false },
      { index: 1, actual: 'Normal', originMatchesPlanned: false, originUnchanged: true },
      { index: 2, actual: 'Heading3', originMatchesPlanned: true, originUnchanged: false },
    ]);
    expect(insertions).toHaveLength(3);
    expect(source.map(({ style }) => style).slice(0, 3)).toEqual([
      'Heading1',
      'Normal',
      'Heading3',
    ]);
  });

  it('DEV 最终差异区分 OOXML 与内置样式元数据不一致的 context 读回', async () => {
    vi.stubEnv('DEV', true);
    const { host, source, hooks, insertions } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    hooks.afterInsert = (index) => {
      source[index]!.style = 'Normal';
    };
    const failure = await host
      .apply(
        { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
        before,
      )
      .catch((error: Error) => error);
    expect(failure).toMatchObject({ code: 'INVALID_PLAN' });
    const diagnostic = JSON.parse(failure.message.split(' [DEV heading-final ')[1]!.slice(0, -1));
    expect(diagnostic).toMatchObject({
      firstField: 'documentParagraphs.style',
      firstParagraphIndex: 0,
      targets: [
        {
          index: 0,
          expected: 'Heading1',
          actual: 'Normal',
          readback: 'context',
          originMatchesPlanned: null,
          originUnchanged: null,
        },
      ],
    });
    expect(source[0]!.properties).toContain('标题一ID');
    expect(insertions).toHaveLength(1);
  });

  it('DEV 写入后出现表格时停止读回核验，不泄露身份正文路径或 token', async () => {
    vi.stubEnv('DEV', true);
    const { host, source, hooks } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    const secret = 'PRIVATE_BODY C:\\private\\document.docx <w:t>SECRET</w:t> token=secret';
    hooks.afterInsert = () => {
      source[3]!.text = secret;
      source[3]!.isListItem = true;
      source[3]!.tableNestingLevel = 1;
      Office.context.document.url = secret;
    };
    const failure = await host
      .apply(
        { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
        before,
      )
      .catch((error: Error) => error);
    expect(failure).toMatchObject({ code: 'INVALID_PLAN' });
    expect(failure.message).toContain('phase=readback');
    expect(failure.message).not.toContain(' [DEV heading-final ');
    expect(failure.message).not.toMatch(
      /PRIVATE|private|document\.docx|SECRET|token=secret|标题一ID/u,
    );
  });

  it('非 DEV 同步成功但无效果时保持原错误提示和失败保护', async () => {
    vi.stubEnv('DEV', false);
    const { host, source, hooks, insertions } = setup();
    const original = { ...source[0]! };
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    hooks.afterInsert = (index) => {
      Object.assign(source[index]!, original);
    };
    await expect(
      host.apply(
        { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
        before,
      ),
    ).rejects.toMatchObject({
      code: 'INVALID_PLAN',
      message: '标题样式可能已部分修改，读回核对未通过。请检查全文，并使用 Word 原生撤销。',
    });
    expect(insertions).toHaveLength(1);
    expect(source[0]!.style).toBe('Normal');
  });

  it('DEV 诊断不输出任意错误属性，长度有界且能安全处理抛错的 getter', async () => {
    vi.stubEnv('DEV', true);
    const { host, hooks } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    const secret = 'PRIVATE_TOKEN_'.repeat(2000);
    hooks.beforeInsert = () => {
      throw {
        code: secret,
        debugInfo: { errorLocation: 'C:\\private\\document.docx' },
        get message() {
          throw new Error(secret);
        },
      };
    };
    const failure = await host
      .apply(
        { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
        before,
      )
      .catch((error: Error) => error);
    expect(failure).toMatchObject({ code: 'INVALID_PLAN' });
    expect(failure.message).toContain('code=redacted(string,length=9999+)');
    expect(failure.message).toContain('errorLocation=redacted(string,length=24)');
    expect(failure.message).not.toMatch(/PRIVATE|private|document\.docx/u);
    expect(failure.message.length).toBeLessThan(400);

    hooks.beforeInsert = () => {
      throw {
        get code() {
          throw new Error(secret);
        },
        get debugInfo() {
          throw new Error(secret);
        },
      };
    };
    await expect(
      host.apply(
        { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
        before,
      ),
    ).rejects.toMatchObject({
      code: 'INVALID_PLAN',
      message: expect.stringContaining('code=absent errorLocation=absent'),
    });
  });

  it('非 DEV 错误提示保持原样，不附加原生错误元数据', async () => {
    vi.stubEnv('DEV', false);
    const { host, hooks } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    hooks.beforeInsert = () => {
      throw { code: 'InvalidArgument', debugInfo: { errorLocation: 'Range.insertOoxml' } };
    };
    await expect(
      host.apply(
        { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
        before,
      ),
    ).rejects.toMatchObject({
      code: 'INVALID_PLAN',
      message: '标题样式可能已部分修改，读回核对未通过。请检查全文，并使用 Word 原生撤销。',
    });
  });

  it('DEV 恢复前差异包含 revision 首字段及正文 XML 位置，不增加宿主读取或写入', async () => {
    vi.stubEnv('DEV', true);
    const { host, source, hooks, insertions } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    const receipt = await host.apply(
      { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
      before,
    );
    const reads: number[] = [];
    hooks.onRead = (index) => reads.push(index);
    source[3]!.text = 'PRIVATE_BODY C:\\private\\secret.docx token=secret';
    const failure = await undoFailure(host, receipt);
    expect(failure).toMatchObject({ code: 'STALE_SELECTION' });
    const diagnostic = JSON.parse(failure.message.split(' [DEV heading-undo ')[1]!.slice(0, -1));
    expect(diagnostic).toEqual({
      phase: 'before-undo-assert',
      firstField: 'revision',
      documentIdEqual: true,
      expectedCount: 6,
      actualCount: 6,
      textEqual: false,
      styleEqual: true,
      listEqual: true,
      tableEqual: true,
      revisionEqual: false,
      firstRevisionField: 'paragraphs',
      expectedXmlCount: 4,
      actualXmlCount: 4,
      expectedContextCount: 0,
      actualContextCount: 0,
      firstProof: {
        source: 'xml',
        index: 3,
        expectedPresent: true,
        actualPresent: true,
        originEqual: true,
        fingerprintEqual: false,
        fingerprintRegion: 'paragraph',
      },
      proofSummary: {
        xml: {
          pairedCount: 4,
          equalCount: 3,
          changedCount: 1,
          expectedOnlyCount: 0,
          actualOnlyCount: 0,
          originChangedCount: 0,
          remainingEqualCount: 3,
          remainingChangedCount: 1,
          unreadableCount: 0,
        },
        context: {
          pairedCount: 0,
          equalCount: 0,
          changedCount: 0,
          expectedOnlyCount: 0,
          actualOnlyCount: 0,
          originChangedCount: 0,
          remainingEqualCount: 0,
          remainingChangedCount: 0,
          unreadableCount: 0,
        },
      },
    });
    expect(failure.message).not.toMatch(/PRIVATE|private|secret|标题一ID/u);
    expect(failure.message.length).toBeLessThan(1600);
    expect(reads).toEqual([0, 1, 2, 3]);
    expect(insertions).toHaveLength(1);
    expect(source[0]!.style).toBe('Heading1');
    source[3]!.text = '正文内容。';
    await host.undo(receipt);
    expect(insertions).toHaveLength(2);
  });

  it('DEV 恢复前身份变化只输出布尔值，保留原始冲突并不泄露路径', async () => {
    vi.stubEnv('DEV', true);
    const { host, insertions } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    const receipt = await host.apply(
      { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
      before,
    );
    Office.context.document.url = 'C:\\PRIVATE\\document.docx?token=SECRET';
    const failure = await undoFailure(host, receipt);
    const diagnostic = JSON.parse(failure.message.split(' [DEV heading-undo ')[1]!.slice(0, -1));
    expect(failure).toMatchObject({ code: 'STALE_SELECTION' });
    expect(failure.message.startsWith('文件内容或选中范围变了，请重新预览后再操作。')).toBe(true);
    expect(diagnostic).toMatchObject({
      firstField: 'documentId',
      documentIdEqual: false,
      textEqual: true,
      styleEqual: true,
      revisionEqual: true,
      firstRevisionField: 'none',
      firstProof: null,
    });
    expect(failure.message).not.toMatch(/PRIVATE|document\.docx|token|SECRET/u);
    expect(insertions).toHaveLength(1);
  });

  it('DEV 恢复前区分仅 pPr 存在性导致的 origin 差异与相同 fingerprint', async () => {
    vi.stubEnv('DEV', true);
    const { host, source, insertions } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    const receipt = await host.apply(
      { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
      before,
    );
    source[3]!.hasPPr = true;
    const failure = await undoFailure(host, receipt);
    const diagnostic = JSON.parse(failure.message.split(' [DEV heading-undo ')[1]!.slice(0, -1));
    expect(diagnostic).toMatchObject({
      firstField: 'revision',
      textEqual: true,
      styleEqual: true,
      firstRevisionField: 'xml',
      firstProof: {
        source: 'xml',
        index: 3,
        expectedPresent: true,
        actualPresent: true,
        originEqual: false,
        fingerprintEqual: true,
        fingerprintRegion: null,
      },
    });
    expect(insertions).toHaveLength(1);
  });

  it('DEV 恢复前将设置部件变化定位到 XML support，无设置值泄露', async () => {
    vi.stubEnv('DEV', true);
    const { host, source, insertions } = setup();
    source[3]!.packageOptions = {
      extraParts: part('/word/settings.xml', '<w:settings><w:zoom w:percent="90"/></w:settings>'),
    };
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    const receipt = await host.apply(
      { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
      before,
    );
    source[3]!.packageOptions = {
      extraParts: part('/word/settings.xml', '<w:settings><w:zoom w:percent="83"/></w:settings>'),
    };
    const failure = await undoFailure(host, receipt);
    const diagnostic = JSON.parse(failure.message.split(' [DEV heading-undo ')[1]!.slice(0, -1));
    expect(diagnostic).toMatchObject({
      firstRevisionField: 'xml',
      firstProof: {
        source: 'xml',
        index: 3,
        originEqual: true,
        fingerprintEqual: false,
        fingerprintRegion: 'support',
        support: {
          expectedPartCount: 3,
          actualPartCount: 3,
          part: '/word/settings.xml',
          expectedPresent: true,
          actualPresent: true,
          firstNode: {
            kind: 'attribute',
            expectedElement: 'zoom',
            actualElement: 'zoom',
            expectedAttribute: 'percent',
            actualAttribute: 'percent',
            attributeNamespaceEqual: true,
            attributeNameEqual: true,
            attributeValueEqual: false,
          },
        },
      },
    });
    expect(failure.message).not.toMatch(/90|83|<w:|w:percent/u);
    expect(failure.message.length).toBeLessThan(2000);
    expect(insertions).toHaveLength(1);
  });

  it.each(['writable', 'context'] as const)(
    '保存仅新增合法 rsid 会话记录时 %s 可安全恢复且不重写该非目标段',
    async (kind) => {
      vi.stubEnv('DEV', true);
      const { host, source, insertions, packageFor } = setup();
      if (kind === 'context')
        source[3]!.runs = '<w:r><w:t>正文内容。</w:t><w:fldChar w:fldCharType="begin"/></w:r>';
      const settings = (extra: string) => ({
        extraParts: part(
          '/word/settings.xml',
          `<w:settings><w:rsids><w:rsidRoot w:val="12345678"/><w:rsid w:val="ABCDEF01"/>${extra}</w:rsids></w:settings>`,
        ),
      });
      source[3]!.packageOptions = settings('');
      const before = await host.readSelection({ includeDocumentParagraphs: true });
      const receipt = await host.apply(
        { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
        before,
      );
      source[3]!.packageOptions = settings('<w:rsid w:val="FEDCBA09"/>');
      const savedContext = packageFor(3);
      await host.undo(receipt);
      expect(source[0]!.style).toBe('Normal');
      expect(await host.readSelection({ includeDocumentParagraphs: true })).toEqual(before);
      expect(packageFor(3)).toBe(savedContext);
      expect(insertions).toHaveLength(2);
      expect(insertions.every(({ index }) => index === 0)).toBe(true);
    },
  );

  it('DEV support 首差异识别 taskpane 宽度属性，不输出宽度和加载项标识', async () => {
    vi.stubEnv('DEV', true);
    const { host, source, insertions } = setup();
    source[3]!.packageOptions = { ...incidentalWordParts };
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    const receipt = await host.apply(
      { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
      before,
    );
    source[3]!.packageOptions = {
      ...incidentalWordParts,
      extraParts: incidentalWordParts.extraParts.replace('width="350"', 'width="438"'),
    };
    const failure = await undoFailure(host, receipt);
    const diagnostic = JSON.parse(failure.message.split(' [DEV heading-undo ')[1]!.slice(0, -1));
    expect(diagnostic.firstProof.support).toMatchObject({
      part: '/word/webextensions/taskpanes.xml',
      firstNode: {
        kind: 'attribute',
        expectedElement: 'taskpane',
        actualElement: 'taskpane',
        expectedAttribute: 'width',
        actualAttribute: 'width',
        attributeValueEqual: false,
      },
    });
    expect(failure.message).not.toMatch(/350|438|9d85c88a|Registry|retained/u);
    expect(insertions).toHaveLength(1);
  });

  it.each(['added', 'removed'] as const)(
    'DEV support 首差异报告部件存在性和数量：%s',
    async (kind) => {
      vi.stubEnv('DEV', true);
      const { host, source, insertions } = setup();
      const settings = { extraParts: part('/word/settings.xml', '<w:settings/>') };
      if (kind === 'removed') source[3]!.packageOptions = settings;
      const before = await host.readSelection({ includeDocumentParagraphs: true });
      const receipt = await host.apply(
        { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
        before,
      );
      source[3]!.packageOptions = kind === 'added' ? settings : {};
      const failure = await undoFailure(host, receipt);
      const diagnostic = JSON.parse(failure.message.split(' [DEV heading-undo ')[1]!.slice(0, -1));
      expect(diagnostic.firstProof.support).toEqual({
        expectedPartCount: kind === 'added' ? 2 : 3,
        actualPartCount: kind === 'added' ? 3 : 2,
        part: '/word/settings.xml',
        expectedPresent: kind === 'removed',
        actualPresent: kind === 'added',
        firstNode: null,
      });
      expect(insertions).toHaveLength(1);
    },
  );

  it.each(['attribute', 'text', 'element-name', 'child-count'] as const)(
    'DEV support 未知 XML 名称和值只输出 Other 和安全差异类别：%s',
    async (kind) => {
      vi.stubEnv('DEV', true);
      const { host, source, insertions } = setup();
      const settings = (content: string) => ({
        extraParts: part('/word/settings.xml', `<w:settings>${content}</w:settings>`),
      });
      const initial =
        '<w:PRIVATE_ELEMENT w:PRIVATE_ATTRIBUTE="PRIVATE_VALUE">PRIVATE_TEXT</w:PRIVATE_ELEMENT>';
      source[3]!.packageOptions = settings(initial);
      const before = await host.readSelection({ includeDocumentParagraphs: true });
      const receipt = await host.apply(
        { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
        before,
      );
      source[3]!.packageOptions = settings(
        kind === 'attribute'
          ? initial.replace('PRIVATE_VALUE', 'SECRET_TOKEN')
          : kind === 'text'
            ? initial.replace('PRIVATE_TEXT', 'SECRET_BODY')
            : kind === 'element-name'
              ? initial.replaceAll('PRIVATE_ELEMENT', 'SECRET_ELEMENT')
              : initial + '<w:SECRET_ELEMENT/>',
      );
      const failure = await undoFailure(host, receipt);
      const diagnostic = JSON.parse(failure.message.split(' [DEV heading-undo ')[1]!.slice(0, -1));
      expect(diagnostic.firstProof.support.firstNode).toMatchObject({
        kind,
        expectedElement: kind === 'child-count' ? 'settings' : 'Other',
        actualElement: kind === 'child-count' ? 'settings' : 'Other',
      });
      if (kind === 'attribute')
        expect(diagnostic.firstProof.support.firstNode).toMatchObject({
          expectedAttribute: 'Other',
          actualAttribute: 'Other',
          attributeNameEqual: true,
          attributeValueEqual: false,
        });
      expect(failure.message).not.toMatch(/PRIVATE|SECRET|TOKEN|BODY|ELEMENT|ATTRIBUTE|<w:/u);
      expect(failure.message.length).toBeLessThan(2000);
      expect(insertions).toHaveLength(1);
    },
  );

  it.each(['private-part', 'malformed-node', 'too-many-parts'] as const)(
    'DEV support 损坏的 receipt proof 不回显部件路径或任意载荷：%s',
    async (kind) => {
      vi.stubEnv('DEV', true);
      const { host, insertions } = setup();
      const before = await host.readSelection({ includeDocumentParagraphs: true });
      const receipt = await host.apply(
        { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
        before,
      );
      const after = (host as unknown as { change: { after: { revision: string } } }).change.after;
      const revision = JSON.parse(after.revision) as { structures: [number, unknown, string][] };
      const proof = JSON.parse(revision.structures[0]![2]) as unknown[];
      if (kind === 'private-part')
        (proof[3] as unknown[]).push([
          'C:\\PRIVATE\\secret.docx?token=SECRET',
          ['PRIVATE', 'SECRET'],
        ]);
      else if (kind === 'malformed-node') proof[3] = [['/_rels/.rels', ['PRIVATE', 'SECRET']]];
      else
        proof[3] = Array.from({ length: 17 }, (_, index) => [`PRIVATE_TOKEN_${index}`, 'SECRET']);
      revision.structures[0]![2] = JSON.stringify(proof);
      after.revision = JSON.stringify(revision);
      const failure = await undoFailure(host, receipt);
      const diagnostic = JSON.parse(failure.message.split(' [DEV heading-undo ')[1]!.slice(0, -1));
      if (kind === 'private-part')
        expect(diagnostic.firstProof.support).toMatchObject({
          part: 'Other',
          expectedPresent: true,
          actualPresent: false,
          firstNode: null,
        });
      else if (kind === 'malformed-node')
        expect(diagnostic.firstProof.support.firstNode).toEqual({ kind: 'unreadable' });
      else expect(diagnostic.firstProof.support).toEqual({ kind: 'unreadable' });
      expect(failure.message).not.toMatch(/PRIVATE|SECRET|secret\.docx|token/u);
      expect(failure.message.length).toBeLessThan(2000);
      expect(insertions).toHaveLength(1);
    },
  );

  it('DEV 恢复前将复杂段锚点变化定位到 context，并报告 proof 数量', async () => {
    vi.stubEnv('DEV', true);
    const { host, source, insertions } = setup();
    source[3]!.runs =
      '<w:r><w:t>正文内容。</w:t><w:fldChar w:fldCharType="begin"/></w:r><w:bookmarkStart w:id="1" w:name="PRIVATE_ANCHOR"/>';
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    const receipt = await host.apply(
      { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
      before,
    );
    source[3]!.runs = source[3]!.runs!.replace('w:id="1"', 'w:id="2"');
    const failure = await undoFailure(host, receipt);
    const diagnostic = JSON.parse(failure.message.split(' [DEV heading-undo ')[1]!.slice(0, -1));
    expect(diagnostic).toMatchObject({
      firstRevisionField: 'context',
      expectedXmlCount: 3,
      actualXmlCount: 3,
      expectedContextCount: 1,
      actualContextCount: 1,
      firstProof: {
        source: 'context',
        index: 3,
        expectedPresent: true,
        actualPresent: true,
        originEqual: null,
        fingerprintEqual: false,
        fingerprintRegion: 'whole-package',
      },
    });
    expect(failure.message).not.toMatch(/PRIVATE|ANCHOR|bookmark/u);
    expect(insertions).toHaveLength(1);
  });

  it('DEV 恢复前识别段落数量和 proof 成员变化，不尝试恢复写入', async () => {
    vi.stubEnv('DEV', true);
    const { host, source, wordContext, insertions } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    const receipt = await host.apply(
      { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
      before,
    );
    source[3]!.isListItem = true;
    const carrier = { ...source[5]! };
    source.push(carrier);
    wordContext.document.body.paragraphs.items.push({
      ...wordContext.document.body.paragraphs.items[5]!,
    });
    const failure = await undoFailure(host, receipt);
    const diagnostic = JSON.parse(failure.message.split(' [DEV heading-undo ')[1]!.slice(0, -1));
    expect(diagnostic).toMatchObject({
      expectedCount: 6,
      actualCount: 7,
      textEqual: false,
      listEqual: false,
      firstRevisionField: 'paragraphs',
      expectedXmlCount: 4,
      actualXmlCount: 3,
      firstProof: {
        source: 'xml',
        index: 3,
        expectedPresent: true,
        actualPresent: false,
        originEqual: null,
        fingerprintEqual: null,
        fingerprintRegion: null,
      },
    });
    expect(insertions).toHaveLength(1);
  });

  it.each([
    'PRIVATE_MALFORMED token=SECRET',
    '{"paragraphs":[],"structures":[[0,"PRIVATE","SECRET"]]}',
  ])('DEV 恢复前无法解析的 receipt revision 不泄露原文：%s', async (revision) => {
    vi.stubEnv('DEV', true);
    const { host, insertions } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    const receipt = await host.apply(
      { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
      before,
    );
    (host as unknown as { change: { after: { revision: string } } }).change.after.revision =
      revision;
    const failure = await undoFailure(host, receipt);
    const diagnostic = JSON.parse(failure.message.split(' [DEV heading-undo ')[1]!.slice(0, -1));
    expect(diagnostic).toMatchObject({
      firstField: 'revision',
      firstRevisionField: 'unreadable',
      expectedXmlCount: null,
      expectedContextCount: null,
      actualXmlCount: 4,
      firstProof: null,
    });
    expect(failure.message).not.toMatch(/PRIVATE|MALFORMED|SECRET|token/u);
    expect(failure.message.length).toBeLessThan(1600);
    expect(insertions).toHaveLength(1);
  });

  it('非 DEV 恢复前仍使用原始 STALE_SELECTION 提示且零新增写入', async () => {
    vi.stubEnv('DEV', false);
    const { host, source, insertions } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    const receipt = await host.apply(
      { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
      before,
    );
    source[3]!.hasPPr = true;
    await expect(host.undo(receipt)).rejects.toMatchObject({
      code: 'STALE_SELECTION',
      message: '文件内容或选中范围变了，请重新预览后再操作。',
    });
    expect(insertions).toHaveLength(1);
  });

  it('恢复中途失败后凭证失效，不再次自动写入', async () => {
    const { host, source, insertions, hooks } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    const receipt = await host.apply(
      {
        type: 'text.documentStyles',
        assignments: [
          { paragraphIndex: 0, style: 'Heading1' },
          { paragraphIndex: 1, style: 'Heading1' },
        ],
      },
      before,
    );
    hooks.beforeInsert = (_index, count) => {
      if (count === 4) throw new Error('native undo failed');
    };
    await expect(host.undo(receipt)).rejects.toMatchObject({ code: 'INVALID_PLAN' });
    expect(source[0]!.style).toBe('Normal');
    expect(source[1]!.style).toBe('Heading1');
    await expect(host.undo(receipt)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
    expect(insertions).toHaveLength(3);
  });

  it.each(['TrackAll', 'TrackMineOnly'])('修订已开启时零写入，原设置不变：%s', async (mode) => {
    const { host, wordContext, insertions } = setup();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    wordContext.document.changeTrackingMode = mode;
    await expect(
      host.apply(
        { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
        before,
      ),
    ).rejects.toMatchObject({ code: 'UNAVAILABLE' });
    expect(wordContext.document.changeTrackingMode).toBe(mode);
    expect(insertions).toHaveLength(0);
  });
});
