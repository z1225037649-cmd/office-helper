import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it, vi } from 'vitest';
import { MAX_DOCUMENT_PARAGRAPHS, MAX_DOCUMENT_TEXT } from '../../core/selection';
import { FeatureRegistry } from '../../core/registry';
import { TaskRunner } from '../../core/runner';
import { bidChecklist } from '../../features/bid-checklist/feature';
import { normalizeDocumentStyles } from '../../features/document-styles/feature';
import { FeatureBrowser } from '../../ui/FeatureBrowser';
import type { WpsApplication, WpsDocument, WpsRange } from './bridge';
import { WpsAdapter } from './adapter';
import {
  isWpsNormalStyle,
  nativeWpsStyle,
  readWpsDocumentStyles,
  supportsWpsDocumentStyles,
} from './document-styles';

interface Part {
  text: string;
  style: NonNullable<WpsRange['Style']>;
  tableCount: number;
  listType: number;
  storyType: number;
  owner?: WpsDocument;
  duplicate?: (range: WpsRange) => WpsRange;
}

function setup(
  parts: Part[] = [{ text: '正文\r', style: -1, tableCount: 0, listType: 0, storyType: 1 }],
) {
  const document: WpsDocument = {
    Name: '文档.docx',
    FullName: 'C:\\docs\\文档.docx',
  };
  const styleWrites: { part: Part; style: WpsRange['Style'] }[] = [];
  const offsets = () => {
    let start = 0;
    return parts.map((part) => {
      const current = { start, end: start + part.text.length };
      start = current.end;
      return current;
    });
  };
  const paragraphRange = (part: Part, bounds: { start: number; end: number }): WpsRange => {
    const range: WpsRange = {
      get Text() {
        return part.text;
      },
      get Start() {
        return bounds.start;
      },
      get End() {
        return bounds.end;
      },
      Font: { Size: 12 },
      get Document() {
        return part.owner ?? document;
      },
      get Duplicate() {
        return part.duplicate ? part.duplicate(range) : paragraphRange(part, bounds);
      },
      get StoryType() {
        return part.storyType;
      },
      get Style() {
        return part.style;
      },
      set Style(style) {
        styleWrites.push({ part, style });
        part.style = style!;
      },
      Tables: {
        get Count() {
          return part.tableCount;
        },
      },
      ListFormat: {
        get ListType() {
          return part.listType;
        },
      },
    };
    return range;
  };
  const content: WpsRange = {
    get Text() {
      return parts.map((part) => part.text).join('');
    },
    get Start() {
      return 0;
    },
    get End() {
      return parts.reduce((length, part) => length + part.text.length, 0);
    },
    Font: { Size: 12 },
    Document: document,
    get Duplicate() {
      return this;
    },
    StoryType: 1,
  };
  content.Paragraphs = {
    get Count() {
      return parts.length;
    },
    Item(index: number) {
      const part = parts[index - 1]!;
      const bounds = offsets()[index - 1]!;
      return { Range: paragraphRange(part, bounds) };
    },
  };
  document.Content = content;
  const app: WpsApplication = {
    ActiveDocument: document,
    Selection: { Start: 0, End: 1, Text: parts[0]?.text.slice(0, 1) ?? '' },
    Enum: {
      wdStyleNormal: -1,
      wdStyleHeading1: -2,
      wdStyleHeading2: -3,
      wdStyleHeading3: -4,
      wdListNoNumbering: 0,
      wdMainTextStory: 1,
    },
  };
  return { app, document, parts, content, styleWrites };
}

describe('WPS 全文样式读取边界', () => {
  it('构造和功能目录渲染不读取全文，BID可重试而样式写入入口保持禁用', () => {
    const fixture = setup();
    const getApplication = vi.fn(() => fixture.app);
    const host = new WpsAdapter('text', getApplication);
    const definitions = [bidChecklist, normalizeDocumentStyles];
    const registry = new FeatureRegistry(definitions);
    const markup = renderToStaticMarkup(
      createElement(FeatureBrowser, {
        features: definitions,
        busy: false,
        unavailableReason: (feature) => registry.unavailableReason(feature, host.info),
        onPrepare: () => undefined,
        onOpenBatchTool: () => undefined,
      }),
    );

    expect(getApplication).not.toHaveBeenCalled();
    expect(host.info.capabilities).toContain('text.documentRead');
    expect(host.info.capabilities).not.toContain('text.documentStyles');
    const bidButton = markup.match(/<button[^>]*aria-label="检查标书要求"[^>]*>/u)?.[0];
    const styleButton = markup.match(/<button[^>]*aria-label="统一全文标题"[^>]*>/u)?.[0];
    expect(bidButton).toBeDefined();
    expect(bidButton).not.toContain('disabled');
    expect(styleButton).toContain('disabled');
  });

  it.each(['document', 'body', 'enums'] as const)(
    '构造时暂缺%s不会永久禁用BID，同一adapter在接口恢复后重新读取',
    async (missing) => {
      const fixture = setup([
        { text: '投标人必须提供营业执照。\r', style: -1, tableCount: 0, listType: 0, storyType: 1 },
      ]);
      const enums = fixture.app.Enum;
      if (missing === 'document') fixture.app.ActiveDocument = undefined;
      if (missing === 'body') fixture.document.Content = undefined;
      if (missing === 'enums') fixture.app.Enum = undefined;
      const host = new WpsAdapter('text', () => fixture.app);
      const registry = new FeatureRegistry([bidChecklist]);
      const runner = new TaskRunner(host, registry);

      expect(registry.unavailableReason(bidChecklist, host.info)).toBeUndefined();
      await expect(runner.prepare('document.bidChecklist')).rejects.toMatchObject({
        code: missing === 'document' ? 'EMPTY_SELECTION' : 'UNAVAILABLE',
      });
      expect(runner.history).toEqual([]);

      fixture.app.ActiveDocument = fixture.document;
      fixture.document.Content = fixture.content;
      fixture.app.Enum = enums;
      const prepared = await runner.prepare('document.bidChecklist');
      expect(prepared.changesDocument).toBe(false);
      const result = await runner.execute(prepared.id);
      expect(result.findings).toHaveLength(1);
      expect(result.canUndo).toBe(false);
      expect(fixture.styleWrites).toEqual([]);
    },
  );

  it.each(['paragraphs', 'text'] as const)(
    '构造时%s超限仍保留入口，准确拒绝后缩小正文即可重试',
    async (limit) => {
      const fixture = setup(
        limit === 'paragraphs'
          ? Array.from({ length: MAX_DOCUMENT_PARAGRAPHS + 1 }, () => ({
              text: '\r',
              style: -1,
              tableCount: 0,
              listType: 0,
              storyType: 1,
            }))
          : [
              {
                text: '长'.repeat(MAX_DOCUMENT_TEXT + 1),
                style: -1,
                tableCount: 0,
                listType: 0,
                storyType: 1,
              },
            ],
      );
      const host = new WpsAdapter('text', () => fixture.app);
      const registry = new FeatureRegistry([bidChecklist]);
      const runner = new TaskRunner(host, registry);

      expect(registry.unavailableReason(bidChecklist, host.info)).toBeUndefined();
      await expect(runner.prepare('document.bidChecklist')).rejects.toMatchObject({
        code: 'SELECTION_TOO_LARGE',
        message:
          limit === 'paragraphs'
            ? '全文段落超出本次安全检查上限。'
            : '全文字符数超出本次安全检查上限。',
      });
      fixture.parts.splice(0, fixture.parts.length, {
        text: '投标人必须提供营业执照。\r',
        style: -1,
        tableCount: 0,
        listType: 0,
        storyType: 1,
      });
      const prepared = await runner.prepare('document.bidChecklist');
      expect((await runner.execute(prepared.id)).findings).toHaveLength(1);
      expect(fixture.styleWrites).toEqual([]);
    },
  );

  it('使用实际运行时内置样式和列表/正文枚举，并按明确样式名归一化', () => {
    const fixture = setup([
      { text: '正文\r', style: 'Normal', tableCount: 0, listType: 0, storyType: 1 },
      { text: '标题\r', style: 'Heading 1', tableCount: 0, listType: 0, storyType: 1 },
      { text: '枚举标题\r', style: 'wdStyleHeading2', tableCount: 0, listType: 0, storyType: 1 },
      { text: '自定义\r', style: 'Nor_mal', tableCount: 0, listType: 0, storyType: 1 },
      { text: '表格标题\u0007', style: -1, tableCount: 0, listType: 2, storyType: 1 },
    ]);
    const state = readWpsDocumentStyles(fixture.app, fixture.document);
    expect(state.paragraphs.map(({ style }) => style)).toEqual([
      'Normal',
      'Heading1',
      'Heading2',
      'Other',
      'Normal',
    ]);
    expect(state.paragraphs.map(({ isListItem, inTable }) => [isListItem, inTable])).toEqual([
      [false, false],
      [false, false],
      [false, false],
      [false, false],
      [true, true],
    ]);
    expect(nativeWpsStyle(fixture.app, 'Heading2')).toBe(-3);
  });

  it('将不同原生 Style 对象的明确 NameLocal 读成稳定字符串，不比较代理对象身份', () => {
    const nativeStyle = { NameLocal: '正文' };
    const fixture = setup([
      { text: '正文\r', style: nativeStyle, tableCount: 0, listType: 0, storyType: 1 },
    ]);
    fixture.parts[0]!.duplicate = (range) => {
      const duplicate = Object.create(range) as WpsRange;
      Object.defineProperty(duplicate, 'Style', { value: { NameLocal: '正文' } });
      return duplicate;
    };
    const state = readWpsDocumentStyles(fixture.app, fixture.document);
    expect(state.paragraphs[0]?.style).toBe('Normal');
    expect(state.targets[0]?.nativeStyle).toBe('正文');
    expect(supportsWpsDocumentStyles(fixture.app)).toBe(true);
    expect(fixture.styleWrites).toStrictEqual([]);
    nativeStyle.NameLocal = '标题 1';
    expect(state.targets[0]?.nativeStyle).toBe('正文');
    expect(state.paragraphs[0]?.style).toBe('Normal');
  });

  it.each([
    ['缺失', {}],
    ['数字', { NameLocal: 0 }],
    ['空串', { NameLocal: '' }],
    ['空白', { NameLocal: ' \t\r\n' }],
    ['对象', { NameLocal: { text: '正文' } }],
    ['超长', { NameLocal: 'x'.repeat(257) }],
  ] as const)('拒绝 NameLocal %s 的 Style 对象，不将其当作可用样式', (_label, style) => {
    const fixture = setup([{ text: '正文\r', style, tableCount: 0, listType: 0, storyType: 1 }]);
    expect(() => readWpsDocumentStyles(fixture.app, fixture.document)).toThrow(/原有样式/u);
    expect(supportsWpsDocumentStyles(fixture.app)).toBe(false);
    expect(fixture.styleWrites).toStrictEqual([]);
  });

  it('NameLocal getter 抛错时失败关闭', () => {
    const fixture = setup([
      {
        text: '正文\r',
        style: {
          get NameLocal(): string {
            throw new Error('native property unavailable');
          },
        },
        tableCount: 0,
        listType: 0,
        storyType: 1,
      },
    ]);
    expect(() => readWpsDocumentStyles(fixture.app, fixture.document)).toThrow(/无法安全读取/u);
    expect(supportsWpsDocumentStyles(fixture.app)).toBe(false);
    expect(fixture.styleWrites).toStrictEqual([]);
  });

  it('仅读取 NameLocal，不读取 Name/ID 或调用字符串强制转换', () => {
    let unexpectedReads = 0;
    const style = {
      NameLocal: '正文',
      get Name(): never {
        unexpectedReads += 1;
        throw new Error('must not read Name');
      },
      get ID(): never {
        unexpectedReads += 1;
        throw new Error('must not read ID');
      },
      toString() {
        unexpectedReads += 1;
        return '正文';
      },
      [Symbol.toPrimitive]() {
        unexpectedReads += 1;
        return '正文';
      },
    };
    const fixture = setup([{ text: '正文\r', style, tableCount: 0, listType: 0, storyType: 1 }]);
    expect(readWpsDocumentStyles(fixture.app, fixture.document).paragraphs[0]?.style).toBe(
      'Normal',
    );
    expect(unexpectedReads).toBe(0);
    const missingNameLocal = {
      NameLocal: undefined,
      toString: style.toString,
      [Symbol.toPrimitive]: style[Symbol.toPrimitive],
    };
    fixture.parts[0]!.style = missingNameLocal;
    expect(() => readWpsDocumentStyles(fixture.app, fixture.document)).toThrow(/原有样式/u);
    expect(unexpectedReads).toBe(0);
  });

  it('NameLocal 采用有界名称，原始字符串仍保留原有读取行为', () => {
    for (const style of [{ NameLocal: 'x'.repeat(256) }, 'x'.repeat(257)]) {
      const fixture = setup([{ text: '正文\r', style, tableCount: 0, listType: 0, storyType: 1 }]);
      const state = readWpsDocumentStyles(fixture.app, fixture.document);
      expect(state.paragraphs[0]?.style).toBe('Other');
      expect(state.targets[0]?.nativeStyle).toBe(
        typeof style === 'string' ? style : style.NameLocal,
      );
    }
  });

  it.each(['标题 1', ' 正文 '])('源/副本 NameLocal 变为 %s 时仍严格拒绝', (nameLocal) => {
    const fixture = setup([
      { text: '正文\r', style: { NameLocal: '正文' }, tableCount: 0, listType: 0, storyType: 1 },
    ]);
    fixture.parts[0]!.duplicate = (range) => {
      const duplicate = Object.create(range) as WpsRange;
      Object.defineProperty(duplicate, 'Style', { value: { NameLocal: nameLocal } });
      return duplicate;
    };
    expect(() => readWpsDocumentStyles(fixture.app, fixture.document)).toThrow(/范围已改变/u);
    expect(fixture.styleWrites).toStrictEqual([]);
  });

  it('同一 Style 代理的 NameLocal 在两次读取间改变时仍拒绝', () => {
    let reads = 0;
    const fixture = setup([
      {
        text: '正文\r',
        style: {
          get NameLocal() {
            reads += 1;
            return reads === 1 ? '正文' : '标题 1';
          },
        },
        tableCount: 0,
        listType: 0,
        storyType: 1,
      },
    ]);
    expect(() => readWpsDocumentStyles(fixture.app, fixture.document)).toThrow(/范围已改变/u);
    expect(fixture.styleWrites).toStrictEqual([]);
  });

  it('NameLocal 对象可用于 BID 只读工作流，但不能绕过全文样式写入保护', async () => {
    const style = { NameLocal: '正文' };
    const fixture = setup([
      { text: '投标人必须提供营业执照。\r', style, tableCount: 0, listType: 0, storyType: 1 },
    ]);
    const host = new WpsAdapter('text', () => fixture.app);
    const registry = new FeatureRegistry([bidChecklist]);
    expect(registry.unavailableReason(bidChecklist, host.info)).toBeUndefined();
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    const runner = new TaskRunner(host, registry);
    const prepared = await runner.prepare('document.bidChecklist');
    expect(prepared.changesDocument).toBe(false);
    const result = await runner.execute(prepared.id);
    expect(result.findings).toHaveLength(1);
    expect(result.canUndo).toBe(false);
    await expect(
      host.apply(
        { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
        before,
      ),
    ).rejects.toMatchObject({ code: 'UNAVAILABLE', message: expect.stringContaining('已阻止') });
    expect(fixture.parts[0]!.style).toBe(style);
    expect(fixture.styleWrites).toStrictEqual([]);
    expect(await host.readSelection({ includeDocumentParagraphs: true })).toStrictEqual(before);
  });

  it('supports 允许分组枚举，但拒绝冲突、重复、缺失和非整数运行时值', () => {
    const fixture = setup();
    fixture.app.Enum = {
      WdBuiltinStyle: {
        wdStyleNormal: -1,
        wdStyleHeading1: -2,
        wdStyleHeading2: -3,
        wdStyleHeading3: -4,
      },
      WdListType: { wdListNoNumbering: 0 },
      WdStoryType: { wdMainTextStory: 1 },
    } as unknown as NonNullable<WpsApplication['Enum']>;
    expect(readWpsDocumentStyles(fixture.app, fixture.document).paragraphs).toHaveLength(1);

    fixture.app.Enum!.wdStyleHeading1 = -1;
    expect(() => readWpsDocumentStyles(fixture.app, fixture.document)).toThrow(/枚举/u);
    fixture.app.Enum = {
      wdStyleNormal: 1.5,
      wdStyleHeading1: -2,
      wdStyleHeading2: -3,
      wdStyleHeading3: -4,
      wdListNoNumbering: 0,
      wdMainTextStory: 1,
    };
    expect(() => readWpsDocumentStyles(fixture.app, fixture.document)).toThrow(/枚举/u);
    expect(() => nativeWpsStyle(fixture.app, 'Heading1')).toThrow(/枚举/u);
  });

  it('在写入前同时识别运行时枚举值和本地化 Normal 样式名', () => {
    const fixture = setup();
    expect(isWpsNormalStyle(fixture.app, -1)).toBe(true);
    expect(isWpsNormalStyle(fixture.app, 'Normal')).toBe(true);
    expect(isWpsNormalStyle(fixture.app, '正文')).toBe(true);
    expect(isWpsNormalStyle(fixture.app, 'Nor_mal')).toBe(false);
    expect(isWpsNormalStyle(fixture.app, -2)).toBe(false);
  });

  it.each([
    [
      'missing table count',
      (part: Part) => {
        (part as { tableCount?: number }).tableCount = undefined as unknown as number;
      },
    ],
    [
      'negative table count',
      (part: Part) => {
        part.tableCount = -1;
      },
    ],
    [
      'fractional table count',
      (part: Part) => {
        part.tableCount = 0.5;
      },
    ],
    [
      'missing list type',
      (part: Part) => {
        (part as { listType?: number }).listType = undefined as unknown as number;
      },
    ],
    [
      'negative list type',
      (part: Part) => {
        part.listType = -1;
      },
    ],
    [
      'unknown story',
      (part: Part) => {
        part.storyType = 99;
      },
    ],
    [
      'missing style',
      (part: Part) => {
        (part as { style?: string | number }).style = undefined;
      },
    ],
  ] as const)('对 %s 拒绝全文读取', (_name, corrupt) => {
    const fixture = setup();
    corrupt(fixture.parts[0]!);
    expect(() => readWpsDocumentStyles(fixture.app, fixture.document)).toThrow();
    expect(supportsWpsDocumentStyles(fixture.app)).toBe(false);
  });

  it('要求当前文档和每个段落都有可验证归属，姓名相同不能冒充同一文档', () => {
    const fixture = setup();
    fixture.app.ActiveDocument = { ...fixture.document, FullName: 'C:\\other\\文档.docx' };
    expect(() => readWpsDocumentStyles(fixture.app, fixture.document)).toThrow(/不属于当前文档/u);
    fixture.app.ActiveDocument = fixture.document;

    fixture.parts[0]!.owner = {
      Name: fixture.document.Name,
      FullName: 'C:\\other\\文档.docx',
    };
    expect(() => readWpsDocumentStyles(fixture.app, fixture.document)).toThrow(/不属于当前文档/u);
    fixture.parts[0]!.owner = { Name: fixture.document.Name };
    expect(() => readWpsDocumentStyles(fixture.app, fixture.document)).toThrow(/不属于当前文档/u);
  });

  it('要求 Duplicate 为独立且文本、位置、样式、列表和表格状态一致的范围', () => {
    const fixture = setup();
    fixture.parts[0]!.duplicate = (range) => range;
    expect(() => readWpsDocumentStyles(fixture.app, fixture.document)).toThrow(/独立/u);

    fixture.parts[0]!.duplicate = (range) => {
      const duplicate = Object.create(range) as WpsRange;
      Object.defineProperty(duplicate, 'Text', { value: '被换掉的文本\r' });
      return duplicate;
    };
    expect(() => readWpsDocumentStyles(fixture.app, fixture.document)).toThrow(/范围已改变/u);
  });

  it('段落数和总文本长度在读取前拒绝，达到上限则仍允许', () => {
    const tooMany = setup(
      Array.from({ length: MAX_DOCUMENT_PARAGRAPHS + 1 }, () => ({
        text: '\r',
        style: -1,
        tableCount: 0,
        listType: 0,
        storyType: 1,
      })),
    );
    expect(() => readWpsDocumentStyles(tooMany.app, tooMany.document)).toThrow(/段落超出/u);

    const tooLong = setup([
      {
        text: '长'.repeat(MAX_DOCUMENT_TEXT + 1),
        style: -1,
        tableCount: 0,
        listType: 0,
        storyType: 1,
      },
    ]);
    expect(() => readWpsDocumentStyles(tooLong.app, tooLong.document)).toThrow(/字符数超出/u);
    expect(supportsWpsDocumentStyles(tooLong.app)).toBe(false);

    const atLimit = setup([
      { text: '长'.repeat(MAX_DOCUMENT_TEXT), style: -1, tableCount: 0, listType: 0, storyType: 1 },
    ]);
    expect(readWpsDocumentStyles(atLimit.app, atLimit.document).paragraphs[0]!.text).toHaveLength(
      MAX_DOCUMENT_TEXT,
    );
  });

  it('对不连续和正文以外的段落范围失败关闭', () => {
    const fixture = setup([
      { text: '第一段\r', style: -1, tableCount: 0, listType: 0, storyType: 1 },
      { text: '第二段\r', style: -1, tableCount: 0, listType: 0, storyType: 1 },
    ]);
    fixture.parts[1]!.duplicate = (range) => {
      const duplicate = Object.create(range) as WpsRange;
      Object.defineProperty(duplicate, 'Start', { value: range.Start + 1 });
      return duplicate;
    };
    expect(() => readWpsDocumentStyles(fixture.app, fixture.document)).toThrow(/范围已改变/u);

    fixture.parts[1]!.duplicate = undefined;
    fixture.parts[1]!.storyType = 2;
    expect(() => readWpsDocumentStyles(fixture.app, fixture.document)).toThrow(/正文范围/u);
  });

  it('正向能力探测只证明当前文档的同步只读接口可用', () => {
    const fixture = setup();
    expect(supportsWpsDocumentStyles(fixture.app)).toBe(true);
    expect(fixture.parts[0]!.style).toBe(-1);
    expect(fixture.app.ActiveDocument).toBe(fixture.document);
  });

  it('全文预览仍可读取，但没有保留契约时在第一个 Style 写入前拒绝整组应用', async () => {
    const fixture = setup([
      { text: '第一章 范围\r', style: -1, tableCount: 0, listType: 0, storyType: 1 },
      { text: '一、说明\r', style: '正文', tableCount: 0, listType: 0, storyType: 1 },
    ]);
    const host = new WpsAdapter('text', () => fixture.app);
    expect(host.info.capabilities).toContain('text.documentRead');
    expect(host.info.capabilities).not.toContain('text.documentStyles');
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    expect(before.documentParagraphs).toHaveLength(2);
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
    ).rejects.toMatchObject({ code: 'UNAVAILABLE', message: expect.stringContaining('已阻止') });
    expect(fixture.styleWrites).toStrictEqual([]);
    expect(await host.readSelection({ includeDocumentParagraphs: true })).toStrictEqual(before);
    await expect(
      host.undo({ token: 'not-created', message: '', canUndo: true }),
    ).rejects.toMatchObject({
      code: 'EXPIRED_TASK',
    });
  });

  it('整组中后一个目标不可写时不先修改前一个目标', async () => {
    const fixture = setup([
      { text: '第一章 范围\r', style: -1, tableCount: 0, listType: 0, storyType: 1 },
      { text: '一、说明\r', style: 'Other', tableCount: 0, listType: 0, storyType: 1 },
    ]);
    const host = new WpsAdapter('text', () => fixture.app);
    // A retained legacy capability must still pass the existing whole-group guard.
    host.info.capabilities = [...host.info.capabilities, 'text.documentStyles'];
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
    ).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(fixture.styleWrites).toStrictEqual([]);
  });

  it('旧恢复凭证也不能绕过保留检查调用 Style setter', async () => {
    const fixture = setup();
    const host = new WpsAdapter('text', () => fixture.app);
    const before = await host.readSelection({ includeDocumentParagraphs: true });
    const state = readWpsDocumentStyles(fixture.app, fixture.document);
    Object.assign(host, {
      documentStyleChange: {
        token: 'retained-old-receipt',
        documentId: before.documentId,
        before,
        after: before,
        plan: {
          type: 'text.documentStyles',
          assignments: [{ paragraphIndex: 0, style: 'Heading1' }],
        },
        state,
      },
    });
    await expect(
      host.undo({ token: 'retained-old-receipt', message: '', canUndo: true }),
    ).rejects.toMatchObject({ code: 'UNAVAILABLE', message: expect.stringContaining('已阻止') });
    expect(fixture.styleWrites).toStrictEqual([]);
    expect(await host.readSelection({ includeDocumentParagraphs: true })).toStrictEqual(before);
  });
});
