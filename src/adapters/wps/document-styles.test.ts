import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it, vi } from 'vitest';
import { createRuntime } from '../../app/runtime';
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
  readWpsDocumentStylePreview,
  readWpsDocumentStyles,
  supportsWpsDocumentStyles,
} from './document-styles';

interface Part {
  text: string;
  nativeLength?: number;
  style: NonNullable<WpsRange['Style']>;
  tableCount: number;
  listType: number;
  storyType: number;
  owner?: WpsDocument;
  format?: WpsRange['ParagraphFormat'];
  font?: WpsRange['Font'];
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
      const current = { start, end: start + (part.nativeLength ?? part.text.length) };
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
      get Font() {
        return part.font ?? { Size: 12 };
      },
      get ParagraphFormat() {
        return part.format;
      },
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
      return parts.reduce((length, part) => length + (part.nativeLength ?? part.text.length), 0);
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
  it.each([
    { includeDocumentStylePreview: true },
    { includeDocumentParagraphs: true },
    { includeDocumentTextParagraphs: true },
  ])('全文读取 %o 在最后一次正文读回时切换文件或窗口应丢弃旧结果', async (options) => {
    for (const change of ['document', 'window', 'application', 'saveAs']) {
      const { app, content, document, styleWrites } = setup();
      app.ActiveWindow = { Hwnd: 91 };
      let active = app;
      const host = new WpsAdapter('text', () => active);
      const before = content.Text;
      let reads = 0;
      vi.spyOn(content, 'Text', 'get').mockImplementation(() => {
        if (++reads === 2) {
          const other = { ...document, FullName: 'C:\\other\\文档.docx' };
          if (change === 'application') active = { ...app, ActiveDocument: other };
          if (change === 'document') app.ActiveDocument = other;
          if (change === 'window') app.ActiveWindow!.Hwnd = 92;
          if (change === 'saveAs') document.FullName = other.FullName;
        }
        return before;
      });
      await expect(host.readSelection(options), change).rejects.toMatchObject({
        code: 'STALE_SELECTION',
      });
      expect(styleWrites).toEqual([]);
    }
  });

  it('只读标题建议保留分页、段后间距与混合字形，原生格式读取仅限候选段', async () => {
    const normal = { style: '正文', tableCount: 0, listType: 0, storyType: 1 };
    const ignored = vi.fn(() => 2);
    const fixture = setup([
      {
        ...normal,
        text: '第一章 项目概况\r',
        format: { PageBreakBefore: -1, Alignment: 0, SpaceAfter: 8 },
        font: { Size: 11, Bold: 0 },
      },
      {
        ...normal,
        text: '1.2 服务范围\r',
        format: { PageBreakBefore: 0, Alignment: 2, SpaceAfter: 0 },
        font: { Size: 12, Bold: false },
      },
      {
        ...normal,
        text: '1.2.3 交付要求\r',
        format: { PageBreakBefore: false, Alignment: 0, SpaceAfter: 17 },
        font: { Size: 9999999, Bold: 9999999 },
      },
      ...[
        { text: '普通正文\r' },
        { text: '第二章 表格\r\u0007', tableCount: 1 },
        { text: '第三章 列表\r', listType: 3 },
        { text: '第四章 已有标题\r', style: '标题 1' },
      ].map((part) => ({
        ...normal,
        ...part,
        format: {
          get Alignment() {
            return ignored();
          },
        },
      })),
    ]);
    fixture.app.Enum!.WdParagraphAlignment = {
      wdAlignParagraphLeft: 0,
      wdAlignParagraphCenter: 1,
      wdAlignParagraphRight: 2,
      wdAlignParagraphJustify: 3,
    };
    const host = new WpsAdapter('text', () => fixture.app);
    const { runner } = createRuntime(host);
    const task = await runner.prepare('text.previewDocumentStyles');
    expect(task.summary).toContain('对照明细复查');
    const details = task.previewDetails!.map((d) => d.description);
    expect(details[0]).toContain('段前分页、左对齐、段后 8 磅、字号 11 磅、未加粗');
    expect(details[1]).toContain('段前不分页、右对齐、段后 0 磅');
    expect(details[2]).toContain('段后 17 磅、字号混合、粗细混合');
    const result = await runner.execute(task.id);
    for (const detail of details.slice(0, 3)) expect(result.message).toContain(detail);
    expect(result.message).not.toContain('9999999');
    expect(result.canUndo).toBe(false);
    expect(ignored).not.toHaveBeenCalled();
    expect(fixture.styleWrites).toEqual([]);
    expect(readWpsDocumentStyles(fixture.app, fixture.document).paragraphs[0]).not.toHaveProperty(
      'headingFormat',
    );
  });

  it('部分格式不可读或枚举冲突时保留建议，不猜测未确认的属性', async () => {
    const fixture = setup([
      {
        text: '第一章 复核\r',
        style: '正文',
        tableCount: 0,
        listType: 0,
        storyType: 1,
        format: {
          PageBreakBefore: 9999999,
          Alignment: 2,
          get SpaceAfter(): number {
            throw new Error('未提供');
          },
        },
        font: { Size: Number.NaN, Bold: -1 },
      },
    ]);
    Object.assign(fixture.app.Enum!, {
      wdAlignParagraphLeft: 0,
      wdAlignParagraphCenter: 1,
      wdAlignParagraphRight: 2,
      wdAlignParagraphJustify: 3,
      WdParagraphAlignment: { wdAlignParagraphRight: 7 },
    });
    const { runner } = createRuntime(new WpsAdapter('text', () => fixture.app));
    const task = await runner.prepare('text.previewDocumentStyles');
    expect(task.previewDetails?.[0]?.description).toBe(
      '第一章 复核 · 当前加粗，部分格式需手动核对',
    );
    expect((await runner.execute(task.id)).message).not.toMatch(
      /右对齐|未加粗|段前不分页|NaN|9999999/u,
    );
    expect(fixture.styleWrites).toEqual([]);
  });

  it('拒绝预览后仅改变标题格式，或原段和副本给出不同格式', async () => {
    const part: Part = {
      text: '第一章 概况\r',
      style: -1,
      tableCount: 0,
      listType: 0,
      storyType: 1,
      format: { PageBreakBefore: false, SpaceAfter: 17, Alignment: 0 },
      font: { Size: 9999999, Bold: 9999999 },
    };
    const fixture = setup([part]);
    Object.assign(fixture.app.Enum!, {
      wdAlignParagraphLeft: 0,
      wdAlignParagraphCenter: 1,
      wdAlignParagraphRight: 2,
      wdAlignParagraphJustify: 3,
    });
    const { runner } = createRuntime(new WpsAdapter('text', () => fixture.app));
    for (const change of [
      () => {
        part.format!.Alignment = 2;
      },
      () => {
        part.format!.SpaceAfter = 0;
      },
      () => {
        part.format!.PageBreakBefore = true;
      },
      () => {
        part.font!.Bold = 0;
      },
      () => {
        part.font!.Size = 12;
      },
      () => {
        part.format = undefined;
      },
    ]) {
      const stale = await runner.prepare('text.previewDocumentStyles');
      change();
      await expect(runner.execute(stale.id)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    }
    part.duplicate = (range) =>
      Object.defineProperty(Object.create(range), 'ParagraphFormat', {
        value: { SpaceAfter: 17 },
      }) as WpsRange;
    await expect(runner.prepare('text.previewDocumentStyles')).rejects.toMatchObject({
      code: 'STALE_SELECTION',
    });
    expect(runner.history).toHaveLength(0);
    expect(fixture.styleWrites).toEqual([]);
  });

  it('实际功能目录只提供标题预览，核对七段时按级别给建议并保留其他内容', async () => {
    const plain = { style: '正文', tableCount: 0, listType: 0, storyType: 1 };
    const fixture = setup([
      { ...plain, text: '第一章 项目概况\r', font: { Size: Number.NaN } },
      { ...plain, text: '1.2 服务范围\r' },
      { ...plain, text: '1.2.3 交付要求\r' },
      { ...plain, text: '一、列表\r', listType: 1 },
      { ...plain, text: '一、表格\r\u0007', tableCount: 1 },
      { ...plain, text: '第二章 原有标题\r', style: '标题 1' },
      { ...plain, text: '普通正文\r' },
    ]);
    const getApplication = vi.fn(() => fixture.app);
    const host = new WpsAdapter('text', getApplication);
    const { registry, runner } = createRuntime(host);
    const apply = vi.spyOn(host, 'apply');
    const markup = renderToStaticMarkup(
      createElement(FeatureBrowser, {
        features: registry.list().filter((item) => item.kinds.includes('text')),
        busy: false,
        unavailableReason: (feature) => registry.unavailableReason(feature, host.info),
        onPrepare: () => undefined,
        onOpenBatchTool: () => undefined,
      }),
    );
    expect(markup).toContain('aria-label="预览全文标题（只读）"');
    expect(markup).not.toContain('aria-label="统一全文标题"');
    expect(getApplication).not.toHaveBeenCalled();
    await expect(runner.prepare('text.documentStyles')).rejects.toMatchObject({
      code: 'UNAVAILABLE',
    });
    const cancelled = await runner.prepare('text.previewDocumentStyles');
    expect(cancelled.changesDocument).toBe(false);
    expect(cancelled.previewDetails?.[0]?.description).toContain(
      '请手动核对分页、对齐、段后间距、字号和加粗',
    );
    expect(cancelled.previewDetails?.map(({ label }) => label)).toEqual([
      '第 1 段 · 建议一级标题（Heading 1）',
      '第 2 段 · 建议二级标题（Heading 2）',
      '第 3 段 · 建议三级标题（Heading 3）',
      '第 4 段 · 跳过 · 列表项',
      '第 5 段 · 跳过 · 表格内段落',
      '第 6 段 · 跳过 · 已有标题样式',
      '第 7 段 · 跳过 · 未识别出明确的标题编号',
    ]);
    runner.cancel(cancelled.id);
    await expect(runner.execute(cancelled.id)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
    expect(runner.history).toHaveLength(0);
    const task = await runner.prepare('text.previewDocumentStyles');
    const result = await runner.execute(task.id);
    expect(result.message).toContain('1.2.3 交付要求');
    expect(result.message).not.toContain('一、列表');
    expect(result.canUndo).toBe(false);
    expect(apply).not.toHaveBeenCalled();
    expect(fixture.styleWrites).toEqual([]);
  });

  it('只读预览逐段标记不可读的样式，保留可核对的建议，不授予写入资格', async () => {
    const normal = { style: '正文', tableCount: 0, listType: 0, storyType: 1 };
    const fixture = setup([
      { ...normal, text: '第一章 范围\r' },
      { ...normal, text: '第二章 表格中的编号\r\u0007', tableCount: 1 },
      { ...normal, text: '\r\u0007', style: {} },
      { ...normal, text: '第三章 样式未知\r', style: { NameLocal: '' } },
      { ...normal, text: '1.2 服务范围\r' },
    ]);
    const host = new WpsAdapter('text', () => fixture.app);
    const { runner } = createRuntime(host);
    const apply = vi.spyOn(host, 'apply');
    const task = await runner.prepare('text.previewDocumentStyles');
    expect(task.changesDocument).toBe(false);
    expect(task.summary).toContain('2 段无法读取原有样式，请手动核对第 3、4 段');
    expect(task.previewDetails?.[2]?.description).toBe('（空段落）');
    expect(task.previewDetails?.[3]?.label).toContain('跳过 · 无法读取原有样式');
    const report = await runner.execute(task.id);
    expect(report.message).toContain('文档.docx');
    expect(report.message).toContain('第 1 段 · 建议一级标题');
    expect(report.message).toContain('第 5 段 · 建议二级标题');
    expect(report.message).not.toMatch(/表格中的编号|第三章 样式未知/u);
    expect(report.canUndo).toBe(false);
    expect(apply).not.toHaveBeenCalled();
    expect(supportsWpsDocumentStyles(fixture.app)).toBe(false);
    await expect(
      host.readSelection({ includeDocumentParagraphs: true, includeDocumentStylePreview: true }),
    ).rejects.toThrow(/第 3 段的原有样式/u);
    const stale = await runner.prepare('text.previewDocumentStyles');
    fixture.parts[3]!.style = '自定义样式';
    await expect(runner.execute(stale.id)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(fixture.styleWrites).toEqual([]);
  });

  it('只读预览保留真实空单元格和后续段号，仅把双读确认的表格行尾单列', async () => {
    const normal = { style: '正文', tableCount: 0, listType: 0, storyType: 1 };
    const cell = { ...normal, tableCount: 1, text: '\r\u0007', nativeLength: 1 };
    const { app, document, styleWrites } = setup([
      { ...cell, text: '甲\r\u0007', nativeLength: 2 },
      { ...cell, style: {} },
      { ...cell, style: {} },
      { ...cell },
      { ...cell },
      { ...cell, style: {} },
      { ...normal, text: '第一章 范围\r' },
    ]);
    const rowEnds = new Set([3, 6]);
    const point = (start: number, end: number): ReturnType<NonNullable<WpsDocument['Range']>> => ({
      Document: document,
      Start: start,
      End: end,
      Text: null,
      StoryType: 1,
      IsEndOfRowMark: rowEnds.has(start),
      get Duplicate() {
        return point(start, end);
      },
    });
    document.Range = point;
    const host = new WpsAdapter('text', () => app);
    const { runner } = createRuntime(host);
    const snapshot = await host.readSelection({ includeDocumentStylePreview: true });
    expect(snapshot.targetLabel).toBe('全文（5 个段落）');
    expect(snapshot.documentParagraphs?.map((p) => p.text).join('')).toBe(document.Content?.Text);
    expect(snapshot.documentParagraphs?.filter((p) => p.tableRowEnd).map((p) => p.index)).toEqual([
      2, 5,
    ]);
    const task = await runner.prepare('text.previewDocumentStyles');
    expect(task.summary).toContain('全文 5 段');
    expect(task.summary).toContain('另有 2 个表格行结束标记');
    expect(task.summary).toContain('1 段无法读取原有样式，请手动核对第 2 段。');
    expect(task.previewDetails?.[2]?.label).toBe('第 3 条 · 表格行结束标记');
    expect(task.previewDetails?.[6]?.label).toContain('第 7 段 · 建议一级标题');
    expect(supportsWpsDocumentStyles(app)).toBe(false);
    rowEnds.delete(3);
    await expect(runner.execute(task.id)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    document.Range = (start, end) => ({ ...point(start, end), Duplicate: point(start + 1, end) });
    const mismatched = await runner.prepare('text.previewDocumentStyles');
    expect(mismatched.summary).toContain('请手动核对第 2、3、6 段');
    document.Range = () => {
      throw new Error('Unsupported');
    };
    const fallback = await runner.prepare('text.previewDocumentStyles');
    expect(fallback.summary).toBe(mismatched.summary);
    expect(styleWrites).toEqual([]);
  });

  it('严格读数仅允许已确认的无样式行尾，后续段落保持原生索引', () => {
    const normal = { style: '正文', tableCount: 0, listType: 0, storyType: 1 };
    const { app, document, parts } = setup([
      { ...normal, tableCount: 1, text: '甲\r\u0007', nativeLength: 2 },
      { ...normal, tableCount: 1, text: '\r\u0007', nativeLength: 1, style: {} },
      { ...normal, text: '第一章 范围\r' },
    ]);
    const point = (start: number, end: number): ReturnType<NonNullable<WpsDocument['Range']>> => ({
      Document: document,
      Start: start,
      End: end,
      Text: null,
      StoryType: 1,
      IsEndOfRowMark: start === 2,
      get Duplicate() {
        return point(start, end);
      },
    });
    document.Range = point;
    const state = readWpsDocumentStyles(app, document);
    expect(state.paragraphs[1]?.tableRowEnd).toBe(true);
    expect(state.targets[1]).toBeUndefined();
    expect(state.targets[2]?.range.Text).toBe('第一章 范围\r');
    parts[1]!.style = '正文';
    expect(readWpsDocumentStyles(app, document).targets[1]).toBeUndefined();
    parts[1]!.style = {};
    document.Range = (start, end) => ({ ...point(start, end), IsEndOfRowMark: false });
    expect(() => readWpsDocumentStyles(app, document)).toThrow(/第 2 段/);
  });

  it.each([true, false])('标书保留表格空单元格和原段号，按收缩点区分行尾，DEV=%s', async (dev) => {
    vi.stubEnv('DEV', dev);
    try {
      const noStyle = vi.fn((): never => {
        throw new Error('不应访问样式或列表');
      });
      const cell = (text = '\r\u0007', nativeLength = 1): Part => ({
        text,
        tableCount: 1,
        storyType: 1,
        nativeLength,
        get style() {
          return noStyle();
        },
        get listType() {
          return noStyle();
        },
      });
      const { app, document, styleWrites } = setup([
        cell('甲\r\u0007', 2),
        cell(),
        cell(),
        { text: '投标人必须提供营业执照。\r', tableCount: 0, storyType: 1, style: -1, listType: 0 },
      ]);
      const point = (
        start: number,
        end: number,
      ): ReturnType<NonNullable<WpsDocument['Range']>> => ({
        Document: document,
        Start: start,
        End: end,
        Text: null,
        StoryType: 1,
        IsEndOfRowMark: start === 3,
        get Duplicate() {
          return point(start, end);
        },
      });
      document.Range = point;
      const host = new WpsAdapter('text', () => app);
      const { runner } = createRuntime(host);
      const read = () => host.readSelection({ includeDocumentTextParagraphs: true });
      const snapshot = await read();
      expect(snapshot.documentTextParagraphs?.map((p) => p.text).join('')).toBe(
        document.Content?.Text,
      );
      expect(
        snapshot.documentTextParagraphs?.filter((p) => p.tableRowEnd).map((p) => p.index),
      ).toEqual([2]);
      expect(snapshot.targetLabel).toBe('全文（3 个段落）');
      const task = await runner.prepare('document.bidChecklist');
      expect(task.summary).toContain('WPS 共返回 4 条，含 1 个表格行结束标记');
      expect(task.summary).toContain('非表格段落 1 个、表格内段落 2 个');
      expect((await runner.execute(task.id)).findings?.map((f) => f.row)).toEqual([3]);
      const pending = await runner.prepare('document.bidChecklist');
      document.Range = (a, b) => ({
        ...point(a, b),
        Duplicate: { ...point(a, b), IsEndOfRowMark: false },
      });
      await expect(runner.execute(pending.id)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
      expect((await read()).targetLabel).toBe('全文（4 个段落）');
      document.Range = (a, b) => ({
        ...point(a, b),
        Duplicate: {
          ...point(a, b),
          Document: { Name: document.Name, FullName: 'C:\\other\\文档.docx' },
        },
      });
      await expect(read()).rejects.toMatchObject({ code: 'STALE_SELECTION' });
      document.Range = undefined;
      expect((await read()).targetLabel).toBe('全文（4 个段落）');
      expect(styleWrites).toEqual([]);
      expect(noStyle).not.toHaveBeenCalled();
    } finally {
      vi.unstubAllEnvs();
    }
  });

  it.each([
    ['自定义样式', { style: { NameLocal: '样式甲' } }, { style: { NameLocal: '样式乙' } }],
    ['列表类型', { listType: 1 }, { listType: 2 }],
    ['表格数', { tableCount: 1 }, { tableCount: 2 }],
  ] as const)('只读报告拒绝分类相同但原生%s改变的预览', async (_, before, after) => {
    const plain = { style: '正文', tableCount: 0, listType: 0, storyType: 1 };
    const fixture = setup([
      { ...plain, text: '第一章 范围\r' },
      { ...plain, text: '保留的段落\r', ...before },
    ]);
    const { app, document, parts, styleWrites } = fixture;
    const { runner } = createRuntime(new WpsAdapter('text', () => app));
    const original = readWpsDocumentStylePreview(app, document);
    expect(original).not.toHaveProperty('targets');
    expect(original.revision).toBe(readWpsDocumentStyles(app, document).revision);
    const old = await runner.prepare('text.previewDocumentStyles');
    Object.assign(parts[1]!, after);
    expect(readWpsDocumentStylePreview(app, document).paragraphs).toEqual(original.paragraphs);
    await expect(runner.execute(old.id)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(runner.history).toHaveLength(0);
    const fresh = await runner.prepare('text.previewDocumentStyles');
    expect((await runner.execute(fresh.id)).message).toContain('第一章 范围');
    expect(styleWrites).toEqual([]);
  });

  it('只读预览也拒绝原段与副本样式的可读性不同，或正文范围改变', async () => {
    const fixture = setup();
    const { runner } = createRuntime(new WpsAdapter('text', () => fixture.app));
    fixture.parts[0]!.style = {};
    for (const [key, value] of [
      ['Style', '正文'],
      ['Text', '变动\r'],
      ['End', 50],
    ] as const) {
      fixture.parts[0]!.duplicate = (range) =>
        Object.defineProperty(Object.create(range), key, { value }) as WpsRange;
      await expect(runner.prepare('text.previewDocumentStyles')).rejects.toMatchObject({
        code: 'STALE_SELECTION',
      });
    }
    expect(fixture.styleWrites).toEqual([]);
  });

  it('只读标题检查在严格读取失败后可重试，段落变化使旧建议失效，上一笔修改仍能恢复', async () => {
    const fixture = setup([
      { text: '第一章 范围\r', style: '正文', tableCount: 0, listType: 0, storyType: 1 },
    ]);
    const selection = fixture.content.Paragraphs!.Item(1).Range;
    const font = { Size: 12 };
    Object.defineProperty(selection, 'Font', { get: () => font });
    fixture.parts[0]!.font = font;
    fixture.app.Selection = {
      Text: selection.Text,
      Start: selection.Start,
      End: selection.End,
      Font: font,
      Range: selection,
    };
    const host = new WpsAdapter('text', () => fixture.app);
    const { runner } = createRuntime(host);
    const previous = await runner.prepare('text.enlarge', { fontSize: 18 });
    await runner.execute(previous.id);
    const undo = vi.spyOn(host, 'undo');
    expect(font.Size).toBe(18);
    const enums = fixture.app.Enum;
    fixture.app.Enum = undefined;
    await expect(runner.prepare('text.previewDocumentStyles')).rejects.toMatchObject({
      code: 'UNAVAILABLE',
    });
    fixture.app.Enum = enums;
    const stale = await runner.prepare('text.previewDocumentStyles');
    fixture.parts[0]!.style = '标题 2';
    await expect(runner.execute(stale.id)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    const fresh = await runner.prepare('text.previewDocumentStyles');
    expect(fresh.previewDetails?.[0]?.label).toContain('已有标题样式');
    expect((await runner.execute(fresh.id)).canUndo).toBe(true);
    await runner.undo();
    expect(undo).toHaveBeenCalledWith(expect.objectContaining({ canUndo: true }));
    expect(font.Size).toBe(12);
    expect(runner.canUndo).toBe(false);
    expect(fixture.styleWrites).toEqual([]);
  });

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
