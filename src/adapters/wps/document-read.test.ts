import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { FeatureRegistry } from '../../core/registry';
import { TaskRunner } from '../../core/runner';
import {
  assertSameSelection,
  assertSelectionLimit,
  MAX_DOCUMENT_PARAGRAPHS,
  MAX_DOCUMENT_TEXT,
} from '../../core/selection';
import { bidChecklist } from '../../features/bid-checklist/feature';
import { FeatureForms } from '../../ui/FeatureForms';
import { readWpsDocumentText } from './document-read';
import { readWpsDocumentStyles } from './document-styles';
import { WpsAdapter } from './adapter';
import type { WpsApplication, WpsDocument, WpsRange } from './bridge';
import {
  BID_BOUNDARY_FEATURE,
  getBidBoundaryView,
  readBidBoundarySelection,
  startBidBoundary,
} from '../../dev/bid-boundary';

interface Part {
  text: string;
  tableCount: number;
  storyType?: number;
  owner?: WpsDocument;
  duplicate?: (range: WpsRange) => WpsRange;
}

function setup(
  parts: Part[] = [
    { text: '投标人必须提供营业执照。\r', tableCount: 0 },
    { text: '必须提交盖章附件😀。\r\u0007', tableCount: 1 },
  ],
) {
  const document: WpsDocument = { Name: '混合正文.docx', FullName: 'C:\\docs\\混合正文.docx' };
  const styleRead = vi.fn((): never => {
    throw new Error('Style is unavailable on this native paragraph');
  });
  const listRead = vi.fn((): never => {
    throw new Error('ListFormat is unavailable on this native paragraph');
  });
  const writes = vi.fn();
  const rangeAt = (part: Part, start: number): WpsRange => ({
    get Text() {
      return part.text;
    },
    Start: start,
    get End() {
      return start + part.text.length;
    },
    Font: { Size: 12 },
    get Document() {
      return part.owner ?? document;
    },
    get Duplicate() {
      return part.duplicate?.(this) ?? rangeAt(part, start);
    },
    get StoryType() {
      return part.storyType ?? 1;
    },
    Tables: {
      get Count() {
        return part.tableCount;
      },
    },
    get Style() {
      return styleRead();
    },
    set Style(value) {
      writes(value);
    },
    get ListFormat() {
      return listRead();
    },
  });
  const content: WpsRange = {
    get Text() {
      return parts.map((part) => part.text).join('');
    },
    Start: 0,
    get End() {
      return this.Text.length;
    },
    Font: { Size: 12 },
    Document: document,
    get Duplicate() {
      return this;
    },
    StoryType: 1,
    Paragraphs: {
      get Count() {
        return parts.length;
      },
      Item(index) {
        return {
          Range: rangeAt(
            parts[index - 1]!,
            parts.slice(0, index - 1).reduce((sum, part) => sum + part.text.length, 0),
          ),
        };
      },
    },
  };
  document.Content = content;
  const app: WpsApplication = {
    ActiveDocument: document,
    Selection: { Start: 0, End: 0, Text: '' },
    Enum: {
      wdMainTextStory: 1,
      wdStyleNormal: -1,
      wdStyleHeading1: -2,
      wdStyleHeading2: -3,
      wdStyleHeading3: -4,
      wdListNoNumbering: 0,
    },
  };
  const host = new WpsAdapter('text', () => app);
  const runner = new TaskRunner(host, new FeatureRegistry([bidChecklist]));
  return { parts, document, content, app, host, runner, styleRead, listRead, writes };
}

afterEach(() => {
  vi.unstubAllEnvs();
  vi.restoreAllMocks();
});

describe('WPS BID 只读正文契约', () => {
  it('读取末集合不稳定仍按原条件拒绝，未完整读取不制造边界事件或导出错误原文', async () => {
    vi.stubEnv('DEV', true);
    const { host, content, document } = setup();
    const count = vi.spyOn(content.Paragraphs!, 'Count', 'get');
    count.mockReturnValueOnce(2).mockReturnValueOnce(3);
    startBidBoundary(host, 'wps-unstable', document.Name, document.Name);
    await expect(
      readBidBoundarySelection(host, BID_BOUNDARY_FEATURE, 'prepare', {
        includeDocumentTextParagraphs: true,
      }),
    ).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(count).toHaveBeenCalledTimes(2);
    expect(getBidBoundaryView(host).eventCount).toBe(0);
    expect(getBidBoundaryView(host).json).not.toContain('全文内容在读取时发生变化');
  });

  it('同次边界记录owner、Range/独立Duplicate及末尾核验，原生getter轨迹与关闭时完全一致', async () => {
    vi.stubEnv('DEV', true);
    const fixture = setup();
    const trace: string[] = [];
    const cache = new WeakMap<object, object>();
    function tracked(value: unknown, path: string): unknown {
      if (value === null || typeof value !== 'object') return value;
      const cached = cache.get(value);
      if (cached) return cached;
      const proxy = new Proxy(value, {
        get(target, key, receiver) {
          const name = `${path}.${String(key)}`;
          trace.push(name);
          const next = Reflect.get(target, key, receiver);
          return typeof next === 'function'
            ? (...args: unknown[]) => tracked(Reflect.apply(next, receiver, args), `${name}()`)
            : tracked(next, name);
        },
      });
      cache.set(value, proxy);
      return proxy;
    }
    const app = tracked(fixture.app, 'app') as WpsApplication;
    const host = new WpsAdapter('text', () => app);
    const baseline = await host.readSelection({ includeDocumentTextParagraphs: true });
    const originalTrace = [...trace];
    trace.length = 0;
    startBidBoundary(host, 'wps-r1', fixture.document.Name, fixture.document.Name);
    const snapshot = await readBidBoundarySelection(host, BID_BOUNDARY_FEATURE, 'form-entry', {
      includeDocumentTextParagraphs: true,
    });
    expect(trace).toEqual(originalTrace);
    expect(snapshot).toEqual(baseline);
    const event = JSON.parse(getBidBoundaryView(host).json).events[0];
    expect(event.snapshot).toEqual(snapshot);
    expect(event.native).toMatchObject({
      host: 'wps',
      documentName: fixture.document.Name,
      documentFullName: fixture.document.FullName,
      content: {
        owner: {
          name: fixture.document.Name,
          sameExpectedDocumentReference: true,
          fullNameRead: false,
        },
        storyType: 1,
        start: 0,
        end: fixture.parts.reduce((sum, { text }) => sum + text.length, 0),
        text: fixture.parts.map(({ text }) => text).join(''),
        paragraphsCount: 2,
      },
      stability: {
        paragraphCount: 2,
        documentName: fixture.document.Name,
        documentFullName: fixture.document.FullName,
        contentStart: 0,
        contentStoryType: 1,
        concatenatedTextMatches: true,
        stable: true,
      },
    });
    let offset = 0;
    expect(event.native.paragraphs).toEqual(
      fixture.parts.map(({ text, tableCount }, order) => {
        const range = {
          owner: {
            name: fixture.document.Name,
            sameExpectedDocumentReference: true,
            fullNameRead: false,
          },
          storyType: 1,
          start: offset,
          end: offset + text.length,
          text,
          tablesCount: tableCount,
        };
        offset += text.length;
        return {
          order,
          nativeIndex: order + 1,
          range,
          duplicate: range,
          independentDuplicate: true,
        };
      }),
    );
    expect(fixture.styleRead).not.toHaveBeenCalled();
    expect(fixture.listRead).not.toHaveBeenCalled();
    expect(fixture.writes).not.toHaveBeenCalled();
    vi.stubEnv('DEV', false);
    trace.length = 0;
    const production = await readBidBoundarySelection(host, BID_BOUNDARY_FEATURE, 'prepare', {
      includeDocumentTextParagraphs: true,
    });
    expect(trace).toEqual(originalTrace);
    expect(production).toEqual(baseline);
    const observer = vi.fn();
    readWpsDocumentText(app, app.ActiveDocument!, observer);
    expect(observer).not.toHaveBeenCalled();
  });

  it('真实prepare和execute-preflight独立关联；取消不制造preflight或补读', async () => {
    vi.stubEnv('DEV', true);
    const { host, runner, document } = setup();
    const apply = vi.spyOn(host, 'apply');
    const read = vi.spyOn(host, 'readSelection');
    startBidBoundary(host, 'wps-runner-r1', document.Name, document.Name);
    const cancelled = await runner.prepare(BID_BOUNDARY_FEATURE);
    runner.cancel(cancelled.id);
    await expect(runner.execute(cancelled.id)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
    const prepared = await runner.prepare(BID_BOUNDARY_FEATURE);
    await runner.execute(prepared.id);
    expect(read).toHaveBeenCalledTimes(3);
    expect(
      JSON.parse(getBidBoundaryView(host).json).events.map(({ stage }: { stage: string }) => stage),
    ).toEqual(['prepare', 'prepare', 'execute-preflight']);
    expect(apply).not.toHaveBeenCalled();
  });

  it('独立observer异常不改变原读取返回，空文档仍保留原有一项', () => {
    const { app, document } = setup([{ text: '', tableCount: 0 }]);
    const baseline = readWpsDocumentText(app, document);
    const observer = vi.fn(() => {
      throw new Error('diagnostic only');
    });
    expect(readWpsDocumentText(app, document, observer)).toEqual(baseline);
    expect(observer).toHaveBeenCalledWith(
      expect.objectContaining({
        content: expect.objectContaining({ paragraphsCount: 1, text: '', start: 0, end: 0 }),
        paragraphs: [
          expect.objectContaining({ order: 0, range: expect.objectContaining({ text: '' }) }),
        ],
      }),
    );
  });

  it('样式和列表接口不可用时仍能核对正文与表内要求，且不读取或写入这些属性', async () => {
    const fixture = setup();
    const prepared = await fixture.runner.prepare('document.bidChecklist');
    const result = await fixture.runner.execute(prepared.id);
    expect(result.findings).toHaveLength(2);
    expect(result.findings?.[1]).toMatchObject({
      row: 1,
      startOffset: 0,
      endOffset: '必须提交盖章附件😀。'.length,
      description: expect.stringContaining('表格内'),
    });
    expect(result.canUndo).toBe(false);
    expect(fixture.styleRead).not.toHaveBeenCalled();
    expect(fixture.listRead).not.toHaveBeenCalled();
    expect(fixture.writes).not.toHaveBeenCalled();
  });

  it('只要求可验证的正文枚举，不读取样式/列表枚举或生成样式写入资格', async () => {
    const fixture = setup();
    fixture.app.Enum = { WdStoryType: { wdMainTextStory: 1 } };
    const snapshot = await fixture.host.readSelection({ includeDocumentTextParagraphs: true });
    expect(snapshot.documentTextParagraphs).toStrictEqual([
      { index: 0, text: fixture.parts[0]!.text, inTable: false },
      { index: 1, text: fixture.parts[1]!.text, inTable: true },
    ]);
    expect(snapshot.documentParagraphs).toBeUndefined();
    expect(snapshot.documentStyleWriteEligibility).toBeUndefined();
    expect(snapshot.documentStyleReadDiagnostics).toBeUndefined();
    expect(snapshot.targetId).toBe('document-body');
    expect(fixture.styleRead).not.toHaveBeenCalled();
    expect(fixture.listRead).not.toHaveBeenCalled();
    expect(await fixture.host.readSelection({ includeDocumentTextParagraphs: true })).toEqual(
      snapshot,
    );
  });

  it('显式样式读取和样式写入继续失败关闭，窄正文快照不能授予写入', async () => {
    const fixture = setup();
    const snapshot = await fixture.host.readSelection({ includeDocumentTextParagraphs: true });
    expect(() => readWpsDocumentStyles(fixture.app, fixture.document)).toThrow();
    await expect(
      fixture.host.readSelection({
        includeDocumentParagraphs: true,
        includeDocumentTextParagraphs: true,
      }),
    ).rejects.toMatchObject({ code: 'UNAVAILABLE' });
    await expect(
      fixture.host.apply(
        { type: 'text.documentStyles', assignments: [{ paragraphIndex: 0, style: 'Heading1' }] },
        snapshot,
      ),
    ).rejects.toMatchObject({ code: 'UNAVAILABLE', message: expect.stringContaining('已阻止') });
    expect(fixture.writes).not.toHaveBeenCalled();
  });

  it.each([
    ['缺失', undefined],
    ['小数', 1.5],
    ['组内冲突', { wdMainTextStory: 2 }],
  ] as const)('正文枚举%s仍拒绝，不猜测主正文常量', async (_name, value) => {
    const fixture = setup();
    fixture.app.Enum =
      typeof value === 'object'
        ? { wdMainTextStory: 1, WdStoryType: value }
        : { wdMainTextStory: value };
    await expect(
      fixture.host.readSelection({ includeDocumentTextParagraphs: true }),
    ).rejects.toMatchObject({ code: 'UNAVAILABLE' });
    expect(fixture.styleRead).not.toHaveBeenCalled();
    expect(fixture.writes).not.toHaveBeenCalled();
  });

  it.each([undefined, -1, 0.5, Number.NaN])('表格计数%s不可核实时拒绝', (tableCount) => {
    const fixture = setup([{ text: '必须提交文件。\r', tableCount: tableCount as number }]);
    expect(() => readWpsDocumentText(fixture.app, fixture.document)).toThrow(/表格范围/u);
  });

  it('保留单元格结束标记作为表内信号，UTF-16正文不做trim或替换', () => {
    const fixture = setup([{ text: '  必须保留日志😀。\r\u0007', tableCount: 0 }]);
    const state = readWpsDocumentText(fixture.app, fixture.document);
    expect(state.paragraphs).toStrictEqual([
      { index: 0, text: '  必须保留日志😀。\r\u0007', inTable: true },
    ]);
    expect(JSON.parse(state.revision)[2]).toEqual([[0, fixture.parts[0]!.text.length, 0]]);
  });

  it('正文以外的story和同名其他文档均拒绝', () => {
    const fixture = setup();
    fixture.parts[1]!.storyType = 2;
    expect(() => readWpsDocumentText(fixture.app, fixture.document)).toThrow(/正文范围/u);
    fixture.parts[1]!.storyType = 1;
    fixture.parts[1]!.owner = { Name: fixture.document.Name, FullName: 'C:\\other\\混合正文.docx' };
    expect(() => readWpsDocumentText(fixture.app, fixture.document)).toThrow(/不属于当前文档/u);
    fixture.parts[1]!.owner = { Name: fixture.document.Name };
    expect(() => readWpsDocumentText(fixture.app, fixture.document)).toThrow(/不属于当前文档/u);
  });

  it('首尾均验证当前文档，读取中切换活动文档不返回旧快照', () => {
    const fixture = setup();
    fixture.parts[1]!.duplicate = (range) => {
      fixture.app.ActiveDocument = { Name: fixture.document.Name, FullName: 'C:\\other.docx' };
      return Object.create(range) as WpsRange;
    };
    expect(() => readWpsDocumentText(fixture.app, fixture.document)).toThrow(/不属于当前文档/u);
  });

  it.each(['Start', 'Text', 'Tables', 'Duplicate'] as const)(
    '源/副本%s不一致或不独立时拒绝',
    (field) => {
      const fixture = setup();
      fixture.parts[0]!.duplicate = (range) => {
        if (field === 'Duplicate') return range;
        const duplicate = Object.create(range) as WpsRange;
        Object.defineProperty(duplicate, field, {
          value:
            field === 'Start' ? range.Start + 1 : field === 'Text' ? '替换正文\r' : { Count: 2 },
        });
        return duplicate;
      };
      expect(() => readWpsDocumentText(fixture.app, fixture.document)).toThrow();
      expect(fixture.styleRead).not.toHaveBeenCalled();
      expect(fixture.writes).not.toHaveBeenCalled();
    },
  );

  it('读取期间正文改变时拒绝，不将混合时点的结果作为稳定正文', () => {
    const fixture = setup();
    fixture.parts[0]!.duplicate = (range) => {
      fixture.parts[0]!.text = '正文读取时发生改变。\r';
      return Object.create(range) as WpsRange;
    };
    expect(() => readWpsDocumentText(fixture.app, fixture.document)).toThrow(/范围已改变/u);
  });

  it.each(['text', 'table'] as const)(
    '预览后%s改变时确认按同一窄flag重读并拒绝STALE',
    async (field) => {
      const fixture = setup();
      const read = vi.spyOn(fixture.host, 'readSelection');
      const prepared = await fixture.runner.prepare('document.bidChecklist');
      if (field === 'text') fixture.parts[0]!.text = '投标人必须提供新的文件。\r';
      else fixture.parts[0]!.tableCount = 1;
      await expect(fixture.runner.execute(prepared.id)).rejects.toMatchObject({
        code: 'STALE_SELECTION',
      });
      expect(read).toHaveBeenNthCalledWith(1, { includeDocumentTextParagraphs: true });
      expect(read).toHaveBeenNthCalledWith(2, { includeDocumentTextParagraphs: true });
      expect(fixture.runner.history).toEqual([]);
      expect(fixture.writes).not.toHaveBeenCalled();
    },
  );

  it('保留1500段和120000 UTF-16上限，超过上限准确拒绝', () => {
    const fixture = setup(
      Array.from({ length: MAX_DOCUMENT_PARAGRAPHS }, () => ({ text: '\r', tableCount: 0 })),
    );
    expect(readWpsDocumentText(fixture.app, fixture.document).paragraphs).toHaveLength(
      MAX_DOCUMENT_PARAGRAPHS,
    );
    fixture.parts.push({ text: '\r', tableCount: 0 });
    expect(() => readWpsDocumentText(fixture.app, fixture.document)).toThrow(/段落超出/u);
    fixture.parts.splice(0, fixture.parts.length, {
      text: 'x'.repeat(MAX_DOCUMENT_TEXT - 2) + '😀',
      tableCount: 0,
    });
    expect(readWpsDocumentText(fixture.app, fixture.document).paragraphs[0]!.text).toHaveLength(
      MAX_DOCUMENT_TEXT,
    );
    fixture.parts[0]!.text += '\r';
    expect(() => readWpsDocumentText(fixture.app, fixture.document)).toThrow(/字符数超出/u);
  });

  it('201候选仍准确提示并只报告前200条', async () => {
    const fixture = setup(
      Array.from({ length: 201 }, (_, index) => ({
        text: `${index + 1}. 必须提交证明材料。\r`,
        tableCount: 0,
      })),
    );
    const prepared = await fixture.runner.prepare('document.bidChecklist');
    expect(prepared.summary).toContain('共发现 201 条候选要求');
    expect(prepared.summary).toContain('只显示前 200 条');
    expect((await fixture.runner.execute(prepared.id)).findings).toHaveLength(200);
    expect(fixture.styleRead).not.toHaveBeenCalled();
    expect(fixture.writes).not.toHaveBeenCalled();
  });

  it('表单从窄字段展示完整641字符要求和表内来源，报告保留原终点并明确截短', async () => {
    const requirement = `必须提交${'长'.repeat(608)}LONG_REQUIREMENT_END_SENTINEL`;
    expect(requirement.length).toBe(641);
    const fixture = setup([{ text: requirement + '\r\u0007', tableCount: 1 }]);
    const selection = await fixture.host.readSelection({ includeDocumentTextParagraphs: true });
    const markup = renderToStaticMarkup(
      createElement(FeatureForms, {
        context: { feature: bidChecklist, selection },
        busy: false,
        onSubmit: () => undefined,
        onCancel: () => undefined,
      }),
    );
    expect(markup).toContain('第 1 段要求完整原文');
    expect(markup).toContain(requirement);
    expect(markup).toContain('（表格内）');
    expect(markup).toContain('段内 UTF-16 字符偏移 0–641');
    const prepared = await fixture.runner.prepare('document.bidChecklist');
    const result = await fixture.runner.execute(prepared.id);
    expect(result.findings?.[0]).toMatchObject({
      endOffset: 641,
      sourceExcerpt: requirement.slice(0, 500),
      description: expect.stringContaining('显示片段已截短'),
    });
  });

  it('窄字段本身纳入selectionKey和runner统一段落/字符限制', async () => {
    const fixture = setup();
    const snapshot = await fixture.host.readSelection({ includeDocumentTextParagraphs: true });
    const changed = structuredClone(snapshot);
    changed.documentTextParagraphs![0]!.inTable = true;
    expect(() => assertSameSelection(snapshot, changed)).toThrow();
    changed.documentTextParagraphs = Array.from(
      { length: MAX_DOCUMENT_PARAGRAPHS + 1 },
      (_, index) => ({
        index,
        text: '',
        inTable: false,
      }),
    );
    expect(() => assertSelectionLimit(changed)).toThrow(/1,500/u);
    changed.documentTextParagraphs = [
      { index: 0, text: 'x'.repeat(MAX_DOCUMENT_TEXT + 1), inTable: false },
    ];
    expect(() => assertSelectionLimit(changed)).toThrow(/120,000/u);
  });
});
