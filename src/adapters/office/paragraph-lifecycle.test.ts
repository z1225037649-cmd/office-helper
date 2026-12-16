import { afterEach, describe, expect, it, vi } from 'vitest';
import { OfficeAdapter } from './adapter';
import { FeatureRegistry } from '../../core/registry';
import { TaskRunner } from '../../core/runner';
import { features } from '../../features';

function setup() {
  const state = {
    text: '选中的文字',
    size: 18,
    bold: false,
    selected: 'original',
    selectionParagraphCount: undefined as number | undefined,
    selectionOoxml: undefined as string | undefined,
    paragraphOoxml: undefined as ((index: number) => string) | undefined,
    writes: [] as string[],
    nativeReads: [] as string[],
    numericRoundTrip: (value: number) => value,
    afterParagraphWrite: () => {},
    paragraphs: [
      {
        text: '第一段完整内容',
        alignment: 'Left',
        lineSpacing: 12,
        firstLineIndent: 0,
        leftIndent: 6,
        rightIndent: 8,
        isListItem: false,
      },
      {
        text: '第二段完整内容',
        alignment: 'Right',
        lineSpacing: 18,
        firstLineIndent: 12,
        leftIndent: 0,
        rightIndent: 4,
        isListItem: false,
      },
    ],
  };
  const trackedRanges = new Set<object>();
  const rangeIds = new WeakMap<object, string>();
  const pendingCollections: { loaded: boolean }[] = [];
  const paragraphXml = (index: number) =>
    state.paragraphOoxml?.(index) ??
    `<w:document><w:body><w:p><w:pPr><w:spacing w:line="${Math.round(state.paragraphs[index]!.lineSpacing * 20)}" w:lineRule="auto"/></w:pPr></w:p></w:body></w:document>`;

  function rangeFor(id: string): unknown {
    // Model the native regression: a range caches its child collection, whose
    // item paths fail when loaded again. A fresh range has fresh item paths.
    const collection = {
      loaded: false,
      items: state.paragraphs
        .slice(0, id === 'original' ? state.selectionParagraphCount : undefined)
        .map(
          (paragraph, index) =>
            new Proxy(
              {
                ...paragraph,
                load: vi.fn(),
                getRange: (location: string) => {
                  if (location !== 'Whole') throw new Error('Unsupported paragraph range location');
                  return {
                    getOoxml: () => {
                      state.nativeReads.push('paragraphGetOoxml');
                      return { value: paragraphXml(index) };
                    },
                  };
                },
              },
              {
                get: (target, key) =>
                  key in paragraph
                    ? paragraph[key as keyof typeof paragraph]
                    : target[key as keyof typeof target],
                set: (_target, key, value) => {
                  state.writes.push(String(key));
                  (paragraph as unknown as Record<string, unknown>)[String(key)] =
                    typeof value === 'number' &&
                    (key === 'lineSpacing' || key === 'firstLineIndent')
                      ? state.numericRoundTrip(value)
                      : value;
                  state.afterParagraphWrite();
                  return true;
                },
              },
            ),
        ),
      load: () => {
        state.nativeReads.push('paragraphs');
        pendingCollections.push(collection);
      },
    };
    const range = {
      get text() {
        return state.text;
      },
      font: {
        get size() {
          return state.size;
        },
        set size(value: number) {
          state.writes.push('size');
          state.size = value;
        },
        get bold() {
          return state.bold;
        },
        set bold(value: boolean) {
          state.writes.push('bold');
          state.bold = value;
        },
        load: vi.fn(),
      },
      paragraphs: collection,
      load: vi.fn(),
      track: () => {
        trackedRanges.add(range);
        return range;
      },
      untrack: () => trackedRanges.delete(range),
      compareLocationWith: (other: object) => ({
        value: id === rangeIds.get(other) ? 'Equal' : 'Before',
      }),
      getRange: (location: string) => {
        state.nativeReads.push('getRange');
        if (location !== 'Whole') throw new Error('Unsupported range location');
        return rangeFor(id);
      },
      getOoxml: () => {
        state.nativeReads.push('getOoxml');
        return {
          value:
            state.selectionOoxml ??
            `<w:document><w:body>${state.paragraphs
              .slice(0, id === 'original' ? state.selectionParagraphCount : undefined)
              .map(
                (p) =>
                  `<w:p><w:pPr><w:spacing w:line="${Math.round(p.lineSpacing * 20)}" w:lineRule="auto"/></w:pPr></w:p>`,
              )
              .join('')}</w:body></w:document>`,
        };
      },
    };
    rangeIds.set(range, id);
    return range;
  }

  const context = {
    document: { getSelection: () => rangeFor(state.selected) },
    sync: vi.fn(async () => {
      for (const collection of pendingCollections.splice(0)) {
        if (collection.loaded)
          throw Object.assign(new Error('ItemNotFound'), { code: 'ItemNotFound' });
        collection.loaded = true;
      }
    }),
  };
  vi.stubGlobal('Office', { context: { document: { url: 'file:///段落生命周期.docx' } } });
  vi.stubGlobal('Word', {
    LocationRelation: { equal: 'Equal' },
    RangeLocation: { whole: 'Whole' },
    run: async (...args: unknown[]) => (args.at(-1) as (ctx: typeof context) => unknown)(context),
  });
  const host = new OfficeAdapter('text', true);
  return {
    state,
    context,
    trackedRanges,
    host,
    runner: new TaskRunner(host, new FeatureRegistry(features)),
  };
}

afterEach(() => vi.unstubAllGlobals());

describe('Word 受跟踪选区的段落集合生命周期', () => {
  it('限制五个待恢复范围，淘汰、恢复和关闭时逐一释放原生句柄', async () => {
    const { host, state, trackedRanges, runner } = setup();
    for (const fontSize of [20, 22, 24, 26, 28, 30]) {
      await runner.execute((await runner.prepare('text.enlarge', { fontSize })).id);
    }
    expect(trackedRanges.size).toBe(6);
    expect(runner.undoHistory).toHaveLength(5);
    await runner.undo(runner.undoHistory[4]!.id);
    expect(state.size).toBe(20);
    expect(trackedRanges.size).toBe(1);
    await runner.execute((await runner.prepare('paragraph.center')).id);
    await runner.execute((await runner.prepare('text.bold')).id);
    expect(trackedRanges.size).toBe(3);
    host.dispose();
    expect(trackedRanges.size).toBe(0);
  });

  it.each(['setter', 'sync', 'readback'] as const)(
    '恢复时 %s 失败不产生成功记录，不允许重放已开始的写入',
    async (failure) => {
      const { host, state, context, runner, trackedRanges } = setup();
      await runner.execute((await runner.prepare('paragraph.center')).id);
      const change = Reflect.get(host, 'change');
      state.writes.length = 0;
      state.afterParagraphWrite = () => {
        if (state.writes.length !== 1) return;
        if (failure === 'setter') throw new Error('partial write');
        if (failure === 'sync') context.sync.mockRejectedValueOnce(new Error('lost response'));
        if (failure === 'readback') state.paragraphs[0]!.text += '另一次编辑';
      };
      await expect(runner.undo()).rejects.toMatchObject({
        code: failure === 'readback' ? 'STALE_SELECTION' : 'INVALID_PLAN',
        message: expect.stringContaining('可能已部分执行'),
      });
      expect(runner.canUndo).toBe(false);
      expect(runner.history).toHaveLength(1);
      const writes = [...state.writes];
      expect(writes).toHaveLength(failure === 'setter' ? 1 : 2);
      await expect(runner.undo()).rejects.toMatchObject({ code: 'UNAVAILABLE' });
      await expect(host.undo(change)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
      expect(state.writes).toEqual(writes);
      expect(trackedRanges.size).toBe(1);
      host.dispose();
      expect(trackedRanges.size).toBe(0);
    },
  );

  it('恢复前发现编辑时不写入，回到原状态后仍可恢复', async () => {
    const { host, state, runner } = setup();
    const original = structuredClone(state.paragraphs);
    await runner.execute((await runner.prepare('paragraph.center')).id);
    state.writes.length = 0;
    state.paragraphs[0]!.text += '手动输入';
    await expect(runner.undo()).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(state.writes).toEqual([]);
    expect(runner.canUndo).toBe(true);
    state.paragraphs[0]!.text = original[0]!.text;
    await runner.undo();
    expect(state.paragraphs).toEqual(original);
    expect(runner.history).toHaveLength(2);
    host.dispose();
  });

  it.each([1, 2])('Word 末尾边界占位不扩大 %i 个部分选中段落的写入和撤销范围', async (count) => {
    const { host, state, trackedRanges, runner } = setup();
    const boundary =
      '<w:p w14:paraId="60035E12" w14:textId="77777777" w:rsidR="00C14D9E" w:rsidRDefault="00C14D9E"/>';
    const section = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>';
    const wrap = (body: string) =>
      `<w:document><w:body>${body}${boundary}${section}</w:body></w:document>`;
    state.text = 'FICE';
    state.selectionParagraphCount = count;
    state.selectionOoxml = wrap('<w:p><w:r><w:t>FICE</w:t></w:r></w:p>'.repeat(count));
    state.paragraphOoxml = (index) =>
      wrap(
        `<w:p><w:pPr><w:spacing w:line="${Math.round(state.paragraphs[index]!.lineSpacing * 20)}" w:lineRule="auto"/></w:pPr></w:p>`,
      );
    const originals = structuredClone(state.paragraphs);
    const before = await host.readSelection();
    expect(before.paragraphs).toHaveLength(count);
    expect(before.paragraphs!.every((paragraph) => paragraph.spacingMode === 'multiple')).toBe(
      true,
    );
    const cancelled = await runner.prepare('paragraph.spacing', { lineSpacingMultiple: 1.2 });
    runner.cancel(cancelled.id);
    expect(state.writes).toEqual([]);
    await runner.execute(
      (await runner.prepare('paragraph.spacing', { lineSpacingMultiple: 1.2 })).id,
    );
    expect(state.paragraphs.slice(0, count).map((paragraph) => paragraph.lineSpacing)).toEqual(
      Array.from({ length: count }, () => 1.2 * 12),
    );
    expect(state.paragraphs.slice(count)).toEqual(originals.slice(count));
    state.selected = 'elsewhere';
    await runner.undo();
    state.selected = 'original';
    expect(await host.readSelection()).toEqual(before);
    expect(state.paragraphs).toEqual(originals);
    expect(state.writes.every((property) => property === 'lineSpacing')).toBe(true);
    host.dispose();
    expect(trackedRanges.size).toBe(0);
  });

  it.each([1, 2])('部分选区省略 pPr 时以 %i 个完整段落证明行距并严格恢复', async (count) => {
    const { host, state, trackedRanges, runner } = setup();
    state.text = 'FICE';
    state.selectionParagraphCount = count;
    state.selectionOoxml = `<w:document><w:body>${'<w:p><w:r><w:t>FICE</w:t></w:r></w:p>'.repeat(count)}</w:body></w:document>`;
    const originals = structuredClone(state.paragraphs);
    const before = await host.readSelection();
    expect(before.paragraphs).toHaveLength(count);
    const cancelled = await runner.prepare('paragraph.spacing', { lineSpacingMultiple: 1.2 });
    expect(before.paragraphs!.every((paragraph) => paragraph.spacingMode === 'multiple')).toBe(
      true,
    );
    runner.cancel(cancelled.id);
    expect(state.writes).toEqual([]);
    await runner.execute(
      (await runner.prepare('paragraph.spacing', { lineSpacingMultiple: 1.2 })).id,
    );
    expect(state.paragraphs.slice(0, count).map((paragraph) => paragraph.lineSpacing)).toEqual(
      Array.from({ length: count }, () => 1.2 * 12),
    );
    expect(state.paragraphs.slice(count)).toEqual(originals.slice(count));
    state.selected = 'elsewhere';
    await runner.undo();
    state.selected = 'original';
    expect(await host.readSelection()).toEqual(before);
    expect(state.paragraphs).toEqual(originals);
    expect(state.writes.every((property) => property === 'lineSpacing')).toBe(true);
    host.dispose();
    expect(trackedRanges.size).toBe(0);
  });

  it.each(['tbl', 'sdt', 'ins', 'del', 'pPrChange', 'moveFrom', 'moveTo'])(
    '完整段落证明不能绕过原选区的 %s 上下文拒绝',
    async (tag) => {
      const { host, state, runner } = setup();
      state.selectionParagraphCount = 1;
      state.selectionOoxml = `<w:document><w:body><w:${tag}><w:p><w:r><w:t>FICE</w:t></w:r></w:p></w:${tag}></w:body></w:document>`;
      await expect(
        runner.prepare('paragraph.spacing', { lineSpacingMultiple: 1.2 }),
      ).rejects.toMatchObject({ code: 'UNAVAILABLE' });
      expect(state.nativeReads).toContain('paragraphGetOoxml');
      expect(state.writes).toEqual([]);
      host.dispose();
    },
  );

  it.each([
    '<w:p><w:pPr><w:spacing w:line="240" w:lineRule="exact"/></w:pPr></w:p>',
    '<w:p><w:pPr><w:spacing w:line="240" w:lineRule="atLeast"/></w:pPr></w:p>',
    '<w:p><w:pPr><w:spacing w:line="240"/></w:pPr></w:p>',
    '<w:p><w:r><w:t>继承行距</w:t></w:r></w:p>',
    '<w:p><w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr></w:p>',
    '<w:p><w:pPr><w:spacing w:line="240" w:lineRule="auto"/></w:pPr></w:p><w:p/>',
  ])('部分选区仍拒绝无法逐段证明的完整段落 XML：%s', async (xml) => {
    const { host, state, runner } = setup();
    state.selectionParagraphCount = 1;
    state.selectionOoxml =
      '<w:document><w:body><w:p><w:r><w:t>FICE</w:t></w:r></w:p></w:body></w:document>';
    state.paragraphOoxml = () => `<w:document><w:body>${xml}</w:body></w:document>`;
    await expect(
      runner.prepare('paragraph.spacing', { lineSpacingMultiple: 1.2 }),
    ).rejects.toMatchObject({ code: 'UNAVAILABLE' });
    expect(state.writes).toEqual([]);
    host.dispose();
  });

  it('完整段落 XML 原生读取失败时不回退猜测或写入', async () => {
    const { host, state, runner } = setup();
    const error = Object.assign(new Error('paragraph XML unavailable'), {
      code: 'GeneralException',
    });
    state.paragraphOoxml = () => {
      throw error;
    };
    await expect(runner.prepare('paragraph.spacing', { lineSpacingMultiple: 1.2 })).rejects.toBe(
      error,
    );
    expect(state.writes).toEqual([]);
    host.dispose();
  });

  it.each(['', ' \t\r\n'])('空选区 %j 不读取段落或 OOXML，由 core 拒绝操作', async (text) => {
    const { host, state, trackedRanges, runner } = setup();
    state.text = text;
    const snapshot = await host.readSelection();
    expect(snapshot.text).toBe(text);
    expect(snapshot.paragraphs).toBeUndefined();
    await expect(
      runner.prepare('paragraph.spacing', { lineSpacingMultiple: 1.2 }),
    ).rejects.toMatchObject({ code: 'EMPTY_SELECTION' });
    expect(state.nativeReads).toEqual([]);
    expect(state.writes).toEqual([]);
    host.dispose();
    expect(trackedRanges.size).toBe(0);
  });

  it('空选区的初始原生读取异常仍原样抛出', async () => {
    const { host, state, context } = setup();
    state.text = '';
    const error = Object.assign(new Error('native read failure'), { code: 'GeneralException' });
    context.sync.mockRejectedValueOnce(error);
    await expect(host.readSelection()).rejects.toBe(error);
    expect(state.nativeReads).toEqual([]);
    host.dispose();
  });

  it('同一选区连续读取保持身份与格式不变，释放时不遗留跟踪范围', async () => {
    const { host, state, trackedRanges } = setup();
    const before = await host.readSelection();

    for (let i = 0; i < 3; i++) expect(await host.readSelection()).toEqual(before);

    expect(before.paragraphs).toHaveLength(2);
    expect(state.writes).toEqual([]);
    expect(trackedRanges.size).toBe(1);
    host.dispose();
    expect(trackedRanges.size).toBe(0);
  });

  it.each([
    ['text.enlarge', { fontSize: 24 }, 'size'],
    ['text.bold', {}, 'bold'],
    ['paragraph.center', {}, 'alignment'],
    ['paragraph.spacing', { lineSpacingMultiple: 2 }, 'lineSpacing'],
    ['paragraph.indent', { firstLineIndentPoints: 24 }, 'firstLineIndent'],
  ] as const)(
    '%s 可取消后重试、确认并跨选区恢复，后续读取仍有效',
    async (id, parameters, property) => {
      const { host, state, trackedRanges, runner } = setup();
      const before = await host.readSelection();
      const cancelled = await runner.prepare(id, parameters);
      runner.cancel(cancelled.id);
      await expect(runner.execute(cancelled.id)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
      expect(state.writes).toEqual([]);

      const preview = await runner.prepare(id, parameters);
      await expect(runner.execute(preview.id)).resolves.toMatchObject({ canUndo: true });
      expect(await host.readSelection()).not.toEqual(before);
      expect(state.writes.length).toBeGreaterThan(0);
      expect(state.writes.every((write) => write === property)).toBe(true);
      expect(trackedRanges.size).toBe(2);

      state.selected = 'elsewhere';
      await runner.undo();
      state.selected = 'original';
      expect(await host.readSelection()).toEqual(before);
      expect(runner.canUndo).toBe(false);
      expect(state.writes.every((write) => write === property)).toBe(true);
      expect(trackedRanges.size).toBe(1);
      host.dispose();
      expect(trackedRanges.size).toBe(0);
    },
  );
});

// Match the single-precision value serialized by the native Word host.
const nativeNumber = (value: number) => Number(Math.fround(value).toPrecision(15));
const decimalPlans = [
  ['paragraph.spacing', { lineSpacingMultiple: 1.2 }, 'lineSpacing', 1.2 * 12],
  ['paragraph.spacing', { lineSpacingMultiple: 1.05 }, 'lineSpacing', 1.05 * 12],
  ['paragraph.indent', { firstLineIndentPoints: 28.35 }, 'firstLineIndent', 28.35],
] as const;

describe('Word 小数格式写后的原生数值往返', () => {
  it('0.001 pt 的边界偏差仍被拒绝', async () => {
    const { host, state, runner } = setup();
    state.numericRoundTrip = (value) => value + 0.001;
    await expect(
      runner.execute((await runner.prepare('paragraph.indent', { firstLineIndentPoints: 0 })).id),
    ).rejects.toMatchObject({ code: 'INVALID_PLAN' });
    host.dispose();
  });

  it.each([NaN, Infinity])('非有限原生读回 %s 仍被拒绝', async (value) => {
    const { host, state, runner } = setup();
    state.numericRoundTrip = () => value;
    await expect(
      runner.execute(
        (await runner.prepare('paragraph.indent', { firstLineIndentPoints: 28.35 })).id,
      ),
    ).rejects.toMatchObject({ code: 'INVALID_PLAN' });
    host.dispose();
  });

  it.each(decimalPlans)(
    '%s %j 接受 single 精度读回并能跨选区严格恢复原值',
    async (id, parameters, property, projected) => {
      const { host, state, trackedRanges, runner } = setup();
      state.numericRoundTrip = nativeNumber;
      state.paragraphs[0]!.lineSpacing = nativeNumber(13.8);
      state.paragraphs[0]!.firstLineIndent = nativeNumber(10.05);
      const before = await host.readSelection();
      const preview = await runner.prepare(id, parameters);
      await expect(runner.execute(preview.id)).resolves.toMatchObject({ canUndo: true });
      const after = await host.readSelection();
      expect(nativeNumber(projected)).not.toBe(projected);
      expect(after.paragraphs!.map((p) => p[property])).toEqual([
        nativeNumber(projected),
        nativeNumber(projected),
      ]);
      expect(state.writes.every((write) => write === property)).toBe(true);
      state.selected = 'elsewhere';
      await runner.undo();
      state.selected = 'original';
      expect(await host.readSelection()).toEqual(before);
      host.dispose();
      expect(trackedRanges.size).toBe(0);
    },
  );

  it.each(decimalPlans)('%s %j 拒绝大于容差的本次属性偏差', async (id, parameters) => {
    const { host, state, trackedRanges, runner } = setup();
    state.numericRoundTrip = (value) => nativeNumber(value) + 0.002;
    const preview = await runner.prepare(id, parameters);
    await expect(runner.execute(preview.id)).rejects.toMatchObject({ code: 'INVALID_PLAN' });
    expect(trackedRanges.size).toBe(1);
    host.dispose();
    expect(trackedRanges.size).toBe(0);
  });

  it.each(decimalPlans)(
    '%s %j 不放宽写前和 undo 前的细小数值变化',
    async (id, parameters, property) => {
      const { host, state, runner } = setup();
      state.numericRoundTrip = nativeNumber;
      const preview = await runner.prepare(id, parameters);
      state.paragraphs[0]![property] += 0.0001;
      await expect(runner.execute(preview.id)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
      expect(state.writes).toEqual([]);

      const next = await runner.prepare(id, parameters);
      await runner.execute(next.id);
      const writes = [...state.writes];
      state.paragraphs[0]![property] += 0.0001;
      await expect(runner.undo()).rejects.toMatchObject({ code: 'STALE_SELECTION' });
      expect(state.writes).toEqual(writes);
      host.dispose();
    },
  );

  it.each(decimalPlans)('%s %j 不放宽 undo 恢复后的数值比较', async (id, parameters) => {
    const { host, state, runner } = setup();
    state.numericRoundTrip = nativeNumber;
    await runner.execute((await runner.prepare(id, parameters)).id);
    state.numericRoundTrip = (value) => nativeNumber(value) + 0.0001;
    await expect(runner.undo()).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(runner.canUndo).toBe(false);
    host.dispose();
  });

  it.each([
    ['paragraph.spacing', { lineSpacingMultiple: 1.2 }, 'firstLineIndent'],
    ['paragraph.indent', { firstLineIndentPoints: 28.35 }, 'lineSpacing'],
  ] as const)('%s 不容忍其它数值属性的微小变化', async (id, parameters, untouched) => {
    const { host, state, runner } = setup();
    state.numericRoundTrip = nativeNumber;
    state.afterParagraphWrite = () => {
      state.paragraphs[0]![untouched] += 0.0001;
    };
    await expect(runner.execute((await runner.prepare(id, parameters)).id)).rejects.toMatchObject({
      code: 'INVALID_PLAN',
    });
    host.dispose();
  });

  it('写后不容忍正文或对齐方式变化', async () => {
    const { host, state, runner } = setup();
    state.numericRoundTrip = nativeNumber;
    state.afterParagraphWrite = () => {
      state.paragraphs[0]!.text = '意外变化';
      state.paragraphs[0]!.alignment = 'Centered';
    };
    await expect(
      runner.execute((await runner.prepare('paragraph.spacing', { lineSpacingMultiple: 1.2 })).id),
    ).rejects.toMatchObject({ code: 'INVALID_PLAN' });
    host.dispose();
  });

  it('居中写后仍严格比较所有数值属性', async () => {
    const { host, state, runner } = setup();
    state.afterParagraphWrite = () => {
      state.paragraphs[0]!.lineSpacing += 0.0001;
    };
    await expect(
      runner.execute((await runner.prepare('paragraph.center')).id),
    ).rejects.toMatchObject({ code: 'INVALID_PLAN' });
    host.dispose();
  });
});
