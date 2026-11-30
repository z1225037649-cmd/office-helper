import { readFile } from 'node:fs/promises';
import { createHash } from 'node:crypto';
import JSZip from 'jszip';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { OfficeAdapter } from '../adapters/office/adapter';
import type { DocumentParagraphSnapshot, SelectionSnapshot } from '../core/contracts';
import {
  checkWordHeadingSnapshot,
  compareHeadingStates,
  headingFixtureParagraphs,
  isHeadingFixtureUrl,
  summarizeHeadingState,
  summarizeHeadingXml,
  type HeadingDiagnosticState,
} from './word-heading-check';

const fixturePath =
  'C:/Users/user/Desktop/mimo/office-helper/docs/acceptance-fixtures/s1-v1/native-r2-20261128/format-case-complex.docx';
const fixtureUrl = `file:///${fixturePath}`;
const options = { host: 'office', token: 'a'.repeat(48), run: 'heading-snapshot-unit' };
const secret = 'PRIVATE_TEXT_TARGET_BOOKMARK_TOKEN';

function paragraphs(): DocumentParagraphSnapshot[] {
  return headingFixtureParagraphs.map((text, index) => ({
    index,
    text,
    style: index === 4 ? 'Heading1' : index === 5 ? 'Other' : 'Normal',
    isListItem: index === 6,
    inTable: index === 7,
  }));
}

function state({ fingerprint = '["stable"]', context = false } = {}): HeadingDiagnosticState {
  const documentParagraphs = paragraphs();
  const xml: HeadingDiagnosticState['xml'] = new Map();
  const contexts: HeadingDiagnosticState['contexts'] = new Map();
  if (context) contexts.set(0, fingerprint);
  else
    xml.set(0, {
      xml: `<?xml version="1.0"?><?mso-application progid="Word.Document"?><package>${secret}</package>`,
      origin: { styleId: 'Normal', hadParagraphProperties: true },
      fingerprint,
      styleIds: { Normal: 'Normal' },
    });
  const snapshot: SelectionSnapshot = {
    documentId: `session:${fixtureUrl}`,
    documentName: 'format-case-complex.docx',
    kind: 'text',
    targetId: 'document-body',
    targetLabel: '全文（12 个段落）',
    documentParagraphs,
    revision: JSON.stringify({
      paragraphs: documentParagraphs,
      structures: [...xml].map(([index, value]) => [index, value.origin, value.fingerprint]),
      contexts: [...contexts],
    }),
  };
  return { snapshot, xml, contexts };
}

function setup(states = [state(), state(), state()]) {
  const nativeParagraphs = headingFixtureParagraphs.map((text) => ({
    text: text as string,
    load: vi.fn(),
    getRange: vi.fn(() => ({ getOoxml: vi.fn(() => ({ value: '<package/>' })) })),
  }));
  const context = {
    document: { body: { paragraphs: { items: nativeParagraphs, load: vi.fn() } } },
    sync: vi.fn(async () => undefined),
  };
  const document = { url: fixtureUrl };
  vi.stubGlobal('Office', {
    context: {
      document,
      host: 'Word',
      requirements: { isSetSupported: () => true },
    },
    HostType: { Word: 'Word' },
  });
  const run = vi.fn(async (callback: (value: unknown) => unknown) => callback(context));
  vi.stubGlobal('Word', { run, RangeLocation: { whole: 'Whole' } });
  const adapter = new OfficeAdapter('text', true);
  const reader = vi.fn(async (_context: unknown, _strict: boolean) => states.shift()!);
  Object.assign(adapter, { documentStyleState: reader });
  const apply = vi.spyOn(adapter, 'apply').mockRejectedValue(new Error('Must never apply'));
  const undo = vi.spyOn(adapter, 'undo').mockRejectedValue(new Error('Must never undo'));
  const readSelection = vi
    .spyOn(adapter, 'readSelection')
    .mockRejectedValue(new Error('No selection read'));
  const reports: { stage: string; details: Record<string, unknown> }[] = [];
  const report = vi.fn(async (stage: string, details: Record<string, unknown> = {}) => {
    reports.push({ stage, details });
  });
  return {
    adapter,
    reader,
    run,
    report,
    reports,
    context,
    document,
    nativeParagraphs,
    apply,
    undo,
    readSelection,
  };
}

afterEach(() => {
  vi.unstubAllGlobals();
  vi.unstubAllEnvs();
  vi.restoreAllMocks();
});

describe('Word 标题快照固定隔离身份', () => {
  it('12段标记对应README中经哈希验证的修正版真实样本', async () => {
    const data = await readFile(
      new URL(
        '../../docs/acceptance-fixtures/s1-v1/native-r2-20261128/format-case-complex.docx',
        import.meta.url,
      ),
    );
    expect(createHash('sha256').update(data).digest('hex')).toBe(
      'f495789d663e27a0cb0400e19b35dbb3142e326b0115c7154dbd7b52dab78be2',
    );
    const zip = await JSZip.loadAsync(data);
    const xml = await zip.file('word/document.xml')!.async('string');
    const texts = [...xml.matchAll(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/gu)].map(([paragraph]) =>
      [...paragraph.matchAll(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/gu)]
        .map((match) => match[1])
        .join(''),
    );
    expect(texts).toEqual(headingFixtureParagraphs);
  });

  it.each([fixtureUrl, fixturePath, fixturePath.replaceAll('/', '\\'), fixtureUrl.toUpperCase()])(
    '接受唯一已知路径的宿主表示',
    (url) => {
      expect(isHeadingFixtureUrl(url)).toBe(true);
    },
  );

  it.each([
    fixtureUrl.replace('native-r2-20261128', 'native'),
    fixtureUrl.replace('format-case-complex.docx', 'format-case-complex-copy.docx'),
    fixtureUrl + '?copy=1',
    fixtureUrl + '#fragment',
    fixtureUrl.replace('file:///', 'https://example.test/'),
    'file://server/share/format-case-complex.docx',
    '%invalid',
  ])('拒绝其他路径或不明URL', (url) => {
    expect(isHeadingFixtureUrl(url)).toBe(false);
  });
});

describe('限量且脱敏的OOXML及快照摘要', () => {
  it('识别标准前导PI但不输出正文、未知PI内容或XML', async () => {
    const xml = `<?xml version="1.0"?><?mso-application progid="Word.Document"?><?private ${secret}?><package>${secret}<?nested ${secret}?></package>`;
    const result = await summarizeHeadingXml(xml);
    expect(result.leadingPiCount).toBe(2);
    expect(result.leadingPis).toEqual([
      { target: 'mso-application', standardWordDocument: true, length: 42 },
      { target: 'other', standardWordDocument: false, length: secret.length + 12 },
    ]);
    expect(result.nonLeadingPi).toBe(true);
    expect(result.raw.length).toBe(xml.length);
    expect(result.raw.sha256).toMatch(/^[a-f0-9]{64}$/u);
    expect(JSON.stringify(result)).not.toContain(secret);
  });

  it('只输出最多3个PI摘要且提示截断', async () => {
    const result = await summarizeHeadingXml('<?unknown?>'.repeat(5) + '<root/>');
    expect(result.leadingPiCount).toBe(5);
    expect(result.leadingPis).toHaveLength(3);
    expect(result.piListTruncated).toBe(true);
  });

  it('区分可写、context和缺失证明成员，并隐藏路径、正文与styleId', async () => {
    const value = state();
    value.xml.get(0)!.origin.styleId = secret;
    value.contexts.set(1, secret);
    const result = await summarizeHeadingState(value);
    expect(result.candidates).toEqual([0, 1, 2, 3, 4, 8, 9, 10, 11]);
    expect(result.writableCount).toBe(1);
    expect(result.contextCount).toBe(1);
    expect(result.unproven).toEqual([2, 3, 4, 8, 9, 10, 11]);
    const logged = JSON.stringify(result);
    for (const sensitive of [secret, fixturePath, fixtureUrl, ...headingFixtureParagraphs])
      expect(logged).not.toContain(sensitive);
    expect(logged.length).toBeLessThan(8_000);
  });

  it('原始XML变化但selectionKey相同仅记录rawOnlyDrift', async () => {
    const before = state();
    const after = state();
    after.xml.get(0)!.xml += ' ';
    expect(await compareHeadingStates(before, after)).toEqual({
      equal: true,
      differences: [],
      differenceLimit: 3,
      rawOnlyDrift: [0],
      changedParagraphs: [],
    });
  });

  it('记录context首差数字路径和摘要，不泄漏叶值', async () => {
    const result = await compareHeadingStates(
      state({ context: true, fingerprint: '["namespace","package",[],["before"]]' }),
      state({ context: true, fingerprint: JSON.stringify(['namespace', 'package', [], [secret]]) }),
    );
    expect(result.equal).toBe(false);
    expect(result.differences[0]).toMatchObject({
      field: 'context-fingerprint',
      index: 0,
      path: '/3/0',
    });
    expect(JSON.stringify(result)).not.toContain(secret);
  });

  it('优先显示证明成员跳变，并最多输出3条差异', async () => {
    const before = state();
    const after = state({ context: true, fingerprint: secret });
    after.snapshot.documentId = secret;
    after.snapshot.kind = 'sheet';
    const result = await compareHeadingStates(before, after);
    expect(result.differences).toHaveLength(3);
    expect(result.differences.map((difference) => difference.field)).toEqual([
      'documentId',
      'kind',
      'writable-members',
    ]);
    expect(JSON.stringify(result)).not.toContain(secret);
  });

  it('段落元数据变化报告具体索引和脱敏文本摘要', async () => {
    const before = state();
    const after = state();
    after.snapshot.documentParagraphs![4]!.style = 'Normal';
    after.snapshot.documentParagraphs![4]!.text = secret;
    const result = await compareHeadingStates(before, after);
    expect(result.changedParagraphs).toHaveLength(1);
    expect(result.changedParagraphs[0]).toMatchObject({
      index: 4,
      before: { style: 'Heading1' },
      after: { style: 'Normal', text: { length: secret.length } },
    });
    expect(JSON.stringify(result)).not.toContain(secret);
  });

  it('保留规则下的pStyle原始归属改变不误报为rawOnlyDrift', async () => {
    const before = state();
    const after = state();
    after.xml.get(0)!.xml += ' ';
    after.xml.get(0)!.origin.styleId = 'Heading1';
    const result = await compareHeadingStates(before, after);
    expect(result.rawOnlyDrift).toEqual([]);
    expect(result.differences[0]?.field).toBe('origin');
  });

  it('写入证明首差保留结构区域提示', async () => {
    const result = await compareHeadingStates(
      state({ fingerprint: '[[],[],[],["a"]]' }),
      state({ fingerprint: '[[],[],[],["b"]]' }),
    );
    expect(result.differences[0]).toMatchObject({
      field: 'writable-fingerprint',
      region: 'support',
      path: '/3/0',
    });
  });

  const wordNamespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const packageNamespace = 'http://schemas.microsoft.com/office/2006/xmlPackage';
  const element = (
    name: string,
    attributes: unknown[] = [],
    children: unknown[] = [],
    namespace = wordNamespace,
  ): unknown[] => [namespace, name, attributes, children];
  const settings = (value: string, child = 3) =>
    element(
      'settings',
      [],
      [
        ...Array.from({ length: 8 }, () => element('compat')),
        element(
          'rsids',
          [],
          Array.from({ length: 4 }, (_, index) =>
            element('rsid', [[wordNamespace, 'val', index === child ? value : '00000001']]),
          ),
        ),
      ],
    );
  const supportFingerprint = (value: string, child = 3) =>
    JSON.stringify([
      [],
      [],
      [],
      [
        ...Array.from({ length: 6 }, () => ['/word/fontTable.xml', element('fonts')]),
        ['/word/settings.xml', settings(value, child)],
      ],
    ]);

  it.each([3, 1])(
    '将原生观察到的support数字首差定位为settings/rsids/rsid属性（子项%d）',
    async (child) => {
      const result = await compareHeadingStates(
        state({ fingerprint: supportFingerprint('00000001', child) }),
        state({ fingerprint: supportFingerprint('ABCDEF02', child) }),
      );
      expect(result.differences[0]).toMatchObject({
        path: `/3/6/1/3/8/3/${child}/2/0/2`,
        semantic: {
          location: {
            part: '/word/settings.xml',
            ancestors: ['settings', 'rsids', 'rsid'].map((localName) => ({
              namespace: wordNamespace,
              localName,
            })),
            ancestorsTruncated: false,
            attribute: { namespace: wordNamespace, localName: 'val' },
          },
          before: { classification: 'hex8', length: 8 },
          after: { classification: 'hex8', length: 8 },
        },
      });
      const text = JSON.stringify(result);
      expect(text).not.toContain('00000001');
      expect(text).not.toContain('ABCDEF02');
      expect(text.length).toBeLessThan(8_000);
    },
  );

  it('context整包首差从pkg:part提取标准部件名并保留有限祖先链', async () => {
    const fingerprint = (value: string) =>
      JSON.stringify(
        element(
          'package',
          [],
          [
            element(
              'part',
              [[packageNamespace, 'name', '/word/settings.xml']],
              [element('xmlData', [], [settings(value)], packageNamespace)],
              packageNamespace,
            ),
          ],
          packageNamespace,
        ),
      );
    const result = await compareHeadingStates(
      state({ context: true, fingerprint: fingerprint('00000001') }),
      state({ context: true, fingerprint: fingerprint('ABCDEF02') }),
    );
    expect(result.differences[0]).toMatchObject({
      semantic: {
        location: {
          part: '/word/settings.xml',
          ancestors: [
            ...['package', 'part', 'xmlData'].map((localName) => ({
              namespace: packageNamespace,
              localName,
            })),
            ...['settings', 'rsids', 'rsid'].map((localName) => ({
              namespace: wordNamespace,
              localName,
            })),
          ],
          attribute: { namespace: wordNamespace, localName: 'val' },
        },
      },
    });
  });

  it('未知部件/命名空间/名称和差异叶值仅哈希，不泄漏秘密标记', async () => {
    const fingerprint = (value: string) =>
      JSON.stringify([
        [],
        [],
        [],
        [[`/${secret}.xml`, element(secret, [[secret, secret, value]], [], secret)]],
      ]);
    const result = await compareHeadingStates(
      state({ fingerprint: fingerprint(`C:\\private\\${secret}`) }),
      state({ fingerprint: fingerprint(options.token) }),
    );
    const difference = result.differences[0]! as {
      semantic: {
        location: { part: string; ancestors: unknown[]; attribute: unknown };
        before: { classification: string };
        after: { classification: string };
      };
    };
    expect(difference.semantic.location.part).toBe('other');
    expect(difference.semantic.location.ancestors).toMatchObject([
      { namespace: 'other', localName: 'other' },
    ]);
    expect(difference.semantic.location.attribute).toMatchObject({
      namespace: 'other',
      localName: 'other',
    });
    expect(difference.semantic.before.classification).toBe('uri-or-path-text');
    expect(difference.semantic.after.classification).toBe('text');
    for (const sensitive of [secret, options.token, 'C:\\private'])
      expect(JSON.stringify(result)).not.toContain(sensitive);
  });

  it('祖先链超过6层时保留靠近首差的6层并明确截断', async () => {
    const fingerprint = (value: string) => {
      let node = element('rsid', [[wordNamespace, 'val', value]]);
      for (let index = 0; index < 10; index++) node = element('p', [], [node]);
      return JSON.stringify([node, [], [], []]);
    };
    const result = await compareHeadingStates(
      state({ fingerprint: fingerprint('00000001') }),
      state({ fingerprint: fingerprint('ABCDEF02') }),
    );
    const semantic = result.differences[0]!.semantic as {
      location: { ancestors: unknown[]; ancestorsTruncated: boolean };
    };
    expect(semantic.location.ancestors).toHaveLength(6);
    expect(semantic.location.ancestorsTruncated).toBe(true);
  });

  it('新增语义信息仍只保留3条首差且总摘要小于8K', async () => {
    const before = state({ fingerprint: supportFingerprint('00000001') });
    const after = state({ fingerprint: supportFingerprint('ABCDEF02') });
    for (const index of [1, 2, 3]) {
      before.xml.set(index, { ...before.xml.get(0)! });
      after.xml.set(index, { ...after.xml.get(0)! });
    }
    const result = await compareHeadingStates(before, after);
    expect(result.differences).toHaveLength(3);
    expect(result.differences.every((difference) => difference.semantic)).toBe(true);
    expect(
      JSON.stringify({
        host: 'office',
        stage: 'heading-snapshot-diff',
        suite: 'heading-snapshot',
        run: options.run,
        ...result,
      }).length,
    ).toBeLessThan(8_000);
  });
});

describe('DEV heading-snapshot只读运行边界', () => {
  it('同一adapter最多3次状态读取，独立Word.run，稳定不等于业务通过', async () => {
    const fixture = setup();
    await checkWordHeadingSnapshot(fixture.adapter, fixture.report, options);
    expect(fixture.reader.mock.calls.map((call) => call[1])).toEqual([false, false, true]);
    expect(fixture.run).toHaveBeenCalledTimes(4);
    expect(fixture.reports.at(-1)).toMatchObject({
      stage: 'heading-snapshot-complete',
      details: { readonly: true, outcome: 'not-reproduced', acceptancePassed: false },
    });
    const probe = fixture.reports.find((item) => item.stage === 'heading-snapshot-probe');
    expect(probe?.details.timing).toBe('independent-after-comparison');
    expect(probe?.details.probes).toHaveLength(2);
    expect(fixture.apply).not.toHaveBeenCalled();
    expect(fixture.undo).not.toHaveBeenCalled();
    expect(fixture.readSelection).not.toHaveBeenCalled();
    for (const item of fixture.reports) {
      const text = JSON.stringify(item);
      expect(text.length).toBeLessThan(8_000);
      for (const sensitive of [options.token, secret, fixtureUrl, ...headingFixtureParagraphs])
        expect(text).not.toContain(sensitive);
    }
  });

  it('R1/R2有差异即跳过strict，仍明确后续PI探针时点', async () => {
    const fixture = setup([state(), state({ fingerprint: '["drift"]' })]);
    await checkWordHeadingSnapshot(fixture.adapter, fixture.report, options);
    expect(fixture.reader.mock.calls.map((call) => call[1])).toEqual([false, false]);
    expect(fixture.run).toHaveBeenCalledTimes(3);
    expect(fixture.reports.at(-1)?.details.outcome).toBe('readonly-drift');
  });

  it('R2/S1有差异时记录strict-drift', async () => {
    const fixture = setup([state(), state(), state({ context: true })]);
    await checkWordHeadingSnapshot(fixture.adapter, fixture.report, options);
    expect(fixture.reports.at(-1)?.details.outcome).toBe('strict-drift');
  });

  it.each([
    { token: '' },
    { token: 'secret' },
    { host: 'wps' },
    { run: '' },
    { run: '<private>' },
    { run: options.token },
  ])('无效token/host/run在任何Word.run之前拒绝', async (override) => {
    const fixture = setup();
    await expect(
      checkWordHeadingSnapshot(fixture.adapter, fixture.report, { ...options, ...override }),
    ).rejects.toThrow('有效DEV入口');
    expect(fixture.run).not.toHaveBeenCalled();
  });

  it('生产模式拒绝', async () => {
    const fixture = setup();
    vi.stubEnv('DEV', false);
    await expect(
      checkWordHeadingSnapshot(fixture.adapter, fixture.report, options),
    ).rejects.toThrow('有效DEV入口');
    expect(fixture.run).not.toHaveBeenCalled();
  });

  it('相同文件名的其他目录拒绝且无Word.run', async () => {
    const fixture = setup();
    fixture.document.url = fixtureUrl.replace('native-r2-20261128', 'native');
    await expect(
      checkWordHeadingSnapshot(fixture.adapter, fixture.report, options),
    ).rejects.toThrow('路径不匹配');
    expect(fixture.run).not.toHaveBeenCalled();
  });

  it('12段任意正文变化即拒绝，不调用内部reader', async () => {
    const fixture = setup();
    fixture.nativeParagraphs[3]!.text += '编辑';
    await expect(
      checkWordHeadingSnapshot(fixture.adapter, fixture.report, options),
    ).rejects.toThrow('安全停止');
    expect(fixture.reader).not.toHaveBeenCalled();
    expect(fixture.reports.at(-1)).toMatchObject({
      stage: 'heading-snapshot-stopped',
      details: { phase: 'R1-readonly' },
    });
  });

  it('中途文档URL变化立即停读', async () => {
    const fixture = setup();
    fixture.context.sync.mockImplementationOnce(async () => {
      fixture.document.url = 'file:///private.docx';
    });
    await expect(
      checkWordHeadingSnapshot(fixture.adapter, fixture.report, options),
    ).rejects.toThrow('安全停止');
    expect(fixture.reader).not.toHaveBeenCalled();
    expect(JSON.stringify(fixture.reports)).not.toContain('private.docx');
  });

  it('strict读失败只记阶段和受限错误码，不重试、不输出宿主异常正文', async () => {
    const fixture = setup();
    fixture.reader
      .mockResolvedValueOnce(state())
      .mockResolvedValueOnce(state())
      .mockRejectedValueOnce(Object.assign(new Error(secret), { code: 'UNAVAILABLE' }));
    await expect(
      checkWordHeadingSnapshot(fixture.adapter, fixture.report, options),
    ).rejects.toThrow('安全停止');
    expect(fixture.run).toHaveBeenCalledTimes(3);
    expect(fixture.reports.at(-1)).toMatchObject({
      stage: 'heading-snapshot-stopped',
      details: { phase: 'S1-strict', code: 'UNAVAILABLE' },
    });
    expect(JSON.stringify(fixture.reports)).not.toContain(secret);
    expect(fixture.apply).not.toHaveBeenCalled();
  });
});
