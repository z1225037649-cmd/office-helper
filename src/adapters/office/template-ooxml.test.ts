import { DOMParser as XmlDomParser, XMLSerializer as XmlDomSerializer } from '@xmldom/xmldom';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { TemplateParagraphProperties } from '../../features/document-styles/template-spec';
import {
  applyTemplateParagraphOoxml,
  fingerprintTemplateParagraphOoxml,
  planTemplateParagraphOoxml,
  restoreTemplateParagraphOoxml,
  templateParagraphOoxmlScope,
  type TemplateParagraphOoxmlPlan,
  type TemplateParagraphOoxmlReceipt,
} from './template-ooxml';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
class StrictXmlParser {
  parseFromString(source: string, mimeType = 'application/xml'): Document {
    const fail = (message: string) => {
      throw new Error(message);
    };
    return new XmlDomParser({
      errorHandler: { warning: fail, error: fail, fatalError: fail },
    }).parseFromString(source, mimeType);
  }
}
beforeEach(() => {
  vi.stubGlobal('DOMParser', StrictXmlParser);
  vi.stubGlobal('XMLSerializer', XmlDomSerializer);
});
afterEach(() => vi.unstubAllGlobals());

const p = (content = '', attrs = '') =>
  `<w:p xmlns:w="${W}" xmlns:w14="${W14}"${attrs}>${content}</w:p>`;
const run = (content = '<w:t>正文</w:t>', properties = '') =>
  `<w:r>${properties ? `<w:rPr>${properties}</w:rPr>` : ''}${content}</w:r>`;
const parse = (xml: string) => new DOMParser().parseFromString(xml, 'application/xml');
const nodes = (xml: string, name: string) => Array.from(parse(xml).getElementsByTagNameNS(W, name));
const attr = (element: Element, name: string) =>
  element.hasAttributeNS(W, name) ? element.getAttributeNS(W, name) : null;
const title: TemplateParagraphProperties = {
  fontEastAsia: '方正小标宋简体',
  fontSize: { unit: 'pt', value: 22 },
  lineSpacing: { mode: 'exact', unit: 'pt', value: 33 },
  alignment: 'center',
};

function apply(xml: string, properties: TemplateParagraphProperties = title) {
  return applyTemplateParagraphOoxml(planTemplateParagraphOoxml(xml, properties), xml);
}
function roundtrip(xml: string, properties: TemplateParagraphProperties = title) {
  const changed = apply(xml, properties);
  const restored = restoreTemplateParagraphOoxml(changed.receipt, changed.xml);
  expect(restored.fingerprint).toBe(fingerprintTemplateParagraphOoxml(xml));
  expect(fingerprintTemplateParagraphOoxml(restored.xml)).toBe(
    fingerprintTemplateParagraphOoxml(xml),
  );
  return { changed, restored };
}

const explicit = p(
  '<w:pPr>\n<w:pStyle w:val="正文样式"/><w:keepNext/>' +
    '<w:tabs><w:tab w:val="decimal" w:pos="1800" w:leader="dot"/></w:tabs>' +
    '<w:spacing w:before="120" w:after="60" w:beforeAutospacing="0" w:line="360" w:lineRule="auto"/>' +
    '<w:ind w:left="120" w:firstLine="420"/><w:jc w:val="both"/>' +
    '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Calibri" w:eastAsia="宋体" w:cs="Amiri" ' +
    'w:asciiTheme="minorAscii" w:hAnsiTheme="majorHAnsi" w:eastAsiaTheme="minorEastAsia" ' +
    'w:cstheme="majorBidi" w:hint="eastAsia"/>' +
    '<w:b/><w:color w:val="123456" w:themeColor="accent1" w:themeTint="AA"/>' +
    '<w:sz w:val="26"/><w:szCs w:val="24"/><w:lang w:val="en-US" w:eastAsia="zh-CN"/></w:rPr>\n</w:pPr>' +
    '<w:r w:rsidR="11111111"><w:rPr><w:rFonts w:ascii="Arial" w:eastAsiaTheme="majorEastAsia"/>' +
    '<w:b w:val="0"/><w:sz w:val="20"/><w:szCs w:val="18"/></w:rPr>' +
    '<w:t xml:space="preserve"> A &amp; &lt;B&gt; </w:t><w:tab/><w:t>尾</w:t>' +
    '<w:br w:type="textWrapping" w:clear="none"/><w:t>行</w:t></w:r>' +
    run('<w:t>第二种原貌</w:t>', '<w:i/><w:color w:val="ABCDEF"/>') +
    run('<w:t>继承原貌😀</w:t>'),
  ' w:rsidR="00C55FD4" w:rsidRDefault="00C55FD4" w14:paraId="0B2BFB33" w14:textId="77777777"',
);

describe('模板段落 XML 的逐属性应用和原貌恢复', () => {
  it('缺失 pPr、运行 rPr 和段落标记时创建窄容器，恢复后全部回到缺失', () => {
    const before = p(run('<w:t xml:space="preserve"> 正文 </w:t><w:tab/><w:br/><w:t>下一行</w:t>'));
    const { changed, restored } = roundtrip(before);
    expect(nodes(changed.xml, 'rPr')).toHaveLength(2);
    expect(nodes(changed.xml, 'rFonts').map((node) => attr(node, 'eastAsia'))).toEqual([
      '方正小标宋简体',
      '方正小标宋简体',
    ]);
    expect(nodes(changed.xml, 'sz').map((node) => attr(node, 'val'))).toEqual(['44', '44']);
    expect(nodes(changed.xml, 'szCs').map((node) => attr(node, 'val'))).toEqual(['44', '44']);
    expect(attr(nodes(changed.xml, 'spacing')[0]!, 'line')).toBe('660');
    expect(attr(nodes(changed.xml, 'spacing')[0]!, 'lineRule')).toBe('exact');
    expect(attr(nodes(changed.xml, 'jc')[0]!, 'val')).toBe('center');
    expect(nodes(restored.xml, 'pPr')).toHaveLength(0);
    expect(nodes(restored.xml, 'rPr')).toHaveLength(0);
    expect(nodes(changed.xml, 't').map((node) => node.textContent)).toEqual([' 正文 ', '下一行']);
    expect(nodes(changed.xml, 'tab')).toHaveLength(1);
    expect(nodes(changed.xml, 'br')).toHaveLength(1);
  });

  it('多个 run 与段落标记分别保存显式/主题/继承原貌，其他脚本主题与非目标属性保持', () => {
    const { changed } = roundtrip(explicit);
    const fonts = nodes(changed.xml, 'rFonts');
    expect(fonts).toHaveLength(4);
    for (const font of fonts) {
      expect(attr(font, 'eastAsia')).toBe('方正小标宋简体');
      expect(attr(font, 'eastAsiaTheme')).toBeNull();
    }
    expect(
      ['ascii', 'hAnsi', 'cs', 'asciiTheme', 'hAnsiTheme', 'cstheme', 'hint'].map((name) =>
        attr(fonts[0]!, name),
      ),
    ).toEqual(['Arial', 'Calibri', 'Amiri', 'minorAscii', 'majorHAnsi', 'majorBidi', 'eastAsia']);
    const spacing = nodes(changed.xml, 'spacing')[0]!;
    expect(['before', 'after', 'beforeAutospacing'].map((name) => attr(spacing, name))).toEqual([
      '120',
      '60',
      '0',
    ]);
    expect(attr(nodes(changed.xml, 'pStyle')[0]!, 'val')).toBe('正文样式');
    expect(attr(nodes(changed.xml, 'ind')[0]!, 'firstLine')).toBe('420');
    expect(nodes(changed.xml, 'color').map((node) => attr(node, 'val'))).toEqual([
      '123456',
      'ABCDEF',
    ]);
    expect(nodes(changed.xml, 'b').map((node) => attr(node, 'val'))).toEqual([null, '0']);
    expect(parse(changed.xml).documentElement.getAttributeNS(W14, 'paraId')).toBe('0B2BFB33');
    expect(parse(changed.xml).documentElement.getAttributeNS(W, 'rsidR')).toBe('00C55FD4');
  });

  it.each([
    p(),
    p('<w:pPr/>'),
    p('<w:pPr> \n<w:rPr> \t</w:rPr>\n</w:pPr>' + run()),
    p(
      '<w:pPr><w:spacing w:before="120"/></w:pPr>' +
        run('<w:t>x</w:t>', '<w:rFonts/><w:sz w:val="21"/>'),
    ),
    p(
      '<w:pPr><w:rPr><w:rFonts w:eastAsiaTheme="minorEastAsia"/></w:rPr></w:pPr>' +
        run('<w:t>x</w:t>', '<w:rFonts w:eastAsia="仿宋_GB2312"/>'),
    ),
  ])('原始容器缺失/存在/空白与属性缺失均能精确往返 %#', (before) => {
    roundtrip(before);
  });

  it.each([
    {
      properties: { fontEastAsia: '黑体' },
      changed: ['rFonts'],
      untouched: ['sz', 'spacing', 'jc'],
    },
    {
      properties: { fontSize: { unit: 'pt', value: 16 } },
      changed: ['sz', 'szCs'],
      untouched: ['rFonts', 'spacing', 'jc'],
    },
    {
      properties: { lineSpacing: { mode: 'exact', unit: 'pt', value: 28 } },
      changed: ['spacing'],
      untouched: ['rPr', 'rFonts', 'jc'],
    },
    {
      properties: { alignment: 'right' },
      changed: ['jc'],
      untouched: ['rPr', 'rFonts', 'spacing'],
    },
  ] satisfies Array<{
    properties: TemplateParagraphProperties;
    changed: string[];
    untouched: string[];
  }>)('只指定 $changed 时不创建 $untouched', ({ properties, changed, untouched }) => {
    const { changed: after } = roundtrip(p(run()), properties);
    for (const name of changed) expect(nodes(after.xml, name).length).toBeGreaterThan(0);
    for (const name of untouched) expect(nodes(after.xml, name)).toHaveLength(0);
  });

  it.each([
    [33, '660'],
    [28, '560'],
    [28.05, '561'],
  ])('固定 %s pt 精确转换为 %s twips，原 multiple/auto 表示可恢复', (points, twips) => {
    const before = p('<w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr>' + run());
    const { changed, restored } = roundtrip(before, {
      lineSpacing: { mode: 'exact', unit: 'pt', value: Number(points) },
    });
    expect(attr(nodes(changed.xml, 'spacing')[0]!, 'line')).toBe(twips);
    expect(attr(nodes(changed.xml, 'spacing')[0]!, 'lineRule')).toBe('exact');
    expect(attr(nodes(restored.xml, 'spacing')[0]!, 'line')).toBe('360');
    expect(attr(nodes(restored.xml, 'spacing')[0]!, 'lineRule')).toBe('auto');
  });

  it('半磅字号精确编码，并保留原本不同的 sz 与 szCs', () => {
    const before = p(run('<w:t>x</w:t>', '<w:sz w:val="24"/><w:szCs w:val="22"/>'));
    const { changed } = roundtrip(before, { fontSize: { unit: 'pt', value: 10.5 } });
    expect(nodes(changed.xml, 'sz').every((node) => attr(node, 'val') === '21')).toBe(true);
    expect(nodes(changed.xml, 'szCs').every((node) => attr(node, 'val') === '21')).toBe(true);
  });

  it('支持有效前缀别名和属性原前缀，不依赖属性的字面 w 前缀', () => {
    const before =
      `<q:p xmlns:q="${W}" xmlns:alias="${W}"><q:pPr>` +
      '<q:rPr><q:rFonts alias:eastAsia="宋体" alias:eastAsiaTheme="minorEastAsia"/>' +
      '</q:rPr></q:pPr><q:r><q:t>文字</q:t></q:r></q:p>';
    const { changed, restored } = roundtrip(before);
    expect(nodes(changed.xml, 'rFonts')[0]!.getAttributeNodeNS(W, 'eastAsia')!.name).toBe(
      'alias:eastAsia',
    );
    expect(nodes(restored.xml, 'rFonts')[0]!.getAttributeNodeNS(W, 'eastAsiaTheme')!.name).toBe(
      'alias:eastAsiaTheme',
    );
  });
});

describe('完整状态指纹与冲突拒绝', () => {
  it('属性顺序、实体拼写与空元素写法不改变 XML 语义指纹', () => {
    const before = p(
      '<w:pPr><w:spacing w:before="120" w:after="60"/></w:pPr>' + run('<w:t>A &amp; B</w:t>'),
    );
    const equivalent = before
      .replace('w:before="120" w:after="60"', 'w:after="60" w:before="120"')
      .replace('/></w:pPr>', '></w:spacing></w:pPr>')
      .replace('&amp;', '&#38;');
    expect(fingerprintTemplateParagraphOoxml(before)).toBe(
      fingerprintTemplateParagraphOoxml(equivalent),
    );
    const changed = applyTemplateParagraphOoxml(
      planTemplateParagraphOoxml(before, title),
      equivalent,
    );
    expect(restoreTemplateParagraphOoxml(changed.receipt, changed.xml).fingerprint).toBe(
      fingerprintTemplateParagraphOoxml(before),
    );
  });

  it.each([
    ['正文', '另文'],
    ['w:rsidR="00C55FD4"', 'w:rsidR="00C55FD5"'],
    ['w14:paraId="0B2BFB33"', 'w14:paraId="0B2BFB34"'],
    ['w14:textId="77777777"', 'w14:textId="77777778"'],
    ['xmlns:unused="urn:one"', 'xmlns:unused="urn:two"'],
  ])('apply 拒绝正文/会话/身份/命名空间的后续变化 %s', (from, to) => {
    const before = p(
      run(),
      ' w:rsidR="00C55FD4" w14:paraId="0B2BFB33" ' + 'w14:textId="77777777" xmlns:unused="urn:one"',
    );
    const plan = planTemplateParagraphOoxml(before, title);
    expect(() => applyTemplateParagraphOoxml(plan, before.replace(from, to))).toThrow(
      expect.objectContaining({ code: 'CONFLICT' }),
    );
  });

  it.each([
    ['w:before="120"', 'w:before="121"'],
    ['w:ascii="Arial"', 'w:ascii="Aptos"'],
    ['w:val="正文样式"', 'w:val="另一原样式"'],
    ['w:val="123456"', 'w:val="654321"'],
    ['w:b/>', 'w:b w:val="0"/>'],
    ['w:rsidR="00C55FD4"', 'w:rsidR="00C55FD5"'],
    ['w14:paraId="0B2BFB33"', 'w14:paraId="0B2BFB34"'],
    ['w14:textId="77777777"', 'w14:textId="77777778"'],
    ['w:line="660"', 'w:line="661"'],
    [' A &amp;', ' B &amp;'],
  ])('restore 在改变任何目标/非目标内容后拒绝，不覆盖 %s', (from, to) => {
    const changed = apply(explicit);
    expect(changed.xml).toContain(from);
    const laterEdit = changed.xml.replace(from, to);
    expect(() => restoreTemplateParagraphOoxml(changed.receipt, laterEdit)).toThrow(
      expect.objectContaining({ code: 'CONFLICT' }),
    );
    expect(restoreTemplateParagraphOoxml(changed.receipt, changed.xml).fingerprint).toBe(
      fingerprintTemplateParagraphOoxml(explicit),
    );
  });

  it('不接受复制/伪造的计划和恢复凭据，调用方修改参数不会改写已定计划', () => {
    const properties: TemplateParagraphProperties = { fontSize: { unit: 'pt', value: 16 } };
    const before = p(run());
    const plan = planTemplateParagraphOoxml(before, properties);
    properties.fontSize!.value = 22;
    expect(plan.properties.fontSize!.value).toBe(16);
    expect(Object.isFrozen(plan)).toBe(true);
    expect(Object.isFrozen(plan.properties.fontSize)).toBe(true);
    expect(() =>
      applyTemplateParagraphOoxml(structuredClone(plan) as TemplateParagraphOoxmlPlan, before),
    ).toThrow(expect.objectContaining({ code: 'INVALID_PLAN' }));
    const changed = applyTemplateParagraphOoxml(plan, before);
    expect(() =>
      restoreTemplateParagraphOoxml(
        structuredClone(changed.receipt) as TemplateParagraphOoxmlReceipt,
        changed.xml,
      ),
    ).toThrow(expect.objectContaining({ code: 'INVALID_PLAN' }));
    expect(templateParagraphOoxmlScope).toMatchObject({
      nativeVerified: false,
      writePermission: false,
      restorePermission: false,
    });
    expect(changed).toMatchObject(templateParagraphOoxmlScope);
    expect(changed.receipt).toMatchObject(templateParagraphOoxmlScope);
  });
});

describe('模板参数只读取一次 own data descriptor 快照', () => {
  it('动态 Proxy 字号不会使展示计划为 NaN 而实际写入 32 half-points', () => {
    let reads = 0;
    const size = new Proxy(
      { unit: 'pt' as const, value: 16 },
      {
        get(target, key, receiver) {
          if (key === 'value') return ++reads === 1 ? 16 : NaN;
          return Reflect.get(target, key, receiver);
        },
      },
    );
    const before = p(run());
    const plan = planTemplateParagraphOoxml(before, { fontSize: size });
    expect(plan.properties.fontSize).toEqual({ unit: 'pt', value: 16 });
    expect(reads).toBe(0);
    const changed = applyTemplateParagraphOoxml(plan, before);
    expect(nodes(changed.xml, 'sz').map((node) => attr(node, 'val'))).toEqual(['32', '32']);
    expect(restoreTemplateParagraphOoxml(changed.receipt, changed.xml).fingerprint).toBe(
      fingerprintTemplateParagraphOoxml(before),
    );
  });

  it.each(['fontEastAsia', 'fontSize', 'lineSpacing', 'alignment'] as const)(
    '%s 的 root/nested 动态 get 都不执行，计划与写入来自同一 descriptor 快照',
    (property) => {
      const snapshots: Record<typeof property, TemplateParagraphProperties> = {
        fontEastAsia: { fontEastAsia: '黑体' },
        fontSize: { fontSize: { unit: 'pt', value: 16 } },
        lineSpacing: { lineSpacing: { mode: 'exact', unit: 'pt', value: 28 } },
        alignment: { alignment: 'left' },
      };
      const snapshot = snapshots[property];
      const get = vi.fn((): never => {
        throw new Error('Dynamic get must not execute.');
      });
      const input = { ...snapshot };
      if (input.fontSize) input.fontSize = new Proxy(input.fontSize, { get });
      if (input.lineSpacing) input.lineSpacing = new Proxy(input.lineSpacing, { get });
      const before = p(run());
      const plan = planTemplateParagraphOoxml(before, new Proxy(input, { get }));
      expect(plan.properties).toEqual(snapshot);
      expect(get).not.toHaveBeenCalled();
      const changed = applyTemplateParagraphOoxml(plan, before);
      const witness =
        property === 'fontEastAsia'
          ? ['rFonts', 'eastAsia', '黑体']
          : property === 'fontSize'
            ? ['sz', 'val', '32']
            : property === 'lineSpacing'
              ? ['spacing', 'line', '560']
              : ['jc', 'val', 'left'];
      expect(
        nodes(changed.xml, witness[0]!).every((node) => attr(node, witness[1]!) === witness[2]),
      ).toBe(true);
      expect(restoreTemplateParagraphOoxml(changed.receipt, changed.xml).fingerprint).toBe(
        fingerprintTemplateParagraphOoxml(before),
      );
    },
  );

  it.each(['root', 'fontSize', 'lineSpacing'] as const)(
    '%s accessor 拒绝且不执行属性 getter',
    (location) => {
      const get = vi.fn(() => 16);
      const accessor = Object.defineProperty({}, location === 'root' ? 'fontEastAsia' : 'value', {
        enumerable: true,
        get,
      });
      const input =
        location === 'root'
          ? accessor
          : location === 'fontSize'
            ? { fontSize: Object.assign(accessor, { unit: 'pt' }) }
            : { lineSpacing: Object.assign(accessor, { mode: 'exact', unit: 'pt' }) };
      expect(() =>
        planTemplateParagraphOoxml(p(run()), input as TemplateParagraphProperties),
      ).toThrow(expect.objectContaining({ code: 'INVALID_PROPERTIES' }));
      expect(get).not.toHaveBeenCalled();
    },
  );
});

describe('严格拒绝范围外属性、数值和结构', () => {
  it.each([
    {},
    { fontLatin: 'Arial' },
    { fontLatin: undefined },
    { unknown: 1 },
    { fontEastAsia: ' 宋体' },
    { fontEastAsia: '宋体 ' },
    { fontEastAsia: '' },
    { fontEastAsia: '宋\n体' },
    { fontEastAsia: '\ud800' },
    { fontSize: { unit: 'px', value: 16 } },
    { fontSize: { unit: 'pt', value: 10.25 } },
    { fontSize: { unit: 'pt', value: 0 } },
    { fontSize: { unit: 'pt', value: NaN } },
    { fontSize: { unit: 'pt', value: Infinity } },
    { fontSize: { unit: 'pt', value: 1638.5 } },
    { fontSize: { unit: 'pt', value: '16' } },
    { fontSize: { unit: 'pt', value: 16, extra: 1 } },
    { lineSpacing: { mode: 'multiple', value: 1.5 } },
    { lineSpacing: { mode: 'atLeast', unit: 'pt', value: 28 } },
    { lineSpacing: { mode: 'exact', unit: 'pt', value: 28.001 } },
    { lineSpacing: { mode: 'exact', unit: 'pt', value: 0.30000000000000004 } },
    { lineSpacing: { mode: 'exact', unit: 'pt', value: -1 } },
    { lineSpacing: { mode: 'exact', unit: 'pt', value: 1584.05 } },
    { alignment: 'justify' },
    { alignment: undefined },
  ])('不支持或不规范的属性在生成计划前拒绝 %#', (properties) => {
    expect(() =>
      planTemplateParagraphOoxml(p(run()), properties as TemplateParagraphProperties),
    ).toThrow(expect.objectContaining({ code: 'INVALID_PROPERTIES' }));
  });

  it('拒绝 accessor 和非数据原型，不执行调用方 getter', () => {
    const getter = vi.fn(() => '黑体');
    const properties = Object.defineProperty({}, 'fontEastAsia', { enumerable: true, get: getter });
    expect(() => planTemplateParagraphOoxml(p(run()), properties)).toThrow(
      expect.objectContaining({ code: 'INVALID_PROPERTIES' }),
    );
    expect(getter).not.toHaveBeenCalled();
    expect(() =>
      planTemplateParagraphOoxml(
        p(run()),
        Object.create({ fontEastAsia: '黑体' }) as TemplateParagraphProperties,
      ),
    ).toThrow(expect.objectContaining({ code: 'INVALID_PROPERTIES' }));
  });

  it.each([
    '<w:fldSimple w:instr="PAGE"/>',
    '<w:bookmarkStart w:id="1" w:name="x"/>',
    '<w:bookmarkEnd w:id="1"/>',
    '<w:commentRangeStart w:id="1"/>',
    '<w:ins/>',
    '<w:del/>',
    '<w:moveFrom/>',
    '<w:hyperlink/>',
    '<w:sdt/>',
    '<w:tbl/>',
    '<w:pPr><w:numPr/></w:pPr>',
    '<w:pPr><w:sectPr/></w:pPr>',
    '<w:pPr><w:pPrChange/></w:pPr>',
    '<w:pPr><w:unknown/></w:pPr>',
    run('<w:fldChar w:fldCharType="begin"/>'),
    run('<w:instrText>PAGE</w:instrText>'),
    run('<w:drawing/>'),
    run('<w:commentReference w:id="1"/>'),
    run('<w:cr/>'),
    run('<w:br w:type="page"/>'),
    run('<w:br w:type="column"/>'),
    run('<w:t>x</w:t>', '<w:rPrChange/>'),
    run('<w:t>x</w:t>', '<w:rFonts/><w:rFonts/>'),
    '<w:pPr><w:spacing/><w:spacing/></w:pPr>',
    '<w:pPr><w:jc w:val="left"/><w:spacing/></w:pPr>',
    run() + '<w:pPr/>',
    '<w:r><w:t>x</w:t><w:rPr/></w:r>',
    '<w:r><w:t><w:tab/></w:t></w:r>',
    '<w:r>unwrapped text</w:r>',
    '<w:r><w:t w:unknown="x">text</w:t></w:r>',
    run('<w:t>x</w:t>', '<w:sz w:val="024"/>'),
    run('<w:t>x</w:t>', '<w:sz w:val="24.0"/>'),
    run('<w:t>x</w:t>', '<w:sz w:val="0"/>'),
    run('<w:t>x</w:t>', '<w:spacing/>'),
    '<w:pPr><w:spacing w:line="+560"/></w:pPr>',
    '<w:pPr><w:spacing w:line="560.0"/></w:pPr>',
    '<w:pPr><w:spacing w:line="28pt"/></w:pPr>',
    '<w:pPr><w:spacing w:lineRule="exact"/></w:pPr>',
  ])('复杂/未知/重复/不规范段落结构拒绝 %#', (content) => {
    expect(() => planTemplateParagraphOoxml(p(content), title)).toThrow(
      expect.objectContaining({ code: 'UNSUPPORTED_XML' }),
    );
  });

  it.each([
    `<w:document xmlns:w="${W}"><w:body>${p(run())}</w:body></w:document>`,
    `<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage"/>`,
    p(run()) + p(run()),
    `<?xml version="1.0"?>${p(run())}`,
    `<!DOCTYPE w:p [<!ENTITY x "text">]>${p(run('<w:t>&x;</w:t>'))}`,
    p('<!--comment-->' + run()),
    p('<?instruction value?>' + run()),
    p(run('<w:t><![CDATA[text]]></w:t>')),
    p(run('<w:t>\ud800</w:t>')),
    p(run('<w:t>&#0;</w:t>')),
    p(run('<w:t>&#xD800;</w:t>')),
    p(run('<w:t>&#xFFFE;</w:t>')),
    `<p xmlns="${W}"/>`,
    p('<x:r/>'),
    p('<w:r>'),
    p(`<w:r xmlns:w="urn:shadow"/>`),
    p('<w:pPr><w:spacing xmlns:x="' + W + '" w:line="560" x:line="560"/></w:pPr>'),
    p('<w:pPr><w:spacing w:line="560" w:line="560"/></w:pPr>'),
    p('<w:pPr><w:spacing w:line=560/></w:pPr>'),
  ])('只接受单个完整 Word p 片段，不接整包/文档/恢复型解析 %#', (xml) => {
    expect(() => planTemplateParagraphOoxml(xml, title)).toThrow(
      expect.objectContaining({ code: 'UNSUPPORTED_XML' }),
    );
  });
});
