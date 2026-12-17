import { describe, expect, it, vi } from 'vitest';
import type { TemplateSectionProperties } from '../../features/document-styles/template-spec';
import {
  applyTemplateSectionOoxml,
  createTemplateSectionOoxmlOwner,
  disposeTemplateSectionOoxmlOwner,
  fingerprintTemplateSectionOoxml,
  inspectTemplateSectionOoxml,
  planTemplateSectionOoxml,
  restoreTemplateSectionOoxml,
  templateSectionOoxmlScope,
} from './template-section-ooxml';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const X = 'http://www.w3.org/XML/1998/namespace';
const NS = 'http://www.w3.org/2000/xmlns/';
const margin =
  '<w:pgMar w:top="1440" w:right="1800" w:bottom="1500" w:left="1600" w:header="720" w:footer="600" w:gutter="80"/>';
const section = (children = margin, attrs = '') =>
  `<w:sectPr xmlns:w="${W}"${attrs}>${children}</w:sectPr>`;
const before = section(
  '\n<w:type w:val="nextPage"/>' +
    '<w:pgSz w:w="11906" w:h="16838" w:orient="portrait" w:code="9"/>\n' +
    margin +
    '\n<w:cols w:space="425" w:num="1" w:sep="0" w:equalWidth="1"/>' +
    '<w:formProt w:val="0"/><w:vAlign w:val="top"/><w:noEndnote/>' +
    '<w:titlePg w:val="false"/><w:textDirection w:val="lrTb"/><w:bidi w:val="off"/>' +
    '<w:rtlGutter w:val="0"/><w:docGrid w:type="lines" w:linePitch="312" w:charSpace="-1"/>\n',
  ' w:rsidR="11111111" w:rsidDel="22222222" w:rsidRPr="33333333" w:rsidSect="00abcdef" xmlns:unused="urn:one"',
);
const names = {
  marginTop: 'top',
  marginRight: 'right',
  marginBottom: 'bottom',
  marginLeft: 'left',
  headerDistance: 'header',
  footerDistance: 'footer',
} as const;
const six = Object.keys(names) as Array<keyof TemplateSectionProperties>;
const point = (value: number) => ({ unit: 'pt' as const, value });
function apply(xml = before, input: TemplateSectionProperties = { marginTop: point(100) }) {
  const owner = createTemplateSectionOoxmlOwner();
  const plan = planTemplateSectionOoxml(owner, xml, input);
  const changed = applyTemplateSectionOoxml(owner, plan, xml);
  return { owner, plan, changed };
}
function roundtrip(xml = before, input?: TemplateSectionProperties) {
  const result = apply(xml, input);
  const restored = restoreTemplateSectionOoxml(
    result.owner,
    result.changed.receipt,
    result.changed.xml,
  );
  expect(restored.xml).toBe(xml);
  expect(restored.fingerprint).toBe(fingerprintTemplateSectionOoxml(xml));
  return { ...result, restored };
}
function invalidXml(xml: string) {
  expect(() => inspectTemplateSectionOoxml(xml)).toThrow(
    expect.objectContaining({ code: 'UNSUPPORTED_XML' }),
  );
}

describe('六项显式节属性的窄修改和原貌恢复', () => {
  it('独立读取六个显式 twip 原值，未声称原生权限', () => {
    const observed = inspectTemplateSectionOoxml(before);
    expect(observed.twips).toEqual({
      marginTop: 1440,
      marginRight: 1800,
      marginBottom: 1500,
      marginLeft: 1600,
      headerDistance: 720,
      footerDistance: 600,
    });
    expect(observed.fingerprint).toBe(fingerprintTemplateSectionOoxml(before));
    expect(Object.isFrozen(observed)).toBe(true);
    expect(Object.isFrozen(observed.twips)).toBe(true);
    expect(observed).toMatchObject(templateSectionOoxmlScope);
  });
  it.each(six)('只修改 %s，其他值/属性/元数据/空白/布局逐字节保持', (property) => {
    const old = inspectTemplateSectionOoxml(before).twips[property];
    const { changed } = roundtrip(before, { [property]: point(33.05) });
    expect(changed.xml).toBe(
      before.replace(`w:${names[property]}="${old}"`, `w:${names[property]}="661"`),
    );
    expect(inspectTemplateSectionOoxml(changed.xml).twips).toEqual({
      ...inspectTemplateSectionOoxml(before).twips,
      [property]: 661,
    });
  });
  it('同时请求全部六项，零和上下界精确编码，恢复无整节重放', () => {
    const input = {
      marginTop: point(0),
      marginRight: point(0.05),
      marginBottom: point(33),
      marginLeft: point(28),
      headerDistance: point(1584),
      footerDistance: point(28.05),
    };
    const { changed } = roundtrip(before, input);
    expect(inspectTemplateSectionOoxml(changed.xml).twips).toEqual({
      marginTop: 0,
      marginRight: 1,
      marginBottom: 660,
      marginLeft: 560,
      headerDistance: 31680,
      footerDistance: 561,
    });
  });
  it('接受全部六项原值为0及31680，不推断缺失或默认值', () => {
    for (const value of ['0', '31680']) {
      const xml = section(margin.replace(/="[0-9]+"/gu, `="${value}"`));
      const { changed } = roundtrip(xml);
      expect(inspectTemplateSectionOoxml(xml).twips).toEqual(
        Object.fromEntries(six.map((key) => [key, Number(value)])),
      );
      expect(inspectTemplateSectionOoxml(changed.xml).twips.marginTop).toBe(2000);
    }
  });
  it('前缀别名和属性不同前缀保持，不依赖字面 w', () => {
    const xml = section(margin.replace('w:top=', 'a:top='), ` xmlns:a="${W}"`)
      .replaceAll('w:', 'z:')
      .replace('xmlns:w=', 'xmlns:z=');
    const { changed } = roundtrip(xml);
    expect(changed.xml).toContain('a:top="2000"');
    expect(changed.xml).toContain('<z:pgMar');
  });
  it('保留请求属性原始实体拼写和引号；restore只改fresh after的对应值', () => {
    const xml = before.replace('w:top="1440"', "w:top='&#49;440'");
    const { changed } = roundtrip(xml);
    expect(changed.xml).toContain("w:top='2000'");
  });
  it('计划时及应用时语义等同实体拼写可不同，origin以fresh before为准', () => {
    const owner = createTemplateSectionOoxmlOwner();
    const plan = planTemplateSectionOoxml(owner, before, { marginTop: point(100) });
    const fresh = before.replace('w:top="1440"', 'w:top="&#x31;440"');
    const changed = applyTemplateSectionOoxml(owner, plan, fresh);
    expect(restoreTemplateSectionOoxml(owner, changed.receipt, changed.xml).xml).toBe(fresh);
  });
  it('restore接受fresh after的等同属性顺序/引号，保留其余fresh拼写', () => {
    const { owner, changed } = apply();
    const fresh = changed.xml.replace(
      'w:top="2000" w:right="1800"',
      "w:right='1800' w:top='&#50;000'",
    );
    const restored = restoreTemplateSectionOoxml(owner, changed.receipt, fresh);
    expect(restored.xml).toBe(fresh.replace("w:top='&#50;000'", "w:top='1440'"));
    expect(restored.fingerprint).toBe(fingerprintTemplateSectionOoxml(before));
  });
  it('相同值的明确请求也可安全往返', () => {
    roundtrip(before, { marginTop: point(72), footerDistance: point(30) });
  });
});

describe('Word 另存的页眉、页脚和页码', () => {
  const references = [
    ['header', 'even'],
    ['header', 'default'],
    ['footer', 'even'],
    ['footer', 'default'],
    ['header', 'first'],
    ['footer', 'first'],
  ].map(([kind, role], index) => ({ kind, role, id: `rId${index + 7}` }));
  const links = references
    .map(({ kind, role, id }) => `<w:${kind}Reference w:type="${role}" r:id="${id}"/>`)
    .join('');
  const numbering = '<w:pgNumType w:fmt="numberInDash" w:start="1"/>';
  const xml = section(links + margin + numbering + '<w:cols w:space="720"/>', ` xmlns:r="${R}"`);

  it('交错的六个引用按角色读取，修改页边距保留页码和全部引用，恢复逐字一致', () => {
    const result = inspectTemplateSectionOoxml(xml);
    expect(result.references).toEqual(references);
    expect(Object.isFrozen(result.references)).toBe(true);
    expect(result.references.every(Object.isFrozen)).toBe(true);
    const { changed } = roundtrip(xml);
    expect(changed.xml).toBe(xml.replace('w:top="1440"', 'w:top="2000"'));
  });

  it.each([
    ['页码格式', 'numberInDash', 'decimal'],
    ['页码起始值', 'w:start="1"', 'w:start="2"'],
    ['页脚引用', 'rId10', 'rId13'],
  ])('应用和恢复均拒绝%s变化', (_label, from, to) => {
    const { owner, changed } = apply(xml);
    const plan = planTemplateSectionOoxml(owner, xml, { marginLeft: point(28) });
    expect(() => applyTemplateSectionOoxml(owner, plan, xml.replace(from, to))).toThrow(
      expect.objectContaining({ code: 'CONFLICT' }),
    );
    expect(() =>
      restoreTemplateSectionOoxml(owner, changed.receipt, changed.xml.replace(from, to)),
    ).toThrow(expect.objectContaining({ code: 'CONFLICT' }));
  });

  it.each([
    xml.replace(R, 'urn:other'),
    xml.replace('r:id', 'w:id'),
    xml.replace('r:id', 'id'),
    xml.replace('rId10', 'rId9'),
    xml.replace('rId10', 'bad id'),
    xml.replace('rId10', 'x'.repeat(129)),
    xml.replace('even', 'first'),
    xml.replace('even', 'odd'),
    xml.replace('r:id', 'w:val="1" r:id'),
    xml.replace(links + margin, margin + links),
    xml.replace(numbering, numbering + numbering),
    xml.replace(margin + numbering, numbering + margin),
    xml.replace('numberInDash', 'unknown'),
    xml.replace('w:start="1"', 'w:start="01"'),
    xml.replace('w:start="1"', 'w:start="-1"'),
  ])('拒绝角色、命名空间、顺序或页码异常的样本 %#', invalidXml);
});

describe('完整结构指纹与写前/恢复前冲突', () => {
  it('属性顺序、标准实体拼写、引号、空叶元素写法和XML换行规范化等同', () => {
    const equivalent = before
      .replace('w:top="1440" w:right="1800"', "w:right='1800' w:top='&#x31;440'")
      .replace('w:gutter="80"/>', 'w:gutter="80"></w:pgMar>')
      .replaceAll('\n', '\r\n');
    expect(fingerprintTemplateSectionOoxml(equivalent)).toBe(
      fingerprintTemplateSectionOoxml(before),
    );
  });
  const mutations = [
    ['请求属性', 'w:top="1440"', 'w:top="1441"'],
    ['未请求属性', 'w:right="1800"', 'w:right="1801"'],
    ['非目标gutter', 'w:gutter="80"', 'w:gutter="81"'],
    ['纸张尺寸', 'w:w="11906"', 'w:w="11907"'],
    ['节类型', 'w:val="nextPage"', 'w:val="continuous"'],
    ['列属性', 'w:space="425"', 'w:space="426"'],
    ['网格', 'w:linePitch="312"', 'w:linePitch="313"'],
    ['元数据', 'w:rsidSect="00abcdef"', 'w:rsidSect="00abcdee"'],
    ['未使用命名空间', 'xmlns:unused="urn:one"', 'xmlns:unused="urn:two"'],
    ['内部空白', '\n<w:type', ' \n<w:type'],
    ['外部空白', '</w:sectPr>', '</w:sectPr> '],
  ] as const;
  it.each(mutations)('apply拒绝完整before中改变的%s；失败不消耗原计划', (_label, from, to) => {
    const owner = createTemplateSectionOoxmlOwner();
    const plan = planTemplateSectionOoxml(owner, before, { marginTop: point(100) });
    expect(() => applyTemplateSectionOoxml(owner, plan, before.replace(from, to))).toThrow(
      expect.objectContaining({ code: 'CONFLICT' }),
    );
    expect(applyTemplateSectionOoxml(owner, plan, before).fingerprint).toBe(plan.afterFingerprint);
  });
  it.each(mutations.filter((entry) => entry[0] !== '请求属性'))(
    'restore拒绝after中改变的%s',
    (_label, from, to) => {
      const { owner, changed } = apply();
      expect(() =>
        restoreTemplateSectionOoxml(owner, changed.receipt, changed.xml.replace(from, to)),
      ).toThrow(expect.objectContaining({ code: 'CONFLICT' }));
      expect(restoreTemplateSectionOoxml(owner, changed.receipt, changed.xml).xml).toBe(before);
    },
  );
  it('restore拒绝请求属性本身的后续改动', () => {
    const { owner, changed } = apply();
    expect(() =>
      restoreTemplateSectionOoxml(
        owner,
        changed.receipt,
        changed.xml.replace('w:top="2000"', 'w:top="2001"'),
      ),
    ).toThrow(expect.objectContaining({ code: 'CONFLICT' }));
  });
  it('别名前缀的重命名仍是完整指纹变化', () => {
    const owner = createTemplateSectionOoxmlOwner();
    const plan = planTemplateSectionOoxml(owner, before, { marginTop: point(100) });
    const fresh = before.replaceAll('w:', 'a:').replace('xmlns:w=', 'xmlns:a=');
    expect(() => applyTemplateSectionOoxml(owner, plan, fresh)).toThrow(
      expect.objectContaining({ code: 'CONFLICT' }),
    );
  });
});

describe('所有权、单次handle和owner生命周期', () => {
  it('同XML的不同owner不能应用或恢复另一owner的handle', () => {
    const { owner, plan, changed } = apply();
    const other = createTemplateSectionOoxmlOwner();
    const otherPlan = planTemplateSectionOoxml(other, before, { marginTop: point(100) });
    expect(() => applyTemplateSectionOoxml(owner, otherPlan, before)).toThrow(
      expect.objectContaining({ code: 'INVALID_PLAN' }),
    );
    expect(() => applyTemplateSectionOoxml(other, plan, before)).toThrow(
      expect.objectContaining({ code: 'INVALID_PLAN' }),
    );
    expect(() => restoreTemplateSectionOoxml(other, changed.receipt, changed.xml)).toThrow(
      expect.objectContaining({ code: 'INVALID_PLAN' }),
    );
    expect(applyTemplateSectionOoxml(other, otherPlan, before).xml).toBe(changed.xml);
    expect(restoreTemplateSectionOoxml(owner, changed.receipt, changed.xml).xml).toBe(before);
  });
  it.each(['spread', 'structuredClone', 'json', 'forged'] as const)(
    '%s副本/伪造owner、plan、receipt全部拒绝',
    (method) => {
      const clone = <T extends object>(value: T): T =>
        method === 'spread'
          ? { ...value }
          : method === 'structuredClone'
            ? structuredClone(value)
            : method === 'json'
              ? (JSON.parse(JSON.stringify(value)) as T)
              : Object.freeze({ ...value });
      const owner = createTemplateSectionOoxmlOwner();
      const plan = planTemplateSectionOoxml(owner, before, { marginTop: point(100) });
      expect(() =>
        planTemplateSectionOoxml(clone(owner), before, { marginTop: point(100) }),
      ).toThrow(expect.objectContaining({ code: 'INVALID_OWNER' }));
      expect(() => applyTemplateSectionOoxml(owner, clone(plan), before)).toThrow(
        expect.objectContaining({ code: 'INVALID_PLAN' }),
      );
      const changed = applyTemplateSectionOoxml(owner, plan, before);
      expect(() => restoreTemplateSectionOoxml(owner, clone(changed.receipt), changed.xml)).toThrow(
        expect.objectContaining({ code: 'INVALID_PLAN' }),
      );
      expect(restoreTemplateSectionOoxml(owner, changed.receipt, changed.xml).xml).toBe(before);
    },
  );
  it('dispose使已有plan和receipt失效，新的同XML owner也不能复活旧handle', () => {
    const { owner, changed } = apply();
    const nextPlan = planTemplateSectionOoxml(owner, changed.xml, { marginRight: point(12) });
    disposeTemplateSectionOoxmlOwner(owner);
    expect(() => applyTemplateSectionOoxml(owner, nextPlan, changed.xml)).toThrow(
      expect.objectContaining({ code: 'INVALID_OWNER' }),
    );
    expect(() => restoreTemplateSectionOoxml(owner, changed.receipt, changed.xml)).toThrow(
      expect.objectContaining({ code: 'INVALID_OWNER' }),
    );
    expect(() =>
      restoreTemplateSectionOoxml(createTemplateSectionOoxmlOwner(), changed.receipt, changed.xml),
    ).toThrow(expect.objectContaining({ code: 'INVALID_PLAN' }));
  });
  it('成功apply消耗计划并使同代其他预览过期；成功restore消耗收据', () => {
    const owner = createTemplateSectionOoxmlOwner();
    const plan = planTemplateSectionOoxml(owner, before, { marginTop: point(100) });
    const obsolete = planTemplateSectionOoxml(owner, before, { marginRight: point(1) });
    const changed = applyTemplateSectionOoxml(owner, plan, before);
    for (const handle of [plan, obsolete])
      expect(() => applyTemplateSectionOoxml(owner, handle, before)).toThrow(
        expect.objectContaining({ code: 'INVALID_PLAN' }),
      );
    restoreTemplateSectionOoxml(owner, changed.receipt, changed.xml);
    expect(() => restoreTemplateSectionOoxml(owner, changed.receipt, changed.xml)).toThrow(
      expect.objectContaining({ code: 'INVALID_PLAN' }),
    );
  });
  it('新apply只保留最近一次收据，旧收据不因后续restore而恢复有效', () => {
    const first = apply();
    const plan = planTemplateSectionOoxml(first.owner, first.changed.xml, {
      marginRight: point(10),
    });
    const second = applyTemplateSectionOoxml(first.owner, plan, first.changed.xml);
    expect(() =>
      restoreTemplateSectionOoxml(first.owner, first.changed.receipt, first.changed.xml),
    ).toThrow(expect.objectContaining({ code: 'INVALID_PLAN' }));
    expect(restoreTemplateSectionOoxml(first.owner, second.receipt, second.xml).xml).toBe(
      first.changed.xml,
    );
    expect(() =>
      restoreTemplateSectionOoxml(first.owner, first.changed.receipt, first.changed.xml),
    ).toThrow(expect.objectContaining({ code: 'INVALID_PLAN' }));
  });
  it('计划与origin隔离调用方修改，所有公开对象冻结且权限全false', () => {
    const owner = createTemplateSectionOoxmlOwner();
    const input = { marginTop: point(100) };
    const plan = planTemplateSectionOoxml(owner, before, input);
    input.marginTop.value = 3;
    const changed = applyTemplateSectionOoxml(owner, plan, before);
    const restored = restoreTemplateSectionOoxml(owner, changed.receipt, changed.xml);
    expect(plan.properties.marginTop?.value).toBe(100);
    expect(inspectTemplateSectionOoxml(changed.xml).twips.marginTop).toBe(2000);
    for (const object of [
      owner,
      plan,
      changed,
      changed.receipt,
      restored,
      templateSectionOoxmlScope,
    ]) {
      expect(Object.isFrozen(object)).toBe(true);
      expect(object).toMatchObject({
        nativeVerified: false,
        writePermission: false,
        restorePermission: false,
      });
    }
    expect(Object.isFrozen(plan.properties)).toBe(true);
    expect(Object.isFrozen(plan.properties.marginTop)).toBe(true);
  });
});

describe('来源data descriptor的一次快照', () => {
  it('动态16→NaN的普通get完全不执行，公开值和实际320 twips一致', () => {
    let reads = 0;
    const value = new Proxy(point(16), {
      get(target, key, receiver) {
        return key === 'value' ? (++reads === 1 ? 16 : NaN) : Reflect.get(target, key, receiver);
      },
    });
    const { plan, changed } = roundtrip(before, { marginTop: value });
    expect(reads).toBe(0);
    expect(plan.properties.marginTop).toEqual(point(16));
    expect(inspectTemplateSectionOoxml(changed.xml).twips.marginTop).toBe(320);
  });
  it('root/nested每个descriptor恰读一次，抛异常的普通get不执行', () => {
    const get = vi.fn((): never => {
      throw new Error('get must not run');
    });
    const nestedDescriptor = vi.fn(Reflect.getOwnPropertyDescriptor);
    const value = new Proxy(point(28.05), { get, getOwnPropertyDescriptor: nestedDescriptor });
    const rootDescriptor = vi.fn(Reflect.getOwnPropertyDescriptor);
    const input = new Proxy(
      { marginTop: value },
      { get, getOwnPropertyDescriptor: rootDescriptor },
    );
    const { plan, changed } = roundtrip(before, input);
    expect(get).not.toHaveBeenCalled();
    expect(rootDescriptor.mock.calls.map((call) => call[1])).toEqual(['marginTop']);
    expect(nestedDescriptor.mock.calls.map((call) => call[1])).toEqual(['unit', 'value']);
    expect(plan.properties.marginTop).toEqual(point(28.05));
    expect(inspectTemplateSectionOoxml(changed.xml).twips.marginTop).toBe(561);
  });
  it.each(['root', 'nested'] as const)('%s accessor拒绝且不执行getter', (where) => {
    const get = vi.fn(() => point(10));
    const input =
      where === 'root'
        ? Object.defineProperty({}, 'marginTop', { enumerable: true, get })
        : { marginTop: Object.defineProperty({ unit: 'pt' }, 'value', { enumerable: true, get }) };
    expect(() =>
      planTemplateSectionOoxml(
        createTemplateSectionOoxmlOwner(),
        before,
        input as TemplateSectionProperties,
      ),
    ).toThrow(expect.objectContaining({ code: 'INVALID_PROPERTIES' }));
    expect(get).not.toHaveBeenCalled();
  });
  it('null prototype数据有效；revoked proxy拒绝为受控属性错误', () => {
    const input = Object.assign(Object.create(null) as TemplateSectionProperties, {
      marginTop: Object.assign(Object.create(null) as object, point(10)),
    });
    roundtrip(before, input);
    const revoked = Proxy.revocable(point(10), {});
    revoked.revoke();
    expect(() =>
      planTemplateSectionOoxml(createTemplateSectionOoxmlOwner(), before, {
        marginTop: revoked.proxy,
      }),
    ).toThrow(expect.objectContaining({ code: 'INVALID_PROPERTIES' }));
  });
});

describe('目标属性和精确单位拒绝', () => {
  it.each([
    {},
    { fontSize: point(10) },
    { marginTop: undefined },
    { marginTop: 10 },
    { marginTop: { unit: 'twip', value: 20 } },
    { marginTop: { unit: 'pt' } },
    { marginTop: { unit: 'pt', value: '10' } },
    { marginTop: { unit: 'pt', value: NaN } },
    { marginTop: point(Infinity) },
    { marginTop: point(-1) },
    { marginTop: point(-0) },
    { marginTop: point(1584.05) },
    { marginTop: point(0.01) },
    { marginTop: point(28.051) },
    { marginTop: point(0.1 + 0.2) },
    { marginTop: { unit: 'pt', value: 10, extra: true } },
    Object.assign(Object.create({ inherited: true }) as object, { marginTop: point(10) }),
    { marginTop: Object.assign(Object.create({ inherited: true }) as object, point(10)) },
    { marginTop: point(10), [Symbol('unknown')]: true },
    Object.defineProperty({ marginTop: point(10) }, 'hidden', { value: 1 }),
    { marginTop: Object.defineProperty(point(10), 'hidden', { value: 1 }) },
    [] as unknown,
  ])('拒绝越界/未知/非数据/非精确目标 %#', (input) => {
    expect(() =>
      planTemplateSectionOoxml(
        createTemplateSectionOoxmlOwner(),
        before,
        input as TemplateSectionProperties,
      ),
    ).toThrow(expect.objectContaining({ code: 'INVALID_PROPERTIES' }));
  });
});

describe('节schema、规范数字和有界范围拒绝', () => {
  it.each(six)('缺少显式%s即拒绝，不补默认值', (property) =>
    invalidXml(section(margin.replace(new RegExp(` w:${names[property]}="[0-9]+"`, 'u'), ''))),
  );
  it.each([
    '-1',
    '-0',
    '+1',
    '01',
    '1.0',
    '1e3',
    ' 1',
    '1 ',
    '1\n',
    '31681',
    'NaN',
    'Infinity',
    '１',
  ])('拒绝非规范/越界原始twip %j', (value) =>
    invalidXml(section(margin.replace('w:top="1440"', `w:top="${value}"`))),
  );
  it.each([
    section(''),
    section(margin + margin),
    section('<w:pgSz w:w="11906"/>' + margin),
    section('<w:pgSz w:w="0" w:h="16838"/>' + margin),
    section('<w:pgSz w:w="11906" w:h="16838" w:orient="auto"/>' + margin),
    section(margin + '<w:pgSz w:w="11906" w:h="16838"/>'),
    section(margin + '<w:cols w:num="2"/>'),
    section(margin + '<w:cols w:equalWidth="0"/>'),
    section(margin + '<w:cols><w:col w:w="100"/></w:cols>'),
    section(margin + '<w:docGrid w:charSpace="2147483648"/>'),
    section(margin + '<w:pgBorders/>'),
    section(margin + '<w:sectPrChange/>'),
    section('<w:headerReference/>' + margin),
    section('<w:footerReference/>' + margin),
    section(margin.replace('w:gutter="80"', 'w:gutter="-1"')),
    section(margin.replace('w:gutter="80"', 'w:unknown="80"')),
    section(margin, ' w:rsidSect="0abcdef"'),
    section(margin, ' w:unknown="11111111"'),
    `<w:document xmlns:w="${W}"><w:body>${section()}</w:body></w:document>`,
    `<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage"/>`,
    section('<w:p/>' + margin),
    section('<w:tbl/>' + margin),
    section(margin + '正文'),
    section(margin + '<w:bidi w:val="mixed"/>'),
    section(margin + '<w:vAlign/>'),
  ])('拒绝缺失/重复/未知/复杂/顺序错误结构 %#', invalidXml);
  it('长度及每元素属性数有硬上限', () => {
    invalidXml(section(margin + ' '.repeat(20_000)));
    invalidXml(
      section(
        margin,
        Array.from({ length: 32 }, (_, index) => ` xmlns:n${index}="urn:n${index}"`).join(''),
      ),
    );
  });
});

describe('独立严格XML与namespace验证，不依赖DOMParser的恢复行为', () => {
  it.each([
    section().replace('xmlns:w=', 'xmlns:x='),
    `<sectPr xmlns="${W}">${margin}</sectPr>`,
    section().replace(W, 'urn:wrong'),
    section(margin.replace('w:pgMar', 'x:pgMar')),
    section(margin.replace('w:top=', 'x:top=')),
    section(margin.replace('w:top=', 'top=')),
    section(margin.replace('w:top=', 'x:top='), ' xmlns:x="urn:wrong"'),
    section(margin.replace('/>', ` xmlns:w="urn:wrong"/>`)),
    section(margin, ` xmlns:xml="urn:wrong"`),
    section(margin, ` xmlns:x="${X}"`),
    section(margin, ` xmlns="${X}"`),
    section(margin, ` xmlns:x="${NS}"`),
    section(margin, ' xmlns:xmlns="urn:wrong"'),
    section(margin, ' xmlns:x=""'),
    section(margin, ' xmlns:x="relative"'),
    section(margin, ' xmlns:x="urn:wrong space"'),
    section(margin.replace('w:top="1440"', 'w:top="1440" w:top="1440"')),
    section(margin.replace('w:top="1440"', 'w:top="1440" a:top="1440"'), ` xmlns:a="${W}"`),
    section(margin.replace('w:top="1440"', 'w:top=1440')),
    section(margin.replace('w:top="1440" w:right=', 'w:top="1440"w:right=')),
    section(margin).replace('</w:sectPr>', '</w:pgMar>'),
    section(margin).replace('</w:sectPr>', ''),
    section() + section(),
    section() + 'garbage',
    '\u00a0' + section(),
    '<?xml version="1.0"?>' + section(),
    '<?mso-application progid="Word.Document"?>' + section(),
    '<!DOCTYPE w:sectPr [<!ENTITY a "1">]>' + section(),
    section('<!-- comment -->' + margin),
    section('<![CDATA[ ]]>' + margin),
    section('<?pi test?>' + margin),
    section(margin.replace('w:top="1440"', 'w:top="&unknown;"')),
    section(margin.replace('w:top="1440"', 'w:top="14&40"')),
    section(margin.replace('w:top="1440"', 'w:top="14<40"')),
    section(margin.replace('w:top="1440"', 'w:top="&#X31;440"')),
    section(margin.replace('w:top="1440"', 'w:top="&#x;440"')),
    section(margin.replace('w:top="1440"', 'w:top="&#-1;440"')),
    section(margin.replace('w:top="1440"', 'w:top="&#9;1440"')),
    section(margin.replace('w:top="1440"', 'w:top="&#xA;1440"')),
    section(margin, ' xmlns:x="urn:&#0;"'),
    section(margin, ' xmlns:x="urn:&#xD800;"'),
    section(margin, ' xmlns:x="urn:&#xFFFE;"'),
    section(margin, ' xmlns:x="urn:&#1114112;"'),
    section(margin, ' xmlns:x="urn:\u0000"'),
    section(margin, ' xmlns:x="urn:\ud800"'),
    section(margin, ' xmlns:x="urn:\udc00"'),
    section(margin).replace('<w:sectPr', '<w::sectPr'),
    section(margin).replace('<w:sectPr', '<-w:sectPr'),
    section(margin, ' xmlns:K="urn:a"'),
    section(margin.replace('<w:pgMar', '<w:pgMar/ junk')),
  ])('拒绝不良XML/命名空间而非修复 %#', invalidXml);
  it('合法未使用namespace、默认namespace清空及xml标准声明完整保留', () => {
    const xml = section(margin, ` xmlns="" xmlns:xml="${X}" xmlns:a="urn:a&amp;b"`);
    roundtrip(xml);
  });
});
