import { DOMParser as XmlDomParser, XMLSerializer as XmlDomSerializer } from '@xmldom/xmldom';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { TemplateParagraphProperties } from '../../features/document-styles/template-spec';
import {
  applyTemplateNativeParagraphOoxml,
  createTemplateNativeParagraphWriter,
  inspectTemplateNativeParagraphOoxml,
  planTemplateNativeParagraphOoxml,
  restoreTemplateNativeParagraphOoxml,
  templateNativeParagraphOoxmlLimits,
  templateNativeParagraphOoxmlScope,
  TemplateNativeParagraphOoxmlError,
  type TemplateNativeParagraphOoxmlPlan,
  type TemplateNativeParagraphOoxmlReceipt,
} from './template-native-ooxml';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const PKG = 'http://schemas.microsoft.com/office/2006/xmlPackage';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const XMLNS = 'http://www.w3.org/2000/xmlns/';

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

const types = {
  rootRels: 'application/vnd.openxmlformats-package.relationships+xml',
  document: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
  styles: 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml',
  settings: 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml',
  fontTable: 'application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml',
};
const part = (name: string, type: string, xml: string) =>
  `<pkg:part pkg:name="${name}" pkg:contentType="${type}"><pkg:xmlData>${xml}</pkg:xmlData></pkg:part>`;
const relation = (id: string, kind: string, destination: string) =>
  `<rel:Relationship Id="${id}" Type="${OFFICE_REL}${kind}" Target="${destination}"/>`;
const normalStyle =
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';
const plain = '<w:p><w:r><w:t>正文</w:t></w:r></w:p>';
const section =
  '<w:sectPr w:rsidR="44444444"><w:type w:val="nextPage"/>' +
  '<w:pgSz w:w="11906" w:h="16838" w:orient="portrait"/>' +
  '<w:pgMar w:top="1440" w:right="1500" w:bottom="1440" w:left="1500" w:header="720" w:footer="720" w:gutter="0"/>' +
  '<w:cols w:space="720" w:num="1"/><w:docGrid w:type="lines" w:linePitch="312"/></w:sectPr>';
const boundary =
  '<w:p w14:paraId="ABCDEF12" w14:textId="77777777" w:rsidR="12345678" w:rsidRDefault="12345678"/>';
const settings =
  '<w:settings><w:view w:val="print"/><w:zoom w:percent="100" w:val="none"/>' +
  '<w:proofState w:spelling="clean" w:grammar="dirty"/><w:defaultTabStop w:val="720"/>' +
  '<w:characterSpacingControl w:val="doNotCompress"/><w:compat/>' +
  '<w:rsids><w:rsidRoot w:val="12345678"/><w:rsid w:val="87654321"/></w:rsids></w:settings>';
const fonts =
  '<w:fonts><w:font w:name="宋体"><w:altName w:val="SimSun"/><w:panose1 w:val="02010600030101010101"/>' +
  '<w:charset w:val="86"/><w:family w:val="auto"/><w:pitch w:val="variable"/>' +
  '<w:sig w:usb0="00000001" w:usb1="00000000" w:usb2="00000000" w:usb3="00000000" w:csb0="00000000" w:csb1="00000000"/>' +
  '</w:font></w:fonts>';
const explicitParagraph =
  '<w:p w14:paraId="11111111" w14:textId="22222222" w:rsidR="33333333" w:rsidRDefault="33333333">' +
  '<w:pPr><w:pStyle w:val="Normal"/><w:keepNext/>' +
  '<w:spacing w:before="120" w:after="60" w:line="360" w:lineRule="auto"/><w:jc w:val="both"/>' +
  '<w:rPr><w:rFonts w:ascii="Arial" w:eastAsiaTheme="minorEastAsia"/><w:sz w:val="26"/><w:szCs w:val="24"/></w:rPr></w:pPr>' +
  '<w:r w:rsidR="33333333"><w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="宋体" w:eastAsiaTheme="majorEastAsia"/>' +
  '<w:b/><w:color w:val="123456"/><w:sz w:val="24"/><w:szCs w:val="22"/></w:rPr>' +
  '<w:t xml:space="preserve"> 甲 &amp; 乙 </w:t><w:tab/><w:br w:type="textWrapping"/><w:t>第二行😀</w:t></w:r>' +
  '<w:r><w:t>继承格式</w:t></w:r></w:p>';

interface FixtureOptions {
  body?: string;
  styles?: string;
  settings?: string;
  fonts?: string;
  rootAttrs?: string;
  mainAttrs?: string;
  rootRelations?: string;
  documentRelations?: string;
}
function fixture(options: FixtureOptions = {}): string {
  const supportRelations =
    relation('rStyles', 'styles', 'styles.xml') +
    (options.settings ? relation('rSettings', 'settings', 'settings.xml') : '') +
    (options.fonts ? relation('rFonts', 'fontTable', 'fontTable.xml') : '');
  return (
    `<pkg:package xmlns:pkg="${PKG}" xmlns:w="${W}" xmlns:w14="${W14}" xmlns:rel="${REL}"${options.rootAttrs ?? ''}>` +
    part(
      '/_rels/.rels',
      types.rootRels,
      `<rel:Relationships>${options.rootRelations ?? relation('rDocument', 'officeDocument', 'word/document.xml')}</rel:Relationships>`,
    ) +
    part(
      '/word/document.xml',
      types.document,
      `<w:document${options.mainAttrs ?? ''}><w:body>${options.body ?? plain + section}</w:body></w:document>`,
    ) +
    part(
      '/word/_rels/document.xml.rels',
      types.rootRels,
      `<rel:Relationships>${options.documentRelations ?? supportRelations}</rel:Relationships>`,
    ) +
    part(
      '/word/styles.xml',
      types.styles,
      options.styles ?? `<w:styles>${normalStyle}</w:styles>`,
    ) +
    (options.settings ? part('/word/settings.xml', types.settings, options.settings) : '') +
    (options.fonts ? part('/word/fontTable.xml', types.fontTable, options.fonts) : '') +
    '</pkg:package>'
  );
}
const title: TemplateParagraphProperties = {
  fontEastAsia: '方正小标宋简体',
  fontSize: { unit: 'pt', value: 22 },
  lineSpacing: { mode: 'exact', unit: 'pt', value: 33 },
  alignment: 'center',
};
const parse = (xml: string) => new DOMParser().parseFromString(xml, 'application/xml');
const wordNodes = (xml: string, name: string) =>
  Array.from(parse(xml).getElementsByTagNameNS(W, name));
function errorCode(action: () => unknown, code: TemplateNativeParagraphOoxmlError['code']): void {
  expect(action).toThrow(TemplateNativeParagraphOoxmlError);
  expect(action).toThrow(expect.objectContaining({ code }));
}
function roundtrip(before: string, properties = title) {
  const observation = inspectTemplateNativeParagraphOoxml(before);
  const plan = planTemplateNativeParagraphOoxml(before, properties);
  const changed = applyTemplateNativeParagraphOoxml(plan, before);
  const restored = restoreTemplateNativeParagraphOoxml(changed.receipt, changed.xml);
  expect(changed.packageFingerprint).toBe(plan.afterPackageFingerprint);
  expect(changed.paragraphFingerprint).toBe(plan.afterParagraphFingerprint);
  expect(restored.packageFingerprint).toBe(observation.packageFingerprint);
  expect(restored.paragraphFingerprint).toBe(observation.paragraphFingerprint);
  expect(
    [plan, changed, changed.receipt, restored].map((value) => value.contextFingerprint),
  ).toEqual(Array(4).fill(observation.contextFingerprint));
  return { observation, plan, changed, restored };
}

describe('Flat OPC bridge 的有界离线包变换', () => {
  it('四属性只在明确的一个主文档段落应用，并保留完整包/节/支持部件后逐属性恢复', () => {
    const before = fixture({ body: explicitParagraph + boundary + section, settings, fonts });
    const { observation, changed, restored } = roundtrip(before);
    expect(observation.bodyShape).toBe('paragraph-boundary-and-section-context');
    expect(observation.carrier).toBe('unverified-terminal-boundary');
    expect(observation.target).toEqual({ partName: '/word/document.xml', bodyElementIndex: 0 });
    expect(wordNodes(changed.xml, 'p')).toHaveLength(2);
    expect(wordNodes(changed.xml, 'spacing')[0]!.getAttributeNS(W, 'line')).toBe('660');
    expect(wordNodes(changed.xml, 'spacing')[0]!.getAttributeNS(W, 'lineRule')).toBe('exact');
    expect(wordNodes(changed.xml, 'jc')[0]!.getAttributeNS(W, 'val')).toBe('center');
    expect(wordNodes(changed.xml, 'sz').map((node) => node.getAttributeNS(W, 'val'))).toEqual([
      '44',
      '44',
      '44',
    ]);
    expect(wordNodes(changed.xml, 'szCs').map((node) => node.getAttributeNS(W, 'val'))).toEqual([
      '44',
      '44',
      '44',
    ]);
    expect(
      wordNodes(changed.xml, 'rFonts').every(
        (node) => node.getAttributeNS(W, 'eastAsia') === title.fontEastAsia,
      ),
    ).toBe(true);
    expect(
      wordNodes(changed.xml, 'rFonts').every((node) => !node.hasAttributeNS(W, 'eastAsiaTheme')),
    ).toBe(true);
    expect(wordNodes(changed.xml, 't').map((node) => node.textContent)).toEqual([
      ' 甲 & 乙 ',
      '第二行😀',
      '继承格式',
    ]);
    expect(restored.xml).toContain('w:eastAsiaTheme="minorEastAsia"');
    expect(restored.xml).toContain('w:szCs w:val="22"');
    expect(restored.xml).toContain(section);
    expect(restored.xml).toContain(settings);
    expect(restored.xml).toContain(fonts);
  });

  it.each([
    ['single-paragraph', plain],
    ['single-paragraph', '<w:p/>'],
    ['paragraph-and-section-context', plain + section],
    ['paragraph-and-section-context', '<w:p/>' + section],
    ['paragraph-boundary-and-section-context', plain + boundary + section],
    ['paragraph-boundary-and-section-context', '<w:p/>' + boundary + section],
  ])('普通/末段/空段形态 %s 均仅离线往返 %#', (shape, body) => {
    const { observation, changed, restored } = roundtrip(fixture({ body }));
    expect(observation.bodyShape).toBe(shape);
    expect(wordNodes(changed.xml, 'p')).toHaveLength(wordNodes(restored.xml, 'p').length);
    expect(wordNodes(restored.xml, 'pPr')).toHaveLength(0);
  });

  it.each([
    { fontEastAsia: '黑体' },
    { fontSize: { unit: 'pt', value: 10.5 } },
    { lineSpacing: { mode: 'exact', unit: 'pt', value: 28 } },
    { alignment: 'right' },
  ] satisfies TemplateParagraphProperties[])('只变更请求的属性 %#', (properties) => {
    const { changed, restored } = roundtrip(
      fixture({ body: explicitParagraph + section }),
      properties,
    );
    if (!properties.lineSpacing) expect(changed.xml).toContain('w:line="360" w:lineRule="auto"');
    if (!properties.fontSize) expect(changed.xml).toContain('w:szCs w:val="22"');
    if (!properties.fontEastAsia) expect(changed.xml).toContain('w:eastAsiaTheme="minorEastAsia"');
    if (!properties.alignment) expect(changed.xml).toContain('<w:jc w:val="both"/>');
    expect(restored.xml).toContain(explicitParagraph);
  });

  it('保留精确 XML declaration、Word PI、首尾和正文空白', () => {
    const prolog =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<?mso-application progid="Word.Document"?>\n';
    const before = prolog + fixture({ body: '\n' + plain + '\n' + section + '\n' }) + '\t\r\n';
    const { changed, restored } = roundtrip(before);
    expect(changed.xml.startsWith(prolog)).toBe(true);
    expect(restored.xml.endsWith('\t\r\n')).toBe(true);
    expect(restored.xml).toContain('<w:body>\n' + plain + '\n' + section + '\n</w:body>');
  });
});

describe('命名空间提取与 fresh 包插回', () => {
  it('独立片段包含全部继承命名空间，插回后只去掉本次注入的声明', () => {
    const before = fixture({
      rootAttrs: ' xmlns:unused="urn:root"',
      mainAttrs: ' xmlns:local="urn:main"',
      body: '<w:p xmlns:own="urn:paragraph"><w:r><w:t>正文</w:t></w:r></w:p>' + section,
    });
    const { observation, changed, restored } = roundtrip(before);
    const extracted = parse(observation.paragraphXml).documentElement;
    expect(extracted.getAttribute('xmlns:pkg')).toBe(PKG);
    expect(extracted.getAttribute('xmlns:rel')).toBe(REL);
    expect(extracted.getAttribute('xmlns:unused')).toBe('urn:root');
    expect(extracted.getAttribute('xmlns:local')).toBe('urn:main');
    expect(extracted.getAttribute('xmlns:own')).toBe('urn:paragraph');
    for (const xml of [changed.xml, restored.xml]) {
      const target = wordNodes(xml, 'p')[0]!;
      expect(
        Array.from(target.attributes)
          .filter((attribute) => attribute.namespaceURI === XMLNS)
          .map((attribute) => attribute.name),
      ).toEqual(['xmlns:own']);
      expect(target.lookupNamespaceURI('unused')).toBe('urn:root');
    }
  });

  it('最近的命名空间 shadow 胜出，原本本地声明完整保留', () => {
    const before = fixture({
      rootAttrs: ' xmlns:unused="urn:outer"',
      mainAttrs: ' xmlns:unused="urn:inner"',
      body: '<w:p xmlns:own="urn:local"><w:r><w:t>正文</w:t></w:r></w:p>' + section,
    });
    const { observation, restored } = roundtrip(before);
    expect(parse(observation.paragraphXml).documentElement.getAttribute('xmlns:unused')).toBe(
      'urn:inner',
    );
    expect(restored.xml).toContain('xmlns:unused="urn:outer"');
    expect(restored.xml).toContain('xmlns:unused="urn:inner"');
    expect(wordNodes(restored.xml, 'p')[0]!.getAttribute('xmlns:own')).toBe('urn:local');
  });

  it('继承 default namespace 与 root-local default declaration 往返时都保留原作用域', () => {
    for (const body of [
      plain + section,
      plain.replace('<w:p>', '<w:p xmlns="urn:target-default">') + section,
    ]) {
      const before = fixture({ rootAttrs: ' xmlns="urn:package-default"', body });
      const { observation, restored } = roundtrip(before);
      expect(parse(observation.paragraphXml).documentElement.getAttribute('xmlns')).toBe(
        body.includes('urn:target-default') ? 'urn:target-default' : 'urn:package-default',
      );
      expect(wordNodes(restored.xml, 'p')[0]!.hasAttribute('xmlns')).toBe(
        body.includes('urn:target-default'),
      );
    }
  });

  it('支持正确的元素/属性前缀别名并恢复原 qname', () => {
    const before = fixture({
      rootAttrs: ` xmlns:alias="${W}"`,
      body: explicitParagraph.replace('w:eastAsia="宋体"', 'alias:eastAsia="宋体"') + section,
    })
      .replaceAll('xmlns:w=', 'xmlns:q=')
      .replaceAll('<w:', '<q:')
      .replaceAll('</w:', '</q:')
      .replaceAll(' w:', ' q:');
    const { observation, changed, restored } = roundtrip(before);
    expect(parse(observation.paragraphXml).documentElement.prefix).toBe('q');
    expect(wordNodes(changed.xml, 'rFonts')[1]!.getAttributeNodeNS(W, 'eastAsia')!.name).toBe(
      'alias:eastAsia',
    );
    expect(wordNodes(restored.xml, 'rFonts')[1]!.getAttributeNodeNS(W, 'eastAsia')!.name).toBe(
      'alias:eastAsia',
    );
  });

  it('允许属性顺序/实体/空元素等价，输出沿用 fresh 包顺序而不是预览包重放', () => {
    const before = fixture({ body: explicitParagraph + section, settings });
    const plan = planTemplateNativeParagraphOoxml(before, { alignment: 'center' });
    const fresh = before
      .replace('Id="rDocument" Type=', 'Type=')
      .replace('Target="word/document.xml"/>', 'Target="word/document.xml" Id="rDocument"/>')
      .replace('w:before="120" w:after="60"', 'w:after="60" w:before="120"')
      .replace('&amp;', '&#38;')
      .replace('<w:compat/>', '<w:compat></w:compat>');
    expect(inspectTemplateNativeParagraphOoxml(fresh).packageFingerprint).toBe(
      plan.beforePackageFingerprint,
    );
    const changed = applyTemplateNativeParagraphOoxml(plan, fresh);
    expect(changed.xml).toContain('<rel:Relationship Type=');
    expect(changed.xml).toContain('w:after="60" w:before="120"');
    const freshAfter = changed.xml.replace(
      'w:after="60" w:before="120"',
      'w:before="120" w:after="60"',
    );
    const restored = restoreTemplateNativeParagraphOoxml(changed.receipt, freshAfter);
    expect(restored.xml).toContain('w:before="120" w:after="60"');
    expect(restored.packageFingerprint).toBe(plan.beforePackageFingerprint);
  });
});

const full = () =>
  fixture({
    body: explicitParagraph + boundary + section,
    settings,
    fonts,
    rootAttrs: ' xmlns:unused="urn:one"',
  });
const supportedChanges: Array<[string, (xml: string) => string]> = [
  ['正文', (xml) => xml.replace('继承格式', '后续编辑')],
  ['非目标格式', (xml) => xml.replace('w:color w:val="123456"', 'w:color w:val="654321"')],
  ['run session', (xml) => xml.replace('<w:r w:rsidR="33333333"', '<w:r w:rsidR="33333334"')],
  ['paragraph id', (xml) => xml.replace('w14:paraId="11111111"', 'w14:paraId="11111112"')],
  ['paragraph text id', (xml) => xml.replace('w14:textId="22222222"', 'w14:textId="22222223"')],
  ['root namespace', (xml) => xml.replace('xmlns:unused="urn:one"', 'xmlns:unused="urn:two"')],
  [
    'part namespace',
    (xml) =>
      xml.replace(
        '<pkg:xmlData><w:document>',
        '<pkg:xmlData xmlns:partOnly="urn:part"><w:document>',
      ),
  ],
  ['settings', (xml) => xml.replace('w:percent="100"', 'w:percent="101"')],
  ['settings session', (xml) => xml.replace('w:rsid w:val="87654321"', 'w:rsid w:val="87654322"')],
  ['style name', (xml) => xml.replace('w:name w:val="Normal"', 'w:name w:val="普通"')],
  ['font table', (xml) => xml.replace('w:altName w:val="SimSun"', 'w:altName w:val="Song"')],
  ['boundary id', (xml) => xml.replace('w14:paraId="ABCDEF12"', 'w14:paraId="ABCDEF13"')],
  ['section', (xml) => xml.replace('w:top="1440"', 'w:top="1441"')],
  ['section session', (xml) => xml.replace('w:rsidR="44444444"', 'w:rsidR="44444445"')],
  ['relationship id', (xml) => xml.replace('Id="rStyles"', 'Id="rOther"')],
  [
    'relationship spelling',
    (xml) => xml.replace('Target="styles.xml"', 'Target="/word/styles.xml"'),
  ],
  [
    'package part order',
    (xml) => {
      const first = part(
        '/_rels/.rels',
        types.rootRels,
        `<rel:Relationships>${relation('rDocument', 'officeDocument', 'word/document.xml')}</rel:Relationships>`,
      );
      const style = part('/word/styles.xml', types.styles, `<w:styles>${normalStyle}</w:styles>`);
      return xml.replace(first, '').replace(style, style + first);
    },
  ],
  ['prolog', (xml) => '\n' + xml],
  ['trailing whitespace', (xml) => xml + '\n'],
  ['context whitespace', (xml) => xml.replace('<w:body>', '<w:body>\n')],
];

describe('完整 fresh 包冲突与位置证明', () => {
  it.each(supportedChanges)('apply 对 %s 变化拒绝', (_label, change) => {
    const before = full();
    const plan = planTemplateNativeParagraphOoxml(before, title);
    const fresh = change(before);
    expect(inspectTemplateNativeParagraphOoxml(fresh).packageFingerprint).not.toBe(
      plan.beforePackageFingerprint,
    );
    errorCode(() => applyTemplateNativeParagraphOoxml(plan, fresh), 'CONFLICT');
  });

  it.each(supportedChanges)('restore 对 %s 后续变化整包拒绝', (_label, change) => {
    const before = full();
    const changed = applyTemplateNativeParagraphOoxml(
      planTemplateNativeParagraphOoxml(before, title),
      before,
    );
    const fresh = change(changed.xml);
    expect(inspectTemplateNativeParagraphOoxml(fresh).packageFingerprint).not.toBe(
      changed.packageFingerprint,
    );
    errorCode(() => restoreTemplateNativeParagraphOoxml(changed.receipt, fresh), 'CONFLICT');
  });

  it('相同文字而不同 paraId 的目标不互换，也不以文字查找另一个段落', () => {
    const before = fixture({ body: explicitParagraph + section });
    const anotherPosition = before.replace('w14:paraId="11111111"', 'w14:paraId="11111112"');
    const plan = planTemplateNativeParagraphOoxml(before, title);
    errorCode(() => applyTemplateNativeParagraphOoxml(plan, anotherPosition), 'CONFLICT');
    errorCode(
      () => inspectTemplateNativeParagraphOoxml(fixture({ body: plain + plain + section })),
      'UNSUPPORTED_PACKAGE',
    );
  });
});

describe('不可伪造 handle 与原生写入关闭', () => {
  it('scope、观察、plan、receipt 与输出均被冻结且无原生/写入/恢复权限', () => {
    const { observation, plan, changed, restored } = roundtrip(full());
    for (const value of [
      templateNativeParagraphOoxmlScope,
      observation,
      plan,
      changed,
      restored,
      changed.receipt,
    ]) {
      expect(Object.isFrozen(value)).toBe(true);
      expect(value).toMatchObject({
        status: 'pure-flat-opc-paragraph-bridge-only',
        nativeVerified: false,
        writePermission: false,
        restorePermission: false,
      });
    }
    expect(changed).toMatchObject({ kind: 'template-native-paragraph-proof-package' });
  });

  it.each(['spread', 'structuredClone', 'json', 'forged'] as const)(
    '%s plan/receipt 不继承模块所有权',
    (mode) => {
      const before = fixture();
      const plan = planTemplateNativeParagraphOoxml(before, title);
      const changed = applyTemplateNativeParagraphOoxml(plan, before);
      const copy = <T extends object>(value: T): T =>
        mode === 'spread'
          ? { ...value }
          : mode === 'structuredClone'
            ? structuredClone(value)
            : mode === 'json'
              ? (JSON.parse(JSON.stringify(value)) as T)
              : ({} as T);
      errorCode(() => applyTemplateNativeParagraphOoxml(copy(plan), before), 'INVALID_HANDLE');
      errorCode(() => createTemplateNativeParagraphWriter(copy(plan), before), 'INVALID_HANDLE');
      errorCode(
        () => restoreTemplateNativeParagraphOoxml(copy(changed.receipt), changed.xml),
        'INVALID_HANDLE',
      );
    },
  );

  it('不把空/错误类型当成合法 handle', () => {
    for (const candidate of [undefined, null, 1, 'plan', Object.create(null)]) {
      errorCode(
        () =>
          applyTemplateNativeParagraphOoxml(
            candidate as TemplateNativeParagraphOoxmlPlan,
            fixture(),
          ),
        'INVALID_HANDLE',
      );
      errorCode(
        () =>
          restoreTemplateNativeParagraphOoxml(
            candidate as TemplateNativeParagraphOoxmlReceipt,
            fixture(),
          ),
        'INVALID_HANDLE',
      );
    }
  });

  it('纯 offline handle 可对同值输入重复变换，不声称 native owner、generation 或一次性 undo', () => {
    const before = fixture();
    const plan = planTemplateNativeParagraphOoxml(before, title);
    const first = applyTemplateNativeParagraphOoxml(plan, before);
    const second = applyTemplateNativeParagraphOoxml(plan, before);
    expect(first.packageFingerprint).toBe(second.packageFingerprint);
    expect(restoreTemplateNativeParagraphOoxml(first.receipt, first.xml).packageFingerprint).toBe(
      restoreTemplateNativeParagraphOoxml(first.receipt, second.xml).packageFingerprint,
    );
    expect(
      Object.keys(first.receipt).some((key) =>
        ['owner', 'generation', 'documentIdentity'].includes(key),
      ),
    ).toBe(false);
  });

  it.each([plain, plain + section, plain + boundary + section])(
    '所有可读包形态均不颁发 insertOoxml 载体 %#',
    (body) => {
      const before = fixture({ body });
      const plan = planTemplateNativeParagraphOoxml(before, title);
      errorCode(() => createTemplateNativeParagraphWriter(plan, before), 'CARRIER_UNPROVEN');
      errorCode(
        () => createTemplateNativeParagraphWriter(plan, before.replace('正文', '新文')),
        'CONFLICT',
      );
    },
  );

  it('正常 reader 永不接受两段 writer-only 形态，不合成或删除空段', () => {
    errorCode(
      () => inspectTemplateNativeParagraphOoxml(fixture({ body: plain + boundary })),
      'UNSUPPORTED_PACKAGE',
    );
    const before = fixture({ body: '<w:p/>' + boundary + section });
    const { changed, restored } = roundtrip(before);
    for (const xml of [before, changed.xml, restored.xml]) {
      expect(wordNodes(xml, 'p')).toHaveLength(2);
      expect(wordNodes(xml, 'p')[1]!.getAttributeNS(W14, 'paraId')).toBe('ABCDEF12');
    }
  });
});

const badPackages: Array<[string, () => string]> = [
  ['bare paragraph', () => `<w:p xmlns:w="${W}"/>`],
  ['unknown part', () => fixture().replace('/word/styles.xml', '/word/theme/theme1.xml')],
  [
    'duplicate part',
    () =>
      fixture().replace(
        '</pkg:package>',
        part('/word/styles.xml', types.styles, `<w:styles>${normalStyle}</w:styles>`) +
          '</pkg:package>',
      ),
  ],
  [
    'missing styles',
    () =>
      fixture().replace(
        part('/word/styles.xml', types.styles, `<w:styles>${normalStyle}</w:styles>`),
        '',
      ),
  ],
  ['wrong content type', () => fixture().replace(types.document, types.styles)],
  ['unqualified part name', () => fixture().replace('pkg:name=', 'name=')],
  ['unknown package attr', () => fixture().replace('<pkg:package ', '<pkg:package extra="1" ')],
  ['unknown wrapper attr', () => fixture().replace('<pkg:xmlData>', '<pkg:xmlData extra="1">')],
  ['binary part', () => fixture().replaceAll('pkg:xmlData', 'pkg:binaryData')],
  [
    'multiple roots inside part',
    () => fixture().replace('</w:document>', '</w:document><w:document/>'),
  ],
  ['wrong document namespace', () => fixture().replace(`xmlns:w="${W}"`, 'xmlns:w="urn:wrong"')],
  ['wrong relationship root', () => fixture().replaceAll('rel:Relationships', 'w:Relationships')],
  [
    'wrong main owner',
    () => fixture({ body: '<w:sdt><w:sdtContent>' + plain + '</w:sdtContent></w:sdt>' }),
  ],
  ['second body', () => fixture().replace('</w:document>', '<w:body/></w:document>')],
  ['unknown main attribute', () => fixture({ mainAttrs: ' w:unknown="1"' })],
  ['unknown body attribute', () => fixture().replace('<w:body>', '<w:body w:unknown="1">')],
  ['empty body', () => fixture({ body: '' })],
  ['table target', () => fixture({ body: '<w:tbl/>' + section })],
  ['arbitrary next paragraph', () => fixture({ body: plain + '<w:p/>' + section })],
  ['preceding boundary', () => fixture({ body: boundary + plain + section })],
  ['extra body nodes', () => fixture({ body: plain + boundary + section + '<w:p/>' })],
  [
    'duplicated target identity',
    () => fixture({ body: explicitParagraph.replace('11111111', 'ABCDEF12') + boundary + section }),
  ],
  [
    'duplicated target hex identity with different case',
    () => fixture({ body: explicitParagraph.replace('11111111', 'abcdef12') + boundary + section }),
  ],
  [
    'boundary text',
    () =>
      fixture({ body: plain + boundary.replace('/>', '><w:r><w:t>x</w:t></w:r></w:p>') + section }),
  ],
  [
    'boundary whitespace',
    () => fixture({ body: plain + boundary.replace('/>', '> </w:p>') + section }),
  ],
  [
    'boundary textId',
    () => fixture({ body: plain + boundary.replace('77777777', '77777778') + section }),
  ],
  [
    'boundary rsid mismatch',
    () =>
      fixture({
        body:
          plain +
          boundary.replace('w:rsidRDefault="12345678"', 'w:rsidRDefault="12345679"') +
          section,
      }),
  ],
  [
    'boundary extra attr',
    () =>
      fixture({ body: plain + boundary.replace('<w:p ', '<w:p w:rsidP="11111111" ') + section }),
  ],
  ['foreign paragraph content', () => fixture({ body: '<w:p><rel:Relationship/></w:p>' })],
  [
    'complex paragraph content',
    () => fixture({ body: '<w:p><w:bookmarkStart w:id="1" w:name="x"/></w:p>' }),
  ],
  ['section before target', () => fixture({ body: section + plain })],
  [
    'section nested in target',
    () => fixture({ body: '<w:p><w:pPr>' + section + '</w:pPr></w:p>' }),
  ],
  [
    'section header reference',
    () => fixture({ body: plain + '<w:sectPr><w:headerReference w:type="default"/></w:sectPr>' }),
  ],
  [
    'section duplicate margin',
    () =>
      fixture({
        body:
          plain +
          section.replace(
            '<w:cols',
            '<w:pgMar w:top="1" w:right="1" w:bottom="1" w:left="1" w:header="1" w:footer="1"/><w:cols',
          ),
      }),
  ],
  [
    'section out of order',
    () => fixture({ body: plain + '<w:sectPr><w:cols/><w:pgSz w:w="1" w:h="1"/></w:sectPr>' }),
  ],
  [
    'section multiple columns',
    () => fixture({ body: plain + section.replace('w:num="1"', 'w:num="2"') }),
  ],
  [
    'section negative margin',
    () => fixture({ body: plain + section.replace('w:top="1440"', 'w:top="-1"') }),
  ],
  [
    'section alias integer',
    () => fixture({ body: plain + section.replace('w:top="1440"', 'w:top="01440"') }),
  ],
  [
    'section unknown attribute',
    () => fixture({ body: plain + section.replace('<w:pgMar ', '<w:pgMar w:unknown="1" ') }),
  ],
  [
    'section nonempty leaf',
    () =>
      fixture({
        body:
          plain + section.replace('<w:cols w:space="720" w:num="1"/>', '<w:cols><w:col/></w:cols>'),
      }),
  ],
];

describe('严格包图/正文/节上下文拒绝', () => {
  it.each(badPackages)('%s', (_name, build) => {
    errorCode(() => inspectTemplateNativeParagraphOoxml(build()), 'UNSUPPORTED_PACKAGE');
  });

  it.each([
    [
      'external target',
      relation('rDocument', 'officeDocument', 'https://example.com/document.xml'),
    ],
    ['path alias', relation('rDocument', 'officeDocument', './word/document.xml')],
    ['parent path alias', relation('rDocument', 'officeDocument', '../word/document.xml')],
    ['backslash path', relation('rDocument', 'officeDocument', 'word\\document.xml')],
    ['unknown relation', relation('rDocument', 'image', 'word/document.xml')],
    ['missing main relation', ''],
    [
      'duplicate id',
      relation('rDocument', 'officeDocument', 'word/document.xml') +
        relation('rDocument', 'styles', 'word/styles.xml'),
    ],
    [
      'duplicate type',
      relation('rDocument', 'officeDocument', 'word/document.xml') +
        relation('other', 'officeDocument', 'word/document.xml'),
    ],
    [
      'TargetMode',
      relation('rDocument', 'officeDocument', 'word/document.xml').replace(
        '/>',
        ' TargetMode="Internal"/>',
      ),
    ],
  ])('根关系 %s', (_name, rootRelations) => {
    errorCode(
      () => inspectTemplateNativeParagraphOoxml(fixture({ rootRelations })),
      'UNSUPPORTED_PACKAGE',
    );
  });

  it.each([
    [
      'dangling settings',
      relation('rStyles', 'styles', 'styles.xml') +
        relation('rSettings', 'settings', 'settings.xml'),
    ],
    ['missing styles', ''],
    ['wrong relative base', relation('rStyles', 'styles', 'word/styles.xml')],
    ['unknown', relation('rStyles', 'image', 'styles.xml')],
  ])('文档关系 %s', (_name, documentRelations) => {
    errorCode(
      () => inspectTemplateNativeParagraphOoxml(fixture({ documentRelations })),
      'UNSUPPORTED_PACKAGE',
    );
  });

  it('拒绝未链接的可选支持部件；允许精确 absolute targets 但不混淆其指纹', () => {
    errorCode(
      () =>
        inspectTemplateNativeParagraphOoxml(
          fixture({ settings, documentRelations: relation('rStyles', 'styles', 'styles.xml') }),
        ),
      'UNSUPPORTED_PACKAGE',
    );
    const before = fixture();
    const absolute = before
      .replace('Target="word/document.xml"', 'Target="/word/document.xml"')
      .replace('Target="styles.xml"', 'Target="/word/styles.xml"');
    expect(inspectTemplateNativeParagraphOoxml(absolute).packageFingerprint).not.toBe(
      inspectTemplateNativeParagraphOoxml(before).packageFingerprint,
    );
    roundtrip(absolute);
  });
});

const style = (id: string, children = '', kind = 'paragraph') =>
  `<w:style w:type="${kind}" w:styleId="${id}"><w:name w:val="${id}"/>${children}</w:style>`;

describe('支持部件只接受有界的显式 profile', () => {
  it('接受文档默认、paragraph/character style、有界依赖及直接格式，所有支持部件保持', () => {
    const styles =
      '<w:styles><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:eastAsia="宋体"/></w:rPr></w:rPrDefault>' +
      '<w:pPrDefault><w:pPr><w:spacing w:after="0"/></w:pPr></w:pPrDefault></w:docDefaults>' +
      normalStyle +
      style(
        'Character',
        '<w:link w:val="Body"/><w:uiPriority w:val="10"/><w:qFormat/><w:rPr><w:i/></w:rPr>',
        'character',
      ) +
      style(
        'Body',
        '<w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:link w:val="Character"/><w:semiHidden w:val="0"/><w:unhideWhenUsed/>' +
          '<w:pPr><w:keepNext/></w:pPr><w:rPr><w:b/></w:rPr>',
      ) +
      '</w:styles>';
    const before = fixture({
      styles,
      settings,
      fonts,
      body:
        '<w:p><w:pPr><w:pStyle w:val="Body"/></w:pPr><w:r><w:rPr><w:rStyle w:val="Character"/></w:rPr><w:t>x</w:t></w:r></w:p>' +
        section,
    });
    const { changed, restored } = roundtrip(before);
    expect(changed.xml).toContain(styles);
    expect(restored.xml).toContain(styles);
  });

  it.each([
    ['wrong root', '<w:unknown/>'],
    ['unknown child', '<w:styles><w:latentStyles/></w:styles>'],
    ['duplicate id', '<w:styles>' + normalStyle + normalStyle + '</w:styles>'],
    [
      'duplicate default',
      '<w:styles>' +
        normalStyle +
        style('Other').replace('w:styleId=', 'w:default="1" w:styleId=') +
        '</w:styles>',
    ],
    ['missing name', '<w:styles><w:style w:type="paragraph" w:styleId="Normal"/></w:styles>'],
    ['unsupported type', '<w:styles>' + style('Normal', '', 'table') + '</w:styles>'],
    ['dangling basedOn', '<w:styles>' + style('A', '<w:basedOn w:val="Missing"/>') + '</w:styles>'],
    [
      'indirect dangling basedOn',
      '<w:styles>' +
        style('A', '<w:basedOn w:val="B"/>') +
        style('B', '<w:basedOn w:val="Missing"/>') +
        '</w:styles>',
    ],
    [
      'cycle',
      '<w:styles>' +
        style('A', '<w:basedOn w:val="B"/>') +
        style('B', '<w:basedOn w:val="A"/>') +
        '</w:styles>',
    ],
    [
      'wrong basedOn type',
      '<w:styles>' +
        style('A', '<w:basedOn w:val="B"/>') +
        style('B', '', 'character') +
        '</w:styles>',
    ],
    [
      'next from character',
      '<w:styles>' +
        normalStyle +
        style('A', '<w:next w:val="Normal"/>', 'character') +
        '</w:styles>',
    ],
    [
      'next to character',
      '<w:styles>' +
        style('A', '<w:next w:val="B"/>') +
        style('B', '', 'character') +
        '</w:styles>',
    ],
    ['dangling next', '<w:styles>' + style('A', '<w:next w:val="Missing"/>') + '</w:styles>'],
    ['link to self', '<w:styles>' + style('A', '<w:link w:val="A"/>') + '</w:styles>'],
    [
      'same-type link',
      '<w:styles>' +
        style('A', '<w:link w:val="B"/>') +
        style('B', '<w:link w:val="A"/>') +
        '</w:styles>',
    ],
    [
      'one-way link',
      '<w:styles>' +
        style('A', '<w:link w:val="B"/>') +
        style('B', '', 'character') +
        '</w:styles>',
    ],
    ['dangling link', '<w:styles>' + style('A', '<w:link w:val="Missing"/>') + '</w:styles>'],
    [
      'mismatched reciprocal link',
      '<w:styles>' +
        style('A', '<w:link w:val="B"/>') +
        style('B', '<w:link w:val="C"/>', 'character') +
        style('C') +
        '</w:styles>',
    ],
    [
      'character pPr',
      '<w:styles>' + style('A', '<w:pPr><w:keepNext/></w:pPr>', 'character') + '</w:styles>',
    ],
    ['duplicate property', '<w:styles>' + style('A', '<w:name w:val="Again"/>') + '</w:styles>'],
    ['unknown property', '<w:styles>' + style('A', '<w:unknown/>') + '</w:styles>'],
    [
      'unknown formatting',
      '<w:styles>' + style('A', '<w:rPr><w:unknown/></w:rPr>') + '</w:styles>',
    ],
    [
      'wrong defaults order',
      '<w:styles><w:docDefaults><w:pPrDefault><w:pPr/></w:pPrDefault><w:rPrDefault><w:rPr/></w:rPrDefault></w:docDefaults></w:styles>',
    ],
    [
      'empty default container',
      '<w:styles><w:docDefaults><w:rPrDefault/></w:docDefaults></w:styles>',
    ],
  ])('styles 拒绝 %s', (_name, styles) => {
    errorCode(
      () => inspectTemplateNativeParagraphOoxml(fixture({ styles })),
      'UNSUPPORTED_PACKAGE',
    );
  });

  it('next 是后续段落选择，允许自指及合法 paragraph next 循环；character basedOn 同类型无环', () => {
    const styles =
      '<w:styles>' +
      style('A', '<w:next w:val="B"/>') +
      style('B', '<w:next w:val="A"/>') +
      style('Self', '<w:next w:val="Self"/>') +
      style('C', '', 'character') +
      style('D', '<w:basedOn w:val="C"/>', 'character') +
      '</w:styles>';
    roundtrip(fixture({ styles }));
  });

  it.each([
    '<w:p><w:pPr><w:pStyle w:val="Missing"/></w:pPr></w:p>',
    '<w:p><w:r><w:rPr><w:rStyle w:val="Normal"/></w:rPr><w:t>x</w:t></w:r></w:p>',
  ])('目标引用必须解析到正确的 style 类型 %#', (body) => {
    errorCode(() => inspectTemplateNativeParagraphOoxml(fixture({ body })), 'UNSUPPORTED_PACKAGE');
  });

  it.each([
    '<w:settings><w:trackRevisions/></w:settings>',
    '<w:settings><w:documentProtection/></w:settings>',
    '<w:settings><w:unknown/></w:settings>',
    '<w:settings><w:zoom w:percent="100"/><w:zoom w:percent="100"/></w:settings>',
    '<w:settings><w:zoom w:percent="100.5"/></w:settings>',
    '<w:settings><w:compat><w:compatSetting/></w:compat></w:settings>',
    '<w:settings><w:rsids><w:rsid w:val="11111111"/><w:rsid w:val="11111111"/></w:rsids></w:settings>',
    '<w:settings><w:rsids><w:rsid w:val="11111111"/><w:rsidRoot w:val="22222222"/></w:rsids></w:settings>',
  ])('settings 的未知/修订/保护/非规范表示拒绝 %#', (settings) => {
    errorCode(
      () => inspectTemplateNativeParagraphOoxml(fixture({ settings })),
      'UNSUPPORTED_PACKAGE',
    );
  });

  it.each([
    '<w:fonts><w:font w:name="宋体"/><w:font w:name="宋体"/></w:fonts>',
    '<w:fonts><w:font w:name="宋体"><w:embedRegular/></w:font></w:fonts>',
    '<w:fonts><w:font w:name="宋体"><w:unknown/></w:font></w:fonts>',
    '<w:fonts><w:font w:name="宋体"><w:charset w:val="000"/></w:font></w:fonts>',
    '<w:fonts><w:font w:name="宋体"><w:family w:val="auto"/><w:family w:val="auto"/></w:font></w:fonts>',
  ])('fontTable 的嵌入/重复/未知属性拒绝 %#', (fonts) => {
    errorCode(() => inspectTemplateNativeParagraphOoxml(fixture({ fonts })), 'UNSUPPORTED_PACKAGE');
  });

  it('mc:Ignorable 只接受明确已绑定且不重复的前缀，并完整保留', () => {
    const before = fixture({ mainAttrs: ` xmlns:mc="${MC}" mc:Ignorable="w14"` });
    expect(roundtrip(before).restored.xml).toContain('mc:Ignorable="w14"');
    for (const value of ['missing', 'w14 w14', ' w14', 'w14 ', 'a:b']) {
      errorCode(
        () =>
          inspectTemplateNativeParagraphOoxml(
            fixture({ mainAttrs: ` xmlns:mc="${MC}" mc:Ignorable="${value}"` }),
          ),
        'UNSUPPORTED_PACKAGE',
      );
    }
  });
});

describe('XML 语法和资源上限', () => {
  it.each([
    ['DOCTYPE', (xml: string) => '<!DOCTYPE pkg:package>' + xml],
    ['entity declaration', (xml: string) => '<!DOCTYPE pkg:package [<!ENTITY x "x">]>' + xml],
    ['comment', (xml: string) => xml.replace('<w:body>', '<w:body><!--note-->')],
    ['CDATA', (xml: string) => xml.replace('正文', '<![CDATA[正文]]>')],
    ['unknown PI', (xml: string) => '<?unknown x="y"?>' + xml],
    [
      'Word PI in body',
      (xml: string) =>
        xml.replace('<w:body>', '<w:body><?mso-application progid="Word.Document"?>'),
    ],
    ['XML 1.1', (xml: string) => '<?xml version="1.1"?>' + xml],
    ['whitespace before XML declaration', (xml: string) => '\n<?xml version="1.0"?>' + xml],
    ['two XML declarations', (xml: string) => '<?xml version="1.0"?><?xml version="1.0"?>' + xml],
    [
      'PI before XML declaration',
      (xml: string) => '<?mso-application progid="Word.Document"?><?xml version="1.0"?>' + xml,
    ],
    [
      'two Word PIs',
      (xml: string) =>
        '<?mso-application progid="Word.Document"?><?mso-application progid="Word.Document"?>' +
        xml,
    ],
    [
      'extra Word PI field',
      (xml: string) => '<?mso-application progid="Word.Document" other="x"?>' + xml,
    ],
    ['unknown encoding', (xml: string) => '<?xml version="1.0" encoding="GBK"?>' + xml],
    ['unknown Word progid', (xml: string) => '<?mso-application progid="Other"?>' + xml],
    ['malformed close', (xml: string) => xml.replace('</w:body>', '</w:document>')],
    [
      'duplicate expanded attribute',
      (xml: string) =>
        xml.replace('<w:p>', `<w:p xmlns:alias="${W}" w:rsidR="11111111" alias:rsidR="22222222">`),
    ],
    ['unbound prefix', (xml: string) => xml.replace('<w:p>', '<x:p>').replace('</w:p>', '</x:p>')],
    ['invalid xml binding', (xml: string) => xml.replace('<w:p>', '<w:p xmlns:xml="urn:wrong">')],
    ['nonempty prefix undeclaration', (xml: string) => xml.replace('<w:p>', '<w:p xmlns:x="">')],
    ['control literal', (xml: string) => xml.replace('正文', '正\u0000文')],
    ['control reference', (xml: string) => xml.replace('正文', '正&#0;文')],
    ['unpaired surrogate', (xml: string) => xml.replace('正文', '正\ud800文')],
    ['noncharacter', (xml: string) => xml.replace('正文', '正\ufffe文')],
    ['unknown entity', (xml: string) => xml.replace('正文', '&missing;')],
    ['multiple document roots', (xml: string) => xml + xml],
  ])('拒绝 %s', (_name, change) => {
    errorCode(() => inspectTemplateNativeParagraphOoxml(change(fixture())), 'UNSUPPORTED_PACKAGE');
  });

  it('超过 XML 长度、节点数、深度、属性数及祖先命名空间预算时拒绝', () => {
    const tooLong = fixture({
      body:
        '<w:p><w:r><w:t>' +
        'x'.repeat(templateNativeParagraphOoxmlLimits.maximumXmlLength) +
        '</w:t></w:r></w:p>',
    });
    errorCode(() => inspectTemplateNativeParagraphOoxml(tooLong), 'UNSUPPORTED_PACKAGE');
    const tooManyNodes = fixture({
      body: '<w:p>' + '<w:r><w:t>x</w:t></w:r>'.repeat(9_000) + '</w:p>',
    });
    errorCode(() => inspectTemplateNativeParagraphOoxml(tooManyNodes), 'UNSUPPORTED_PACKAGE');
    const tooDeep = fixture({
      body: '<w:p>' + '<w:r>'.repeat(40) + '</w:r>'.repeat(40) + '</w:p>',
    });
    errorCode(() => inspectTemplateNativeParagraphOoxml(tooDeep), 'UNSUPPORTED_PACKAGE');
    const attributes = Array.from(
      { length: 65 },
      (_value, index) => ` xmlns:a${index}="urn:${index}"`,
    ).join('');
    errorCode(
      () => inspectTemplateNativeParagraphOoxml(fixture({ rootAttrs: attributes })),
      'UNSUPPORTED_PACKAGE',
    );
    const inherited = Array.from(
      { length: 40 },
      (_value, index) => ` xmlns:a${index}="urn:${index}"`,
    ).join('');
    const local = Array.from(
      { length: 30 },
      (_value, index) => ` xmlns:b${index}="urn:${index}"`,
    ).join('');
    errorCode(
      () =>
        inspectTemplateNativeParagraphOoxml(fixture({ rootAttrs: inherited, mainAttrs: local })),
      'UNSUPPORTED_PACKAGE',
    );
  });

  it('超过 parts/styles/fonts/session 预算时拒绝', () => {
    errorCode(
      () =>
        inspectTemplateNativeParagraphOoxml(
          full().replace(
            '</pkg:package>',
            part('/word/settings.xml', types.settings, '<w:settings/>') + '</pkg:package>',
          ),
        ),
      'UNSUPPORTED_PACKAGE',
    );
    const styles =
      '<w:styles>' +
      Array.from({ length: 129 }, (_value, index) => style(`S${index}`)).join('') +
      '</w:styles>';
    errorCode(
      () => inspectTemplateNativeParagraphOoxml(fixture({ styles })),
      'UNSUPPORTED_PACKAGE',
    );
    const fonts =
      '<w:fonts>' +
      Array.from({ length: 129 }, (_value, index) => `<w:font w:name="Font${index}"/>`).join('') +
      '</w:fonts>';
    errorCode(() => inspectTemplateNativeParagraphOoxml(fixture({ fonts })), 'UNSUPPORTED_PACKAGE');
    const settings =
      '<w:settings><w:rsids>' +
      Array.from(
        { length: 129 },
        (_value, index) => `<w:rsid w:val="${index.toString(16).padStart(8, '0')}"/>`,
      ).join('') +
      '</w:rsids></w:settings>';
    errorCode(
      () => inspectTemplateNativeParagraphOoxml(fixture({ settings })),
      'UNSUPPORTED_PACKAGE',
    );
  });

  it.each(['DOMParser', 'XMLSerializer'])('缺少真实 %s 时拒绝', (name) => {
    vi.stubGlobal(name, undefined);
    errorCode(() => inspectTemplateNativeParagraphOoxml(fixture()), 'UNSUPPORTED_PACKAGE');
  });
});
