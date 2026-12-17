import { readFileSync } from 'node:fs';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import {
  fingerprintHeadingContext,
  headingOoxmlRejectionReason,
  inspectHeadingOoxml,
  replaceHeadingStyle,
  replaceHeadingStyleForWrite,
} from './heading-ooxml';
import { HelperError } from '../../core/errors';
import {
  boundary,
  defaultStyles,
  headingPackage,
  installXmlDom,
  OFFICE_REL,
  paragraphXml,
  parseXml,
  part,
  section,
  W,
  incidentalWordParts,
  PKG,
  REL,
  serializeXml,
} from './heading-ooxml.test-support';

beforeEach(installXmlDom);
afterEach(() => {
  vi.unstubAllGlobals();
  vi.unstubAllEnvs();
});

const properties =
  '<w:pageBreakBefore/><w:keepNext/><w:spacing w:before="180" w:after="60" w:line="360" w:lineRule="auto"/><w:ind w:firstLine="420"/><w:tabs><w:tab w:val="decimal" w:pos="1800"/></w:tabs>';
const mixedRuns =
  '<w:r><w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="宋体"/><w:b/><w:sz w:val="30"/></w:rPr><w:t xml:space="preserve"> A &amp; &lt;B&gt; </w:t></w:r><w:r><w:rPr><w:i/><w:color w:val="123456"/></w:rPr><w:tab/><w:t>尾</w:t><w:br/><w:t>行</w:t><w:cr/></w:r>';
const heading = { styleId: '标题一ID', hadParagraphProperties: true };
const wordApplicationPi = '<?mso-application progid="Word.Document"?>';
const sessionSettings = part(
  '/word/settings.xml',
  '<w:settings><w:rsids><w:rsidRoot w:val="00000001"/><w:rsid w:val="12345678"/><w:rsid w:val="ABCDEF01"/></w:rsids><w:zoom w:percent="100"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat><w:proofState w:spelling="clean"/></w:settings>',
);
const preservationFingerprints = [
  { name: '可写段落', fingerprint: (xml: string) => inspectHeadingOoxml(xml).fingerprint },
  { name: '只读上下文', fingerprint: fingerprintHeadingContext },
];

function inspectFailure(...args: Parameters<typeof inspectHeadingOoxml>): unknown {
  try {
    inspectHeadingOoxml(...args);
  } catch (error) {
    return error;
  }
  throw new Error('Expected inspection to reject.');
}

describe('Office 标题 OOXML 的 DEV 拒绝阶段', () => {
  const withBoundary = (value: string) =>
    headingPackage(paragraphXml(), { suffix: value + section });
  const withoutPart = (name: string) => {
    const document = parseXml(headingPackage(paragraphXml()));
    const root = document.documentElement;
    const match = Array.from(root.childNodes).find(
      (child) =>
        child.nodeType === 1 &&
        (child as Element).getAttributeNS(
          'http://schemas.microsoft.com/office/2006/xmlPackage',
          'name',
        ) === name,
    );
    root.removeChild(match!);
    return serializeXml(document);
  };

  it.each([
    ['package-root', headingPackage(paragraphXml()).replaceAll('pkg:package', 'pkg:PRIVATE')],
    [
      'package-element',
      headingPackage(paragraphXml()).replace('</pkg:package>', '<w:PRIVATE/></pkg:package>'),
    ],
    [
      'package-element',
      headingPackage(paragraphXml()).replace('</pkg:package>', 'PRIVATE</pkg:package>'),
    ],
    [
      'package-name-missing',
      headingPackage(paragraphXml()).replace('pkg:name="/_rels/.rels"', 'pkg:name=""'),
    ],
    ['package-name-missing', headingPackage(paragraphXml()).replace('pkg:name="/_rels/.rels"', '')],
    [
      'package-name-duplicate',
      headingPackage(paragraphXml(), { extraParts: part('/word/styles.xml', '<w:styles/>') }),
    ],
    [
      'package-name-webextension-numbered',
      headingPackage(paragraphXml(), incidentalWordParts).replaceAll(
        '/word/webextensions/webextension.xml',
        '/word/webextensions/webextension0.xml',
      ),
    ],
    [
      'package-name-webextension-numbered',
      headingPackage(paragraphXml(), {
        extraParts: part('/word/webextensions/webextension00023.xml', '<PRIVATE/>'),
      }),
    ],
    [
      'package-name-theme-numbered',
      headingPackage(paragraphXml(), { extraParts: part('/word/theme/theme2.xml', '<PRIVATE/>') }),
    ],
    [
      'package-name-other',
      headingPackage(paragraphXml(), {
        extraParts: part('/word/webextensions/webextensionPRIVATE.xml', '<PRIVATE/>'),
      }),
    ],
    [
      'package-name-other',
      headingPackage(paragraphXml(), {
        extraParts: part('/word/webextensions/webextension1.xml?token=SECRET', '<PRIVATE/>'),
      }),
    ],
    [
      'package-content-type',
      headingPackage(paragraphXml()).replace(
        'pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"',
        'pkg:contentType="application/PRIVATE"',
      ),
    ],
    [
      'package-data-shape',
      headingPackage(paragraphXml())
        .replace('<pkg:xmlData>', '<pkg:PRIVATE>')
        .replace('</pkg:xmlData>', '</pkg:PRIVATE>'),
    ],
    [
      'package-data-shape',
      headingPackage(paragraphXml()).replace(
        '</pkg:part>',
        '<pkg:xmlData><w:PRIVATE/></pkg:xmlData></pkg:part>',
      ),
    ],
    [
      'package-data-shape',
      headingPackage(paragraphXml()).replace('</pkg:xmlData>', '<w:PRIVATE/></pkg:xmlData>'),
    ],
    [
      'package-data-shape',
      headingPackage(paragraphXml()).replace('</pkg:xmlData>', 'PRIVATE</pkg:xmlData>'),
    ],
    ['package-required-document', withoutPart('/word/document.xml')],
    ['package-required-styles', withoutPart('/word/styles.xml')],
    ['package-required-root-relationships', withoutPart('/_rels/.rels')],
    ['package-required-document-relationships', withoutPart('/word/_rels/document.xml.rels')],
    ['package-document-root', headingPackage(paragraphXml()).replaceAll('w:document', 'w:PRIVATE')],
    ['package-styles-root', headingPackage(paragraphXml()).replaceAll('w:styles', 'w:PRIVATE')],
  ])('package-parts 细分为固定 %s，保持原拒绝且不输出输入名称或值', (reason, xml) => {
    vi.stubEnv('DEV', true);
    const development = inspectFailure(xml);
    expect(development).toBeInstanceOf(HelperError);
    expect(headingOoxmlRejectionReason(development)).toBe(reason);
    expect(JSON.stringify({ reason: headingOoxmlRejectionReason(development) })).not.toMatch(
      /PRIVATE|SECRET|token|\.xml|\//u,
    );
    vi.stubEnv('DEV', false);
    const production = inspectFailure(xml);
    expect(production).toMatchObject({
      code: 'UNAVAILABLE',
      message: (development as Error).message,
    });
    expect(headingOoxmlRejectionReason(production)).toBe('unexpected');
    vi.stubEnv('DEV', true);
    expect(headingOoxmlRejectionReason(production)).toBe('unexpected');
  });

  it('部件细分不改变合法包的状态或writer边界，仍拒绝非标准编号名', () => {
    const xml = headingPackage(paragraphXml(), {
      ...incidentalWordParts,
      suffix: boundary + section,
    });
    vi.stubEnv('DEV', false);
    const production = inspectHeadingOoxml(xml);
    const productionWrite = replaceHeadingStyleForWrite(xml, heading);
    vi.stubEnv('DEV', true);
    expect(inspectHeadingOoxml(xml)).toEqual(production);
    expect(replaceHeadingStyleForWrite(xml, heading)).toBe(productionWrite);
    expect(() =>
      replaceHeadingStyleForWrite(
        xml.replaceAll(
          '/word/webextensions/webextension.xml',
          '/word/webextensions/webextension0.xml',
        ),
        heading,
      ),
    ).toThrowError(expect.objectContaining({ code: 'UNAVAILABLE' }));
  });

  it.each([
    ['xml-document', '<!DOCTYPE PRIVATE>'],
    [
      'package-name-other',
      headingPackage(paragraphXml(), { extraParts: part('/PRIVATE.xml', '<PRIVATE/>') }),
    ],
    [
      'relationships',
      headingPackage(paragraphXml()).replace('Target="styles.xml"', 'Target="PRIVATE.xml"'),
    ],
    [
      'note-separators',
      headingPackage(paragraphXml(), incidentalWordParts).replace('w:id="-1"', 'w:id="1"'),
    ],
    [
      'webextension-bindings-content',
      headingPackage(paragraphXml(), incidentalWordParts).replace(
        '<we:bindings/>',
        '<we:bindings><we:PRIVATE/></we:bindings>',
      ),
    ],
    [
      'support-roots',
      headingPackage(paragraphXml(), { extraParts: part('/word/settings.xml', '<w:PRIVATE/>') }),
    ],
    [
      'document-settings',
      headingPackage(paragraphXml(), {
        extraParts: part('/word/settings.xml', '<w:settings><w:trackRevisions/></w:settings>'),
      }),
    ],
    [
      'body-structure',
      headingPackage(paragraphXml()).replace('<w:document>', '<w:document><w:PRIVATE/>'),
    ],
    ['body-first-paragraph', headingPackage('<w:tbl/>')],
    ['body-child-count', headingPackage(paragraphXml(), { suffix: boundary })],
    ['body-boundary-element', withBoundary(boundary.replace('<w:p ', '<w:r '))],
    ['body-boundary-content', withBoundary(boundary.replace('/>', '><w:r/></w:p>'))],
    [
      'body-boundary-attribute-count',
      withBoundary(boundary.replace('/>', ' w:rsidP="12345678"/>')),
    ],
    ['body-boundary-attribute-value', withBoundary(boundary.replace('0B2BFB33', 'PRIVATE'))],
    ['body-boundary-attribute-names', withBoundary(boundary.replace('w:rsidRDefault', 'w:rsidP'))],
    ['body-boundary-text-id', withBoundary(boundary.replace('77777777', '88888888'))],
    [
      'body-boundary-session-ids',
      withBoundary(boundary.replace('w:rsidRDefault="00C55FD4"', 'w:rsidRDefault="12345678"')),
    ],
    [
      'body-terminal-section',
      headingPackage(paragraphXml(), { suffix: boundary + '<w:PRIVATE/>' }),
    ],
    ['paragraph-structure', headingPackage('<w:p><w:PRIVATE/></w:p>')],
    [
      'style-definitions',
      headingPackage(paragraphXml(), {
        styles: defaultStyles.replace('w:default="1"', 'w:default="0"'),
      }),
    ],
    [
      'style-closure',
      headingPackage(paragraphXml(), {
        styles: defaultStyles.replace(
          '<w:basedOn w:val="正文ID"/>',
          '<w:basedOn w:val="PRIVATE"/>',
        ),
      }),
    ],
  ])('现有 guard 的 %s 拒绝保留原错误且只关联固定原因', (reason, xml) => {
    vi.stubEnv('DEV', true);
    const error = inspectFailure(xml);
    expect(error).toBeInstanceOf(HelperError);
    expect(error).toMatchObject({
      code: 'UNAVAILABLE',
      message:
        '标题段落包含尚不能可靠保留的 XML、字段、书签、批注、修订、节或关系；本组没有开始写入。',
    });
    expect(headingOoxmlRejectionReason(error)).toBe(reason);
    expect(Reflect.ownKeys(error as object).sort()).toEqual(
      Reflect.ownKeys(new HelperError('UNAVAILABLE', '')).sort(),
    );
  });

  it('期望文字和期望样式使用各自的固定拒绝原因', () => {
    vi.stubEnv('DEV', true);
    const xml = headingPackage(paragraphXml());
    expect(headingOoxmlRejectionReason(inspectFailure(xml, 'PRIVATE'))).toBe('expected-text');
    expect(headingOoxmlRejectionReason(inspectFailure(xml, undefined, 'Heading1'))).toBe(
      'expected-style',
    );
  });

  it('DEV 关联原异常实例，未知异常只归为 unexpected', () => {
    vi.stubEnv('DEV', true);
    const original = new HelperError('UNAVAILABLE', 'PRIVATE token=SECRET');
    vi.stubGlobal(
      'DOMParser',
      class {
        parseFromString(xml: string) {
          const document = parseXml(xml);
          document.documentElement
            .getElementsByTagNameNS('http://schemas.microsoft.com/office/2006/xmlPackage', 'part')
            .item(0)!.getAttributeNS = () => {
            throw original;
          };
          return document;
        }
      },
    );
    expect(inspectFailure(headingPackage(paragraphXml()))).toBe(original);
    expect(headingOoxmlRejectionReason(original)).toBe('package-element');
    expect(headingOoxmlRejectionReason(new Error('PRIVATE token=SECRET'))).toBe('unexpected');
  });

  it('非 DEV 不记录拒绝阶段，也不改变错误的属性或提示', () => {
    vi.stubEnv('DEV', false);
    const error = inspectFailure(withBoundary(boundary.replace('77777777', '88888888')));
    expect(error).toMatchObject({ code: 'UNAVAILABLE' });
    expect(headingOoxmlRejectionReason(error)).toBe('unexpected');
    vi.stubEnv('DEV', true);
    expect(headingOoxmlRejectionReason(error)).toBe('unexpected');
    expect(Reflect.ownKeys(error as object).sort()).toEqual(
      Reflect.ownKeys(new HelperError('UNAVAILABLE', '')).sort(),
    );
  });
});

describe('Office webextension 的固定结构诊断', () => {
  const baseline = () =>
    headingPackage(paragraphXml(), {
      ...incidentalWordParts,
      suffix: boundary + section,
    });
  const withoutPanes = () => {
    const document = parseXml(baseline());
    const packageNs = 'http://schemas.microsoft.com/office/2006/xmlPackage';
    const panes = Array.from(document.getElementsByTagNameNS(packageNs, 'part')).find(
      (node) => node.getAttributeNS(packageNs, 'name') === '/word/webextensions/taskpanes.xml',
    )!;
    panes.parentNode!.removeChild(panes);
    const relationship = Array.from(
      document.getElementsByTagNameNS(
        'http://schemas.openxmlformats.org/package/2006/relationships',
        'Relationship',
      ),
    ).find((node) => node.getAttribute('Id') === 'panes')!;
    relationship.parentNode!.removeChild(relationship);
    return serializeXml(document);
  };

  it.each([
    ['webextension-parts', withoutPanes()],
    ['webextension-taskpanes-root', baseline().replaceAll('wetp:taskpanes', 'wetp:PRIVATE')],
    [
      'webextension-taskpanes-attributes',
      baseline().replace('<wetp:taskpanes ', '<wetp:taskpanes PRIVATE="SECRET" '),
    ],
    [
      'webextension-taskpane-count',
      baseline().replace('</wetp:taskpanes>', '<wetp:taskpane/></wetp:taskpanes>'),
    ],
    [
      'webextension-taskpane-attributes',
      baseline().replace('<wetp:taskpane ', '<wetp:taskpane PRIVATE="SECRET" '),
    ],
    ['webextension-reference-shape', baseline().replace('wetp:webextensionref', 'wetp:PRIVATE')],
    [
      'webextension-reference-shape',
      baseline().replace('</wetp:taskpane>', '<w:PRIVATE/></wetp:taskpane>'),
    ],
    [
      'webextension-reference-shape',
      baseline().replace(
        'r:id="extension"/>',
        'r:id="extension"><w:PRIVATE/></wetp:webextensionref>',
      ),
    ],
    ['webextension-reference-id', baseline().replace('r:id="extension"', 'r:PRIVATE="SECRET"')],
    [
      'webextension-reference-attributes',
      baseline().replace('r:id="extension"', 'r:id="extension" PRIVATE="SECRET"'),
    ],
    ['webextension-relationship', baseline().replace('r:id="extension"', 'r:id="PRIVATE"')],
    ['webextension-root', baseline().replaceAll('we:webextension', 'we:PRIVATE')],
    [
      'webextension-attributes',
      baseline().replace('<we:webextension ', '<we:webextension PRIVATE="SECRET" '),
    ],
    [
      'webextension-attributes',
      baseline().replace('id="{9d85c88a-ea82-4427-96a7-38b6cf2b3ca9}"', ''),
    ],
    [
      'webextension-child-count',
      baseline().replace('</we:webextension>', '<we:PRIVATE/></we:webextension>'),
    ],
    [
      'webextension-child-count',
      baseline().replace('</we:webextension>', 'PRIVATE SECRET</we:webextension>'),
    ],
    ['webextension-source-count', baseline().replace(/<we:reference [^>]*\/>/u, '')],
    ['webextension-source-count', baseline().replace('<we:reference ', '<we:PRIVATE ')],
    [
      'webextension-source-count',
      baseline().replace('<we:bindings/>', '<we:reference id="PRIVATE"/>'),
    ],
    [
      'webextension-source-attributes',
      baseline().replace('<we:reference ', '<we:reference PRIVATE="SECRET" '),
    ],
    ['webextension-source-attributes', baseline().replace('version="1.0.0.0"', '')],
    [
      'webextension-source-content',
      baseline().replace(
        'storeType="Registry"/>',
        'storeType="Registry"><w:PRIVATE/></we:reference>',
      ),
    ],
    [
      'webextension-alternate-references-count',
      baseline().replace('<we:alternateReferences/>', ''),
    ],
    [
      'webextension-alternate-references-count',
      baseline().replace(
        '<we:alternateReferences/>',
        '<we:alternateReferences/><we:alternateReferences/>',
      ),
    ],
    [
      'webextension-alternate-references-attributes',
      baseline().replace('<we:alternateReferences/>', '<we:alternateReferences PRIVATE="SECRET"/>'),
    ],
    [
      'webextension-alternate-references-content',
      baseline().replace(
        '<we:alternateReferences/>',
        '<we:alternateReferences><w:PRIVATE/></we:alternateReferences>',
      ),
    ],
    ['webextension-bindings-count', baseline().replace('<we:bindings/>', '')],
    [
      'webextension-bindings-count',
      baseline().replace('<we:bindings/>', '<we:bindings/><we:bindings/>'),
    ],
    [
      'webextension-bindings-attributes',
      baseline().replace('<we:bindings/>', '<we:bindings PRIVATE="SECRET"/>'),
    ],
    [
      'webextension-bindings-content',
      baseline().replace('<we:bindings/>', '<we:bindings><we:PRIVATE/></we:bindings>'),
    ],
    [
      'webextension-properties-count',
      baseline().replace(/<we:properties>[^<]*(?:<we:property [^>]*\/>)*<\/we:properties>/u, ''),
    ],
    [
      'webextension-properties-count',
      baseline().replace('</we:webextension>', '<we:properties/></we:webextension>'),
    ],
    [
      'webextension-properties-attributes',
      baseline().replace('<we:properties>', '<we:properties PRIVATE="SECRET">'),
    ],
    ['webextension-property-shape', baseline().replace('<we:property ', '<we:PRIVATE ')],
    [
      'webextension-property-shape',
      baseline().replace('value="retained"/>', 'value="retained"><w:PRIVATE/></we:property>'),
    ],
    [
      'webextension-property-shape',
      baseline().replace('</we:properties>', 'PRIVATE SECRET</we:properties>'),
    ],
    [
      'webextension-property-attributes',
      baseline().replace('<we:property ', '<we:property PRIVATE="SECRET" '),
    ],
    ['webextension-property-attributes', baseline().replace('name="state"', '')],
  ])('webextension细分为固定 %s，保留原拒绝和生产错误且不记录输入', (reason, xml) => {
    vi.stubEnv('DEV', true);
    const development = inspectFailure(xml);
    expect(development).toBeInstanceOf(HelperError);
    expect(development).toMatchObject({ code: 'UNAVAILABLE' });
    expect(headingOoxmlRejectionReason(development)).toBe(reason);
    expect(JSON.stringify({ reason: headingOoxmlRejectionReason(development) })).not.toMatch(
      /PRIVATE|SECRET|token|\.xml|\//u,
    );
    expect(Reflect.ownKeys(development as object).sort()).toEqual(
      Reflect.ownKeys(new HelperError('UNAVAILABLE', '')).sort(),
    );
    expect(() => replaceHeadingStyleForWrite(xml, heading)).toThrowError(
      expect.objectContaining({ code: 'UNAVAILABLE' }),
    );
    vi.stubEnv('DEV', false);
    const production = inspectFailure(xml);
    expect(production).toMatchObject({
      code: 'UNAVAILABLE',
      message: (development as Error).message,
    });
    expect(headingOoxmlRejectionReason(production)).toBe('unexpected');
    vi.stubEnv('DEV', true);
    expect(headingOoxmlRejectionReason(production)).toBe('unexpected');
  });

  it('完整合法附件图在DEV与生产具有相同状态、指纹及writer结果', () => {
    const xml = baseline().replaceAll(
      '/word/webextensions/webextension.xml',
      '/word/webextensions/webextension17.xml',
    );
    vi.stubEnv('DEV', false);
    const state = inspectHeadingOoxml(xml);
    const context = fingerprintHeadingContext(xml);
    const written = replaceHeadingStyleForWrite(xml, heading);
    vi.stubEnv('DEV', true);
    expect(inspectHeadingOoxml(xml)).toEqual(state);
    expect(fingerprintHeadingContext(xml)).toBe(context);
    expect(replaceHeadingStyleForWrite(xml, heading)).toBe(written);
  });

  it('细分仍关联原始HelperError实例，不改写错误或原生异常信息', () => {
    vi.stubEnv('DEV', true);
    const original = new HelperError('UNAVAILABLE', 'PRIVATE token=SECRET');
    vi.stubGlobal(
      'DOMParser',
      class {
        parseFromString(xml: string) {
          const document = parseXml(xml);
          document
            .getElementsByTagNameNS(
              'http://schemas.microsoft.com/office/webextensions/webextension/2010/11',
              'reference',
            )
            .item(0)!.getAttribute = () => {
            throw original;
          };
          return document;
        }
      },
    );
    expect(inspectFailure(baseline())).toBe(original);
    expect(headingOoxmlRejectionReason(original)).toBe('webextension-source-attributes');
  });
});

describe('Office 原生附件的可选空snapshot', () => {
  const extensionNamespace =
    'http://schemas.microsoft.com/office/webextensions/webextension/2010/11';
  const baseline = () =>
    headingPackage(paragraphXml(), {
      ...incidentalWordParts,
      suffix: boundary + section,
    });
  const withSnapshot = (marker = '<we:snapshot/>', xml = baseline()) =>
    xml.replace('</we:webextension>', `${marker}</we:webextension>`);
  const extension = (xml: string) =>
    parseXml(xml).getElementsByTagNameNS(extensionNamespace, 'webextension').item(0)!;
  const complex = (xml = baseline()) =>
    xml.replace('<w:p><w:r>', '<w:p><w:bookmarkStart w:id="1" w:name="PRIVATE_ANCHOR"/><w:r>');

  it.each([
    '<we:snapshot/>',
    '<we:snapshot></we:snapshot>',
    '<we:snapshot> \t\r\n</we:snapshot>',
    '<we:snapshot>&#32;&#9;&#10;&#13;</we:snapshot>',
    `<snapshot xmlns="${extensionNamespace}"/>`,
    `<wx:snapshot xmlns:wx="${extensionNamespace}" xmlns:unused="urn:PRIVATE"/>`,
  ])('只接受同NS、原始属性仅xmlns、没有内容的空标记 %s，写入和撤销保留原子树', (marker) => {
    const xml = withSnapshot(marker);
    const state = inspectHeadingOoxml(xml, '第一章 项目概况', 'Normal');
    const original = inspectHeadingOoxml(baseline(), '第一章 项目概况', 'Normal');
    expect(state.xml).toBe(xml);
    expect(state.origin).toEqual(original.origin);
    expect(state.styleIds).toEqual(original.styleIds);
    expect(state.fingerprint).toBe(original.fingerprint);
    expect(fingerprintHeadingContext(xml)).toBe(fingerprintHeadingContext(baseline()));
    // Compare through the writer's serializer/parser roundtrip: a CR entity
    // becomes literal CR on serialization, then normalizes to LF on parsing.
    const retainedExtension = serializeXml(parseXml(serializeXml(extension(xml))).documentElement);

    const planned = replaceHeadingStyle(xml, heading);
    expect(inspectHeadingOoxml(planned, '第一章 项目概况', 'Heading1').fingerprint).toBe(
      state.fingerprint,
    );
    const restored = replaceHeadingStyle(planned, state.origin);
    expect(inspectHeadingOoxml(restored)).toEqual({ ...state, xml: restored });
    expect(serializeXml(extension(planned))).toBe(retainedExtension);
    expect(serializeXml(extension(restored))).toBe(retainedExtension);

    const written = replaceHeadingStyleForWrite(xml, heading);
    expect(serializeXml(extension(written))).toBe(retainedExtension);
    expect(parseXml(written).getElementsByTagNameNS(W, 'p').length).toBe(6);
    expect(() => inspectHeadingOoxml(written)).toThrowError(
      expect.objectContaining({ code: 'UNAVAILABLE' }),
    );
  });

  it('同一空子树证明固定在schema末位，仅对完整验证过的附件根归一，缺省也保留相同空tuple', () => {
    const absent = baseline();
    const first = absent.replace('<we:reference ', '<we:snapshot/><we:reference ');
    const last = withSnapshot();
    for (const xml of [absent, first, last]) {
      const state = inspectHeadingOoxml(xml);
      expect(state.fingerprint).toBe(inspectHeadingOoxml(absent).fingerprint);
      const support = JSON.parse(state.fingerprint)[3] as [string, unknown[]][];
      const root = support.find(([name]) => name === '/word/webextensions/webextension.xml')![1];
      expect(root[3]).toHaveLength(5);
      expect((root[3] as unknown[]).at(-1)).toEqual([extensionNamespace, 'snapshot', [], []]);
      expect(serializeXml(extension(replaceHeadingStyleForWrite(xml, heading)))).toBe(
        serializeXml(extension(xml)),
      );
    }
    expect(extension(absent).getElementsByTagNameNS(extensionNamespace, 'snapshot').length).toBe(0);
    expect((extension(first).firstChild! as Element).localName).toBe('snapshot');
    expect((extension(last).lastChild! as Element).localName).toBe('snapshot');
  });

  it('编号附件与空标记出现或缺省可组合，关系和实际原名写入仍完整保留', () => {
    const xml = withSnapshot()
      .replaceAll('/word/webextensions/webextension.xml', '/word/webextensions/webextension27.xml')
      .replace('Target="/word/webextensions/webextension27.xml"', 'Target="webextension27.xml"');
    expect(inspectHeadingOoxml(xml).fingerprint).toBe(inspectHeadingOoxml(baseline()).fingerprint);
    expect(fingerprintHeadingContext(xml)).toBe(fingerprintHeadingContext(baseline()));
    const written = replaceHeadingStyleForWrite(xml, heading);
    expect(written).toContain('pkg:name="/word/webextensions/webextension27.xml"');
    expect(written).toContain('Target="webextension27.xml"');
    expect(extension(written).getElementsByTagNameNS(extensionNamespace, 'snapshot').length).toBe(
      1,
    );
  });

  it.each([
    ['webextension-snapshot-attributes', '<we:snapshot PRIVATE="SECRET"/>'],
    ['webextension-snapshot-attributes', '<we:snapshot w:rsidR="12345678"/>'],
    ['webextension-snapshot-attributes', '<we:snapshot w:rsidRDefault="12345678"/>'],
    ['webextension-snapshot-attributes', '<we:snapshot w:rsidP="12345678"/>'],
    ['webextension-snapshot-attributes', '<we:snapshot w:rsidRPr="12345678"/>'],
    ['webextension-snapshot-attributes', '<we:snapshot w:rsidDel="12345678"/>'],
    ['webextension-snapshot-attributes', '<we:snapshot w14:paraId="12345678"/>'],
    ['webextension-snapshot-attributes', '<we:snapshot xml:space="preserve"/>'],
    [
      'webextension-snapshot-attributes',
      '<we:snapshot xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="PRIVATE"/>',
    ],
    ['webextension-snapshot-content', '<we:snapshot>PRIVATE SECRET</we:snapshot>'],
    ['webextension-snapshot-content', '<we:snapshot><we:PRIVATE/></we:snapshot>'],
    ['webextension-snapshot-content', '<we:snapshot><![CDATA[ ]]></we:snapshot>'],
    ['webextension-snapshot-content', '<we:snapshot><!--PRIVATE SECRET--></we:snapshot>'],
    ['webextension-snapshot-content', '<we:snapshot>&#160;</we:snapshot>'],
    ['webextension-snapshot-content', '<we:snapshot>\u200b</we:snapshot>'],
    ['webextension-snapshot-count', '<we:snapshot/><we:snapshot/>'],
    [
      'webextension-snapshot-count',
      `<we:snapshot/><wx:snapshot xmlns:wx="${extensionNamespace}"/>`,
    ],
    ['webextension-child-count', '<snapshot/>'],
    ['webextension-child-count', '<w:snapshot/>'],
    ['webextension-child-count', '<we:snapshot xmlns:we="urn:PRIVATE"/>'],
    ['webextension-child-count', '<we:extLst/>'],
    ['webextension-child-count', '<we:snapshot/><we:extLst/>'],
    ['webextension-child-count', '<we:snapshot/><we:PRIVATE/>'],
  ])('原始DOM的%s不能由canonical空形态授权：%s', (reason, marker) => {
    vi.stubEnv('DEV', true);
    const xml = withSnapshot(marker);
    const error = inspectFailure(xml);
    expect(error).toMatchObject({ code: 'UNAVAILABLE' });
    expect(headingOoxmlRejectionReason(error)).toBe(reason);
    expect(() => replaceHeadingStyleForWrite(xml, heading)).toThrowError(
      expect.objectContaining({ code: 'UNAVAILABLE' }),
    );
    // Some rejected node types cannot form any read-only proof. Those that
    // can must keep their content/attributes visible and differ from empty.
    let context: string | undefined;
    try {
      context = fingerprintHeadingContext(xml);
    } catch (contextError) {
      expect(contextError).toMatchObject({ code: 'UNAVAILABLE' });
    }
    if (context !== undefined) expect(context).not.toBe(fingerprintHeadingContext(withSnapshot()));
  });

  it('原始DOM即使包含零长度CDATA节点也拒绝，不把非文本内容当成空白', () => {
    vi.stubEnv('DEV', true);
    vi.stubGlobal(
      'DOMParser',
      class {
        parseFromString(xml: string) {
          const document = parseXml(xml);
          // xmldom drops empty CDATA while parsing; create the real raw DOM
          // node explicitly to exercise the same browser node-type guard.
          const snapshot = document.getElementsByTagNameNS(extensionNamespace, 'snapshot').item(0)!;
          snapshot.appendChild(document.createCDATASection(''));
          return document;
        }
      },
    );
    const xml = withSnapshot();
    expect(headingOoxmlRejectionReason(inspectFailure(xml))).toBe('webextension-snapshot-content');
    expect(() => replaceHeadingStyleForWrite(xml, heading)).toThrowError(
      expect.objectContaining({ code: 'UNAVAILABLE' }),
    );
  });

  it('PI在原有xml-document guard即拒绝；空标记不绕过原始XML边界', () => {
    vi.stubEnv('DEV', true);
    const xml = withSnapshot('<we:snapshot><?PRIVATE SECRET?></we:snapshot>');
    expect(headingOoxmlRejectionReason(inspectFailure(xml))).toBe('xml-document');
    expect(() => replaceHeadingStyleForWrite(xml, heading)).toThrowError(
      expect.objectContaining({ code: 'UNAVAILABLE' }),
    );
  });

  it.each([
    (xml: string) => xml.replace('r:id="extension"', 'r:id="PRIVATE"'),
    (xml: string) =>
      xml.replace('Target="/word/webextensions/webextension.xml"', 'Target="PRIVATE.xml"'),
    (xml: string) =>
      xml.replace(
        'pkg:contentType="application/vnd.ms-office.webextension+xml"',
        'pkg:contentType="application/PRIVATE"',
      ),
    (xml: string) => xml.replace('<we:bindings/>', '<we:bindings><we:PRIVATE/></we:bindings>'),
    (xml: string) => xml.replace('<we:alternateReferences/>', ''),
    (xml: string) => xml.replace('<we:reference ', '<we:reference PRIVATE="SECRET" '),
  ])('空snapshot不放宽附件图、其余schema或contentType，失败包不做空标记等价归一', (change) => {
    const absent = change(baseline());
    const present = change(withSnapshot());
    for (const xml of [absent, present]) {
      expect(() => inspectHeadingOoxml(xml)).toThrowError(
        expect.objectContaining({ code: 'UNAVAILABLE' }),
      );
      expect(() => replaceHeadingStyleForWrite(xml, heading)).toThrowError(
        expect.objectContaining({ code: 'UNAVAILABLE' }),
      );
    }
    expect(fingerprintHeadingContext(absent)).not.toBe(fingerprintHeadingContext(present));
  });

  it('复杂段只读proof复用已验证空标记等价，保留锚点、正文、属性及附件内容真实变化', () => {
    const absent = complex();
    const present = withSnapshot('<we:snapshot/>', absent);
    expect(() => inspectHeadingOoxml(present)).toThrowError(
      expect.objectContaining({ code: 'UNAVAILABLE' }),
    );
    expect(fingerprintHeadingContext(absent)).toBe(fingerprintHeadingContext(present));
    for (const changed of [
      present.replace('w:id="1"', 'w:id="2"'),
      present.replace('第一章 项目概况', 'PRIVATE_CHANGED'),
      present.replace('value="retained"', 'value="PRIVATE_CHANGED"'),
      present.replace('width="350"', 'width="351"'),
      present.replace('<we:snapshot/>', '<we:snapshot w:rsidR="12345678"/>'),
      present.replace('<we:webextension ', '<we:webextension w:rsidR="12345678" '),
    ])
      expect(fingerprintHeadingContext(changed)).not.toBe(fingerprintHeadingContext(present));
  });

  it('snapshot外同形标记和非Word owner上的w会话属性保留在只读proof中', () => {
    const source = complex();
    const extra = source.replace('<w:r>', `<we:snapshot xmlns:we="${extensionNamespace}"/><w:r>`);
    expect(fingerprintHeadingContext(extra)).not.toBe(fingerprintHeadingContext(source));
    for (const owner of ['<we:webextension ', '<we:reference ', '<wetp:taskpane ']) {
      const first = source.replace(owner, `${owner}w:rsidR="12345678" `);
      const second = source.replace(owner, `${owner}w:rsidR="87654321" `);
      expect(() => inspectHeadingOoxml(first)).toThrowError(
        expect.objectContaining({ code: 'UNAVAILABLE' }),
      );
      expect(fingerprintHeadingContext(first)).not.toBe(fingerprintHeadingContext(second));
    }
  });

  it('DEV和生产对同一原生空标记的状态、只读proof和writer结果完全相同', () => {
    const xml = withSnapshot();
    vi.stubEnv('DEV', false);
    const state = inspectHeadingOoxml(xml);
    const context = fingerprintHeadingContext(xml);
    const written = replaceHeadingStyleForWrite(xml, heading);
    vi.stubEnv('DEV', true);
    expect(inspectHeadingOoxml(xml)).toEqual(state);
    expect(fingerprintHeadingContext(xml)).toBe(context);
    expect(replaceHeadingStyleForWrite(xml, heading)).toBe(written);
  });
});

describe('Office 导出 webextension 部件编号的严格等价', () => {
  const baseline = () =>
    headingPackage(paragraphXml(), {
      ...incidentalWordParts,
      suffix: boundary + section,
    });
  const numbered = (xml = baseline(), ordinal = '1', relative = false) => {
    const name = `/word/webextensions/webextension${ordinal}.xml`;
    const result = xml.replaceAll('/word/webextensions/webextension.xml', name);
    return relative
      ? result.replace(`Target="${name}"`, `Target="webextension${ordinal}.xml"`)
      : result;
  };

  it.each([
    ['1', false],
    ['1', true],
    ['27', false],
    ['32768', true],
  ] as const)(
    '唯一编号部件 %s（相对目标 %s）与同一合法附件图有相同指纹，写入保留原名和目标',
    (ordinal, relative) => {
      const xml = numbered(baseline(), ordinal, relative);
      const state = inspectHeadingOoxml(xml, '第一章 项目概况', 'Normal');
      const original = inspectHeadingOoxml(baseline(), '第一章 项目概况', 'Normal');
      expect(state.fingerprint).toBe(original.fingerprint);
      expect(state.origin).toEqual(original.origin);
      expect(state.styleIds).toEqual(original.styleIds);
      expect(state.xml).toBe(xml);
      expect(fingerprintHeadingContext(xml)).toBe(fingerprintHeadingContext(baseline()));

      const planned = replaceHeadingStyle(xml, heading);
      expect(inspectHeadingOoxml(planned, '第一章 项目概况', 'Heading1').fingerprint).toBe(
        state.fingerprint,
      );
      const written = replaceHeadingStyleForWrite(xml, heading);
      const target = relative
        ? `webextension${ordinal}.xml`
        : `/word/webextensions/webextension${ordinal}.xml`;
      expect(written).toContain(`pkg:name="/word/webextensions/webextension${ordinal}.xml"`);
      expect(written).toContain(`Target="${target}"`);
      expect(written).not.toContain('pkg:name="/word/webextensions/webextension.xml"');
      expect(parseXml(written).getElementsByTagNameNS(W, 'p').length).toBe(6);
      expect(() => inspectHeadingOoxml(written)).toThrowError(
        expect.objectContaining({ code: 'UNAVAILABLE' }),
      );
    },
  );

  it('复杂段的只读proof复用同一包图证明，保留锚点变化', () => {
    const xml = baseline().replace(
      '<w:p><w:r>',
      '<w:p><w:bookmarkStart w:id="1" w:name="PRIVATE_ANCHOR"/><w:r>',
    );
    expect(() => inspectHeadingOoxml(numbered(xml))).toThrowError(
      expect.objectContaining({ code: 'UNAVAILABLE' }),
    );
    expect(fingerprintHeadingContext(numbered(xml))).toBe(fingerprintHeadingContext(xml));
    expect(fingerprintHeadingContext(numbered(xml).replace('w:id="1"', 'w:id="2"'))).not.toBe(
      fingerprintHeadingContext(xml),
    );
  });

  it.each([
    'webextension2.xml',
    '/word/webextensions/webextension2.xml',
    '../webextension1.xml',
    'https://PRIVATE/webextension1.xml',
    'webextension1.xml?token=SECRET',
    'webextension1.xml#PRIVATE',
    'webextension%31.xml',
  ])('编号附件关系目标必须精确解析到唯一现存部件，拒绝 %s', (target) => {
    const xml = numbered().replace(
      'Target="/word/webextensions/webextension1.xml"',
      `Target="${target}"`,
    );
    expect(() => inspectHeadingOoxml(xml)).toThrowError(
      expect.objectContaining({ code: 'UNAVAILABLE' }),
    );
    expect(() => replaceHeadingStyleForWrite(xml, heading)).toThrowError(
      expect.objectContaining({ code: 'UNAVAILABLE' }),
    );
    expect(fingerprintHeadingContext(xml)).not.toBe(fingerprintHeadingContext(baseline()));
  });

  it.each(['0', '00', '01', '-1', 'PRIVATE', '1.xml/PRIVATE'])(
    '只支持非零、无前导零的十进制编号：%s',
    (ordinal) => {
      expect(() => inspectHeadingOoxml(numbered(baseline(), ordinal))).toThrowError(
        expect.objectContaining({ code: 'UNAVAILABLE' }),
      );
    },
  );

  it('包中不能并存两个编号或编号与无编号的同类附件', () => {
    vi.stubEnv('DEV', true);
    const contentType = 'application/vnd.ms-office.webextension+xml';
    for (const name of [
      '/word/webextensions/webextension.xml',
      '/word/webextensions/webextension2.xml',
    ]) {
      const xml = numbered().replace(
        '</pkg:package>',
        `${part(name, '<w:PRIVATE/>', contentType)}</pkg:package>`,
      );
      const error = inspectFailure(xml);
      expect(error).toMatchObject({ code: 'UNAVAILABLE' });
      expect(headingOoxmlRejectionReason(error)).toBe('package-webextension-count');
    }
  });

  it.each([
    (xml: string) =>
      xml.replace(
        'pkg:contentType="application/vnd.ms-office.webextension+xml"',
        'pkg:contentType="application/PRIVATE"',
      ),
    (xml: string) =>
      xml.replace(
        'Type="http://schemas.microsoft.com/office/2011/relationships/webextension"',
        'Type="http://PRIVATE/webextension"',
      ),
    (xml: string) =>
      xml.replace('Id="extension" Type=', 'Id="extension" TargetMode="External" Type='),
    (xml: string) => xml.replace('r:id="extension"', 'r:id="PRIVATE"'),
    (xml: string) => xml.replace('<we:bindings/>', '<we:bindings><we:PRIVATE/></we:bindings>'),
    (xml: string) => xml.replace('<we:reference ', '<we:reference PRIVATE="1" '),
  ])('编号名不绕过contentType、关系、pane引用或extension结构守卫', (change) => {
    const xml = change(numbered());
    expect(() => inspectHeadingOoxml(xml)).toThrowError(
      expect.objectContaining({ code: 'UNAVAILABLE' }),
    );
    expect(fingerprintHeadingContext(xml)).not.toBe(fingerprintHeadingContext(baseline()));
  });

  it.each([
    (xml: string) =>
      xml.replace('r:id="extension"', 'r:id="changed"').replace('Id="extension"', 'Id="changed"'),
    (xml: string) =>
      xml.replace('id="{9d85c88a-ea82-4427-96a7-38b6cf2b3ca9}"', 'id="{PRIVATE_CHANGED}"'),
    (xml: string) => xml.replace('store="developer"', 'store="PRIVATE_CHANGED"'),
    (xml: string) => xml.replace('width="350"', 'width="351"'),
    (xml: string) => xml.replace('value="retained"', 'value="PRIVATE_CHANGED"'),
  ])('已验证别名不会隐藏合法附件图中其他字段的真实变化', (change) => {
    const xml = change(numbered());
    expect(inspectHeadingOoxml(xml).fingerprint).not.toBe(
      inspectHeadingOoxml(baseline()).fingerprint,
    );
    expect(fingerprintHeadingContext(xml)).not.toBe(fingerprintHeadingContext(baseline()));
  });

  it('只归一被证明的两个Attr，扩展属性中的同形文件名保留在proof中', () => {
    const xml = numbered().replace('value="retained"', 'value="webextension1.xml"');
    const changed = xml.replace('value="webextension1.xml"', 'value="webextension2.xml"');
    expect(inspectHeadingOoxml(changed).fingerprint).not.toBe(inspectHeadingOoxml(xml).fingerprint);
    expect(fingerprintHeadingContext(changed)).not.toBe(fingerprintHeadingContext(xml));
  });

  it('附件图未通过严格验证时，复杂上下文保留原始部件名称，不能把两个无效包归为相同', () => {
    const xml = numbered().replace('r:id="extension"', 'r:id="PRIVATE"');
    const changed = xml.replaceAll(
      '/word/webextensions/webextension1.xml',
      '/word/webextensions/webextension2.xml',
    );
    expect(() => inspectHeadingOoxml(xml)).toThrow();
    expect(() => inspectHeadingOoxml(changed)).toThrow();
    expect(fingerprintHeadingContext(changed)).not.toBe(fingerprintHeadingContext(xml));
  });
});

describe('Office 精确开发版空UI附件图的原始DOM证明', () => {
  const developerId = '26b5f5ec-853a-4c06-9c1c-8ac9ea33421a';
  const extensionNamespace =
    'http://schemas.microsoft.com/office/webextensions/webextension/2010/11';
  const taskpaneRelationship =
    'http://schemas.microsoft.com/office/2011/relationships/webextensiontaskpanes';
  const uiNames = [
    '/word/webextensions/taskpanes.xml',
    '/word/webextensions/webextension.xml',
    '/word/webextensions/_rels/taskpanes.xml.rels',
  ];
  // Raw payload observed in native r4: exact developer reference, empty
  // business containers, brace GUID, right/1/438/0 and an empty snapshot.
  // The FlatOPC wrappers use only their required schema attributes.
  const present = () =>
    headingPackage(paragraphXml(), {
      ...incidentalWordParts,
      suffix: boundary + section,
      extraParts:
        incidentalWordParts.extraParts
          .replace(
            'dockstate="" visibility="1" width="350" row="1"',
            'dockstate="right" visibility="1" width="438" row="0"',
          )
          .replace(
            '<we:reference id="9d85c88a-ea82-4427-96a7-38b6cf2b3ca9"',
            `<we:reference id="${developerId}"`,
          )
          .replace(
            '<we:properties><we:property name="state" value="retained"/></we:properties>',
            '<we:properties/>',
          )
          .replace(
            '</we:webextension>',
            '<we:snapshot xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/></we:webextension>',
          ) + part('/word/settings.xml', '<w:settings><w:zoom w:percent="100"/></w:settings>'),
    });
  const withoutUi = (xml = present()) => {
    const document = parseXml(xml);
    for (const wrapper of Array.from(document.getElementsByTagNameNS(PKG, 'part'))) {
      const name = wrapper.getAttributeNS(PKG, 'name') ?? '';
      if (
        uiNames.includes(name) ||
        /^\/word\/webextensions\/webextension[1-9]\d*\.xml$/u.test(name)
      )
        wrapper.parentNode!.removeChild(wrapper);
    }
    for (const relation of Array.from(document.getElementsByTagNameNS(REL, 'Relationship')))
      if (relation.getAttribute('Type') === taskpaneRelationship)
        relation.parentNode!.removeChild(relation);
    return serializeXml(document);
  };
  const complex = (xml: string) =>
    xml.replace('<w:p><w:r>', '<w:p><w:bookmarkStart w:id="1" w:name="PRIVATE_ANCHOR"/><w:r>');
  const uiSubtrees = (xml: string) => {
    const document = parseXml(xml);
    return Array.from(document.getElementsByTagNameNS(PKG, 'part'))
      .filter((node) => (node.getAttributeNS(PKG, 'name') ?? '').startsWith('/word/webextensions/'))
      .map(serializeXml);
  };
  const changeNode = (
    xml: string,
    pick: (document: Document) => Element,
    change: (node: Element, document: Document) => void,
  ) => {
    const document = parseXml(xml);
    change(pick(document), document);
    return serializeXml(document);
  };
  const wrapper = (document: Document, name: string) =>
    Array.from(document.getElementsByTagNameNS(PKG, 'part')).find(
      (node) => node.getAttributeNS(PKG, 'name') === name,
    )!;
  const rootEdge = (document: Document) =>
    Array.from(document.getElementsByTagNameNS(REL, 'Relationship')).find(
      (node) => node.getAttribute('Type') === taskpaneRelationship,
    )!;
  const preserved = (xml: string) => {
    const absent = withoutUi();
    expect(inspectHeadingOoxml(xml).fingerprint).not.toBe(inspectHeadingOoxml(absent).fingerprint);
    expect(fingerprintHeadingContext(xml)).not.toBe(fingerprintHeadingContext(absent));
    expect(uiSubtrees(replaceHeadingStyleForWrite(xml, heading))).toEqual(uiSubtrees(xml));
  };
  const rejected = (xml: string) => {
    expect(() => inspectHeadingOoxml(xml)).toThrowError(
      expect.objectContaining({ code: 'UNAVAILABLE' }),
    );
    expect(() => replaceHeadingStyleForWrite(xml, heading)).toThrowError(
      expect.objectContaining({ code: 'UNAVAILABLE' }),
    );
    try {
      expect(fingerprintHeadingContext(xml)).not.toBe(fingerprintHeadingContext(withoutUi()));
    } catch (error) {
      expect(error).toMatchObject({ code: 'UNAVAILABLE' });
    }
  };

  it('完整空UI图与缺省等价，不改原XML，写入/撤销始终保留传入实时图', () => {
    const xml = present();
    const absent = withoutUi(xml);
    const state = inspectHeadingOoxml(xml);
    const expected = inspectHeadingOoxml(absent);
    expect(state.fingerprint).toBe(expected.fingerprint);
    expect(state.origin).toEqual(expected.origin);
    expect(state.xml).toBe(xml);
    expect(fingerprintHeadingContext(xml)).toBe(fingerprintHeadingContext(absent));
    const support = JSON.parse(state.fingerprint)[3] as [string, unknown][];
    expect(support.map(([name]) => name)).toEqual([
      '/_rels/.rels',
      '/word/_rels/document.xml.rels',
      '/word/endnotes.xml',
      '/word/footnotes.xml',
      '/word/settings.xml',
    ]);
    for (const current of [xml, absent]) {
      const planned = replaceHeadingStyle(current, heading);
      const restored = replaceHeadingStyle(planned, state.origin);
      const written = replaceHeadingStyleForWrite(current, heading);
      expect(inspectHeadingOoxml(planned).fingerprint).toBe(state.fingerprint);
      expect(inspectHeadingOoxml(restored).fingerprint).toBe(state.fingerprint);
      for (const result of [planned, restored, written])
        expect(uiSubtrees(result)).toEqual(uiSubtrees(current));
      expect(parseXml(written).getElementsByTagNameNS(W, 'p').length).toBe(6);
    }
    expect(uiSubtrees(xml)).toHaveLength(3);
    expect(uiSubtrees(absent)).toHaveLength(0);
  });

  it('精确身份常量与仓库manifest一致，portable身份不能借相同开发商店获得信任', () => {
    const manifest = readFileSync(
      new URL('../../../manifests/office/manifest.xml', import.meta.url),
      'utf8',
    );
    expect(manifest.match(/<Id>([^<]+)<\/Id>/u)![1]).toBe(developerId);
    expect(manifest.match(/<Version>([^<]+)<\/Version>/u)![1]).toBe('1.0.0.0');
    preserved(
      present().replace(
        `reference id="${developerId}"`,
        'reference id="f5202c69-1f59-4e09-b510-829a3748a31b"',
      ),
    );
  });

  it.each([
    (xml: string) => xml.replace('width="438"', 'width="510.5"'),
    (xml: string) => xml.replace('dockstate="right"', 'dockstate=""'),
    (xml: string) => xml.replace('visibility="1"', 'visibility="false"'),
    (xml: string) => xml.replace('row="0"', 'row="4294967295"'),
    (xml: string) =>
      xml.replace(
        '{9d85c88a-ea82-4427-96a7-38b6cf2b3ca9}',
        '{A6511C8F-0446-4CC1-8DF6-00C401E112DD}',
      ),
    (xml: string) => xml.replace('Id="panes"', 'Id="rId2"').replaceAll('"extension"', '"rId1"'),
    (xml: string) =>
      xml
        .replaceAll(
          '/word/webextensions/webextension.xml',
          '/word/webextensions/webextension27.xml',
        )
        .replace('Target="/word/webextensions/webextension27.xml"', 'Target="webextension27.xml"'),
    (xml: string) =>
      xml.replace(
        '<we:snapshot xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>',
        '',
      ),
  ])('纯UI、孤立GUID/关系标识与已验证编号只改变序列化图，present→present/absent等价', (change) => {
    const xml = change(present());
    expect(inspectHeadingOoxml(xml).fingerprint).toBe(inspectHeadingOoxml(withoutUi()).fingerprint);
    expect(fingerprintHeadingContext(xml)).toBe(fingerprintHeadingContext(present()));
    expect(uiSubtrees(replaceHeadingStyleForWrite(xml, heading))).toEqual(uiSubtrees(xml));
  });

  it.each([
    (xml: string) => xml.replace(`reference id="${developerId}"`, 'reference id="PRIVATE_FOREIGN"'),
    (xml: string) =>
      xml.replace(`reference id="${developerId}"`, `reference id="${developerId.toUpperCase()}"`),
    (xml: string) => xml.replace('version="1.0.0.0"', 'version="1.0.0.1"'),
    (xml: string) => xml.replace('store="developer"', 'store="PRIVATE_STORE"'),
    (xml: string) => xml.replace('storeType="Registry"', 'storeType="OMEX"'),
    (xml: string) => xml.replace('{9d85c88a-ea82-4427-96a7-38b6cf2b3ca9}', '{PRIVATE_INSTANCE}'),
    (xml: string) => xml.replace('Id="panes"', 'Id="1panes"'),
    (xml: string) => xml.replaceAll('"extension"', '"1extension"'),
    (xml: string) =>
      xml.replace(
        '<we:properties/>',
        '<we:properties><we:property name="state" value="PRIVATE_DATA"/></we:properties>',
      ),
    (xml: string) =>
      xml.replace(
        '<we:properties/>',
        '<we:properties><we:property name="Office.AutoShowTaskpaneWithDocument" value="true"/></we:properties>',
      ),
    (xml: string) =>
      xml.replace(
        '<we:properties/>',
        '<we:properties><we:property name="state" value=""/></we:properties>',
      ),
  ])(
    'foreign、不同版本/商店、非GUID/非法关系ID或任何业务属性保留整图proof和writer内容',
    (change) => {
      const xml = change(present());
      preserved(xml);
      expect(inspectHeadingOoxml(xml.replace('width="438"', 'width="439"')).fingerprint).not.toBe(
        inspectHeadingOoxml(xml).fingerprint,
      );
      expect(fingerprintHeadingContext(xml.replace('width="438"', 'width="439"'))).not.toBe(
        fingerprintHeadingContext(xml),
      );
    },
  );

  it.each([
    ['dockstate="right"', 'dockstate="PRIVATE_DOCK"'],
    ['visibility="1"', 'visibility="PRIVATE_VALUE"'],
    ['width="438"', 'width="NaN"'],
    ['width="438"', 'width="INF"'],
    ['width="438"', 'width="0"'],
    ['width="438"', 'width="-1"'],
    ['row="0"', 'row="-1"'],
    ['row="0"', 'row="4294967296"'],
    ['row="0"', 'row="0.5"'],
    ['dockstate="right"', ''],
    ['width="438"', ''],
    ['visibility="1"', ''],
    ['row="0"', ''],
  ])('UI属性值未获窄证明或缺失时保留原proof：%s→%s', (before, after) => {
    preserved(present().replace(before, after));
  });

  it.each(uiNames)('原始%s的part/xmlData未知属性不能借canonical省略后归一', (name) => {
    for (const owner of ['part', 'xmlData'] as const) {
      for (const [namespace, attribute] of [
        ['', 'PRIVATE_DATA'],
        [W, 'w:rsidR'],
        [PKG, 'pkg:PRIVATE_DATA'],
      ] as const) {
        const xml = changeNode(
          present(),
          (document) => {
            const item = wrapper(document, name);
            return owner === 'part' ? item : item.getElementsByTagNameNS(PKG, 'xmlData').item(0)!;
          },
          (node) => node.setAttributeNS(namespace || null, attribute, '12345678'),
        );
        preserved(xml);
      }
    }
  });

  it.each([
    'part',
    'xmlData',
    'rootEdge',
    'properties',
    'bindings',
    'alternateReferences',
  ] as const)('原始%s中NBSP不能视作空，CDATA/comment不能证明空', (owner) => {
    const pick = (document: Document) =>
      owner === 'part'
        ? wrapper(document, uiNames[1]!)
        : owner === 'xmlData'
          ? wrapper(document, uiNames[1]!).getElementsByTagNameNS(PKG, 'xmlData').item(0)!
          : owner === 'rootEdge'
            ? rootEdge(document)
            : document.getElementsByTagNameNS(extensionNamespace, owner).item(0)!;
    const nbsp = changeNode(present(), pick, (node, document) =>
      node.appendChild(document.createTextNode('\u00a0')),
    );
    // These were accepted by the older trim-based shape reader. They retain
    // the graph; the new whole-UI proof cannot silently discard this content.
    preserved(nbsp);
    for (const kind of ['comment', 'cdata'] as const) {
      const xml = changeNode(present(), pick, (node, document) =>
        node.appendChild(
          kind === 'comment'
            ? document.createComment('PRIVATE_DATA')
            : document.createCDATASection(' '),
        ),
      );
      rejected(xml);
    }
    // xmldom drops empty CDATA on parse. Preserve the actual raw DOM node
    // returned by a browser parser to exercise that distinct input boundary.
    const originalParser = globalThis.DOMParser;
    vi.stubGlobal(
      'DOMParser',
      class {
        parseFromString(source: string): Document {
          const document = parseXml(source);
          pick(document).appendChild(document.createCDATASection(''));
          return document;
        }
      },
    );
    try {
      rejected(present());
    } finally {
      vi.stubGlobal('DOMParser', originalParser);
    }
  });

  it('XML空白和xmlns-only包装不改变空图证明，原树在writer中保留', () => {
    const xml = changeNode(
      present(),
      (document) => wrapper(document, uiNames[1]!),
      (node, document) => {
        node.setAttributeNS('http://www.w3.org/2000/xmlns/', 'xmlns:unused', 'urn:PRIVATE_UNUSED');
        node.appendChild(document.createTextNode(' \t\r\n'));
        const data = node.getElementsByTagNameNS(PKG, 'xmlData').item(0)!;
        data.appendChild(document.createTextNode(' \t\r\n'));
      },
    );
    expect(inspectHeadingOoxml(xml).fingerprint).toBe(inspectHeadingOoxml(withoutUi()).fingerprint);
    expect(uiSubtrees(replaceHeadingStyleForWrite(xml, heading))).toEqual(uiSubtrees(xml));
  });

  it.each([
    (xml: string) =>
      xml.replace('<we:bindings/>', '<we:bindings><we:binding id="PRIVATE_DATA"/></we:bindings>'),
    (xml: string) =>
      xml.replace(
        '<we:alternateReferences/>',
        '<we:alternateReferences><we:reference id="PRIVATE_DATA"/></we:alternateReferences>',
      ),
    (xml: string) => xml.replace('<we:properties/>', '<we:properties PRIVATE_DATA="1"/>'),
    (xml: string) => xml.replace('<wetp:taskpane ', '<wetp:taskpane PRIVATE_DATA="1" '),
    (xml: string) => xml.replace('<we:webextension ', '<we:webextension w:rsidR="12345678" '),
    (xml: string) => xml.replace('r:id="extension"', 'r:id="PRIVATE_MISSING"'),
    (xml: string) =>
      xml.replace(
        'Type="http://schemas.microsoft.com/office/2011/relationships/webextension"',
        'Type="PRIVATE_RELATIONSHIP"',
      ),
    (xml: string) => xml.replace('Id="panes"', 'Id="panes" TargetMode="External"'),
    (xml: string) => xml.replace('Id="panes"', 'Id="panes" PRIVATE_DATA="1"'),
    (xml: string) =>
      xml.replace('Target="/word/webextensions/webextension.xml"', 'Target="PRIVATE_OTHER.xml"'),
    (xml: string) => xml.replace('<we:snapshot xmlns:r=', '<we:snapshot PRIVATE_DATA="1" xmlns:r='),
    (xml: string) => xml.replace('</we:webextension>', '<we:snapshot/></we:webextension>'),
    (xml: string) => xml.replace('</we:webextension>', '<we:PRIVATE_DATA/></we:webextension>'),
    (xml: string) =>
      changeNode(
        xml,
        (document) => wrapper(document, uiNames[1]!),
        (node) => node.parentNode!.removeChild(node),
      ),
    (xml: string) => changeNode(xml, rootEdge, (node) => node.parentNode!.removeChild(node)),
    (xml: string) =>
      changeNode(
        xml,
        (document) => wrapper(document, uiNames[0]!),
        (node, document) => document.documentElement.appendChild(node.cloneNode(true)),
      ),
    (xml: string) =>
      changeNode(xml, rootEdge, (node) => node.parentNode!.appendChild(node.cloneNode(true))),
    (xml: string) =>
      changeNode(
        xml,
        (document) =>
          wrapper(document, '/word/_rels/document.xml.rels')
            .getElementsByTagNameNS(REL, 'Relationships')
            .item(0)!,
        (node, document) => {
          const relation = document.createElementNS(REL, 'rel:Relationship');
          relation.setAttribute('Id', 'PRIVATE_INBOUND');
          relation.setAttribute('Type', taskpaneRelationship);
          relation.setAttribute('Target', 'webextensions/taskpanes.xml');
          node.appendChild(relation);
        },
      ),
  ])('业务内容、未知schema、partial/多图或额外入边保持原有strict拒绝', (change) =>
    rejected(change(present())),
  );

  it('复杂上下文同用raw图证明，锚点、正文、样式、设置和其他关系仍可见', () => {
    const xml = complex(present());
    const absent = withoutUi(xml);
    expect(() => inspectHeadingOoxml(xml)).toThrowError(
      expect.objectContaining({ code: 'UNAVAILABLE' }),
    );
    expect(fingerprintHeadingContext(xml)).toBe(fingerprintHeadingContext(absent));
    for (const changed of [
      xml.replace('w:id="1"', 'w:id="2"'),
      xml.replace('第一章 项目概况', 'PRIVATE_CHANGED_BODY'),
      xml.replace('w:ascii="宋体"', 'w:ascii="PRIVATE_CHANGED_FONT"'),
      xml.replace('w:percent="100"', 'w:percent="101"'),
      xml.replace('Id="styles"', 'Id="PRIVATE_CHANGED_RELATIONSHIP"'),
    ])
      expect(fingerprintHeadingContext(changed)).not.toBe(fingerprintHeadingContext(xml));
  });
});

describe('Office 标题 OOXML 的保守保留契约', () => {
  it('使用真实样式 ID，仅修改 pStyle，保留分页、段落直接格式、混合字符格式和特殊文字', () => {
    const xml = headingPackage(paragraphXml('', properties, mixedRuns));
    const before = inspectHeadingOoxml(xml, ' A & <B> \t尾\n行\n', 'Normal');
    expect(before.styleIds.Heading1).toBe('标题一ID');
    const changed = replaceHeadingStyle(xml, heading);
    const after = inspectHeadingOoxml(changed, ' A & <B> \t尾\n行\n', 'Heading1');
    expect(after.fingerprint).toBe(before.fingerprint);
    expect(changed).toContain('<w:pageBreakBefore/>');
    expect(changed).toContain('<w:ind w:firstLine="420"/>');
    expect(inspectHeadingOoxml(replaceHeadingStyle(changed, before.origin))).toEqual(before);
  });

  it.each([
    { properties: '', hasPPr: false, styleId: null },
    { properties: '', hasPPr: true, styleId: null },
    { properties: '<w:pStyle w:val="正文ID"/>', hasPPr: true, styleId: '正文ID' },
  ])('精确恢复原 pPr/pStyle 的存在状态：%j', ({ properties, hasPPr, styleId }) => {
    const xml = headingPackage(paragraphXml('标题', properties, undefined, hasPPr));
    const before = inspectHeadingOoxml(xml, '标题\r', 'Normal');
    expect(before.origin).toEqual({ styleId, hadParagraphProperties: hasPPr });
    const result = replaceHeadingStyle(replaceHeadingStyle(xml, heading), before.origin);
    const restored = inspectHeadingOoxml(result);
    expect(restored.fingerprint).toBe(before.fingerprint);
    expect(restored.origin).toEqual(before.origin);
  });

  it('按命名空间识别 XML，前缀和属性顺序不构成格式变化', () => {
    const xml = headingPackage(paragraphXml('标题', properties));
    const renamed = xml
      .replaceAll('xmlns:w=', 'xmlns:q=')
      .replaceAll('<w:', '<q:')
      .replaceAll('</w:', '</q:')
      .replaceAll(' w:', ' q:');
    expect(inspectHeadingOoxml(renamed).fingerprint).toBe(inspectHeadingOoxml(xml).fingerprint);
    expect(inspectHeadingOoxml(replaceHeadingStyle(renamed, heading)).fingerprint).toBe(
      inspectHeadingOoxml(xml).fingerprint,
    );
  });

  it('只剥除精确识别的范围边界和末节上下文，不改变目标段落', () => {
    const xml = headingPackage(paragraphXml('尾段', properties), { suffix: boundary + section });
    const before = inspectHeadingOoxml(xml);
    const result = replaceHeadingStyle(xml, heading);
    const document = parseXml(result);
    expect(document.getElementsByTagNameNS(W, 'p').length).toBe(1);
    expect(document.getElementsByTagNameNS(W, 'sectPr').length).toBe(0);
    expect(inspectHeadingOoxml(result).fingerprint).toBe(before.fingerprint);
  });

  it('只有实际写入形式保留原生已证明的空边界作尾段载体，仍不接受为可读单段', () => {
    const xml = headingPackage(paragraphXml('', properties, mixedRuns), {
      ...incidentalWordParts,
      suffix: boundary + section,
    });
    const before = inspectHeadingOoxml(xml);
    const written = replaceHeadingStyleForWrite(xml, heading);
    const body = parseXml(written).getElementsByTagNameNS(W, 'body').item(0)!;
    const paragraphs = body.getElementsByTagNameNS(W, 'p');
    expect(paragraphs.length).toBe(2);
    expect(serializeXml(paragraphs.item(1)!)).toBe(
      serializeXml(
        parseXml(xml)
          .getElementsByTagNameNS(W, 'body')
          .item(0)!
          .getElementsByTagNameNS(W, 'p')
          .item(1)!,
      ),
    );
    expect(paragraphs.item(1)!.childNodes.length).toBe(0);
    expect(body.getElementsByTagNameNS(W, 'sectPr').length).toBe(0);
    expect(() => inspectHeadingOoxml(written)).toThrowError(
      expect.objectContaining({ code: 'UNAVAILABLE' }),
    );
    expect(
      inspectHeadingOoxml(written.replace('</w:body>', `${section}</w:body>`)).fingerprint,
    ).toBe(before.fingerprint);
    expect(
      parseXml(replaceHeadingStyle(xml, heading))
        .getElementsByTagNameNS(W, 'body')
        .item(0)!
        .getElementsByTagNameNS(W, 'p').length,
    ).toBe(1);
  });

  it.each([
    { properties: '', hasPPr: false, styleId: null },
    { properties: '', hasPPr: true, styleId: null },
    { properties, hasPPr: true, styleId: null },
    { properties: '<w:pStyle w:val="正文ID"/>' + properties, hasPPr: true, styleId: '正文ID' },
  ])(
    '尾段载体应用与恢复同路，保留分页、直接格式、字符混排与原存在状态：%j',
    ({ properties: originalProperties, hasPPr, styleId }) => {
      const xml = headingPackage(paragraphXml('', originalProperties, mixedRuns, hasPPr), {
        suffix: boundary + section,
      });
      const original = inspectHeadingOoxml(xml);
      expect(original.origin).toEqual({ styleId, hadParagraphProperties: hasPPr });
      const appliedReadback = replaceHeadingStyleForWrite(xml, heading).replace(
        '</w:body>',
        `${section}</w:body>`,
      );
      const applied = inspectHeadingOoxml(appliedReadback);
      expect(applied.fingerprint).toBe(original.fingerprint);
      expect(applied.origin).toEqual(heading);
      const restored = inspectHeadingOoxml(
        replaceHeadingStyleForWrite(appliedReadback, original.origin).replace(
          '</w:body>',
          `${section}</w:body>`,
        ),
      );
      expect(restored.fingerprint).toBe(original.fingerprint);
      expect(restored.origin).toEqual(original.origin);
    },
  );

  it.each([
    '',
    '<w:p/>',
    '<w:p/>' + section,
    boundary,
    section,
    boundary.replace('77777777', '00000000') + section,
    boundary.replace('w:rsidRDefault="00C55FD4"', 'w:rsidRDefault="00000000"') + section,
    boundary.replace('/>', '><w:pPr/></w:p>') + section,
    boundary.replace('/>', '><w:bookmarkStart w:id="1" w:name="anchor"/></w:p>') + section,
    boundary + boundary + section,
    section + boundary,
  ])('写入形式不合成尾段且拒绝缺失或伪造的导出边界：%s', (suffix) => {
    expect(() =>
      replaceHeadingStyleForWrite(headingPackage(paragraphXml(), { suffix }), heading),
    ).toThrowError(expect.objectContaining({ code: 'UNAVAILABLE' }));
  });

  it.each([
    '<w:p/>',
    '<w:p/>' + section,
    boundary,
    section,
    boundary.replace('77777777', '00000000') + section,
    boundary.replace('w:rsidRDefault="00C55FD4"', 'w:rsidRDefault="00000000"') + section,
    boundary.replace('/>', '><w:pPr/></w:p>') + section,
    boundary.replace('/>', '><w:r><w:t>不可删除</w:t></w:r></w:p>') + section,
    boundary + boundary + section,
    section + boundary,
  ])('拒绝任意额外段落或未知边界，不擅自丢弃：%s', (suffix) => {
    expect(() => inspectHeadingOoxml(headingPackage(paragraphXml(), { suffix }))).toThrowError(
      expect.objectContaining({ code: 'UNAVAILABLE' }),
    );
  });

  it.each([
    '<w:r><w:footnoteReference w:id="1"/></w:r>',
    '<w:r><w:endnoteReference w:id="1"/></w:r>',
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r>',
    '<w:r><w:instrText> REF bookmark </w:instrText></w:r>',
    '<w:fldSimple w:instr="TOC \\o &quot;1-3&quot;"/>',
    '<w:bookmarkStart w:id="1" w:name="anchor"/>',
    '<w:bookmarkEnd w:id="1"/>',
    '<w:commentRangeStart w:id="2"/>',
    '<w:r><w:commentReference w:id="2"/></w:r>',
    '<w:sdt><w:sdtContent><w:r><w:t>控件</w:t></w:r></w:sdtContent></w:sdt>',
    '<w:ins w:id="3"><w:r><w:t>修订</w:t></w:r></w:ins>',
    '<w:del w:id="3"><w:r><w:delText>旧文</w:delText></w:r></w:del>',
    '<w:r><w:drawing/></w:r>',
    '<w:hyperlink><w:r><w:t>链接</w:t></w:r></w:hyperlink>',
  ])('不能证明复杂内容保留时先拒绝：%s', (content) => {
    expect(() => inspectHeadingOoxml(headingPackage(`<w:p>${content}</w:p>`))).toThrowError(
      expect.objectContaining({ code: 'UNAVAILABLE' }),
    );
  });

  it('仅允许标准分隔符脚尾注和无绑定的本地加载项引用闭包，原样保留并纳入指纹', () => {
    const xml = headingPackage(paragraphXml(), incidentalWordParts);
    const before = inspectHeadingOoxml(xml);
    const changed = replaceHeadingStyle(xml, heading);
    expect(inspectHeadingOoxml(changed).fingerprint).toBe(before.fingerprint);
    expect(changed).toContain('<w:continuationSeparator/>');
    expect(changed).toContain('name="state" value="retained"');
    expect(inspectHeadingOoxml(xml.replace('width="350"', 'width="351"')).fingerprint).not.toBe(
      before.fingerprint,
    );
    expect(
      inspectHeadingOoxml(xml.replace('value="retained"', 'value="changed"')).fingerprint,
    ).not.toBe(before.fingerprint);
    expect(inspectHeadingOoxml(replaceHeadingStyle(changed, before.origin)).origin).toEqual(
      before.origin,
    );
  });

  it('脚尾注分隔符显式样式的继承链也纳入保留指纹，不忽略定义变化', () => {
    const styles = defaultStyles.replace(
      '</w:styles>',
      '<w:style w:type="paragraph" w:styleId="分隔符样式"><w:name w:val="separator style"/><w:basedOn w:val="正文ID"/><w:rPr><w:color w:val="123456"/></w:rPr></w:style></w:styles>',
    );
    const xml = headingPackage(paragraphXml(), {
      ...incidentalWordParts,
      styles,
      extraParts: incidentalWordParts.extraParts.replace(
        '<w:p><w:r><w:separator/>',
        '<w:p><w:pPr><w:pStyle w:val="分隔符样式"/></w:pPr><w:r><w:separator/>',
      ),
    });
    expect(
      inspectHeadingOoxml(xml.replace('w:val="123456"', 'w:val="654321"')).fingerprint,
    ).not.toBe(inspectHeadingOoxml(xml).fingerprint);
    expect(() =>
      inspectHeadingOoxml(xml.replace('<w:color w:val="123456"/>', '<w:numPr/>')),
    ).toThrow();
  });

  it.each([
    (xml: string) => xml.replace('w:type="separator" w:id="-1"', 'w:type="normal" w:id="1"'),
    (xml: string) => xml.replace('<w:separator/>', '<w:t>实际脚注正文</w:t>'),
    (xml: string) => xml.replace('<w:separator/>', '<w:footnoteReference w:id="1"/>'),
    (xml: string) => xml.replace('<w:separator/>', '<w:bookmarkStart w:id="1" w:name="anchor"/>'),
    (xml: string) => xml.replace('<w:separator/>', '<w:fldChar w:fldCharType="begin"/>'),
    (xml: string) => xml.replace('w:type="separator" w:id="-1"', 'w:type="separator" w:id="3"'),
    (xml: string) => xml.replace('r:id="extension"', 'r:id="missing"'),
    (xml: string) =>
      xml.replace('<we:bindings/>', '<we:bindings><we:binding id="anchor"/></we:bindings>'),
    (xml: string) =>
      xml.replace(
        '<we:alternateReferences/>',
        '<we:alternateReferences><we:reference/></we:alternateReferences>',
      ),
    (xml: string) =>
      xml.replace(
        'Target="/word/webextensions/webextension.xml"',
        'Target="https://example.test/extension.xml" TargetMode="External"',
      ),
    (xml: string) =>
      xml.replace(
        'http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11',
        'urn:spoof',
      ),
    (xml: string) => xml.replace('Id="footnotes"', 'Id="footnotes" TargetMode="External"'),
    (xml: string) => xml.replace('Target="footnotes.xml"', 'Target="../footnotes.xml"'),
    (xml: string) =>
      xml.replace(
        '<rel:Relationship Id="footnotes" Type="' +
          OFFICE_REL +
          'footnotes" Target="footnotes.xml"/>',
        '',
      ),
    (xml: string) =>
      xml.replace(
        '<rel:Relationship Id="panes" Type="http://schemas.microsoft.com/office/2011/relationships/webextensiontaskpanes" Target="/word/webextensions/taskpanes.xml"/>',
        '',
      ),
  ])('拒绝实际脚尾注、未知锚点或不完整加载项闭包：%#', (change) => {
    expect(() =>
      inspectHeadingOoxml(change(headingPackage(paragraphXml(), incidentalWordParts))),
    ).toThrowError(expect.objectContaining({ code: 'UNAVAILABLE' }));
  });

  it('复杂正文只读指纹不会授权可写，仍捕获字段、锚点和附带部件变化', () => {
    const xml = headingPackage(
      '<w:p><w:r><w:t>正文</w:t><w:fldChar w:fldCharType="begin"/></w:r><w:bookmarkStart w:id="1" w:name="anchor"/></w:p>',
      incidentalWordParts,
    );
    expect(() => inspectHeadingOoxml(xml)).toThrow();
    const fingerprint = fingerprintHeadingContext(xml);
    expect(fingerprintHeadingContext(xml.replace('w:id="1"', 'w:id="2"'))).not.toBe(fingerprint);
    expect(fingerprintHeadingContext(xml.replace('width="350"', 'width="351"'))).not.toBe(
      fingerprint,
    );
    expect(() => fingerprintHeadingContext('<not-valid')).toThrow();
  });

  it('复杂上下文只统一合法 sectPr 会话属性值，不授权字段、书签或批注段落写入', () => {
    const xml = headingPackage(
      '<w:p><w:r><w:t>正文</w:t><w:fldChar w:fldCharType="begin"/></w:r><w:bookmarkStart w:id="1" w:name="anchor"/><w:commentRangeStart w:id="2"/></w:p>',
      {
        ...incidentalWordParts,
        suffix:
          '<w:sectPr w:rsidSect="12345678"><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:bottom="1440"/></w:sectPr>',
        extraParts: incidentalWordParts.extraParts + sessionSettings,
      },
    );
    const changed = xml
      .replace('w:rsidSect="12345678"', 'w:rsidSect="AbCdEf01"')
      .replace('<w:rsid w:val="12345678"/>', '<w:rsid w:val="87654321"/>');
    expect(fingerprintHeadingContext(changed)).toBe(fingerprintHeadingContext(xml));
    expect(() => inspectHeadingOoxml(changed)).toThrowError(
      expect.objectContaining({ code: 'UNAVAILABLE' }),
    );
    const renamed = changed
      .replaceAll('xmlns:w=', 'xmlns:q=')
      .replaceAll('<w:', '<q:')
      .replaceAll('</w:', '</q:')
      .replaceAll(' w:', ' q:');
    expect(fingerprintHeadingContext(renamed)).toBe(fingerprintHeadingContext(xml));
    const baseline = fingerprintHeadingContext(xml);
    for (const actualChange of [
      changed.replace('w:w="11906"', 'w:w="12240"'),
      changed.replace('w:h="16838"', 'w:h="15840"'),
      changed.replace('w:top="1440"', 'w:top="1200"'),
      changed.replace('<w:sectPr ', '<w:sectPr w:bidi="1" '),
      changed.replace('</w:sectPr>', '<w:type w:val="nextPage"/></w:sectPr>'),
      changed.replace('<w:pgSz', '<w:pgSz w:orient="landscape"'),
      changed.replace('w:fldCharType="begin"', 'w:fldCharType="end"'),
      changed.replace('w:name="anchor"', 'w:name="changed"'),
      changed.replace('w:id="1"', 'w:id="3"'),
      changed.replace('w:id="2"', 'w:id="4"'),
      changed.replace('Id="styles"', 'Id="changed-styles-relation"'),
      changed.replace('width="350"', 'width="351"'),
      changed.replace('w:percent="100"', 'w:percent="90"'),
      changed.replace(' w:rsidSect="AbCdEf01"', ''),
    ])
      expect(fingerprintHeadingContext(actualChange)).not.toBe(baseline);
  });

  it.each(['', '1234', '123456789', 'G2345678', ' 12345678', '+1234567', '1234567 '])(
    '异常 sectPr 会话值不被统一且与合法值保持冲突：%j',
    (value) => {
      const xml = headingPackage(paragraphXml(), {
        suffix: `<w:sectPr w:rsidSect="${value}"><w:pgSz w:w="11906"/></w:sectPr>`,
      });
      const baseline = fingerprintHeadingContext(xml);
      expect(
        fingerprintHeadingContext(xml.replace(`w:rsidSect="${value}"`, 'w:rsidSect="87654321"')),
      ).not.toBe(baseline);
      expect(
        fingerprintHeadingContext(
          xml.replace(`w:rsidSect="${value}"`, 'w:rsidSect="invalid-value"'),
        ),
      ).not.toBe(baseline);
    },
  );

  it.each([
    '<w:p w:rsidSect="12345678"><w:r><w:t>正文</w:t></w:r></w:p>',
    '<w:sectPr xmlns:x="urn:other" x:rsidSect="12345678"/>',
    '<w:sectPr rsidSect="12345678"/>',
    '<w:sectPr><w:pgSz w:rsidSect="12345678"/></w:sectPr>',
    '<w:fldSimple w:rsidSect="12345678" w:instr="REF anchor"/>',
  ])('其他元素或命名空间的同名属性仍参与上下文指纹：%s', (content) => {
    const xml = headingPackage(paragraphXml(), { suffix: content });
    expect(fingerprintHeadingContext(xml.replace('12345678', '87654321'))).not.toBe(
      fingerprintHeadingContext(xml),
    );
  });

  it.each([
    { name: '标准程序标识', prefix: wordApplicationPi },
    {
      name: 'XML 声明后的标准程序标识',
      prefix: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n${wordApplicationPi}`,
    },
    {
      name: 'XML 空白和成对单引号',
      prefix: "\t\r\n<?mso-application\tprogid='Word.Document' \r\n?>\n",
    },
  ])('接受包根前单个 Word PI，应用和恢复仍保留原指令：$name', ({ prefix }) => {
    const xml = headingPackage(paragraphXml('', properties, mixedRuns));
    const source = prefix + xml;
    const baseline = inspectHeadingOoxml(xml);
    const before = inspectHeadingOoxml(source, ' A & <B> \t尾\n行\n', 'Normal');
    expect(before.fingerprint).toBe(baseline.fingerprint);
    expect(before.origin).toEqual(baseline.origin);
    expect(before.styleIds).toEqual(baseline.styleIds);
    expect(fingerprintHeadingContext(source)).toBe(fingerprintHeadingContext(xml));

    const changed = replaceHeadingStyle(source, heading);
    const after = inspectHeadingOoxml(changed, ' A & <B> \t尾\n行\n', 'Heading1');
    expect(after.fingerprint).toBe(before.fingerprint);
    expect(changed).toContain('<w:pageBreakBefore/>');
    expect(changed.match(/<\?mso-application\b/gu)).toHaveLength(1);
    const programId = (value: string) =>
      Array.from(parseXml(value).childNodes).find(
        (node) => node.nodeType === 7 && node.nodeName === 'mso-application',
      )?.nodeValue;
    expect(programId(changed)).toBe(programId(source));

    const restoredXml = replaceHeadingStyle(changed, before.origin);
    const restored = inspectHeadingOoxml(restoredXml, ' A & <B> \t尾\n行\n', 'Normal');
    expect(restored.origin).toEqual(before.origin);
    expect(restored.fingerprint).toBe(before.fingerprint);
    expect(programId(restoredXml)).toBe(programId(source));
  });

  it('标准 Word PI 不会为含字段、书签和批注的复杂正文授予写入资格', () => {
    const xml = headingPackage(
      '<w:p><w:r><w:t>正文</w:t><w:fldChar w:fldCharType="begin"/></w:r><w:bookmarkStart w:id="1" w:name="anchor"/><w:commentRangeStart w:id="2"/></w:p>',
      incidentalWordParts,
    );
    const source = wordApplicationPi + xml;
    const fingerprint = fingerprintHeadingContext(source);
    expect(fingerprint).toBe(fingerprintHeadingContext(xml));
    expect(fingerprintHeadingContext(source.replace('w:id="1"', 'w:id="3"'))).not.toBe(fingerprint);
    expect(() => inspectHeadingOoxml(source)).toThrowError(
      expect.objectContaining({ code: 'UNAVAILABLE' }),
    );
    expect(() => replaceHeadingStyle(source, heading)).toThrowError(
      expect.objectContaining({ code: 'UNAVAILABLE' }),
    );
  });

  it.each([
    '<?xml-stylesheet href="untrusted.xsl"?>',
    '<?MSO-application progid="Word.Document"?>',
    '<?mso-application?>',
    '<?mso-application progid=""?>',
    '<?mso-application progid=Word.Document?>',
    '<?mso-application progid="Word.Document\'?>',
    '<?mso-application progid="Excel.Sheet"?>',
    '<?mso-application progid="Word.Document.12"?>',
    '<?mso-application progid="word.document"?>',
    '<?mso-application progid="Word.Document" extra="data"?>',
    '<?mso-application progid="Word.Document" progid="Word.Document"?>',
    '<?mso-application progid="Word.Document" trailing-data?>',
    wordApplicationPi + wordApplicationPi,
    `${wordApplicationPi}<?unsafe instruction?>`,
    `<?unsafe instruction?>${wordApplicationPi}`,
    `${wordApplicationPi}<?xml version="1.0"?>`,
    `<!DOCTYPE pkg:package [<!ENTITY test "x">]>${wordApplicationPi}`,
    `${wordApplicationPi}<!ENTITY test "x">`,
    '<?mso-application progid="Word.Document">',
  ])('三个入口均拒绝未知、异常或重复的 PI 前导：%s', (prefix) => {
    const xml = prefix + headingPackage(paragraphXml());
    expect(() => inspectHeadingOoxml(xml)).toThrowError(
      expect.objectContaining({ code: 'UNAVAILABLE' }),
    );
    expect(() => fingerprintHeadingContext(xml)).toThrowError(
      expect.objectContaining({ code: 'UNAVAILABLE' }),
    );
    expect(() => replaceHeadingStyle(xml, heading)).toThrowError(
      expect.objectContaining({ code: 'UNAVAILABLE' }),
    );
  });

  it.each([
    (xml: string) => xml.replace('<pkg:part ', `${wordApplicationPi}<pkg:part `),
    (xml: string) => xml.replace('<w:body>', `<w:body>${wordApplicationPi}`),
    (xml: string) => xml + wordApplicationPi,
  ])('标准 Word PI 也不得位于包内、正文内或包根之后：%#', (change) => {
    const xml = change(headingPackage(paragraphXml()));
    expect(() => inspectHeadingOoxml(xml)).toThrowError(
      expect.objectContaining({ code: 'UNAVAILABLE' }),
    );
    expect(() => fingerprintHeadingContext(xml)).toThrowError(
      expect.objectContaining({ code: 'UNAVAILABLE' }),
    );
    expect(() => replaceHeadingStyle(xml, heading)).toThrowError(
      expect.objectContaining({ code: 'UNAVAILABLE' }),
    );
  });

  it.each(['<w:sectPr/>', '<w:pPrChange w:id="1"/>', '<w:numPr/>', '<w:unknown/>'])(
    '拒绝危险或不支持的段落属性：%s',
    (property) => {
      expect(() => inspectHeadingOoxml(headingPackage(paragraphXml('标题', property)))).toThrow();
    },
  );

  it.each([
    '<w:spacing><w:pStyle w:val="标题一ID"/></w:spacing>',
    '<w:pStyle w:val="正文ID"><w:keepNext/></w:pStyle>',
    '<w:tabs><w:spacing w:line="240"/></w:tabs>',
    '<w:pBdr><w:tab w:pos="200"/></w:pBdr>',
    '<w:rPr><w:b><w:i/></w:b></w:rPr>',
    '<w:rPr><w:rPr/></w:rPr>',
  ])('拒绝属性名称虽已知但嵌套关系非法的 XML：%s', (property) => {
    expect(() => inspectHeadingOoxml(headingPackage(paragraphXml('标题', property)))).toThrow();
  });

  it.each([`<!DOCTYPE pkg:package [<!ENTITY test "x">]>`, '<?unsafe instruction?>'])(
    '拒绝 DTD、实体声明和处理指令',
    (prefix) => {
      expect(() => inspectHeadingOoxml(prefix + headingPackage(paragraphXml()))).toThrow();
    },
  );

  it.each([
    (xml: string) => xml.replace('</w:p>', '</w:wrong>'),
    (xml: string) => xml.replace('<w:t>', '<w:t w:val="1" w:val="2">'),
    (xml: string) => xml.replace('第一章 项目概况', '&unknown;'),
    (xml: string) => xml.replace('<w:t>', '<unknown:t>'),
    (xml: string) => xml.replace('</pkg:package>', ''),
  ])('真实 XML 解析器拒绝格式错误而不进行宽松恢复：%#', (change) => {
    expect(() => inspectHeadingOoxml(change(headingPackage(paragraphXml())))).toThrow();
  });

  it.each([
    { extraParts: part('/word/footnotes.xml', '<w:footnotes/>') },
    {
      documentRelations: `<rel:Relationships><rel:Relationship Id="x" Type="${OFFICE_REL}hyperlink" Target="https://example.test" TargetMode="External"/></rel:Relationships>`,
    },
    {
      documentRelations: `<rel:Relationships><rel:Relationship Id="x" Type="${OFFICE_REL}styles" Target="../styles.xml"/></rel:Relationships>`,
    },
    {
      documentRelations: `<rel:Relationships><rel:Relationship Id="x" Type="${OFFICE_REL}settings" Target="settings.xml"/></rel:Relationships>`,
    },
    { rootRelations: '<rel:Relationships/>' },
    { documentRelations: '<rel:Relationships/>' },
    {
      rootRelations: `<rel:Relationships><rel:Relationship Id="x" Type="${OFFICE_REL}officeDocument" Target="../document.xml"/></rel:Relationships>`,
    },
  ])('拒绝未知、外部、缺失或不明确的包关系：%j', (options) => {
    expect(() => inspectHeadingOoxml(headingPackage(paragraphXml(), options))).toThrow();
  });

  it.each([
    (xml: string) =>
      xml.replace(
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
        'application/vnd.ms-word.document.macroEnabled.main+xml',
      ),
    (xml: string) =>
      xml.replace(
        'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml',
        'application/xml',
      ),
    (xml: string) =>
      xml.replace(
        ' pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"',
        '',
      ),
  ])('拒绝缺失、错误或宏文档的包类型声明：%#', (change) => {
    expect(() => inspectHeadingOoxml(change(headingPackage(paragraphXml())))).toThrow();
  });

  it.each([
    defaultStyles.replace(
      '</w:styles>',
      '<w:style w:type="paragraph" w:styleId="正文ID"><w:name w:val="duplicate"/></w:style></w:styles>',
    ),
    defaultStyles.replace('w:default="1"', 'w:default="0"'),
    defaultStyles.replace('w:styleId="正文ID"', 'w:styleId="正文ID" w:customStyle="1"'),
    defaultStyles.replace('<w:keepNext/>', '<w:numPr/>'),
    defaultStyles.replace('<w:keepNext/>', '<w:sectPr/>'),
    defaultStyles.replace('<w:keepNext/>', '<w:pPrChange w:id="4"/>'),
    defaultStyles.replace('<w:basedOn w:val="正文ID"/>', '<w:basedOn w:val="不存在"/>'),
    defaultStyles.replace('w:default="1"', 'w:default="invalid"'),
    defaultStyles.replace('w:styleId="标题一ID"', 'w:styleId="标题一ID" w:customStyle="invalid"'),
  ])('拒绝不明确或包含危险继承格式的样式定义：%#', (styles) => {
    expect(() => inspectHeadingOoxml(headingPackage(paragraphXml(), { styles }))).toThrow();
  });

  it('缺失或自定义 heading 不被当作内置样式，也不猜测 ID', () => {
    const styles = defaultStyles.replace(
      'w:styleId="标题一ID"',
      'w:styleId="标题一ID" w:customStyle="1"',
    );
    const xml = headingPackage(paragraphXml(), { styles });
    expect(inspectHeadingOoxml(xml).styleIds.Heading1).toBeUndefined();
    expect(() => replaceHeadingStyle(xml, heading)).toThrow();
    expect(() =>
      replaceHeadingStyle(headingPackage(paragraphXml()), {
        styleId: 'Heading1',
        hadParagraphProperties: true,
      }),
    ).toThrow();
  });

  it('拒绝重复 pStyle、错误原生文本和错误原生样式', () => {
    expect(() =>
      inspectHeadingOoxml(
        headingPackage(
          paragraphXml('标题', '<w:pStyle w:val="正文ID"/><w:pStyle w:val="标题一ID"/>'),
        ),
      ),
    ).toThrow();
    const xml = headingPackage(paragraphXml());
    expect(() => inspectHeadingOoxml(xml, '其他文字')).toThrow();
    expect(() => inspectHeadingOoxml(xml, undefined, 'Heading1')).toThrow();
  });

  it('格式、样式定义和支持部分的变化会进入指纹，只有已知序列化 ID 例外', () => {
    const xml = headingPackage(paragraphXml('标题', properties));
    const fingerprint = inspectHeadingOoxml(xml).fingerprint;
    expect(
      inspectHeadingOoxml(xml.replace('w:firstLine="420"', 'w:firstLine="0"')).fingerprint,
    ).not.toBe(fingerprint);
    expect(inspectHeadingOoxml(xml.replace('w:val="24"', 'w:val="25"')).fingerprint).not.toBe(
      fingerprint,
    );
    expect(
      inspectHeadingOoxml(
        xml.replace(
          '<w:p>',
          '<w:p w:rsidR="12345678" w14:paraId="ABCDEF01" w14:textId="22222222">',
        ),
      ).fingerprint,
    ).toBe(fingerprint);
    const withSettings = headingPackage(paragraphXml(), {
      extraParts: part('/word/settings.xml', '<w:settings><w:zoom w:percent="100"/></w:settings>'),
    });
    expect(inspectHeadingOoxml(withSettings).fingerprint).not.toBe(
      inspectHeadingOoxml(withSettings.replace('percent="100"', 'percent="90"')).fingerprint,
    );
  });

  it.each(preservationFingerprints)(
    '$name 仅在指纹中将唯一空默认 zoom 与省略等同，保留原 XML 和写入载荷',
    ({ fingerprint }) => {
      const settings =
        '<w:settings><w:view w:val="web"/><w:proofState w:spelling="clean"/></w:settings>';
      const xml = headingPackage(paragraphXml(), {
        extraParts: part('/word/settings.xml', settings),
      });
      const baseline = fingerprint(xml);
      for (const zoom of [
        '<w:zoom w:percent="100"/>',
        `<q:zoom xmlns:q="${W}" q:percent="100"></q:zoom>`,
        `<zoom xmlns="${W}" w:percent="100"/>`,
      ]) {
        const current = xml.replace('<w:view', `${zoom}<w:view`);
        expect(fingerprint(current)).toBe(baseline);
        expect(inspectHeadingOoxml(current).xml).toBe(current);
        const changed = replaceHeadingStyle(current, heading);
        expect(serializeXml(parseXml(changed).getElementsByTagNameNS(W, 'settings').item(0)!)).toBe(
          serializeXml(parseXml(current).getElementsByTagNameNS(W, 'settings').item(0)!),
        );
        expect(inspectHeadingOoxml(changed).fingerprint).toBe(
          inspectHeadingOoxml(current).fingerprint,
        );
      }
      expect(fingerprint(headingPackage(paragraphXml()))).not.toBe(baseline);
    },
  );

  it.each([
    ['非默认百分比', '<w:zoom w:percent="90"/>'],
    ['零百分比', '<w:zoom w:percent="0"/>'],
    ['等值的其他词法', '<w:zoom w:percent="100.0"/>'],
    ['前置空白', '<w:zoom w:percent=" 100"/>'],
    ['缺少百分比', '<w:zoom/>'],
    ['缩放模式', '<w:zoom w:percent="100" w:val="none"/>'],
    ['未知属性', '<w:zoom w:percent="100" w:extra="1"/>'],
    ['会话形属性', '<w:zoom w:percent="100" w:rsidR="12345678"/>'],
    ['无命名空间属性', '<w:zoom percent="100"/>'],
    ['错误命名空间属性', '<w:zoom xmlns:q="urn:other" q:percent="100"/>'],
    ['错误命名空间元素', '<q:zoom xmlns:q="urn:other" w:percent="100"/>'],
    ['空白内容', '<w:zoom w:percent="100"> </w:zoom>'],
    ['文本内容', '<w:zoom w:percent="100">text</w:zoom>'],
    ['嵌套内容', '<w:zoom w:percent="100"><w:other/></w:zoom>'],
    ['嵌套位置', '<w:compat><w:zoom w:percent="100"/></w:compat>'],
    ['重复直接元素', '<w:zoom w:percent="100"/><w:zoom w:percent="100"/>'],
    ['直接及嵌套重复', '<w:zoom w:percent="100"/><w:compat><w:zoom w:percent="100"/></w:compat>'],
  ])('默认 zoom 的异常形态保持可见：%s', (_name, zoom) => {
    const xml = headingPackage(paragraphXml(), {
      extraParts: part('/word/settings.xml', '<w:settings><w:view w:val="web"/></w:settings>'),
    });
    const abnormal = xml.replace('</w:settings>', `${zoom}</w:settings>`);
    for (const { fingerprint } of preservationFingerprints)
      expect(fingerprint(abnormal)).not.toBe(fingerprint(xml));
  });

  it.each(preservationFingerprints)(
    '$name 的直接或嵌套重复 zoom 禁止部分归一，保留新增默认节点',
    ({ fingerprint }) => {
      for (const existing of [
        '<w:zoom w:percent="90"/>',
        '<w:compat><w:zoom w:percent="90"/></w:compat>',
      ]) {
        const xml = headingPackage(paragraphXml(), {
          extraParts: part('/word/settings.xml', `<w:settings>${existing}</w:settings>`),
        });
        const duplicate = xml.replace('<w:settings>', '<w:settings><w:zoom w:percent="100"/>');
        expect(fingerprint(duplicate)).not.toBe(fingerprint(xml));
      }
    },
  );

  it.each(preservationFingerprints)(
    '$name 默认 zoom 的插入不掩盖其他设置和设置属性变化',
    ({ fingerprint }) => {
      const xml = headingPackage(paragraphXml(), {
        extraParts: part(
          '/word/settings.xml',
          '<w:settings><w:view w:val="web"/><w:proofState w:spelling="clean"/></w:settings>',
        ),
      });
      const saved = xml.replace('<w:view', '<w:zoom w:percent="100"/><w:view');
      for (const changed of [
        saved.replace('w:val="web"', 'w:val="print"'),
        saved.replace('w:spelling="clean"', 'w:spelling="dirty"'),
        saved.replace('<w:settings>', '<w:settings w:extra="1">'),
      ])
        expect(fingerprint(changed)).not.toBe(fingerprint(xml));
    },
  );

  it('只读上下文不会归一错误部件、类型、包装、设置根或重复部件中的默认 zoom', () => {
    const settings = part('/word/settings.xml', '<w:settings/>');
    const xml = headingPackage(paragraphXml(), { extraParts: settings });
    const saved = xml.replace(
      '<w:settings/>',
      '<w:settings><w:zoom w:percent="100"/></w:settings>',
    );
    const malformed = [
      (value: string) => value.replace('/word/settings.xml', '/word/webSettings.xml'),
      (value: string) =>
        value.replace('pkg:name="/word/settings.xml"', 'name="/word/settings.xml"'),
      (value: string) =>
        value.replace(
          'pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"',
          'pkg:contentType="application/xml"',
        ),
      (value: string) => value.replaceAll('pkg:xmlData', 'w:xmlData'),
      (value: string) => value.replaceAll('w:settings', 'w:webSettings'),
      (value: string) => value.replaceAll('w:settings', 'rel:settings'),
      (value: string) => value.replace('<w:settings', '<w:other/><w:settings'),
      (value: string) => value.replace('</pkg:package>', `${settings}</pkg:package>`),
    ];
    for (const malform of malformed) {
      const abnormal = malform(saved);
      expect(fingerprintHeadingContext(abnormal)).not.toBe(fingerprintHeadingContext(malform(xml)));
      expect(() => inspectHeadingOoxml(abnormal)).toThrowError(
        expect.objectContaining({ code: 'UNAVAILABLE' }),
      );
    }
  });

  it.each(preservationFingerprints)(
    '$name 仅在指纹中统一合法 settings rsid 值，保留原 XML 和序列化值',
    ({ fingerprint }) => {
      const xml = headingPackage(paragraphXml(), { extraParts: sessionSettings });
      const current = xml.replace('12345678', '87654321').replace('ABCDEF01', 'fedcba98');
      expect(fingerprint(current)).toBe(fingerprint(xml));
      expect(inspectHeadingOoxml(current).xml).toBe(current);
      const changed = replaceHeadingStyle(current, heading);
      expect(changed).toContain('<w:rsidRoot w:val="00000001"/>');
      expect(changed).toContain('<w:rsid w:val="87654321"/>');
      expect(changed).toContain('<w:rsid w:val="fedcba98"/>');
      expect(changed).not.toContain('12345678');
      expect(inspectHeadingOoxml(changed).fingerprint).toBe(
        inspectHeadingOoxml(current).fingerprint,
      );
    },
  );

  it.each(preservationFingerprints)(
    '$name 接受没有 rsidRoot 的合法记录及命名空间前缀变化',
    ({ fingerprint }) => {
      const xml = headingPackage(paragraphXml(), {
        extraParts: sessionSettings.replace('<w:rsidRoot w:val="00000001"/>', ''),
      });
      const changed = xml
        .replace('12345678', '87654321')
        .replaceAll('xmlns:w=', 'xmlns:q=')
        .replaceAll('<w:', '<q:')
        .replaceAll('</w:', '</q:')
        .replaceAll(' w:', ' q:');
      expect(fingerprint(changed)).toBe(fingerprint(xml));
    },
  );

  it.each(preservationFingerprints)(
    '$name 仅归一合法会话记录的增删及顺序，保留原 XML 与写入载荷',
    ({ fingerprint }) => {
      const xml = headingPackage(paragraphXml(), { extraParts: sessionSettings });
      const baseline = fingerprint(xml);
      for (const changed of [
        xml.replace('<w:rsid w:val="ABCDEF01"/>', ''),
        xml.replace(/<w:rsid w:val="[A-F0-9]{8}"\/>/gu, ''),
        xml.replace('</w:rsids>', '<w:rsid w:val="22222222"/></w:rsids>'),
        xml.replace(
          '<w:rsid w:val="12345678"/><w:rsid w:val="ABCDEF01"/>',
          '<w:rsid w:val="ABCDEF01"/><w:rsid w:val="12345678"/>',
        ),
      ]) {
        expect(fingerprint(changed)).toBe(baseline);
        expect(inspectHeadingOoxml(changed).xml).toBe(changed);
        const serialized = replaceHeadingStyle(changed, heading);
        expect(serializeXml(parseXml(serialized).getElementsByTagNameNS(W, 'rsids').item(0)!)).toBe(
          serializeXml(parseXml(changed).getElementsByTagNameNS(W, 'rsids').item(0)!),
        );
      }
      const noRoot = xml.replace('<w:rsidRoot w:val="00000001"/>', '');
      expect(fingerprint(noRoot.replace(/<w:rsid w:val="[A-F0-9]{8}"\/>/gu, ''))).toBe(
        fingerprint(noRoot),
      );
      expect(fingerprint(noRoot.replace(/<w:rsids>.*?<\/w:rsids>/u, ''))).not.toBe(
        fingerprint(noRoot),
      );
    },
  );

  it.each(preservationFingerprints)(
    '$name 在合法会话记录增多时仍捕获根标识、组存在性、真实设置及支持部件变化',
    ({ fingerprint }) => {
      const xml = headingPackage(paragraphXml(), {
        ...incidentalWordParts,
        extraParts: incidentalWordParts.extraParts + sessionSettings,
      });
      const baseline = fingerprint(xml);
      const drift = xml
        .replace('12345678', '87654321')
        .replace('</w:rsids>', '<w:rsid w:val="22222222"/></w:rsids>');
      for (const changed of [
        drift.replace('00000001', '00000002'),
        drift.replace('<w:rsidRoot w:val="00000001"/>', ''),
        drift.replace(/<w:rsids>.*?<\/w:rsids>/u, ''),
        drift.replace('w:percent="100"', 'w:percent="90"'),
        drift.replace('w:val="15"', 'w:val="14"'),
        drift.replace('w:spelling="clean"', 'w:spelling="dirty"'),
        drift.replace('width="350"', 'width="351"'),
        drift.replace('Id="styles"', 'Id="different-style-relation"'),
        drift.replace('w:ascii="宋体"', 'w:ascii="Arial"'),
      ])
        expect(fingerprint(changed)).not.toBe(baseline);
    },
  );

  it.each([
    ['非法十六进制', '<w:rsids><w:rsid w:val="12345678Z"/></w:rsids>'],
    ['缺少值', '<w:rsids><w:rsid/><w:rsid w:val="12345678"/></w:rsids>'],
    ['额外属性', '<w:rsids><w:rsid w:val="12345678" w:extra="1"/></w:rsids>'],
    ['无命名空间的值', '<w:rsids><w:rsid val="12345678"/></w:rsids>'],
    ['未知记录', '<w:rsids><w:other/><w:rsid w:val="12345678"/></w:rsids>'],
    [
      '重复根记录',
      '<w:rsids><w:rsidRoot w:val="00000001"/><w:rsidRoot w:val="00000002"/><w:rsid w:val="12345678"/></w:rsids>',
    ],
    [
      '根记录次序错误',
      '<w:rsids><w:rsid w:val="12345678"/><w:rsidRoot w:val="00000001"/></w:rsids>',
    ],
    ['重复会话值', '<w:rsids><w:rsid w:val="12345678"/><w:rsid w:val="12345678"/></w:rsids>'],
    [
      '大小写等价重复值',
      '<w:rsids><w:rsid w:val="12345678"/><w:rsid w:val="ABCDEF01"/><w:rsid w:val="abcdef01"/></w:rsids>',
    ],
    ['嵌套内容', '<w:rsids><w:rsid w:val="12345678"><w:other/></w:rsid></w:rsids>'],
    ['非空白记录文本', '<w:rsids><w:rsid w:val="12345678">text</w:rsid></w:rsids>'],
    ['非空白容器文本', '<w:rsids>text<w:rsid w:val="12345678"/></w:rsids>'],
    ['容器额外属性', '<w:rsids w:extra="1"><w:rsid w:val="12345678"/></w:rsids>'],
    [
      '多个容器',
      '<w:rsids><w:rsid w:val="12345678"/></w:rsids><w:rsids><w:rsid w:val="00000001"/></w:rsids>',
    ],
    ['容器位置错误', '<w:compat><w:rsids><w:rsid w:val="12345678"/></w:rsids></w:compat>'],
    [
      '重复嵌套容器',
      '<w:rsids><w:rsid w:val="12345678"/></w:rsids><w:compat><w:rsids/></w:compat>',
    ],
    ['根值非法', '<w:rsids><w:rsidRoot w:val="invalid"/><w:rsid w:val="12345678"/></w:rsids>'],
  ])('异常会话集合不掩盖值漂移：%s', (_name, records) => {
    const xml = headingPackage(paragraphXml(), {
      extraParts: part('/word/settings.xml', `<w:settings>${records}</w:settings>`),
    });
    for (const { fingerprint } of preservationFingerprints) {
      expect(fingerprint(xml.replaceAll('12345678', '87654321'))).not.toBe(fingerprint(xml));
    }
  });

  it.each(preservationFingerprints)('$name 不把合法和异常会话集合视为相同', ({ fingerprint }) => {
    const xml = headingPackage(paragraphXml(), { extraParts: sessionSettings });
    const baseline = fingerprint(xml);
    for (const changed of [
      xml.replace('12345678', 'not-valid'),
      xml.replace('12345678', 'ABCDEF01'),
      xml.replace('w:val="12345678"', 'w:val="87654321" w:extra="1"'),
    ])
      expect(fingerprint(changed)).not.toBe(baseline);
  });

  it.each(preservationFingerprints)(
    '$name 不因会话记录被归一而吞掉空集合或根记录上的未知及会话形属性',
    ({ fingerprint }) => {
      for (const records of ['<w:rsids/>', '<w:rsids><w:rsidRoot w:val="00000001"/></w:rsids>']) {
        const xml = headingPackage(paragraphXml(), {
          extraParts: part('/word/settings.xml', `<w:settings>${records}</w:settings>`),
        });
        for (const changed of [
          xml.replace('<w:rsids', '<w:rsids w:extra="1"'),
          xml.replace('<w:rsids', '<w:rsids w:rsidR="12345678"'),
          xml.replace('<w:rsidRoot ', '<w:rsidRoot w:rsidR="12345678" '),
        ]) {
          if (changed !== xml) expect(fingerprint(changed)).not.toBe(fingerprint(xml));
        }
      }
    },
  );

  it.each(preservationFingerprints)(
    '$name 的会话规范化标记不与原生空值或其他非法文本碰撞',
    ({ fingerprint }) => {
      const xml = headingPackage(paragraphXml(), {
        extraParts: part(
          '/word/settings.xml',
          '<w:settings><w:rsids><w:rsid w:val="12345678"/></w:rsids></w:settings>',
        ),
      });
      const baseline = fingerprint(xml);
      for (const value of ['', ' ', 'null', 'invalid', '123456789', 'G2345678'])
        expect(fingerprint(xml.replace('12345678', value))).not.toBe(baseline);
    },
  );

  it('只读上下文不会规范化错误部件、类型、包装或重复部件中的同名记录', () => {
    const xml = headingPackage(paragraphXml(), { extraParts: sessionSettings });
    for (const abnormal of [
      xml.replace('pkg:name="/word/settings.xml"', 'pkg:name="/word/webSettings.xml"'),
      xml.replace(
        'pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"',
        'pkg:contentType="application/xml"',
      ),
      xml
        .replace('<w:settings>', '<w:settings><w:other/>')
        .replace('</w:settings>', '</w:settings><w:other/>'),
      xml.replace('</pkg:package>', `${sessionSettings}</pkg:package>`),
    ]) {
      const changed = abnormal.replaceAll('12345678', '87654321');
      expect(fingerprintHeadingContext(changed)).not.toBe(fingerprintHeadingContext(abnormal));
      expect(() => inspectHeadingOoxml(abnormal)).toThrowError(
        expect.objectContaining({ code: 'UNAVAILABLE' }),
      );
    }
  });

  it.each(['trackRevisions', 'documentProtection', 'writeProtection'])(
    '不修改任何修订或保护设置：%s',
    (name) => {
      const xml = headingPackage(paragraphXml(), {
        extraParts: part('/word/settings.xml', `<w:settings><w:${name}/></w:settings>`),
      });
      expect(() => inspectHeadingOoxml(xml)).toThrow();
    },
  );

  it('限制 XML 体积，并在缺少浏览器 XML 能力时拒绝', () => {
    expect(() =>
      inspectHeadingOoxml(headingPackage(paragraphXml('字'.repeat(1_000_001)))),
    ).toThrow();
    vi.stubGlobal('DOMParser', undefined);
    expect(() => inspectHeadingOoxml(headingPackage(paragraphXml()))).toThrow();
  });

  it('限制深层 XML，避免不受控递归', () => {
    const styles = defaultStyles.replace(
      '</w:styles>',
      `<w:latentStyles>${'<w:test>'.repeat(100)}${'</w:test>'.repeat(100)}</w:latentStyles></w:styles>`,
    );
    expect(() => inspectHeadingOoxml(headingPackage(paragraphXml(), { styles }))).toThrowError(
      expect.objectContaining({ code: 'UNAVAILABLE' }),
    );
  });
});
