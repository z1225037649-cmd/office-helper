import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import {
  boundary,
  headingPackage,
  installXmlDom,
  incidentalWordParts,
  OFFICE_REL,
  part,
  REL,
  section,
  StrictXmlParser,
  W,
} from './heading-ooxml.test-support';
import { indexWordTemplateBody, indexWordTemplateSpacing } from './template-native-spacing';
import { planTemplateParagraphOoxml } from './template-ooxml';

const plain = '<w:p w14:paraId="11111111"><w:r><w:t>Other</w:t></w:r></w:p>';
const spacing = '<w:spacing w:before="60" w:line="520" w:lineRule="exact"/>';
const subject =
  '<w:p w14:paraId="32A4C619" w14:textId="77777777" w:rsidR="00112233" w:rsidRDefault="00112233">' +
  `<w:pPr>${spacing}<w:jc w:val="left"/></w:pPr>` +
  '<w:r><w:rPr><w:spacing w:val="-8"/></w:rPr><w:t xml:space="preserve">甲 &amp; </w:t></w:r><w:r><w:t>乙😀</w:t></w:r></w:p>';
const text = '甲 & 乙😀';
const expected = {
  status: 'known',
  value: { mode: 'exact', unit: 'pt', value: 26 },
  directOrigin: 'captured',
};
const wrap = (paragraph: string, suffix = section) => headingPackage(paragraph, { suffix });
const proved = (body: string, whole = body, getter: number | null = 26, nativeText = text) =>
  indexWordTemplateSpacing(body, 1)?.(0, whole, nativeText, getter);

beforeEach(installXmlDom);
afterEach(() => {
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

describe('Word custom XML properties in a Flat OPC snapshot', () => {
  const custom = part(
    '/customXml/itemProps1.xml',
    '<ds:datastoreItem xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml" ds:itemID="{B1977F7D-205B-4081-913C-38D41E755F92}"/>',
    'application/vnd.openxmlformats-officedocument.customXmlProperties+xml',
  ).replace('<pkg:xmlData>', '<pkg:xmlData pkg:originalXmlStandalone="no">');
  const withPart = (extraParts: string) => headingPackage(subject, { suffix: section, extraParts });

  it.each(['yes', 'no'])('retains evidence with a standalone declaration of %s', (value) => {
    const body = withPart(custom.replace('"no"', `"${value}"`));
    expect(proved(body, wrap(subject))).toEqual(expected);
    expect(proved(wrap(subject), body)).toEqual(expected);
  });
  it.each([
    ['itemProps1', 'item1'],
    ['itemProps1', 'itemProps01'],
    ['customXmlProperties+xml', 'xml'],
    ['2006/customXml', '2006/other'],
    ['ds:datastoreItem', 'ds:schemaRefs'],
    ['pkg:originalXmlStandalone', 'originalXmlStandalone'],
    ['pkg:originalXmlStandalone', 'w:originalXmlStandalone'],
    ['"no"', '"false"'],
    ['"no"', '"no" pkg:other="x"'],
  ])('rejects a declaration changed from %s to %s', (from, to) => {
    const changed = custom.replace(from, to);
    expect(changed).not.toBe(custom);
    expect(indexWordTemplateBody(withPart(changed), 1)).toBeUndefined();
  });
  it('does not allow the metadata declaration on the main document', () => {
    const changed = wrap(subject).replace(
      '<pkg:xmlData><w:document>',
      '<pkg:xmlData pkg:originalXmlStandalone="no"><w:document>',
    );
    expect(indexWordTemplateBody(changed, 1)).toBeUndefined();
  });
});

describe('Word section relationship evidence', () => {
  const roles = [
    ['header', 'even', 'header1'],
    ['header', 'default', 'header2'],
    ['footer', 'even', 'footer1'],
    ['footer', 'default', 'footer2'],
    ['header', 'first', 'header3'],
    ['footer', 'first', 'footer3'],
  ] as const;
  const suffix =
    `<w:sectPr xmlns:r="${OFFICE_REL.slice(0, -1)}">` +
    roles
      .map(([kind, role], i) => `<w:${kind}Reference r:id="rId${i + 7}" w:type="${role}"/>`)
      .join('') +
    '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="2098" w:right="1474" w:bottom="1985" w:left="1588" w:header="567" w:footer="1644" w:gutter="0"/>' +
    '<w:pgNumType w:fmt="numberInDash" w:start="1"/><w:cols w:space="720"/><w:docGrid w:type="lines" w:linePitch="312"/></w:sectPr>';
  const documentRelations =
    '<rel:Relationships>' +
    `<rel:Relationship Id="custom" Target="../customXml/item1.xml" Type="${OFFICE_REL}customXml"/>` +
    roles
      .map(
        ([kind, , name], i) =>
          `<rel:Relationship Id="rId${i + 7}" Target="${i % 2 ? '/word/' : ''}${name}.xml" Type="${OFFICE_REL}${kind}"/>`,
      )
      .reverse()
      .join('') +
    '</rel:Relationships>';
  const extraParts = roles
    .map(([kind, , name]) =>
      part(
        `/word/${name}.xml`,
        kind === 'header'
          ? '<w:hdr><w:p/></w:hdr>'
          : '<w:ftr><w:p><w:r><w:instrText> PAGE </w:instrText></w:r></w:p></w:ftr>',
        `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml`,
      ),
    )
    .join('');
  const body = headingPackage(subject, { suffix, documentRelations, extraParts });
  const margins = {
    marginTop: 2098,
    marginRight: 1474,
    marginBottom: 1985,
    marginLeft: 1588,
    headerDistance: 567,
    footerDistance: 1644,
  };

  it('resolves interleaved roles by relationship ID, including absolute and relative internal targets', () => {
    expect(indexWordTemplateBody(body, 1)?.sectionTwips).toEqual(margins);
    const renamed = body
      .replace('Target="footer1.xml"', 'Target="/word/footer2.xml" TargetMode="Internal"')
      .replace('Target="/word/footer2.xml" Type=', 'Target="footer1.xml" Type=');
    expect(indexWordTemplateBody(renamed, 1)?.sectionTwips).toEqual(margins);
  });

  it.each([
    ['missing relationship part', '/word/_rels/document.xml.rels', '/word/_rels/other.xml.rels'],
    ['missing relationship', 'Id="rId9"', 'Id="other"'],
    ['duplicate ID', 'Id="custom"', 'Id="rId9"'],
    ['wrong type', `${OFFICE_REL}footer"`, `${OFFICE_REL}header"`],
    ['external mode', 'Id="rId9"', 'Id="rId9" TargetMode="External"'],
    ['external URL', 'Target="footer1.xml"', 'Target="https://example.org/footer1.xml"'],
    ['path traversal', 'Target="footer1.xml"', 'Target="../word/footer1.xml"'],
    ['shared target', 'Target="footer1.xml"', 'Target="footer2.xml"'],
    ['wrong target kind', 'Target="footer1.xml"', 'Target="header1.xml"'],
    ['missing part', 'Target="footer1.xml"', 'Target="footer8.xml"'],
    ['wrong part type', 'wordprocessingml.footer+xml', 'wordprocessingml.header+xml'],
    ['wrong part root', '<w:hdr><w:p/></w:hdr>', '<w:ftr><w:p/></w:ftr>'],
    ['wrong ID namespace', `xmlns:r="${OFFICE_REL.slice(0, -1)}"`, 'xmlns:r="urn:wrong"'],
  ])('drops only the six section observations for %s', (_label, from, to) => {
    const changed = body.replace(from, to);
    expect(changed).not.toBe(body);
    const indexed = indexWordTemplateBody(changed, 1);
    expect(indexed?.sectionTwips).toBeUndefined();
    expect(
      indexed?.readParagraph?.(0, wrap(subject), text, { lineSpacing: 26 })?.lineSpacing,
    ).toEqual(expected);
  });
});

describe('bookmarked text in read-only paragraph evidence', () => {
  const start = '<w:bookmarkStart w:id="2" w:name="_Hlk85444047"/>';
  const end = '<w:bookmarkEnd w:id="2"/>';
  const run = '<w:r><w:t>乙😀</w:t></w:r>';
  const marked = subject.replace(run, start + run + end);
  it('retains exact bookmarks in the comparison without making them writable', () => {
    const body = wrap(marked);
    expect(proved(body, wrap(marked, boundary + section))).toEqual(expected);
    for (const other of [
      subject,
      marked.replace('_Hlk85444047', 'other'),
      marked.replaceAll('w:id="2"', 'w:id="3"'),
      marked.replace(start, '').replace('</w:pPr>', '</w:pPr>' + start),
      marked.replace(run, '<w:r><w:t>乙</w:t></w:r><w:r><w:t>😀</w:t></w:r>'),
    ])
      expect(proved(body, wrap(other))).toBeUndefined();
    const fragment = marked.replace(
      '<w:p ',
      `<w:p xmlns:w="${W}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" `,
    );
    expect(() => planTemplateParagraphOoxml(fragment, { alignment: 'center' })).toThrow(/Complex/u);
  });
  it.each([
    marked.replace(start, ''),
    marked.replace(end, ''),
    marked.replace(end, end.replace('2', '1')),
    marked.replaceAll('w:id="2"', 'w:id="02"'),
    marked.replace('_Hlk85444047', 'bad name'),
    marked.replace(start, start.replace('/>', ' w:colFirst="1"/>')),
    marked.replace(start, start.replace('w:id', 'w14:id')),
    marked.replace(start, start + start).replace(end, end + end),
    marked.replace(
      run,
      start.replace('2', '3').replace('_Hlk85444047', 'second') + run + end.replace('2', '3'),
    ),
    marked.replace(end, '').replace(start, start + end),
    marked.replace(start, '').replace('<w:pPr>', start + '<w:pPr>'),
  ])('does not accept a malformed range even if both fragments match %#', (xml) => {
    expect(proved(wrap(xml))).toBeUndefined();
  });
  it('checks ID and name uniqueness across the body without dropping unrelated paragraphs', () => {
    const other = marked.replace('32A4C619', '11111111');
    for (const repeated of [
      other.replace('_Hlk85444047', 'other'),
      other.replaceAll('w:id="2"', 'w:id="5"'),
    ]) {
      const clean = subject.replace('32A4C619', '22222222');
      const read = indexWordTemplateSpacing(wrap(marked + repeated + clean), 3)!;
      expect(read(0, wrap(marked), text, 26)).toBeUndefined();
      expect(read(1, wrap(repeated), text, 26)).toBeUndefined();
      expect(read(2, wrap(clean), text, 26)).toEqual(expected);
    }
  });
});

describe('read-only fixed spacing corroboration', () => {
  it('compares a single indexed body paragraph with the whole range, including all run properties, IDs and decoded text', () => {
    const read = indexWordTemplateSpacing(wrap(plain + subject), 2)!;
    const whole = wrap(subject, boundary + section);
    expect(read(1, whole, text, 26)).toEqual(expected);
    expect(read(1, wrap(subject, ''), `${text}\r`, 26)).toEqual(expected);
    expect(read(0, whole, text, 26)).toBeUndefined();
    expect(read(2, whole, text, 26)).toBeUndefined();
    expect(read(1, whole.replace('32A4C619', '00A4C619'), text, 26)).toBeUndefined();
    expect(read(1, whole.replace('w:val="-8"', 'w:val="-9"'), text, 26)).toBeUndefined();
    expect(read(1, whole.replace('乙', '丙'), text, 26)).toBeUndefined();
    expect(read(1, whole.replace('w:line="520"', 'w:line="540"'), text, 26)).toBeUndefined();
    expect(read(1, whole.replace('exact', 'atLeast'), text, 26)).toBeUndefined();
    expect(
      read(
        1,
        whole.replace('w:line="520" w:lineRule="exact"', 'w:lineRule="exact" w:line="520"'),
        text,
        26,
      ),
    ).toEqual(expected);
  });
  it('rejects an extra Whole terminator bearing the ID of another real body paragraph', () => {
    const read = indexWordTemplateSpacing(wrap(plain + subject), 2)!;
    expect(
      read(1, wrap(subject, boundary.replace('0B2BFB33', '11111111') + section), text, 26),
    ).toBeUndefined();
  });
  it('parses the body package once and skips ranges without a matching body candidate', () => {
    const parse = vi.spyOn(StrictXmlParser.prototype, 'parseFromString');
    const body = wrap(plain + subject);
    const read = indexWordTemplateSpacing(body, 2)!;
    expect(read(0, wrap(plain), 'Other', 26)).toBeUndefined();
    expect(read(1, wrap(subject), text, 27)).toBeUndefined();
    expect(read(1, wrap(subject), text, 26)).toEqual(expected);
    expect(
      parse.mock.calls
        .filter(([source]) => source.includes('<pkg:package'))
        .map(([source]) => source),
    ).toEqual([body, wrap(subject)]);
  });
  it('accepts the Word declaration, padded parts, default namespace links and unrelated Word parts', () => {
    const preamble =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<?mso-application progid="Word.Document"?>\r\n';
    const rootRelations = `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${OFFICE_REL}officeDocument" Target="word/document.xml"/></Relationships>`;
    const body =
      preamble +
      headingPackage(subject, {
        rootRelations,
        suffix: boundary + section,
        extraParts: part('/word/header1.xml', `<w:hdr>${plain}</w:hdr>`),
      }).replace('pkg:name="/_rels/.rels"', 'pkg:name="/_rels/.rels" pkg:padding="512"');
    expect(proved(body, wrap(subject))).toEqual(expected);
    expect(proved(headingPackage(subject, incidentalWordParts), wrap(subject))).toEqual(expected);
  });
  it.each([
    [1, 0.05],
    [521, 26.05],
    [31680, 1584],
  ])('requires exact round trips from %i twips to %f pt', (line, points) => {
    const xml = wrap(subject.replace('520', String(line)));
    expect(proved(xml, xml, points)).toEqual({
      ...expected,
      value: { ...expected.value, value: points },
    });
  });
  it.each([null, 0, -0, -26, 26.00000001, 25.99999999, Number.NaN, Infinity, 1584.05])(
    'does not round or coerce the getter %s',
    (points) => {
      const xml = wrap(subject);
      expect(proved(xml, xml, points)).toBeUndefined();
    },
  );
  it.each(['', `${text}\r\r`, `${text}\n`, `${text} `, '甲 & 乙', '甲 &amp; 乙😀'])(
    'requires native paragraph text %j to match exactly',
    (nativeText) => {
      const xml = wrap(subject);
      expect(proved(xml, xml, 26, nativeText)).toBeUndefined();
    },
  );
  it.each([
    ['run only', subject.replace(spacing, '')],
    ['no line', subject.replace('w:line="520"', '')],
    ['inherited rule', subject.replace('w:lineRule="exact"', '')],
    ['auto', subject.replace('exact', 'auto')],
    ['minimum', subject.replace('exact', 'atLeast')],
    ['noncanonical twips', subject.replace('520', '0520')],
    ['decimal twips', subject.replace('520', '520.0')],
    ['negative twips', subject.replace('520', '-520')],
    ['unknown before value', subject.replace('w:before="60"', 'w:before="-60"')],
    ['duplicate spacing', subject.replace(spacing, spacing + spacing)],
    ['duplicate pPr', subject.replace('<w:pPr>', `<w:pPr>${spacing}</w:pPr><w:pPr>`)],
    ['out of order', subject.replace(spacing, '').replace('</w:pPr>', `${spacing}</w:pPr>`)],
    [
      'run-level false spacing',
      subject.replace(spacing, '').replace('<w:spacing w:val="-8"/>', spacing),
    ],
    ['other namespace', subject.replace('w:line="520"', 'w14:line="520"')],
    ['shadow attribute', subject.replace('w:line="520"', 'w:line="520" w14:line="520"')],
    ['unqualified rule', subject.replace('w:lineRule', 'lineRule')],
    [
      'conflicting namespace alias',
      subject.replace('w:line="520"', `xmlns:m="${W}" w:line="520" m:line="520"`),
    ],
    ['tracked pPr', subject.replace('</w:pPr>', '<w:pPrChange/></w:pPr>')],
    ['tracked run', subject.replace('</w:p>', '<w:del/></w:p>')],
    ['list', subject.replace(spacing, `<w:numPr/>${spacing}`)],
    ['bookmark', subject.replace('</w:p>', '<w:bookmarkStart w:id="1"/></w:p>')],
    ['field', subject.replace('</w:p>', '<w:fldSimple/></w:p>')],
    ['tab', subject.replace('</w:t>', '</w:t><w:tab/>')],
    ['break', subject.replace('</w:t>', '</w:t><w:br/>')],
    ['bad ID', subject.replace('32A4C619', 'XYZ')],
    ['duplicate ID', subject + subject],
    ['bad boundary', subject + boundary.replace('77777777', '77777776')],
    ['extra boundary', subject + boundary + boundary],
    ['boundary reused ID', subject + boundary.replace('0B2BFB33', '32A4C619')],
    ['empty extra paragraph', subject + '<w:p w14:paraId="11112222"/>'],
    ['second paragraph', subject + plain],
    ['carrier with text', subject + boundary.replace('/>', '><w:r/></w:p>')],
    ['nested section', subject.replace('</w:pPr>', '<w:sectPr/></w:pPr>')],
    ['table', `<w:tbl><w:tr><w:tc>${subject}</w:tc></w:tr></w:tbl>`],
    ['content control', `<w:sdt><w:sdtContent>${subject}</w:sdtContent></w:sdt>`],
  ])('declines %s even if both packages agree', (_, p) => {
    expect(proved(wrap(p))).toBeUndefined();
  });
  it('requires the body collection count and unique IDs even when two paragraphs have identical text', () => {
    const twin = subject.replace('32A4C619', '22A4C619');
    expect(
      indexWordTemplateSpacing(wrap(subject + twin), 2)?.(1, wrap(subject), text, 26),
    ).toBeUndefined();
    expect(
      indexWordTemplateSpacing(wrap(subject + subject.replace('32A4C619', '32a4c619')), 2),
    ).toBeUndefined();
    expect(indexWordTemplateSpacing(wrap(subject), 2)).toBeUndefined();
    expect(indexWordTemplateSpacing(wrap(subject + boundary, ''), 1)).toBeUndefined();
    expect(indexWordTemplateSpacing(wrap(subject + plain), 1)).toBeUndefined();
  });
  it('supports an imported paragraph without paraId only when the indexed text is unique and both fragments agree', () => {
    const imported = subject.replace('w14:paraId="32A4C619"', '');
    expect(
      indexWordTemplateSpacing(wrap(plain + imported), 2)?.(1, wrap(imported), text, 26),
    ).toEqual(expected);
    expect(
      indexWordTemplateSpacing(wrap(plain + imported), 2)?.(0, wrap(imported), text, 26),
    ).toBeUndefined();
    expect(
      indexWordTemplateSpacing(wrap(imported + subject), 2)?.(0, wrap(imported), text, 26),
    ).toBeUndefined();
    expect(
      indexWordTemplateSpacing(wrap(imported + imported), 2)?.(1, wrap(imported), text, 26),
    ).toBeUndefined();
    expect(proved(wrap(imported), wrap(subject))).toBeUndefined();
  });
  it('never infers a direct property from styles, headers, or a different body paragraph', () => {
    const body = headingPackage(plain, {
      styles: `<w:styles><w:style><w:pPr>${spacing}</w:pPr></w:style></w:styles>`,
      extraParts: part('/word/header1.xml', `<w:hdr>${subject}</w:hdr>`),
    });
    expect(proved(body, wrap(subject))).toBeUndefined();
    expect(proved(wrap(subject), body)).toBeUndefined();
  });
});

describe('unusable Flat OPC evidence', () => {
  const valid = wrap(subject);
  const duplicate = valid.match(
    /<pkg:part pkg:name="\/word\/document\.xml"[\s\S]*?<\/pkg:part>/u,
  )![0];
  it.each([
    ['fragment', subject],
    ['bare document', `<w:document xmlns:w="${W}"><w:body>${subject}</w:body></w:document>`],
    ['truncated', valid.slice(0, -5)],
    ['second root', valid + valid],
    ['wrong relationship', valid.replace('Target="word/document.xml"', 'Target="word/styles.xml"')],
    ['wrong document type', valid.replace('document.main+xml', 'styles+xml')],
    ['duplicate main', valid.replace(duplicate, duplicate + duplicate)],
    [
      'alternate main',
      valid.replace(duplicate, duplicate + duplicate.replace('document.xml', 'other.xml')),
    ],
    ['relative path', valid.replace('/word/document.xml', '/word/../word/document.xml')],
    [
      'ambiguous relationship',
      valid.replace(
        '</rel:Relationships>',
        `<rel:Relationship Id="other" Type="${OFFICE_REL}officeDocument" Target="word/document.xml"/></rel:Relationships>`,
      ),
    ],
    [
      'external relationship',
      valid.replace(
        'Target="word/document.xml"',
        'Target="word/document.xml" TargetMode="External"',
      ),
    ],
    [
      'invalid compatibility context',
      valid.replace(
        '<w:document>',
        '<w:document xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w">',
      ),
    ],
    [
      'undeclared compatibility prefix',
      valid.replace(
        '<w:document>',
        '<w:document xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="missing">',
      ),
    ],
    ['wrong namespace', valid.replace(W, 'urn:unrecognized')],
    ['invalid section topology', valid.replace('</w:body>', section + '</w:body>')],
    ['duplicate body', valid.replace('</w:body>', '</w:body><w:body/>')],
    [
      'non-direct body',
      valid.replace('<w:body>', '<w:sdt><w:body>').replace('</w:body>', '</w:body></w:sdt>'),
    ],
    ['unexpected paragraph outside body', valid.replace('</w:document>', plain + '</w:document>')],
    ['processing instruction', '<?test?>' + valid],
    ['comment', valid.replace('<w:body>', '<w:body><!--hidden-->')],
    ['DTD', '<!DOCTYPE pkg:package [<!ENTITY x "520">]>' + valid.replace('520', '&x;')],
    ['unpaired surrogate', valid.replace('乙', '\ud800')],
    ['invalid character reference', valid.replace('乙', '&#0;')],
    ['parser error', valid.replace('<w:styles>', '<w:styles><w:parsererror/>')],
    [
      'over depth',
      valid.replace('<w:styles>', '<w:styles>' + '<w:a>'.repeat(33) + '</w:a>'.repeat(33)),
    ],
    ['over budget', valid + ' '.repeat(1_000_000)],
  ])('fails closed for %s on either read', (_, xml) => {
    expect(proved(xml, valid)).toBeUndefined();
    expect(proved(valid, xml)).toBeUndefined();
  });
  it('isolates the XML parser when unavailable or throwing', () => {
    vi.stubGlobal('DOMParser', undefined);
    expect(proved(valid)).toBeUndefined();
    vi.stubGlobal(
      'DOMParser',
      class {
        parseFromString() {
          throw new Error('private data');
        }
      },
    );
    expect(proved(valid)).toBeUndefined();
    installXmlDom();
    vi.stubGlobal('XMLSerializer', undefined);
    expect(proved(valid)).toBeUndefined();
  });
});
