import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { DOMParser as XmlParser } from '@xmldom/xmldom';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import {
  applyDocxTemplate,
  cancelDocxTemplate,
  docxTemplateLimits,
  extractDocxTemplateStyles,
  inspectDocxTemplateSource,
  prepareDocxTemplate,
  restoreDocxTemplate,
  verifyDocxTemplateOutput,
  type DocxTemplateBinding,
  type DocxTemplateInspection,
} from './docx';
import { genericReportRequestProfile } from './generic-profile';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const MAIN = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

class StrictXmlParser {
  parseFromString(source: string, mime = 'application/xml'): Document {
    const fail = (message: string) => {
      throw new Error(message);
    };
    return new XmlParser({
      errorHandler: { warning: fail, error: fail, fatalError: fail },
    }).parseFromString(source, mime);
  }
}

beforeEach(() => vi.stubGlobal('DOMParser', StrictXmlParser));
afterEach(() => vi.unstubAllGlobals());

async function zipFixture(
  body = '<w:p><w:r><w:t>测试报告标题</w:t></w:r></w:p><w:p><w:r><w:t>普通正文</w:t></w:r></w:p><w:sectPr/>',
  extra: Record<string, string | Uint8Array> = {},
): Promise<Uint8Array> {
  const zip = new JSZip();
  const parts = {
    '[Content_Types].xml': `<Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${MAIN}"/></Types>`,
    '_rels/.rels': `<Relationships xmlns="${REL}"><Relationship Id="main" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
    'word/document.xml': `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="${W}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>${body}</w:body></w:document>`,
    'word/styles.xml': `<w:styles xmlns:w="${W}"><w:style w:styleId="Sentinel"><w:name w:val="保留样式"/></w:style></w:styles>`,
    ...extra,
  };
  for (const [name, content] of Object.entries(parts))
    zip.file(name, content, { createFolders: false });
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

function choices(
  inspection: DocxTemplateInspection,
  selected: Record<string, string> = {},
): DocxTemplateBinding[] {
  return [...inspection.paragraphs, ...inspection.sections].map((item) => ({
    kind: item.kind,
    index: item.index,
    expectedSha256: item.sha256,
    role: selected[`${item.kind}:${item.index}`] ?? 'preserve',
  }));
}

async function mainXml(bytes: Uint8Array): Promise<string> {
  return (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
}

async function replacePart(bytes: Uint8Array, name: string, value: string): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  zip.file(name, value, { createFolders: false });
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

async function prepared(
  bytes: Uint8Array,
  roles: Record<string, string> = {
    'paragraph:0': 'title',
    'paragraph:1': 'body',
    'section:0': 'document-section',
  },
) {
  const inspection = await inspectDocxTemplateSource(bytes);
  const plan = await prepareDocxTemplate(
    bytes,
    genericReportRequestProfile,
    choices(inspection, roles),
  );
  return { inspection, plan };
}

describe('isolated DOCX template file workflow', () => {
  it('inspects all locations without inferring any roles or claiming native/font validation', async () => {
    const bytes = await zipFixture();
    const before = new Uint8Array(bytes);
    const inspection = await inspectDocxTemplateSource(bytes);
    expect(inspection).toMatchObject({
      type: 'docx-template-file-inspection',
      sourceBytes: bytes.length,
      partCount: 4,
      nativeVerified: false,
      fontAvailabilityVerified: false,
    });
    expect(inspection.sourceSha256).toMatch(/^[a-f\d]{64}$/u);
    expect(inspection.paragraphs).toHaveLength(2);
    expect(inspection.sections).toHaveLength(1);
    expect(inspection.paragraphs[0]).toMatchObject({
      kind: 'paragraph',
      index: 0,
      text: '测试报告标题',
      writable: true,
    });
    expect(inspection.paragraphs[0]).not.toHaveProperty('role');
    expect(bytes).toEqual(before);
  });

  it('extracts only matching, explicit direct XML formatting for confirmed roles', async () => {
    const body = `<w:p><w:pPr><w:spacing w:line="360" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:eastAsia="宋体" w:ascii="Arial" w:hAnsi="Arial" w:cs="Traditional Arabic"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr><w:t>范文标题</w:t></w:r></w:p><w:sectPr><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr>`;
    const bytes = await zipFixture(body);
    const inspection = await inspectDocxTemplateSource(bytes);
    const extraction = await extractDocxTemplateStyles(
      bytes,
      choices(inspection, { 'paragraph:0': 'title', 'section:0': 'document-section' }),
    );

    expect(extraction).toEqual({
      styles: [
        {
          kind: 'paragraph',
          role: 'title',
          properties: {
            fontEastAsia: '宋体',
            fontLatin: 'Arial',
            fontComplexScript: 'Traditional Arabic',
            fontSize: { unit: 'pt', value: 12 },
            lineSpacing: { mode: 'multiple', value: 1.5 },
            alignment: 'center',
          },
        },
        {
          kind: 'section',
          role: 'document-section',
          properties: {
            marginTop: { unit: 'pt', value: 72 },
            marginRight: { unit: 'pt', value: 72 },
            marginBottom: { unit: 'pt', value: 72 },
            marginLeft: { unit: 'pt', value: 72 },
            headerDistance: { unit: 'pt', value: 36 },
            footerDistance: { unit: 'pt', value: 36 },
          },
        },
      ],
      unresolvedFields: [],
      representation: 'direct-xml-only',
    });
  });

  it('leaves inherited and inconsistent properties unresolved across same-role samples', async () => {
    const body =
      '<w:p><w:r><w:rPr><w:rFonts w:eastAsia="宋体"/></w:rPr><w:t>样例一</w:t></w:r></w:p><w:p><w:r><w:t>样例二</w:t></w:r></w:p><w:sectPr/>';
    const bytes = await zipFixture(body);
    const inspection = await inspectDocxTemplateSource(bytes);
    const extraction = await extractDocxTemplateStyles(
      bytes,
      choices(inspection, { 'paragraph:0': 'body', 'paragraph:1': 'body' }),
    );

    expect(extraction.styles).toEqual([]);
    expect(extraction.unresolvedFields).toContain(
      'body：fontEastAsia未显式设置、无法表示或在示例位置间不一致',
    );
    expect(extraction.unresolvedFields).toContain(
      'body：fontComplexScript未显式设置、无法表示或在示例位置间不一致',
    );
    expect(extraction.unresolvedFields).toContain(
      'body：lineSpacing未显式设置、无法表示或在示例位置间不一致',
    );
    expect(extraction.unresolvedFields).toContain(
      'body：alignment未显式设置、无法表示或在示例位置间不一致',
    );
  });

  it('previews direct representations, binds source/template hashes, then verifies each output part', async () => {
    const bytes = await zipFixture();
    const { plan } = await prepared(bytes);
    expect(plan).toMatchObject({
      templateId: 'generic-zh-report-request-v1',
      templateVersion: '1.0.0',
      nativeVerified: false,
      previewRepresentation: 'direct-xml-not-effective-formatting',
    });
    expect(plan.templateSha256).toMatch(/^[a-f\d]{64}$/u);
    expect(plan.changes).toHaveLength(13);
    expect(plan.changes.find((change) => change.property === 'alignment')).toMatchObject({
      before: ['(继承或未显式设置)'],
      target: 'center',
    });
    const { bytes: output, receipt } = await applyDocxTemplate(bytes, plan);
    const xml = await mainXml(output);
    expect(xml).toContain('<w:spacing w:line="660" w:lineRule="exact"/><w:jc w:val="center"/>');
    expect(xml).toContain(
      '<w:rFonts w:eastAsia="方正小标宋简体"/><w:sz w:val="44"/><w:szCs w:val="44"/>',
    );
    expect(xml).toContain(
      '<w:rFonts w:eastAsia="仿宋_GB2312"/><w:sz w:val="32"/><w:szCs w:val="32"/>',
    );
    expect(xml).toContain(
      '<w:pgMar w:top="2098" w:right="1474" w:bottom="1985" w:left="1588" w:header="567" w:footer="1644"/>',
    );
    expect(receipt).toMatchObject({
      nativeVerified: false,
      restoration: 'original-file-bytes-only',
      unchangedPartCount: 3,
    });
    expect(await verifyDocxTemplateOutput(plan, bytes, output)).toEqual({
      unchangedPartCount: 3,
      nativeVerified: false,
    });
    const sourceZip = await JSZip.loadAsync(bytes);
    const targetZip = await JSZip.loadAsync(output);
    for (const name of Object.keys(sourceZip.files).filter((name) => name !== 'word/document.xml'))
      expect(await targetZip.file(name)!.async('uint8array')).toEqual(
        await sourceZip.file(name)!.async('uint8array'),
      );
  });

  it('writes only an explicit complex-script font mapping and restores the original package bytes', async () => {
    const bytes = await zipFixture(
      '<w:p><w:r><w:rPr><w:rFonts w:cs="Original Complex" w:cstheme="minorBidi"/></w:rPr><w:t>复杂文字</w:t></w:r></w:p><w:sectPr/>',
    );
    const profile = structuredClone(genericReportRequestProfile);
    const titleRule = profile.specification.rules.find(
      (rule) => rule.kind === 'paragraph' && rule.role === 'title',
    );
    if (!titleRule || titleRule.kind !== 'paragraph') throw new Error('Missing title rule');
    titleRule.properties.fontComplexScript = 'Target Complex';

    const inspection = await inspectDocxTemplateSource(bytes);
    const plan = await prepareDocxTemplate(
      bytes,
      profile,
      choices(inspection, { 'paragraph:0': 'title', 'section:0': 'document-section' }),
    );
    expect(plan.changes.find((change) => change.property === 'fontComplexScript')).toMatchObject({
      before: ['<w:rFonts w:cs="Original Complex" w:cstheme="minorBidi"/>'],
      target: 'Target Complex',
    });

    const { bytes: output, receipt } = await applyDocxTemplate(bytes, plan);
    const xml = await mainXml(output);
    expect(xml).toContain('w:cs="Target Complex"');
    expect(xml).not.toContain('w:cstheme');
    expect(await restoreDocxTemplate(output, receipt)).toEqual(bytes);
  });

  it('preserves exact raw XML outside requested attributes, including unusual quoting and whitespace', async () => {
    const body = `<w:p w:rsidR='ABCD1234'><w:pPr><w:keepNext/><w:spacing w:before='17' w:line = '259' w:after="23" w:lineRule = "auto"/><w:jc w:val='right'/><w:rPr><w:rFonts w:ascii="Latin" w:eastAsiaTheme='minorEastAsia' w:cs='Complex' data-sentinel='keep'/><w:sz w:val='21'/></w:rPr></w:pPr><!--keep--><w:bookmarkStart w:id="9" w:name="Anchor"/><w:r><w:rPr><w:rFonts w:hint='eastAsia' w:eastAsia='Old' w:ascii='Latin' w:hAnsi='Latin'/><w:b/><w:color w:val='112233'/><w:sz w:val='24'/></w:rPr><w:t xml:space='preserve'>  保留 &amp; 原文  </w:t></w:r><w:bookmarkEnd w:id="9"/></w:p><w:sectPr><w:pgSz w:w='11906' w:h='16838'/><w:pgMar w:top='1000' w:bottom='1001' w:left='1002' w:right='1003' w:gutter='31'/><w:cols w:space='720'/></w:sectPr>`;
    const bytes = await zipFixture(body);
    const { plan } = await prepared(bytes, {
      'paragraph:0': 'title',
      'section:0': 'document-section',
    });
    const { bytes: output } = await applyDocxTemplate(bytes, plan);
    const xml = await mainXml(output);
    expect(xml).toContain("<w:p w:rsidR='ABCD1234'>");
    expect(xml).toContain('w:before=\'17\' w:line = \'660\' w:after="23" w:lineRule = "exact"');
    expect(xml).toContain("w:ascii=\"Latin\"  w:cs='Complex' data-sentinel='keep'");
    expect(xml).toContain("<w:b/><w:color w:val='112233'/><w:sz w:val='44'/>");
    expect(xml).toContain("<w:t xml:space='preserve'>  保留 &amp; 原文  </w:t>");
    expect(xml).toContain('<!--keep--><w:bookmarkStart w:id="9" w:name="Anchor"/>');
    expect(xml).toContain("w:gutter='31'");
    expect(xml).toContain("<w:cols w:space='720'/>");
    expect(xml).not.toContain('eastAsiaTheme');
  });

  it('uses OOXML child order when adding missing properties before existing properties', async () => {
    const bytes = await zipFixture(
      '<w:p><w:pPr><w:ind w:firstLine="400"/><w:contextualSpacing/><w:rPr><w:b/><w:color w:val="000000"/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:color w:val="000000"/></w:rPr><w:t>测试</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:cols w:space="720"/></w:sectPr>',
    );
    const { plan } = await prepared(bytes, {
      'paragraph:0': 'title',
      'section:0': 'document-section',
    });
    const xml = await mainXml((await applyDocxTemplate(bytes, plan)).bytes);
    expect(xml).toMatch(/spacing[^>]*\/><w:ind/u);
    expect(xml).toMatch(/contextualSpacing\/><w:jc[^>]*\/><w:rPr/u);
    expect(xml).toMatch(
      /<w:rPr><w:rFonts[^>]*\/><w:b\/><w:color[^>]*\/><w:sz[^>]*\/><w:szCs[^>]*\/><\/w:rPr>/u,
    );
    expect(xml).toMatch(/<w:pgSz[^>]*\/><w:pgMar[^>]*\/><w:cols/u);
  });

  it('expands empty property containers but keeps all other original tokens', async () => {
    const bytes = await zipFixture(
      '<w:p><w:pPr /><w:r><w:rPr /><w:t>测试</w:t></w:r></w:p><w:sectPr />',
    );
    const { plan } = await prepared(bytes, {
      'paragraph:0': 'body',
      'section:0': 'document-section',
    });
    const xml = await mainXml((await applyDocxTemplate(bytes, plan)).bytes);
    expect(xml).toContain('<w:pPr >');
    expect(xml).toContain('<w:rPr >');
    expect(xml).toContain('<w:sectPr >');
  });

  it('returns exact original bytes on restoration and never reserializes the ZIP', async () => {
    const bytes = await zipFixture();
    const { plan } = await prepared(bytes);
    const { bytes: output, receipt } = await applyDocxTemplate(bytes, plan);
    const zipGenerator = vi.spyOn(JSZip.prototype, 'generateAsync');
    const restored = await restoreDocxTemplate(output, receipt);
    expect(restored).toEqual(bytes);
    expect(restored).not.toBe(bytes);
    expect(zipGenerator).not.toHaveBeenCalled();
    restored[0] = 0;
    expect(await restoreDocxTemplate(output, receipt)).toEqual(bytes);
    zipGenerator.mockRestore();
  });

  it('cancels without generating an archive, and an invalidated preview cannot apply', async () => {
    const bytes = await zipFixture();
    const { plan } = await prepared(bytes);
    const generator = vi.spyOn(JSZip.prototype, 'generateAsync');
    cancelDocxTemplate(plan);
    expect(generator).not.toHaveBeenCalled();
    await expect(applyDocxTemplate(bytes, plan)).rejects.toThrow(/取消/u);
    generator.mockRestore();
  });

  it('uses unchanged original archive bytes when every explicit choice is preserve', async () => {
    const bytes = await zipFixture();
    const { plan } = await prepared(bytes, {});
    expect(plan.changedXmlSpans).toBe(0);
    expect(plan.changes).toEqual([]);
    expect((await applyDocxTemplate(bytes, plan)).bytes).toEqual(bytes);
  });

  it('refuses source changes, preview tampering, foreign previews and restoration conflicts', async () => {
    const bytes = await zipFixture();
    const { plan } = await prepared(bytes);
    const changed = await replacePart(bytes, 'word/styles.xml', 'changed');
    await expect(applyDocxTemplate(changed, plan)).rejects.toThrow(/已经变化/u);
    await expect(applyDocxTemplate(bytes, structuredClone(plan))).rejects.toThrow(/本会话/u);
    const { bytes: output, receipt } = await applyDocxTemplate(bytes, plan);
    const later = await replacePart(
      output,
      'word/document.xml',
      (await mainXml(output)).replace('普通正文', '后续修改'),
    );
    await expect(restoreDocxTemplate(later, receipt)).rejects.toThrow(/后续修改/u);
    await expect(restoreDocxTemplate(output, structuredClone(receipt))).rejects.toThrow(/本会话/u);
    receipt.afterSha256 = plan.sourceSha256;
    await expect(restoreDocxTemplate(output, receipt)).rejects.toThrow(/凭据已变化/u);
    plan.templateVersion = 'changed';
    await expect(applyDocxTemplate(bytes, plan)).rejects.toThrow(/被修改/u);
  });

  it('refuses changed non-target parts and altered target XML during saved-output verification', async () => {
    const bytes = await zipFixture();
    const { plan } = await prepared(bytes);
    const { bytes: output } = await applyDocxTemplate(bytes, plan);
    await expect(
      verifyDocxTemplateOutput(
        plan,
        bytes,
        await replacePart(output, 'word/styles.xml', 'changed'),
      ),
    ).rejects.toThrow(/非目标部件/u);
    const modifiedXml = await replacePart(
      output,
      'word/document.xml',
      (await mainXml(output)).replace('测试报告标题', '标题被改'),
    );
    await expect(verifyDocxTemplateOutput(plan, bytes, modifiedXml)).rejects.toThrow(/输出正文/u);
  });

  it('requires complete explicit choices, exact source-location hashes and known roles', async () => {
    const bytes = await zipFixture();
    const inspection = await inspectDocxTemplateSource(bytes);
    const valid = choices(inspection);
    for (const invalid of [
      valid.slice(1),
      [...valid, valid[0]!],
      [valid[0]!, valid[0]!, valid[2]!],
      valid.map((item, i) => (i ? item : { ...item, expectedSha256: '0'.repeat(64) })),
      valid.map((item, i) => (i ? item : { ...item, role: 'automatic' })),
      valid.map((item, i) => (i ? item : { ...item, index: 100 })),
      valid.map((item, i) => (i ? item : { ...item, inferred: true })),
    ])
      await expect(
        prepareDocxTemplate(bytes, genericReportRequestProfile, invalid),
      ).rejects.toThrow(TypeError);
  });

  it('binds profile version and the source-reference hash independently of document bytes', async () => {
    const bytes = await zipFixture();
    const inspection = await inspectDocxTemplateSource(bytes);
    const bindings = choices(inspection, { 'paragraph:0': 'title' });
    const first = await prepareDocxTemplate(bytes, genericReportRequestProfile, bindings);
    const changed = structuredClone(genericReportRequestProfile);
    changed.specification.version = '1.0.1';
    const second = await prepareDocxTemplate(bytes, changed, bindings);
    expect(first.sourceSha256).toBe(second.sourceSha256);
    expect(first.templateSha256).not.toBe(second.templateSha256);
    changed.referenceSha256 = '0'.repeat(64);
    expect((await prepareDocxTemplate(bytes, changed, bindings)).templateSha256).not.toBe(
      second.templateSha256,
    );
  });
});

describe('section header and footer bindings', () => {
  const footer = '<w:footerReference w:type="default" r:id="foot"/>';
  const header = '<w:headerReference w:type="first" r:id="head"/>';
  const link = `<Relationship Id="foot" Type="${OFFICE_REL}/footer" Target="../custom/page.xml"/>`;
  const content =
    '<Override PartName="/custom/page.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>';
  const parts = {
    '[Content_Types].xml': `<Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="hd" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/><Override PartName="/word/document.xml" ContentType="${MAIN}"/>${content}</Types>`,
    'word/_rels/document.xml.rels': `<Relationships xmlns="${REL}">${link}<Relationship Id="head" Type="${OFFICE_REL}/header" TargetMode="Internal" Target="/word/custom/title.hd"/><Relationship Id="other" Type="${OFFICE_REL}/hyperlink" TargetMode="External" Target="https://example.com/"/></Relationships>`,
    'custom/page.xml': `<w:ftr xmlns:w="${W}"><w:p/></w:ftr>`,
    'word/custom/title.hd': `<w:hdr xmlns:w="${W}"><w:p/></w:hdr>`,
  };
  const body = (references: string) =>
    `<w:p><w:pPr><w:sectPr>${references}</w:sectPr></w:pPr><w:r><w:t>节界</w:t></w:r></w:p><w:p><w:r><w:t>正文</w:t></w:r></w:p><w:sectPr>${header}</w:sectPr>`;

  it('resolves shared, interleaved and nonstandard part names without following unrelated links', async () => {
    const refs = footer + header + footer.replace('default', 'even');
    const bytes = await zipFixture(body(refs), parts);
    const { plan, inspection } = await prepared(bytes, {
      'section:0': 'document-section',
      'section:1': 'document-section',
    });
    expect(inspection.sections.map((s) => s.writable)).toEqual([true, true]);
    const { bytes: output, receipt } = await applyDocxTemplate(bytes, plan);
    expect(await mainXml(output)).toContain(refs);
    expect(await restoreDocxTemplate(output, receipt)).toEqual(bytes);
  });

  it('blocks a dangling footer only in its own section and preserves it during other edits', async () => {
    const missing = footer.replace('foot"', 'absent"');
    const bytes = await zipFixture(body(missing), parts);
    const { plan, inspection } = await prepared(bytes, {
      'paragraph:1': 'body',
      'section:1': 'document-section',
    });
    expect(inspection.sections.map((s) => s.writable)).toEqual([false, true]);
    await expect(
      prepareDocxTemplate(
        bytes,
        genericReportRequestProfile,
        choices(inspection, {
          'section:0': 'document-section',
        }),
      ),
    ).rejects.toThrow(/第1个节不可写.*页脚/u);
    const { bytes: output, receipt } = await applyDocxTemplate(bytes, plan);
    expect(await mainXml(output)).toContain(`<w:sectPr>${missing}</w:sectPr>`);
    expect(await restoreDocxTemplate(output, receipt)).toEqual(bytes);
  });

  it.each([
    ['repeated role', footer + footer],
    ['unknown role', footer.replace('default', 'other')],
    ['wrong namespace', footer.replace('r:id', 'w:id')],
    ['wrong relationship', footer.replace('foot"', 'head"')],
  ])('rejects an invalid reference: %s', async (_, ref) => {
    const inspected = await inspectDocxTemplateSource(await zipFixture(body(ref), parts));
    expect(inspected.sections.map((s) => s.writable)).toEqual([false, true]);
  });

  it.each([
    ['duplicate id', link + link],
    ['wrong type', link.replace('/footer', '/header')],
    ['external mode', link.replace('Target=', 'TargetMode="External" Target=')],
    ...[
      '../../custom/page.xml',
      '//custom/page.xml',
      'https://example.com/page.xml',
      '../custom/page.xml#anchor',
      '../custom/page.xml?x',
      '../custom//page.xml',
      '../missing.xml',
    ].map((path) => [path, link.replace('../custom/page.xml', path)] as const),
  ] as const)('refuses a broken or ambiguous relationship: %s', async (_, replacement) => {
    const name = 'word/_rels/document.xml.rels';
    const bytes = await zipFixture(body(footer), {
      ...parts,
      [name]: parts[name].replace(link, replacement),
    });
    expect((await inspectDocxTemplateSource(bytes)).sections.map((s) => s.writable)).toEqual([
      false,
      true,
    ]);
  });

  it.each([
    ['missing override', ''],
    ['duplicate override', content + content],
    ['wrong MIME', content.replace('footer+xml', 'header+xml')],
  ])('checks the referenced content type: %s', async (_, replacement) => {
    const name = '[Content_Types].xml';
    const bytes = await zipFixture(body(footer), {
      ...parts,
      [name]: parts[name].replace(content, replacement),
    });
    expect((await inspectDocxTemplateSource(bytes)).sections.map((s) => s.writable)).toEqual([
      false,
      true,
    ]);
  });

  it.each([`<w:hdr xmlns:w="${W}"/>`, '<ftr/>', '<broken>'])(
    'rejects invalid footer XML: %s',
    async (xml) => {
      const bytes = await zipFixture(body(footer), { ...parts, 'custom/page.xml': xml });
      expect((await inspectDocxTemplateSource(bytes)).sections.map((s) => s.writable)).toEqual([
        false,
        true,
      ]);
    },
  );
});

describe('complex structure preservation and refusal boundaries', () => {
  it('keeps the first-row tblPrEx/tblCellMar, fields, bookmarks, revisions, relationships and binary media exact', async () => {
    const protectedBody =
      '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tblPrEx><w:tblCellMar><w:top w:w="17" w:type="dxa"/></w:tblCellMar></w:tblPrEx><w:tc><w:tcPr/><w:p><w:r><w:t>表格原文</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TOC \\o "1-3" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p><w:p><w:bookmarkStart w:id="1" w:name="keep"/><w:ins w:id="2" w:author="Review"><w:r><w:t>修订原文</w:t></w:r></w:ins><w:bookmarkEnd w:id="1"/></w:p><w:p><w:r><w:drawing><x:opaque xmlns:x="urn:unknown" x:keep="yes"/></w:drawing></w:r></w:p>';
    const bytes = await zipFixture(
      `<w:p><w:r><w:t>标题</w:t></w:r></w:p>${protectedBody}<w:sectPr/>`,
      {
        'word/_rels/document.xml.rels': `<Relationships xmlns="${REL}"><Relationship Id="pic" Type="image" Target="media/sentinel.bin"/></Relationships>`,
        'word/media/sentinel.bin': new Uint8Array([0, 255, 13, 10, 42]),
        'word/comments.xml': `<w:comments xmlns:w="${W}"><w:comment w:id="3"><w:p><w:r><w:t>原批注</w:t></w:r></w:p></w:comment></w:comments>`,
      },
    );
    const { inspection, plan } = await prepared(bytes, {
      'paragraph:0': 'title',
      'section:0': 'document-section',
    });
    expect(inspection.paragraphs.slice(1).every((item) => !item.writable)).toBe(true);
    const { bytes: output, receipt } = await applyDocxTemplate(bytes, plan);
    expect(await mainXml(output)).toContain(protectedBody);
    expect(await restoreDocxTemplate(output, receipt)).toEqual(bytes);
    expect(await verifyDocxTemplateOutput(plan, bytes, output)).toMatchObject({
      unchangedPartCount: 6,
    });
  });

  it.each([
    '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r></w:p>',
    '<w:p><w:ins w:id="1"><w:r><w:t>修订</w:t></w:r></w:ins></w:p>',
    '<w:p><w:r><w:commentReference w:id="1"/></w:r></w:p>',
    '<w:p><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>编号</w:t></w:r></w:p>',
    '<w:p><w:r><w:drawing/></w:r></w:p>',
    '<w:p><w:r><w:t>原文</w:t><w:futureUnknown/></w:r></w:p>',
    '<w:p><w:pPr><w:rPr><w:futureUnknown/></w:rPr></w:pPr><w:r><w:t>未知</w:t></w:r></w:p>',
    '<w:p><w:pPr/><w:pPr/><w:r><w:t>重复</w:t></w:r></w:p>',
    '<w:sdt><w:sdtContent><w:p><w:r><w:t>控件</w:t></w:r></w:p></w:sdtContent></w:sdt>',
    '<w:p/>',
  ])(
    'explicitly refuses an unsupported target, while preserving it is accepted: %s',
    async (body) => {
      const bytes = await zipFixture(`${body}<w:sectPr/>`);
      const inspection = await inspectDocxTemplateSource(bytes);
      expect(inspection.paragraphs[0]!.writable).toBe(false);
      await expect(
        prepareDocxTemplate(
          bytes,
          genericReportRequestProfile,
          choices(inspection, { 'paragraph:0': 'body' }),
        ),
      ).rejects.toThrow(/不可写/u);
      const plan = await prepareDocxTemplate(
        bytes,
        genericReportRequestProfile,
        choices(inspection),
      );
      expect((await applyDocxTemplate(bytes, plan)).bytes).toEqual(bytes);
    },
  );

  it('keeps existing paragraph-level section boundaries and edits only explicitly bound sections', async () => {
    const first =
      '<w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1111"/></w:sectPr>';
    const bytes = await zipFixture(
      `<w:p><w:pPr>${first}</w:pPr><w:r><w:t>节界</w:t></w:r></w:p><w:p><w:r><w:t>正文</w:t></w:r></w:p><w:sectPr/>`,
    );
    const { plan, inspection } = await prepared(bytes, {
      'paragraph:1': 'body',
      'section:1': 'document-section',
    });
    expect(inspection.sections).toHaveLength(2);
    expect(await mainXml((await applyDocxTemplate(bytes, plan)).bytes)).toContain(first);
  });

  it('rejects protected documents without changing their security settings', async () => {
    for (const value of ['', ' w:enforcement="1"', ' w:enforcement="true"']) {
      const bytes = await zipFixture(undefined, {
        'word/settings.xml': `<w:settings xmlns:w="${W}"><w:documentProtection${value}/></w:settings>`,
      });
      await expect(inspectDocxTemplateSource(bytes)).rejects.toThrow(/保护限制/u);
    }
    const editable = await zipFixture(undefined, {
      'word/settings.xml': `<w:settings xmlns:w="${W}"><w:documentProtection w:enforcement="0"/></w:settings>`,
    });
    expect((await inspectDocxTemplateSource(editable)).paragraphs).toHaveLength(2);
  });

  it('rejects XML entities, malformed namespaces, unsupported encodings and package types', async () => {
    const base = await zipFixture();
    for (const xml of [
      `<!DOCTYPE w:document [<!ENTITY private "private">]><w:document xmlns:w="${W}"><w:body/></w:document>`,
      '<w:document><w:body/></w:document>',
      `<?xml version="1.0" encoding="UTF-16"?><w:document xmlns:w="${W}"><w:body/></w:document>`,
      `<x:document xmlns:x="urn:unknown"><x:body/></x:document>`,
      `<w:document xmlns:w="${W}"><w:body><w:p></w:body></w:document>`,
    ])
      await expect(
        inspectDocxTemplateSource(await replacePart(base, 'word/document.xml', xml)),
      ).rejects.toThrow(TypeError);
    await expect(
      inspectDocxTemplateSource(
        await replacePart(
          base,
          '[Content_Types].xml',
          `<Types xmlns="${CT}"><Override PartName="/word/document.xml" ContentType="application/vnd.ms-word.document.macroEnabled.main+xml"/></Types>`,
        ),
      ),
    ).rejects.toThrow(/DOCX/u);
    await expect(
      inspectDocxTemplateSource(await replacePart(base, '_xmlsignatures/sig1.xml', '<Signature/>')),
    ).rejects.toThrow(/签名/u);
  });

  it('rejects file, paragraph, XML-depth and declared-inflation limits before partial output', async () => {
    await expect(
      inspectDocxTemplateSource(new Uint8Array(docxTemplateLimits.fileBytes + 1)),
    ).rejects.toThrow(/10 MB/u);
    await expect(inspectDocxTemplateSource(new Uint8Array())).rejects.toThrow(/非空/u);
    const many = await zipFixture('<w:p/>'.repeat(docxTemplateLimits.paragraphs + 1));
    await expect(inspectDocxTemplateSource(many)).rejects.toThrow(/段落/u);
    const deep = await zipFixture('<w:customXml>'.repeat(65) + '</w:customXml>'.repeat(65));
    await expect(inspectDocxTemplateSource(deep)).rejects.toThrow(/嵌套深度/u);
    const bytes = await zipFixture();
    const changed = new Uint8Array(bytes);
    const view = new DataView(changed.buffer);
    for (let at = 0; at < changed.length - 46; at++)
      if (view.getUint32(at, true) === 0x02014b50) {
        view.setUint32(at + 24, docxTemplateLimits.partBytes + 1, true);
        break;
      }
    await expect(inspectDocxTemplateSource(changed)).rejects.toThrow(/解压大小/u);
  });

  it('rejects unsafe ZIP paths, central/local mismatches and CRC corruption', async () => {
    const unsafe = await zipFixture(undefined, { '../outside.bin': new Uint8Array([1]) });
    await expect(inspectDocxTemplateSource(unsafe)).rejects.toThrow(/部件名/u);
    const bytes = await zipFixture();
    const localMismatch = new Uint8Array(bytes);
    localMismatch[30] = 88;
    await expect(inspectDocxTemplateSource(localMismatch)).rejects.toThrow(/路径/u);
    const crc = new Uint8Array(bytes);
    const view = new DataView(crc.buffer);
    for (let at = 0; at < crc.length - 46; at++)
      if (view.getUint32(at, true) === 0x02014b50) {
        view.setUint32(at + 16, 0x12345678, true);
        view.setUint32(view.getUint32(at + 42, true) + 14, 0x12345678, true);
        break;
      }
    await expect(inspectDocxTemplateSource(crc)).rejects.toThrow(/容器无法读取/u);
    const alias = await zipFixture(undefined, { 'WORD/document.xml': '<wrong/>' });
    await expect(inspectDocxTemplateSource(alias)).rejects.toThrow(/重复/u);
  });

  it('enforces the actual inflation bound even when both ZIP size declarations lie', async () => {
    const bytes = await zipFixture(undefined, {
      'word/bomb.bin': 'A'.repeat(docxTemplateLimits.partBytes + 1),
    });
    const view = new DataView(bytes.buffer);
    const decoder = new TextDecoder();
    for (let at = 0; at < bytes.length - 46; at++) {
      if (view.getUint32(at, true) !== 0x02014b50) continue;
      const name = decoder.decode(bytes.slice(at + 46, at + 46 + view.getUint16(at + 28, true)));
      if (name !== 'word/bomb.bin') continue;
      view.setUint32(at + 24, 64, true);
      view.setUint32(view.getUint32(at + 42, true) + 22, 64, true);
      break;
    }
    const load = vi.spyOn(JSZip, 'loadAsync');
    await expect(inspectDocxTemplateSource(bytes)).rejects.toThrow(/实际解压大小超过/u);
    expect(load).toHaveBeenCalledWith(expect.any(Uint8Array), {
      checkCRC32: false,
      createFolders: false,
    });
    load.mockRestore();
  });

  it('refuses instead of falling back to unbounded inflation without raw stream support', async () => {
    const bytes = await zipFixture();
    vi.stubGlobal(
      'DecompressionStream',
      class {
        constructor() {
          throw new TypeError('unsupported');
        }
      },
    );
    await expect(inspectDocxTemplateSource(bytes)).rejects.toThrow(/缺少有界raw-DEFLATE/u);
  });

  it('supports explicit preserve bindings through the documented paragraph bound and rejects data accessors', async () => {
    const bytes = await zipFixture(
      '<w:p><w:r><w:t>正文</w:t></w:r></w:p>'.repeat(1600) + '<w:sectPr/>',
    );
    const inspection = await inspectDocxTemplateSource(bytes);
    const bindings = choices(inspection);
    const plan = await prepareDocxTemplate(bytes, genericReportRequestProfile, bindings);
    expect(plan.bindings).toHaveLength(1601);
    let reads = 0;
    Object.defineProperty(bindings, '0', {
      enumerable: true,
      get() {
        reads++;
        return {};
      },
    });
    await expect(prepareDocxTemplate(bytes, genericReportRequestProfile, bindings)).rejects.toThrow(
      /访问器/u,
    );
    expect(reads).toBe(0);
  });

  it('captures binding arrays without ordinary caller length or method reads', async () => {
    const bytes = await zipFixture();
    const inspection = await inspectDocxTemplateSource(bytes);
    const bindings = choices(inspection, { 'paragraph:0': 'title' });
    let reads = 0;
    const input = new Proxy(bindings, {
      get() {
        reads += 1;
        throw new Error('ordinary caller read');
      },
    });
    const plan = await prepareDocxTemplate(bytes, genericReportRequestProfile, input);
    expect(plan.bindings).toEqual(bindings);
    expect(plan.changes.some((change) => change.property === 'fontEastAsia')).toBe(true);
    expect(reads).toBe(0);
  });

  it('rejects an oversized descriptor length before reading virtual binding entries', async () => {
    const bytes = await zipFixture();
    const inspection = await inspectDocxTemplateSource(bytes);
    const bindings = choices(inspection);
    let reads = 0;
    let entries = 0;
    const input = new Proxy(
      new Array<DocxTemplateBinding>(
        docxTemplateLimits.paragraphs + docxTemplateLimits.sections + 1,
      ),
      {
        get(_target, key) {
          reads += 1;
          if (key === 'length') return bindings.length;
          throw new Error('ordinary caller read');
        },
        ownKeys() {
          return ['length', ...bindings.map((_value, index) => String(index))];
        },
        getOwnPropertyDescriptor(target, key) {
          if (key === 'length') return Reflect.getOwnPropertyDescriptor(target, key);
          entries += 1;
          return {
            configurable: true,
            enumerable: true,
            writable: true,
            value: bindings[Number(key)],
          };
        },
      },
    );
    await expect(prepareDocxTemplate(bytes, genericReportRequestProfile, input)).rejects.toThrow(
      /限制内的完整数据数组/u,
    );
    expect(reads).toBe(0);
    expect(entries).toBe(0);
  });
});

describe('repository source and complex fixtures', () => {
  it('counts 16 file parts without the 7 ZIP directories, while still rejecting directory changes', async () => {
    const bytes = new Uint8Array(
      readFileSync(
        new URL(
          '../../../docs/templates/generic-report-request-v1/reference-original.docx',
          import.meta.url,
        ),
      ),
    );
    const sourceZip = await JSZip.loadAsync(bytes, { createFolders: false });
    expect(Object.values(sourceZip.files).filter((entry) => !entry.dir)).toHaveLength(16);
    expect(Object.values(sourceZip.files).filter((entry) => entry.dir)).toHaveLength(7);
    const { inspection, plan } = await prepared(bytes, {
      'paragraph:7': 'title',
      'section:0': 'document-section',
    });
    expect(inspection.partCount).toBe(16);
    const { bytes: output, receipt } = await applyDocxTemplate(bytes, plan);
    expect(receipt.unchangedPartCount).toBe(15);
    expect(await verifyDocxTemplateOutput(plan, bytes, output)).toEqual({
      unchangedPartCount: 15,
      nativeVerified: false,
    });
    const changedDirectory = await JSZip.loadAsync(output, { createFolders: false });
    delete changedDirectory.files['word/theme/'];
    changedDirectory.file('changed-directory/', new Uint8Array(), {
      dir: true,
      createFolders: false,
    });
    expect(Object.values(changedDirectory.files).filter((entry) => !entry.dir)).toHaveLength(16);
    expect(Object.values(changedDirectory.files).filter((entry) => entry.dir)).toHaveLength(7);
    const tampered = await changedDirectory.generateAsync({
      type: 'uint8array',
      compression: 'DEFLATE',
    });
    await expect(verifyDocxTemplateOutput(plan, bytes, tampered)).rejects.toThrow(
      /非目标部件word\/theme\//u,
    );
    expect(await restoreDocxTemplate(output, receipt)).toEqual(bytes);
  });

  it('formats the real public reference only at explicitly selected roles and restores its exact archive', async () => {
    const bytes = new Uint8Array(
      readFileSync(
        new URL(
          '../../../docs/templates/generic-report-request-v1/reference-original.docx',
          import.meta.url,
        ),
      ),
    );
    const { plan, inspection } = await prepared(bytes, {
      'paragraph:7': 'title',
      'paragraph:11': 'level1-heading',
      'paragraph:12': 'level2-heading',
      'paragraph:13': 'body',
      'section:0': 'document-section',
    });
    expect(inspection.sourceSha256).toBe(genericReportRequestProfile.referenceSha256);
    expect(inspection.paragraphs).toHaveLength(21);
    const { bytes: output, receipt } = await applyDocxTemplate(bytes, plan);
    expect(await verifyDocxTemplateOutput(plan, bytes, output)).toMatchObject({
      unchangedPartCount: inspection.partCount - 1,
    });
    const xml = await mainXml(output);
    expect(xml).toContain('w:line="660"');
    expect(xml).toContain('w:line="560"');
    expect(await restoreDocxTemplate(output, receipt)).toEqual(bytes);
  });

  it('retains the complex fixture table, TOC/REF, comments/bookmarks, numbering and custom styles', async () => {
    const bytes = new Uint8Array(
      readFileSync(
        new URL(
          '../../../docs/acceptance-fixtures/s1-v1/native-r2-20261128/format-case-complex.docx',
          import.meta.url,
        ),
      ),
    );
    const { plan, inspection } = await prepared(bytes, {
      'paragraph:0': 'title',
      'paragraph:1': 'level1-heading',
      'paragraph:2': 'level2-heading',
      'paragraph:3': 'body',
      'section:0': 'document-section',
    });
    const { bytes: output, receipt } = await applyDocxTemplate(bytes, plan);
    const original = await mainXml(bytes);
    const modified = await mainXml(output);
    expect(modified.match(/<w:tbl>[\s\S]*?<\/w:tbl>/u)?.[0]).toBe(
      original.match(/<w:tbl>[\s\S]*?<\/w:tbl>/u)?.[0],
    );
    expect(modified).toContain('TOC \\o "1-3"');
    expect(modified).toContain('REF Phase1Reference');
    expect(inspection.paragraphs.filter((item) => !item.writable).length).toBeGreaterThanOrEqual(5);
    expect(await verifyDocxTemplateOutput(plan, bytes, output)).toMatchObject({
      unchangedPartCount: inspection.partCount - 1,
    });
    expect(await restoreDocxTemplate(output, receipt)).toEqual(bytes);
  });
});
