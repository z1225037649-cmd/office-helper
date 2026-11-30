import { DOMParser as XmlDomParser, XMLSerializer as XmlDomSerializer } from '@xmldom/xmldom';
import { vi } from 'vitest';

export const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
export const PKG = 'http://schemas.microsoft.com/office/2006/xmlPackage';
export const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
export const OFFICE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';

// A real XML parser, configured to fail on recovery that browsers report as
// parsererror. Tests exercise namespaces and actual DOM mutations, not XML regex mocks.
export class StrictXmlParser {
  parseFromString(source: string, mimeType = 'application/xml'): Document {
    const fail = (message: string) => {
      throw new Error(message);
    };
    return new XmlDomParser({
      errorHandler: { warning: fail, error: fail, fatalError: fail },
    }).parseFromString(source, mimeType);
  }
}

export function installXmlDom(): void {
  vi.stubGlobal('DOMParser', StrictXmlParser);
  vi.stubGlobal('XMLSerializer', XmlDomSerializer);
}

export const escapeXml = (text: string) =>
  text
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;');
export const part = (
  name: string,
  content: string,
  contentType = name === '/word/settings.xml'
    ? 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml'
    : 'application/xml',
) =>
  `<pkg:part pkg:name="${name}" pkg:contentType="${contentType}"><pkg:xmlData>${content}</pkg:xmlData></pkg:part>`;

export const defaultStyles = `<w:styles>
  <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="宋体"/><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="正文ID"><w:name w:val="Normal"/></w:style>
  <w:style w:type="paragraph" w:styleId="标题一ID"><w:name w:val="heading 1"/><w:basedOn w:val="正文ID"/><w:pPr><w:keepNext/></w:pPr></w:style>
  <w:style w:type="paragraph" w:styleId="标题二ID"><w:name w:val="heading 2"/><w:basedOn w:val="正文ID"/></w:style>
  <w:style w:type="paragraph" w:styleId="标题三ID"><w:name w:val="heading 3"/><w:basedOn w:val="正文ID"/></w:style>
</w:styles>`;

export const boundary =
  '<w:p w14:paraId="0B2BFB33" w14:textId="77777777" w:rsidR="00C55FD4" w:rsidRDefault="00C55FD4"/>';
export const section = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>';

// The add-in chain matches the saved r6 native Word fixture. The separator
// shapes are deliberately bounded: no actual note text or references allowed.
export const incidentalWordParts = {
  rootRelations: `<rel:Relationships><rel:Relationship Id="root" Type="${OFFICE_REL}officeDocument" Target="word/document.xml"/><rel:Relationship Id="panes" Type="http://schemas.microsoft.com/office/2011/relationships/webextensiontaskpanes" Target="/word/webextensions/taskpanes.xml"/></rel:Relationships>`,
  documentRelations: `<rel:Relationships><rel:Relationship Id="styles" Type="${OFFICE_REL}styles" Target="/word/styles.xml"/><rel:Relationship Id="footnotes" Type="${OFFICE_REL}footnotes" Target="footnotes.xml"/><rel:Relationship Id="endnotes" Type="${OFFICE_REL}endnotes" Target="/word/endnotes.xml"/></rel:Relationships>`,
  extraParts:
    (['footnote', 'endnote'] as const)
      .map((kind) =>
        part(
          `/word/${kind}s.xml`,
          `<w:${kind}s><w:${kind} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:${kind}><w:${kind} w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:${kind}></w:${kind}s>`,
          `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}s+xml`,
        ),
      )
      .join('') +
    part(
      '/word/webextensions/taskpanes.xml',
      '<wetp:taskpanes xmlns:wetp="http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><wetp:taskpane dockstate="" visibility="1" width="350" row="1"><wetp:webextensionref r:id="extension"/></wetp:taskpane></wetp:taskpanes>',
      'application/vnd.ms-office.webextensiontaskpanes+xml',
    ) +
    part(
      '/word/webextensions/_rels/taskpanes.xml.rels',
      '<rel:Relationships><rel:Relationship Id="extension" Type="http://schemas.microsoft.com/office/2011/relationships/webextension" Target="/word/webextensions/webextension.xml"/></rel:Relationships>',
      'application/vnd.openxmlformats-package.relationships+xml',
    ) +
    part(
      '/word/webextensions/webextension.xml',
      '<we:webextension xmlns:we="http://schemas.microsoft.com/office/webextensions/webextension/2010/11" id="{9d85c88a-ea82-4427-96a7-38b6cf2b3ca9}"><we:reference id="9d85c88a-ea82-4427-96a7-38b6cf2b3ca9" version="1.0.0.0" store="developer" storeType="Registry"/><we:alternateReferences/><we:properties><we:property name="state" value="retained"/></we:properties><we:bindings/></we:webextension>',
      'application/vnd.ms-office.webextension+xml',
    ),
};

export function headingPackage(
  paragraph: string,
  options: {
    suffix?: string;
    styles?: string;
    extraParts?: string;
    documentRelations?: string;
    rootRelations?: string;
  } = {},
): string {
  return `<pkg:package xmlns:pkg="${PKG}" xmlns:w="${W}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:rel="${REL}">
    ${part('/_rels/.rels', options.rootRelations ?? `<rel:Relationships><rel:Relationship Id="root" Type="${OFFICE_REL}officeDocument" Target="word/document.xml"/></rel:Relationships>`, 'application/vnd.openxmlformats-package.relationships+xml')}
    ${part('/word/document.xml', `<w:document><w:body>${paragraph}${options.suffix ?? ''}</w:body></w:document>`, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml')}
    ${part('/word/styles.xml', options.styles ?? defaultStyles, 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml')}
    ${part('/word/_rels/document.xml.rels', options.documentRelations ?? `<rel:Relationships><rel:Relationship Id="styles" Type="${OFFICE_REL}styles" Target="styles.xml"/></rel:Relationships>`, 'application/vnd.openxmlformats-package.relationships+xml')}
    ${options.extraParts ?? ''}
  </pkg:package>`;
}

export const paragraphXml = (
  text = '第一章 项目概况',
  properties = '',
  runs?: string,
  hasPPr = properties.length > 0,
) =>
  `<w:p>${hasPPr ? `<w:pPr>${properties}</w:pPr>` : ''}${runs ?? `<w:r><w:t>${escapeXml(text)}</w:t></w:r>`}</w:p>`;

export const serializeXml = (node: Node) => new XmlDomSerializer().serializeToString(node);
export const parseXml = (xml: string) => new StrictXmlParser().parseFromString(xml);
