import { inflateEntry, zipDirectory } from '../../core/zip';

const mainTypes = {
  '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
  '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
  '.xlsm': 'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
};

export type OfficeExtension = keyof typeof mainTypes | '.pdf';

// Detect truncated exports before handing them to the browser. This checks
// the cross-reference header, not the page contents or every object offset.
function checkPdf(bytes: Uint8Array) {
  const decoder = new TextDecoder('latin1');
  const header = decoder.decode(bytes.subarray(0, 10));
  const tail = decoder.decode(bytes.subarray(-2048));
  const end = /startxref\s+(\d{1,10})\s+%%EOF\s*$/u.exec(tail);
  if (!/^%PDF-(?:1\.[0-7]|2\.0)[\r\n]/u.test(header) || !end) throw new Error('Incomplete PDF');
  let offset = Number(end[1]);
  let stop = bytes.length - tail.length + end.index;
  // Word and Excel also emit a final empty table with a /Prev link. Only
  // follow strictly earlier offsets, with bounded reads even for malformed files.
  for (let revision = 0; revision < 16; revision++) {
    if (offset < 9 || offset >= stop) throw new Error('Invalid PDF offset');
    const xref = decoder.decode(bytes.subarray(offset, Math.min(stop, offset + 4096)));
    if (
      /^xref\s+\d+\s+\d+\s+\d{10}\s+\d{5}\s+[nf]\b/u.test(xref) ||
      /^\d+\s+\d+\s+obj\s*<<(?:(?!endobj|stream)[\s\S])*?\/Type\s*\/XRef\b/u.test(xref)
    )
      return;
    const trailer = /^xref\s+0\s+0\s+trailer\s*<<([\s\S]*?)>>/u.exec(xref);
    const previous = trailer && /\/Prev\s+(\d{1,10})(?=\s|\/|$)/u.exec(trailer[1]!);
    if (!previous) break;
    stop = offset;
    offset = Number(previous[1]);
  }
  throw new Error('Invalid PDF cross-reference');
}

/** Check package identity without inflating sheets, attachments or embedded media. */
export async function checkOfficeExport(bytes: Uint8Array, extension: OfficeExtension) {
  if (extension === '.pdf') return checkPdf(bytes);
  const main = extension === '.docx' ? 'word/document.xml' : 'xl/workbook.xml';
  const directory = zipDirectory(bytes, {
    parts: 65534,
    partBytes: (name) =>
      name === '[Content_Types].xml' || name === '_rels/.rels' ? 2 * 1024 * 1024 : 0xffffffff,
    totalInflatedBytes: Number.MAX_SAFE_INTEGER,
  });
  if (!directory.get(main)?.size) throw new Error('Missing document part');
  if (
    extension !== '.xlsm' &&
    [...directory.keys()].some((name) => /\/vbaProject\.bin$/iu.test(name))
  )
    throw new Error('Inconsistent macro format');
  async function xml(path: string, root: string, namespace: string) {
    const entry = directory.get(path);
    if (!entry?.size) throw new Error('Missing package metadata');
    const content = new TextDecoder('utf-8', { fatal: true }).decode(
      await inflateEntry(bytes, entry),
    );
    if (/<!DOCTYPE|<!ENTITY/iu.test(content)) throw new Error('Unexpected XML declaration');
    const doc = new DOMParser().parseFromString(content, 'application/xml');
    const element = doc.documentElement;
    if (
      element.localName !== root ||
      element.namespaceURI !== namespace ||
      doc.getElementsByTagName('parsererror').length
    )
      throw new Error('Invalid package metadata');
    return Array.from(element.childNodes).filter(
      (node): node is Element =>
        node.nodeType === 1 && (node as Element).namespaceURI === namespace,
    );
  }
  const types = await xml(
    '[Content_Types].xml',
    'Types',
    'http://schemas.openxmlformats.org/package/2006/content-types',
  );
  const declarations = types.filter(
    (node) => node.localName === 'Override' && node.getAttribute('PartName') === `/${main}`,
  );
  if (
    declarations.length !== 1 ||
    declarations[0]!.getAttribute('ContentType') !== mainTypes[extension]
  )
    throw new Error('Unexpected document format');
  const rels = await xml(
    '_rels/.rels',
    'Relationships',
    'http://schemas.openxmlformats.org/package/2006/relationships',
  );
  const targets = rels.filter(
    (node) =>
      node.localName === 'Relationship' &&
      [
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument',
        'http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument',
      ].includes(node.getAttribute('Type') ?? ''),
  );
  const target = targets[0];
  if (
    targets.length !== 1 ||
    !target ||
    (target.hasAttribute('TargetMode') && target.getAttribute('TargetMode') !== 'Internal') ||
    target.getAttribute('Target')?.replace(/^\//u, '') !== main
  )
    throw new Error('Unexpected document relationship');
}
