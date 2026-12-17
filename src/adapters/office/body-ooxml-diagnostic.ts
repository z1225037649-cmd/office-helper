import type {
  WordBodyOoxmlDiagnosticCapture,
  WordBodyOoxmlDiagnosticSummary,
  WordBodyOoxmlMarginDiagnostic,
} from '../../core/contracts';

const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const packageNamespace = 'http://schemas.microsoft.com/office/2006/xmlPackage';
export const MAX_BODY_OOXML_DIAGNOSTIC_LENGTH = 16_000_000;
export const MAX_BODY_OOXML_DIAGNOSTIC_NODES = 100_000;
export const MAX_BODY_OOXML_DIAGNOSTIC_DEPTH = 80;

const is = (node: Element, namespace: string, name: string) =>
  node.namespaceURI === namespace && node.localName === name;

function children(node: Node): Element[] {
  const result: Element[] = [];
  for (let index = 0; index < node.childNodes.length; index += 1) {
    const child = node.childNodes.item(index)!;
    if (child.nodeType === 1) result.push(child as Element);
  }
  return result;
}

const direct = (node: Node, namespace: string, name: string) =>
  children(node).filter((child) => is(child, namespace, name));

function marginDiagnostic(
  margins: readonly Element[],
  edge: 'top' | 'bottom',
): WordBodyOoxmlMarginDiagnostic {
  const edges = margins.flatMap((margin) => direct(margin, word, edge));
  if (edges.length !== 1)
    return {
      count: edges.length,
      width: null,
      type: edges.length ? 'ambiguous' : 'absent',
    };
  const width = edges[0]!.getAttributeNS(word, 'w');
  const type = edges[0]!.getAttributeNS(word, 'type');
  return {
    count: 1,
    // Never emit arbitrary attribute strings, even for a fixed XML element.
    width: width !== null && /^\d{1,6}$/u.test(width) ? Number(width) : null,
    type:
      type === 'dxa' || type === 'nil' || type === 'auto' || type === 'pct'
        ? type
        : type
          ? 'other'
          : 'absent',
  };
}

/** A bounded observation of the native return, never OOXML validation for a write. */
export function summarizeBodyOoxml(xml: string): WordBodyOoxmlDiagnosticSummary {
  const summary: WordBodyOoxmlDiagnosticSummary = {
    source: 'Body.getOoxml',
    status: 'invalid-xml',
    xmlLength: xml.length,
    nodeCount: null,
    tableCount: null,
    rowExceptionCount: null,
    rowCellMarginCount: null,
    firstTable: null,
  };
  if (xml.length > MAX_BODY_OOXML_DIAGNOSTIC_LENGTH) return { ...summary, status: 'xml-limit' };
  if (!xml.trim()) return { ...summary, status: 'empty' };
  // Permit only the ordinary Word prolog in the scan copy. Retain the native
  // string verbatim for download, including declarations and line endings.
  const scan = xml
    .replace(/^\s*<\?xml\s[^?]*\?>/u, '')
    .replace(
      /^[\t\n\r ]*<\?mso-application[\t\n\r ]+progid=(["'])Word\.Document\1[\t\n\r ]*\?>/u,
      '',
    );
  if (/<!DOCTYPE|<!ENTITY|<\?/iu.test(scan)) return summary;
  if (typeof DOMParser === 'undefined') return { ...summary, status: 'parser-unavailable' };
  try {
    const document = new DOMParser().parseFromString(xml, 'application/xml');
    if (!document.documentElement || document.getElementsByTagNameNS('*', 'parsererror').length)
      return summary;
    const pending: { node: Node; depth: number }[] = [{ node: document, depth: 0 }];
    let nodeCount = 0;
    while (pending.length) {
      const { node, depth } = pending.pop()!;
      if (depth > MAX_BODY_OOXML_DIAGNOSTIC_DEPTH || ++nodeCount > MAX_BODY_OOXML_DIAGNOSTIC_NODES)
        return { ...summary, status: 'structure-limit' };
      if (node.nodeType !== 1 && node.nodeType !== 9) continue;
      for (let index = node.childNodes.length - 1; index >= 0; index -= 1) {
        if (pending.length + nodeCount >= MAX_BODY_OOXML_DIAGNOSTIC_NODES)
          return { ...summary, status: 'structure-limit' };
        pending.push({ node: node.childNodes.item(index)!, depth: depth + 1 });
      }
    }
    summary.nodeCount = nodeCount;
    summary.status = 'unsupported-package';
    const root = document.documentElement;
    if (!is(root, packageNamespace, 'package')) return summary;
    const parts = children(root);
    if (parts.some((part) => !is(part, packageNamespace, 'part'))) return summary;
    const mainParts = parts.filter(
      (part) => part.getAttributeNS(packageNamespace, 'name') === '/word/document.xml',
    );
    if (mainParts.length !== 1) return summary;
    const data = children(mainParts[0]!);
    if (data.length !== 1 || !is(data[0]!, packageNamespace, 'xmlData')) return summary;
    const main = children(data[0]!);
    if (main.length !== 1 || !is(main[0]!, word, 'document')) return summary;
    const bodies = direct(main[0]!, word, 'body');
    if (bodies.length !== 1) return summary;
    const tables = Array.from(bodies[0]!.getElementsByTagNameNS(word, 'tbl'));
    const rows = tables.flatMap((table) => direct(table, word, 'tr'));
    const exceptions = rows.flatMap((row) => direct(row, word, 'tblPrEx'));
    const margins = exceptions.flatMap((exception) => direct(exception, word, 'tblCellMar'));
    const firstTable = tables[0];
    if (firstTable) {
      const firstRows = direct(firstTable, word, 'tr');
      const firstRow = firstRows[0];
      const firstExceptions = firstRow ? direct(firstRow, word, 'tblPrEx') : [];
      const firstMargins = firstExceptions.flatMap((exception) =>
        direct(exception, word, 'tblCellMar'),
      );
      summary.firstTable = {
        directRowCount: firstRows.length,
        firstRow: firstRow
          ? {
              exceptionCount: firstExceptions.length,
              cellMarginCount: firstMargins.length,
              top: marginDiagnostic(firstMargins, 'top'),
              bottom: marginDiagnostic(firstMargins, 'bottom'),
            }
          : null,
      };
    }
    return {
      ...summary,
      status: 'parsed',
      tableCount: tables.length,
      rowExceptionCount: exceptions.length,
      rowCellMarginCount: margins.length,
    };
  } catch {
    // Native/parser error messages and XML names or values must not escape.
    return { ...summary, status: 'invalid-xml' };
  }
}

export function createBodyOoxmlDiagnosticCapture(xml: string): WordBodyOoxmlDiagnosticCapture {
  return {
    capturedAt: new Date().toISOString(),
    summary: summarizeBodyOoxml(xml),
    rawOoxml: xml.length <= MAX_BODY_OOXML_DIAGNOSTIC_LENGTH ? xml : null,
  };
}
