import type { SelectionSnapshot } from './contracts';
import { documentStyleReadRejectionReasons } from './contracts';
import { MAX_DOCUMENT_PARAGRAPHS } from './selection';

export type HeadingSelectionDiagnosticPhase =
  'runner-pre-execute' | 'adapter-before-apply' | 'before-undo-assert';

export const MAX_HEADING_SELECTION_DIAGNOSTIC_LENGTH = 4096;
const MAX_HEADING_REVISION_LENGTH = 32_000_000;
const diagnosticPackageNamespace = 'http://schemas.microsoft.com/office/2006/xmlPackage';
const diagnosticRelationshipNamespace =
  'http://schemas.openxmlformats.org/package/2006/relationships';
const diagnosticOfficeRelationship =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';
const diagnosticTaskpaneRelationship =
  'http://schemas.microsoft.com/office/2011/relationships/webextensiontaskpanes';
const diagnosticWebextensionNamespace =
  'http://schemas.microsoft.com/office/webextensions/webextension/2010/11';
// Compare only the repository manifest, not the running/sideloaded instance.
// The test reads that manifest so a changed ID cannot silently drift here.
const diagnosticRepositoryManifestId = '26b5f5ec-853a-4c06-9c1c-8ac9ea33421a';
const diagnosticSidecarParts = [
  '/word/webextensions/taskpanes.xml',
  '/word/webextensions/webextension.xml',
  '/word/webextensions/_rels/taskpanes.xml.rels',
] as const;

type DiagnosticNode = [string, string, [string, string, unknown][], unknown[]];
type DiagnosticProofSource = 'xml' | 'context';
const diagnosticEqual = (a: unknown, b: unknown) => JSON.stringify(a) === JSON.stringify(b);
const diagnosticNode = (value: unknown): DiagnosticNode | null =>
  Array.isArray(value) &&
  value.length === 4 &&
  typeof value[0] === 'string' &&
  typeof value[1] === 'string' &&
  Array.isArray(value[2]) &&
  value[2].length <= 100_000 &&
  value[2].every(
    (attribute) =>
      Array.isArray(attribute) &&
      attribute.length === 3 &&
      typeof attribute[0] === 'string' &&
      typeof attribute[1] === 'string',
  ) &&
  Array.isArray(value[3]) &&
  value[3].length <= 100_000
    ? (value as DiagnosticNode)
    : null;
const diagnosticIs = (value: DiagnosticNode | null, namespace: string, name: string) =>
  !!value && value[0] === namespace && value[1] === name;
const diagnosticAttribute = (node: DiagnosticNode, name: string, namespace = '') => {
  const matches = node[2].filter(
    (attribute) => attribute[0] === namespace && attribute[1] === name,
  );
  return matches.length === 1 && typeof matches[0]![2] === 'string' ? matches[0]![2] : null;
};

interface DiagnosticPart {
  value: unknown;
  content: DiagnosticNode | null;
  replaceContent(content: DiagnosticNode): unknown;
}

interface DiagnosticPackage {
  parts: Map<string, DiagnosticPart>;
  remainder: unknown;
  remainingSupport: unknown;
  state: Record<string, unknown>;
}

// Inspect only existing canonical proofs. These projections are diagnostic
// comparisons, never package validation or permission to ignore a difference.
function diagnosticPackage(
  fingerprint: string,
  source: DiagnosticProofSource,
): DiagnosticPackage | null {
  try {
    if (fingerprint.length > MAX_HEADING_REVISION_LENGTH) return null;
    const parsed: unknown = JSON.parse(fingerprint);
    const parts = new Map<string, DiagnosticPart>();
    let packageRoot: DiagnosticNode | null = null;
    const add = (
      name: string,
      value: unknown,
      content: DiagnosticNode | null,
      replaceContent: DiagnosticPart['replaceContent'],
    ) => {
      if (parts.has(name)) throw new Error('Duplicate diagnostic part.');
      parts.set(name, { value, content, replaceContent });
    };
    if (source === 'xml') {
      if (
        !Array.isArray(parsed) ||
        parsed.length !== 4 ||
        !Array.isArray(parsed[3]) ||
        parsed[3].length > 16
      )
        return null;
      for (const entry of parsed[3]) {
        if (!Array.isArray(entry) || entry.length !== 2 || typeof entry[0] !== 'string')
          return null;
        add(entry[0], entry[1], diagnosticNode(entry[1]), (content) => content);
      }
    } else {
      packageRoot = diagnosticNode(parsed);
      if (
        !diagnosticIs(packageRoot, diagnosticPackageNamespace, 'package') ||
        packageRoot![3].length > 16
      )
        return null;
      for (const child of packageRoot![3]) {
        const part = diagnosticNode(child);
        if (!diagnosticIs(part, diagnosticPackageNamespace, 'part')) return null;
        const name = diagnosticAttribute(part!, 'name', diagnosticPackageNamespace);
        const data = diagnosticNode(part![3][0]);
        if (
          !name ||
          part![3].length !== 1 ||
          !diagnosticIs(data, diagnosticPackageNamespace, 'xmlData') ||
          data![3].length !== 1
        )
          return null;
        const content = diagnosticNode(data![3][0]);
        if (!content) return null;
        add(name, part, content, (replacement) => [
          part![0],
          part![1],
          part![2],
          [[data![0], data![1], data![2], [replacement]]],
        ]);
      }
    }
    const rootPart = parts.get('/_rels/.rels');
    const root = rootPart?.content ?? null;
    if (!diagnosticIs(root, diagnosticRelationshipNamespace, 'Relationships')) return null;
    const rootRelations = { officeDocument: 0, webextensionTaskpanes: 0, Other: 0 };
    const removable: unknown[] = [];
    for (const child of root![3]) {
      const relation = diagnosticNode(child);
      if (!diagnosticIs(relation, diagnosticRelationshipNamespace, 'Relationship')) {
        rootRelations.Other += 1;
        continue;
      }
      const type = diagnosticAttribute(relation!, 'Type');
      if (type === diagnosticOfficeRelationship) rootRelations.officeDocument += 1;
      else if (type === diagnosticTaskpaneRelationship) rootRelations.webextensionTaskpanes += 1;
      else rootRelations.Other += 1;
      const target = diagnosticAttribute(relation!, 'Target');
      if (
        type === diagnosticTaskpaneRelationship &&
        relation![2].length === 3 &&
        relation![3].length === 0 &&
        diagnosticAttribute(relation!, 'Id') &&
        ['word/webextensions/taskpanes.xml', '/word/webextensions/taskpanes.xml'].includes(
          target ?? '',
        )
      )
        removable.push(child);
    }
    const presence = {
      taskpanes: parts.has(diagnosticSidecarParts[0]),
      webextension: parts.has(diagnosticSidecarParts[1]),
      relationships: parts.has(diagnosticSidecarParts[2]),
    };
    const allPresent = Object.values(presence).every(Boolean);
    const allAbsent = Object.values(presence).every((present) => !present);
    const projectionAvailable =
      (allPresent && removable.length === 1 && rootRelations.webextensionTaskpanes === 1) ||
      (allAbsent && rootRelations.webextensionTaskpanes === 0);
    const extension = parts.get(diagnosticSidecarParts[1])?.content ?? null;
    const extensionSummary = diagnosticExtension(extension, presence.webextension);
    const state = {
      presence,
      rootRelations,
      exactTaskpaneRelations: removable.length,
      projectionAvailable,
      extension: extensionSummary,
    };
    let remainder: unknown = null;
    let remainingSupport: unknown = null;
    if (projectionAvailable) {
      const remaining = [...parts]
        .filter(([name]) => !diagnosticSidecarParts.some((sidecar) => sidecar === name))
        .map(([name, part]): [string, unknown] => [
          name,
          name === '/_rels/.rels' && allPresent
            ? part.replaceContent([
                root![0],
                root![1],
                root![2],
                root![3].filter((child) => child !== removable[0]),
              ])
            : part.value,
        ]);
      remainingSupport = remaining.filter(
        ([name]) => name !== '/word/document.xml' && name !== '/word/styles.xml',
      );
      // Preserve all other regions, part wrappers and package attributes.
      // Preserve part order too; no other relationships are removed.
      remainder =
        source === 'xml'
          ? [
              (parsed as unknown[])[0],
              (parsed as unknown[])[1],
              (parsed as unknown[])[2],
              remaining,
            ]
          : [packageRoot![0], packageRoot![1], packageRoot![2], remaining];
    }
    return { parts, remainder, remainingSupport, state };
  } catch {
    return null;
  }
}

function diagnosticExtension(extension: DiagnosticNode | null, present: boolean): unknown {
  if (!present) return null;
  if (!diagnosticIs(extension, diagnosticWebextensionNamespace, 'webextension'))
    return { kind: 'unreadable' };
  const children = extension![3].map(diagnosticNode);
  const properties = children.filter((child) =>
    diagnosticIs(child, diagnosticWebextensionNamespace, 'properties'),
  );
  const references = children.filter((child) =>
    diagnosticIs(child, diagnosticWebextensionNamespace, 'reference'),
  );
  if (properties.length !== 1 || references.length !== 1) return { kind: 'unreadable' };
  const entries = properties[0]![3].map(diagnosticNode);
  if (
    entries.some(
      (entry) =>
        !diagnosticIs(entry, diagnosticWebextensionNamespace, 'property') ||
        diagnosticAttribute(entry!, 'name') === null,
    )
  )
    return { kind: 'unreadable' };
  const autoShow = entries.filter(
    (entry) => diagnosticAttribute(entry!, 'name') === 'Office.AutoShowTaskpaneWithDocument',
  );
  const value = autoShow.length === 1 ? diagnosticAttribute(autoShow[0]!, 'value') : null;
  const reference = references[0]!;
  const id = diagnosticAttribute(reference, 'id');
  return {
    propertyCount: entries.length,
    autoShowCount: autoShow.length,
    autoShowValue:
      autoShow.length === 0
        ? 'absent'
        : autoShow.length > 1
          ? 'duplicate'
          : value === 'true'
            ? 'true'
            : value === 'false'
              ? 'false'
              : 'Other',
    otherPropertyCount: entries.length - autoShow.length,
    referenceStoreCategory:
      diagnosticAttribute(reference, 'storeType') === 'Registry' &&
      diagnosticAttribute(reference, 'store') === 'developer'
        ? 'registry-developer'
        : 'Other',
    referenceMatchesRepositoryManifestId:
      id === null ? null : id === diagnosticRepositoryManifestId,
  };
}

function headingReadRejectionReason(
  snapshot: SelectionSnapshot,
  paragraphIndex: number,
): string | null {
  const diagnostics = snapshot.documentStyleReadDiagnostics;
  if (diagnostics === undefined) return null;
  if (!Array.isArray(diagnostics) || diagnostics.length > MAX_DOCUMENT_PARAGRAPHS)
    return 'unexpected';
  let result: string | null = null;
  const seen = new Set<number>();
  for (const entry of diagnostics) {
    if (!entry || typeof entry !== 'object') return 'unexpected';
    const index = entry.index;
    if (
      !Number.isSafeInteger(index) ||
      index < 0 ||
      index >= MAX_DOCUMENT_PARAGRAPHS ||
      seen.has(index)
    )
      return 'unexpected';
    seen.add(index);
    if (index !== paragraphIndex) continue;
    const reason = entry.reason;
    result =
      typeof reason === 'string' &&
      documentStyleReadRejectionReasons.some((safe) => safe === reason)
        ? reason
        : 'unexpected';
  }
  return result;
}

// This helper inspects only snapshots the authoritative guard already compared.
// It never reads the host or relaxes selectionKey, and a diagnostic failure must
// not replace the original STALE_SELECTION error. Only fixed names, booleans,
// bounded counts/indices and null can leave the comparison below.
export function headingSelectionDiagnostic(
  expected: SelectionSnapshot,
  actual: SelectionSnapshot,
  phase: HeadingSelectionDiagnosticPhase,
): string {
  const safePhase =
    phase === 'runner-pre-execute' ||
    phase === 'adapter-before-apply' ||
    phase === 'before-undo-assert'
      ? phase
      : 'unavailable';
  const label = safePhase === 'before-undo-assert' ? 'heading-undo' : 'heading-selection';
  const unavailable =
    safePhase === 'before-undo-assert'
      ? ' [DEV heading-undo unavailable]'
      : ` [DEV heading-selection {"phase":"${safePhase}","status":"unavailable"}]`;
  try {
    if (safePhase === 'unavailable') return unavailable;
    const diagnostic = ` [DEV ${label} ${JSON.stringify(
      headingSelectionDifference(expected, actual, safePhase),
    )}]`;
    return diagnostic.length <= MAX_HEADING_SELECTION_DIAGNOSTIC_LENGTH ? diagnostic : unavailable;
  } catch {
    return unavailable;
  }
}

// Temporary DEV-only structural summary. Every emitted name is a fixed token;
// even an XML name or package-part name can otherwise contain private content.
function headingSupportDiagnostic(left: string | undefined, right: string | undefined): unknown {
  const safePart = (name: unknown) =>
    typeof name === 'string' &&
    [
      '/_rels/.rels',
      '/word/_rels/document.xml.rels',
      '/word/settings.xml',
      '/word/fontTable.xml',
      '/word/webSettings.xml',
      '/word/numbering.xml',
      '/word/footnotes.xml',
      '/word/endnotes.xml',
      '/word/theme/theme1.xml',
      '/word/webextensions/taskpanes.xml',
      '/word/webextensions/webextension.xml',
      '/word/webextensions/_rels/taskpanes.xml.rels',
    ].includes(name)
      ? name
      : 'Other';
  const names = new Set(
    'Relationships Relationship settings zoom view rsids rsid rsidRoot compat compatSetting proofState defaultTabStop characterSpacingControl updateFields attachedTemplate themeFontLang clrSchemeMapping decimalSymbol listSeparator doNotAutoHyphenate doNotUseHTMLParagraphAutoSpacing bordersDoNotSurroundHeader bordersDoNotSurroundFooter hdrShapeDefaults footnotePr endnotePr mathPr doNotIncludeSubdocsInStats shapeDefaults docId footnotes footnote endnotes endnote p pPr r rPr separator continuationSeparator fonts font webSettings optimizeForBrowser allowPNG numbering num abstractNum lvl start numFmt lvlText lvlJc ind tabs tab theme themeElements clrScheme fontScheme fmtScheme taskpanes taskpane webextensionref webextension reference alternateReferences properties property bindings Id Type Target val percent id type name uri value version store storeType dockstate visibility width row ascii hAnsi eastAsia bidi w h pos format majorHAnsi majorEastAsia majorBidi minorHAnsi minorEastAsia minorBidi'.split(
      ' ',
    ),
  );
  const safeName = (name: unknown) =>
    typeof name === 'string' && names.has(name) ? name : 'Other';
  const equal = (a: unknown, b: unknown) => JSON.stringify(a) === JSON.stringify(b);
  type Canonical = [string, string, [string, string, unknown][], unknown[]];
  const node = (value: unknown): Canonical | null =>
    Array.isArray(value) &&
    value.length === 4 &&
    typeof value[0] === 'string' &&
    typeof value[1] === 'string' &&
    Array.isArray(value[2]) &&
    value[2].length <= 100_000 &&
    value[2].every(
      (entry) =>
        Array.isArray(entry) &&
        entry.length === 3 &&
        typeof entry[0] === 'string' &&
        typeof entry[1] === 'string',
    ) &&
    Array.isArray(value[3]) &&
    value[3].length <= 100_000
      ? (value as Canonical)
      : null;
  const wordNamespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const settingsChildren = (before: Canonical, after: Canonical): unknown => {
    // Bound both work and output. The windows describe one exact contiguous edit
    // only when one side is empty; mixed windows must not imply a minimal diff.
    if (Math.max(before[3].length, after[3].length) > 128) return { kind: 'limit' };
    const expected = before[3].map(node);
    const actual = after[3].map(node);
    if (expected.some((child) => !child) || actual.some((child) => !child))
      return { kind: 'unreadable' };
    let startIndex = 0;
    while (
      startIndex < Math.min(expected.length, actual.length) &&
      equal(expected[startIndex], actual[startIndex])
    )
      startIndex += 1;
    let unchangedSuffixCount = 0;
    while (
      unchangedSuffixCount < Math.min(expected.length, actual.length) - startIndex &&
      equal(
        expected[expected.length - unchangedSuffixCount - 1],
        actual[actual.length - unchangedSuffixCount - 1],
      )
    )
      unchangedSuffixCount += 1;
    const expectedWindowCount = expected.length - startIndex - unchangedSuffixCount;
    const actualWindowCount = actual.length - startIndex - unchangedSuffixCount;
    const qname = (child: Canonical | null) => ({
      namespace:
        child![0] === wordNamespace
          ? 'word'
          : child![0] === 'http://schemas.openxmlformats.org/officeDocument/2006/math'
            ? 'math'
            : child![0] === 'http://schemas.microsoft.com/office/word/2010/wordml'
              ? 'word2010'
              : 'Other',
      element: safeName(child![1]),
    });
    return {
      kind:
        expectedWindowCount === 0
          ? 'insertion'
          : actualWindowCount === 0
            ? 'deletion'
            : 'replacement-or-multiple',
      startIndex,
      unchangedSuffixCount,
      expectedWindowCount,
      actualWindowCount,
      expectedWindow: expected
        .slice(startIndex, startIndex + Math.min(expectedWindowCount, 4))
        .map(qname),
      actualWindow: actual
        .slice(startIndex, startIndex + Math.min(actualWindowCount, 4))
        .map(qname),
      truncated: expectedWindowCount > 4 || actualWindowCount > 4,
    };
  };
  const firstNode = (a: unknown, b: unknown, depth = 0, settingsPart = false): unknown => {
    const before = node(a);
    const after = node(b);
    if (!before || !after || depth > 80) return { kind: 'unreadable' };
    const summary = {
      expectedElement: safeName(before[1]),
      actualElement: safeName(after[1]),
      namespaceEqual: before[0] === after[0],
      elementNameEqual: before[1] === after[1],
      expectedAttributeCount: before[2].length,
      actualAttributeCount: after[2].length,
      expectedChildCount: before[3].length,
      actualChildCount: after[3].length,
      depth,
    };
    if (before[0] !== after[0] || before[1] !== after[1])
      return { ...summary, kind: 'element-name' };
    if (!equal(before[2], after[2])) {
      const index = Array.from({ length: Math.max(before[2].length, after[2].length) }).findIndex(
        (_, index) => !equal(before[2][index], after[2][index]),
      );
      const a = before[2][index];
      const b = after[2][index];
      return {
        ...summary,
        kind: 'attribute',
        expectedAttribute: a ? safeName(a[1]) : null,
        actualAttribute: b ? safeName(b[1]) : null,
        attributeNamespaceEqual: a && b ? a[0] === b[0] : null,
        attributeNameEqual: a && b ? a[1] === b[1] : null,
        attributeValueEqual: a && b ? equal(a[2], b[2]) : null,
      };
    }
    if (before[3].length !== after[3].length)
      return {
        ...summary,
        kind: 'child-count',
        ...(settingsPart && depth === 0 && before[0] === wordNamespace && before[1] === 'settings'
          ? { settingsChildren: settingsChildren(before, after) }
          : {}),
      };
    for (let index = 0; index < before[3].length; index++) {
      const a = before[3][index];
      const b = after[3][index];
      if (equal(a, b)) continue;
      if (typeof a === 'string' || typeof b === 'string')
        return { ...summary, kind: 'text', textEqual: false };
      return firstNode(a, b, depth + 1);
    }
    return { ...summary, kind: 'equal' };
  };
  try {
    if (!left || !right || left.length > 32_000_000 || right.length > 32_000_000)
      return { kind: 'unreadable' };
    const support = (proof: string) => {
      const value: unknown = JSON.parse(proof);
      if (!Array.isArray(value) || value.length !== 4 || !Array.isArray(value[3])) return null;
      const parts: unknown[] = value[3];
      if (
        parts.length > 16 ||
        !parts.every(
          (entry) => Array.isArray(entry) && entry.length === 2 && typeof entry[0] === 'string',
        )
      )
        return null;
      const result = new Map(parts as [string, unknown][]);
      return result.size === parts.length ? result : null;
    };
    const before = support(left);
    const after = support(right);
    if (!before || !after) return { kind: 'unreadable' };
    const partNames = [...new Set([...before.keys(), ...after.keys()])].sort();
    for (const name of partNames) {
      if (equal(before.get(name), after.get(name))) continue;
      return {
        expectedPartCount: before.size,
        actualPartCount: after.size,
        part: safePart(name),
        expectedPresent: before.has(name),
        actualPresent: after.has(name),
        firstNode:
          before.has(name) && after.has(name)
            ? firstNode(before.get(name), after.get(name), 0, name === '/word/settings.xml')
            : null,
      };
    }
    return { kind: 'equal', expectedPartCount: before.size, actualPartCount: after.size };
  } catch {
    return { kind: 'unreadable' };
  }
}

// A classification change needs only the old context proof's shallow shape.
// FlatOPC names and paragraph contents are never returned. Do not recreate the
// writable parser here: this summary cannot authorize or explain away a write.
function headingContextShape(fingerprint: string): Record<string, unknown> {
  const packageNamespace = 'http://schemas.microsoft.com/office/2006/xmlPackage';
  const wordNamespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const webextensionNamespace =
    'http://schemas.microsoft.com/office/webextensions/webextension/2010/11';
  const xmlnsNamespace = 'http://www.w3.org/2000/xmlns/';
  type Node = [string, string, unknown[], unknown[]];
  const node = (value: unknown): Node | undefined =>
    Array.isArray(value) &&
    value.length === 4 &&
    typeof value[0] === 'string' &&
    typeof value[1] === 'string' &&
    Array.isArray(value[2]) &&
    value[2].length <= 100_000 &&
    Array.isArray(value[3]) &&
    value[3].length <= 100_000
      ? (value as Node)
      : undefined;
  const is = (value: Node | undefined, namespace: string, name: string) =>
    value?.[0] === namespace && value[1] === name;
  const partCategory = (name: string | undefined): string => {
    for (const category of [
      'document',
      'styles',
      'settings',
      'fontTable',
      'webSettings',
      'numbering',
      'footnotes',
      'endnotes',
      'comments',
      'commentsExtended',
      'commentsIds',
    ])
      if (name === `/word/${category}.xml`) return category;
    if (/^\/word\/header[1-9]\d*\.xml$/u.test(name ?? '')) return 'header';
    if (/^\/word\/footer[1-9]\d*\.xml$/u.test(name ?? '')) return 'footer';
    if (/^\/word\/theme\/theme[1-9]\d*\.xml$/u.test(name ?? '')) return 'theme';
    if (name === '/word/webextensions/taskpanes.xml') return 'taskpanes';
    if (/^\/word\/webextensions\/webextension\d*\.xml$/u.test(name ?? '')) return 'webextension';
    if (name === '/_rels/.rels' || name === '/word/_rels/document.xml.rels') return 'relationships';
    return 'Other';
  };
  const childCategory = (value: unknown): string => {
    const child = node(value);
    if (!child || child[0] !== wordNamespace) return 'Other';
    if (['pPr', 'r', 'bookmarkStart', 'bookmarkEnd', 'proofErr'].includes(child[1]))
      return child[1];
    if (['fldSimple', 'fldChar', 'instrText'].includes(child[1])) return 'field';
    if (['commentRangeStart', 'commentRangeEnd', 'commentReference'].includes(child[1]))
      return 'comment';
    if (['ins', 'del', 'moveFrom', 'moveTo', 'pPrChange', 'rPrChange'].includes(child[1]))
      return 'revision';
    return 'Other';
  };
  const webextensionCategories = [
    'reference',
    'alternateReferences',
    'properties',
    'bindings',
    'snapshot',
    'extLst',
    'Other',
  ] as const;
  type WebextensionCategory = (typeof webextensionCategories)[number];
  const webextensionCategory = (child: Node): WebextensionCategory => {
    // Names are compared with a fixed schema only. Keep known extra names
    // visible even under a mismatched namespace, which is reported separately.
    if (child[1] === 'snapshot' || child[1] === 'extLst') return child[1];
    return child[0] === webextensionNamespace &&
      webextensionCategories.some((name) => name !== 'Other' && name === child[1])
      ? (child[1] as WebextensionCategory)
      : 'Other';
  };
  const retainedShape = (element: Node) => ({
    namespaceMatches: element[0] === webextensionNamespace,
    retainedAttributeCount: element[2].length,
    retainedAttributesOnlyXmlnsOrNone: element[2].every(
      (entry) =>
        Array.isArray(entry) &&
        entry.length === 3 &&
        entry[0] === xmlnsNamespace &&
        typeof entry[1] === 'string',
    ),
    childElementCount: element[3].filter((value) => node(value)).length,
    nonEmptyTextCount: element[3].filter(
      (value) => typeof value === 'string' && value.trim().length > 0,
    ).length,
    otherChildCount: element[3].filter((value) => !node(value) && typeof value !== 'string').length,
  });
  const webextensionShape = (content: Node | undefined): Record<string, unknown> => {
    if (!content) return { kind: 'unreadable' };
    const children = content[3].map(node).filter((value): value is Node => !!value);
    const childCounts = Object.fromEntries(
      webextensionCategories.map((name) => [name, 0]),
    ) as Record<WebextensionCategory, number>;
    for (const child of children) childCounts[webextensionCategory(child)] += 1;
    const extraShapes = (name: 'snapshot' | 'extLst') =>
      children
        .filter((child) => child[1] === name)
        .slice(0, 2)
        .map(retainedShape);
    return {
      rootNameMatches: content[1] === 'webextension',
      ...retainedShape(content),
      // Existing canonical proofs omit xmlns and known volatile attributes.
      // These are retained counts, never a claim about raw XML attributes.
      attributeProof: 'canonical-filtered',
      elementChildren: children.slice(0, 8).map(webextensionCategory),
      omittedElementChildren: Math.max(0, children.length - 8),
      childCounts,
      snapshot: extraShapes('snapshot'),
      omittedSnapshots: Math.max(0, childCounts.snapshot - 2),
      extLst: extraShapes('extLst'),
      omittedExtLists: Math.max(0, childCounts.extLst - 2),
    };
  };
  const partContent = (part: Node): Node | undefined => {
    if (part[3].length !== 1) return undefined;
    const xmlData = node(part[3][0]);
    return xmlData && is(xmlData, packageNamespace, 'xmlData') && xmlData[3].length === 1
      ? node(xmlData[3][0])
      : undefined;
  };
  try {
    if (typeof fingerprint !== 'string' || fingerprint.length > MAX_HEADING_REVISION_LENGTH)
      return { kind: 'unreadable' };
    const root = node(JSON.parse(fingerprint));
    if (!root || !is(root, packageNamespace, 'package')) return { kind: 'unreadable' };
    let document: Node | undefined;
    let webextensionPartCount = 0;
    let webextensionSummary: Record<string, unknown> | undefined;
    const parts = root[3].slice(0, 16).map((value) => {
      const part = node(value);
      if (!part || !is(part, packageNamespace, 'part')) return 'Other';
      const attribute = part[2].find(
        (entry) =>
          Array.isArray(entry) &&
          entry.length === 3 &&
          entry[0] === packageNamespace &&
          entry[1] === 'name',
      );
      const name =
        Array.isArray(attribute) && typeof attribute[2] === 'string' ? attribute[2] : undefined;
      const category = partCategory(name);
      if (name === '/word/document.xml') {
        const content = partContent(part);
        if (is(content, wordNamespace, 'document')) document = content;
      }
      if (category === 'webextension') {
        webextensionPartCount += 1;
        webextensionSummary ??= webextensionShape(partContent(part));
      }
      return category;
    });
    const body = document?.[3]
      .slice(0, 8)
      .map(node)
      .find((child) => is(child, wordNamespace, 'body'));
    const paragraph = body?.[3]
      .slice(0, 8)
      .map(node)
      .find((child) => is(child, wordNamespace, 'p'));
    return {
      partCount: root[3].length,
      parts,
      omittedParts: Math.max(0, root[3].length - parts.length),
      documentChildCount: document?.[3].length ?? null,
      bodyChildCount: body?.[3].length ?? null,
      paragraphChildCount: paragraph?.[3].length ?? null,
      paragraphChildren: paragraph?.[3].slice(0, 8).map(childCategory) ?? [],
      omittedParagraphChildren: paragraph ? Math.max(0, paragraph[3].length - 8) : 0,
      ...(webextensionSummary
        ? {
            webextension: {
              partCount: webextensionPartCount,
              omittedWebextensionParts: Math.max(0, webextensionPartCount - 1),
              ...webextensionSummary,
            },
          }
        : {}),
    };
  } catch {
    return { kind: 'unreadable' };
  }
}

// Temporary DEV-only comparison. Parse only existing preview/receipt/readback data;
// never reread Word, emit proof contents, or change the authoritative guard.
function headingSelectionDifference(
  expected: SelectionSnapshot,
  actual: SelectionSnapshot,
  phase: HeadingSelectionDiagnosticPhase,
): unknown {
  // Check the opaque revision before any field serialization. Cache its validated
  // primitive value so a changing accessor cannot supply a toJSON object later.
  const expectedRevision = expected.revision;
  const actualRevision = actual.revision;
  if (
    typeof expectedRevision !== 'string' ||
    typeof actualRevision !== 'string' ||
    expectedRevision.length > MAX_HEADING_REVISION_LENGTH ||
    actualRevision.length > MAX_HEADING_REVISION_LENGTH
  )
    throw new Error('Invalid diagnostic revision.');
  const expectedParagraphs = expected.documentParagraphs ?? [];
  const actualParagraphs = actual.documentParagraphs ?? [];
  if (
    !Array.isArray(expectedParagraphs) ||
    !Array.isArray(actualParagraphs) ||
    expectedParagraphs.length > MAX_DOCUMENT_PARAGRAPHS ||
    actualParagraphs.length > MAX_DOCUMENT_PARAGRAPHS
  )
    throw new Error('Invalid diagnostic paragraphs.');
  const firstField =
    (
      [
        'documentId',
        'kind',
        'targetId',
        'revision',
        'text',
        'fontSize',
        'bold',
        'paragraphs',
        'documentParagraphs',
        'values',
        'cellTypes',
        'rowScope',
        'sheetLayout',
        'printSettings',
      ] as const
    ).find(
      (field) =>
        JSON.stringify([field === 'revision' ? expectedRevision : expected[field]]) !==
        JSON.stringify([field === 'revision' ? actualRevision : actual[field]]),
    ) ?? 'none';
  const equalParagraphField = (field: 'text' | 'style' | 'isListItem' | 'inTable') =>
    expectedParagraphs.length === actualParagraphs.length &&
    expectedParagraphs.every(
      (paragraph, index) => paragraph[field] === actualParagraphs[index]![field],
    );
  const parseRevision = (revision: string) => {
    try {
      if (revision.length > MAX_HEADING_REVISION_LENGTH) return null;
      const value = JSON.parse(revision) as {
        paragraphs?: unknown;
        structures?: [number, unknown, string][];
        contexts?: [number, string][];
      };
      const validIndex = (index: unknown) =>
        typeof index === 'number' &&
        Number.isSafeInteger(index) &&
        index >= 0 &&
        index < MAX_DOCUMENT_PARAGRAPHS;
      if (
        !value ||
        !Array.isArray(value.paragraphs) ||
        !Array.isArray(value.structures) ||
        !Array.isArray(value.contexts) ||
        value.paragraphs.length > MAX_DOCUMENT_PARAGRAPHS ||
        value.structures.length > MAX_DOCUMENT_PARAGRAPHS ||
        value.contexts.length > MAX_DOCUMENT_PARAGRAPHS ||
        !value.structures.every(
          (entry) =>
            Array.isArray(entry) &&
            entry.length === 3 &&
            validIndex(entry[0]) &&
            typeof entry[2] === 'string',
        ) ||
        new Set(value.structures.map((entry) => entry[0])).size !== value.structures.length ||
        !value.contexts.every(
          (entry) =>
            Array.isArray(entry) &&
            entry.length === 2 &&
            validIndex(entry[0]) &&
            typeof entry[1] === 'string',
        ) ||
        new Set(value.contexts.map((entry) => entry[0])).size !== value.contexts.length
      )
        return null;
      return { paragraphs: value.paragraphs, xml: value.structures, context: value.contexts };
    } catch {
      return null;
    }
  };
  const before = parseRevision(expectedRevision);
  const after = parseRevision(actualRevision);
  const sourceSummary = () => ({
    pairedCount: 0,
    equalCount: 0,
    changedCount: 0,
    expectedOnlyCount: 0,
    actualOnlyCount: 0,
    originChangedCount: 0,
    remainingEqualCount: 0,
    remainingChangedCount: 0,
    unreadableCount: 0,
  });
  const proofSummary = { xml: sourceSummary(), context: sourceSummary() };
  type StateCount = { state: Record<string, unknown>; count: number };
  const expectedStates = new Map<string, StateCount>();
  const actualStates = new Map<string, StateCount>();
  let sidecarRelevant = false;
  let supportEqualCount = 0;
  let supportChangedCount = 0;
  let supportUnreadableCount = 0;
  let unpairedProofCount = 0;
  let presenceChangedCount = 0;
  const collectState = (value: DiagnosticPackage | null, states: Map<string, StateCount>) => {
    if (!value) return;
    const key = JSON.stringify(value.state);
    const previous = states.get(key);
    if (previous) previous.count += 1;
    else states.set(key, { state: value.state, count: 1 });
    sidecarRelevant ||= diagnosticSidecarParts.some((name) => value.parts.has(name));
  };
  const stateSummary = (states: Map<string, StateCount>) => {
    const first = states.values().next().value as StateCount | undefined;
    return {
      proofCount: [...states.values()].reduce((count, value) => count + value.count, 0),
      variantCount: states.size,
      firstStateProofCount: first?.count ?? 0,
      firstState: first?.state ?? null,
    };
  };
  const fingerprintRegion = (left: string | undefined, right: string | undefined) => {
    if (left === undefined || right === undefined || left === right) return null;
    try {
      const a: unknown = JSON.parse(left);
      const b: unknown = JSON.parse(right);
      if (Array.isArray(a) && Array.isArray(b) && a.length === 4 && b.length === 4) {
        const index = a.findIndex(
          (value, index) => JSON.stringify(value) !== JSON.stringify(b[index]),
        );
        return ['paragraph', 'styles', 'defaults', 'support'][index] ?? 'unknown';
      }
    } catch {
      // Opaque/invalid proofs remain opaque, with no content in the diagnostic.
    }
    return 'unknown';
  };
  let firstRevisionField = 'unreadable';
  let firstProof: Record<string, unknown> | null = null;
  if (before && after) {
    firstRevisionField =
      (['paragraphs', 'xml', 'context'] as const).find(
        (field) => JSON.stringify(before[field]) !== JSON.stringify(after[field]),
      ) ?? (expectedRevision === actualRevision ? 'none' : 'representation');
    for (const source of ['xml', 'context'] as const) {
      type Proof = [number, unknown, string] | [number, string];
      const a = new Map<number, Proof>(before[source].map((entry) => [entry[0], entry]));
      const b = new Map<number, Proof>(after[source].map((entry) => [entry[0], entry]));
      const indexes = [...new Set([...a.keys(), ...b.keys()])].sort((a, b) => a - b);
      for (const index of indexes) {
        const left = a.get(index);
        const right = b.get(index);
        const leftFingerprint = (source === 'xml' ? left?.[2] : left?.[1]) as string | undefined;
        const rightFingerprint = (source === 'xml' ? right?.[2] : right?.[1]) as string | undefined;
        const leftPackage = leftFingerprint ? diagnosticPackage(leftFingerprint, source) : null;
        const rightPackage = rightFingerprint ? diagnosticPackage(rightFingerprint, source) : null;
        collectState(leftPackage, expectedStates);
        collectState(rightPackage, actualStates);
        const summary = proofSummary[source];
        const equal = diagnosticEqual(left, right);
        if (!left) {
          summary.actualOnlyCount += 1;
          unpairedProofCount += 1;
        } else if (!right) {
          summary.expectedOnlyCount += 1;
          unpairedProofCount += 1;
        } else {
          summary.pairedCount += 1;
          if (equal) summary.equalCount += 1;
          else summary.changedCount += 1;
          if (source === 'xml' && !diagnosticEqual(left[1], right[1]))
            summary.originChangedCount += 1;
          if (leftPackage?.remainder != null && rightPackage?.remainder != null) {
            if (diagnosticEqual(leftPackage.remainder, rightPackage.remainder))
              summary.remainingEqualCount += 1;
            else summary.remainingChangedCount += 1;
            if (diagnosticEqual(leftPackage.remainingSupport, rightPackage.remainingSupport))
              supportEqualCount += 1;
            else supportChangedCount += 1;
            if (!diagnosticEqual(leftPackage.state.presence, rightPackage.state.presence))
              presenceChangedCount += 1;
          } else {
            summary.unreadableCount += 1;
            supportUnreadableCount += 1;
          }
        }
        // Aggregate every XML/context pair. Retain only the original first
        // detailed difference so counts cannot hide a later real change.
        if (equal || firstProof) continue;
        const region =
          source === 'context'
            ? leftFingerprint === rightFingerprint
              ? null
              : 'whole-package'
            : fingerprintRegion(leftFingerprint, rightFingerprint);
        const context =
          source === 'xml' && !left && right
            ? before.context.find(([contextIndex]) => contextIndex === index)
            : source === 'xml' && left && !right
              ? after.context.find(([contextIndex]) => contextIndex === index)
              : undefined;
        const expectedRejectionReason = context
          ? headingReadRejectionReason(expected, index)
          : null;
        const actualRejectionReason = context ? headingReadRejectionReason(actual, index) : null;
        firstProof = {
          source,
          index,
          expectedPresent: !!left,
          actualPresent: !!right,
          originEqual:
            source === 'xml' && left && right
              ? JSON.stringify(left[1]) === JSON.stringify(right[1])
              : null,
          fingerprintEqual: left && right ? leftFingerprint === rightFingerprint : null,
          fingerprintRegion: region,
          ...(region === 'support'
            ? { support: headingSupportDiagnostic(leftFingerprint, rightFingerprint) }
            : {}),
          ...(context
            ? {
                contextSummary: {
                  side: !left ? 'expected' : 'actual',
                  ...headingContextShape(context[1]),
                  ...(expectedRejectionReason !== null || actualRejectionReason !== null
                    ? { expectedRejectionReason, actualRejectionReason }
                    : {}),
                },
              }
            : {}),
        };
      }
    }
  }
  return {
    phase,
    firstField,
    documentIdEqual: expected.documentId === actual.documentId,
    expectedCount: expectedParagraphs.length,
    actualCount: actualParagraphs.length,
    textEqual: equalParagraphField('text'),
    styleEqual: equalParagraphField('style'),
    listEqual: equalParagraphField('isListItem'),
    tableEqual: equalParagraphField('inTable'),
    revisionEqual: expectedRevision === actualRevision,
    firstRevisionField,
    expectedXmlCount: before?.xml.length ?? null,
    actualXmlCount: after?.xml.length ?? null,
    expectedContextCount: before?.context.length ?? null,
    actualContextCount: after?.context.length ?? null,
    firstProof,
    ...(before && after ? { proofSummary } : {}),
    ...(sidecarRelevant
      ? {
          sidecarSummary: {
            proofData: 'canonical-filtered',
            presenceChangedCount,
            remainingSupportEqual:
              supportUnreadableCount || unpairedProofCount
                ? null
                : supportEqualCount + supportChangedCount > 0
                  ? supportChangedCount === 0
                  : null,
            remainingSupportEqualCount: supportEqualCount,
            remainingSupportChangedCount: supportChangedCount,
            unreadableProofCount: supportUnreadableCount,
            unpairedProofCount,
            expected: stateSummary(expectedStates),
            actual: stateSummary(actualStates),
          },
        }
      : {}),
  };
}
