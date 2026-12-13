import { readFileSync } from 'node:fs';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import {
  fingerprintHeadingContext,
  inspectHeadingOoxml,
} from '../../src/adapters/office/heading-ooxml';
import {
  headingPackage,
  incidentalWordParts,
  installXmlDom,
  paragraphXml,
  parseXml,
  part,
  PKG,
  REL,
  serializeXml,
} from '../../src/adapters/office/heading-ooxml.test-support';
import type { SelectionSnapshot } from '../../src/core/contracts';
import {
  headingSelectionDiagnostic,
  MAX_HEADING_SELECTION_DIAGNOSTIC_LENGTH,
  type HeadingSelectionDiagnosticPhase,
} from '../../src/core/document-style-diagnostic';
import { MAX_DOCUMENT_PARAGRAPHS } from '../../src/core/selection';

type CanonicalNode = [string, string, [string, string, unknown][], unknown[]];
const namespace = 'PRIVATE_NAMESPACE';
const packageNamespace = 'http://schemas.microsoft.com/office/2006/xmlPackage';
const wordNamespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const webextensionNamespace =
  'http://schemas.microsoft.com/office/webextensions/webextension/2010/11';
const settings = (value: string): CanonicalNode => [
  namespace,
  'settings',
  [],
  [[namespace, 'zoom', [[namespace, 'percent', value]], []]],
];
const proof = (node: CanonicalNode, part = '/word/settings.xml') =>
  JSON.stringify(['PRIVATE_BODY', 'PRIVATE_STYLE', 'PRIVATE_DEFAULT', [[part, node]]]);
const settingsRoot = (children: CanonicalNode[]): CanonicalNode => [
  wordNamespace,
  'settings',
  [],
  children,
];
const settingsChild = (
  name: string,
  childNamespace = wordNamespace,
  attributes: CanonicalNode[2] = [],
  children: unknown[] = [],
): CanonicalNode => [childNamespace, name, attributes, children];

function snapshot(fingerprint = proof(settings('PRIVATE_VALUE_BEFORE'))): SelectionSnapshot {
  const paragraphs = [
    { index: 0, text: 'PRIVATE_BODY', style: 'Normal' as const, isListItem: false, inTable: false },
  ];
  return {
    documentId: 'C:\\PRIVATE\\source.docx?token=SECRET',
    documentName: 'PRIVATE_NAME.docx',
    kind: 'text',
    targetId: 'document-body',
    targetLabel: 'PRIVATE_LABEL',
    revision: JSON.stringify({
      paragraphs,
      structures: [[0, { hadParagraphProperties: false, styleId: null }, fingerprint]],
      contexts: [],
    }),
    documentParagraphs: paragraphs,
  };
}

function parseDiagnostic(message: string, label = 'heading-selection') {
  return JSON.parse(message.split(` [DEV ${label} `)[1]!.slice(0, -1));
}

function contextFingerprint(paragraphChildren: unknown[] = [], extraParts: string[] = []): string {
  const paragraph: CanonicalNode = [wordNamespace, 'p', [], paragraphChildren];
  const body: CanonicalNode = [wordNamespace, 'body', [], [paragraph]];
  const document: CanonicalNode = [wordNamespace, 'document', [], [body]];
  const part = (name: string, content: CanonicalNode): CanonicalNode => [
    packageNamespace,
    'part',
    [[packageNamespace, 'name', name]],
    [[packageNamespace, 'xmlData', [], [content]]],
  ];
  return JSON.stringify([
    packageNamespace,
    'package',
    [],
    [
      part('/word/document.xml', document),
      ...extraParts.map((name) => part(name, [namespace, 'PRIVATE_ELEMENT', [], ['PRIVATE_BODY']])),
    ],
  ]);
}

function asContext(value: SelectionSnapshot, fingerprint: string): SelectionSnapshot {
  return {
    ...value,
    revision: JSON.stringify({
      paragraphs: value.documentParagraphs,
      structures: [],
      contexts: [[0, fingerprint]],
    }),
  };
}

function webextensionContext(
  children: unknown[],
  attributes: CanonicalNode[2] = [],
  namespace = webextensionNamespace,
): string {
  const root = JSON.parse(contextFingerprint()) as CanonicalNode;
  root[3].push([
    packageNamespace,
    'part',
    [[packageNamespace, 'name', '/word/webextensions/webextension32768.xml']],
    [[packageNamespace, 'xmlData', [], [[namespace, 'webextension', attributes, children]]]],
  ]);
  return JSON.stringify(root);
}

afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

const sidecarNames = [
  '/word/webextensions/taskpanes.xml',
  '/word/webextensions/webextension.xml',
  '/word/webextensions/_rels/taskpanes.xml.rels',
];
const repositoryManifestId = readFileSync(
  new URL('../../manifests/office/manifest.xml', import.meta.url),
  'utf8',
).match(/<Id>([^<]+)<\/Id>/u)![1]!;
const paneRelationshipType =
  'http://schemas.microsoft.com/office/2011/relationships/webextensiontaskpanes';

function sidecarFixture(complex = false, zoomPercent = '100') {
  const paragraph = complex
    ? paragraphXml(
        '',
        '',
        '<w:bookmarkStart w:id="1" w:name="PRIVATE_BOOKMARK"/><w:r><w:t>PRIVATE_BODY</w:t></w:r><w:bookmarkEnd w:id="1"/>',
      )
    : paragraphXml('PRIVATE_BODY');
  const present = headingPackage(paragraph, {
    ...incidentalWordParts,
    extraParts:
      incidentalWordParts.extraParts +
      part('/word/settings.xml', `<w:settings><w:zoom w:percent="${zoomPercent}"/></w:settings>`),
  });
  const document = parseXml(present);
  for (const item of Array.from(document.getElementsByTagNameNS(PKG, 'part'))) {
    if (sidecarNames.includes(item.getAttributeNS(PKG, 'name') ?? ''))
      item.parentNode!.removeChild(item);
  }
  for (const relation of Array.from(document.getElementsByTagNameNS(REL, 'Relationship'))) {
    if (relation.getAttribute('Type') === paneRelationshipType)
      relation.parentNode!.removeChild(relation);
  }
  const absent = serializeXml(document);
  const fingerprint = complex
    ? fingerprintHeadingContext
    : (xml: string) => inspectHeadingOoxml(xml).fingerprint;
  return { present: fingerprint(present), absent: fingerprint(absent) };
}

function proofSet(xml: [number, string][], context: [number, string][] = []): SelectionSnapshot {
  const value = snapshot();
  value.revision = JSON.stringify({
    paragraphs: value.documentParagraphs,
    structures: xml.map(([index, fingerprint]) => [
      index,
      { hadParagraphProperties: false, styleId: null },
      fingerprint,
    ]),
    contexts: context,
  });
  return value;
}

function mutateFingerprint(
  fingerprint: string,
  source: 'xml' | 'context',
  change: (parts: [string, CanonicalNode][]) => void,
): string {
  const root = JSON.parse(fingerprint);
  if (source === 'xml') change(root[3]);
  else {
    const parts = (root[3] as CanonicalNode[]).map((item): [string, CanonicalNode] => [
      item[2].find(
        (attribute) => attribute[0] === packageNamespace && attribute[1] === 'name',
      )![2] as string,
      (item[3][0] as CanonicalNode)[3][0] as CanonicalNode,
    ]);
    change(parts);
  }
  return JSON.stringify(root);
}

function fixtureDiagnostic(expected: SelectionSnapshot, actual: SelectionSnapshot) {
  const message = headingSelectionDiagnostic(expected, actual, 'runner-pre-execute');
  expect(message).not.toMatch(/PRIVATE|SECRET|token|http:|26b5f5ec|9d85c88a/u);
  expect(Buffer.byteLength(message, 'utf8')).toBeLessThanOrEqual(
    MAX_HEADING_SELECTION_DIAGNOSTIC_LENGTH,
  );
  const result = parseDiagnostic(message);
  expect(result.status).toBeUndefined();
  return result;
}

describe('settings.xml直接子节点数量差异摘要', () => {
  it.each([
    ['start', 0],
    ['middle', 1],
    ['end', 2],
  ] as const)('在%s位置插入时只摘要固定QName及位置', (_position, index) => {
    const before = [settingsChild('view'), settingsChild('zoom')];
    const after = [...before];
    after.splice(index, 0, settingsChild('compat'));
    const result = fixtureDiagnostic(
      snapshot(proof(settingsRoot(before))),
      snapshot(proof(settingsRoot(after))),
    );

    expect(result.firstProof.support.firstNode.settingsChildren).toEqual({
      kind: 'insertion',
      startIndex: index,
      unchangedSuffixCount: before.length - index,
      expectedWindowCount: 0,
      actualWindowCount: 1,
      expectedWindow: [],
      actualWindow: [{ namespace: 'word', element: 'compat' }],
      truncated: false,
    });
  });

  it.each([
    ['start', 0],
    ['middle', 1],
    ['end', 2],
  ] as const)('在%s位置删除时只摘要固定QName及位置', (_position, index) => {
    const before = [settingsChild('view'), settingsChild('compat'), settingsChild('zoom')];
    const after = [...before];
    after.splice(index, 1);
    const result = fixtureDiagnostic(
      snapshot(proof(settingsRoot(before))),
      snapshot(proof(settingsRoot(after))),
    );

    expect(result.firstProof.support.firstNode.settingsChildren).toEqual({
      kind: 'deletion',
      startIndex: index,
      unchangedSuffixCount: before.length - index - 1,
      expectedWindowCount: 1,
      actualWindowCount: 0,
      expectedWindow: [{ namespace: 'word', element: before[index]![1] }],
      actualWindow: [],
      truncated: false,
    });
  });

  it('混合窗口保守归类为replacement-or-multiple', () => {
    const before = [
      settingsChild('view'),
      settingsChild('zoom'),
      settingsChild('rsids'),
      settingsChild('compat'),
    ];
    const after = [
      settingsChild('view'),
      settingsChild('compat'),
      settingsChild('rsids'),
      settingsChild('docId'),
      settingsChild('compat'),
    ];
    const result = fixtureDiagnostic(
      snapshot(proof(settingsRoot(before))),
      snapshot(proof(settingsRoot(after))),
    );

    expect(result.firstProof.support.firstNode.settingsChildren).toMatchObject({
      kind: 'replacement-or-multiple',
      startIndex: 1,
      unchangedSuffixCount: 1,
      expectedWindowCount: 2,
      actualWindowCount: 3,
      expectedWindow: [
        { namespace: 'word', element: 'zoom' },
        { namespace: 'word', element: 'rsids' },
      ],
      actualWindow: [
        { namespace: 'word', element: 'compat' },
        { namespace: 'word', element: 'rsids' },
        { namespace: 'word', element: 'docId' },
      ],
    });
  });

  it('截断QName窗口并将未知namespace和元素收敛到固定类别', () => {
    const before = [settingsChild('view')];
    const actual = [
      ...before,
      settingsChild('zoom', 'PRIVATE_NAMESPACE'),
      settingsChild('PRIVATE_ELEMENT', 'PRIVATE_NAMESPACE'),
      ...Array.from({ length: 5 }, () => settingsChild('compat')),
    ];
    const result = fixtureDiagnostic(
      snapshot(proof(settingsRoot(before))),
      snapshot(proof(settingsRoot(actual))),
    );
    const summary = result.firstProof.support.firstNode.settingsChildren;

    expect(summary).toMatchObject({
      kind: 'insertion',
      actualWindowCount: 7,
      actualWindow: [
        { namespace: 'Other', element: 'zoom' },
        { namespace: 'Other', element: 'Other' },
        { namespace: 'word', element: 'compat' },
        { namespace: 'word', element: 'compat' },
      ],
      truncated: true,
    });
  });

  it('不输出新增子节点中的属性、文本或值', () => {
    const before = [settingsChild('view')];
    const actual = [
      ...before,
      settingsChild(
        'compat',
        wordNamespace,
        [['PRIVATE_NAMESPACE', 'PRIVATE_ATTRIBUTE', 'PRIVATE_VALUE token=SECRET']],
        ['PRIVATE_TEXT token=SECRET'],
      ),
    ];
    const result = fixtureDiagnostic(
      snapshot(proof(settingsRoot(before))),
      snapshot(proof(settingsRoot(actual))),
    );

    expect(result.firstProof.support.firstNode.settingsChildren.actualWindow).toEqual([
      { namespace: 'word', element: 'compat' },
    ]);
  });

  it('超过直接子节点上限时使用固定limit类别', () => {
    const result = fixtureDiagnostic(
      snapshot(proof(settingsRoot([]))),
      snapshot(proof(settingsRoot(Array.from({ length: 129 }, () => settingsChild('compat'))))),
    );

    expect(result.firstProof.support.firstNode.settingsChildren).toEqual({ kind: 'limit' });
  });
});

describe('全文标题安全首差摘要', () => {
  it.each(['runner-pre-execute', 'adapter-before-apply', 'before-undo-assert'] as const)(
    '固定阶段 %s 复用首差结构且不输出正文、路径、namespace 或属性值',
    (phase) => {
      const expected = snapshot();
      const actual = snapshot(proof(settings('PRIVATE_VALUE_AFTER token=SECRET')));
      const before = structuredClone(expected);
      const after = structuredClone(actual);
      const message = headingSelectionDiagnostic(expected, actual, phase);
      expect(
        parseDiagnostic(message, phase === 'before-undo-assert' ? 'heading-undo' : undefined),
      ).toMatchObject({
        phase,
        firstField: 'revision',
        documentIdEqual: true,
        firstRevisionField: 'xml',
        firstProof: {
          source: 'xml',
          index: 0,
          originEqual: true,
          fingerprintEqual: false,
          fingerprintRegion: 'support',
          support: {
            part: '/word/settings.xml',
            firstNode: {
              kind: 'attribute',
              expectedElement: 'zoom',
              actualElement: 'zoom',
              expectedAttribute: 'percent',
              actualAttribute: 'percent',
              attributeValueEqual: false,
            },
          },
        },
      });
      expect(message).not.toMatch(/PRIVATE|SECRET|token|source\.docx/u);
      expect(Buffer.byteLength(message, 'utf8')).toBeLessThanOrEqual(
        MAX_HEADING_SELECTION_DIAGNOSTIC_LENGTH,
      );
      expect(expected).toEqual(before);
      expect(actual).toEqual(after);
    },
  );

  it.each(['part', 'element', 'attribute'] as const)('未知 %s 只输出 Other', (kind) => {
    const part = kind === 'part' ? 'C:\\PRIVATE\\proof.xml?token=SECRET' : '/word/settings.xml';
    const node = (value: string): CanonicalNode => [
      namespace,
      kind === 'element' ? 'PRIVATE_ELEMENT' : 'settings',
      [[namespace, kind === 'attribute' ? 'PRIVATE_ATTRIBUTE' : 'val', value]],
      [],
    ];
    const message = headingSelectionDiagnostic(
      snapshot(proof(node('PRIVATE_BEFORE'), part)),
      snapshot(proof(node('PRIVATE_AFTER'), part)),
      'runner-pre-execute',
    );
    const support = parseDiagnostic(message).firstProof.support;
    if (kind === 'part') expect(support.part).toBe('Other');
    else if (kind === 'element') expect(support.firstNode.expectedElement).toBe('Other');
    else expect(support.firstNode.expectedAttribute).toBe('Other');
    expect(message).not.toMatch(/PRIVATE|SECRET|token|proof\.xml/u);
    expect(message.length).toBeLessThanOrEqual(MAX_HEADING_SELECTION_DIAGNOSTIC_LENGTH);
  });

  it('同身份的损坏 revision 使用固定 unreadable 类别且不输出原载荷', () => {
    const expected = snapshot();
    const actual = snapshot();
    actual.revision = 'PRIVATE_MALFORMED token=SECRET';
    const message = headingSelectionDiagnostic(expected, actual, 'runner-pre-execute');
    expect(parseDiagnostic(message)).toMatchObject({
      firstField: 'revision',
      firstRevisionField: 'unreadable',
      actualXmlCount: null,
      actualContextCount: null,
      firstProof: null,
    });
    expect(message).not.toMatch(/PRIVATE|SECRET|token/u);
    expect(message.length).toBeLessThanOrEqual(MAX_HEADING_SELECTION_DIAGNOSTIC_LENGTH);
  });

  it.each(['expected', 'actual'] as const)(
    '同身份且 %s revision 为真实超限字符串时，在任何序列化前固定回退',
    (side) => {
      const expected = snapshot();
      const actual = snapshot();
      const oversized = 'P'.repeat(32_000_001);
      (side === 'expected' ? expected : actual).revision = oversized;
      const stringify = vi.spyOn(JSON, 'stringify');

      expect(headingSelectionDiagnostic(expected, actual, 'runner-pre-execute')).toBe(
        ' [DEV heading-selection {"phase":"runner-pre-execute","status":"unavailable"}]',
      );
      expect(stringify).not.toHaveBeenCalled();
    },
  );

  it.each(['expected', 'actual'] as const)(
    '%s revision 伪造 length/toJSON 时不读取 length、不调用 toJSON 或序列化',
    (side) => {
      const expected = snapshot();
      const actual = snapshot();
      const length = vi.fn(() => 32_000_001);
      const toJSON = vi.fn(() => 'PRIVATE token=SECRET');
      const revision = {
        get length() {
          return length();
        },
        toJSON,
      };
      (side === 'expected' ? expected : actual).revision = revision as unknown as string;
      const stringify = vi.spyOn(JSON, 'stringify');

      expect(headingSelectionDiagnostic(expected, actual, 'before-undo-assert')).toBe(
        ' [DEV heading-undo unavailable]',
      );
      expect(length).not.toHaveBeenCalled();
      expect(toJSON).not.toHaveBeenCalled();
      expect(stringify).not.toHaveBeenCalled();
    },
  );

  it('预检后固定使用已验证字符串，不再次读取可变化的 revision getter', () => {
    const expected = snapshot();
    const actual = snapshot();
    const validRevision = actual.revision;
    const toJSON = vi.fn(() => 'PRIVATE token=SECRET');
    let revisionReads = 0;
    const getter = vi.fn(() => (++revisionReads === 1 ? validRevision : { toJSON }));
    Object.defineProperty(actual, 'revision', { get: getter });

    const message = headingSelectionDiagnostic(expected, actual, 'before-undo-assert');
    expect(parseDiagnostic(message, 'heading-undo')).toMatchObject({
      phase: 'before-undo-assert',
      firstField: 'none',
      revisionEqual: true,
      firstRevisionField: 'none',
      firstProof: null,
    });
    expect(getter).toHaveBeenCalledTimes(1);
    expect(toJSON).not.toHaveBeenCalled();
    expect(message).not.toMatch(/PRIVATE|SECRET|token/u);
  });

  it.each(['malformed-node', 'too-many-parts', 'too-deep'] as const)(
    'support 的 %s 保持有界并使用固定 unreadable 类别',
    (kind) => {
      const expected = snapshot();
      let node = settings('PRIVATE_AFTER');
      let fingerprint: string;
      if (kind === 'malformed-node')
        fingerprint = JSON.stringify([
          'PRIVATE_BODY',
          'PRIVATE_STYLE',
          'PRIVATE_DEFAULT',
          [['/word/settings.xml', ['PRIVATE']]],
        ]);
      else if (kind === 'too-many-parts')
        fingerprint = JSON.stringify([
          'PRIVATE_BODY',
          'PRIVATE_STYLE',
          'PRIVATE_DEFAULT',
          Array.from({ length: 17 }, (_, index) => [`PRIVATE_${index}`, node]),
        ]);
      else {
        let before = settings('PRIVATE_BEFORE');
        for (let index = 0; index < 82; index++) {
          before = [namespace, 'settings', [], [before]];
          node = [namespace, 'settings', [], [node]];
        }
        expected.revision = snapshot(proof(before)).revision;
        fingerprint = proof(node);
      }
      const message = headingSelectionDiagnostic(
        expected,
        snapshot(fingerprint),
        'adapter-before-apply',
      );
      const support = parseDiagnostic(message).firstProof.support;
      expect(kind === 'too-many-parts' ? support : support.firstNode).toEqual({
        kind: 'unreadable',
      });
      expect(message).not.toMatch(/PRIVATE|SECRET|token/u);
      expect(message.length).toBeLessThanOrEqual(MAX_HEADING_SELECTION_DIAGNOSTIC_LENGTH);
    },
  );

  it.each(['runner-pre-execute', 'adapter-before-apply', 'before-undo-assert'] as const)(
    '%s 的抛错 getter 使用固定回退，不输出异常正文',
    (phase) => {
      const expected = snapshot();
      Object.defineProperty(expected, 'documentParagraphs', {
        get() {
          throw new Error('PRIVATE token=SECRET');
        },
      });
      const message = headingSelectionDiagnostic(expected, snapshot(), phase);
      expect(message).toBe(
        phase === 'before-undo-assert'
          ? ' [DEV heading-undo unavailable]'
          : ` [DEV heading-selection {"phase":"${phase}","status":"unavailable"}]`,
      );
    },
  );

  it('超出段落上限或未知阶段时使用固定回退', () => {
    const expected = snapshot();
    expected.documentParagraphs = Array(MAX_DOCUMENT_PARAGRAPHS + 1).fill(
      expected.documentParagraphs![0],
    );
    expect(headingSelectionDiagnostic(expected, snapshot(), 'adapter-before-apply')).toBe(
      ' [DEV heading-selection {"phase":"adapter-before-apply","status":"unavailable"}]',
    );
    expect(
      headingSelectionDiagnostic(
        snapshot(),
        snapshot(),
        'PRIVATE token=SECRET' as HeadingSelectionDiagnosticPhase,
      ),
    ).toBe(' [DEV heading-selection {"phase":"unavailable","status":"unavailable"}]');
  });

  it('最终序列化异常或摘要超过 4KB 时仍只返回固定安全回退', () => {
    const expected = snapshot();
    const actual = snapshot(proof(settings('PRIVATE_AFTER')));
    const stringify = JSON.stringify;
    let failSerialization = false;
    vi.spyOn(JSON, 'stringify').mockImplementation((value, ...args) => {
      if (value && typeof value === 'object' && 'phase' in value) {
        if (failSerialization) throw new Error('PRIVATE token=SECRET');
        return 'PRIVATE'.repeat(MAX_HEADING_SELECTION_DIAGNOSTIC_LENGTH);
      }
      return stringify(value, ...args);
    });
    const fallback =
      ' [DEV heading-selection {"phase":"runner-pre-execute","status":"unavailable"}]';
    expect(headingSelectionDiagnostic(expected, actual, 'runner-pre-execute')).toBe(fallback);
    failSerialization = true;
    expect(headingSelectionDiagnostic(expected, actual, 'runner-pre-execute')).toBe(fallback);
  });

  it.each(['expected', 'actual'] as const)(
    '%s context 与另一侧 xml 分类迁移时只追加现有 proof 的固定形状摘要',
    (side) => {
      const children = [
        'pPr',
        'r',
        'bookmarkStart',
        'bookmarkEnd',
        'proofErr',
        'fldSimple',
        'commentRangeStart',
        'ins',
        'PRIVATE_ELEMENT',
      ].map((name): CanonicalNode => [
        wordNamespace,
        name,
        [[namespace, 'PRIVATE_ATTRIBUTE', 'SECRET']],
        ['PRIVATE_BODY'],
      ]);
      const fingerprint = contextFingerprint(children, [
        '/word/comments.xml',
        '/word/commentsExtended.xml',
        '/word/commentsIds.xml',
        '/word/header123.xml',
        '/word/footer2.xml',
        'C:\\PRIVATE\\secret.docx?token=SECRET',
      ]);
      const expected = side === 'expected' ? asContext(snapshot(), fingerprint) : snapshot();
      const actual = side === 'actual' ? asContext(snapshot(), fingerprint) : snapshot();
      const message = headingSelectionDiagnostic(expected, actual, 'runner-pre-execute');
      expect(parseDiagnostic(message).firstProof).toMatchObject({
        source: 'xml',
        index: 0,
        expectedPresent: side !== 'expected',
        actualPresent: side !== 'actual',
        contextSummary: {
          side,
          partCount: 7,
          parts: [
            'document',
            'comments',
            'commentsExtended',
            'commentsIds',
            'header',
            'footer',
            'Other',
          ],
          omittedParts: 0,
          documentChildCount: 1,
          bodyChildCount: 1,
          paragraphChildCount: 9,
          paragraphChildren: [
            'pPr',
            'r',
            'bookmarkStart',
            'bookmarkEnd',
            'proofErr',
            'field',
            'comment',
            'revision',
          ],
          omittedParagraphChildren: 1,
        },
      });
      expect(message).not.toMatch(/PRIVATE|SECRET|token|secret\.docx|ATTRIBUTE|ELEMENT|BODY/u);
      expect(message.length).toBeLessThanOrEqual(MAX_HEADING_SELECTION_DIAGNOSTIC_LENGTH);
    },
  );

  it('context 形状最多输出16个部件和8个段落子节点，未知namespace只归为Other', () => {
    const children = Array.from({ length: 12 }, (): CanonicalNode => [
      namespace,
      'bookmarkStart',
      [],
      [],
    ]);
    const fingerprint = contextFingerprint(
      children,
      Array.from({ length: 19 }, (_, index) => `/word/header${index + 1}.xml`),
    );
    const message = headingSelectionDiagnostic(
      asContext(snapshot(), fingerprint),
      snapshot(),
      'adapter-before-apply',
    );
    const summary = parseDiagnostic(message).firstProof.contextSummary;
    expect(summary.partCount).toBe(20);
    expect(summary.parts).toEqual(['document', ...Array(15).fill('header')]);
    expect(summary.omittedParts).toBe(4);
    expect(summary.paragraphChildren).toEqual(Array(8).fill('Other'));
    expect(summary.omittedParagraphChildren).toBe(4);
    expect(message).not.toMatch(/PRIVATE|bookmarkStart/u);
    expect(message.length).toBeLessThanOrEqual(MAX_HEADING_SELECTION_DIAGNOSTIC_LENGTH);
  });

  it.each(['expected', 'actual'] as const)(
    '%s context 的webextension首次proof仅输出固定schema和有界形态，不输出XML名称、值或namespace',
    (side) => {
      const known = ['reference', 'alternateReferences', 'properties', 'bindings'].map(
        (name): CanonicalNode => [webextensionNamespace, name, [], []],
      );
      const fingerprint = webextensionContext(
        [
          ...known,
          [webextensionNamespace, 'snapshot', [], []],
          [
            namespace,
            'extLst',
            [[namespace, 'PRIVATE_ATTRIBUTE', 'PRIVATE_VALUE token=SECRET']],
            [[namespace, 'PRIVATE_ELEMENT', [], ['PRIVATE_NESTED']], 'PRIVATE_BODY'],
          ],
        ],
        [[namespace, 'PRIVATE_ID', 'PRIVATE_VALUE']],
      );
      const expected = side === 'expected' ? asContext(snapshot(), fingerprint) : snapshot();
      const actual = side === 'actual' ? asContext(snapshot(), fingerprint) : snapshot();
      (side === 'expected' ? expected : actual).documentStyleReadDiagnostics = [
        { index: 0, reason: 'webextension-child-count' },
      ];
      const before = structuredClone(expected);
      const after = structuredClone(actual);
      const message = headingSelectionDiagnostic(expected, actual, 'runner-pre-execute');
      const summary = parseDiagnostic(message).firstProof.contextSummary;
      expect(summary).toMatchObject({
        side,
        parts: ['document', 'webextension'],
        expectedRejectionReason: side === 'expected' ? 'webextension-child-count' : null,
        actualRejectionReason: side === 'actual' ? 'webextension-child-count' : null,
        webextension: {
          partCount: 1,
          omittedWebextensionParts: 0,
          rootNameMatches: true,
          namespaceMatches: true,
          attributeProof: 'canonical-filtered',
          retainedAttributeCount: 1,
          retainedAttributesOnlyXmlnsOrNone: false,
          childElementCount: 6,
          nonEmptyTextCount: 0,
          otherChildCount: 0,
          elementChildren: [
            'reference',
            'alternateReferences',
            'properties',
            'bindings',
            'snapshot',
            'extLst',
          ],
          omittedElementChildren: 0,
          childCounts: {
            reference: 1,
            alternateReferences: 1,
            properties: 1,
            bindings: 1,
            snapshot: 1,
            extLst: 1,
            Other: 0,
          },
          snapshot: [
            {
              namespaceMatches: true,
              retainedAttributeCount: 0,
              retainedAttributesOnlyXmlnsOrNone: true,
              childElementCount: 0,
              nonEmptyTextCount: 0,
              otherChildCount: 0,
            },
          ],
          extLst: [
            {
              namespaceMatches: false,
              retainedAttributeCount: 1,
              retainedAttributesOnlyXmlnsOrNone: false,
              childElementCount: 1,
              nonEmptyTextCount: 1,
              otherChildCount: 0,
            },
          ],
          omittedSnapshots: 0,
          omittedExtLists: 0,
        },
      });
      expect(message).not.toMatch(/PRIVATE|SECRET|token|32768|ATTRIBUTE|ELEMENT|NESTED|VALUE/u);
      expect(Buffer.byteLength(message, 'utf8')).toBeLessThanOrEqual(
        MAX_HEADING_SELECTION_DIAGNOSTIC_LENGTH,
      );
      expect(expected).toEqual(before);
      expect(actual).toEqual(after);
    },
  );

  it('webextension直接元素仅输出七种固定类别，已知额外节点明确记录namespace是否匹配', () => {
    const fingerprint = webextensionContext([
      [namespace, 'reference', [], []],
      [webextensionNamespace, 'PRIVATE_ELEMENT token=SECRET', [], []],
      [namespace, 'snapshot', [], []],
      [webextensionNamespace, 'extLst', [], []],
      'PRIVATE_BODY token=SECRET',
      ' \n\t',
      { PRIVATE_ELEMENT: 'SECRET' },
    ]);
    const message = headingSelectionDiagnostic(
      asContext(snapshot(), fingerprint),
      snapshot(),
      'runner-pre-execute',
    );
    const shape = parseDiagnostic(message).firstProof.contextSummary.webextension;
    expect(shape).toMatchObject({
      childElementCount: 4,
      nonEmptyTextCount: 1,
      otherChildCount: 1,
      elementChildren: ['Other', 'Other', 'snapshot', 'extLst'],
      childCounts: {
        reference: 0,
        alternateReferences: 0,
        properties: 0,
        bindings: 0,
        snapshot: 1,
        extLst: 1,
        Other: 2,
      },
      snapshot: [{ namespaceMatches: false }],
      extLst: [{ namespaceMatches: true }],
    });
    expect(message).not.toMatch(/PRIVATE|SECRET|token/u);
  });

  it('只报告canonical保留的属性数，不把已省略属性当作原始XML属性证明', () => {
    const fingerprint = webextensionContext([
      [
        webextensionNamespace,
        'snapshot',
        [['http://www.w3.org/2000/xmlns/', 'PRIVATE_PREFIX', 'PRIVATE_NAMESPACE']],
        [],
      ],
      [
        webextensionNamespace,
        'extLst',
        [[namespace, 'PRIVATE_ATTRIBUTE', { PRIVATE: 'SECRET' }]],
        [],
      ],
    ]);
    const message = headingSelectionDiagnostic(
      asContext(snapshot(), fingerprint),
      snapshot(),
      'adapter-before-apply',
    );
    const shape = parseDiagnostic(message).firstProof.contextSummary.webextension;
    expect(shape.attributeProof).toBe('canonical-filtered');
    expect(shape.snapshot).toEqual([
      {
        namespaceMatches: true,
        retainedAttributeCount: 1,
        retainedAttributesOnlyXmlnsOrNone: true,
        childElementCount: 0,
        nonEmptyTextCount: 0,
        otherChildCount: 0,
      },
    ]);
    expect(shape.extLst[0]).toMatchObject({
      retainedAttributeCount: 1,
      retainedAttributesOnlyXmlnsOrNone: false,
    });
    expect(message).not.toMatch(/PRIVATE|SECRET|http|PREFIX|ATTRIBUTE/u);
  });

  it('webextension列表最多8个直接元素，snapshot/extLst分别最多2项，计数与省略数仍完整且小于4KB', () => {
    const fingerprint = webextensionContext([
      ...Array.from({ length: 12 }, (): CanonicalNode => [
        webextensionNamespace,
        'snapshot',
        [],
        [],
      ]),
      ...Array.from({ length: 11 }, (): CanonicalNode => [webextensionNamespace, 'extLst', [], []]),
    ]);
    const message = headingSelectionDiagnostic(
      asContext(snapshot(), fingerprint),
      snapshot(),
      'before-undo-assert',
    );
    const shape = parseDiagnostic(message, 'heading-undo').firstProof.contextSummary.webextension;
    expect(shape.elementChildren).toEqual(Array(8).fill('snapshot'));
    expect(shape.childElementCount).toBe(23);
    expect(shape.omittedElementChildren).toBe(15);
    expect(shape.childCounts.snapshot).toBe(12);
    expect(shape.childCounts.extLst).toBe(11);
    expect(shape.snapshot).toHaveLength(2);
    expect(shape.extLst).toHaveLength(2);
    expect(shape.omittedSnapshots).toBe(10);
    expect(shape.omittedExtLists).toBe(9);
    expect(Buffer.byteLength(message, 'utf8')).toBeLessThanOrEqual(
      MAX_HEADING_SELECTION_DIAGNOSTIC_LENGTH,
    );
    expect(message).not.toMatch(/PRIVATE|SECRET|token/u);
  });

  it.each(['malformed-content', 'wrong-xmlData-namespace', 'oversized-attributes'] as const)(
    'webextension的%s只得到固定unreadable，不输出原载荷',
    (kind) => {
      const root = JSON.parse(webextensionContext([])) as CanonicalNode;
      const extensionPart = root[3][1] as CanonicalNode;
      const data = extensionPart[3][0] as CanonicalNode;
      if (kind === 'malformed-content') data[3] = ['PRIVATE token=SECRET'];
      else if (kind === 'wrong-xmlData-namespace') data[0] = namespace;
      else (data[3][0] as CanonicalNode)[2] = Array(100_001).fill(['PRIVATE', 'PRIVATE', 'SECRET']);
      const message = headingSelectionDiagnostic(
        asContext(snapshot(), JSON.stringify(root)),
        snapshot(),
        'runner-pre-execute',
      );
      expect(parseDiagnostic(message).firstProof.contextSummary.webextension).toEqual({
        partCount: 1,
        omittedWebextensionParts: 0,
        kind: 'unreadable',
      });
      expect(message).not.toMatch(/PRIVATE|SECRET|token/u);
      expect(message.length).toBeLessThanOrEqual(MAX_HEADING_SELECTION_DIAGNOSTIC_LENGTH);
    },
  );

  it('多个已知附件仅摘要第一份并保留数量，未知路径或第17份包部件不会进入形态摘要', () => {
    const root = JSON.parse(
      webextensionContext([[webextensionNamespace, 'snapshot', [], []]]),
    ) as CanonicalNode;
    const extensionPart = root[3][1] as CanonicalNode;
    root[3].push(structuredClone(extensionPart));
    const unknownPart = structuredClone(extensionPart);
    unknownPart[2][0]![2] = 'C:\\PRIVATE\\webextension.xml?token=SECRET';
    root[3].push(unknownPart);
    const message = headingSelectionDiagnostic(
      asContext(snapshot(), JSON.stringify(root)),
      snapshot(),
      'runner-pre-execute',
    );
    const summary = parseDiagnostic(message).firstProof.contextSummary;
    expect(summary.parts).toEqual(['document', 'webextension', 'webextension', 'Other']);
    expect(summary.webextension).toMatchObject({ partCount: 2, omittedWebextensionParts: 1 });
    expect(summary.webextension.snapshot).toHaveLength(1);
    expect(message).not.toMatch(/PRIVATE|SECRET|token/u);

    const bounded = JSON.parse(
      contextFingerprint([], Array(15).fill('/word/header1.xml')),
    ) as CanonicalNode;
    bounded[3].push(extensionPart);
    const boundedMessage = headingSelectionDiagnostic(
      asContext(snapshot(), JSON.stringify(bounded)),
      snapshot(),
      'runner-pre-execute',
    );
    const boundedSummary = parseDiagnostic(boundedMessage).firstProof.contextSummary;
    expect(boundedSummary.omittedParts).toBe(1);
    expect(boundedSummary.webextension).toBeUndefined();
  });

  it.each(['PRIVATE_MALFORMED token=SECRET', '["PRIVATE","package",[],[]]'])(
    '分类迁移中损坏context只输出固定unreadable：%s',
    (fingerprint) => {
      const message = headingSelectionDiagnostic(
        asContext(snapshot(), fingerprint),
        snapshot(),
        'runner-pre-execute',
      );
      expect(parseDiagnostic(message).firstProof.contextSummary).toEqual({
        side: 'expected',
        kind: 'unreadable',
      });
      expect(message).not.toMatch(/PRIVATE|SECRET|token/u);
    },
  );

  it('xml成员缺失但无同index context时保持旧undo首差结构', () => {
    const expected = asContext(snapshot(), contextFingerprint());
    const revision = JSON.parse(expected.revision);
    revision.contexts[0][0] = 1;
    expected.revision = JSON.stringify(revision);
    const message = headingSelectionDiagnostic(expected, snapshot(), 'before-undo-assert');
    expect(parseDiagnostic(message, 'heading-undo').firstProof).toEqual({
      source: 'xml',
      index: 0,
      expectedPresent: false,
      actualPresent: true,
      originEqual: null,
      fingerprintEqual: null,
      fingerprintRegion: null,
    });
  });

  it.each(['expected', 'actual'] as const)('%s 的同次读取拒绝原因只在分类迁移中输出', (side) => {
    const expected = side === 'expected' ? asContext(snapshot(), contextFingerprint()) : snapshot();
    const actual = side === 'actual' ? asContext(snapshot(), contextFingerprint()) : snapshot();
    const context = side === 'expected' ? expected : actual;
    context.documentStyleReadDiagnostics = [{ index: 0, reason: 'body-boundary-attribute-count' }];
    const message = headingSelectionDiagnostic(expected, actual, 'runner-pre-execute');
    expect(parseDiagnostic(message).firstProof.contextSummary).toMatchObject({
      side,
      expectedRejectionReason: side === 'expected' ? 'body-boundary-attribute-count' : null,
      actualRejectionReason: side === 'actual' ? 'body-boundary-attribute-count' : null,
    });
    const plain = snapshot(proof(settings('PRIVATE_AFTER')));
    plain.documentStyleReadDiagnostics = context.documentStyleReadDiagnostics;
    expect(headingSelectionDiagnostic(snapshot(), plain, 'runner-pre-execute')).not.toContain(
      'RejectionReason',
    );
    expect(message).not.toMatch(/PRIVATE|SECRET|token/u);
  });

  it.each(['reason', 'index', 'duplicate-index', 'oversized'] as const)(
    '拒绝元数据的 %s 无效时只输出 unexpected',
    (kind) => {
      const expected = asContext(snapshot(), contextFingerprint());
      expected.documentStyleReadDiagnostics =
        kind === 'oversized'
          ? Array.from({ length: MAX_DOCUMENT_PARAGRAPHS + 1 }, () => ({
              index: 0,
              reason: 'expected-text' as const,
            }))
          : kind === 'duplicate-index'
            ? [
                { index: 0, reason: 'expected-text' },
                { index: 0, reason: 'expected-style' },
              ]
            : [
                {
                  index: kind === 'index' ? -1 : 0,
                  reason: (kind === 'reason'
                    ? 'PRIVATE token=SECRET'
                    : 'expected-text') as 'expected-text',
                },
              ];
      const message = headingSelectionDiagnostic(expected, snapshot(), 'runner-pre-execute');
      expect(parseDiagnostic(message).firstProof.contextSummary.expectedRejectionReason).toBe(
        'unexpected',
      );
      expect(message).not.toMatch(/PRIVATE|SECRET|token/u);
      expect(message.length).toBeLessThanOrEqual(MAX_HEADING_SELECTION_DIAGNOSTIC_LENGTH);
    },
  );

  it('拒绝元数据不序列化 toJSON，抛错 getter 固定安全回退', () => {
    const expected = asContext(snapshot(), contextFingerprint());
    const toJSON = vi.fn(() => 'PRIVATE token=SECRET');
    expected.documentStyleReadDiagnostics = [
      { index: 0, reason: { toJSON } as unknown as 'expected-text' },
    ];
    let message = headingSelectionDiagnostic(expected, snapshot(), 'before-undo-assert');
    expect(
      parseDiagnostic(message, 'heading-undo').firstProof.contextSummary.expectedRejectionReason,
    ).toBe('unexpected');
    expect(toJSON).not.toHaveBeenCalled();
    Object.defineProperty(expected, 'documentStyleReadDiagnostics', {
      get() {
        throw new Error('PRIVATE token=SECRET');
      },
    });
    message = headingSelectionDiagnostic(expected, snapshot(), 'before-undo-assert');
    expect(message).toBe(' [DEV heading-undo unavailable]');
  });
});

describe('全文标题所有proof与固定附件链诊断', () => {
  beforeEach(installXmlDom);

  it.each([
    ['xml', false],
    ['context', true],
  ] as const)('%s的完整附件链出现或消失仅扣除固定三部件和准确根关系', (source, complex) => {
    const fixture = sidecarFixture(complex);
    if (complex) {
      const complexXml = headingPackage(
        paragraphXml('', '', '<w:bookmarkStart w:id="1" w:name="PRIVATE_BOOKMARK"/>'),
        incidentalWordParts,
      );
      expect(() => inspectHeadingOoxml(complexXml)).toThrow();
    }
    const asProof = (fingerprint: string) =>
      source === 'xml' ? proofSet([[0, fingerprint]]) : proofSet([], [[0, fingerprint]]);
    for (const [left, right] of [
      [fixture.present, fixture.absent],
      [fixture.absent, fixture.present],
    ]) {
      const expected = asProof(left!);
      const actual = asProof(right!);
      const before = structuredClone(expected);
      const after = structuredClone(actual);
      const result = fixtureDiagnostic(expected, actual);
      expect(result.proofSummary[source]).toMatchObject({
        pairedCount: 1,
        changedCount: 1,
        remainingEqualCount: 1,
        remainingChangedCount: 0,
        unreadableCount: 0,
      });
      expect(result.sidecarSummary).toMatchObject({
        proofData: 'canonical-filtered',
        presenceChangedCount: 1,
        remainingSupportEqual: true,
        remainingSupportEqualCount: 1,
        remainingSupportChangedCount: 0,
        unreadableProofCount: 0,
        unpairedProofCount: 0,
      });
      const presentState = (
        left === fixture.present ? result.sidecarSummary.expected : result.sidecarSummary.actual
      ).firstState;
      expect(presentState).toEqual({
        presence: { taskpanes: true, webextension: true, relationships: true },
        rootRelations: { officeDocument: 1, webextensionTaskpanes: 1, Other: 0 },
        exactTaskpaneRelations: 1,
        projectionAvailable: true,
        extension: {
          propertyCount: 1,
          autoShowCount: 0,
          autoShowValue: 'absent',
          otherPropertyCount: 1,
          referenceStoreCategory: 'registry-developer',
          referenceMatchesRepositoryManifestId: false,
        },
      });
      const absentState = (
        left === fixture.absent ? result.sidecarSummary.expected : result.sidecarSummary.actual
      ).firstState;
      expect(absentState).toEqual({
        presence: { taskpanes: false, webextension: false, relationships: false },
        rootRelations: { officeDocument: 1, webextensionTaskpanes: 0, Other: 0 },
        exactTaskpaneRelations: 0,
        projectionAvailable: true,
        extension: null,
      });
      expect(expected).toEqual(before);
      expect(actual).toEqual(after);
    }
  });

  it.each(['absent', 'true', 'false', 'Other', 'duplicate'] as const)(
    'AutoShow的%s只输出固定值类别，未知属性仅计数',
    (kind) => {
      const fixture = sidecarFixture();
      const changed = mutateFingerprint(fixture.present, 'xml', (parts) => {
        const extension = parts.find(([name]) => name === sidecarNames[1])![1];
        const properties = extension[3].find(
          (child) => (child as CanonicalNode)[1] === 'properties',
        ) as CanonicalNode;
        const property = (name: string, value: string): CanonicalNode => [
          webextensionNamespace,
          'property',
          [
            ['', 'name', name],
            ['', 'value', value],
          ],
          [],
        ];
        properties[3] = [property('PRIVATE_CUSTOM token=SECRET', 'PRIVATE_VALUE')];
        if (kind !== 'absent')
          properties[3].push(
            property(
              'Office.AutoShowTaskpaneWithDocument',
              kind === 'Other' ? 'PRIVATE_VALUE' : kind,
            ),
          );
        if (kind === 'duplicate')
          properties[3].push(property('Office.AutoShowTaskpaneWithDocument', 'true'));
      });
      const result = fixtureDiagnostic(proofSet([[0, changed]]), proofSet([[0, fixture.absent]]));
      expect(result.sidecarSummary.expected.firstState.extension).toMatchObject({
        propertyCount: kind === 'absent' ? 1 : kind === 'duplicate' ? 3 : 2,
        autoShowCount: kind === 'absent' ? 0 : kind === 'duplicate' ? 2 : 1,
        autoShowValue: kind,
        otherPropertyCount: 1,
      });
    },
  );

  it.each(['repository', 'foreign', 'uppercase', 'missing'] as const)(
    'reference的%s身份只与仓库manifest精确比较，Registry/developer不代替身份',
    (kind) => {
      const fixture = sidecarFixture();
      const changed = mutateFingerprint(fixture.present, 'xml', (parts) => {
        const extension = parts.find(([name]) => name === sidecarNames[1])![1];
        const reference = extension[3].find(
          (child) => (child as CanonicalNode)[1] === 'reference',
        ) as CanonicalNode;
        reference[2] = reference[2].filter((attribute) => attribute[1] !== 'id');
        if (kind !== 'missing')
          reference[2].push([
            '',
            'id',
            kind === 'repository'
              ? repositoryManifestId
              : kind === 'uppercase'
                ? repositoryManifestId.toUpperCase()
                : 'PRIVATE_FOREIGN_ID token=SECRET',
          ]);
      });
      const result = fixtureDiagnostic(proofSet([[0, changed]]), proofSet([[0, fixture.absent]]));
      expect(result.sidecarSummary.expected.firstState.extension).toMatchObject({
        referenceStoreCategory: 'registry-developer',
        referenceMatchesRepositoryManifestId: kind === 'missing' ? null : kind === 'repository',
      });
    },
  );

  it('未知商店只输出Other，不泄露原值', () => {
    const fixture = sidecarFixture();
    const changed = mutateFingerprint(fixture.present, 'xml', (parts) => {
      const extension = parts.find(([name]) => name === sidecarNames[1])![1];
      const reference = extension[3].find(
        (child) => (child as CanonicalNode)[1] === 'reference',
      ) as CanonicalNode;
      reference[2].find((attribute) => attribute[1] === 'store')![2] = 'PRIVATE_STORE token=SECRET';
    });
    expect(
      fixtureDiagnostic(proofSet([[0, changed]]), proofSet([[0, fixture.absent]])).sidecarSummary
        .expected.firstState.extension.referenceStoreCategory,
    ).toBe('Other');
  });

  it.each(['xml', 'context'] as const)(
    '%s先出现附件差异后，后续设置、正文和样式差异仍全部统计',
    (source) => {
      const fixture = sidecarFixture(source === 'context', '95');
      const settingChange = mutateFingerprint(fixture.absent, source, (parts) => {
        const setting = parts.find(([name]) => name === '/word/settings.xml')![1];
        (setting[3][0] as CanonicalNode)[2][0]![2] = 'PRIVATE_PERCENT';
      });
      const bodyChange = JSON.parse(fixture.absent);
      if (source === 'xml') bodyChange[0] = 'PRIVATE_CHANGED_BODY';
      else {
        const document = (bodyChange[3] as CanonicalNode[]).find((item) =>
          item[2].some((attribute) => attribute[2] === '/word/document.xml'),
        )!;
        ((document[3][0] as CanonicalNode)[3][0] as CanonicalNode)[2].push([
          namespace,
          'PRIVATE_ATTRIBUTE',
          'PRIVATE_BODY',
        ]);
      }
      const styleChange = JSON.parse(fixture.absent);
      if (source === 'xml') styleChange[1] = 'PRIVATE_CHANGED_STYLE';
      else {
        const style = (styleChange[3] as CanonicalNode[]).find((item) =>
          item[2].some((attribute) => attribute[2] === '/word/styles.xml'),
        )!;
        ((style[3][0] as CanonicalNode)[3][0] as CanonicalNode)[2].push([
          namespace,
          'PRIVATE_ATTRIBUTE',
          'PRIVATE_STYLE',
        ]);
      }
      const expectedProofs: [number, string][] = [0, 1, 2, 3].map((index) => [
        index,
        fixture.present,
      ]);
      const actualProofs: [number, string][] = [
        [0, fixture.absent],
        [1, settingChange],
        [2, JSON.stringify(bodyChange)],
        [3, JSON.stringify(styleChange)],
      ];
      const result = fixtureDiagnostic(
        source === 'xml' ? proofSet(expectedProofs) : proofSet([], expectedProofs),
        source === 'xml' ? proofSet(actualProofs) : proofSet([], actualProofs),
      );
      expect(result.firstProof.index).toBe(0);
      expect(result.proofSummary[source]).toMatchObject({
        pairedCount: 4,
        changedCount: 4,
        remainingEqualCount: 1,
        remainingChangedCount: 3,
      });
      expect(result.sidecarSummary).toMatchObject({
        remainingSupportEqual: false,
        remainingSupportEqualCount: 3,
        remainingSupportChangedCount: 1,
      });
    },
  );

  it('12段R9形态累计6个xml和3个context且保留第一处详细差异，输出小于4KB', () => {
    const xml = sidecarFixture();
    const context = sidecarFixture(true);
    const expected = proofSet(
      [0, 1, 3, 5, 7, 9].map((index) => [index, xml.present]),
      [2, 6, 10].map((index) => [index, context.present]),
    );
    const actual = proofSet(
      [0, 1, 3, 5, 7, 9].map((index) => [index, xml.absent]),
      [2, 6, 10].map((index) => [index, context.absent]),
    );
    expected.documentParagraphs = Array.from({ length: 12 }, (_, index) => ({
      ...snapshot().documentParagraphs![0]!,
      index,
    }));
    actual.documentParagraphs = structuredClone(expected.documentParagraphs);
    const result = fixtureDiagnostic(expected, actual);
    expect(result).toMatchObject({ expectedCount: 12, actualCount: 12 });
    expect(result.proofSummary.xml).toMatchObject({ pairedCount: 6, remainingEqualCount: 6 });
    expect(result.proofSummary.context).toMatchObject({ pairedCount: 3, remainingEqualCount: 3 });
    expect(result.sidecarSummary).toMatchObject({
      presenceChangedCount: 9,
      remainingSupportEqual: true,
      remainingSupportEqualCount: 9,
      expected: { proofCount: 9, variantCount: 1, firstStateProofCount: 9 },
      actual: { proofCount: 9, variantCount: 1, firstStateProofCount: 9 },
    });
  });

  it('所有状态变体均计数，仅输出第一种状态并明确该状态覆盖数量', () => {
    const fixture = sidecarFixture();
    const other = mutateFingerprint(fixture.present, 'xml', (parts) => {
      const root = parts.find(([name]) => name === '/_rels/.rels')![1];
      root[3].push([
        REL,
        'Relationship',
        [
          ['', 'Type', 'PRIVATE_TYPE'],
          ['', 'Target', 'PRIVATE_PATH'],
        ],
        [],
      ]);
    });
    const result = fixtureDiagnostic(
      proofSet([
        [0, fixture.present],
        [1, fixture.present],
        [2, other],
      ]),
      proofSet([
        [0, fixture.absent],
        [1, fixture.absent],
        [2, fixture.absent],
      ]),
    );
    expect(result.sidecarSummary.expected).toMatchObject({
      proofCount: 3,
      variantCount: 2,
      firstStateProofCount: 2,
    });
    expect(result.sidecarSummary.remainingSupportEqual).toBe(false);
    expect(result.proofSummary.xml.remainingChangedCount).toBe(1);
  });

  it.each([
    'type',
    'target',
    'extra-attribute',
    'namespace',
    'duplicate-edge',
    'partial-parts',
  ] as const)('不准确的附件链%s不能扣除后声称相等', (kind) => {
    const fixture = sidecarFixture();
    const changed = mutateFingerprint(fixture.present, 'xml', (parts) => {
      const root = parts.find(([name]) => name === '/_rels/.rels')![1];
      const relation = root[3].find((child) =>
        (child as CanonicalNode)[2].some((attribute) => attribute[2] === paneRelationshipType),
      ) as CanonicalNode;
      if (kind === 'type')
        relation[2].find((attribute) => attribute[1] === 'Type')![2] = 'PRIVATE_TYPE';
      else if (kind === 'target')
        relation[2].find((attribute) => attribute[1] === 'Target')![2] =
          'PRIVATE_PATH token=SECRET';
      else if (kind === 'extra-attribute')
        relation[2].push(['', 'PRIVATE_ATTRIBUTE', 'PRIVATE_VALUE']);
      else if (kind === 'namespace') relation[0] = namespace;
      else if (kind === 'duplicate-edge') root[3].push(structuredClone(relation));
      else
        parts.splice(
          parts.findIndex(([name]) => name === sidecarNames[2]),
          1,
        );
    });
    const result = fixtureDiagnostic(proofSet([[0, changed]]), proofSet([[0, fixture.absent]]));
    expect(result.sidecarSummary).toMatchObject({
      remainingSupportEqual: null,
      unreadableProofCount: 1,
      expected: { firstState: { projectionAvailable: false } },
    });
    expect(result.proofSummary.xml).toMatchObject({ unreadableCount: 1, remainingEqualCount: 0 });
  });

  it('context扣除固定附件后仍保留部件顺序，未知根关系也保留在剩余proof内', () => {
    const fixture = sidecarFixture(true);
    const reordered = JSON.parse(fixture.absent) as CanonicalNode;
    [reordered[3][0], reordered[3][3]] = [reordered[3][3], reordered[3][0]];
    let result = fixtureDiagnostic(
      proofSet([], [[0, fixture.present]]),
      proofSet([], [[0, JSON.stringify(reordered)]]),
    );
    expect(result.proofSummary.context.remainingChangedCount).toBe(1);
    expect(result.sidecarSummary.remainingSupportEqual).toBe(false);
    const unknown = mutateFingerprint(fixture.absent, 'context', (parts) => {
      parts
        .find(([name]) => name === '/_rels/.rels')![1][3]
        .push([
          namespace,
          'PRIVATE_RELATION',
          [['', 'PRIVATE_ATTRIBUTE', 'PRIVATE_PATH token=SECRET']],
          [],
        ]);
    });
    result = fixtureDiagnostic(proofSet([], [[0, fixture.present]]), proofSet([], [[0, unknown]]));
    expect(result.sidecarSummary.actual.firstState.rootRelations.Other).toBe(1);
    expect(result.sidecarSummary.remainingSupportEqual).toBe(false);
  });

  it.each(['expected', 'actual'] as const)('有%s单边proof时不输出全局相等结论', (side) => {
    const fixture = sidecarFixture();
    const expected = proofSet([
      [0, fixture.present],
      ...(side === 'expected' ? [[1, fixture.present] as [number, string]] : []),
    ]);
    const actual = proofSet([
      [0, fixture.absent],
      ...(side === 'actual' ? [[1, fixture.absent] as [number, string]] : []),
    ]);
    const result = fixtureDiagnostic(expected, actual);
    expect(result.sidecarSummary).toMatchObject({
      remainingSupportEqual: null,
      unpairedProofCount: 1,
    });
    expect(result.proofSummary.xml[`${side}OnlyCount`]).toBe(1);
  });

  it.each(['xml', 'context'] as const)(
    '%s重复index将revision诊断标记unreadable，不能合并后声称相等',
    (source) => {
      const fixture = sidecarFixture(source === 'context');
      const duplicate: [number, string][] = [
        [0, fixture.present],
        [0, fixture.absent],
      ];
      const expected = source === 'xml' ? proofSet(duplicate) : proofSet([], duplicate);
      const actual =
        source === 'xml' ? proofSet([[0, fixture.absent]]) : proofSet([], [[0, fixture.absent]]);
      const result = fixtureDiagnostic(expected, actual);
      expect(result).toMatchObject({ firstRevisionField: 'unreadable', firstProof: null });
      expect(result.proofSummary).toBeUndefined();
      expect(result.sidecarSummary).toBeUndefined();
    },
  );

  it.each(['duplicate-part', 'malformed-part', 'malformed-properties'] as const)(
    '损坏的%s固定安全回退，不泄露载荷也不伪造授权',
    (kind) => {
      const fixture = sidecarFixture();
      const changed = mutateFingerprint(fixture.present, 'xml', (parts) => {
        if (kind === 'duplicate-part') parts.push(structuredClone(parts[0]!));
        else if (kind === 'malformed-part')
          parts.find(([name]) => name === '/_rels/.rels')![1] = ['PRIVATE', 'PRIVATE', [], []];
        else {
          const extension = parts.find(([name]) => name === sidecarNames[1])![1];
          const properties = extension[3].find(
            (child) => (child as CanonicalNode)[1] === 'properties',
          ) as CanonicalNode;
          properties[3] = [
            ['PRIVATE_NAMESPACE', 'PRIVATE_PROPERTY', [], ['PRIVATE_VALUE token=SECRET']],
          ];
        }
      });
      const result = fixtureDiagnostic(proofSet([[0, changed]]), proofSet([[0, fixture.present]]));
      if (kind === 'malformed-properties')
        expect(result.sidecarSummary.expected.firstState.extension).toEqual({ kind: 'unreadable' });
      else {
        expect(result.sidecarSummary.remainingSupportEqual).toBeNull();
        expect(result.proofSummary.xml.unreadableCount).toBe(1);
      }
    },
  );
});
