import type { HostAdapter, SelectionSnapshot } from '../core/contracts';
import type { HeadingOoxmlState } from '../adapters/office/heading-ooxml';
import { OfficeAdapter } from '../adapters/office/adapter';
import { selectionKey } from '../core/selection';

const fixturePath =
  'c:/users/user/desktop/mimo/office-helper/docs/acceptance-fixtures/s1-v1/native-r2-20261128/format-case-complex.docx';
export const headingFixtureParagraphs = [
  '第一章 项目概况',
  '1.2 服务范围',
  '1.2.3 交付要求',
  '这是普通正文。',
  '第二章 已有标题',
  '第三章 单位自定义样式',
  '一、原生列表',
  '第四章 表格中的编号文字',
  '恢复检查段落；后续编辑不得被恢复覆盖。',
  '混合格式：普通字。粗体二号字。',
  '目录字段哨兵',
  '交叉引用哨兵',
] as const;

export interface HeadingDiagnosticState {
  snapshot: SelectionSnapshot;
  xml: Map<number, HeadingOoxmlState>;
  contexts: Map<number, string>;
}

// DEV-only access to the existing reader: no alternate fingerprint or conflict rule.
interface HeadingDiagnosticReader {
  documentStyleState(
    context: Word.RequestContext,
    strict: boolean,
  ): Promise<HeadingDiagnosticState>;
}
type Reporter = (stage: string, details?: Record<string, unknown>) => Promise<void>;
interface Digest {
  length: number;
  sha256: string;
}

async function digest(value: unknown): Promise<Digest> {
  const text = typeof value === 'string' ? value : (JSON.stringify(value) ?? 'undefined');
  const hash = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(text));
  return {
    length: text.length,
    sha256: [...new Uint8Array(hash)].map((byte) => byte.toString(16).padStart(2, '0')).join(''),
  };
}

export function isHeadingFixtureUrl(url: string): boolean {
  try {
    const path = decodeURIComponent(url.replace(/^file:\/\/\//iu, ''))
      .replace(/\\/gu, '/')
      .toLocaleLowerCase();
    return path === fixturePath;
  } catch {
    return false;
  }
}

function assertFixtureParagraphs(texts: readonly string[]): void {
  if (
    texts.length !== headingFixtureParagraphs.length ||
    texts.some((text, index) => text !== headingFixtureParagraphs[index])
  )
    throw new Error('标题快照诊断只接受固定路径下的原始12段隔离样本。');
}

export async function summarizeHeadingXml(xml: string) {
  const declaration = /^\s*<\?xml\s[^?]*\?>/u.exec(xml)?.[0] ?? '';
  const remainder = xml.slice(declaration.length);
  const firstRoot = remainder.search(/<(?![?!])/u);
  const prolog = firstRoot < 0 ? remainder : remainder.slice(0, firstRoot);
  const processingInstructions = [...prolog.matchAll(/<\?([\w:.-]+)([\s\S]*?)\?>/gu)].map(
    (match) => ({
      target: match[1] === 'mso-application' ? 'mso-application' : 'other',
      standardWordDocument:
        /^<\?mso-application[\t\n\r ]+progid=(["'])Word\.Document\1[\t\n\r ]*\?>$/u.test(match[0]),
      length: match[0].length,
    }),
  );
  return {
    raw: await digest(xml),
    xmlDeclaration: declaration.length > 0,
    prolog: await digest(prolog),
    leadingPiCount: processingInstructions.length,
    leadingPis: processingInstructions.slice(0, 3),
    piListTruncated: processingInstructions.length > 3,
    nonLeadingPi: /<\?/u.test(firstRoot < 0 ? '' : remainder.slice(firstRoot)),
  };
}

function candidates(state: HeadingDiagnosticState): number[] {
  return (state.snapshot.documentParagraphs ?? [])
    .filter(
      (paragraph) =>
        paragraph.text.trim() &&
        !paragraph.isListItem &&
        !paragraph.inTable &&
        ['Normal', 'Heading1', 'Heading2', 'Heading3'].includes(paragraph.style),
    )
    .map((paragraph) => paragraph.index);
}

export async function summarizeHeadingState(state: HeadingDiagnosticState) {
  const eligible = candidates(state);
  return {
    readonly: true,
    documentId: await digest(state.snapshot.documentId),
    kind: state.snapshot.kind,
    targetId: state.snapshot.targetId === 'document-body' ? 'document-body' : 'unexpected',
    selection: await digest(selectionKey(state.snapshot)),
    revision: await digest(state.snapshot.revision),
    paragraphCount: state.snapshot.documentParagraphs?.length ?? 0,
    paragraphs: await digest(state.snapshot.documentParagraphs),
    candidateCount: eligible.length,
    candidates: eligible,
    writableCount: state.xml.size,
    writable: await Promise.all(
      [...state.xml].map(async ([index, value]) => ({
        index,
        hadParagraphProperties: value.origin.hadParagraphProperties,
        styleId: value.origin.styleId === null ? null : await digest(value.origin.styleId),
        fingerprint: await digest(value.fingerprint),
      })),
    ),
    contextCount: state.contexts.size,
    contexts: await Promise.all(
      [...state.contexts].map(async ([index, value]) => ({
        index,
        fingerprint: await digest(value),
      })),
    ),
    unproven: eligible.filter((index) => !state.xml.has(index) && !state.contexts.has(index)),
    rawXml: await Promise.all(
      [...state.xml].slice(0, 2).map(async ([index, value]) => ({
        index,
        source: 'same-state-writable',
        ...(await summarizeHeadingXml(value.xml)),
      })),
    ),
  };
}

// Numeric-only paths never disclose XML attribute values, relationship targets or text.
function firstDifference(a: unknown, b: unknown, path = ''): string | undefined {
  if (JSON.stringify(a) === JSON.stringify(b)) return undefined;
  if (Array.isArray(a) && Array.isArray(b)) {
    for (let index = 0; index < Math.max(a.length, b.length); index++) {
      const difference = firstDifference(a[index], b[index], `${path}/${index}`);
      if (difference !== undefined) return difference;
    }
  }
  return path || '/';
}

async function paragraphSummary(value: SelectionSnapshot['documentParagraphs']) {
  return Promise.all(
    (value ?? []).map(async (paragraph) => ({
      index: paragraph.index,
      style: paragraph.style,
      isListItem: paragraph.isListItem,
      inTable: paragraph.inTable,
      text: await digest(paragraph.text),
    })),
  );
}

function parsed(value: string): unknown {
  try {
    return JSON.parse(value);
  } catch {
    return value;
  }
}

const semanticNamespaces = new Set([
  '',
  'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  'http://schemas.openxmlformats.org/package/2006/relationships',
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  'http://schemas.microsoft.com/office/2006/xmlPackage',
  'http://schemas.openxmlformats.org/drawingml/2006/main',
  'http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11',
  'http://schemas.microsoft.com/office/webextensions/webextension/2010/11',
  'http://schemas.microsoft.com/office/word/2010/wordml',
  'http://www.w3.org/XML/1998/namespace',
]);
const semanticNames = new Set(
  (
    'package part xmlData binaryData name contentType compression document body p pPr r rPr t ' +
    'settings rsids rsid rsidRoot compat compatSetting proofState docVars docVar zoom view ' +
    'defaultTabStop characterSpacingControl displayBackgroundShape updateFields trackRevisions ' +
    'doNotTrackMoves doNotTrackFormatting attachedTemplate themeFontLang clrSchemeMapping ' +
    'decimalSymbol listSeparator documentProtection writeProtection footnotePr endnotePr ' +
    'footnotes footnote endnotes endnote numFmt numStart numRestart styles style docDefaults ' +
    'rPrDefault pPrDefault pStyle rStyle basedOn next link rFonts color sz szCs lang spacing ind ' +
    'tabs tab fontTable fonts font webSettings numbering abstractNum num lvl numPr sectPr ' +
    'Relationships Relationship Id Type Target TargetMode val id type count ascii hAnsi cs ' +
    'eastAsia hint w h before after line lineRule dirty author date value uri ' +
    'taskpanes taskpane webextensionref dockstate visibility width row webextension reference ' +
    'alternateReferences properties property bindings binding snapshot version store storeType ' +
    'appref hasPersisted theme themeElements clrScheme fontScheme fmtScheme dk1 lt1 dk2 lt2 ' +
    'accent1 accent2 accent3 accent4 accent5 accent6 hlink folHlink sysClr srgbClr schemeClr ' +
    'lastClr majorFont minorFont latin ea typeface fillStyleLst lnStyleLst effectStyleLst ' +
    'bgFillStyleLst objectDefaults extraClrSchemeLst'
  ).split(' '),
);
const standardPartName =
  /^\/(?:_rels\/\.rels|word\/(?:(?:document|styles|settings|fontTable|webSettings|numbering|footnotes|endnotes|comments|commentsExtended|commentsIds|people|(?:header|footer)[1-9]\d?)\.xml|theme\/theme[1-9]\d?\.xml|_rels\/(?:document|(?:header|footer)[1-9]\d?)\.xml\.rels|webextensions\/(?:(?:taskpanes|webextension\d*)\.xml|_rels\/taskpanes\.xml\.rels)))$/u;

function canonicalElement(value: unknown): value is [string, string, unknown[], unknown[]] {
  return (
    Array.isArray(value) &&
    value.length === 4 &&
    typeof value[0] === 'string' &&
    typeof value[1] === 'string' &&
    Array.isArray(value[2]) &&
    Array.isArray(value[3])
  );
}

async function semanticName(namespace: string, localName: string) {
  return {
    namespace: semanticNamespaces.has(namespace) ? namespace : 'other',
    localName:
      semanticNamespaces.has(namespace) && semanticNames.has(localName) ? localName : 'other',
    ...(!semanticNamespaces.has(namespace) || !semanticNames.has(localName)
      ? { unknownName: await digest([namespace, localName]) }
      : {}),
  };
}

function valueClassification(value: unknown): string {
  if (value === undefined) return 'missing';
  if (value === null) return 'null';
  if (Array.isArray(value)) return 'array';
  if (typeof value !== 'string') return typeof value;
  if (!value) return 'empty-text';
  if (/^\s+$/u.test(value)) return 'whitespace';
  if (/^[a-f0-9]{8}$/iu.test(value)) return 'hex8';
  if (/^[a-f0-9]{32}$/iu.test(value)) return 'hex32';
  if (/^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/iu.test(value)) return 'uuid';
  if (/^(?:true|false|on|off)$/u.test(value)) return 'boolean-text';
  if (/^-?\d+$/u.test(value)) return 'integer-text';
  if (/^-?(?:\d+\.\d*|\.\d+)(?:e[+-]?\d+)?$/iu.test(value)) return 'decimal-text';
  if (/^\d{4}-\d\d-\d\dT/u.test(value)) return 'date-time-text';
  if (/^(?:https?:|file:|\/|[a-z]:[\\/])/iu.test(value)) return 'uri-or-path-text';
  return 'text';
}

async function semanticLocation(root: unknown, path: string) {
  const indexes = path.split('/').filter(Boolean).map(Number);
  let value = root;
  let part: string | undefined;
  let attribute: unknown;
  const ancestors: unknown[] = [];
  for (let depth = 0; depth <= indexes.length; depth++) {
    if (
      Array.isArray(value) &&
      value.length === 2 &&
      typeof value[0] === 'string' &&
      value[0].startsWith('/') &&
      canonicalElement(value[1])
    )
      part = value[0];
    if (canonicalElement(value)) {
      const node = value;
      ancestors.push(await semanticName(value[0], value[1]));
      if (
        value[0] === 'http://schemas.microsoft.com/office/2006/xmlPackage' &&
        value[1] === 'part'
      ) {
        const name = value[2].find(
          (item) => Array.isArray(item) && item[0] === node[0] && item[1] === 'name',
        );
        if (Array.isArray(name) && typeof name[2] === 'string') part = name[2];
      }
      if (indexes[depth] === 2) {
        const item = value[2][indexes[depth + 1] ?? -1];
        if (Array.isArray(item) && typeof item[0] === 'string' && typeof item[1] === 'string')
          attribute = await semanticName(item[0], item[1]);
      }
    }
    if (depth < indexes.length) value = Array.isArray(value) ? value[indexes[depth]!] : undefined;
  }
  return {
    location: {
      ...(part
        ? {
            part: standardPartName.test(part) ? part : 'other',
            ...(!standardPartName.test(part) ? { unknownPart: await digest(part) } : {}),
          }
        : {}),
      ancestors: ancestors.slice(-6),
      ancestorsTruncated: ancestors.length > 6,
      ...(attribute ? { attribute } : {}),
    },
    value: { classification: valueClassification(value), ...(await digest(value)) },
  };
}

async function semanticDifference(a: unknown, b: unknown, path: string) {
  const before = await semanticLocation(a, path);
  const after = await semanticLocation(b, path);
  return {
    ...(JSON.stringify(before.location) === JSON.stringify(after.location)
      ? { location: before.location }
      : { beforeLocation: before.location, afterLocation: after.location }),
    before: before.value,
    after: after.value,
  };
}

export async function compareHeadingStates(
  before: HeadingDiagnosticState,
  after: HeadingDiagnosticState,
) {
  const differences: Record<string, unknown>[] = [];
  const add = async (field: string, a: unknown, b: unknown, index?: number) => {
    if (differences.length === 3 || JSON.stringify(a) === JSON.stringify(b)) return;
    const path = firstDifference(a, b);
    differences.push({
      field,
      index,
      path,
      ...(field === 'writable-fingerprint'
        ? {
            region:
              ['paragraph', 'styles', 'defaults', 'support'][Number(path?.split('/')[1])] ??
              'unknown',
          }
        : field === 'context-fingerprint'
          ? { region: 'whole-package' }
          : {}),
      before: await digest(a),
      after: await digest(b),
      ...((field === 'writable-fingerprint' || field === 'context-fingerprint') && path
        ? { semantic: await semanticDifference(a, b, path) }
        : {}),
    });
  };
  // Order mirrors selectionKey, then exposes the revision's proof membership and first changed proof.
  for (const field of ['documentId', 'kind', 'targetId'] as const)
    await add(field, before.snapshot[field], after.snapshot[field]);
  const changedParagraphs = (await paragraphSummary(before.snapshot.documentParagraphs)).flatMap(
    (paragraph, index) =>
      JSON.stringify(before.snapshot.documentParagraphs?.[index]) ===
      JSON.stringify(after.snapshot.documentParagraphs?.[index])
        ? []
        : [paragraph.index],
  );
  await add('paragraphs', before.snapshot.documentParagraphs, after.snapshot.documentParagraphs);
  await add('writable-members', [...before.xml.keys()], [...after.xml.keys()]);
  await add('context-members', [...before.contexts.keys()], [...after.contexts.keys()]);
  const rawOnlyDrift: number[] = [];
  for (const [index, value] of before.xml) {
    const other = after.xml.get(index);
    if (!other) continue;
    await add('origin', value.origin, other.origin, index);
    await add('writable-fingerprint', parsed(value.fingerprint), parsed(other.fingerprint), index);
    if (
      value.xml !== other.xml &&
      value.fingerprint === other.fingerprint &&
      JSON.stringify(value.origin) === JSON.stringify(other.origin)
    )
      rawOnlyDrift.push(index);
  }
  for (const [index, value] of before.contexts) {
    const other = after.contexts.get(index);
    if (other !== undefined) await add('context-fingerprint', parsed(value), parsed(other), index);
  }
  await add('revision', parsed(before.snapshot.revision), parsed(after.snapshot.revision));
  for (const field of [
    'text',
    'fontSize',
    'bold',
    'paragraphs',
    'values',
    'cellTypes',
    'rowScope',
    'sheetLayout',
    'printSettings',
  ] as const)
    await add(`selection-${field}`, before.snapshot[field], after.snapshot[field]);
  return {
    equal: selectionKey(before.snapshot) === selectionKey(after.snapshot),
    differences,
    differenceLimit: 3,
    rawOnlyDrift,
    changedParagraphs: await Promise.all(
      changedParagraphs.slice(0, 3).map(async (index) => ({
        index,
        before:
          (
            await paragraphSummary(
              before.snapshot.documentParagraphs?.filter((paragraph) => paragraph.index === index),
            )
          )[0] ?? null,
        after:
          (
            await paragraphSummary(
              after.snapshot.documentParagraphs?.filter((paragraph) => paragraph.index === index),
            )
          )[0] ?? null,
      })),
    ),
  };
}

/** A fixed-fixture DEV read probe; deliberately never creates a runtime or changes Word. */
export async function checkWordHeadingSnapshot(
  adapter: HostAdapter,
  report: Reporter,
  options: { token: string; run: string; host: string },
) {
  if (
    !import.meta.env.DEV ||
    !/^[a-f0-9]{48}$/u.test(options.token) ||
    !/^[A-Za-z0-9_-]{1,64}$/u.test(options.run) ||
    options.run.includes(options.token) ||
    options.host !== 'office' ||
    !(adapter instanceof OfficeAdapter) ||
    adapter.info.id !== 'office' ||
    adapter.info.kind !== 'text' ||
    typeof Word === 'undefined' ||
    typeof Office === 'undefined' ||
    Office.context.host !== Office.HostType.Word ||
    !Office.context.requirements.isSetSupported('WordApi', '1.3')
  )
    throw new Error('标题快照只读诊断需要有效DEV入口、运行标识和真实Word。');
  const documentUrl = Office.context.document.url;
  if (!isHeadingFixtureUrl(documentUrl)) throw new Error('标题快照只读诊断的隔离样本路径不匹配。');
  const emit: Reporter = async (stage, details = {}) => {
    const payload = { suite: 'heading-snapshot', run: options.run, ...details };
    if (JSON.stringify({ host: 'office', stage, ...payload }).length > 8_000)
      throw new Error('标题快照摘要超出限量，已停止诊断。');
    await report(stage, payload);
  };
  const guardIdentity = () => {
    if (Office.context.document.url !== documentUrl)
      throw new Error('标题快照诊断的隔离文档已切换。');
  };
  const reader = adapter as unknown as HeadingDiagnosticReader;
  let phase = 'fixture-guard';
  const read = async (strict: boolean): Promise<HeadingDiagnosticState> => {
    guardIdentity();
    return Word.run(async (context) => {
      const paragraphs = context.document.body.paragraphs;
      paragraphs.load('items');
      await context.sync();
      if (paragraphs.items.length !== headingFixtureParagraphs.length)
        throw new Error('隔离样本段落数不匹配。');
      for (const paragraph of paragraphs.items) paragraph.load('text');
      await context.sync();
      guardIdentity();
      assertFixtureParagraphs(paragraphs.items.map((paragraph) => paragraph.text));
      const state = await reader.documentStyleState(context, strict);
      guardIdentity();
      assertFixtureParagraphs(
        state.snapshot.documentParagraphs?.map((paragraph) => paragraph.text) ?? [],
      );
      return state;
    });
  };
  try {
    await emit('claim', { run: `office:text:heading-snapshot:${options.run}`, readonly: true });
    phase = 'R1-readonly';
    const first = await read(false);
    await emit('heading-snapshot-state', { phase, ...(await summarizeHeadingState(first)) });
    phase = 'R2-readonly';
    const second = await read(false);
    await emit('heading-snapshot-state', { phase, ...(await summarizeHeadingState(second)) });
    const readonlyDiff = await compareHeadingStates(first, second);
    let finalDiff = readonlyDiff;
    await emit('heading-snapshot-diff', { comparison: 'R1-to-R2', ...readonlyDiff });
    let outcome = readonlyDiff.equal ? 'readonly-stable' : 'readonly-drift';
    let last = second;
    if (readonlyDiff.equal) {
      phase = 'S1-strict';
      last = await read(true);
      await emit('heading-snapshot-state', { phase, ...(await summarizeHeadingState(last)) });
      const strictDiff = await compareHeadingStates(second, last);
      finalDiff = strictDiff;
      await emit('heading-snapshot-diff', { comparison: 'R2-to-S1', ...strictDiff });
      outcome = strictDiff.equal ? 'not-reproduced' : 'strict-drift';
    }
    // Context proofs do not retain raw XML. Probe at most two candidates once,
    // clearly after the comparison, without pretending this is the earlier XML.
    phase = 'post-comparison-probe';
    const eligible = candidates(last);
    const changed = finalDiff.differences.flatMap((difference) =>
      typeof difference.index === 'number' && eligible.includes(difference.index)
        ? [difference.index]
        : [],
    );
    const indexes = [...new Set([...changed, ...eligible])].slice(0, 2);
    guardIdentity();
    const probes = await Word.run(async (context) => {
      const paragraphs = context.document.body.paragraphs;
      paragraphs.load('items');
      await context.sync();
      if (paragraphs.items.length !== headingFixtureParagraphs.length)
        throw new Error('隔离样本段落数不匹配。');
      for (const paragraph of paragraphs.items) paragraph.load('text');
      await context.sync();
      assertFixtureParagraphs(paragraphs.items.map((paragraph) => paragraph.text));
      guardIdentity();
      const pending = indexes.map((index) => ({
        index,
        xml: paragraphs.items[index]!.getRange(Word.RangeLocation.whole).getOoxml(),
      }));
      await context.sync();
      guardIdentity();
      return Promise.all(
        pending.map(async ({ index, xml }) => ({
          index,
          ...(await summarizeHeadingXml(xml.value)),
        })),
      );
    });
    await emit('heading-snapshot-probe', { timing: 'independent-after-comparison', probes });
    await emit('heading-snapshot-complete', { readonly: true, outcome, acceptancePassed: false });
  } catch (error) {
    const code = (error as { code?: unknown })?.code;
    await emit('heading-snapshot-stopped', {
      readonly: true,
      phase,
      code: typeof code === 'string' && /^[A-Z_]{1,40}$/u.test(code) ? code : 'DIAGNOSTIC_STOPPED',
    });
    throw new Error('标题快照只读诊断已安全停止，请查看限量stage摘要。');
  }
}
