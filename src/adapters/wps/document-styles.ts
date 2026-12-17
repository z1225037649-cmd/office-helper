import type {
  BuiltInParagraphStyle,
  DocumentParagraphSnapshot,
  HeadingFormatObservation,
} from '../../core/contracts';
import { HelperError } from '../../core/errors';
import { MAX_DOCUMENT_PARAGRAPHS, MAX_DOCUMENT_TEXT } from '../../core/selection';
import { suggestedHeadingStyle } from '../../features/document-styles/analyze';
import type { WpsApplication, WpsDocument, WpsRange } from './bridge';
import { absoluteWriterPath } from './writer-context';
import { confirmedWriterRowEnd } from './writer-row-end';

type NativeParagraph = [
  start: number,
  end: number,
  style: string | number | undefined,
  list: number,
  tables: number,
];

interface WpsStyleTarget {
  range: WpsRange;
  nativeStyle: string | number;
}

export interface WpsDocumentStyleState {
  paragraphs: DocumentParagraphSnapshot[];
  revision: string;
  /** Preserve native paragraph indexes. Row terminators are never style targets. */
  targets: (WpsStyleTarget | undefined)[];
}

const styleNames = [
  ['Normal', 'wdStyleNormal'],
  ['Heading1', 'wdStyleHeading1'],
  ['Heading2', 'wdStyleHeading2'],
  ['Heading3', 'wdStyleHeading3'],
] as const;

type NativeObject = Record<string, unknown>;
type StyleEnums = Record<(typeof styleNames)[number][0], number>;

function object(value: unknown): value is NativeObject {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function unavailable(message: string): never {
  throw new HelperError('UNAVAILABLE', message);
}

/** Both layouts occur in synchronous bridges. Conflicting values are never guessed. */
function runtimeEnum(app: WpsApplication, group: string, key: string): number {
  const enums: unknown = app.Enum;
  if (!object(enums)) unavailable('当前 WPS 没有提供可验证的运行时枚举。');
  const flat = enums[key];
  const nested = enums[group];
  if (nested !== undefined && !object(nested)) unavailable('当前 WPS 的运行时枚举接口不完整。');
  const grouped = object(nested) ? nested[key] : undefined;
  if (
    (flat !== undefined && !Number.isSafeInteger(flat)) ||
    (grouped !== undefined && !Number.isSafeInteger(grouped)) ||
    (flat !== undefined && grouped !== undefined && flat !== grouped)
  )
    unavailable('当前 WPS 的运行时枚举无法可靠区分。');
  const value = grouped ?? flat;
  if (!Number.isSafeInteger(value)) unavailable('当前 WPS 没有提供可验证的运行时枚举。');
  return value as number;
}

function styleEnums(app: WpsApplication): StyleEnums {
  const values = styleNames.map(([, key]) => runtimeEnum(app, 'WdBuiltinStyle', key));
  if (new Set(values).size !== values.length)
    unavailable('当前 WPS 无法可靠区分正文与内置标题样式。');
  return Object.fromEntries(
    styleNames.map(([name], index) => [name, values[index]!]),
  ) as StyleEnums;
}

// An older bridge may throw on individual optional getters. Never infer a missing
// property from the style or use these effective values to restore direct formatting.
function optional<T>(read: () => T): T | undefined {
  try {
    return read();
  } catch {
    return undefined;
  }
}

function alignmentNames(app: WpsApplication) {
  return optional(() => {
    const names = ['left', 'center', 'right', 'justify'] as const;
    const result = new Map<number, (typeof names)[number]>();
    for (const name of names) {
      const key = `wdAlignParagraph${name[0]!.toUpperCase()}${name.slice(1)}`;
      const value = runtimeEnum(app, 'WdParagraphAlignment', key);
      if (value < 0 || value === 9999999 || result.has(value)) return undefined;
      result.set(value, name);
    }
    return result;
  });
}

function flag(value: unknown): boolean | undefined {
  if (value === true || value === -1) return true;
  if (value === false || value === 0) return false;
  return undefined;
}

function headingFormat(
  range: WpsRange,
  alignments: ReturnType<typeof alignmentNames>,
): HeadingFormatObservation {
  const format = optional(() => range.ParagraphFormat);
  const font = optional(() => range.Font);
  const pageBreakBefore = flag(optional(() => format?.PageBreakBefore));
  const rawAlignment = optional(() => format?.Alignment);
  const alignment = rawAlignment === undefined ? undefined : alignments?.get(rawAlignment);
  const after = optional(() => format?.SpaceAfter);
  const size = optional(() => font?.Size);
  const weight = optional(() => font?.Bold);
  // Writer reports wdUndefined on paragraph ranges containing mixed sizes or weights.
  const fontSize =
    size === 9999999
      ? 'mixed'
      : typeof size === 'number' && size > 0 && size <= 1638
        ? size
        : undefined;
  const bold = weight === 9999999 ? 'mixed' : flag(weight);
  return {
    ...(pageBreakBefore !== undefined ? { pageBreakBefore } : {}),
    ...(alignment ? { alignment } : {}),
    ...(typeof after === 'number' && after >= 0 && after <= 1584 ? { spaceAfter: after } : {}),
    ...(fontSize !== undefined ? { fontSize } : {}),
    ...(bold !== undefined ? { bold } : {}),
  };
}

function readStyle(raw: string | number, styles: StyleEnums): BuiltInParagraphStyle {
  for (const [name] of styleNames) if (typeof raw === 'number' && raw === styles[name]) return name;
  if (typeof raw === 'number') return 'Other';
  // Keep internal punctuation/spacing in custom names. E.g. "Nor_mal" is not Normal.
  const normalized = raw.trim().toLowerCase();
  if (
    normalized === 'normal' ||
    normalized === 'wdstylenormal' ||
    normalized === '正文' ||
    normalized === '常规'
  )
    return 'Normal';
  const enumHeading = /^wdstyleheading([123])$/u.exec(normalized);
  if (enumHeading) return `Heading${enumHeading[1]}` as 'Heading1' | 'Heading2' | 'Heading3';
  const heading = /^(?:heading|标题)\s*([123])$/u.exec(normalized);
  if (heading) return `Heading${heading[1]}` as 'Heading1' | 'Heading2' | 'Heading3';
  if (normalized === 'title' || normalized === 'wdstyletitle' || normalized === '标题')
    return 'Title';
  if (normalized === 'subtitle' || normalized === 'wdstylesubtitle' || normalized === '副标题')
    return 'Subtitle';
  return 'Other';
}

function assertDocument(value: unknown, expected: WpsDocument, exactOwner = false): void {
  if (!object(value) || typeof value.Name !== 'string' || !value.Name.trim())
    unavailable('当前 WPS 无法确认全文范围所属的文档。');
  if (value === (expected as unknown as NativeObject)) return;
  const expectedPath = expected.FullName;
  if (!exactOwner && absoluteWriterPath(expectedPath) && value.FullName === expectedPath) return;
  throw new HelperError('STALE_SELECTION', '全文段落不属于当前文档，请重新打开助手。');
}

function bounds(value: NativeObject): { start: number; end: number } {
  const start = value.Start;
  const end = value.End;
  if (
    !Number.isSafeInteger(start) ||
    !Number.isSafeInteger(end) ||
    (start as number) < 0 ||
    (end as number) < (start as number)
  )
    unavailable('当前 WPS 无法确认全文段落的位置。');
  return { start: start as number, end: end as number };
}

function text(value: NativeObject): string {
  const result = value.Text;
  if (typeof result !== 'string') unavailable('当前 WPS 没有提供同步的全文文本接口。');
  return result;
}

function readNativeStyle(value: unknown): string | number | undefined {
  if (
    (typeof value === 'string' && !!value.trim()) ||
    (typeof value === 'number' && Number.isSafeInteger(value))
  )
    return value;
  if (object(value)) {
    // Native Writer can return a Style object. Read only the observed localized name;
    // keep it verbatim so source/Duplicate comparisons still detect any change.
    const nameLocal = value.NameLocal;
    if (typeof nameLocal === 'string' && !!nameLocal.trim() && nameLocal.length <= 256)
      return nameLocal;
  }
  return undefined;
}

function readRange(value: unknown, document: WpsDocument, mainStory: number, exactOwner: boolean) {
  if (!object(value)) unavailable('当前 WPS 无法读取完整段落范围。');
  assertDocument(value.Document, document, exactOwner);
  const position = bounds(value);
  if (value.StoryType !== mainStory) unavailable('当前 WPS 无法确认段落属于正文范围。');
  const nativeStyle = readNativeStyle(value.Style);
  const tables = value.Tables;
  const list = value.ListFormat;
  const tableCount = object(tables) ? tables.Count : undefined;
  const listType = object(list) ? list.ListType : undefined;
  if (
    !Number.isSafeInteger(tableCount) ||
    (tableCount as number) < 0 ||
    !Number.isSafeInteger(listType) ||
    (listType as number) < 0
  )
    unavailable('当前 WPS 无法确认全文中的表格和列表范围。');
  return {
    range: value as unknown as WpsRange,
    ...position,
    text: text(value),
    nativeStyle,
    tableCount: tableCount as number,
    listType: listType as number,
  };
}

function readDocumentStyles(
  app: WpsApplication,
  document: WpsDocument,
  previewOnly = false,
  tracked?: ReadonlySet<number>,
): WpsDocumentStyleState {
  if (!object(document)) unavailable('当前 WPS 无法读取当前文档。');
  const exactOwner = tracked !== undefined;
  assertDocument(app.ActiveDocument, document, exactOwner);
  const identity = [document.Name, document.FullName];
  const styles = styleEnums(app);
  const none = runtimeEnum(app, 'WdListType', 'wdListNoNumbering');
  const mainStory = runtimeEnum(app, 'WdStoryType', 'wdMainTextStory');
  const content: unknown = document.Content;
  const collection = object(content) ? content.Paragraphs : undefined;
  const count = object(collection) ? collection.Count : undefined;
  if (
    !object(content) ||
    !object(collection) ||
    !Number.isSafeInteger(count) ||
    (count as number) < 1
  )
    unavailable('当前 WPS 无法读取全文段落。');
  if ((count as number) > MAX_DOCUMENT_PARAGRAPHS)
    throw new HelperError('SELECTION_TOO_LARGE', '全文段落超出本次安全检查上限。');
  const itemAt = collection.Item;
  if (typeof itemAt !== 'function') unavailable('当前 WPS 没有提供同步的段落集合接口。');
  assertDocument(content.Document, document, exactOwner);
  const position = bounds(content);
  if (content.StoryType !== mainStory) unavailable('当前 WPS 无法确认全文正文范围。');
  if (position.end - position.start > MAX_DOCUMENT_TEXT)
    throw new HelperError('SELECTION_TOO_LARGE', '全文字符数超出本次安全检查上限。');
  const contentText = text(content);
  if (contentText.length > MAX_DOCUMENT_TEXT)
    throw new HelperError('SELECTION_TOO_LARGE', '全文字符数超出本次安全检查上限。');

  const paragraphs: DocumentParagraphSnapshot[] = [];
  // selectionKey already compares the text and classified paragraphs. Keep the
  // native distinctions that disappear when projecting them to the preview.
  const nativeParagraphs: NativeParagraph[] = [];
  const targets: WpsDocumentStyleState['targets'] = [];
  const duplicates = new Set<WpsRange>();
  const alignments = previewOnly ? alignmentNames(app) : undefined;
  let length = 0;
  let nextStart = position.start;

  for (let index = 1; index <= (count as number); index += 1) {
    const item: unknown = itemAt.call(collection, index);
    const source = readRange(
      object(item) ? item.Range : undefined,
      document,
      mainStory,
      exactOwner,
    );
    const range = readRange(source.range.Duplicate, document, mainStory, exactOwner);
    if (range.range === source.range || duplicates.has(range.range))
      unavailable('当前 WPS 没有提供独立的段落副本范围。');
    duplicates.add(range.range);
    if (
      source.start !== range.start ||
      source.end !== range.end ||
      source.text !== range.text ||
      source.nativeStyle !== range.nativeStyle ||
      source.tableCount !== range.tableCount ||
      source.listType !== range.listType ||
      range.start !== nextStart ||
      range.end > position.end ||
      (range.start === range.end && !(count === 1 && contentText === ''))
    )
      throw new HelperError('STALE_SELECTION', '全文段落范围已改变，请重新预览。');
    length += range.text.length;
    if (length > MAX_DOCUMENT_TEXT)
      throw new HelperError('SELECTION_TOO_LARGE', '全文字符数超出本次安全检查上限。');
    nextStart = range.end;
    const rowEnd =
      range.listType === none &&
      confirmedWriterRowEnd(
        document,
        mainStory,
        range,
        paragraphs.at(-1),
        nativeParagraphs.at(-1)?.[4],
        exactOwner,
      );
    if (!previewOnly && !rowEnd && range.nativeStyle === undefined)
      unavailable(`当前 WPS 无法读取第 ${index} 段的原有样式。`);
    nativeParagraphs.push([
      range.start,
      range.end,
      range.nativeStyle,
      range.listType,
      range.tableCount,
    ]);
    const paragraph: DocumentParagraphSnapshot = {
      index: index - 1,
      text: range.text,
      style: range.nativeStyle === undefined ? 'Other' : readStyle(range.nativeStyle, styles),
      ...(range.nativeStyle === undefined ? { styleUnavailable: true as const } : {}),
      ...(rowEnd ? { tableRowEnd: true as const } : {}),
      isListItem: range.listType !== none,
      // The end-of-cell marker remains a table signal even on incomplete bridges.
      inTable: range.tableCount > 0 || range.text.includes('\u0007'),
    };
    if (previewOnly && (tracked?.has(paragraph.index) || suggestedHeadingStyle(paragraph))) {
      const original = headingFormat(source.range, alignments);
      const duplicate = headingFormat(range.range, alignments);
      if (JSON.stringify(original) !== JSON.stringify(duplicate))
        throw new HelperError(
          'STALE_SELECTION',
          `第 ${index} 段的格式在读取时发生变化，请重新预览。`,
        );
      paragraph.headingFormat = original;
    }
    paragraphs.push(paragraph);
    if (!previewOnly)
      targets[paragraph.index] =
        rowEnd || range.nativeStyle === undefined
          ? undefined
          : { range: range.range, nativeStyle: range.nativeStyle };
  }

  if (
    collection.Count !== count ||
    nextStart !== position.end ||
    paragraphs.map((paragraph) => paragraph.text).join('') !== contentText ||
    content.Start !== position.start ||
    content.End !== position.end ||
    content.StoryType !== mainStory ||
    text(content) !== contentText ||
    document.Name !== identity[0] ||
    document.FullName !== identity[1]
  )
    throw new HelperError('STALE_SELECTION', '全文内容在读取时发生变化，请重新预览。');
  assertDocument(app.ActiveDocument, document, exactOwner);
  const revision = JSON.stringify([mainStory, position.start, position.end, nativeParagraphs]);
  return { paragraphs, revision, targets };
}

/** Native bounds may include fields or collapsed row markers. Keep the revision format private. */
export function writerHeadingStructure(revision: string, changing: Set<number>): string {
  const [story, start, end, ranges] = JSON.parse(revision) as [
    number,
    number,
    number,
    NativeParagraph[],
  ];
  for (const index of changing) ranges[index]![2] = undefined;
  return JSON.stringify([story, start, end, ranges]);
}

/**
 * Read-only probe of the current synchronous API and document, within the safety limits.
 * A positive result does not verify native Style writes or real-machine compatibility.
 * Every later read must validate the current document again.
 */
export function supportsWpsDocumentStyles(app: WpsApplication): boolean {
  try {
    readWpsDocumentStyles(app, app.ActiveDocument!);
    return true;
  } catch {
    return false;
  }
}

export function readWpsDocumentStyles(
  app: WpsApplication,
  document: WpsDocument,
): WpsDocumentStyleState {
  try {
    return readDocumentStyles(app, document);
  } catch (error) {
    if (error instanceof HelperError) throw error;
    throw new HelperError('UNAVAILABLE', '当前 WPS 的全文样式接口无法安全读取。');
  }
}

/** No native targets or style write eligibility can escape the read-only path. */
export function readWpsDocumentStylePreview(
  app: WpsApplication,
  document: WpsDocument,
  /** A multi-stage check follows the same objects even after a style change. */
  tracked?: ReadonlySet<number>,
): Pick<WpsDocumentStyleState, 'paragraphs' | 'revision'> {
  try {
    const { paragraphs, revision } = readDocumentStyles(app, document, true, tracked);
    return { paragraphs, revision };
  } catch (error) {
    if (error instanceof HelperError) throw error;
    throw new HelperError('UNAVAILABLE', '当前 WPS 的全文样式接口无法安全读取。');
  }
}

export function nativeWpsStyle(
  app: WpsApplication,
  style: 'Heading1' | 'Heading2' | 'Heading3',
): number {
  try {
    if (style !== 'Heading1' && style !== 'Heading2' && style !== 'Heading3')
      throw new HelperError('INVALID_PLAN', '只能使用明确的内置一级、二级或三级标题样式。');
    return styleEnums(app)[style];
  } catch (error) {
    if (error instanceof HelperError) throw error;
    throw new HelperError('UNAVAILABLE', '当前 WPS 无法读取内置标题样式枚举。');
  }
}

/**
 * Apply-side guard for a paragraph that was Normal when the preview was made.
 * WPS may return either the runtime enum value or a localized style name here.
 */
export function isWpsNormalStyle(app: WpsApplication, raw: string | number): boolean {
  return readStyle(raw, styleEnums(app)) === 'Normal';
}

/** Read the definitions shared by the entire document, including the restore style.
 * The negative runtime IDs are unrelated to the numeric IDs in the XML package. */
export function readWriterHeadingStyles(app: WpsApplication, document: WpsDocument) {
  try {
    const ids = styleEnums(app);
    const styles = document.Styles;
    if (!styles || typeof styles.Item !== 'function')
      unavailable('当前 WPS 无法读取正文和标题的共享样式。');
    return styleNames.map(([style]) => {
      const id = ids[style];
      const entry = styles.Item(id);
      if (!entry || entry.Parent !== document || entry.BuiltIn !== true)
        unavailable('无法确认内置样式属于当前文档。');
      const name = entry.NameLocal;
      if (typeof name !== 'string' || name.length > 256 || readStyle(name, ids) !== style)
        unavailable('内置样式名称与当前 WPS 的编号不一致。');
      if (entry.AutomaticallyUpdate !== false || entry.Locked !== false)
        unavailable('无法确认共享样式已关闭自动更新且未锁定。');
      const visibility = entry.Visibility;
      const unhide = entry.UnhideWhenUsed;
      const hidden = entry.Hidden;
      if (
        typeof visibility !== 'boolean' ||
        typeof unhide !== 'boolean' ||
        typeof hidden !== 'boolean' ||
        entry.Parent !== document
      )
        unavailable('无法核对当前文档的共享样式显示设置。');
      return { style, id, name, visibility, unhide, hidden };
    });
  } catch (error) {
    if (error instanceof HelperError) throw error;
    unavailable('当前 WPS 的共享样式接口无法安全读取。');
  }
}

/**
 * Reading text/style/list metadata does not prove that assigning Range.Style preserves
 * page breaks, direct formatting, fields, bookmarks, comments or revisions. The current
 * synchronous bridge has no verified round-trip contract for those structures. Keep the
 * read-only full-document snapshot available (also used by BID), but block both apply
 * and restore before their first write until a native preservation contract is tested.
 */
export function requireWpsDocumentStylePreservation(): never {
  unavailable(
    '当前 WPS 接口尚不能核验标题样式应用和恢复时的分页、直接格式及复杂内容保留，已阻止本次样式写入。全文预览仍可使用；请在 WPS 原生界面处理标题样式。',
  );
}
