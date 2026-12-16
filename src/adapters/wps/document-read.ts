import type { DocumentTextParagraphSnapshot } from '../../core/contracts';
import { HelperError } from '../../core/errors';
import { MAX_DOCUMENT_PARAGRAPHS, MAX_DOCUMENT_TEXT } from '../../core/selection';
import type { WpsApplication, WpsDocument, WpsRange } from './bridge';
import { absoluteWriterPath } from './writer-context';
import { confirmedWriterRowEnd } from './writer-row-end';
import type { BidBoundaryObserver, BoundaryRecord } from '../../dev/bid-boundary';

type NativeObject = Record<string, unknown>;

interface DocumentTextState {
  paragraphs: DocumentTextParagraphSnapshot[];
  revision: string;
}

function object(value: unknown): value is NativeObject {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function unavailable(message: string): never {
  throw new HelperError('UNAVAILABLE', message);
}

function mainStoryEnum(app: WpsApplication): number {
  const enums: unknown = app.Enum;
  if (!object(enums)) unavailable('当前 WPS 没有提供可验证的正文范围枚举。');
  const flat = enums.wdMainTextStory;
  const group = enums.WdStoryType;
  if (group !== undefined && !object(group)) unavailable('当前 WPS 的正文范围枚举接口不完整。');
  const nested = object(group) ? group.wdMainTextStory : undefined;
  if (
    (flat !== undefined && !Number.isSafeInteger(flat)) ||
    (nested !== undefined && !Number.isSafeInteger(nested)) ||
    (flat !== undefined && nested !== undefined && flat !== nested)
  )
    unavailable('当前 WPS 的正文范围枚举无法可靠区分。');
  const value = nested ?? flat;
  if (!Number.isSafeInteger(value)) unavailable('当前 WPS 没有提供可验证的正文范围枚举。');
  return value as number;
}

function documentPath(document: NativeObject): string | undefined {
  const fullName = document.FullName;
  return absoluteWriterPath(fullName) ? fullName : undefined;
}

function assertDocument(value: unknown, expected: WpsDocument): BoundaryRecord | undefined {
  if (!object(value) || typeof value.Name !== 'string')
    unavailable('当前 WPS 无法确认全文范围所属的文档。');
  // These are the same Name reads used by the pre-existing validation. A same-object
  // owner does not read FullName, so the diagnostic must not invent that read.
  const name = value.Name as string;
  if (!name.trim()) unavailable('当前 WPS 无法确认全文范围所属的文档。');
  if (value === (expected as unknown as NativeObject))
    return import.meta.env.DEV
      ? {
          name: typeof name === 'string' ? name : null,
          sameExpectedDocumentReference: true,
          fullNameRead: false,
        }
      : undefined;
  const path = documentPath(expected as unknown as NativeObject);
  const ownerPath = path ? documentPath(value) : undefined;
  if (path && ownerPath === path)
    return import.meta.env.DEV
      ? {
          name: typeof name === 'string' ? name : null,
          sameExpectedDocumentReference: false,
          fullNameRead: true,
          fullName: ownerPath,
        }
      : undefined;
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

function readRange(value: unknown, document: WpsDocument, mainStory: number) {
  if (!object(value)) unavailable('当前 WPS 无法读取完整段落范围。');
  const owner = assertDocument(value.Document, document);
  const position = bounds(value);
  const storyType = value.StoryType;
  if (storyType !== mainStory) unavailable('当前 WPS 无法确认段落属于正文范围。');
  const tables = value.Tables;
  const count = object(tables) ? tables.Count : undefined;
  if (!Number.isSafeInteger(count) || (count as number) < 0)
    unavailable('当前 WPS 无法确认全文中的表格范围。');
  return {
    range: value as unknown as WpsRange,
    ...(import.meta.env.DEV ? { owner: owner!, storyType: storyType as number } : {}),
    ...position,
    text: text(value),
    tableCount: count as number,
  };
}

function readDocumentText(
  app: WpsApplication,
  document: WpsDocument,
  observe?: BidBoundaryObserver,
): DocumentTextState {
  if (!object(document)) unavailable('当前 WPS 无法读取当前文档。');
  const activeOwner = assertDocument(app.ActiveDocument, document);
  const identity = [document.Name, document.FullName];
  const mainStory = mainStoryEnum(app);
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
  const contentOwner = assertDocument(content.Document, document);
  const position = bounds(content);
  const contentStoryType = content.StoryType;
  if (contentStoryType !== mainStory) unavailable('当前 WPS 无法确认全文正文范围。');
  if (position.end - position.start > MAX_DOCUMENT_TEXT)
    throw new HelperError('SELECTION_TOO_LARGE', '全文字符数超出本次安全检查上限。');
  const contentText = text(content);
  if (contentText.length > MAX_DOCUMENT_TEXT)
    throw new HelperError('SELECTION_TOO_LARGE', '全文字符数超出本次安全检查上限。');

  const paragraphs: DocumentTextParagraphSnapshot[] = [];
  const ranges: [number, number, number][] = [];
  const duplicates = new Set<WpsRange>();
  const nativeParagraphs: BoundaryRecord[] = [];
  let length = 0;
  let nextStart = position.start;
  for (let index = 1; index <= (count as number); index += 1) {
    const item: unknown = itemAt.call(collection, index);
    const source = readRange(object(item) ? item.Range : undefined, document, mainStory);
    const range = readRange(source.range.Duplicate, document, mainStory);
    if (range.range === source.range || duplicates.has(range.range))
      unavailable('当前 WPS 没有提供独立的段落副本范围。');
    duplicates.add(range.range);
    if (
      source.start !== range.start ||
      source.end !== range.end ||
      source.text !== range.text ||
      source.tableCount !== range.tableCount ||
      range.start !== nextStart ||
      range.end > position.end ||
      (range.start === range.end && !(count === 1 && contentText === ''))
    )
      throw new HelperError('STALE_SELECTION', '全文段落范围已改变，请重新预览。');
    length += range.text.length;
    if (length > MAX_DOCUMENT_TEXT)
      throw new HelperError('SELECTION_TOO_LARGE', '全文字符数超出本次安全检查上限。');
    nextStart = range.end;
    const rowEnd = confirmedWriterRowEnd(
      document,
      mainStory,
      range,
      paragraphs.at(-1),
      ranges.at(-1)?.[2],
    );
    paragraphs.push({
      index: index - 1,
      text: range.text,
      inTable: range.tableCount > 0 || range.text.includes('\u0007'),
      ...(rowEnd ? { tableRowEnd: true as const } : {}),
    });
    ranges.push([range.start, range.end, range.tableCount]);
    if (import.meta.env.DEV && observe) {
      const plainRange = (item: typeof source): BoundaryRecord => ({
        owner: item.owner!,
        storyType: item.storyType!,
        start: item.start,
        end: item.end,
        text: item.text,
        tablesCount: item.tableCount,
      });
      nativeParagraphs.push({
        order: index - 1,
        nativeIndex: index,
        range: plainRange(source),
        duplicate: plainRange(range),
        independentDuplicate: true,
        ...(rowEnd ? { confirmedRowEnd: true } : {}),
      });
    }
  }
  let finalParagraphCount: unknown;
  let finalName: unknown;
  let finalFullName: unknown;
  let finalContentStart: unknown;
  let finalContentEnd: unknown;
  let finalContentStoryType: unknown;
  let finalText: unknown;
  if (
    (finalParagraphCount = collection.Count) !== count ||
    nextStart !== position.end ||
    paragraphs.map((paragraph) => paragraph.text).join('') !== contentText ||
    (finalContentStart = content.Start) !== position.start ||
    (finalContentEnd = content.End) !== position.end ||
    (finalContentStoryType = content.StoryType) !== mainStory ||
    (finalText = text(content)) !== contentText ||
    (finalName = document.Name) !== identity[0] ||
    (finalFullName = document.FullName) !== identity[1]
  )
    throw new HelperError('STALE_SELECTION', '全文内容在读取时发生变化，请重新预览。');
  const finalActiveOwner = assertDocument(app.ActiveDocument, document);
  try {
    if (import.meta.env.DEV)
      observe?.({
        host: 'wps',
        documentName: typeof identity[0] === 'string' ? identity[0] : null,
        documentFullName: typeof identity[1] === 'string' ? identity[1] : null,
        activeOwner: activeOwner!,
        mainStory,
        content: {
          owner: contentOwner!,
          storyType: contentStoryType as number,
          start: position.start,
          end: position.end,
          text: contentText,
          paragraphsCount: count as number,
        },
        paragraphs: nativeParagraphs,
        stability: {
          paragraphCount: finalParagraphCount as number,
          contentStart: finalContentStart as number,
          contentEnd: finalContentEnd as number,
          contentStoryType: finalContentStoryType as number,
          text: finalText as string,
          documentName: typeof finalName === 'string' ? finalName : null,
          documentFullName: typeof finalFullName === 'string' ? finalFullName : null,
          activeOwner: finalActiveOwner!,
          nextStart,
          concatenatedTextMatches: true,
          stable: true,
        },
      });
  } catch {
    // Observers receive only this read's cached values and cannot fail the read.
  }
  return {
    paragraphs,
    revision: JSON.stringify([position.start, position.end, ranges, paragraphs]),
  };
}

// The production branch has no diagnostic state. Keep its native reads in the same
// order as the DEV reader; the independent getter comparison locks that contract.
function assertBusinessDocument(value: unknown, expected: WpsDocument): void {
  if (!object(value) || typeof value.Name !== 'string')
    unavailable('当前 WPS 无法确认全文范围所属的文档。');
  const name = value.Name as string;
  if (!name.trim()) unavailable('当前 WPS 无法确认全文范围所属的文档。');
  if (value === (expected as unknown as NativeObject)) return;
  const path = documentPath(expected as unknown as NativeObject);
  const ownerPath = path ? documentPath(value) : undefined;
  if (path && ownerPath === path) return;
  throw new HelperError('STALE_SELECTION', '全文段落不属于当前文档，请重新打开助手。');
}

function readBusinessRange(value: unknown, document: WpsDocument, mainStory: number) {
  if (!object(value)) unavailable('当前 WPS 无法读取完整段落范围。');
  assertBusinessDocument(value.Document, document);
  const position = bounds(value);
  const storyType = value.StoryType;
  if (storyType !== mainStory) unavailable('当前 WPS 无法确认段落属于正文范围。');
  const tables = value.Tables;
  const count = object(tables) ? tables.Count : undefined;
  if (!Number.isSafeInteger(count) || (count as number) < 0)
    unavailable('当前 WPS 无法确认全文中的表格范围。');
  return {
    range: value as unknown as WpsRange,
    ...position,
    text: text(value),
    tableCount: count as number,
  };
}

function readBusinessDocumentText(app: WpsApplication, document: WpsDocument): DocumentTextState {
  if (!object(document)) unavailable('当前 WPS 无法读取当前文档。');
  assertBusinessDocument(app.ActiveDocument, document);
  const identity = [document.Name, document.FullName];
  const mainStory = mainStoryEnum(app);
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
  assertBusinessDocument(content.Document, document);
  const position = bounds(content);
  const contentStoryType = content.StoryType;
  if (contentStoryType !== mainStory) unavailable('当前 WPS 无法确认全文正文范围。');
  if (position.end - position.start > MAX_DOCUMENT_TEXT)
    throw new HelperError('SELECTION_TOO_LARGE', '全文字符数超出本次安全检查上限。');
  const contentText = text(content);
  if (contentText.length > MAX_DOCUMENT_TEXT)
    throw new HelperError('SELECTION_TOO_LARGE', '全文字符数超出本次安全检查上限。');
  const paragraphs: DocumentTextParagraphSnapshot[] = [];
  const ranges: [number, number, number][] = [];
  const duplicates = new Set<WpsRange>();
  let length = 0;
  let nextStart = position.start;
  for (let index = 1; index <= (count as number); index += 1) {
    const item: unknown = itemAt.call(collection, index);
    const source = readBusinessRange(object(item) ? item.Range : undefined, document, mainStory);
    const range = readBusinessRange(source.range.Duplicate, document, mainStory);
    if (range.range === source.range || duplicates.has(range.range))
      unavailable('当前 WPS 没有提供独立的段落副本范围。');
    duplicates.add(range.range);
    if (
      source.start !== range.start ||
      source.end !== range.end ||
      source.text !== range.text ||
      source.tableCount !== range.tableCount ||
      range.start !== nextStart ||
      range.end > position.end ||
      (range.start === range.end && !(count === 1 && contentText === ''))
    )
      throw new HelperError('STALE_SELECTION', '全文段落范围已改变，请重新预览。');
    length += range.text.length;
    if (length > MAX_DOCUMENT_TEXT)
      throw new HelperError('SELECTION_TOO_LARGE', '全文字符数超出本次安全检查上限。');
    nextStart = range.end;
    const rowEnd = confirmedWriterRowEnd(
      document,
      mainStory,
      range,
      paragraphs.at(-1),
      ranges.at(-1)?.[2],
    );
    paragraphs.push({
      index: index - 1,
      text: range.text,
      inTable: range.tableCount > 0 || range.text.includes('\u0007'),
      ...(rowEnd ? { tableRowEnd: true as const } : {}),
    });
    ranges.push([range.start, range.end, range.tableCount]);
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
  assertBusinessDocument(app.ActiveDocument, document);
  return {
    paragraphs,
    revision: JSON.stringify([position.start, position.end, ranges, paragraphs]),
  };
}

/** No native Style/ListFormat reads, targets, or write eligibility cross this boundary. */
export function readWpsDocumentText(
  app: WpsApplication,
  document: WpsDocument,
  observe?: BidBoundaryObserver,
): DocumentTextState;
export function readWpsDocumentText(app: WpsApplication, document: WpsDocument): DocumentTextState {
  try {
    if (import.meta.env.DEV)
      return readDocumentText(app, document, arguments[2] as BidBoundaryObserver | undefined);
    return readBusinessDocumentText(app, document);
  } catch (error) {
    if (error instanceof HelperError) throw error;
    throw new HelperError('UNAVAILABLE', '当前 WPS 的全文正文接口无法安全读取。');
  }
}
