import type { WpsApplication, WpsDocument } from '../adapters/wps/bridge';
import {
  readWpsDocumentStylePreview,
  readWriterHeadingStyles,
  writerHeadingStructure,
} from '../adapters/wps/document-styles';
import {
  absoluteWriterPath,
  captureWriterContext,
  checkWriterContext,
  type WriterContext,
} from '../adapters/wps/writer-context';
import { HelperError } from '../core/errors';
import { analyzeDocumentStyles } from '../features/document-styles/analyze';
import {
  readWpsHeadingDirectFormats,
  compareWpsHeadingXml,
  maxWriterXmlLength,
  type WpsDocumentXmlReads,
  type WpsHeadingDirectFormat,
} from './wps-heading-xml';

type Application = () => WpsApplication;
type Preview = ReturnType<typeof readWpsDocumentStylePreview>;

function unavailable(message: string): never {
  throw new HelperError('UNAVAILABLE', message);
}

function readXml(document: WpsDocument) {
  const value = document.WordOpenXML;
  if (typeof value !== 'string' || !value || value.length > maxWriterXmlLength)
    unavailable('当前 WPS 未返回可同步核对的全文 XML，或全文超过 400 万字符。');
  return value;
}

function active(context: WriterContext, getApplication: Application) {
  const { app, document } = checkWriterContext(context, getApplication);
  if (document !== context.document) unavailable('采集时无法确认同一文档引用。请重新采集原稿。');
  if (context.document.ReadOnly !== false || context.document.ProtectionType !== -1)
    unavailable('仅在明确可编辑且未受保护的验收副本内核对。');
  if (app.ActiveWindow?.Hwnd !== context.windowId || app.ActiveDocument !== context.document)
    unavailable('读取权限时文档或窗口已改变。请重新采集原稿。');
  return app;
}

function withoutRevisions(context: WriterContext, getApplication: Application) {
  active(context, getApplication);
  let tracking: unknown;
  let count: unknown;
  try {
    tracking = context.document.TrackRevisions;
    count = context.document.Revisions?.Count;
  } catch {
    unavailable('当前 WPS 无法读取修订状态。');
  }
  if (tracking !== false || count !== 0)
    unavailable('本次核对需要确认副本未开启修订且没有已有修订。');
  return active(context, getApplication);
}

// Keep raw content and handles inside a single, explicitly started observation. No material
// from an incomplete read may become a reference for a future comparison.
function capture(context: WriterContext, getApplication: Application, tracked = new Set<number>()) {
  const read = () =>
    readWpsDocumentStylePreview(active(context, getApplication), context.document, tracked);
  const styles = () =>
    readWriterHeadingStyles(withoutRevisions(context, getApplication), context.document);
  const shared = styles();
  const saved = context.document.Saved;
  const before = read();
  withoutRevisions(context, getApplication);
  const first = readXml(context.document);
  withoutRevisions(context, getApplication);
  const second = readXml(context.document);
  const after = read();
  if (JSON.stringify(shared) !== JSON.stringify(styles()))
    unavailable('采集前后的共享样式不一致，请重新核对。');
  if (saved !== context.document.Saved) unavailable('采集期间保存状态已改变，请重新核对。');
  withoutRevisions(context, getApplication);
  if (first !== second) unavailable('两次全文 XML 不一致，本次无法判定。');
  if (JSON.stringify(before) !== JSON.stringify(after))
    unavailable('采集前后的段落、格式或范围不一致，本次无法判定。');
  if (before.paragraphs.some((p) => p.styleUnavailable && !p.tableRowEnd))
    unavailable('存在无法读取原样式的段落，本次无法判定。');
  const xml: WpsDocumentXmlReads = { scope: 'Document.WordOpenXML', reads: [first, second] };
  return { preview: before, xml, shared, saved: typeof saved === 'boolean' ? saved : undefined };
}

function directFormatMatches(
  preview: Preview,
  formats: ReadonlyMap<number, WpsHeadingDirectFormat>,
) {
  for (const [index, direct] of formats) {
    const native = preview.paragraphs[index]?.headingFormat;
    for (const key of Object.keys(direct) as (keyof WpsHeadingDirectFormat)[])
      if (native?.[key] !== direct[key]) return false;
  }
  return true;
}

function sameNativeBody(before: Preview, current: Preview, changing: Set<number>) {
  if (before.paragraphs.length !== current.paragraphs.length) return false;
  const structure = ({ revision, paragraphs }: Preview) =>
    JSON.stringify([
      writerHeadingStructure(revision, changing),
      paragraphs.map((p) =>
        changing.has(p.index) ? [p.index, p.text, p.inTable, p.isListItem, p.tableRowEnd] : p,
      ),
    ]);
  return structure(before) === structure(current);
}

export function captureWriterHeadingBaseline(getApplication: Application) {
  if (!import.meta.env.DEV) unavailable('仅供开发验收。');
  const context = captureWriterContext(getApplication());
  if (!absoluteWriterPath(context.fullName) || !context.name?.trim())
    unavailable('请打开有完整路径的验收副本。');
  if (!Number.isSafeInteger(context.windowId) || !context.windowId)
    unavailable('无法确认当前 WPS 窗口。');
  const before = capture(context, getApplication);
  const { paragraphs } = before.preview;
  const targets = analyzeDocumentStyles(paragraphs).assignments.map(
    ({ paragraphIndex, style }) => ({
      paragraphIndex,
      style,
      text: paragraphs[paragraphIndex]!.text,
    }),
  );
  if (!targets.length) unavailable('原稿中没有可核对的编号标题。');
  const formats =
    readWpsHeadingDirectFormats(before.xml, targets) ??
    unavailable('无法把原生目标段落与全文 XML、内置样式逐项对应。');
  const tracked = new Set(formats.keys());
  const summary = {
    name: context.name,
    rows: paragraphs.length,
    rowEnds: paragraphs.filter((p) => p.tableRowEnd).map((p) => p.index + 1),
    targets: targets.map(({ paragraphIndex, style }) => ({ paragraph: paragraphIndex + 1, style })),
    length: before.xml.reads[0].length,
    directCount: [...formats.values()].reduce((n, f) => n + Object.keys(f).length, 0),
    directMatches: directFormatMatches(before.preview, formats),
    sharedCount: before.shared.length,
    saved: before.saved,
  };
  // Apply in document order and restore in reverse. Never accept an arbitrary
  // subset of the headings merely because it has the expected cardinality.
  function comparePrefix(appliedCount: number) {
    if (!import.meta.env.DEV) unavailable('仅供开发验收。');
    if (!Number.isSafeInteger(appliedCount) || appliedCount < 0 || appliedCount > targets.length)
      unavailable('已套用的标题数超出本次原稿的目标范围。');
    const current = capture(context, getApplication, tracked);
    const remaining = targets.slice(0, appliedCount);
    const changed = new Set(remaining.map((target) => target.paragraphIndex));
    const native =
      sameNativeBody(before.preview, current.preview, changed) &&
      remaining.every(
        ({ paragraphIndex, style }) => current.preview.paragraphs[paragraphIndex]?.style === style,
      );
    const xml = compareWpsHeadingXml(
      before.xml,
      current.xml,
      remaining.length ? { kind: 'apply', targets: remaining } : { kind: 'restore' },
    );
    const direct =
      directFormatMatches(before.preview, formats) && directFormatMatches(current.preview, formats);
    const changedStyles = before.shared
      .filter((style, i) => JSON.stringify(style) !== JSON.stringify(current.shared[i]))
      .map(({ style }) => style);
    const saved = current.saved;
    const savedChanged =
      before.saved !== undefined && saved !== undefined ? saved !== before.saved : undefined;
    return {
      appliedCount,
      native,
      xml,
      direct,
      changedStyles,
      saved,
      savedChanged,
      matches: native && xml.matches && direct && !changedStyles.length,
    };
  }
  return {
    summary,
    comparePrefix,
    compare(stage: 'apply' | 'restore') {
      return { stage, ...comparePrefix(stage === 'apply' ? targets.length : 0) };
    },
  };
}

export type WriterHeadingCheck = ReturnType<typeof captureWriterHeadingBaseline>;
