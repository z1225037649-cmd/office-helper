import { HelperError } from '../../core/errors';
import type { WpsApplication } from './bridge';

/** Capture primitives before reading ranges. WPS can mutate a live document on Save As. */
export function captureWriterContext(app: WpsApplication) {
  const document = app.ActiveDocument;
  if (!document) throw new HelperError('EMPTY_SELECTION', '请先打开文字文档。');
  const name = document.Name;
  const fullName = document.FullName;
  const windowId = app.ActiveWindow?.Hwnd;
  return { document, name, fullName, windowId };
}

export type WriterContext = ReturnType<typeof captureWriterContext>;

export function absoluteWriterPath(path: unknown): path is string {
  return (
    typeof path === 'string' &&
    /^(?:[a-z]:[\\/]|\\\\[^\\]+\\[^\\]+|\/|[a-z][a-z\d+.-]*:\/\/)/iu.test(path)
  );
}

/** A change invalidates a read. Matching paths alone cannot authorize a write or restore. */
export function checkWriterContext(
  before: WriterContext,
  getApplication: () => WpsApplication,
  scope: 'document' | 'selection-summary' = 'document',
) {
  const app = getApplication();
  const document = app.ActiveDocument;
  if (
    !document ||
    document.Name !== before.name ||
    document.FullName !== before.fullName ||
    app.ActiveWindow?.Hwnd !== before.windowId ||
    (scope === 'document' && document !== before.document && !absoluteWriterPath(before.fullName))
  )
    throw new HelperError('STALE_SELECTION', '文档或窗口已改变，请重新预览。');
  return { app, document };
}
