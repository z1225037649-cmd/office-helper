import type { DocumentTextParagraphSnapshot } from '../../core/contracts';
import { HelperError } from '../../core/errors';
import type { WpsDocument } from './bridge';
import { absoluteWriterPath } from './writer-context';

// Empty cells can have the same text, native length and table count as a row end.
// Only the collapsed start and its own independent duplicate can distinguish them.
export function confirmedWriterRowEnd(
  document: WpsDocument,
  mainStory: number,
  range: { text: string; start: number; end: number; tableCount: number },
  previous: DocumentTextParagraphSnapshot | undefined,
  previousTableCount: number | undefined,
  exactOwner = false,
): boolean {
  const { start } = range;
  if (
    range.text !== '\r\u0007' ||
    range.end !== start + 1 ||
    range.tableCount !== 1 ||
    previousTableCount !== 1 ||
    previous?.tableRowEnd ||
    !previous?.text.endsWith('\r\u0007')
  )
    return false;
  try {
    const point = document.Range?.(start, start);
    if (!point) return false;
    const copy = point.Duplicate;
    if (!copy || copy === point) return false;
    return [point, copy].every((value) => {
      const owner = value.Document;
      if (!owner || typeof owner.Name !== 'string' || !owner.Name.trim()) return false;
      if (owner !== document) {
        const path = document.FullName;
        if (
          exactOwner ||
          !absoluteWriterPath(path) ||
          owner.FullName !== path ||
          owner.Name !== document.Name
        )
          throw new HelperError('STALE_SELECTION', '表格行尾不属于当前文档，请重新预览。');
      }
      const contents = value.Text;
      return (
        value.Start === start &&
        value.End === start &&
        value.StoryType === mainStory &&
        (contents === null || contents === '') &&
        value.IsEndOfRowMark === true
      );
    });
  } catch (error) {
    if (error instanceof HelperError && error.code === 'STALE_SELECTION') throw error;
    // Keep the original entry when optional native properties cannot be read.
    return false;
  }
}
