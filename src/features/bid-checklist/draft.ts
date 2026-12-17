import type { FeatureParameters, SelectionSnapshot } from '../../core/contracts';
import { HelperError } from '../../core/errors';
import { bidRequirementId } from './association';
import { analyzeBidParagraphs, bidChecklistDisplayLimit } from './scope';

/** A rejected preview may be retried without transferring its evidence to another file. */
export function reopenBidDraft(
  source: SelectionSnapshot,
  current: SelectionSnapshot,
  draft: FeatureParameters,
): FeatureParameters {
  if (
    source.kind !== 'text' ||
    current.kind !== 'text' ||
    !source.documentId ||
    source.documentId !== current.documentId ||
    source.documentName !== current.documentName ||
    source.targetId !== 'document-body' ||
    current.targetId !== source.targetId ||
    !source.documentTextParagraphs ||
    !current.documentTextParagraphs
  ) {
    throw new HelperError(
      'STALE_SELECTION',
      '请切回原标书再返回修改。要核对当前文件，请重新打开“检查标书要求”。',
    );
  }

  // The public requirement ID records the text and offsets, but not table membership.
  const previous = new Map(source.documentTextParagraphs.map((p) => [p.index, p.inTable]));
  const retained = new Set(
    analyzeBidParagraphs(current.documentTextParagraphs)
      .entries.slice(0, bidChecklistDisplayLimit)
      .filter((entry) => previous.get(entry.paragraphIndex) === entry.inTable)
      .map(bidRequirementId),
  );
  return structuredClone({
    bidMaterials: draft.bidMaterials,
    bidAssociations: draft.bidAssociations?.filter((row) => retained.has(row.requirementId)),
  });
}
