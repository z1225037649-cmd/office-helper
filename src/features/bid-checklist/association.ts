import type {
  BidEvidenceMaterial,
  BidRequirementAssociation,
  BidAssociationStatus,
} from '../../core/contracts';
import type { BidChecklistCandidate } from './analyze';
import { bidMaterialLabel, numberDuplicateBidMaterials } from './material-names';

export interface BidRequirementEntry {
  paragraphIndex: number;
  inTable?: boolean;
  candidate: BidChecklistCandidate;
}

export function bidRequirementId(entry: BidRequirementEntry): string {
  return JSON.stringify([
    entry.paragraphIndex,
    entry.candidate.startOffset,
    entry.candidate.endOffset,
    entry.candidate.originalExcerpt,
  ]);
}

export function initializeBidAssociations(
  entries: readonly BidRequirementEntry[],
  previous: readonly BidRequirementAssociation[] | undefined,
): BidRequirementAssociation[] {
  const previousById = new Map(
    previous?.map((association) => [association.requirementId, association]),
  );
  return entries.map((entry) => {
    const requirementId = bidRequirementId(entry);
    return (
      previousById.get(requirementId) ?? {
        requirementId,
        status: 'manual-review',
        responseText: '',
        materialIds: [],
        note: '尚未完成逐条核对',
      }
    );
  });
}

const statusLabels: Record<BidAssociationStatus, string> = {
  found: '已找到',
  missing: '缺失',
  'manual-review': '待人工核对',
};

function shortText(value: string, maximum: number): string {
  const text = value.trim().replace(/\s+/gu, ' ');
  if (text.length > maximum) return `${sourceExcerpt(text, maximum)}…`;
  return /[。！？.!?…]$/u.test(text) ? text : `${text}。`;
}

function sourceExcerpt(value: string, maximum: number): string {
  let end = Math.min(value.length, maximum);
  if (
    end < value.length &&
    end > 0 &&
    value.charCodeAt(end - 1) >= 0xd800 &&
    value.charCodeAt(end - 1) <= 0xdbff &&
    value.charCodeAt(end) >= 0xdc00 &&
    value.charCodeAt(end) <= 0xdfff
  )
    end -= 1;
  return value.slice(0, end);
}

function checkedAssociation(
  input: BidRequirementAssociation,
  materials: ReadonlyMap<string, BidEvidenceMaterial>,
): BidRequirementAssociation {
  if (
    !input ||
    typeof input.requirementId !== 'string' ||
    !['found', 'missing', 'manual-review'].includes(input.status) ||
    typeof input.responseText !== 'string' ||
    input.responseText.length > 4000 ||
    !Array.isArray(input.materialIds) ||
    input.materialIds.length > 10 ||
    new Set(input.materialIds).size !== input.materialIds.length ||
    input.materialIds.some((id) => typeof id !== 'string' || !materials.has(id)) ||
    typeof input.note !== 'string' ||
    input.note.trim().length < 2 ||
    input.note.length > 1000
  ) {
    throw new TypeError('每条要求都需要有效状态、核对说明及已导入的材料来源。');
  }
  if (input.status === 'found' && !input.responseText.trim())
    throw new TypeError('标记为“已找到”时，请填写对应的响应内容。');
  return input;
}

export function prepareBidAssociationFindings(
  entries: readonly BidRequirementEntry[],
  associations: readonly BidRequirementAssociation[] | undefined,
  evidenceMaterials: readonly BidEvidenceMaterial[] | undefined,
) {
  const materials = evidenceMaterials ?? [];
  if (
    materials.length > 10 ||
    materials.some(
      (material) =>
        !material ||
        typeof material.id !== 'string' ||
        !material.id ||
        typeof material.fileName !== 'string' ||
        !material.fileName.trim() ||
        typeof material.text !== 'string' ||
        material.text.length > 200_000,
    ) ||
    new Set(materials.map(({ id }) => id)).size !== materials.length
  )
    throw new TypeError('已导入的证明材料无效或超出 10 个文件上限。');

  const materialById = new Map(
    numberDuplicateBidMaterials(materials).map((material) => [material.id, material]),
  );
  const associationById = new Map<string, BidRequirementAssociation>();
  for (const association of associations ?? []) {
    const checked = checkedAssociation(association, materialById);
    if (associationById.has(checked.requirementId))
      throw new TypeError('同一条要求不能重复提交关联结果。');
    associationById.set(checked.requirementId, checked);
  }
  const validIds = new Set(entries.map(bidRequirementId));
  if ([...associationById.keys()].some((id) => !validIds.has(id)))
    throw new TypeError('要求清单已变化，请重新打开关联表并核对。');

  const findings = entries.map(({ paragraphIndex, inTable, candidate }) => {
    const id = bidRequirementId({ paragraphIndex, candidate });
    const association = associationById.get(id);
    const status = association?.status ?? 'manual-review';
    const sourceNames = association?.materialIds.map((materialId) => {
      const material = materialById.get(materialId)!;
      return bidMaterialLabel(material);
    });
    const evidence = sourceNames?.length
      ? `关联材料：${sourceNames.join('、')}。`
      : '未关联证明材料。';
    const response = association?.responseText
      ? `响应摘录：${shortText(association.responseText, 500)}`
      : '未填写响应摘录。';
    const note = association
      ? `核对说明：${shortText(association.note, 300)}`
      : '尚未提交响应及证明材料关联。';
    return {
      id: `bid-requirement-${id}`,
      label: `${statusLabels[status]} · ${candidate.category}`,
      description: `源文第 ${paragraphIndex + 1} 段${inTable === undefined ? '' : inTable ? '（表格内）' : '（非表格正文）'}，段内 UTF-16 字符偏移 ${candidate.startOffset}–${candidate.endOffset}（起点含、终点不含）。${candidate.originalExcerpt.length > 500 ? '要求原文显示片段已截短，请以原文为准。' : ''}${response}${evidence}${note}`,
      row: paragraphIndex,
      column: 0,
      sourceExcerpt: sourceExcerpt(candidate.originalExcerpt, 500),
      category: candidate.category,
      status,
      startOffset: candidate.startOffset,
      endOffset: candidate.endOffset,
    };
  });
  const statusCounts = {
    found: findings.filter((finding) => finding.status === 'found').length,
    missing: findings.filter((finding) => finding.status === 'missing').length,
    manualReview: findings.filter((finding) => finding.status === 'manual-review').length,
  };
  return { findings, statusCounts };
}
