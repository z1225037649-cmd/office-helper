import type { BidEvidenceMaterial } from '../../core/contracts';

export interface NamedBidMaterial extends BidEvidenceMaterial {
  // Keep the highest issued number on surviving copies, including across a return to the form.
  sameName?: { number: number; lastIssued: number };
}

export function numberDuplicateBidMaterials(
  materials: readonly NamedBidMaterial[],
): NamedBidMaterial[] {
  const groups = new Map<string, number[]>();
  materials.forEach(({ fileName }, index) => {
    const name = fileName.normalize('NFC').trim().replace(/\s+/gu, ' ').toLowerCase();
    const group = groups.get(name) ?? [];
    group.push(index);
    groups.set(name, group);
  });

  const result = [...materials];
  for (const group of groups.values()) {
    if (group.length === 1 && materials[group[0]!]!.sameName === undefined) continue;
    const used = new Set<number>();
    let lastIssued = 0;
    for (const index of group) {
      const previous = materials[index]!.sameName;
      if (previous === undefined) continue;
      const { number, lastIssued: last } = previous;
      if (
        !Number.isSafeInteger(number) ||
        number < 1 ||
        used.has(number) ||
        !Number.isSafeInteger(last) ||
        last < number
      )
        throw new TypeError('同名材料编号无效，请重新导入材料。');
      used.add(number);
      lastIssued = Math.max(lastIssued, last);
    }
    const highest = lastIssued + (group.length - used.size);
    if (!Number.isSafeInteger(highest)) throw new TypeError('同名材料编号超出上限。');
    for (const index of group) {
      const material = materials[index]!;
      const number = material.sameName?.number ?? ++lastIssued;
      result[index] = { ...material, sameName: { number, lastIssued: highest } };
    }
  }
  return result;
}

export function bidMaterialLabel(material: NamedBidMaterial): string {
  return material.sameName
    ? `${material.fileName}（同名材料 ${material.sameName.number}）`
    : material.fileName;
}
