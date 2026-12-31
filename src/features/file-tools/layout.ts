import { validId } from '../sheet-tools/fields';

export interface TextBox {
  x: number;
  y: number;
  width: number;
  height: number;
  text: string;
}

/** Group by baseline proximity, then use the size of local glyphs to detect column gaps. */
export function layoutText(boxes: TextBox[]): string {
  const lines: TextBox[][] = [];
  const visible = boxes.filter(
    (box) => box.text.trim() && Number.isFinite(box.x + box.y + box.width + box.height),
  );
  for (const box of visible.sort((a, b) => a.y - b.y)) {
    const line = lines.at(-1);
    const start = line?.[0];
    if (!line || !start || box.y - start.y > Math.max(2, Math.max(start.height, box.height) * 0.5))
      lines.push([box]);
    else line.push(box);
  }
  return lines
    .map((line) => {
      let previous: TextBox | undefined;
      let text = '';
      for (const box of line.sort((a, b) => a.x - b.x)) {
        if (previous) {
          const gap = box.x - previous.x - previous.width;
          const size = Math.max(1, previous.height, box.height);
          if (gap > size * 0.85) text += '\t';
          else if (
            gap > size * 0.14 &&
            /[A-Za-z0-9]$/u.test(text) &&
            /^[A-Za-z0-9]/u.test(box.text)
          )
            text += ' ';
        }
        text += box.text.trim().replace(/[\r\n\t]+/gu, ' ');
        previous = box;
      }
      return text;
    })
    .join('\n');
}

export function pageNumbers(spec: string, total: number, limit = 500): number[] {
  if (!Number.isSafeInteger(total) || total < 1) throw new Error('PDF 里没有可用的页面。');
  const pages: number[] = [];
  for (const part of (spec.trim() || `1-${total}`).split(/[,，]/u)) {
    const match = /^\s*(\d+)\s*(?:[-–至]\s*(\d+))?\s*$/u.exec(part);
    if (!match) throw new Error('页码请用逗号或短横线分隔，例如 3,1-2。');
    const first = Number(match[1]);
    const last = Number(match[2] ?? first);
    if (Math.min(first, last) < 1 || Math.max(first, last) > total)
      throw new Error(`页码超出范围，这份文件共 ${total} 页。`);
    if (pages.length + Math.abs(last - first) + 1 > limit)
      throw new Error(`一次最多处理 ${limit} 页，请缩小页码范围。`);
    const step = first <= last ? 1 : -1;
    for (let n = first; n !== last + step; n += step) pages.push(n);
  }
  return pages;
}

export type MaskKind = '身份证' | '手机号' | '银行卡';
export const maskKinds: MaskKind[] = ['身份证', '手机号', '银行卡'];

export function maskSensitive(
  text: string,
  kinds: readonly MaskKind[],
  start = 0,
  end = text.length,
  full = false,
) {
  if (
    !Number.isInteger(start) ||
    !Number.isInteger(end) ||
    start < 0 ||
    end > text.length ||
    end <= start
  )
    throw new Error('请先选择需要遮盖的文字。');
  let count = 0;
  // Match on the original text so selecting part of a number cannot turn it into a different number.
  const normalized = text.replace(/[０-９ｘＸ＋－　]/gu, (char) => char.normalize('NFKC'));
  const numbers =
    /(?<!\d)(?:(?:(?:\+?86|0086)[ -]?)?1[3-9]\d[ -]?\d{4}[ -]?\d{4}|\d{6}[ -]?\d{8}[ -]?\d{3}[0-9Xx]|\d{4}(?:[ -]\d{4}){3}(?:[ -]\d{3}(?!\d))?|\d{15,19})(?!\d)/gu;
  let masked = '';
  let offset = 0;
  for (const match of normalized.matchAll(numbers)) {
    const index = match.index;
    const value = match[0];
    if (index < start || index + value.length > end) continue;
    const raw = value.replace(/[ +\-]/gu, '');
    const phone = /^(?:0086|86)?1[3-9]\d{9}$/u.test(raw);
    const id =
      /^\d{6}(?:(?:18|19|20)\d\d|\d\d)(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[\dXx]?$/u.test(
        raw,
      ) && [15, 18].includes(raw.length);
    const bankCard = !phone && /^\d{15,19}$/u.test(raw) && !validId(raw);
    if (!(
      (phone && kinds.includes('手机号')) ||
      (id && kinds.includes('身份证')) ||
      (bankCard && kinds.includes('银行卡'))
    ))
      continue;
    count++;
    let digit = 0;
    masked += text.slice(offset, index);
    offset = index + value.length;
    masked += text.slice(index, offset).replace(/[\dxX０-９ｘＸ]/gu, (letter) => {
      digit++;
      return full || (digit > (phone ? raw.length - 8 : 4) && digit <= raw.length - 4)
        ? '*'
        : letter;
    });
  }
  return { text: masked + text.slice(offset), count };
}

// A physical tab or newline always marks a cell boundary in the editor. Escaping the
// cell's own separators keeps the edited text as the sole source for redacted exports.
export function encodeCell(value: string) {
  return value
    .replaceAll('\\', '\\\\')
    .replaceAll('\t', '\\t')
    .replaceAll('\n', '\\n')
    .replaceAll('\r', '\\r');
}

export function decodeCell(value: string) {
  const escaped: Record<string, string> = { t: '\t', r: '\r', n: '\n', '\\': '\\' };
  return value.replace(/\\([trn\\])/gu, (_, code: string) => escaped[code]!);
}

export function safeName(value: string): string {
  const clean = Array.from(value.replace(/[<>:"/\\|?*\p{Cc}]/gu, '_').trim())
    .slice(0, 120)
    .join('')
    .replace(/[. ]+$/u, '');
  if (!clean) return '文件';
  return /^(?:con|prn|aux|nul|com\d|lpt\d)(?:\.|$)/iu.test(clean) ? `_${clean}` : clean;
}

export function reserveName(name: string, extension: string, used: Set<string>) {
  const base = safeName(name);
  if (!/^\.[a-z0-9]{1,10}$/iu.test(extension)) throw new Error('无法识别文件扩展名。');
  let output = base + extension;
  let suffix = 2;
  while (used.has(output.toLowerCase())) output = `${base} (${suffix++})${extension}`;
  used.add(output.toLowerCase());
  return output;
}

export function renamedFile(
  file: File,
  template: string,
  index: number,
  content: string,
  used: Set<string>,
) {
  const date = new Date(file.lastModified);
  const dateString = [date.getFullYear(), date.getMonth() + 1, date.getDate()]
    .map((n) => String(n).padStart(2, '0'))
    .join('-');
  const title = content
    .split(/\r?\n/u)
    .find((line) => line.trim())
    ?.trim()
    .slice(0, 40);
  if (template.includes('{内容}') && !title)
    throw new Error(`无法从“${file.name}”提取首行，请改用原名或日期。`);
  const replacements: Record<string, string> = {
    原名: file.name.replace(/\.[^.]+$/u, ''),
    日期: dateString,
    编号: String(index + 1).padStart(3, '0'),
    内容: title ?? '',
  };
  if (!template.trim() || /[{}]/u.test(template.replace(/\{(原名|日期|编号|内容)\}/gu, '')))
    throw new Error('请填写命名规则，并检查大括号内的字段。');
  const name = template.replace(
    /\{(原名|日期|编号|内容)\}/gu,
    (_, key: string) => replacements[key]!,
  );
  return reserveName(name, file.name.slice(file.name.lastIndexOf('.')), used);
}
export function stampPageNumbers(spec: string, total: number, mode?: 'single' | 'crossPage') {
  const pages = pageNumbers(spec.trim() === '全部' ? '' : spec, total);
  if (mode === 'crossPage') {
    if (pages.length < 2) throw new TypeError('骑缝章至少需要选择 2 页。');
    if (new Set(pages).size !== pages.length) throw new TypeError('骑缝章页码不能重复。');
    if (pages.length > 200) throw new TypeError('骑缝章一次最多跨越 200 页，请分批处理。');
  }
  return pages;
}
