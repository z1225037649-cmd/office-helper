import { readBidEvidenceFile, readDocxParagraphs } from '../bid-checklist/materials';
import type { BidSource } from './model';

function ancestor(paragraph: Element, name: string) {
  for (let node = paragraph.parentNode; node; node = node.parentNode) {
    if ((node as Element).localName === name) return node;
  }
}

// Keep table rows and empty cells together so a missing price cannot shift subsequent columns.
export async function readBidSource(file: File): Promise<BidSource> {
  if (!/\.docx$/iu.test(file.name)) return readBidEvidenceFile(file);
  const paragraphs = await readDocxParagraphs(file);
  const lines: string[] = [];
  let lastRow: Node | undefined;
  let lastCell: Node | undefined;
  for (const { paragraph, text } of paragraphs) {
    const row = ancestor(paragraph, 'tr');
    const cell = ancestor(paragraph, 'tc');
    const value = row ? text.replace(/[\t\r\n]/gu, ' ') : text;
    if (!row || row !== lastRow) lines.push(value);
    else lines[lines.length - 1] += (cell === lastCell ? ' ' : '\t') + value;
    lastRow = row;
    lastCell = cell;
  }
  return { fileName: file.name, text: lines.join('\n') };
}
