import { readDocxParagraphs } from '../bid-checklist/materials';

export const columnsPerPage = 8;

export interface PrintRow {
  cells: string[];
  table?: boolean;
  first?: boolean;
}

function children(node: Element, name: string) {
  return Array.from(node.childNodes).filter(
    (child): child is Element => child.nodeType === 1 && (child as Element).localName === name,
  );
}

/** Complex tables fall back to paragraph order, so a merged cell cannot shift other columns. */
function simpleGrid(table: Element) {
  for (const tag of ['tbl', 'gridSpan', 'hMerge', 'vMerge', 'gridBefore', 'gridAfter']) {
    if (table.getElementsByTagNameNS('*', tag).length) return;
  }
  const rows = children(table, 'tr').map((row) => children(row, 'tc'));
  const width = rows[0]?.length;
  if (!width || width > columnsPerPage || rows.some((row) => row.length !== width)) return;
  if (
    rows.length !== table.getElementsByTagNameNS('*', 'tr').length ||
    rows.length * width !== table.getElementsByTagNameNS('*', 'tc').length
  )
    return;
  return rows;
}

export async function documentRows(file: File): Promise<PrintRow[]> {
  const paragraphs = await readDocxParagraphs(file);
  const rows: PrintRow[] = [];
  let activeTable: Element | undefined;
  let cells: Map<Element, { row: PrintRow; index: number }> | undefined;
  for (const { paragraph, text } of paragraphs) {
    let table: Element | undefined;
    let cell: Element | undefined;
    for (let node = paragraph.parentNode; node && node.nodeType === 1; node = node.parentNode) {
      const element = node as Element;
      if (element.localName === 'tc') cell = element;
      if (element.localName === 'tbl') table = element;
    }
    if (table !== activeTable) {
      activeTable = table;
      cells = undefined;
      const grid = table && simpleGrid(table);
      if (grid) {
        cells = new Map();
        for (const [rowIndex, columns] of grid.entries()) {
          const row = {
            cells: new Array<string>(columns.length),
            table: true,
            first: rowIndex === 0,
          };
          rows.push(row);
          for (const [columnIndex, column] of columns.entries())
            cells.set(column, { row, index: columnIndex });
        }
      }
    }
    const target = cell && cells?.get(cell);
    if (target) {
      const { row, index } = target;
      const previous = row.cells[index];
      row.cells[index] = previous === undefined ? text : `${previous}\n${text}`;
    } else rows.push({ cells: [text] });
  }
  return rows;
}
