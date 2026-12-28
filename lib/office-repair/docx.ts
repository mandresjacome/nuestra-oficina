import type { OfficePackage } from './archive';

const BODY = /^word\/(?:document|header\d*|footer\d*)\.xml$/;
const TOKEN =
  /<w:tbl>|<w:tr[ >]|<\/w:tr>|<w:tc>|<\/w:tc>|<w:tcPr>|<w:tcPr\/>|<\/w:tcPr>|<w:hideMark\/>|<w:(?:headers|cellIns|cellDel|cellMerge|tcPrChange)[ />]|<w:t(?: [^>]*)?>([^<]*)/g;

type Cell = { text: string; marked: boolean; insertAt: number; selfClosed: boolean; properties: number };
type Row = { table: number; cells: Cell[] };

/** What a Word file loses in the editor and has to be given back on save. */
export type RowMemory = { key: string; table: number; marks: boolean[] }[];

function rowsOf(xml: string): Row[] {
  const rows: Row[] = [];
  const openRows: Row[] = [];
  const openCells: Cell[] = [];
  let table = 0;
  TOKEN.lastIndex = 0;
  for (let match = TOKEN.exec(xml); match; match = TOKEN.exec(xml)) {
    const token = match[0];
    const cell = openCells[openCells.length - 1];
    if (token === '<w:tbl>') table++;
    else if (token.startsWith('<w:tr')) {
      const row: Row = { table, cells: [] };
      rows.push(row);
      openRows.push(row);
    } else if (token === '</w:tr>') openRows.pop();
    else if (token === '<w:tc>') {
      const opened: Cell = { text: '', marked: false, insertAt: -1, selfClosed: false, properties: 0 };
      openRows[openRows.length - 1]?.cells.push(opened);
      openCells.push(opened);
    } else if (token === '</w:tc>') openCells.pop();
    else if (!cell) continue;
    else if (token === '<w:tcPr>') cell.properties++;
    else if (token === '<w:tcPr/>') {
      if (cell.properties === 0 && cell.insertAt < 0) Object.assign(cell, { insertAt: match.index, selfClosed: true });
    } else if (token === '</w:tcPr>') {
      if (--cell.properties === 0 && cell.insertAt < 0) cell.insertAt = match.index;
    } else if (token === '<w:hideMark/>') {
      if (cell.properties === 1) cell.marked = true;
    } else if (match[1] !== undefined) cell.text += match[1];
    // The schema puts hideMark before these, so the first one is where it goes.
    else if (cell.properties === 1 && cell.insertAt < 0) cell.insertAt = match.index;
  }
  return rows;
}

const keyOf = (row: Row): string => row.cells.map((cell) => cell.text).join('\u0001');

export async function rememberDocx(file: OfficePackage): Promise<RowMemory> {
  const memory: RowMemory = [];
  let base = 0;
  for (const name of file.names().filter((entry) => BODY.test(entry))) {
    const rows = rowsOf((await file.text(name)) ?? '');
    for (const row of rows)
      memory.push({ key: keyOf(row), table: base + row.table, marks: row.cells.map((c) => c.marked) });
    base += (rows[rows.length - 1]?.table ?? 0) + 1;
  }
  return memory.some((row) => row.marks.includes(true)) ? memory : [];
}

/** The candidate closest to where the last match left off; identical rows repeat a lot. */
function nearest(positions: number[] | undefined, expected: number): number | undefined {
  return positions?.reduce((best, position) =>
    Math.abs(position - expected) < Math.abs(best - expected) ? position : best,
  );
}

/**
 * Give cells back the `hideMark` the editor drops. Without it Word reserves a
 * full line for the end-of-cell mark of every empty cell, and long tables grow
 * by whole pages.
 */
function restoreHideMarks(xml: string, memory: RowMemory, index: Map<string, number[]>): string {
  const inserts: { at: number; skip: number; text: string }[] = [];
  let next = 0;
  let previous: { table: number; marks: boolean[] } | null = null;
  for (const row of rowsOf(xml)) {
    const found = nearest(index.get(keyOf(row)), next);
    let marks: boolean[] | undefined;
    if (found !== undefined) {
      marks = memory[found].marks;
      next = found + 1;
    } else if (memory[next]?.marks.length === row.cells.length) {
      // An edited row: the one that stood here originally is the best guide.
      marks = memory[next].marks;
      next++;
    } else if (previous?.table === row.table && previous.marks.length === row.cells.length) marks = previous.marks;
    if (!marks) continue;
    previous = { table: row.table, marks };
    row.cells.forEach((cell, column) => {
      if (!marks[column] || cell.marked || cell.insertAt < 0) return;
      inserts.push(
        cell.selfClosed
          ? { at: cell.insertAt, skip: '<w:tcPr/>'.length, text: '<w:tcPr><w:hideMark/></w:tcPr>' }
          : { at: cell.insertAt, skip: 0, text: '<w:hideMark/>' },
      );
    });
  }
  if (!inserts.length) return xml;
  inserts.sort((a, b) => a.at - b.at);
  const pieces: string[] = [];
  let from = 0;
  for (const { at, skip, text } of inserts) {
    pieces.push(xml.slice(from, at), text);
    from = at + skip;
  }
  pieces.push(xml.slice(from));
  return pieces.join('');
}

/** A note's own number mark means nothing outside the notes; x2t puts one in .doc text boxes. */
export async function repairConvertedDoc(file: OfficePackage): Promise<void> {
  await file.edit('word/document.xml', (xml) => xml.replace(/<w:(?:end|foot)noteRef\/>/g, ''));
}

export async function repairSavedDocx(file: OfficePackage, memory: RowMemory): Promise<void> {
  if (!memory.length) return;
  const index = new Map<string, number[]>();
  memory.forEach((row, position) => {
    const list = index.get(row.key);
    if (list) list.push(position);
    else index.set(row.key, [position]);
  });
  for (const name of file.names().filter((entry) => BODY.test(entry)))
    await file.edit(name, (xml) => restoreHideMarks(xml, memory, index));
}
