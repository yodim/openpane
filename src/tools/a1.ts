/** A1 addresses without a sheet name: "B2", "A1:C10", whole columns "C:D" and whole rows "3:5". */

export const SHEET_ROWS = 1048576;
export const SHEET_COLUMNS = 16384;

/** Zero-based, inclusive cell box. */
export interface CellBox {
  r0: number;
  c0: number;
  r1: number;
  c1: number;
}

export function columnIndex(letters: string): number {
  let index = 0;
  for (const char of letters.toUpperCase()) index = index * 26 + (char.charCodeAt(0) - 64);
  return index - 1;
}

export function columnLetters(index: number): string {
  let n = index + 1;
  let result = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result;
}

export function cellName(row: number, column: number): string {
  return `${columnLetters(column)}${row + 1}`;
}

type Part = { row?: number; column?: number };

function parsePart(part: string): Part | undefined {
  const match = /^\$?([A-Za-z]{1,3})?\$?(\d{1,7})?$/.exec(part.trim());
  if (!match || (match[1] === undefined && match[2] === undefined)) return undefined;
  const result: Part = {};
  if (match[1] !== undefined) result.column = columnIndex(match[1]);
  if (match[2] !== undefined) result.row = Number(match[2]) - 1;
  return result;
}

/** Parses a local A1 address; undefined when it is not one (a name, a table, a typo). */
export function parseA1(address: string): CellBox | undefined {
  const pieces = address.trim().split(":");
  if (pieces.length > 2) return undefined;
  const start = parsePart(pieces[0]);
  const end = pieces.length === 2 ? parsePart(pieces[1]) : start;
  if (!start || !end) return undefined;
  let box: CellBox;
  const hasRow = (p: Part) => p.row !== undefined;
  const hasColumn = (p: Part) => p.column !== undefined;
  if (hasRow(start) && hasColumn(start) && hasRow(end) && hasColumn(end)) {
    box = { r0: start.row!, c0: start.column!, r1: end.row!, c1: end.column! };
  } else if (!hasRow(start) && !hasRow(end) && pieces.length === 2) {
    box = { r0: 0, c0: start.column!, r1: SHEET_ROWS - 1, c1: end.column! };
  } else if (!hasColumn(start) && !hasColumn(end) && pieces.length === 2) {
    box = { r0: start.row!, c0: 0, r1: end.row!, c1: SHEET_COLUMNS - 1 };
  } else {
    return undefined;
  }
  const normal = {
    r0: Math.min(box.r0, box.r1),
    r1: Math.max(box.r0, box.r1),
    c0: Math.min(box.c0, box.c1),
    c1: Math.max(box.c0, box.c1),
  };
  if (normal.r0 < 0 || normal.c0 < 0 || normal.r1 >= SHEET_ROWS || normal.c1 >= SHEET_COLUMNS) {
    return undefined;
  }
  return normal;
}

export function formatA1(box: CellBox): string {
  if (box.r0 === 0 && box.r1 === SHEET_ROWS - 1) {
    return `${columnLetters(box.c0)}:${columnLetters(box.c1)}`;
  }
  if (box.c0 === 0 && box.c1 === SHEET_COLUMNS - 1) return `${box.r0 + 1}:${box.r1 + 1}`;
  const start = cellName(box.r0, box.c0);
  const end = cellName(box.r1, box.c1);
  return start === end ? start : `${start}:${end}`;
}

export function boxCells(box: CellBox): number {
  return (box.r1 - box.r0 + 1) * (box.c1 - box.c0 + 1);
}

export function intersect(a: CellBox, b: CellBox): CellBox | undefined {
  const box = {
    r0: Math.max(a.r0, b.r0),
    c0: Math.max(a.c0, b.c0),
    r1: Math.min(a.r1, b.r1),
    c1: Math.min(a.c1, b.c1),
  };
  return box.r0 <= box.r1 && box.c0 <= box.c1 ? box : undefined;
}
