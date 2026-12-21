/** A1-style cell addressing. Rows and columns are 1-based. */

export const MAX_ROWS = 1048576;
export const MAX_COLS = 16384;

export interface CellRef { row: number; col: number }
export interface RangeRef { r1: number; c1: number; r2: number; c2: number }

export function colToLetters(c: number): string {
  let s = "";
  while (c > 0) {
    const m = (c - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    c = Math.floor((c - 1) / 26);
  }
  return s;
}

export function lettersToCol(s: string): number {
  let n = 0;
  for (const ch of s.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

export function cellKey(row: number, col: number): number {
  return row * 16384 + (col - 1);
}
export function keyRow(k: number): number { return Math.floor(k / 16384); }
export function keyCol(k: number): number { return (k % 16384) + 1; }

export function formatCell(row: number, col: number, absolute = false): string {
  return absolute ? `$${colToLetters(col)}$${row}` : `${colToLetters(col)}${row}`;
}

export function formatRange(r: RangeRef, absolute = false): string {
  const whole = (r.c1 === 1 && r.c2 === MAX_COLS);
  const wholeCols = (r.r1 === 1 && r.r2 === MAX_ROWS);
  const d = absolute ? "$" : "";
  if (wholeCols && !whole) return `${d}${colToLetters(r.c1)}:${d}${colToLetters(r.c2)}`;
  if (whole && !wholeCols) return `${d}${r.r1}:${d}${r.r2}`;
  const a = formatCell(r.r1, r.c1, absolute);
  if (r.r1 === r.r2 && r.c1 === r.c2) return a;
  return `${a}:${formatCell(r.r2, r.c2, absolute)}`;
}

/** Parse "A1", "$B$2", "A1:C3", "A:C", "3:5". Returns undefined if not an address. */
export function parseRange(s: string): RangeRef | undefined {
  const t = s.replace(/\$/g, "").trim().toUpperCase();
  let m = /^([A-Z]{1,3})(\d+)(?::([A-Z]{1,3})(\d+))?$/.exec(t);
  if (m) {
    const c1 = lettersToCol(m[1]), r1 = +m[2];
    const c2 = m[3] ? lettersToCol(m[3]) : c1, r2 = m[4] ? +m[4] : r1;
    if (c1 > MAX_COLS || c2 > MAX_COLS || r1 < 1 || r2 < 1 || r1 > MAX_ROWS || r2 > MAX_ROWS) return undefined;
    return norm({ r1, c1, r2, c2 });
  }
  m = /^([A-Z]{1,3}):([A-Z]{1,3})$/.exec(t);
  if (m) return norm({ r1: 1, c1: lettersToCol(m[1]), r2: MAX_ROWS, c2: lettersToCol(m[2]) });
  m = /^(\d+):(\d+)$/.exec(t);
  if (m) return norm({ r1: +m[1], c1: 1, r2: +m[2], c2: MAX_COLS });
  return undefined;
}

export function norm(r: RangeRef): RangeRef {
  return { r1: Math.min(r.r1, r.r2), c1: Math.min(r.c1, r.c2), r2: Math.max(r.r1, r.r2), c2: Math.max(r.c1, r.c2) };
}

/** Split "'Sheet 1'!A1:B2" into sheet name and address part. */
export function splitSheetRef(s: string): { sheet?: string; ref: string } {
  const t = s.trim();
  const m = /^(?:'((?:[^']|'')+)'|([^'!]+))!(.+)$/.exec(t);
  if (!m) return { ref: t };
  return { sheet: (m[1] ?? m[2]).replace(/''/g, "'"), ref: m[3] };
}

export function quoteSheet(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}

export function intersects(a: RangeRef, b: RangeRef): boolean {
  return a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2;
}

export function contains(a: RangeRef, row: number, col: number): boolean {
  return row >= a.r1 && row <= a.r2 && col >= a.c1 && col <= a.c2;
}
