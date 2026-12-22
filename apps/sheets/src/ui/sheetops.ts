/** Pure helpers behind Excel commands: decimals, sort, find, current region. */
import { CellError, cellText, keyCol, keyRow, type CellValue, type RangeRef, type Worksheet } from "@office/sheets";
import { editTextOf } from "../grid/Grid";

/** Increase/Decrease Decimal on a number format (Excel's behaviour for common formats). */
export function adjustDecimals(fmt: string, d: number, sample?: number): string {
  if (fmt === "General" || fmt === "") {
    // Start from the decimals the value currently shows.
    const shown = sample !== undefined && isFinite(sample) ? (String(+sample.toPrecision(10)).split(".")[1]?.length ?? 0) : 0;
    const n = Math.max(0, shown + d);
    return n ? "0." + "0".repeat(n) : "0";
  }
  return fmt
    .split(";")
    .map((sec) => {
      // Leave quoted text and [colour]/[locale] tags alone.
      const parts = sec.split(/("[^"]*"|\[[^\]]*\])/);
      let done = false;
      return parts
        .map((p, i) => {
          if (i % 2 === 1 || done) return p;
          const m = /(0|#)(\.(0+))?(?![0#.])/.exec(p);
          if (!m) return p;
          done = true;
          const cur = m[3]?.length ?? 0;
          const n = Math.max(0, cur + d);
          return p.slice(0, m.index) + m[1] + (n ? "." + "0".repeat(n) : "") + p.slice(m.index + m[0].length);
        })
        .join("");
    })
    .join(";");
}

/** The block of non-empty cells around the active cell (Ctrl+A / Sort's default range). */
export function currentRegion(ws: Worksheet, sel: RangeRef, active: { row: number; col: number }): RangeRef {
  if (sel.r1 !== sel.r2 || sel.c1 !== sel.c2) {
    // A selection of whole columns/rows is trimmed to the used area.
    const used = ws.usedRange();
    if (!used) return sel;
    return { r1: Math.max(sel.r1, used.r1), c1: Math.max(sel.c1, used.c1), r2: Math.min(sel.r2, used.r2), c2: Math.min(sel.c2, used.c2) };
  }
  const has = (r: number, c: number) => { const v = ws.getCell(r, c)?.v; return v !== undefined && v !== ""; };
  const a = { r1: active.row, c1: active.col, r2: active.row, c2: active.col };
  for (let grew = true, guard = 0; grew && guard < 10000; guard++) {
    grew = false;
    const rowHas = (r: number) => { for (let c = Math.max(1, a.c1 - 1); c <= a.c2 + 1; c++) if (has(r, c)) return true; return false; };
    const colHas = (c: number) => { for (let r = Math.max(1, a.r1 - 1); r <= a.r2 + 1; r++) if (has(r, c)) return true; return false; };
    if (a.r1 > 1 && rowHas(a.r1 - 1)) { a.r1--; grew = true; }
    if (rowHas(a.r2 + 1)) { a.r2++; grew = true; }
    if (a.c1 > 1 && colHas(a.c1 - 1)) { a.c1--; grew = true; }
    if (colHas(a.c2 + 1)) { a.c2++; grew = true; }
  }
  return a;
}

/** Guess whether the first row is a header (text over a column that holds other kinds of values). */
export function hasHeader(ws: Worksheet, a: RangeRef): boolean {
  if (a.r2 <= a.r1) return false;
  let text = 0, filled = 0, differs = false;
  for (let c = a.c1; c <= a.c2; c++) {
    const v = ws.getCell(a.r1, c)?.v;
    if (v === undefined || v === "") continue;
    filled++;
    if (typeof v === "string") text++;
    const below = ws.getCell(a.r1 + 1, c)?.v;
    if (below !== undefined && typeof below !== typeof v) differs = true;
    const st = ws.workbook.styles.get(ws.styleAt(a.r1, c));
    if (st.font.bold && !ws.workbook.styles.get(ws.styleAt(a.r1 + 1, c)).font.bold) differs = true;
  }
  return filled > 0 && text === filled && differs;
}

const rank = (v: CellValue | undefined) => (typeof v === "number" ? 0 : typeof v === "string" ? (v === "" ? 5 : 1) : typeof v === "boolean" ? 2 : v instanceof CellError ? 3 : 5);

/** Excel sort order: numbers, text (case-insensitive), logicals, errors; blanks always last. */
export function compareForSort(a: CellValue | undefined, b: CellValue | undefined, desc: boolean): number {
  const ra = rank(a), rb = rank(b);
  if (ra === 5 || rb === 5) return ra - rb;
  let r = ra - rb;
  if (!r) {
    if (typeof a === "number" && typeof b === "number") r = a - b;
    else if (typeof a === "string" && typeof b === "string") r = a.localeCompare(b, undefined, { sensitivity: "base", numeric: false });
    else if (typeof a === "boolean" && typeof b === "boolean") r = Number(a) - Number(b);
  }
  return desc ? -r : r;
}

export interface FindOpts { matchCase: boolean; whole: boolean }

function hay(ws: Worksheet, row: number, col: number): string {
  // Match what the cell shows, and its formula text.
  const c = ws.getCell(row, col);
  if (!c) return "";
  return c.f ? `${cellText(ws, row, col)}\u0000=${c.f}` : cellText(ws, row, col);
}

export function cellMatches(ws: Worksheet, row: number, col: number, q: string, o: FindOpts): boolean {
  if (!q) return false;
  const parts = hay(ws, row, col).split("\u0000");
  return parts.some((h) => {
    const a = o.matchCase ? h : h.toLowerCase(), b = o.matchCase ? q : q.toLowerCase();
    return o.whole ? a === b : a.includes(b);
  });
}

export function findNext(ws: Worksheet, q: string, o: FindOpts, from: { row: number; col: number }): { row: number; col: number } | null {
  const keys = [...ws.cells.keys()].sort((a, b) => keyRow(a) - keyRow(b) || keyCol(a) - keyCol(b));
  const after = keys.filter((k) => keyRow(k) > from.row || (keyRow(k) === from.row && keyCol(k) > from.col));
  const before = keys.filter((k) => !after.includes(k));
  for (const k of [...after, ...before]) if (cellMatches(ws, keyRow(k), keyCol(k), q, o)) return { row: keyRow(k), col: keyCol(k) };
  return null;
}

export function replaceIn(text: string, q: string, w: string, o: FindOpts): string {
  if (o.whole) return w;
  const re = new RegExp(q.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), o.matchCase ? "g" : "gi");
  return text.replace(re, () => w);
}

/** Point formula references at a renamed sheet. */
export function renameSheetInFormula(f: string, from: string, to: string): string {
  const q = (n: string) => (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(n) && !/^[A-Z]{1,3}\d+$/i.test(n) ? n : `'${n.replace(/'/g, "''")}'`);
  const esc = from.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const quoted = new RegExp(`'${from.replace(/'/g, "''").replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}'!`, "gi");
  const bare = new RegExp(`(?<![A-Za-z0-9_.'"])${esc}!`, "gi");
  // Skip string literals.
  return f
    .split(/("(?:[^"]|"")*")/)
    .map((part, i) => (i % 2 ? part : part.replace(quoted, `${q(to)}!`).replace(bare, `${q(to)}!`)))
    .join("");
}

export const SHORTCUTS: [string, string][] = [
  ["Ctrl+N / Ctrl+O / Ctrl+S", "New, open, save"],
  ["F12 / Ctrl+Shift+S", "Save As"],
  ["Ctrl+Z / Ctrl+Y", "Undo, redo"],
  ["Ctrl+C / Ctrl+X / Ctrl+V", "Copy, cut, paste"],
  ["Ctrl+B / Ctrl+I / Ctrl+U / Ctrl+5", "Bold, italic, underline, strikethrough"],
  ["Ctrl+1", "Format Cells"],
  ["Ctrl+F / Ctrl+H", "Find, replace"],
  ["Ctrl+G / F5", "Go To"],
  ["Ctrl+D / Ctrl+R", "Fill down, fill right"],
  ["Ctrl+; / Ctrl+Shift+;", "Insert today's date, current time"],
  ["Ctrl+Shift+%", "Percent format"],
  ["Alt+=", "AutoSum"],
  ["Shift+F3", "Insert Function"],
  ["F2", "Edit the active cell"],
  ["F9", "Calculate now"],
  ["Shift+F11", "Insert sheet"],
  ["Ctrl+PgUp / Ctrl+PgDn", "Previous, next sheet"],
  ["Ctrl+Arrow", "Jump to the edge of data"],
  ["Ctrl+A", "Select all"],
  ["Alt+F8", "Macros"],
  ["Alt+Q", "Search commands"],
];

export { editTextOf };
