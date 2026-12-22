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
  ["Ctrl+N / Ctrl+O / Ctrl+S / Ctrl+W", "New, open, save, close"],
  ["F12 / Ctrl+Shift+S", "Save As"],
  ["Ctrl+P", "Print (PDF)"],
  ["Ctrl+Z / Ctrl+Y / F4", "Undo, redo, repeat last action"],
  ["Ctrl+C / Ctrl+X / Ctrl+V", "Copy, cut, paste"],
  ["Ctrl+B / Ctrl+I / Ctrl+U / Ctrl+5", "Bold, italic, underline, strikethrough"],
  ["Ctrl+1", "Format Cells"],
  ["Ctrl+Shift+! @ # $ % ^ ~", "Number, time, date, currency, percent, scientific, general"],
  ["Ctrl+Shift+&", "Outline border"],
  ["Ctrl+F / Ctrl+H", "Find, replace"],
  ["Ctrl+G / F5", "Go To"],
  ["Ctrl+D / Ctrl+R", "Fill down, fill right"],
  ["Ctrl+; / Ctrl+Shift+;", "Insert today's date, current time"],
  ["Ctrl+` ", "Show formulas"],
  ["Ctrl+9 / Ctrl+Shift+9", "Hide, unhide rows"],
  ["Ctrl+0 / Ctrl+Shift+0", "Hide, unhide columns"],
  ["Ctrl+Shift++ / Ctrl+-", "Insert, delete cells"],
  ["Shift+Space / Ctrl+Space", "Select row, column"],
  ["Shift+Alt+Right / Left", "Group, ungroup"],
  ["Ctrl+F3", "Define a name"],
  ["Alt+=", "AutoSum"],
  ["Shift+F3", "Insert Function"],
  ["F2 / Shift+F2", "Edit cell, edit note"],
  ["F4 (while editing)", "Cycle $ anchors in a reference"],
  ["F7", "Spelling"],
  ["Shift+F8", "Add to selection"],
  ["F9", "Calculate now"],
  ["Shift+F10", "Right-click menu"],
  ["Shift+F11", "Insert sheet"],
  ["Ctrl+PgUp / Ctrl+PgDn", "Previous, next sheet"],
  ["Ctrl+Arrow / Ctrl+Home / Ctrl+End", "Jump to edge of data, A1, last cell"],
  ["Ctrl+A", "Select all"],
  ["Alt, then letters", "Ribbon key tips (Alt H 0, Alt W F F, …)"],
  ["Alt+F8", "Macros"],
  ["Alt+Q", "Search commands"],
];

export { editTextOf };

/** F4 while editing a formula: cycle the reference at the caret through A1 → $A$1 → A$1 → $A1. */
export function toggleAnchor(text: string, caret: number): { text: string; caret: number } | null {
  if (!text.startsWith("=")) return null;
  const re = /(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_(])/g;
  let m: RegExpExecArray | null;
  let best: RegExpExecArray | null = null;
  while ((m = re.exec(text))) {
    const before = text[m.index - 1];
    if (before && /[A-Za-z0-9_.]/.test(before)) continue;
    if (m.index <= caret && caret <= m.index + m[0].length) { best = m; break; }
    if (m.index + m[0].length <= caret) best = m;
  }
  if (!best) return null;
  const [all, d1, col, d2, row] = best;
  const state = (d1 ? 1 : 0) * 2 + (d2 ? 1 : 0); // 0 A1, 3 $A$1, 1 A$1, 2 $A1
  const next = state === 0 ? "$C$R" : state === 3 ? "C$R" : state === 1 ? "$CR" : "CR";
  const rep = next.replace("C", col).replace("R", row);
  const out = text.slice(0, best.index) + rep + text.slice(best.index + all.length);
  return { text: out, caret: best.index + rep.length };
}
