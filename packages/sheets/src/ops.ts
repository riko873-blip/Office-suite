/** Structural edits on a Worksheet: insert/delete rows and columns, clear, copy. */
import { cellKey, keyCol, keyRow, MAX_COLS, MAX_ROWS, type RangeRef } from "./address";
import { Worksheet, type Cell, type ColInfo, type Note, type RowInfo } from "./model";
import { adjustFormulaForShift } from "./formula-text";

type Axis = "row" | "col";

function shiftMap<T>(m: Map<number, T>, at: number, delta: number): Map<number, T> {
  const out = new Map<number, T>();
  for (const [k, v] of m) {
    if (k < at) out.set(k, v);
    else if (delta < 0 && k < at - delta) continue; // deleted
    else out.set(k + delta, v);
  }
  return out;
}

function shiftRange(r: RangeRef, axis: Axis, at: number, delta: number): RangeRef | undefined {
  const lo = axis === "row" ? r.r1 : r.c1;
  const hi = axis === "row" ? r.r2 : r.c2;
  let nlo = lo, nhi = hi;
  if (delta > 0) {
    if (lo >= at) nlo += delta;
    if (hi >= at) nhi += delta;
  } else {
    const delEnd = at - delta - 1; // inclusive
    const shift = (x: number) => (x > delEnd ? x + delta : x >= at ? at : x);
    nlo = lo >= at && lo <= delEnd ? at : shift(lo);
    nhi = hi >= at && hi <= delEnd ? at - 1 : shift(hi);
    if (nhi < nlo) return undefined;
  }
  const max = axis === "row" ? MAX_ROWS : MAX_COLS;
  nhi = Math.min(nhi, max);
  return axis === "row" ? { ...r, r1: nlo, r2: nhi } : { ...r, c1: nlo, c2: nhi };
}

/** Insert (count > 0) or delete (count < 0) whole rows/columns starting at `at`. */
export function shiftAxis(ws: Worksheet, axis: Axis, at: number, count: number): void {
  const cells = new Map<number, Cell>();
  for (const [k, c] of ws.cells) {
    let r = keyRow(k), col = keyCol(k);
    const v = axis === "row" ? r : col;
    if (v >= at) {
      if (count < 0 && v < at - count) continue;
      if (axis === "row") r += count; else col += count;
    }
    if (r >= 1 && col >= 1 && r <= MAX_ROWS && col <= MAX_COLS) cells.set(cellKey(r, col), c);
  }
  ws.cells = cells;
  const notes = new Map<number, Note>();
  for (const [k, n] of ws.notes) {
    let r = keyRow(k), col = keyCol(k);
    const v = axis === "row" ? r : col;
    if (v >= at) {
      if (count < 0 && v < at - count) continue;
      if (axis === "row") r += count; else col += count;
    }
    notes.set(cellKey(r, col), n);
  }
  ws.notes = notes;
  if (axis === "row") ws.rows = shiftMap<RowInfo>(ws.rows, at, count);
  else ws.cols = shiftMap<ColInfo>(ws.cols, at, count);
  ws.merges = ws.merges.map((m) => shiftRange(m, axis, at, count)).filter((m): m is RangeRef => !!m && (m.r1 !== m.r2 || m.c1 !== m.c2));
  for (const v of ws.validations) v.ranges = v.ranges.map((r) => shiftRange(r, axis, at, count)).filter((r): r is RangeRef => !!r);
  ws.validations = ws.validations.filter((v) => v.ranges.length);
  // Formulas anywhere in the workbook follow the moved cells, as in Excel.
  for (const other of ws.workbook.sheets) {
    for (const c of other.cells.values()) {
      if (c.f) c.f = adjustFormulaForShift(c.f, other.name, ws.name, axis, at, count);
    }
    other !== ws && ws.workbook.markDirty(other);
  }
  ws.workbook.markDirty(ws);
}

/** Shift cells within a block (Range.Delete / Range.Insert with xlShiftUp/Down/Left/Right). */
export function shiftBlock(ws: Worksheet, r: RangeRef, dir: "up" | "down" | "left" | "right"): void {
  const cells = new Map<number, Cell>();
  const h = r.r2 - r.r1 + 1, w = r.c2 - r.c1 + 1;
  for (const [k, c] of ws.cells) {
    let row = keyRow(k), col = keyCol(k);
    const inCols = col >= r.c1 && col <= r.c2, inRows = row >= r.r1 && row <= r.r2;
    if (dir === "up" && inCols && row >= r.r1) { if (row <= r.r2) continue; row -= h; }
    else if (dir === "down" && inCols && row >= r.r1) row += h;
    else if (dir === "left" && inRows && col >= r.c1) { if (col <= r.c2) continue; col -= w; }
    else if (dir === "right" && inRows && col >= r.c1) col += w;
    if (row <= MAX_ROWS && col <= MAX_COLS) cells.set(cellKey(row, col), c);
  }
  ws.cells = cells;
  ws.workbook.markDirty(ws);
}

export interface ClearWhat { contents?: boolean; formats?: boolean }

export function clearRange(ws: Worksheet, r: RangeRef, what: ClearWhat): void {
  const whole = r.r1 === 1 && r.r2 === MAX_ROWS && r.c1 === 1 && r.c2 === MAX_COLS;
  if (whole && what.contents && what.formats) {
    ws.cells.clear();
  } else {
    for (const [k, c] of ws.cells) {
      const row = keyRow(k), col = keyCol(k);
      if (row < r.r1 || row > r.r2 || col < r.c1 || col > r.c2) continue;
      if (what.contents) { c.v = undefined; c.f = undefined; c.rich = undefined; }
      if (what.formats) c.s = 0;
      if (c.v === undefined && !c.f && c.s === 0) ws.cells.delete(k);
    }
  }
  if (what.formats) {
    ws.merges = ws.merges.filter((m) => !(m.r1 >= r.r1 && m.r2 <= r.r2 && m.c1 >= r.c1 && m.c2 <= r.c2));
    if (r.r1 === 1 && r.r2 === MAX_ROWS) for (let c = r.c1; c <= Math.min(r.c2, 16384); c++) { const ci = ws.cols.get(c); if (ci) delete ci.style; if (c > 1000 && !ws.cols.size) break; }
    if (r.c1 === 1 && r.c2 === MAX_COLS) for (const [rn, ri] of ws.rows) if (rn >= r.r1 && rn <= r.r2) delete ri.style;
  }
  ws.workbook.markDirty(ws);
}

/** Deep copy of a sheet's content into another (new) sheet. */
export function copySheetInto(src: Worksheet, dst: Worksheet, styleMap?: (s: number) => number): void {
  const sm = styleMap ?? ((s: number) => s);
  for (const [k, c] of src.cells) dst.cells.set(k, { ...c, s: sm(c.s) });
  for (const [k, v] of src.cols) dst.cols.set(k, { ...v, style: v.style !== undefined ? sm(v.style) : undefined });
  for (const [k, v] of src.rows) dst.rows.set(k, { ...v, style: v.style !== undefined ? sm(v.style) : undefined });
  dst.defaultColWidth = src.defaultColWidth;
  dst.defaultRowHeight = src.defaultRowHeight;
  dst.merges = src.merges.map((m) => ({ ...m }));
  dst.validations = structuredClone(src.validations);
  dst.shapes = src.shapes.map((s) => ({ ...s }));
  dst.view = { ...src.view };
  dst.pageSetup = structuredClone(src.pageSetup);
  dst.tabColor = src.tabColor;
  dst.autoFilter = src.autoFilter ? { ...src.autoFilter } : undefined;
}
