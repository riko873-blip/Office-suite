import { estimateTextWidth } from "../styles";
import { formatValue, isDateFormat } from "@office/numfmt";
import {
  Missing, VbArray, VbDate, VbErrorValue, VbNull, VbaError, deref, isNumericString, isVbObject, parseDateString,
  parseNumberString, toBool, toLong, toNumber, toStr, type Value,
} from "@office/vba";
import { cellKey, contains, formatCell, formatRange, intersects, keyCol, keyRow, lettersToCol, MAX_COLS, MAX_ROWS, parseRange, quoteSheet, splitSheetRef, type RangeRef } from "../address";
import { CellError, pointsToWidth, widthToPoints, Worksheet, type DataValidation, type ErrorCode } from "../model";
import { clearRange, shiftAxis, shiftBlock } from "../ops";
import { colorFromVba, colorToVba, INDEXED_COLORS, type BorderEdge, type BorderStyle, type Font, type Style } from "../styles";
import { Args, ERR_BY_NUM, NOPE, Obj, errValue, type Got } from "./base";
import { LINE_STYLES, XL } from "./constants";
import type { ExcelApp } from "./app";

export type RangeMode = "cells" | "rows" | "cols";

const H_ALIGN: Record<number, Style["alignment"]["horizontal"]> = { 1: "general", [-4131]: "left", [-4108]: "center", [-4152]: "right", [-4130]: "justify", [-4117]: "distributed", 5: "fill", 7: "centerContinuous" };
const V_ALIGN: Record<number, Style["alignment"]["vertical"]> = { [-4160]: "top", [-4108]: "center", [-4107]: "bottom", [-4130]: "justify", [-4117]: "distributed" };
const invert = <T extends string>(m: Record<number, T | undefined>) => Object.fromEntries(Object.entries(m).map(([k, v]) => [v, Number(k)])) as Record<string, number>;
const H_ALIGN_R = invert(H_ALIGN), V_ALIGN_R = invert(V_ALIGN);

/** Convert a stored cell value to what VBA's .Value returns. */
export function cellToVba(ws: Worksheet, row: number, col: number, value2 = false): Value {
  let c = ws.getCell(row, col);
  if (c?.f && ws.workbook.calc) { ws.workbook.recalc(); c = ws.getCell(row, col); }
  if (!c || c.v === undefined) return undefined;
  const v = c.v;
  if (v instanceof CellError) return errValue(v.code);
  if (typeof v === "number" && !value2) {
    const fmt = ws.workbook.styles.get(c.s).numFmt;
    if (isDateFormat(fmt) && v >= 0 && v < 2958466) return new VbDate(v);
  }
  return v;
}

/** Store a VBA value into a cell the way Excel does (parsing strings unless the cell is Text-formatted). */
export function vbaToCell(ws: Worksheet, row: number, col: number, v: Value): void {
  v = deref(v);
  const wb = ws.workbook;
  const c = ws.ensureCell(row, col);
  c.f = undefined;
  c.fa = undefined;
  c.rich = undefined;
  wb.noteCell(ws, row, col);
  if (v === undefined || v === VbNull || v === Missing) { c.v = undefined; wb.markDirty(ws); return; }
  if (v instanceof VbDate) {
    c.v = v.serial;
    const st = wb.styles.get(c.s);
    if (st.numFmt === "General") {
      const hasTime = v.serial !== Math.floor(v.serial);
      c.s = wb.styles.derive(c.s, (s) => ({ ...s, numFmt: Math.floor(v.serial) === 0 ? "h:mm:ss" : hasTime ? "m/d/yyyy h:mm" : "m/d/yyyy" }));
    }
  } else if (typeof v === "number" || typeof v === "boolean") c.v = v;
  else if (v instanceof VbErrorValue) c.v = new CellError((ERR_BY_NUM[v.code] ?? "#N/A") as ErrorCode);
  else if (typeof v === "string") {
    const fmt = wb.styles.get(c.s).numFmt;
    if (v.startsWith("=") && v.length > 1) { c.f = v.slice(1); c.v = undefined; wb.formulaEntered(ws, row, col); wb.noteCell(ws, row, col); }
    else if (v.startsWith("'")) c.v = v.slice(1);
    else if (fmt === "@" || v === "") c.v = v;
    else c.v = parseInput(v, (f) => { c.s = wb.styles.derive(c.s, (s) => ({ ...s, numFmt: f })); }, fmt);
  } else if (isVbObject(v)) throw new VbaError(13);
  else c.v = toStr(v);
  wb.markDirty(ws);
}

/** Mark a formula cell as a dynamic-array formula (as typed in Excel 365): its result may spill. */
export function setDynamic(ws: Worksheet, row: number, col: number): void {
  const c = ws.getCell(row, col);
  if (c?.f && !c.fa) {
    c.fa = formatCell(row, col);
    ws.workbook.noteCell(ws, row, col);
    ws.workbook.markDirty(ws);
  }
}

/** Excel's interpretation of typed text: numbers, percentages, dates, booleans. */
export function parseInput(s: string, setFormat: (f: string) => void, currentFmt = "General"): number | string | boolean {
  const t = s.trim();
  if (/^(true|false)$/i.test(t)) return t.toLowerCase() === "true";
  const pct = /^([+-]?[\d.,]+)\s*%$/.exec(t);
  if (pct && isNumericString(pct[1])) { if (currentFmt === "General") setFormat("0%"); return parseNumberString(pct[1])! / 100; }
  if (isNumericString(t) && !/^&[HO]/i.test(t)) {
    const n = parseNumberString(t)!;
    if (/^\$/.test(t) && currentFmt === "General") setFormat('"$"#,##0.00');
    return n;
  }
  if (/\d/.test(t) && /[/:-]|\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)/i.test(t)) {
    const d = parseDateString(t);
    if (d) {
      if (currentFmt === "General") {
        const hasTime = /:/.test(t), hasDate = /[/-]|[a-z]{3}/i.test(t.replace(/\s*[ap]m$/i, ""));
        setFormat(hasDate && hasTime ? "m/d/yyyy h:mm" : hasTime ? "h:mm" : /[a-z]{3}/i.test(t) ? "d-mmm-yy" : "m/d/yyyy");
      }
      return d.serial;
    }
  }
  return s;
}

/** The text a cell displays (Range.Text). */
export function cellText(ws: Worksheet, row: number, col: number): string {
  let c = ws.getCell(row, col);
  if (c?.f && ws.workbook.calc) { ws.workbook.recalc(); c = ws.getCell(row, col); }
  if (!c || c.v === undefined) return "";
  if (c.v instanceof CellError) return c.v.code;
  const fmt = ws.workbook.styles.get(c.s).numFmt;
  return formatValue(c.v, fmt, { mode: "excel" }).text;
}

function borderStyleFrom(ls: number, weight: number): BorderStyle | undefined {
  const name = LINE_STYLES[ls];
  if (!name || ls === XL.xllinestylenone) return undefined;
  const medium = weight === XL.xlmedium, thick = weight === XL.xlthick, hair = weight === XL.xlhairline;
  switch (name) {
    case "continuous": return thick ? "thick" : medium ? "medium" : hair ? "hair" : "thin";
    case "dashed": return medium || thick ? "mediumDashed" : "dashed";
    case "dashDot": return medium || thick ? "mediumDashDot" : "dashDot";
    case "dashDotDot": return medium || thick ? "mediumDashDotDot" : "dashDotDot";
    case "dotted": return "dotted";
    case "double": return "double";
    case "slantDashDot": return "slantDashDot";
  }
  return "thin";
}
function lineStyleOf(e: BorderEdge | undefined): number {
  if (!e) return XL.xllinestylenone;
  switch (e.style) {
    case "dashed": case "mediumDashed": return XL.xldash;
    case "dotted": return XL.xldot;
    case "double": return XL.xldouble;
    case "dashDot": case "mediumDashDot": return XL.xldashdot;
    case "dashDotDot": case "mediumDashDotDot": return XL.xldashdotdot;
    case "slantDashDot": return XL.xlslantdashdot;
  }
  return XL.xlcontinuous;
}
function weightOf(e: BorderEdge | undefined): number {
  if (!e) return XL.xlthin;
  if (e.style === "thick") return XL.xlthick;
  if (e.style === "hair") return XL.xlhairline;
  if (/^medium/.test(e.style)) return XL.xlmedium;
  return XL.xlthin;
}

// ---------------------------------------------------------------------------------

export class RangeObj extends Obj {
  readonly typeName = "Range";

  constructor(readonly app: ExcelApp, readonly ws: Worksheet, readonly areas: RangeRef[], readonly mode: RangeMode = "cells") {
    super();
    if (!areas.length) throw new VbaError(1004);
  }

  get first(): RangeRef { return this.areas[0]; }
  get r1(): number { return this.first.r1; }
  get c1(): number { return this.first.c1; }
  get rowsCount(): number { return this.first.r2 - this.first.r1 + 1; }
  get colsCount(): number { return this.first.c2 - this.first.c1 + 1; }
  private isWholeRows(a: RangeRef): boolean { return a.c1 === 1 && a.c2 === MAX_COLS; }
  private isWholeCols(a: RangeRef): boolean { return a.r1 === 1 && a.r2 === MAX_ROWS; }

  private sub(areas: RangeRef[], mode: RangeMode = "cells"): RangeObj {
    return new RangeObj(this.app, this.ws, areas, mode);
  }

  /** Iterate existing-or-implied cells, bounded to the used area for huge ranges. */
  *cellsIn(onlyExisting = false): Generator<[number, number]> {
    for (const a of this.areas) {
      const big = (a.r2 - a.r1 + 1) * (a.c2 - a.c1 + 1) > 2_000_000;
      if (onlyExisting || big) {
        const keys = [...this.ws.cells.keys()].filter((k) => contains(a, keyRow(k), keyCol(k))).sort((x, y) => x - y);
        for (const k of keys) yield [keyRow(k), keyCol(k)];
        continue;
      }
      for (let r = a.r1; r <= a.r2; r++) for (let c = a.c1; c <= a.c2; c++) yield [r, c];
    }
  }

  // ---- style application ----------------------------------------------------------

  /** Apply a style change to every cell in the range (and row/column defaults for whole rows/cols). */
  applyStyle(change: (s: Style) => Style): void {
    const st = this.ws.workbook.styles;
    const memo = new Map<number, number>();
    const derive = (id: number) => {
      let n = memo.get(id);
      if (n === undefined) { n = st.derive(id, change); memo.set(id, n); }
      return n;
    };
    for (const a of this.areas) {
      if (this.isWholeCols(a)) {
        const maxC = Math.min(a.c2, Math.max(256, ...[...this.ws.cells.keys()].map(keyCol)));
        for (let c = a.c1; c <= maxC; c++) {
          const ci = this.ws.cols.get(c) ?? {};
          ci.style = derive(ci.style ?? 0);
          this.ws.cols.set(c, ci);
        }
        for (const [, ri] of this.ws.rows) if (ri.style !== undefined && this.isWholeRows(a)) ri.style = derive(ri.style);
        for (const [k, cell] of this.ws.cells) if (keyCol(k) >= a.c1 && keyCol(k) <= a.c2) cell.s = derive(cell.s);
        continue;
      }
      if (this.isWholeRows(a)) {
        for (let r = a.r1; r <= a.r2; r++) {
          const ri = this.ws.rows.get(r) ?? {};
          ri.style = derive(ri.style ?? 0);
          this.ws.rows.set(r, ri);
        }
        for (const [k, cell] of this.ws.cells) if (keyRow(k) >= a.r1 && keyRow(k) <= a.r2) cell.s = derive(cell.s);
        continue;
      }
      for (let r = a.r1; r <= a.r2; r++) {
        for (let c = a.c1; c <= a.c2; c++) {
          const cell = this.ws.ensureCell(r, c);
          cell.s = derive(cell.s);
        }
      }
    }
    this.ws.workbook.markDirty(this.ws);
  }

  /** Apply a change that depends on the cell's position within each area (for borders). */
  applyStylePositional(change: (s: Style, r: number, c: number, a: RangeRef) => Style | undefined): void {
    const st = this.ws.workbook.styles;
    for (const a of this.areas) {
      const r2 = Math.min(a.r2, this.isWholeCols(a) ? (this.ws.usedRange()?.r2 ?? 1) : a.r2);
      const c2 = Math.min(a.c2, this.isWholeRows(a) ? (this.ws.usedRange()?.c2 ?? 1) : a.c2);
      const area = { ...a, r2, c2 };
      for (let r = a.r1; r <= r2; r++) {
        for (let c = a.c1; c <= c2; c++) {
          const cur = st.get(this.ws.styleAt(r, c));
          const next = change(structuredClone(cur), r, c, area);
          if (!next) continue;
          this.ws.ensureCell(r, c).s = st.intern(next);
        }
      }
    }
    this.ws.workbook.markDirty(this.ws);
  }

  styleOfFirst(): Style {
    return this.ws.workbook.styles.get(this.ws.styleAt(this.r1, this.c1));
  }

  // ---- values -------------------------------------------------------------------------

  getValue(value2 = false): Value {
    const a = this.first;
    if (a.r1 === a.r2 && a.c1 === a.c2) return cellToVba(this.ws, a.r1, a.c1, value2);
    const rows = Math.min(a.r2, MAX_ROWS) - a.r1 + 1, cols = a.c2 - a.c1 + 1;
    if (rows * cols > 5_000_000) throw new VbaError(7);
    const arr = VbArray.create([[1, rows], [1, cols]], "Variant", () => undefined);
    for (const k of this.ws.cells.keys()) {
      const r = keyRow(k), c = keyCol(k);
      if (r >= a.r1 && r <= a.r2 && c >= a.c1 && c <= a.c2) arr.put([r - a.r1 + 1, c - a.c1 + 1], cellToVba(this.ws, r, c, value2));
    }
    return arr;
  }

  setValue(v: Value): void {
    v = isVbObject(v) ? deref(v) : v;
    if (v instanceof VbArray) {
      const a = this.first;
      for (let r = a.r1; r <= a.r2; r++) {
        for (let c = a.c1; c <= a.c2; c++) {
          const i = r - a.r1, j = c - a.c1;
          let x: Value;
          if (v.dims === 2) {
            const ri = v.lb[0] + i, cj = v.lb[1] + j;
            x = ri <= v.ubound(0) && cj <= v.ubound(1) ? v.get([ri, cj]) : errValue("#N/A");
          } else if (v.dims === 1) {
            // A 1-D array fills across a row; extra rows repeat it.
            const cj = v.lb[0] + j;
            x = cj <= v.ubound(0) ? v.get([cj]) : errValue("#N/A");
          } else x = undefined;
          vbaToCell(this.ws, r, c, x);
        }
      }
      return;
    }
    for (const a of this.areas) {
      const r2 = this.isWholeCols(a) ? Math.max(a.r1, this.ws.usedRange()?.r2 ?? a.r1) : a.r2;
      const c2 = this.isWholeRows(a) ? Math.max(a.c1, this.ws.usedRange()?.c2 ?? a.c1) : a.c2;
      if (v === undefined) { clearRange(this.ws, { ...a }, { contents: true }); continue; }
      for (let r = a.r1; r <= r2; r++) for (let c = a.c1; c <= c2; c++) vbaToCell(this.ws, r, c, v);
    }
  }

  // ---- navigation ---------------------------------------------------------------------

  /** Cells(row, col) relative to this range's top-left; Cells(i) walks across then down. */
  cellAt(row: number, col?: number): RangeObj {
    let r: number, c: number;
    if (col === undefined) {
      const i = row - 1;
      if (this.mode === "rows") return this.sub([{ r1: this.r1 + i, c1: this.c1, r2: this.r1 + i, c2: this.first.c2 }], "cells");
      if (this.mode === "cols") return this.sub([{ r1: this.r1, c1: this.c1 + i, r2: this.first.r2, c2: this.c1 + i }], "cells");
      const w = this.colsCount;
      r = this.r1 + Math.floor(i / w);
      c = this.c1 + (i % w);
    } else {
      r = this.r1 + row - 1;
      c = this.c1 + col - 1;
    }
    if (r < 1 || c < 1 || r > MAX_ROWS || c > MAX_COLS) throw new VbaError(1004);
    return this.sub([{ r1: r, c1: c, r2: r, c2: c }]);
  }

  end(dir: number): RangeObj {
    const [dr, dc] = dir === XL.xlup ? [-1, 0] : dir === XL.xldown ? [1, 0] : dir === XL.xltoleft ? [0, -1] : [0, 1];
    let r = this.r1, c = this.c1;
    const filled = (rr: number, cc: number) => { const x = this.ws.getCell(rr, cc); return !!x && (x.v !== undefined && x.v !== "" || !!x.f); };
    const inb = (rr: number, cc: number) => rr >= 1 && cc >= 1 && rr <= MAX_ROWS && cc <= MAX_COLS;
    // Fast path for xlUp / xlToLeft from the sheet edge (the common LastRow idiom)
    if ((dir === XL.xlup && r === MAX_ROWS) || (dir === XL.xltoleft && c === MAX_COLS)) {
      let best = 1;
      for (const k of this.ws.cells.keys()) {
        const kr = keyRow(k), kc = keyCol(k);
        if (dir === XL.xlup && kc === c && filled(kr, kc) && kr > best) best = kr;
        if (dir === XL.xltoleft && kr === r && filled(kr, kc) && kc > best) best = kc;
      }
      return dir === XL.xlup ? this.sub([{ r1: best, c1: c, r2: best, c2: c }]) : this.sub([{ r1: r, c1: best, r2: r, c2: best }]);
    }
    const bounds = this.ws.usedRange();
    const limitR = dr > 0 ? Math.max(bounds?.r2 ?? 1, r) + 1 : 1;
    const limitC = dc > 0 ? Math.max(bounds?.c2 ?? 1, c) + 1 : 1;
    const beyond = (rr: number, cc: number) => (dr > 0 && rr > limitR) || (dc > 0 && cc > limitC);
    if (filled(r, c) && inb(r + dr, c + dc) && filled(r + dr, c + dc)) {
      while (inb(r + dr, c + dc) && filled(r + dr, c + dc)) { r += dr; c += dc; }
    } else {
      r += dr; c += dc;
      while (inb(r, c) && !filled(r, c) && !beyond(r, c)) { r += dr; c += dc; }
      if (!inb(r, c) || beyond(r, c)) {
        r = dr > 0 ? MAX_ROWS : dr < 0 ? 1 : r;
        c = dc > 0 ? MAX_COLS : dc < 0 ? 1 : c;
        if (dr) c = this.c1; else r = this.r1;
      }
    }
    return this.sub([{ r1: r, c1: c, r2: r, c2: c }]);
  }

  address(rowAbs = true, colAbs = true, external = false): string {
    const one = (a: RangeRef) => {
      let s = formatRange(a, true);
      if (!rowAbs) s = s.replace(/\$(\d)/g, "$1");
      if (!colAbs) s = s.replace(/\$([A-Z])/g, "$1");
      return s;
    };
    const s = this.areas.map(one).join(",");
    return external ? `[${this.ws.workbook.fileName}]${quoteSheet(this.ws.name)}!${s}` : s;
  }

  mergeArea(): RangeObj {
    const m = this.ws.merges.find((x) => contains(x, this.r1, this.c1));
    return this.sub([m ?? { r1: this.r1, c1: this.c1, r2: this.r1, c2: this.c1 }]);
  }

  merge(across = false): void {
    for (const a of this.areas) {
      const rows = across ? Array.from({ length: a.r2 - a.r1 + 1 }, (_, i) => ({ ...a, r1: a.r1 + i, r2: a.r1 + i })) : [a];
      for (const m of rows) {
        if (m.r1 === m.r2 && m.c1 === m.c2) continue;
        this.ws.merges = this.ws.merges.filter((x) => !intersects(x, m));
        this.ws.merges.push({ ...m });
        // Excel keeps only the top-left value
        for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) {
          if (r === m.r1 && c === m.c1) continue;
          const cell = this.ws.getCell(r, c);
          if (cell) { cell.v = undefined; cell.f = undefined; }
        }
      }
    }
    this.ws.workbook.markDirty(this.ws);
  }

  unmerge(): void {
    for (const a of this.areas) this.ws.merges = this.ws.merges.filter((x) => !intersects(x, a));
    this.ws.workbook.markDirty(this.ws);
  }

  top(): number { return this.ws.rowTop(this.r1); }
  left(): number { return this.ws.colLeft(this.c1); }
  width(): number { let w = 0; for (let c = this.c1; c <= Math.min(this.first.c2, this.c1 + 5000); c++) w += widthToPoints(this.ws.colWidth(c)); return w; }
  height(): number { let h = 0; for (let r = this.r1; r <= Math.min(this.first.r2, this.r1 + 100000); r++) h += this.ws.rowHeight(r); return h; }

  private autoFitColumns(): void {
    for (const a of this.areas) {
      for (let c = a.c1; c <= Math.min(a.c2, a.c1 + 500); c++) {
        let maxPt = 0;
        for (const k of this.ws.cells.keys()) {
          if (keyCol(k) !== c) continue;
          const r = keyRow(k);
          if (!this.isWholeCols(a) && (r < a.r1 || r > a.r2)) continue;
          if (this.ws.merges.some((m) => contains(m, r, c) && m.c1 !== m.c2)) continue;
          const text = cellText(this.ws, r, c);
          if (!text) continue;
          const font = this.ws.workbook.styles.get(this.ws.getCell(r, c)!.s).font;
          maxPt = Math.max(maxPt, estimateTextWidth(text, font));
        }
        if (maxPt > 0) {
          const ci = this.ws.cols.get(c) ?? {};
          ci.width = Math.min(255, pointsToWidth(maxPt + 7));
          ci.customWidth = true;
          this.ws.cols.set(c, ci);
        }
      }
    }
    this.ws.workbook.markDirty(this.ws);
  }

  private autoFitRows(): void {
    for (const a of this.areas) {
      const r2 = this.isWholeCols(a) ? (this.ws.usedRange()?.r2 ?? 1) : a.r2;
      for (let r = a.r1; r <= r2; r++) {
        let maxH = 0;
        for (const k of this.ws.cells.keys()) {
          if (keyRow(k) !== r) continue;
          const c = keyCol(k);
          const cell = this.ws.getCell(r, c)!;
          const st = this.ws.workbook.styles.get(cell.s);
          const lineH = st.font.size * 1.32;
          let lines = 1;
          const text = cellText(this.ws, r, c);
          if (st.alignment.wrapText && text) {
            const widthPt = widthToPoints(this.ws.colWidth(c)) - 4;
            lines = text.split(/\n/).reduce((n, para) => n + Math.max(1, Math.ceil(estimateTextWidth(para, st.font) / Math.max(widthPt, 1))), 0);
          } else if (text.includes("\n")) lines = text.split("\n").length;
          maxH = Math.max(maxH, lineH * lines + 3);
        }
        const ri = this.ws.rows.get(r) ?? {};
        ri.height = maxH ? Math.max(Math.round(maxH * 4) / 4, 12) : undefined;
        ri.customHeight = undefined;
        this.ws.rows.set(r, ri);
      }
    }
    this.ws.workbook.markDirty(this.ws);
  }

  private setOutline(delta: number): void {
    for (const a of this.areas) {
      if (this.isWholeRows(a) || this.mode === "rows") {
        for (let r = a.r1; r <= a.r2; r++) {
          const ri = this.ws.rows.get(r) ?? {};
          ri.outline = Math.max(0, Math.min(7, (ri.outline ?? 0) + delta)) || undefined;
          this.ws.rows.set(r, ri);
        }
      } else if (this.isWholeCols(a) || this.mode === "cols") {
        for (let c = a.c1; c <= a.c2; c++) {
          const ci = this.ws.cols.get(c) ?? {};
          ci.outline = Math.max(0, Math.min(7, (ci.outline ?? 0) + delta)) || undefined;
          this.ws.cols.set(c, ci);
        }
      } else throw new VbaError(1004, "Group method of Range class failed");
    }
    this.ws.workbook.markDirty(this.ws);
  }

  private deleteRange(shift: number | undefined): void {
    for (const a of [...this.areas].sort((x, y) => y.r1 - x.r1 || y.c1 - x.c1)) {
      if (this.isWholeRows(a) || this.mode === "rows") shiftAxis(this.ws, "row", a.r1, -(a.r2 - a.r1 + 1));
      else if (this.isWholeCols(a) || this.mode === "cols") shiftAxis(this.ws, "col", a.c1, -(a.c2 - a.c1 + 1));
      else {
        const up = shift === XL.xlshiftup || (shift === undefined && a.c2 - a.c1 >= a.r2 - a.r1);
        shiftBlock(this.ws, a, up ? "up" : "left");
      }
    }
  }

  private insertRange(shift: number | undefined): void {
    for (const a of this.areas) {
      if (this.isWholeRows(a) || this.mode === "rows") shiftAxis(this.ws, "row", a.r1, a.r2 - a.r1 + 1);
      else if (this.isWholeCols(a) || this.mode === "cols") shiftAxis(this.ws, "col", a.c1, a.c2 - a.c1 + 1);
      else shiftBlock(this.ws, a, shift === XL.xlshifttoright ? "right" : "down");
    }
  }

  private copyTo(dest: RangeObj | undefined): void {
    if (!dest) { this.app.clipboard = this; return; }
    const src = this.first;
    const h = src.r2 - src.r1 + 1, w = src.c2 - src.c1 + 1;
    const dstWb = dest.ws.workbook, srcWb = this.ws.workbook;
    const cells: [number, number, ReturnType<Worksheet["getCell"]>][] = [];
    for (let r = 0; r < h; r++) for (let c = 0; c < w; c++) cells.push([r, c, this.ws.getCell(src.r1 + r, src.c1 + c)]);
    for (const [r, c, cell] of cells) {
      const t = dest.ws.ensureCell(dest.r1 + r, dest.c1 + c);
      t.v = cell?.v; t.f = cell?.f;
      t.s = cell ? (dstWb === srcWb ? cell.s : dstWb.styles.intern(srcWb.styles.get(cell.s))) : 0;
    }
    for (const m of this.ws.merges) {
      if (m.r1 >= src.r1 && m.r2 <= src.r2 && m.c1 >= src.c1 && m.c2 <= src.c2) {
        dest.ws.merges.push({ r1: m.r1 - src.r1 + dest.r1, r2: m.r2 - src.r1 + dest.r1, c1: m.c1 - src.c1 + dest.c1, c2: m.c2 - src.c1 + dest.c1 });
      }
    }
    dstWb.markDirty(dest.ws);
  }

  private validationFor(): DataValidation | undefined {
    return this.ws.validations.find((v) => v.ranges.some((r) => contains(r, this.r1, this.c1)));
  }

  // ---- member dispatch ------------------------------------------------------------------

  protected member(k: string, a: Args): Got {
    switch (k) {
      case "": case "value": case "_default":
        if (a.length && k === "") return this.cellAt(toLong(a.at(0)), a.has(1) ? toLong(a.at(1)) : undefined);
        return this.getValue();
      case "value2": return this.getValue(true);
      case "text": return cellText(this.ws, this.r1, this.c1);
      case "formula": case "formulalocal": case "formula2": {
        const c = this.ws.getCell(this.r1, this.c1);
        if (c?.f) return "=" + c.f;
        const v = cellToVba(this.ws, this.r1, this.c1);
        return v === undefined ? "" : v instanceof VbDate ? toStr(new VbDate(v.serial)) : v;
      }
      case "hasformula": return !!this.ws.getCell(this.r1, this.c1)?.f;
      case "cells":
        if (!a.length) return this.sub(this.areas, "cells");
        return this.cellAt(toLong(a.val(0)), a.has(1) ? colArg(a.val(1)) : undefined);
      case "item": return this.cellAt(toLong(a.val(0)), a.has(1) ? colArg(a.val(1)) : undefined);
      case "range": {
        const r = this.app.resolveRange(this.ws, a, this.first);
        return r;
      }
      case "row": return this.r1;
      case "column": return this.c1;
      case "count": case "countlarge":
        if (this.mode === "rows") return this.areas.reduce((n, x) => n + x.r2 - x.r1 + 1, 0);
        if (this.mode === "cols") return this.areas.reduce((n, x) => n + x.c2 - x.c1 + 1, 0);
        return this.areas.reduce((n, x) => n + (x.r2 - x.r1 + 1) * (x.c2 - x.c1 + 1), 0);
      case "rows":
        if (!a.length) return this.sub(this.areas, "rows");
        { const i = toLong(a.val(0)); return this.sub([{ r1: this.r1 + i - 1, c1: this.c1, r2: this.r1 + i - 1, c2: this.first.c2 }], "rows"); }
      case "columns":
        if (!a.length) return this.sub(this.areas, "cols");
        { const v = a.val(0);
          if (typeof v === "string" && /:/.test(v)) { const rr = parseRange(v)!; return this.sub([{ r1: this.r1, c1: this.c1 + rr.c1 - 1, r2: this.first.r2, c2: this.c1 + rr.c2 - 1 }], "cols"); }
          const i = colArg(v);
          return this.sub([{ r1: this.r1, c1: this.c1 + i - 1, r2: this.first.r2, c2: this.c1 + i - 1 }], "cols"); }
      case "entirerow": return this.sub(this.areas.map((x) => ({ r1: x.r1, c1: 1, r2: x.r2, c2: MAX_COLS })), "rows");
      case "entirecolumn": return this.sub(this.areas.map((x) => ({ r1: 1, c1: x.c1, r2: MAX_ROWS, c2: x.c2 })), "cols");
      case "offset": {
        const dr = a.has(0, "rowoffset") ? toLong(a.val(0, "rowoffset")) : 0, dc = a.has(1, "columnoffset") ? toLong(a.val(1, "columnoffset")) : 0;
        return this.sub(this.areas.map((x) => ({ r1: x.r1 + dr, c1: x.c1 + dc, r2: x.r2 + dr, c2: x.c2 + dc })));
      }
      case "resize": {
        const rs = a.has(0, "rowsize") ? toLong(a.val(0, "rowsize")) : this.rowsCount;
        const cs = a.has(1, "columnsize") ? toLong(a.val(1, "columnsize")) : this.colsCount;
        if (rs < 1 || cs < 1) throw new VbaError(1004);
        return this.sub([{ r1: this.r1, c1: this.c1, r2: this.r1 + rs - 1, c2: this.c1 + cs - 1 }]);
      }
      case "end": return this.end(toLong(a.val(0, "direction")));
      case "address": case "addresslocal":
        return this.address(a.has(0, "rowabsolute") ? toBool(a.val(0, "rowabsolute")) : true, a.has(1, "columnabsolute") ? toBool(a.val(1, "columnabsolute")) : true, a.has(3, "external") ? toBool(a.val(3, "external")) : false);
      case "areas":
        if (a.length) return this.sub([this.areas[toLong(a.val(0)) - 1] ?? (() => { throw new VbaError(9); })()]);
        return new AreasObj(this);
      case "worksheet": case "parent": return this.app.wrapSheet(this.ws);
      case "font": return new FontObj(this);
      case "interior": return new InteriorObj(this);
      case "borders":
        if (a.length) return new BorderObj(this, toLong(a.val(0)));
        return new BordersObj(this);
      case "numberformat": case "numberformatlocal": return this.styleOfFirst().numFmt;
      case "horizontalalignment": return H_ALIGN_R[this.styleOfFirst().alignment.horizontal ?? "general"] ?? 1;
      case "verticalalignment": return V_ALIGN_R[this.styleOfFirst().alignment.vertical ?? "bottom"] ?? XL.xlbottom;
      case "wraptext": return !!this.styleOfFirst().alignment.wrapText;
      case "shrinktofit": return !!this.styleOfFirst().alignment.shrinkToFit;
      case "indentlevel": return this.styleOfFirst().alignment.indent ?? 0;
      case "orientation": return this.styleOfFirst().alignment.textRotation ?? 0;
      case "locked": return this.styleOfFirst().locked;
      case "formulahidden": return this.styleOfFirst().hidden;
      case "columnwidth": return this.ws.colWidth(this.c1);
      case "rowheight": return this.ws.rowHeight(this.r1);
      case "hidden":
        if (this.mode === "cols" || this.isWholeCols(this.first)) return !!this.ws.cols.get(this.c1)?.hidden;
        return !!this.ws.rows.get(this.r1)?.hidden;
      case "top": return this.top();
      case "left": return this.left();
      case "width": return this.width();
      case "height": return this.height();
      case "mergecells": return this.ws.merges.some((m) => contains(m, this.r1, this.c1));
      case "mergearea": return this.mergeArea();
      case "merge": this.merge(a.has(0, "across") ? toBool(a.val(0, "across")) : false); return undefined;
      case "unmerge": this.unmerge(); return undefined;
      case "clear": clearRange(this.ws, this.first, { contents: true, formats: true }); for (const x of this.areas.slice(1)) clearRange(this.ws, x, { contents: true, formats: true }); this.clearValidation(); return undefined;
      case "clearcontents": for (const x of this.areas) clearRange(this.ws, x, { contents: true }); return undefined;
      case "clearformats": for (const x of this.areas) clearRange(this.ws, x, { formats: true }); return undefined;
      case "clearoutline":
        for (const [, ri] of this.ws.rows) delete ri.outline;
        for (const [, ci] of this.ws.cols) delete ci.outline;
        return undefined;
      case "delete": this.deleteRange(a.has(0, "shift") ? toLong(a.val(0, "shift")) : undefined); return undefined;
      case "insert": this.insertRange(a.has(0, "shift") ? toLong(a.val(0, "shift")) : undefined); return undefined;
      case "select": case "activate": this.app.selectRange(this); return true;
      case "autofit":
        if (this.mode === "rows" || this.isWholeRows(this.first)) this.autoFitRows(); else this.autoFitColumns();
        return undefined;
      case "group": this.setOutline(1); return undefined;
      case "ungroup": this.setOutline(-1); return undefined;
      case "borderaround": {
        const ls = a.has(0, "linestyle") ? toLong(a.val(0, "linestyle")) : XL.xlcontinuous;
        const wt = a.has(1, "weight") ? toLong(a.val(1, "weight")) : XL.xlthin;
        const color = a.has(3, "color") ? colorFromVba(toLong(a.val(3, "color"))) : a.has(2, "colorindex") ? colorIndexToColor(toLong(a.val(2, "colorindex"))) : undefined;
        const style = borderStyleFrom(ls, wt);
        for (const e of [XL.xledgetop, XL.xledgebottom, XL.xledgeleft, XL.xledgeright]) new BorderObj(this, e).setEdge((ed) => (style ? { style, color: color ?? ed?.color } : undefined));
        return true;
      }
      case "characters": {
        const start = a.has(0, "start") ? toLong(a.val(0, "start")) : 1;
        const len = a.has(1, "length") ? toLong(a.val(1, "length")) : Number.MAX_SAFE_INTEGER;
        return new CellCharacters(this, start, len);
      }
      case "validation": return new ValidationObj(this);
      case "copy": this.copyTo(a.has(0, "destination") ? (a.at(0, "destination") as RangeObj) : undefined); return true;
      case "pastespecial": {
        const src = this.app.clipboard;
        if (src) src.copyTo(this);
        return true;
      }
      case "currentregion": return this.currentRegion();
      case "find": return this.find(a);
      case "name": {
        const n = this.ws.workbook.names.find((x) => { const r = this.app.nameToRange(x); return r && r.ws === this.ws && r.r1 === this.r1 && r.c1 === this.c1; });
        if (!n) throw new VbaError(1004);
        return this.app.wrapName(n);
      }
      case "style": return "Normal";
      case "calculate": this.app.recalc(); return undefined;
      case "next": return this.sub([{ r1: this.r1, c1: this.c1 + 1, r2: this.r1, c2: this.c1 + 1 }]);
      case "previous": return this.sub([{ r1: this.r1, c1: this.c1 - 1, r2: this.r1, c2: this.c1 - 1 }]);
      case "specialcells": return this.specialCells(toLong(a.val(0, "type")));
      case "show": case "activecell": return this;
      case "application": return this.app;
      case "comment": return null;
    }
    return NOPE;
  }

  private clearValidation(): void {
    for (const v of this.ws.validations) v.ranges = v.ranges.filter((r) => !this.areas.some((x) => r.r1 >= x.r1 && r.r2 <= x.r2 && r.c1 >= x.c1 && r.c2 <= x.c2));
    this.ws.validations = this.ws.validations.filter((v) => v.ranges.length);
  }

  private currentRegion(): RangeObj {
    let { r1, c1 } = this, r2 = r1, c2 = c1;
    const filled = (r: number, c: number) => r >= 1 && c >= 1 && this.ws.getCell(r, c)?.v !== undefined;
    let grew = true;
    while (grew) {
      grew = false;
      for (let c = c1 - 1; c <= c2 + 1; c++) { if (filled(r1 - 1, c)) { r1--; grew = true; break; } }
      for (let c = c1 - 1; c <= c2 + 1; c++) { if (filled(r2 + 1, c)) { r2++; grew = true; break; } }
      for (let r = r1 - 1; r <= r2 + 1; r++) { if (filled(r, c1 - 1)) { c1--; grew = true; break; } }
      for (let r = r1 - 1; r <= r2 + 1; r++) { if (filled(r, c2 + 1)) { c2++; grew = true; break; } }
    }
    return this.sub([{ r1, c1, r2, c2 }]);
  }

  private find(a: Args): Value {
    const what = toStr(a.val(0, "what"));
    const whole = a.has(3, "lookat") && toLong(a.val(3, "lookat")) === XL.xlwhole;
    const matchCase = a.has(7, "matchcase") && toBool(a.val(7, "matchcase"));
    const norm = (s: string) => (matchCase ? s : s.toLowerCase());
    const w = norm(what);
    for (const [r, c] of this.cellsIn(true)) {
      const t = norm(cellText(this.ws, r, c));
      if (whole ? t === w : t.includes(w)) return this.sub([{ r1: r, c1: c, r2: r, c2: c }]);
    }
    return null;
  }

  private specialCells(type: number): RangeObj {
    const out: RangeRef[] = [];
    if (type === XL.xlcelltypelastcell) {
      const u = this.ws.usedRange();
      return this.sub([{ r1: u?.r2 ?? 1, c1: u?.c2 ?? 1, r2: u?.r2 ?? 1, c2: u?.c2 ?? 1 }]);
    }
    for (const [r, c] of this.cellsIn(type !== XL.xlcelltypeblanks)) {
      const cell = this.ws.getCell(r, c);
      const ok = type === XL.xlcelltypeblanks ? !cell || cell.v === undefined
        : type === XL.xlcelltypeconstants ? !!cell && cell.v !== undefined && !cell.f
        : type === XL.xlcelltypeformulas ? !!cell?.f
        : type === XL.xlcelltypevisible ? !this.ws.rows.get(r)?.hidden && !this.ws.cols.get(c)?.hidden : true;
      if (ok) out.push({ r1: r, c1: c, r2: r, c2: c });
    }
    if (!out.length) throw new VbaError(1004, "No cells were found.");
    return this.sub(out);
  }

  protected assign(k: string, a: Args, v: Value): boolean {
    switch (k) {
      case "": case "value": case "value2":
        if (a.length && k === "") { this.cellAt(toLong(a.at(0)), a.has(1) ? toLong(a.at(1)) : undefined).setValue(v); return true; }
        this.setValue(v); return true;
      case "formula": case "formulalocal": case "formula2": case "formular1c1": {
        const s = toStr(deref(v));
        // Formula2 is the dynamic-array formula: its result may spill.
        for (const [r, c] of this.cellsIn()) { vbaToCell(this.ws, r, c, s); if (k === "formula2") setDynamic(this.ws, r, c); }
        return true;
      }
      case "numberformat": case "numberformatlocal": { const f = toStr(v); this.applyStyle((s) => ({ ...s, numFmt: f })); return true; }
      case "horizontalalignment": { const h = H_ALIGN[toLong(v)]; this.applyStyle((s) => ({ ...s, alignment: { ...s.alignment, horizontal: h === "general" ? undefined : h } })); return true; }
      case "verticalalignment": { const x = V_ALIGN[toLong(v)]; this.applyStyle((s) => ({ ...s, alignment: { ...s.alignment, vertical: x === "bottom" ? undefined : x } })); return true; }
      case "wraptext": { const b = toBool(v); this.applyStyle((s) => ({ ...s, alignment: { ...s.alignment, wrapText: b || undefined } })); return true; }
      case "shrinktofit": { const b = toBool(v); this.applyStyle((s) => ({ ...s, alignment: { ...s.alignment, shrinkToFit: b || undefined } })); return true; }
      case "indentlevel": { const n = toLong(v); this.applyStyle((s) => ({ ...s, alignment: { ...s.alignment, indent: n || undefined, horizontal: n && !s.alignment.horizontal ? "left" : s.alignment.horizontal } })); return true; }
      case "orientation": { let n = toLong(v); if (n === XL.xlupward) n = 90; this.applyStyle((s) => ({ ...s, alignment: { ...s.alignment, textRotation: n === -4128 ? undefined : n < 0 ? 90 - n : n || undefined } })); return true; }
      case "locked": { const b = toBool(v); this.applyStyle((s) => ({ ...s, locked: b })); return true; }
      case "formulahidden": { const b = toBool(v); this.applyStyle((s) => ({ ...s, hidden: b })); return true; }
      case "columnwidth": {
        const w = toNumber(v);
        for (const x of this.areas) for (let c = x.c1; c <= Math.min(x.c2, MAX_COLS); c++) {
          if (x.c2 - x.c1 > 1000 && c > 1000) { this.ws.defaultColWidth = w; break; }
          const ci = this.ws.cols.get(c) ?? {};
          ci.width = w; ci.customWidth = true;
          this.ws.cols.set(c, ci);
        }
        this.ws.workbook.markDirty(this.ws);
        return true;
      }
      case "rowheight": {
        const h = toNumber(v);
        for (const x of this.areas) {
          const r2 = this.isWholeCols(x) ? Math.max(x.r1, this.ws.usedRange()?.r2 ?? x.r1) : x.r2;
          if (this.isWholeCols(x)) this.ws.defaultRowHeight = h;
          for (let r = x.r1; r <= r2; r++) {
            const ri = this.ws.rows.get(r) ?? {};
            ri.height = h; ri.customHeight = true;
            this.ws.rows.set(r, ri);
          }
        }
        this.ws.workbook.markDirty(this.ws);
        return true;
      }
      case "hidden": {
        const b = toBool(v);
        for (const x of this.areas) {
          if (this.mode === "cols" || this.isWholeCols(x)) {
            for (let c = x.c1; c <= Math.min(x.c2, x.c1 + 16384); c++) { const ci = this.ws.cols.get(c) ?? {}; ci.hidden = b || undefined; this.ws.cols.set(c, ci); }
          } else {
            for (let r = x.r1; r <= x.r2; r++) { const ri = this.ws.rows.get(r) ?? {}; ri.hidden = b || undefined; this.ws.rows.set(r, ri); }
          }
        }
        this.ws.workbook.markDirty(this.ws);
        return true;
      }
      case "mergecells": if (toBool(v)) this.merge(); else this.unmerge(); return true;
      case "name": this.app.addName(toStr(v), `${quoteSheet(this.ws.name)}!${this.address()}`); return true;
      case "style": return true;
    }
    return false;
  }

  *enumerate(): Iterable<Value> {
    if (this.mode === "rows") { for (const x of this.areas) for (let r = x.r1; r <= x.r2; r++) yield this.sub([{ ...x, r1: r, r2: r }], "cells"); return; }
    if (this.mode === "cols") { for (const x of this.areas) for (let c = x.c1; c <= x.c2; c++) yield this.sub([{ ...x, c1: c, c2: c }], "cells"); return; }
    for (const [r, c] of this.cellsIn()) yield this.sub([{ r1: r, c1: c, r2: r, c2: c }]);
  }
}

function colArg(v: Value): number {
  if (typeof v === "string" && /^[A-Za-z]{1,3}$/.test(v)) return lettersToCol(v);
  return toLong(v);
}

/** Rough text width in points for AutoFit. */
export function colorIndexToColor(i: number): { rgb: string } | undefined {
  if (i === XL.xlnone || i === XL.xlautomatic || i < 1 || i > 56) return undefined;
  return { rgb: "FF" + INDEXED_COLORS[i + 7] };
}
function colorToIndex(rgb: string | undefined): number {
  if (!rgb) return XL.xlnone;
  const hex = rgb.slice(-6).toUpperCase();
  const i = INDEXED_COLORS.slice(8).indexOf(hex);
  return i >= 0 ? i + 1 : 1;
}

class AreasObj extends Obj {
  readonly typeName = "Areas";
  constructor(readonly r: RangeObj) { super(); }
  protected member(k: string, a: Args): Got {
    switch (k) {
      case "count": return this.r.areas.length;
      case "": case "item": return new RangeObj(this.r.app, this.r.ws, [this.r.areas[toLong(a.val(0)) - 1]]);
    }
    return NOPE;
  }
  *enumerate(): Iterable<Value> { for (const x of this.r.areas) yield new RangeObj(this.r.app, this.r.ws, [x]); }
}

// ---- Font ------------------------------------------------------------------------

type FontPatch = Partial<Font> & { colorRgb?: string };

function fontMember(get: () => Font, k: string): Got {
  const f = get();
  switch (k) {
    case "bold": return !!f.bold;
    case "italic": return !!f.italic;
    case "size": return f.size;
    case "name": return f.name;
    case "color": return colorToVba(f.color, 0);
    case "colorindex": return f.color?.rgb ? colorToIndex(f.color.rgb) : XL.xlautomatic;
    case "underline": return f.underline === "double" ? XL.xlunderlinestyledouble : f.underline ? XL.xlunderlinestylesingle : XL.xlunderlinestylenone;
    case "strikethrough": return !!f.strike;
    case "superscript": return f.vertAlign === "superscript";
    case "subscript": return f.vertAlign === "subscript";
    case "fontstyle": return [f.bold ? "Bold" : "", f.italic ? "Italic" : ""].filter(Boolean).join(" ") || "Regular";
  }
  return NOPE;
}

function fontPatch(k: string, v: Value): FontPatch | undefined {
  switch (k) {
    case "bold": return { bold: toBool(v) || undefined };
    case "italic": return { italic: toBool(v) || undefined };
    case "size": return { size: toNumber(v) };
    case "name": return { name: toStr(v), scheme: undefined, family: undefined };
    case "color": return { color: colorFromVba(toLong(v)) };
    case "colorindex": { const c = colorIndexToColor(toLong(v)); return { color: c }; }
    case "underline": { const u = typeof v === "boolean" ? (v ? 2 : XL.xlnone) : toLong(v); return { underline: u === XL.xlunderlinestyledouble ? "double" : u === XL.xlnone || u === 0 ? undefined : "single" }; }
    case "strikethrough": return { strike: toBool(v) || undefined };
    case "superscript": return { vertAlign: toBool(v) ? "superscript" : undefined };
    case "subscript": return { vertAlign: toBool(v) ? "subscript" : undefined };
    case "fontstyle": { const s = toStr(v).toLowerCase(); return { bold: s.includes("bold") || undefined, italic: s.includes("italic") || undefined }; }
    case "themecolor": case "tintandshade": case "themefont": return {};
  }
  return undefined;
}

export class FontObj extends Obj {
  readonly typeName = "Font";
  constructor(readonly r: RangeObj) { super(); }
  protected member(k: string): Got { return fontMember(() => this.r.styleOfFirst().font, k); }
  protected assign(k: string, _a: Args, v: Value): boolean {
    const p = fontPatch(k, v);
    if (!p) return false;
    this.r.applyStyle((s) => ({ ...s, font: { ...s.font, ...p } }));
    return true;
  }
}

/** Range.Characters(start, length): partial rich-text formatting of one cell. */
export interface RichRun { start: number; length: number; font: FontPatch }

class CellCharacters extends Obj {
  readonly typeName = "Characters";
  constructor(readonly r: RangeObj, readonly start: number, readonly length: number) { super(); }
  protected member(k: string): Got {
    switch (k) {
      case "font": return new CharFont(this);
      case "text": case "caption": { const t = toStr(cellToVba(this.r.ws, this.r.r1, this.r.c1) ?? ""); return t.substr(this.start - 1, this.length); }
      case "count": return Math.min(this.length, toStr(cellToVba(this.r.ws, this.r.r1, this.r.c1) ?? "").length - this.start + 1);
    }
    return NOPE;
  }
  protected assign(k: string, _a: Args, v: Value): boolean {
    if (k !== "text" && k !== "caption") return false;
    const cur = toStr(cellToVba(this.r.ws, this.r.r1, this.r.c1) ?? "");
    vbaToCell(this.r.ws, this.r.r1, this.r.c1, cur.slice(0, this.start - 1) + toStr(v) + cur.slice(this.start - 1 + Math.min(this.length, cur.length)));
    return true;
  }
}

class CharFont extends Obj {
  readonly typeName = "Font";
  constructor(readonly ch: CellCharacters) { super(); }
  protected member(k: string): Got { return fontMember(() => this.ch.r.styleOfFirst().font, k); }
  protected assign(k: string, _a: Args, v: Value): boolean {
    const p = fontPatch(k, v);
    if (!p) return false;
    for (const a of this.ch.r.areas) for (let r = a.r1; r <= a.r2; r++) for (let c = a.c1; c <= a.c2; c++) {
      const cell = this.ch.r.ws.ensureCell(r, c);
      const runs = (cell.rich as RichRun[] | undefined) ?? [];
      const same = runs.find((x) => x.start === this.ch.start && x.length === this.ch.length);
      if (same) Object.assign(same.font, p);
      else runs.push({ start: this.ch.start, length: this.ch.length, font: { ...p } });
      cell.rich = runs;
    }
    this.ch.r.ws.workbook.markDirty(this.ch.r.ws);
    return true;
  }
}

// ---- Interior ------------------------------------------------------------------------

class InteriorObj extends Obj {
  readonly typeName = "Interior";
  constructor(readonly r: RangeObj) { super(); }
  protected member(k: string): Got {
    const f = this.r.styleOfFirst().fill;
    switch (k) {
      case "color": return f.pattern === "none" ? 16777215 : colorToVba(f.fg, 16777215);
      case "colorindex": return f.pattern === "none" ? XL.xlnone : colorToIndex(f.fg?.rgb);
      case "pattern": return f.pattern === "none" ? XL.xlnone : f.pattern === "solid" ? XL.xlsolid : XL.xlsolid;
      case "patterncolor": return colorToVba(f.bg, 0);
      case "themecolor": case "tintandshade": case "patterncolorindex": return 0;
    }
    return NOPE;
  }
  protected assign(k: string, _a: Args, v: Value): boolean {
    switch (k) {
      case "color": { const c = colorFromVba(toLong(v)); this.r.applyStyle((s) => ({ ...s, fill: { pattern: "solid", fg: c } })); return true; }
      case "colorindex": {
        const n = toLong(v);
        const c = colorIndexToColor(n);
        this.r.applyStyle((s) => ({ ...s, fill: c ? { pattern: "solid", fg: c } : { pattern: "none" } }));
        return true;
      }
      case "pattern": {
        const n = toLong(v);
        this.r.applyStyle((s) => ({ ...s, fill: n === XL.xlnone ? { pattern: "none" } : { ...s.fill, pattern: n === XL.xlgray25 ? "gray125" : n === XL.xlgray50 ? "mediumGray" : n === XL.xlgray75 ? "darkGray" : "solid" } }));
        return true;
      }
      case "patterncolor": { const c = colorFromVba(toLong(v)); this.r.applyStyle((s) => ({ ...s, fill: { ...s.fill, bg: c } })); return true; }
      case "themecolor": case "tintandshade": case "patterncolorindex": return true;
    }
    return false;
  }
}

// ---- Borders -------------------------------------------------------------------------

type Edge = "left" | "right" | "top" | "bottom" | "diagonal";

class BordersObj extends Obj {
  readonly typeName = "Borders";
  constructor(readonly r: RangeObj) { super(); }
  protected member(k: string, a: Args): Got {
    switch (k) {
      case "": case "item": return new BorderObj(this.r, toLong(a.val(0)));
      case "count": return 6;
      case "linestyle": return new BorderObj(this.r, XL.xledgetop).get("linestyle", []);
      case "weight": return new BorderObj(this.r, XL.xledgetop).get("weight", []);
      case "color": return new BorderObj(this.r, XL.xledgetop).get("color", []);
    }
    return NOPE;
  }
  protected assign(k: string, a: Args, v: Value): boolean {
    if (!["linestyle", "weight", "color", "colorindex", "themecolor", "tintandshade", "value"].includes(k)) return false;
    // Borders.X applies to all edges of every cell (outline + inside)
    for (const e of [XL.xledgeleft, XL.xledgetop, XL.xledgebottom, XL.xledgeright, XL.xlinsidevertical, XL.xlinsidehorizontal]) new BorderObj(this.r, e).set(k === "value" ? "linestyle" : k, a.list, v);
    return true;
  }
}

export class BorderObj extends Obj {
  readonly typeName = "Border";
  constructor(readonly r: RangeObj, readonly index: number) { super(); }

  /** Which edge of which cells this border index touches. */
  private targets(): (rr: number, cc: number, a: RangeRef) => Edge | undefined {
    switch (this.index) {
      case XL.xledgeleft: return (_r, c, a) => (c === a.c1 ? "left" : undefined);
      case XL.xledgeright: return (_r, c, a) => (c === a.c2 ? "right" : undefined);
      case XL.xledgetop: return (r, _c, a) => (r === a.r1 ? "top" : undefined);
      case XL.xledgebottom: return (r, _c, a) => (r === a.r2 ? "bottom" : undefined);
      case XL.xlinsidevertical: return (_r, c, a) => (c < a.c2 ? "right" : undefined);
      case XL.xlinsidehorizontal: return (r, _c, a) => (r < a.r2 ? "bottom" : undefined);
      case XL.xldiagonaldown: case XL.xldiagonalup: return () => "diagonal";
    }
    throw new VbaError(1004, "Unable to get the Item property of the Borders class");
  }

  private firstEdge(): BorderEdge | undefined {
    const s = this.r.styleOfFirst().border;
    switch (this.index) {
      case XL.xledgeleft: return s.left;
      case XL.xledgeright: case XL.xlinsidevertical: return s.right;
      case XL.xledgetop: return s.top;
      case XL.xledgebottom: case XL.xlinsidehorizontal: return s.bottom;
      default: return s.diagonal;
    }
  }

  setEdge(change: (e: BorderEdge | undefined) => BorderEdge | undefined): void {
    const which = this.targets();
    this.r.applyStylePositional((s, rr, cc, a) => {
      const edge = which(rr, cc, a);
      if (!edge) return undefined;
      const nb = { ...s.border };
      const ne = change(nb[edge]);
      if (ne) nb[edge] = ne; else delete nb[edge];
      if (edge === "diagonal") {
        if (this.index === XL.xldiagonalup) nb.diagonalUp = !!ne || undefined;
        else nb.diagonalDown = !!ne || undefined;
      }
      return { ...s, border: nb };
    });
  }

  protected member(k: string): Got {
    const e = this.firstEdge();
    switch (k) {
      case "linestyle": case "value": return lineStyleOf(e);
      case "weight": return weightOf(e);
      case "color": return colorToVba(e?.color, 0);
      case "colorindex": return e?.color ? colorToIndex(e.color.rgb) : XL.xlautomatic;
      case "themecolor": case "tintandshade": return 0;
    }
    return NOPE;
  }

  protected assign(k: string, _a: Args, v: Value): boolean {
    switch (k) {
      case "linestyle": case "value": {
        const ls = toLong(v);
        this.setEdge((e) => { const st = borderStyleFrom(ls, weightOf(e)); return st ? { style: st, color: e?.color } : undefined; });
        return true;
      }
      case "weight": {
        const w = toLong(v);
        this.setEdge((e) => ({ style: borderStyleFrom(e ? lineStyleOf(e) : XL.xlcontinuous, w) ?? "thin", color: e?.color }));
        return true;
      }
      case "color": {
        const c = colorFromVba(toLong(v));
        this.setEdge((e) => ({ style: e?.style ?? "thin", color: c }));
        return true;
      }
      case "colorindex": {
        const c = colorIndexToColor(toLong(v));
        this.setEdge((e) => ({ style: e?.style ?? "thin", color: c }));
        return true;
      }
      case "themecolor": case "tintandshade": return true;
    }
    return false;
  }
}

// ---- Validation ----------------------------------------------------------------------

const VAL_TYPES: Record<number, DataValidation["type"]> = { 0: "any", 1: "whole", 2: "decimal", 3: "list", 4: "date", 5: "time", 6: "textLength", 7: "custom" };
const VAL_OPS: Record<number, string> = { 1: "between", 2: "notBetween", 3: "equal", 4: "notEqual", 5: "greaterThan", 6: "lessThan", 7: "greaterThanOrEqual", 8: "lessThanOrEqual" };
const VAL_ALERT: Record<number, DataValidation["errorStyle"]> = { 1: "stop", 2: "warning", 3: "information" };

function formulaArg(v: Value): string {
  const s = toStr(deref(v));
  return s.startsWith("=") ? s.slice(1) : /^-?[\d.]+$/.test(s) ? s : `"${s.replace(/"/g, '""')}"`;
}

class ValidationObj extends Obj {
  readonly typeName = "Validation";
  constructor(readonly r: RangeObj) { super(); }
  private cur(): DataValidation | undefined {
    return this.r.ws.validations.find((v) => v.ranges.some((x) => contains(x, this.r.r1, this.r.c1)));
  }
  private remove(): void {
    const ws = this.r.ws;
    for (const v of ws.validations) v.ranges = v.ranges.filter((x) => !this.r.areas.some((a) => intersects(a, x)));
    ws.validations = ws.validations.filter((v) => v.ranges.length);
  }
  protected member(k: string, a: Args): Got {
    const v = this.cur();
    switch (k) {
      case "add": {
        if (v && v.ranges.some((x) => this.r.areas.some((y) => intersects(x, y)))) throw new VbaError(1004, "Application-defined or object-defined error");
        const type = VAL_TYPES[toLong(a.val(0, "type"))] ?? "any";
        const dv: DataValidation = {
          ranges: this.r.areas.map((x) => ({ ...x })), type,
          errorStyle: a.has(1, "alertstyle") ? VAL_ALERT[toLong(a.val(1, "alertstyle"))] : "stop",
          operator: a.has(2, "operator") ? VAL_OPS[toLong(a.val(2, "operator"))] : type === "list" || type === "custom" || type === "any" ? undefined : "between",
          allowBlank: true, showInputMessage: true, showErrorMessage: true,
        };
        if (a.has(3, "formula1")) dv.formula1 = type === "list" ? listFormula(a.val(3, "formula1")) : formulaArg(a.val(3, "formula1"));
        if (a.has(4, "formula2")) dv.formula2 = formulaArg(a.val(4, "formula2"));
        this.r.ws.validations.push(dv);
        this.r.ws.workbook.markDirty(this.r.ws);
        return undefined;
      }
      case "delete": this.remove(); return undefined;
      case "modify": this.remove(); return this.member("add", a);
      case "type": return v ? Number(Object.entries(VAL_TYPES).find(([, t]) => t === v.type)?.[0] ?? 0) : (() => { throw new VbaError(1004); })();
      case "formula1": return v?.formula1 ? (v.type === "list" && v.formula1.startsWith('"') ? v.formula1.slice(1, -1) : "=" + v.formula1) : "";
      case "formula2": return v?.formula2 ? "=" + v.formula2 : "";
      case "ignoreblank": return !!v?.allowBlank;
      case "incelldropdown": return !v?.showDropDown;
      case "inputtitle": return v?.promptTitle ?? "";
      case "inputmessage": return v?.prompt ?? "";
      case "errortitle": return v?.errorTitle ?? "";
      case "errormessage": return v?.error ?? "";
      case "showinput": return !!v?.showInputMessage;
      case "showerror": return !!v?.showErrorMessage;
      case "value": return true;
    }
    return NOPE;
  }
  protected assign(k: string, _a: Args, val: Value): boolean {
    const v = this.cur();
    if (!v) { if (["ignoreblank", "incelldropdown", "inputtitle", "inputmessage", "errortitle", "errormessage", "showinput", "showerror"].includes(k)) return true; return false; }
    switch (k) {
      case "ignoreblank": v.allowBlank = toBool(val); break;
      case "incelldropdown": v.showDropDown = !toBool(val) || undefined; break;
      case "inputtitle": v.promptTitle = toStr(val); break;
      case "inputmessage": v.prompt = toStr(val); break;
      case "errortitle": v.errorTitle = toStr(val); break;
      case "errormessage": v.error = toStr(val); break;
      case "showinput": v.showInputMessage = toBool(val); break;
      case "showerror": v.showErrorMessage = toBool(val); break;
      default: return false;
    }
    this.r.ws.workbook.markDirty(this.r.ws);
    return true;
  }
}

function listFormula(v: Value): string {
  const s = toStr(deref(v));
  if (s.startsWith("=")) return s.slice(1);
  return `"${s.replace(/"/g, '""')}"`;
}

export { splitSheetRef };

export { estimateTextWidth };
