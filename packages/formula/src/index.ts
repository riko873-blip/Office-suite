/**
 * Excel formulas for Sheets.
 *
 * The calculation itself is BetterOffice's xlsx-calc engine (Apache-2.0,
 * https://github.com/openooxml/betteroffice) compiled to WebAssembly in
 * ../engine. This module keeps a mirror of the workbook's values and formulas
 * inside the engine, recalculates, and writes results back into our cells.
 *
 * Call `initFormulas()` once (async, loads the .wasm) before opening
 * workbooks; after that every Workbook that contains a formula calculates.
 */
import { CellError, Workbook, formatRange, toEngineFormula, keyCol, keyRow, parseRange, type CalcHooks, type RangeRef, type CellValue, type ErrorCode, type Worksheet } from "@office/sheets";
import init, { Calc, initSync } from "../pkg/calc.js";

let ready = false;

/** Load the engine in the browser/app (fetches calc_bg.wasm next to the module). */
export async function initFormulas(wasm?: BufferSource | URL | string): Promise<void> {
  if (ready) return;
  await init(wasm === undefined ? undefined : { module_or_path: wasm as never });
  ready = true;
  Workbook.calcFactory = (wb) => new FormulaEngine(wb);
}

/** Load the engine synchronously from the .wasm bytes (Node, tests). */
export function initFormulasSync(bytes: BufferSource): void {
  if (ready) return;
  initSync({ module: bytes });
  ready = true;
  Workbook.calcFactory = (wb) => new FormulaEngine(wb);
}

export function formulasReady(): boolean {
  return ready;
}

type Json = null | number | boolean | { s: string } | { e: string };

function fromJson(v: Json): CellValue {
  if (v === null) return undefined;
  if (typeof v === "number" || typeof v === "boolean") return v;
  if ("s" in v) return v.s;
  return new CellError(v.e as ErrorCode);
}

/** Excel serial for the current local date-time. */
function nowSerial(): number {
  const d = new Date();
  const utc = Date.UTC(d.getFullYear(), d.getMonth(), d.getDate(), d.getHours(), d.getMinutes(), d.getSeconds(), d.getMilliseconds());
  return utc / 86400000 + 25569;
}

const MAX_PENDING = 20_000;

export class FormulaEngine implements CalcHooks {
  private calc = new Calc();
  /** The mirror inside the engine doesn't match the workbook: rebuild it. */
  private needsSync = true;
  /** Results may be out of date. */
  private stale = false;
  /** Cells edited since the last recalc (sheet object -> cell keys). */
  private pending = new Map<Worksheet, Set<number>>();
  private pendingCount = 0;
  /** Cells that hold a spilled array result (not values the user typed), per sheet. */
  private spilled = new Map<Worksheet, Set<number>>();
  /** Spill anchors and the area their last result filled, per sheet. */
  private anchors = new Map<Worksheet, Map<number, RangeRef>>();
  /** Sheet order the mirror was built with. */
  private order: Worksheet[] = [];
  private busy = false;
  /** Number of circular references found by the last recalc. */
  cycles = 0;

  constructor(readonly wb: Workbook) {}

  markFull(): void {
    this.needsSync = true;
    this.stale = true;
    this.pending.clear();
    this.pendingCount = 0;
  }

  noteCell(ws: Worksheet, row: number, col: number): void {
    if (this.busy) return;
    this.stale = true;
    if (this.needsSync) return;
    const key = row * 16384 + col - 1;
    // A value typed over a spilled result belongs to the user now.
    this.spilled.get(ws)?.delete(key);
    let set = this.pending.get(ws);
    if (!set) this.pending.set(ws, (set = new Set()));
    if (!set.has(key)) {
      set.add(key);
      if (++this.pendingCount > MAX_PENDING) this.markFull();
    }
  }

  ensureFresh(): void {
    if (!this.stale || this.busy) return;
    this.busy = true;
    try {
      let full = false;
      if (this.needsSync || this.order.length !== this.wb.sheets.length || this.order.some((s, i) => this.wb.sheets[i] !== s)) {
        this.sync();
        full = true;
      } else {
        for (const [ws, keys] of this.pending) {
          const si = this.order.indexOf(ws);
          if (si < 0) { this.sync(); full = true; break; }
          for (const k of keys) {
            // An edited spill anchor: its old result goes away until recalculated.
            const old = this.anchors.get(ws)?.get(k);
            if (old) this.clearSpill(si, ws, old);
            this.push(si, ws, keyRow(k), keyCol(k));
          }
        }
      }
      this.pending.clear();
      this.pendingCount = 0;
      this.apply(this.calc.recalc(full, nowSerial()));
      this.stale = false;
    } finally {
      this.busy = false;
    }
  }

  /** Force a full recalculation (Calculate / CalculateFull). */
  recalcAll(): void {
    this.markFull();
    this.ensureFresh();
  }

  evaluate(ws: Worksheet, formula: string): CellValue | CellValue[][] {
    this.ensureFresh();
    if (this.needsSync) { this.busy = true; try { this.sync(); this.apply(this.calc.recalc(true, nowSerial())); } finally { this.busy = false; } }
    const si = Math.max(0, this.order.indexOf(ws));
    return fromJson(JSON.parse(this.calc.evaluate(si, formula)) as Json);
  }

  /** True when the text (without "=") parses as a formula. */
  parses(formula: string): boolean {
    return this.calc.parses(formula);
  }

  // ---- mirror ---------------------------------------------------------------------

  private sync(): void {
    const wb = this.wb;
    this.order = [...wb.sheets];
    this.calc.reset(wb.sheets.map((s) => s.name).join("\t"), wb.date1904);
    for (const n of wb.names) {
      if (n.name.startsWith("_xlnm.")) continue;
      this.calc.add_name(n.name, n.ref, n.localSheet ?? -1);
    }
    wb.sheets.forEach((ws, si) => {
      const spill = this.spilled.get(ws);
      for (const [k, c] of ws.cells) {
        if (spill?.has(k) && !c.f) { c.v = undefined; continue; } // regenerated by its anchor's formula
        if (c.v === undefined && !c.f) continue;
        this.push(si, ws, keyRow(k), keyCol(k));
      }
    });
    this.needsSync = false;
  }

  private clearSpill(si: number, ws: Worksheet, a: RangeRef): void {
    const spill = this.spilled.get(ws);
    for (let row = a.r1; row <= a.r2; row++) for (let col = a.c1; col <= a.c2; col++) {
      if (row === a.r1 && col === a.c1) continue;
      const k = row * 16384 + col - 1;
      if (!spill?.has(k)) continue;
      spill.delete(k);
      const c = ws.cells.get(k);
      if (c && !c.f) c.v = undefined;
      this.calc.clear(si, row, col);
    }
  }

  private push(si: number, ws: Worksheet, row: number, col: number): void {
    const c = ws.getCell(row, col);
    const calc = this.calc;
    if (!c) return calc.clear(si, row, col);
    if (c.f) {
      if (c.fa !== undefined) {
        const end = parseRange(c.fa);
        return calc.set_array_formula(si, row, col, toEngineFormula(c.f), end ? Math.max(end.r2, row) : row, end ? Math.max(end.c2, col) : col);
      }
      return calc.set_formula(si, row, col, toEngineFormula(c.f));
    }
    const v = c.v;
    if (v === undefined) calc.clear(si, row, col);
    else if (typeof v === "number") calc.set_number(si, row, col, v);
    else if (typeof v === "string") calc.set_text(si, row, col, v);
    else if (typeof v === "boolean") calc.set_bool(si, row, col, v);
    else if (v instanceof CellError) calc.set_error(si, row, col, v.code);
  }

  private apply(json: string): void {
    const r = JSON.parse(json) as { changed: [number, number, number, Json][]; spills: [number, number, number, number, number][]; cycles: number };
    this.cycles = r.cycles;
    // Spill areas: every cell but the anchor holds a generated value.
    this.spilled.clear();
    this.anchors.clear();
    for (const [si, r1, c1, r2, c2] of r.spills) {
      const ws = this.order[si];
      if (!ws) continue;
      let set = this.spilled.get(ws);
      if (!set) this.spilled.set(ws, (set = new Set()));
      let am = this.anchors.get(ws);
      if (!am) this.anchors.set(ws, (am = new Map()));
      am.set(r1 * 16384 + c1 - 1, { r1, c1, r2, c2 });
      for (let row = r1; row <= r2; row++) for (let col = c1; col <= c2; col++) if (row !== r1 || col !== c1) set.add(row * 16384 + col - 1);
      // Remember the result's extent on the anchor, so saving writes it.
      const anchor = ws.getCell(r1, c1);
      if (anchor?.f) anchor.fa = formatRange({ r1, c1, r2, c2 });
    }
    for (const [si, row, col, jv] of r.changed) {
      const ws = this.order[si];
      if (!ws) continue;
      const v = fromJson(jv);
      const key = row * 16384 + col - 1;
      const cell = ws.cells.get(key);
      if (cell) cell.v = v;
      else if (v !== undefined) ws.cells.set(key, { v, s: ws.styleAt(row, col) });
    }
  }

  /** Cells currently filled by a spilled array (for the UI: grey them in the editor). */
  isSpilled(ws: Worksheet, row: number, col: number): boolean {
    return this.spilled.get(ws)?.has(row * 16384 + col - 1) ?? false;
  }
}

export const ENGINE_NOTICE = "Formula engine: BetterOffice xlsx-calc 0.7.1, Copyright BetterOffice contributors, Apache License 2.0.";
