import type { OpcPackage } from "@office/ooxml";
import { cellKey, keyCol, keyRow, type RangeRef } from "./address";
import { StyleTable, estimateTextWidth } from "./styles";

/** Excel error values. */
export type ErrorCode = "#NULL!" | "#DIV/0!" | "#VALUE!" | "#REF!" | "#NAME?" | "#NUM!" | "#N/A" | "#GETTING_DATA" | "#SPILL!" | "#CALC!";

export class CellError {
  constructor(readonly code: ErrorCode) {}
  toString(): string { return this.code; }
}

export type CellValue = number | string | boolean | CellError | undefined;

export interface Cell {
  v: CellValue;
  /** Formula text without the leading "=" (A1 style). */
  f?: string;
  /**
   * Array formula: the range its result fills (A1 style, e.g. "B2:B9"). Set
   * for dynamic-array formulas typed in the app and t="array" formulas read
   * from a file. Undefined for ordinary formulas.
   */
  fa?: string;
  /** Style index into the workbook's StyleTable. */
  s: number;
  /** Value was stored as a date (number shown with a date format). Only informational. */
  rich?: unknown;
}

export interface ColInfo { width?: number; hidden?: boolean; style?: number; customWidth?: boolean; outline?: number }
export interface RowInfo { height?: number; hidden?: boolean; style?: number; customHeight?: boolean; outline?: number }

export interface DataValidation {
  ranges: RangeRef[];
  type: "list" | "whole" | "decimal" | "date" | "time" | "textLength" | "custom" | "any";
  operator?: string;
  formula1?: string;
  formula2?: string;
  allowBlank?: boolean;
  showDropDown?: boolean; // note: true means HIDE the in-cell dropdown (OOXML quirk)
  showErrorMessage?: boolean;
  showInputMessage?: boolean;
  errorStyle?: "stop" | "warning" | "information";
  errorTitle?: string;
  error?: string;
  promptTitle?: string;
  prompt?: string;
}

export interface Shape {
  id: number;
  name: string;
  /** "rect", "roundRect", ... (DrawingML preset geometry) or "button" for form buttons */
  kind: string;
  /** Position in points from the sheet's top-left corner. */
  left: number;
  top: number;
  width: number;
  height: number;
  text?: string;
  fill?: string; // RRGGBB or undefined for none
  line?: string; // RRGGBB or undefined for none
  lineWeight?: number;
  fontColor?: string;
  fontSize?: number;
  fontBold?: boolean;
  fontName?: string;
  hAlign?: "left" | "center" | "right";
  vAlign?: "top" | "middle" | "bottom";
  macro?: string;
  visible?: boolean;
  /** Placement: 1 move+size, 2 move, 3 free floating */
  placement?: number;
}

export interface Note {
  text: string;
  author?: string;
}

export interface PageSetup {
  orientation?: "portrait" | "landscape";
  paperSize?: number;
  fitToWidth?: number;
  fitToHeight?: number;
  /** Zoom percent, or undefined when FitTo is used */
  scale?: number;
  fitToPage?: boolean;
  margins?: { left: number; right: number; top: number; bottom: number; header: number; footer: number };
  centerHorizontally?: boolean;
  centerVertically?: boolean;
  printTitleRows?: string;
  printTitleCols?: string;
  printGridlines?: boolean;
  header?: string;
  footer?: string;
}

export interface SheetView {
  showGridLines: boolean;
  zoom: number;
  /** Frozen rows above / columns left of the split (0 = none). */
  frozenRows: number;
  frozenCols: number;
  topLeftCell?: string;
  activeCell?: string;
  selection?: string;
  rightToLeft?: boolean;
  showHeaders?: boolean;
}

export type SheetState = "visible" | "hidden" | "veryHidden";

export class Worksheet {
  name: string;
  codeName?: string;
  state: SheetState = "visible";
  tabColor?: string;
  cells = new Map<number, Cell>();
  cols = new Map<number, ColInfo>();
  rows = new Map<number, RowInfo>();
  defaultColWidth = 8.43;
  defaultRowHeight = 15;
  merges: RangeRef[] = [];
  validations: DataValidation[] = [];
  shapes: Shape[] = [];
  view: SheetView = { showGridLines: true, zoom: 100, frozenRows: 0, frozenCols: 0 };
  pageSetup: PageSetup = {};
  autoFilter?: RangeRef;
  /** Cell notes (Excel "Notes", formerly comments), keyed by cellKey. */
  notes = new Map<number, Note>();
  /** Raw XML of worksheet elements we don't model yet, re-emitted on save (keyed by element name). */
  preserved = new Map<string, string>();
  /** Relationship parts referenced by preserved XML (hyperlinks, drawings...). */
  preservedRels: { id: string; type: string; target: string; external: boolean }[] = [];
  private nextShapeId = 1;

  constructor(readonly workbook: Workbook, name: string) {
    this.name = name;
  }

  getCell(row: number, col: number): Cell | undefined {
    return this.cells.get(cellKey(row, col));
  }

  /** Style of a cell, falling back to its row's, then its column's style. */
  styleAt(row: number, col: number): number {
    const c = this.cells.get(cellKey(row, col));
    if (c) return c.s;
    const r = this.rows.get(row);
    if (r?.style !== undefined) return r.style;
    const ci = this.cols.get(col);
    return ci?.style ?? 0;
  }

  ensureCell(row: number, col: number): Cell {
    const k = cellKey(row, col);
    let c = this.cells.get(k);
    if (!c) {
      c = { v: undefined, s: this.styleAt(row, col) };
      this.cells.set(k, c);
    }
    return c;
  }

  setValue(row: number, col: number, v: CellValue, formula?: string): void {
    const c = this.ensureCell(row, col);
    c.v = v;
    c.f = formula;
    this.workbook.noteCell(this, row, col);
    this.workbook.markDirty(this);
  }

  /** Remove cells that carry neither a value, a formula, nor a non-default style. */
  compact(): void {
    for (const [k, c] of this.cells) {
      if (c.v === undefined && !c.f && c.s === this.inheritedStyle(keyRow(k), keyCol(k))) this.cells.delete(k);
    }
  }

  private inheritedStyle(row: number, col: number): number {
    return this.rows.get(row)?.style ?? this.cols.get(col)?.style ?? 0;
  }

  colWidth(col: number): number {
    const c = this.cols.get(col);
    if (c?.hidden) return 0;
    return c?.width ?? this.defaultColWidth;
  }

  rowHeight(row: number): number {
    const r = this.rows.get(row);
    if (r?.hidden) return 0;
    if (r?.customHeight && r.height !== undefined) return r.height;
    // Like Excel, rows without a custom height grow to fit their tallest content.
    return this.autoRowHeight(row) ?? r?.height ?? this.defaultRowHeight;
  }

  private layoutCache = { size: -1, merges: -1, maxCol: 0, merged: new Set<number>() };

  /** Height (points) that fits the row's content, or undefined for a row with no cells. */
  autoRowHeight(row: number): number | undefined {
    const lc = this.layoutCache;
    if (lc.size !== this.cells.size || lc.merges !== this.merges.length) {
      lc.size = this.cells.size;
      lc.merges = this.merges.length;
      lc.maxCol = 0;
      for (const k of this.cells.keys()) { const c = keyCol(k); if (c > lc.maxCol) lc.maxCol = c; }
      lc.merged = new Set();
      for (const m of this.merges) {
        if ((m.r2 - m.r1 + 1) * (m.c2 - m.c1 + 1) > 100_000) continue;
        for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) lc.merged.add(cellKey(r, c));
      }
    }
    let h = -1;
    for (let c = 1; c <= lc.maxCol; c++) {
      const k = cellKey(row, c);
      const cell = this.cells.get(k);
      if (!cell) continue;
      const st = this.workbook.styles.get(cell.s);
      const size = st.font.size || 11;
      let lines = 1;
      if (st.alignment.wrapText && typeof cell.v === "string" && cell.v && !lc.merged.has(k)) {
        const widthPt = Math.max(1, widthToPoints(this.colWidth(c)) - 5);
        lines = cell.v.split("\n").reduce((n, para) => n + Math.max(1, Math.ceil(estimateTextWidth(para, st.font) / widthPt)), 0);
      }
      h = Math.max(h, lines * size * 1.32 + 0.5);
    }
    if (h < 0) return undefined;
    return Math.min(409, Math.round(h / 0.75) * 0.75);
  }

  /** Bounding box of used cells (Excel's UsedRange), or undefined if empty. */
  usedRange(): RangeRef | undefined {
    let r1 = Infinity, c1 = Infinity, r2 = 0, c2 = 0;
    for (const [k, c] of this.cells) {
      if (c.v === undefined && !c.f && c.s === 0) continue;
      const r = keyRow(k), col = keyCol(k);
      if (r < r1) r1 = r; if (r > r2) r2 = r;
      if (col < c1) c1 = col; if (col > c2) c2 = col;
    }
    if (r2 === 0) return undefined;
    return { r1, c1, r2, c2 };
  }

  newShapeId(): number {
    const used = new Set(this.shapes.map((s) => s.id));
    while (used.has(this.nextShapeId)) this.nextShapeId++;
    return this.nextShapeId++;
  }

  /** Convert a column/row position to points from the top-left of the sheet. */
  colLeft(col: number): number {
    let x = 0;
    for (let c = 1; c < col; c++) x += widthToPoints(this.colWidth(c));
    return x;
  }
  rowTop(row: number): number {
    let y = 0;
    for (let r = 1; r < row; r++) y += this.rowHeight(r);
    return y;
  }
}

/** Column width in characters -> points (Calibri 11 default: 7px max digit width at 96 dpi). */
export function widthToPoints(w: number): number {
  if (w <= 0) return 0;
  const px = Math.trunc(((256 * w + Math.trunc(128 / 7)) / 256) * 7);
  return (px * 72) / 96;
}
export function pointsToWidth(pt: number): number {
  const px = (pt * 96) / 72;
  return Math.max(0, Math.trunc(((px - 5) / 7) * 100 + 0.5) / 100);
}

export interface DefinedName {
  name: string;
  /** Formula text without "=", e.g. "'Schedule Set Up'!$C$4" */
  ref: string;
  /** Sheet index for sheet-scoped names. */
  localSheet?: number;
  hidden?: boolean;
  comment?: string;
}

export class Workbook {
  sheets: Worksheet[] = [];
  names: DefinedName[] = [];
  styles = new StyleTable();
  /** Index of the active sheet. */
  activeSheet = 0;
  codeName = "ThisWorkbook";
  date1904 = false;
  /** Raw vbaProject.bin, kept byte-for-byte. */
  vbaProject?: Uint8Array;
  /** The package this workbook was loaded from: untouched parts are written back verbatim. */
  source?: OpcPackage;
  /** File name (no path) for ThisWorkbook.Name. */
  fileName = "Book1.xlsx";
  filePath = "";
  /** Raw XML fragments from styles.xml we keep (dxfs for conditional formatting, custom palette). */
  rawDxfs?: string;
  indexedColors?: string[];
  themeColors?: string[];
  private dirty = new Set<Worksheet>();
  onChange?: (sheet: Worksheet) => void;
  /** Hook for the formula engine: a formula was entered into a cell. */
  onFormula?: (ws: Worksheet, row: number, col: number) => void;
  /** The formula engine, attached once the workbook has a formula (see Workbook.calcFactory). */
  calc?: CalcHooks;
  /** Set by the app to enable formula calculation for every workbook it opens or creates. */
  static calcFactory?: (wb: Workbook) => CalcHooks;
  private noted = false;

  addSheet(name: string, index = this.sheets.length): Worksheet {
    if (this.sheet(name)) throw new Error(`A sheet named '${name}' already exists`);
    const ws = new Worksheet(this, name);
    this.sheets.splice(index, 0, ws);
    if (index <= this.activeSheet && this.sheets.length > 1) this.activeSheet++;
    return ws;
  }

  removeSheet(ws: Worksheet): void {
    const i = this.sheets.indexOf(ws);
    if (i < 0) return;
    this.sheets.splice(i, 1);
    this.names = this.names.filter((n) => n.localSheet !== i).map((n) => (n.localSheet !== undefined && n.localSheet > i ? { ...n, localSheet: n.localSheet - 1 } : n));
    if (this.activeSheet >= this.sheets.length) this.activeSheet = Math.max(0, this.sheets.length - 1);
  }

  sheet(name: string): Worksheet | undefined {
    const k = name.toLowerCase();
    return this.sheets.find((s) => s.name.toLowerCase() === k);
  }

  sheetByCodeName(code: string): Worksheet | undefined {
    const k = code.toLowerCase();
    return this.sheets.find((s) => (s.codeName ?? "").toLowerCase() === k);
  }

  findName(name: string, sheetIndex?: number): DefinedName | undefined {
    const k = name.toLowerCase();
    return (
      (sheetIndex !== undefined ? this.names.find((n) => n.name.toLowerCase() === k && n.localSheet === sheetIndex) : undefined) ??
      this.names.find((n) => n.name.toLowerCase() === k && n.localSheet === undefined)
    );
  }

  markDirty(ws: Worksheet): void {
    this.dirty.add(ws);
    // A change we were told about cell by cell can be recalculated incrementally;
    // anything else (formatting, structure, sheets) needs a full resync.
    if (this.calc) {
      if (this.noted) this.noted = false;
      else this.calc.markFull();
    }
    this.onChange?.(ws);
  }

  /** A cell's value or formula is about to be reported through markDirty. */
  noteCell(ws: Worksheet, row: number, col: number): void {
    if (!this.calc) return;
    this.calc.noteCell(ws, row, col);
    this.noted = true;
  }

  /** A formula was entered: make sure the engine is attached. */
  formulaEntered(ws: Worksheet, row: number, col: number): void {
    this.attachCalc();
    this.onFormula?.(ws, row, col);
  }

  /** Attach the formula engine if the app provides one. Returns whether formulas calculate. */
  attachCalc(): boolean {
    if (!this.calc && Workbook.calcFactory) {
      this.calc = Workbook.calcFactory(this);
    }
    return !!this.calc;
  }

  /** Bring formula results up to date (Application.Calculate, reading a formula cell). */
  recalc(): void {
    this.calc?.ensureFresh();
  }

  hasFormulas(): boolean {
    for (const ws of this.sheets) for (const c of ws.cells.values()) if (c.f) return true;
    return false;
  }
}

/** What the workbook needs from a formula engine. */
export interface CalcHooks {
  noteCell(ws: Worksheet, row: number, col: number): void;
  markFull(): void;
  ensureFresh(): void;
  /** Evaluate a formula (without "=") on a sheet, for Application.Evaluate. */
  evaluate(ws: Worksheet, formula: string): CellValue | CellValue[][];
}
