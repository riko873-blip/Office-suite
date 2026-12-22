import { Missing, VbArray, VbaError, VbDate, deref, isVbObject, toBool, toLong, toNumber, toStr, type Value, type VbaHost, type VbObject } from "@office/vba";
import { contains, formatRange, lettersToCol, MAX_COLS, MAX_ROWS, parseRange, quoteSheet, splitSheetRef, type RangeRef } from "../address";
import { CellError, Workbook, Worksheet, type CellValue, type DefinedName, type Shape } from "../model";
import { copySheetInto } from "../ops";
import { readXlsx } from "../read";
import { writeXlsx } from "../write";
import { colorFromVba, colorToVba } from "../styles";
import { Args, NOPE, Obj, errValue, type Got } from "./base";
import { SHAPE_GEOMETRY, XL } from "./constants";
import { RangeObj, cellToVba } from "./range";
import { worksheetFunction } from "./wsfunc";

/** Things only the app shell can do: dialogs, files, PDF, UI refresh. All optional. */
export interface ExcelServices {
  getOpenFilename?(filter: string, title: string): string | false;
  getSaveAsFilename?(initialName: string, filter: string, title: string): string | false;
  readFile?(path: string): Uint8Array;
  writeFile?(path: string, data: Uint8Array): void;
  exportPdf?(sheets: Worksheet[], path: string, opts: { openAfter: boolean }): void;
  msgBox?(prompt: string, buttons: number, title: string): number;
  inputBox?(prompt: string, title: string, def: string): string;
  statusBar?(text: string | false): void;
  /** Called when the active sheet or selection changes. */
  onActivate?(ws: Worksheet): void;
  environ?(name: string): string;
  userName?: string;
  pathSeparator?: string;
}

export class ExcelApp extends Obj implements VbaHost {
  readonly typeName = "Application";
  readonly workbooks: Workbook[] = [];
  activeWorkbook: Workbook;
  clipboard?: RangeObj;
  screenUpdating = true;
  displayAlerts = true;
  enableEvents = true;
  calculation = XL.xlcalculationautomatic;
  statusBarText: string | false = false;
  private wrappers = new WeakMap<object, VbObject>();
  /** Workbook-level selection: per sheet, the selected areas. */
  readonly selection = new WeakMap<Worksheet, RangeRef[]>();
  debugLog: string[] = [];

  constructor(readonly thisWorkbook: Workbook, readonly services: ExcelServices = {}) {
    super();
    this.workbooks.push(thisWorkbook);
    this.activeWorkbook = thisWorkbook;
  }

  // ---- VbaHost -------------------------------------------------------------------

  private static GLOBALS = new Set([
    "application", "activeworkbook", "activesheet", "activecell", "activewindow", "selection", "thisworkbook", "workbooks", "worksheets", "sheets",
    "range", "cells", "rows", "columns", "names", "worksheetfunction", "intersect", "union", "calculate", "evaluate", "\u0000environ", "windows",
  ]);

  hasGlobal(name: string): boolean {
    const k = name.toLowerCase();
    return ExcelApp.GLOBALS.has(k) || k in XL || !!this.thisWorkbook.sheetByCodeName(k);
  }

  getGlobal(name: string, args: Value[], named?: Record<string, Value>): Value {
    const k = name.toLowerCase();
    if (k in XL) return XL[k];
    if (k === "\u0000environ") return this.services.environ?.(toStr(args[0])) ?? "";
    if (k === "application") return args.length ? this.get("", args, named) : this;
    if (!ExcelApp.GLOBALS.has(k)) {
      const ws = this.thisWorkbook.sheetByCodeName(k);
      if (ws) return args.length ? this.wrapSheet(ws).get("", args, named) : this.wrapSheet(ws);
    }
    return this.get(name, args, named);
  }

  setGlobal(name: string, args: Value[], value: Value): void {
    this.set(name, args, value);
  }

  documentObject(moduleName: string): VbObject | undefined {
    const wb = this.thisWorkbook;
    if (moduleName.toLowerCase() === wb.codeName.toLowerCase()) return this.wrapBook(wb);
    const ws = wb.sheetByCodeName(moduleName) ?? wb.sheet(moduleName);
    return ws ? this.wrapSheet(ws) : undefined;
  }

  msgBox(prompt: string, buttons: number, title: string): number {
    return this.services.msgBox ? this.services.msgBox(prompt, buttons, title) : 1;
  }
  inputBox(prompt: string, title: string, def: string): string {
    return this.services.inputBox ? this.services.inputBox(prompt, title, def) : def;
  }
  debugPrint(text: string): void { this.debugLog.push(text); }

  // ---- wrappers ---------------------------------------------------------------------

  wrapSheet(ws: Worksheet): SheetObj {
    let w = this.wrappers.get(ws) as SheetObj | undefined;
    if (!w) { w = new SheetObj(this, ws); this.wrappers.set(ws, w); }
    return w;
  }
  wrapBook(wb: Workbook): BookObj {
    let w = this.wrappers.get(wb) as BookObj | undefined;
    if (!w) { w = new BookObj(this, wb); this.wrappers.set(wb, w); }
    return w;
  }
  wrapName(n: DefinedName): NameObj {
    let w = this.wrappers.get(n) as NameObj | undefined;
    if (!w) { w = new NameObj(this, n); this.wrappers.set(n, w); }
    return w;
  }

  get activeSheet(): Worksheet {
    const wb = this.activeWorkbook;
    return wb.sheets[wb.activeSheet] ?? wb.sheets[0];
  }

  activateSheet(ws: Worksheet): void {
    const wb = ws.workbook;
    if (ws.state !== "visible") throw new VbaError(1004, "Activate method of Worksheet class failed");
    wb.activeSheet = wb.sheets.indexOf(ws);
    this.activeWorkbook = wb;
    this.services.onActivate?.(ws);
  }

  selectRange(r: RangeObj): void {
    if (r.ws.workbook.sheets[r.ws.workbook.activeSheet] !== r.ws) this.activateSheet(r.ws);
    this.selection.set(r.ws, r.areas.map((a) => ({ ...a })));
    r.ws.view.activeCell = formatRange({ r1: r.r1, c1: r.c1, r2: r.r1, c2: r.c1 });
    r.ws.view.selection = r.areas.map((a) => formatRange(a)).join(" ");
    this.services.onActivate?.(r.ws);
  }

  selectionOf(ws: Worksheet): RangeObj {
    const sel = this.selection.get(ws);
    if (sel) return new RangeObj(this, ws, sel);
    const ac = parseRange(ws.view.activeCell ?? "A1") ?? { r1: 1, c1: 1, r2: 1, c2: 1 };
    const areas = (ws.view.selection ?? "").split(/\s+/).map((s) => parseRange(s)).filter((x): x is RangeRef => !!x);
    return new RangeObj(this, ws, areas.length ? areas : [ac]);
  }

  recalc(): void { this.thisWorkbook.recalc?.(); }

  // ---- names & ranges -------------------------------------------------------------

  nameToRange(n: DefinedName): RangeObj | undefined {
    const ref = n.ref.replace(/^=/, "");
    const parts = ref.split(",").map((p) => splitSheetRef(p));
    const wb = this.workbooks.find((b) => b.names.includes(n)) ?? this.activeWorkbook;
    const sheetName = parts[0]?.sheet;
    const ws = sheetName ? wb.sheet(sheetName) : n.localSheet !== undefined ? wb.sheets[n.localSheet] : undefined;
    if (!ws) return undefined;
    const areas = parts.map((p) => parseRange(p.ref)).filter((x): x is RangeRef => !!x);
    return areas.length ? new RangeObj(this, ws, areas) : undefined;
  }

  addName(name: string, refersTo: string, wb = this.activeWorkbook, localSheet?: number): DefinedName {
    const ref = refersTo.replace(/^=/, "");
    const existing = wb.names.find((n) => n.name.toLowerCase() === name.toLowerCase() && n.localSheet === localSheet);
    if (existing) { existing.ref = ref; wb.markDirty(wb.sheets[0]); return existing; }
    const dn: DefinedName = { name, ref, localSheet };
    wb.names.push(dn);
    if (wb.sheets[0]) wb.markDirty(wb.sheets[0]);
    return dn;
  }

  /** Range("A1"), Range("A1:B2,C3"), Range("name"), Range("Sheet!A1"), Range(cell1, cell2). */
  resolveRange(ws: Worksheet, a: Args, relativeTo?: RangeRef): RangeObj {
    const first = a.at(0, "cell1");
    const second = a.at(1, "cell2");
    if (second !== undefined) {
      const r1 = this.toRange(ws, first, relativeTo), r2 = this.toRange(ws, second, relativeTo);
      if (r1.ws !== r2.ws) throw new VbaError(1004);
      const all = [...r1.areas, ...r2.areas];
      return new RangeObj(this, r1.ws, [{ r1: Math.min(...all.map((x) => x.r1)), c1: Math.min(...all.map((x) => x.c1)), r2: Math.max(...all.map((x) => x.r2)), c2: Math.max(...all.map((x) => x.c2)) }]);
    }
    return this.toRange(ws, first, relativeTo);
  }

  toRange(ws: Worksheet, v: Value, relativeTo?: RangeRef): RangeObj {
    if (v instanceof RangeObj) return v;
    if (isVbObject(v)) v = deref(v);
    const s = toStr(v).trim();
    const areas: RangeRef[] = [];
    let target = ws;
    for (const part of s.split(",")) {
      const { sheet, ref } = splitSheetRef(part.trim());
      if (sheet) {
        const w = ws.workbook.sheet(sheet) ?? this.activeWorkbook.sheet(sheet);
        if (!w) throw new VbaError(1004, `Method 'Range' of object '_Global' failed`);
        target = w;
      }
      let r = parseRange(ref);
      if (!r) {
        const idx = ws.workbook.sheets.indexOf(ws);
        const n = ws.workbook.findName(ref, idx) ?? this.activeWorkbook.findName(ref);
        const nr = n && this.nameToRange(n);
        if (!nr) throw new VbaError(1004, `Method 'Range' of object '_Global' failed`);
        target = nr.ws;
        areas.push(...nr.areas);
        continue;
      }
      if (relativeTo) r = { r1: r.r1 + relativeTo.r1 - 1, c1: r.c1 + relativeTo.c1 - 1, r2: r.r2 + relativeTo.r1 - 1, c2: r.c2 + relativeTo.c1 - 1 };
      areas.push(r);
    }
    return new RangeObj(this, target, areas);
  }

  // ---- Application members --------------------------------------------------------------

  protected member(k: string, a: Args): Got {
    const ws = this.activeSheet;
    switch (k) {
      case "": case "application": return this;
      case "name": return "Microsoft Excel";
      case "version": return "16.0";
      case "operatingsystem": return "Windows (64-bit) NT 10.00";
      case "username": return this.services.userName ?? "User";
      case "pathseparator": return this.services.pathSeparator ?? "\\";
      case "activeworkbook": return this.wrapBook(this.activeWorkbook);
      case "thisworkbook": return this.wrapBook(this.thisWorkbook);
      case "activesheet": return this.wrapSheet(ws);
      case "activecell": {
        const sel = this.selectionOf(ws);
        const ac = parseRange(ws.view.activeCell ?? "");
        if (ac && sel.areas.some((x) => ac.r1 >= x.r1 && ac.r1 <= x.r2 && ac.c1 >= x.c1 && ac.c1 <= x.c2)) return new RangeObj(this, ws, [{ r1: ac.r1, c1: ac.c1, r2: ac.r1, c2: ac.c1 }]);
        return new RangeObj(this, ws, [{ r1: sel.r1, c1: sel.c1, r2: sel.r1, c2: sel.c1 }]);
      }
      case "selection": return this.selectionOf(ws);
      case "activewindow": return new WindowObj(this);
      case "windows": return a.length ? new WindowObj(this) : new SimpleCollection("Windows", [new WindowObj(this)]);
      case "workbooks": return a.length ? this.workbooksObj().get("", a.list, a.named) : this.workbooksObj();
      case "worksheets": case "sheets": return a.length ? this.wrapBook(this.activeWorkbook).get(k, a.list, a.named) : new SheetsObj(this, this.activeWorkbook);
      case "range": return this.resolveRange(ws, a);
      case "cells": return a.length ? new RangeObj(this, ws, [{ r1: 1, c1: 1, r2: MAX_ROWS, c2: MAX_COLS }]).get("cells", a.list) : new RangeObj(this, ws, [{ r1: 1, c1: 1, r2: MAX_ROWS, c2: MAX_COLS }]);
      case "rows": return this.wrapSheet(ws).get("rows", a.list);
      case "columns": return this.wrapSheet(ws).get("columns", a.list);
      case "names": return this.wrapBook(this.activeWorkbook).get("names", a.list);
      case "worksheetfunction": return worksheetFunction(this);
      case "screenupdating": return this.screenUpdating;
      case "displayalerts": return this.displayAlerts;
      case "enableevents": return this.enableEvents;
      case "calculation": return this.calculation;
      case "statusbar": return this.statusBarText;
      case "printcommunication": case "displaystatusbar": case "interactive": case "askto updatelinks": case "enablecancelkey": return true;
      case "cutcopymode": return false;
      case "cursor": return XL.xldefault;
      case "calculate": case "calculatefull": this.recalc(); return undefined;
      case "inchestopoints": return toNumber(a.val(0)) * 72;
      case "centimeterstopoints": return (toNumber(a.val(0)) * 72) / 2.54;
      case "getopenfilename": {
        const r = this.services.getOpenFilename?.(a.has(0, "filefilter") ? toStr(a.val(0, "filefilter")) : "", a.has(2, "title") ? toStr(a.val(2, "title")) : "Open");
        return r === undefined ? false : r;
      }
      case "getsaveasfilename": {
        const r = this.services.getSaveAsFilename?.(a.has(0, "initialfilename") ? toStr(a.val(0, "initialfilename")) : "", a.has(1, "filefilter") ? toStr(a.val(1, "filefilter")) : "", a.has(3, "title") ? toStr(a.val(3, "title")) : "Save As");
        return r === undefined ? false : r;
      }
      case "intersect": {
        const rs = a.list.filter((x) => x !== undefined && x !== Missing) as RangeObj[];
        let areas = rs[0].areas;
        for (const r of rs.slice(1)) {
          if (r.ws !== rs[0].ws) throw new VbaError(1004);
          const next: RangeRef[] = [];
          for (const x of areas) for (const y of r.areas) {
            const z = { r1: Math.max(x.r1, y.r1), c1: Math.max(x.c1, y.c1), r2: Math.min(x.r2, y.r2), c2: Math.min(x.c2, y.c2) };
            if (z.r1 <= z.r2 && z.c1 <= z.c2) next.push(z);
          }
          areas = next;
        }
        return areas.length ? new RangeObj(this, rs[0].ws, areas) : null;
      }
      case "union": {
        const rs = a.list.filter((x) => x !== undefined && x !== Missing) as RangeObj[];
        return new RangeObj(this, rs[0].ws, rs.flatMap((r) => r.areas));
      }
      case "run": {
        const name = toStr(a.val(0, "macro"));
        return this.runMacro?.(name, a.list.slice(1));
      }
      case "wait": case "ontime": case "volatile": case "doevents": case "goto": case "sendkeys": return true;
      case "international": return toLong(a.val(0)) === 1 ? 1 : 0;
      case "evaluate": return this.evaluateExpr(toStr(a.val(0)), ws);
      case "caller": return this.caller ?? undefined;
      case "quit": return undefined;
      case "filedialog": throw new VbaError(1004, "Application.FileDialog is not supported yet");
    }
    return NOPE;
  }

  protected assign(k: string, _a: Args, v: Value): boolean {
    switch (k) {
      case "screenupdating": this.screenUpdating = toBool(v); return true;
      case "displayalerts": this.displayAlerts = toBool(v); return true;
      case "enableevents": this.enableEvents = toBool(v); return true;
      case "calculation": this.calculation = toLong(v); if (this.calculation === XL.xlcalculationautomatic) this.recalc(); return true;
      case "statusbar": this.statusBarText = v === false ? false : toStr(v); this.services.statusBar?.(this.statusBarText); return true;
      case "printcommunication": case "displaystatusbar": case "interactive": case "cursor": case "cutcopymode": case "enablecancelkey": case "asktoupdatelinks": return true;
    }
    return false;
  }

  /** Set by the session: runs another macro by name (Application.Run, OnAction). */
  runMacro?: (name: string, args: Value[]) => Value;
  evaluate?: (expr: string, ws: Worksheet) => Value;

  /** Application.Evaluate / [A1] : a range address gives a Range, anything else goes to the formula engine. */
  evaluateExpr(expr: string, ws: Worksheet): Value {
    if (this.evaluate) return this.evaluate(expr, ws);
    const t = expr.trim().replace(/^=/, "");
    const { sheet, ref } = splitSheetRef(t);
    const target = sheet ? ws.workbook.sheet(sheet) : ws;
    if (target && parseRange(ref)) return this.resolveRange(target, new Args([t]));
    const wb = ws.workbook;
    if (!wb.attachCalc()) throw new VbaError(1004, "Formulas aren't available");
    wb.recalc();
    const v = wb.calc!.evaluate(ws, t);
    const one = (x: CellValue): Value => (x instanceof CellError ? errValue(x.code) : x);
    if (Array.isArray(v)) {
      const arr = VbArray.create([[1, v.length], [1, v[0]?.length ?? 0]], "Variant", () => undefined);
      v.forEach((row, i) => row.forEach((x, j) => arr.put([i + 1, j + 1], one(x))));
      return arr;
    }
    return one(v);
  }
  caller?: Value;

  workbooksObj(): VbObject {
    return new WorkbooksObj(this);
  }

  /** Open a file as a new workbook (xlsx/xlsm, or delimited text). */
  openWorkbook(path: string, text?: { delimiter: string }): Workbook {
    if (!this.services.readFile) throw new VbaError(1004, "Opening files is not available");
    const bytes = this.services.readFile(path);
    const name = path.split(/[\\/]/).pop() ?? path;
    let wb: Workbook;
    if (text || /\.(csv|txt|tsv|prn)$/i.test(path)) wb = parseDelimited(bytes, name, text?.delimiter ?? (/\.csv$/i.test(path) ? "," : "\t"));
    else if (/\.xls$/i.test(path)) throw new VbaError(1004, "Legacy .xls files are not supported yet; save it as .xlsx");
    else wb = readXlsx(bytes, name);
    wb.filePath = path;
    this.workbooks.push(wb);
    this.activeWorkbook = wb;
    return wb;
  }
}

/** Load a CSV / tab-delimited text file into a one-sheet workbook (Workbooks.OpenText). */
export function parseDelimited(bytes: Uint8Array, name: string, delimiter: string): Workbook {
  let text = new TextDecoder("utf-8").decode(bytes);
  if (text.includes("\uFFFD")) text = new TextDecoder("windows-1252").decode(bytes);
  if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);
  const wb = new Workbook();
  wb.fileName = name;
  const ws = wb.addSheet(name.replace(/\.[^.]+$/, "").slice(0, 31) || "Sheet1");
  const app = new ExcelApp(wb);
  let row = 1;
  const rows = splitDelimited(text, delimiter);
  for (const fields of rows) {
    fields.forEach((f, i) => {
      if (f === "") return;
      new RangeObj(app, ws, [{ r1: row, c1: i + 1, r2: row, c2: i + 1 }]).setValue(f);
    });
    row++;
  }
  return wb;
}

function splitDelimited(text: string, d: string): string[][] {
  const out: string[][] = [];
  let row: string[] = [], field = "", q = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (q) {
      if (c === '"') { if (text[i + 1] === '"') { field += '"'; i++; } else q = false; }
      else field += c;
      continue;
    }
    if (c === '"' && field === "") { q = true; continue; }
    if (c === d) { row.push(field); field = ""; continue; }
    if (c === "\r" || c === "\n") {
      if (c === "\r" && text[i + 1] === "\n") i++;
      row.push(field); out.push(row); row = []; field = "";
      continue;
    }
    field += c;
  }
  if (field !== "" || row.length) { row.push(field); out.push(row); }
  return out;
}

// ---- collections ---------------------------------------------------------------------

class SimpleCollection extends Obj {
  constructor(readonly typeName: string, readonly items: VbObject[]) { super(); }
  protected member(k: string, a: Args): Got {
    if (k === "count") return this.items.length;
    if (k === "" || k === "item") return this.items[toLong(a.val(0)) - 1] ?? (() => { throw new VbaError(9); })();
    return NOPE;
  }
  *enumerate(): Iterable<Value> { yield* this.items; }
}

class WorkbooksObj extends Obj {
  readonly typeName = "Workbooks";
  constructor(readonly app: ExcelApp) { super(); }
  protected member(k: string, a: Args): Got {
    const app = this.app;
    switch (k) {
      case "count": return app.workbooks.length;
      case "": case "item": {
        const v = a.val(0);
        const wb = typeof v === "string" ? app.workbooks.find((b) => b.fileName.toLowerCase() === v.toLowerCase()) : app.workbooks[toLong(v) - 1];
        if (!wb) throw new VbaError(9);
        return app.wrapBook(wb);
      }
      case "open": return app.wrapBook(app.openWorkbook(toStr(a.val(0, "filename"))));
      case "opentext": {
        const tab = a.has(7, "tab") && toBool(a.val(7, "tab"));
        const comma = a.has(9, "comma") && toBool(a.val(9, "comma"));
        const semi = a.has(8, "semicolon") && toBool(a.val(8, "semicolon"));
        const other = a.has(11, "otherchar") ? toStr(a.val(11, "otherchar")) : undefined;
        const delimiter = tab ? "\t" : comma ? "," : semi ? ";" : other ?? "\t";
        app.openWorkbook(toStr(a.val(0, "filename")), { delimiter });
        return undefined;
      }
      case "add": {
        const wb = new Workbook();
        wb.fileName = `Book${app.workbooks.length + 1}`;
        wb.addSheet("Sheet1");
        app.workbooks.push(wb);
        app.activeWorkbook = wb;
        return app.wrapBook(wb);
      }
    }
    return NOPE;
  }
  *enumerate(): Iterable<Value> { for (const wb of this.app.workbooks) yield this.app.wrapBook(wb); }
}

export class BookObj extends Obj {
  readonly typeName = "Workbook";
  constructor(readonly app: ExcelApp, readonly wb: Workbook) { super(); }
  protected member(k: string, a: Args): Got {
    const { app, wb } = this;
    switch (k) {
      case "worksheets": case "sheets":
        if (!a.length) return new SheetsObj(app, wb);
        return new SheetsObj(app, wb).get("", a.list, a.named);
      case "name": return wb.fileName;
      case "fullname": return wb.filePath || wb.fileName;
      case "path": { const p = wb.filePath; const i = Math.max(p.lastIndexOf("\\"), p.lastIndexOf("/")); return i > 0 ? p.slice(0, i) : ""; }
      case "codename": return wb.codeName;
      case "activesheet": return app.wrapSheet(wb.sheets[wb.activeSheet]);
      case "names":
        if (a.length) {
          const v = a.val(0);
          const n = typeof v === "string" ? wb.findName(v) : wb.names[toLong(v) - 1];
          if (!n) throw new VbaError(1004, `Application-defined or object-defined error`);
          return app.wrapName(n);
        }
        return new NamesObj(app, wb);
      case "activate": app.activeWorkbook = wb; return undefined;
      case "close":
        if (wb === app.thisWorkbook) return undefined;
        app.workbooks.splice(app.workbooks.indexOf(wb), 1);
        if (app.activeWorkbook === wb) app.activeWorkbook = app.workbooks[app.workbooks.length - 1] ?? app.thisWorkbook;
        return undefined;
      case "save": this.save(wb.filePath); return undefined;
      case "saveas": case "savecopyas": {
        const path = toStr(a.val(0, "filename"));
        const fmt = a.has(1, "fileformat") ? toLong(a.val(1, "fileformat")) : /\.xlsm$/i.test(path) ? 52 : 51;
        this.save(path, fmt === 52);
        if (k === "saveas") { wb.filePath = path; wb.fileName = path.split(/[\\/]/).pop() ?? path; }
        return undefined;
      }
      case "saved": return true;
      case "readonly": return false;
      case "windows": return new SimpleCollection("Windows", [new WindowObj(app)]);
      case "application": return app;
      case "parent": return app;
      case "vbproject": throw new VbaError(1004, "Programmatic access to the VBA project is not supported");
      case "protectstructure": return false;
      case "fileformat": return wb.vbaProject ? 52 : 51;
      case "refreshall": case "unprotect": case "protect": return undefined;
    }
    return NOPE;
  }
  protected assign(k: string, _a: Args, _v: Value): boolean {
    return k === "saved";
  }
  private save(path: string, macro?: boolean): void {
    if (!this.app.services.writeFile) throw new VbaError(1004, "Saving files is not available");
    this.app.services.writeFile(path, writeXlsx(this.wb, { macroEnabled: macro ?? !!this.wb.vbaProject }));
  }
}

/** Worksheets / Sheets collection (also the result of Worksheets(Array(...))). */
class SheetsObj extends Obj {
  readonly typeName = "Sheets";
  constructor(readonly app: ExcelApp, readonly wb: Workbook, readonly subset?: Worksheet[]) { super(); }
  private list(): Worksheet[] { return this.subset ?? this.wb.sheets; }
  find(v: Value): Worksheet {
    v = deref(v);
    const ws = typeof v === "string" ? this.wb.sheet(v) : this.list()[toLong(v) - 1];
    if (!ws) throw new VbaError(9);
    return ws;
  }
  protected member(k: string, a: Args): Got {
    const { app, wb } = this;
    switch (k) {
      case "": case "item": {
        const v = a.val(0);
        if (v instanceof VbArray) return new SheetsObj(app, wb, v.data.map((x) => this.find(x)));
        return app.wrapSheet(this.find(v));
      }
      case "count": return this.list().length;
      case "add": {
        const before = a.at(0, "before") as SheetObj | undefined, after = a.at(1, "after") as SheetObj | undefined;
        const count = a.has(2, "count") ? toLong(a.val(2, "count")) : 1;
        let idx = before ? wb.sheets.indexOf(before.ws) : after ? wb.sheets.indexOf(after.ws) + 1 : wb.activeSheet;
        let last: Worksheet | undefined;
        for (let i = 0; i < count; i++) {
          let n = wb.sheets.length + 1;
          while (wb.sheet(`Sheet${n}`)) n++;
          last = wb.addSheet(`Sheet${n}`, idx++);
          last.codeName = undefined;
        }
        app.activateSheet(last!);
        return app.wrapSheet(last!);
      }
      case "select": { const s = this.list(); if (s[0]) app.activateSheet(s[0]); return undefined; }
      case "copy": {
        // Copy these sheets into a brand-new workbook (Worksheets(arr).Copy)
        const nb = new Workbook();
        nb.fileName = `Book${app.workbooks.length + 1}`;
        for (const s of this.list()) {
          const ns = nb.addSheet(s.name);
          ns.state = s.state === "visible" ? "visible" : s.state;
          copySheetInto(s, ns, (id) => nb.styles.intern(wb.styles.get(id)));
        }
        for (const n of wb.names) {
          const r = app.nameToRange(n);
          if (r && this.list().includes(r.ws)) nb.names.push({ ...n, localSheet: undefined });
        }
        app.workbooks.push(nb);
        app.activeWorkbook = nb;
        return undefined;
      }
      case "delete": for (const s of [...this.list()]) app.wrapSheet(s).get("delete", []); return undefined;
      case "visible": return true;
      case "printout": return undefined;
    }
    return NOPE;
  }
  protected assign(k: string, _a: Args, v: Value): boolean {
    if (k === "visible") { for (const s of this.list()) app_setVisible(s, v); return true; }
    return false;
  }
  *enumerate(): Iterable<Value> { for (const s of [...this.list()]) yield this.app.wrapSheet(s); }
}

function app_setVisible(ws: Worksheet, v: Value): void {
  const n = typeof v === "boolean" ? (v ? -1 : 0) : toLong(v);
  ws.state = n === XL.xlsheetveryhidden ? "veryHidden" : n === 0 ? "hidden" : "visible";
  ws.workbook.markDirty(ws);
}

// ---- Worksheet -------------------------------------------------------------------------

export class SheetObj extends Obj {
  readonly typeName = "Worksheet";
  constructor(readonly app: ExcelApp, readonly ws: Worksheet) { super(); }
  private all(): RangeRef { return { r1: 1, c1: 1, r2: MAX_ROWS, c2: MAX_COLS }; }
  protected member(k: string, a: Args): Got {
    const { app, ws } = this;
    const wb = ws.workbook;
    switch (k) {
      case "name": return ws.name;
      case "codename": return ws.codeName ?? ws.name;
      case "index": return wb.sheets.indexOf(ws) + 1;
      case "visible": return ws.state === "visible" ? XL.xlsheetvisible : ws.state === "hidden" ? XL.xlsheethidden : XL.xlsheetveryhidden;
      case "cells":
        if (!a.length) return new RangeObj(app, ws, [this.all()]);
        return new RangeObj(app, ws, [this.all()]).get("cells", a.list);
      case "range": return app.resolveRange(ws, a);
      case "rows": {
        if (!a.length) return new RangeObj(app, ws, [this.all()], "rows");
        const v = a.val(0);
        if (typeof v === "string") { const r = parseRange(v.includes(":") ? v : `${v}:${v}`)!; return new RangeObj(app, ws, [{ r1: r.r1, c1: 1, r2: r.r2, c2: MAX_COLS }], "rows"); }
        const n = toLong(v);
        return new RangeObj(app, ws, [{ r1: n, c1: 1, r2: n, c2: MAX_COLS }], "rows");
      }
      case "columns": {
        if (!a.length) return new RangeObj(app, ws, [this.all()], "cols");
        const v = a.val(0);
        if (typeof v === "string") {
          const parts = v.split(":").map((x) => lettersToCol(x.replace(/\$/g, "")));
          return new RangeObj(app, ws, [{ r1: 1, c1: parts[0], r2: MAX_ROWS, c2: parts[1] ?? parts[0] }], "cols");
        }
        const n = toLong(v);
        return new RangeObj(app, ws, [{ r1: 1, c1: n, r2: MAX_ROWS, c2: n }], "cols");
      }
      case "usedrange": { const u = ws.usedRange() ?? { r1: 1, c1: 1, r2: 1, c2: 1 }; return new RangeObj(app, ws, [u]); }
      case "activate": case "select": app.activateSheet(ws); return undefined;
      case "delete": {
        if (wb.sheets.filter((s) => s.state === "visible").length <= 1 && ws.state === "visible") throw new VbaError(1004, "A workbook must contain at least one visible worksheet.");
        if (app.displayAlerts && app.services.msgBox) {
          const r = app.services.msgBox(`Microsoft Excel will permanently delete this sheet. Do you want to continue?`, 1, "Microsoft Excel");
          if (r !== 1) return false;
        }
        wb.removeSheet(ws);
        return true;
      }
      case "move": case "copy": {
        const before = a.at(0, "before") as SheetObj | undefined, after = a.at(1, "after") as SheetObj | undefined;
        if (k === "copy" && !before && !after) { new SheetsObj(app, wb, [ws]).get("copy", []); return undefined; }
        let target = ws;
        if (k === "copy") {
          let n = 2;
          while (wb.sheet(`${ws.name} (${n})`)) n++;
          target = wb.addSheet(`${ws.name} (${n})`);
          copySheetInto(ws, target);
        }
        const from = wb.sheets.indexOf(target);
        wb.sheets.splice(from, 1);
        const ref = before?.ws ?? after?.ws;
        let to = ref ? wb.sheets.indexOf(ref) + (after ? 1 : 0) : wb.sheets.length;
        if (to < 0) to = wb.sheets.length;
        const active = wb.sheets[wb.activeSheet < from ? wb.activeSheet : wb.activeSheet - 1];
        wb.sheets.splice(to, 0, target);
        wb.activeSheet = Math.max(0, wb.sheets.indexOf(k === "copy" ? target : active ?? target));
        if (k === "move" && app.activeSheet !== target && wb.sheets[wb.activeSheet] !== active) wb.activeSheet = wb.sheets.indexOf(active ?? target);
        wb.markDirty(target);
        return undefined;
      }
      case "shapes":
        if (a.length) return new ShapesObj(this).get("", a.list);
        return new ShapesObj(this);
      case "buttons":
        if (a.length) return new ButtonsObj(this).get("", a.list);
        return new ButtonsObj(this);
      case "pagesetup": return new PageSetupObj(this);
      case "outline": return new OutlineObj(this);
      case "hpagebreaks": case "vpagebreaks": return new PageBreaksObj(this, k === "hpagebreaks");
      case "resetallpagebreaks": ws.preserved.delete("rowBreaks"); ws.preserved.delete("colBreaks"); this.breaks = []; return undefined;
      case "parent": return app.wrapBook(wb);
      case "application": return app;
      case "tab": return new TabObj(this);
      case "protect": case "unprotect": case "calculate": case "printout": case "printpreview": return undefined;
      case "protectcontents": return false;
      case "names": return new NamesObj(app, wb);
      case "next": { const n = wb.sheets[wb.sheets.indexOf(ws) + 1]; return n ? app.wrapSheet(n) : null; }
      case "previous": { const n = wb.sheets[wb.sheets.indexOf(ws) - 1]; return n ? app.wrapSheet(n) : null; }
      case "standardwidth": return ws.defaultColWidth;
      case "standardheight": return ws.defaultRowHeight;
      case "displaypagebreaks": return false;
      case "type": return XL.xlworksheet;
      case "exportasfixedformat": {
        const path = toStr(a.val(1, "filename"));
        const sheets = app.activeSheet === ws ? [ws] : [ws];
        if (!app.services.exportPdf) throw new VbaError(1004, "PDF export is not available yet");
        app.services.exportPdf(sheets, path, { openAfter: a.has(5, "openafterpublish") ? toBool(a.val(5, "openafterpublish")) : false });
        return undefined;
      }
      case "chartobjects": return new SimpleCollection("ChartObjects", []);
      case "listobjects": return new SimpleCollection("ListObjects", []);
      case "hyperlinks": return new SimpleCollection("Hyperlinks", []);
      case "comments": return new SimpleCollection("Comments", []);
      case "autofiltermode": return !!ws.autoFilter;
      case "enablecalculation": return true;
    }
    return NOPE;
  }
  /** Manual page breaks (rows before which a new page starts). */
  breaks: number[] = [];
  protected assign(k: string, _a: Args, v: Value): boolean {
    const { ws } = this;
    switch (k) {
      case "name": {
        const n = toStr(v);
        if (!n || n.length > 31 || /[\\/?*[\]:]/.test(n)) throw new VbaError(1004, "That name is not valid");
        const other = ws.workbook.sheet(n);
        if (other && other !== ws) throw new VbaError(1004, "That name is already taken. Try a different one.");
        const old = ws.name;
        ws.name = n;
        // Keep defined names pointing at this sheet
        const oldQ = quoteSheet(old) + "!", newQ = quoteSheet(n) + "!";
        for (const dn of ws.workbook.names) if (dn.ref.startsWith(oldQ)) dn.ref = newQ + dn.ref.slice(oldQ.length);
        ws.workbook.markDirty(ws);
        return true;
      }
      case "visible": {
        const n = typeof v === "boolean" ? (v ? -1 : 0) : toLong(v);
        if (n !== XL.xlsheetvisible && ws.workbook.sheets.filter((s) => s.state === "visible" && s !== ws).length === 0) throw new VbaError(1004, "Unable to set the Visible property of the Worksheet class");
        app_setVisible(ws, v);
        if (ws.state !== "visible" && ws.workbook.sheets[ws.workbook.activeSheet] === ws) {
          ws.workbook.activeSheet = ws.workbook.sheets.findIndex((s) => s.state === "visible");
        }
        return true;
      }
      case "standardwidth": ws.defaultColWidth = toNumber(v); return true;
      case "displaypagebreaks": case "enablecalculation": case "enableselection": case "scrollarea": case "autofiltermode": return true;
    }
    return false;
  }
}

class TabObj extends Obj {
  readonly typeName = "Tab";
  constructor(readonly s: SheetObj) { super(); }
  protected member(k: string): Got {
    if (k === "color") return this.s.ws.tabColor ? colorToVba({ rgb: this.s.ws.tabColor }) : false;
    if (k === "colorindex") return XL.xlnone;
    return NOPE;
  }
  protected assign(k: string, _a: Args, v: Value): boolean {
    if (k === "color") { this.s.ws.tabColor = v === false || toLong(v) === XL.xlnone ? undefined : colorFromVba(toLong(v)).rgb!.slice(2); return true; }
    if (k === "colorindex" || k === "themecolor" || k === "tintandshade") return true;
    return false;
  }
}

class OutlineObj extends Obj {
  readonly typeName = "Outline";
  constructor(readonly s: SheetObj) { super(); }
  protected member(k: string, a: Args): Got {
    switch (k) {
      case "showlevels": {
        const rl = a.has(0, "rowlevels") ? toLong(a.val(0, "rowlevels")) : 0;
        if (rl > 0) for (const [, ri] of this.s.ws.rows) if (ri.outline) ri.hidden = ri.outline >= rl || undefined;
        return undefined;
      }
      case "summaryrow": case "summarycolumn": return 0;
      case "automaticstyles": return false;
    }
    return NOPE;
  }
  protected assign(k: string): boolean { return ["summaryrow", "summarycolumn", "automaticstyles"].includes(k); }
}

class PageBreaksObj extends Obj {
  readonly typeName = "HPageBreaks";
  constructor(readonly s: SheetObj, readonly horizontal: boolean) { super(); }
  protected member(k: string, a: Args): Got {
    const ws = this.s.ws;
    switch (k) {
      case "add": {
        const r = a.at(0, "before") as RangeObj;
        if (this.horizontal) {
          const rows = new Set((ws.preserved.get("rowBreaks") ?? "").match(/id="(\d+)"/g)?.map((x) => Number(x.slice(4, -1))) ?? []);
          rows.add(r.r1 - 1);
          const list = [...rows].sort((x, y) => x - y);
          ws.preserved.set("rowBreaks", `<rowBreaks count="${list.length}" manualBreakCount="${list.length}">${list.map((n) => `<brk id="${n}" max="16383" man="1"/>`).join("")}</rowBreaks>`);
        } else {
          const cols = new Set((ws.preserved.get("colBreaks") ?? "").match(/id="(\d+)"/g)?.map((x) => Number(x.slice(4, -1))) ?? []);
          cols.add(r.c1 - 1);
          const list = [...cols].sort((x, y) => x - y);
          ws.preserved.set("colBreaks", `<colBreaks count="${list.length}" manualBreakCount="${list.length}">${list.map((n) => `<brk id="${n}" max="1048575" man="1"/>`).join("")}</colBreaks>`);
        }
        ws.workbook.markDirty(ws);
        return undefined;
      }
      case "count": return ((ws.preserved.get(this.horizontal ? "rowBreaks" : "colBreaks") ?? "").match(/<brk /g) ?? []).length;
    }
    return NOPE;
  }
}

class PageSetupObj extends Obj {
  readonly typeName = "PageSetup";
  constructor(readonly s: SheetObj) { super(); }
  private get ps() { return this.s.ws.pageSetup; }
  private margins() { return (this.ps.margins ??= { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 }); }
  protected member(k: string): Got {
    const ps = this.ps;
    const ws = this.s.ws;
    switch (k) {
      case "orientation": return ps.orientation === "landscape" ? XL.xllandscape : XL.xlportrait;
      case "zoom": return ps.fitToPage ? false : ps.scale ?? 100;
      case "fittopageswide": return ps.fitToWidth ?? 1;
      case "fittopagestall": return ps.fitToHeight ?? 1;
      case "papersize": return ps.paperSize ?? XL.xlpaperletter;
      case "printarea": {
        const n = ws.workbook.names.find((x) => x.name === "_xlnm.Print_Area" && x.localSheet === ws.workbook.sheets.indexOf(ws));
        return n ? n.ref.split("!").pop() ?? "" : "";
      }
      case "printtitlerows": return ps.printTitleRows ?? "";
      case "printtitlecolumns": return ps.printTitleCols ?? "";
      case "leftmargin": return this.margins().left * 72;
      case "rightmargin": return this.margins().right * 72;
      case "topmargin": return this.margins().top * 72;
      case "bottommargin": return this.margins().bottom * 72;
      case "headermargin": return this.margins().header * 72;
      case "footermargin": return this.margins().footer * 72;
      case "centerhorizontally": return !!ps.centerHorizontally;
      case "centervertically": return !!ps.centerVertically;
      case "printgridlines": return !!ps.printGridlines;
      case "leftheader": case "centerheader": case "rightheader": return hfPart(ps.header, k[0]);
      case "leftfooter": case "centerfooter": case "rightfooter": return hfPart(ps.footer, k[0]);
    }
    return NOPE;
  }
  protected assign(k: string, _a: Args, v: Value): boolean {
    const ps = this.ps;
    const ws = this.s.ws;
    switch (k) {
      case "orientation": ps.orientation = toLong(v) === XL.xllandscape ? "landscape" : "portrait"; break;
      case "zoom": if (v === false) ps.fitToPage = true; else { ps.fitToPage = undefined; ps.scale = toLong(v); } break;
      case "fittopageswide": ps.fitToWidth = v === false ? 0 : toLong(v); ps.fitToPage = true; break;
      case "fittopagestall": ps.fitToHeight = v === false ? 0 : toLong(v); ps.fitToPage = true; break;
      case "papersize": ps.paperSize = toLong(v); break;
      case "printarea": {
        const idx = ws.workbook.sheets.indexOf(ws);
        ws.workbook.names = ws.workbook.names.filter((x) => !(x.name === "_xlnm.Print_Area" && x.localSheet === idx));
        const s = v === false ? "" : toStr(v);
        if (s) ws.workbook.names.push({ name: "_xlnm.Print_Area", ref: s.split(",").map((p) => `${quoteSheet(ws.name)}!${p.replace(/^.*!/, "")}`).join(","), localSheet: idx });
        break;
      }
      case "printtitlerows": ps.printTitleRows = toStr(v) || undefined; break;
      case "printtitlecolumns": ps.printTitleCols = toStr(v) || undefined; break;
      case "leftmargin": this.margins().left = toNumber(v) / 72; break;
      case "rightmargin": this.margins().right = toNumber(v) / 72; break;
      case "topmargin": this.margins().top = toNumber(v) / 72; break;
      case "bottommargin": this.margins().bottom = toNumber(v) / 72; break;
      case "headermargin": this.margins().header = toNumber(v) / 72; break;
      case "footermargin": this.margins().footer = toNumber(v) / 72; break;
      case "centerhorizontally": ps.centerHorizontally = toBool(v) || undefined; break;
      case "centervertically": ps.centerVertically = toBool(v) || undefined; break;
      case "printgridlines": ps.printGridlines = toBool(v) || undefined; break;
      case "leftheader": case "centerheader": case "rightheader": ps.header = setHfPart(ps.header, k[0], toStr(v)); break;
      case "leftfooter": case "centerfooter": case "rightfooter": ps.footer = setHfPart(ps.footer, k[0], toStr(v)); break;
      case "printheadings": case "printcomments": case "draft": case "blackandwhite": case "order": case "firstpagenumber": case "printquality":
      case "differentfirstpageheaderfooter": case "oddandevenpagesheaderfooter": case "scalewithdocheaderfooter": case "alignmarginsheaderfooter": case "printerrors":
        break;
      default: return false;
    }
    ws.workbook.markDirty(ws);
    return true;
  }
}

/** Header/footer strings are "&Lleft&Ccenter&Rright". */
function hfParts(s: string | undefined): Record<string, string> {
  const out: Record<string, string> = { l: "", c: "", r: "" };
  if (!s) return out;
  let cur = "c";
  let i = 0;
  while (i < s.length) {
    if (s[i] === "&" && /[LCR]/.test(s[i + 1] ?? "")) { cur = s[i + 1].toLowerCase(); i += 2; continue; }
    out[cur] += s[i++];
  }
  return out;
}
function hfPart(s: string | undefined, which: string): string { return hfParts(s)[which]; }
function setHfPart(s: string | undefined, which: string, v: string): string | undefined {
  const p = hfParts(s);
  p[which] = v;
  const out = (p.l ? `&L${p.l}` : "") + (p.c ? `&C${p.c}` : "") + (p.r ? `&R${p.r}` : "");
  return out || undefined;
}

// ---- Window --------------------------------------------------------------------------

class WindowObj extends Obj {
  readonly typeName = "Window";
  constructor(readonly app: ExcelApp) { super(); }
  private get ws(): Worksheet { return this.app.activeSheet; }
  protected member(k: string): Got {
    const v = this.ws.view;
    switch (k) {
      case "displaygridlines": return v.showGridLines;
      case "displayheadings": return v.showHeaders !== false;
      case "freezepanes": return v.frozenRows > 0 || v.frozenCols > 0;
      case "splitrow": return v.frozenRows;
      case "splitcolumn": return v.frozenCols;
      case "zoom": return v.zoom;
      case "scrollrow": return parseRange(v.topLeftCell ?? "A1")?.r1 ?? 1;
      case "scrollcolumn": return parseRange(v.topLeftCell ?? "A1")?.c1 ?? 1;
      case "activesheet": return this.app.wrapSheet(this.ws);
      case "activecell": return this.app.get("activecell", []);
      case "selectedsheets": return new SimpleCollection("Sheets", [this.app.wrapSheet(this.ws)]);
      case "view": return XL.xlnormalview;
      case "windowstate": return XL.xlmaximized;
      case "caption": return this.ws.workbook.fileName;
      case "displayworkbooktabs": case "displayhorizontalscrollbar": case "displayverticalscrollbar": case "visible": return true;
      case "displayzeros": return true;
      case "activate": case "smallscroll": case "largescroll": return undefined;
    }
    return NOPE;
  }
  protected assign(k: string, _a: Args, val: Value): boolean {
    const ws = this.ws;
    const v = ws.view;
    switch (k) {
      case "displaygridlines": v.showGridLines = toBool(val); break;
      case "displayheadings": v.showHeaders = toBool(val) ? undefined : false; break;
      case "freezepanes":
        if (toBool(val)) {
          const sel = this.app.selectionOf(ws);
          const top = parseRange(v.topLeftCell ?? "A1") ?? { r1: 1, c1: 1 };
          v.frozenRows = Math.max(0, sel.r1 - (top.r1 ?? 1));
          v.frozenCols = Math.max(0, sel.c1 - (top.c1 ?? 1));
        } else { v.frozenRows = 0; v.frozenCols = 0; }
        break;
      case "splitrow": v.frozenRows = toLong(val); break;
      case "splitcolumn": v.frozenCols = toLong(val); break;
      case "zoom": v.zoom = typeof val === "boolean" ? 100 : toLong(val); break;
      case "scrollrow": { const t = parseRange(v.topLeftCell ?? "A1")!; v.topLeftCell = formatRange({ r1: toLong(val), c1: t.c1, r2: toLong(val), c2: t.c1 }); break; }
      case "scrollcolumn": { const t = parseRange(v.topLeftCell ?? "A1")!; v.topLeftCell = formatRange({ r1: t.r1, c1: toLong(val), r2: t.r1, c2: toLong(val) }); break; }
      case "view": case "windowstate": case "caption": case "displayworkbooktabs": case "displayhorizontalscrollbar": case "displayverticalscrollbar": case "displayzeros": case "visible": case "split": break;
      default: return false;
    }
    ws.workbook.markDirty(ws);
    return true;
  }
}

// ---- Names ---------------------------------------------------------------------------

class NamesObj extends Obj {
  readonly typeName = "Names";
  constructor(readonly app: ExcelApp, readonly wb: Workbook) { super(); }
  protected member(k: string, a: Args): Got {
    switch (k) {
      case "count": return this.wb.names.length;
      case "": case "item": {
        const v = a.val(0);
        const n = typeof v === "string" ? this.wb.findName(v) : this.wb.names[toLong(v) - 1];
        if (!n) throw new VbaError(1004);
        return this.app.wrapName(n);
      }
      case "add": {
        const name = toStr(a.val(0, "name"));
        const ref = a.at(1, "refersto");
        const s = ref instanceof RangeObj ? `${quoteSheet(ref.ws.name)}!${ref.address()}` : toStr(deref(ref));
        return this.app.wrapName(this.app.addName(name, s, this.wb));
      }
    }
    return NOPE;
  }
  *enumerate(): Iterable<Value> { for (const n of this.wb.names) yield this.app.wrapName(n); }
}

class NameObj extends Obj {
  readonly typeName = "Name";
  constructor(readonly app: ExcelApp, readonly n: DefinedName) { super(); }
  protected member(k: string): Got {
    switch (k) {
      case "name": return this.n.name;
      case "": case "refersto": case "value": return "=" + this.n.ref;
      case "referstorange": { const r = this.app.nameToRange(this.n); if (!r) throw new VbaError(1004); return r; }
      case "visible": return !this.n.hidden;
      case "comment": return this.n.comment ?? "";
      case "delete": {
        for (const wb of this.app.workbooks) { const i = wb.names.indexOf(this.n); if (i >= 0) wb.names.splice(i, 1); }
        return undefined;
      }
    }
    return NOPE;
  }
  protected assign(k: string, _a: Args, v: Value): boolean {
    switch (k) {
      case "refersto": case "value": case "": this.n.ref = toStr(v).replace(/^=/, ""); return true;
      case "name": this.n.name = toStr(v); return true;
      case "visible": this.n.hidden = !toBool(v) || undefined; return true;
      case "comment": this.n.comment = toStr(v); return true;
    }
    return false;
  }
}

// ---- Shapes & Buttons ---------------------------------------------------------------------

class ShapesObj extends Obj {
  readonly typeName: string = "Shapes";
  constructor(readonly s: SheetObj, readonly onlyButtons = false) { super(); }
  protected list(): Shape[] { return this.s.ws.shapes.filter((x) => !this.onlyButtons || x.kind === "button"); }
  protected find(v: Value): Shape {
    v = deref(v);
    const list = this.list();
    const sh = typeof v === "string" ? list.find((x) => x.name.toLowerCase() === v.toLowerCase()) : list[toLong(v) - 1];
    if (!sh) throw new VbaError(typeof v === "string" ? 1004 : 9, "The item with the specified name wasn't found.");
    return sh;
  }
  protected wrap(sh: Shape): ShapeObj { return new ShapeObj(this.s, sh); }
  protected member(k: string, a: Args): Got {
    const ws = this.s.ws;
    switch (k) {
      case "count": return this.list().length;
      case "": case "item": return this.wrap(this.find(a.val(0)));
      case "range": return this.wrap(this.find(a.val(0)));
      case "addshape": case "addtextbox": case "addlabel": {
        const base = k === "addshape" ? 0 : 1;
        const kind = k === "addshape" ? SHAPE_GEOMETRY[toLong(a.val(0, "type"))] ?? "rect" : "rect";
        const id = ws.newShapeId();
        const sh: Shape = {
          id, name: `${k === "addshape" ? (kind === "roundRect" ? "Rounded Rectangle" : kind === "rect" ? "Rectangle" : "AutoShape") : "TextBox"} ${id}`,
          kind, left: toNumber(a.val(1 - base + base, "left")), top: toNumber(a.val(2, "top")), width: toNumber(a.val(3, "width")), height: toNumber(a.val(4, "height")),
          fill: k === "addshape" ? "4472C4" : "FFFFFF", line: k === "addshape" ? "2F528F" : undefined, fontColor: k === "addshape" ? "FFFFFF" : "000000", hAlign: k === "addshape" ? "center" : "left", vAlign: k === "addshape" ? "middle" : "top",
        };
        ws.shapes.push(sh);
        ws.workbook.markDirty(ws);
        return this.wrap(sh);
      }
    }
    return NOPE;
  }
  *enumerate(): Iterable<Value> { for (const sh of [...this.list()]) yield this.wrap(sh); }
}

class ButtonsObj extends ShapesObj {
  readonly typeName: string = "Buttons";
  constructor(s: SheetObj) { super(s, true); }
  protected wrap(sh: Shape): ShapeObj { return new ShapeObj(this.s, sh, true); }
  protected member(k: string, a: Args): Got {
    const ws = this.s.ws;
    switch (k) {
      case "add": {
        const id = ws.newShapeId();
        const sh: Shape = { id, name: `Button ${id}`, kind: "button", left: toNumber(a.val(0, "left")), top: toNumber(a.val(1, "top")), width: toNumber(a.val(2, "width")), height: toNumber(a.val(3, "height")), text: `Button ${id}`, hAlign: "center", vAlign: "middle" };
        ws.shapes.push(sh);
        ws.workbook.markDirty(ws);
        return this.wrap(sh);
      }
      case "delete": ws.shapes = ws.shapes.filter((x) => x.kind !== "button"); return undefined;
    }
    return super.member(k, a);
  }
}

class ShapeObj extends Obj {
  get typeName(): string { return this.isButton ? "Button" : "Shape"; }
  constructor(readonly s: SheetObj, readonly sh: Shape, readonly isButton = false) { super(); }
  private dirty(): void { this.s.ws.workbook.markDirty(this.s.ws); }
  protected member(k: string): Got {
    const sh = this.sh;
    switch (k) {
      case "name": return sh.name;
      case "left": return sh.left;
      case "top": return sh.top;
      case "width": return sh.width;
      case "height": return sh.height;
      case "visible": return sh.visible === false ? 0 : -1;
      case "onaction": return sh.macro ?? "";
      case "caption": case "text": return sh.text ?? "";
      case "placement": return sh.placement ?? XL.xlmoveandsize;
      case "printobject": return true;
      case "type": return sh.kind === "button" ? 8 : 1;
      case "id": return sh.id;
      case "delete": this.s.ws.shapes = this.s.ws.shapes.filter((x) => x !== sh); this.dirty(); return undefined;
      case "select": case "bringtofront": case "zorder": return undefined;
      case "textframe": case "textframe2": case "characters": return new TextFrameObj(this);
      case "fill": return new FillFormat(this, "fill");
      case "line": return new FillFormat(this, "line");
      case "font": return new ShapeFont(this);
      case "topleftcell": {
        let r = 1, y = 0; while (y + this.s.ws.rowHeight(r) <= sh.top && r < 100000) { y += this.s.ws.rowHeight(r); r++; }
        let c = 1, x = 0; while (x + this.s.ws.colLeft(c + 1) - this.s.ws.colLeft(c) <= sh.left - x && c < 16384) { x = this.s.ws.colLeft(c + 1); c++; }
        return new RangeObj(this.s.app, this.s.ws, [{ r1: r, c1: c, r2: r, c2: c }]);
      }
      case "parent": return this.s;
      case "autoshapetype": return 1;
      case "rotation": return 0;
    }
    return NOPE;
  }
  protected assign(k: string, _a: Args, v: Value): boolean {
    const sh = this.sh;
    switch (k) {
      case "name": sh.name = toStr(v); break;
      case "left": sh.left = toNumber(v); break;
      case "top": sh.top = toNumber(v); break;
      case "width": sh.width = toNumber(v); break;
      case "height": sh.height = toNumber(v); break;
      case "visible": sh.visible = typeof v === "boolean" ? v : toLong(v) !== 0; break;
      case "onaction": sh.macro = toStr(v).replace(/^'[^']*'!/, "") || undefined; break;
      case "caption": case "text": sh.text = toStr(v); break;
      case "placement": sh.placement = toLong(v); break;
      case "printobject": case "locked": case "rotation": case "lockaspectratio": case "shadow": break;
      default: return false;
    }
    this.dirty();
    return true;
  }
}

class TextFrameObj extends Obj {
  readonly typeName = "TextFrame";
  constructor(readonly shape: ShapeObj) { super(); }
  protected member(k: string): Got {
    const sh = this.shape.sh;
    switch (k) {
      case "characters": case "textrange": return this;
      case "text": case "caption": return sh.text ?? "";
      case "font": return new ShapeFont(this.shape);
      case "horizontalalignment": return sh.hAlign === "left" ? XL.xlleft : sh.hAlign === "right" ? XL.xlright : XL.xlcenter;
      case "verticalalignment": return sh.vAlign === "top" ? XL.xltop : sh.vAlign === "bottom" ? XL.xlbottom : XL.xlcenter;
      case "hastext": return !!sh.text;
      case "paragraphformat": return this;
      case "count": return (sh.text ?? "").length;
    }
    return NOPE;
  }
  protected assign(k: string, _a: Args, v: Value): boolean {
    const sh = this.shape.sh;
    switch (k) {
      case "text": case "caption": sh.text = toStr(v); break;
      case "horizontalalignment": case "alignment": { const n = toLong(v); sh.hAlign = n === XL.xlleft || n === 1 && k === "alignment" ? "left" : n === XL.xlright || n === 3 && k === "alignment" ? "right" : "center"; break; }
      case "verticalalignment": case "verticalanchor": { const n = toLong(v); sh.vAlign = n === XL.xltop || n === 1 && k === "verticalanchor" ? "top" : n === XL.xlbottom || n === 4 && k === "verticalanchor" ? "bottom" : "middle"; break; }
      case "marginleft": case "marginright": case "margintop": case "marginbottom": case "wordwrap": case "autosize": case "orientation": case "autoshapetype": break;
      default: return false;
    }
    this.shape.s.ws.workbook.markDirty(this.shape.s.ws);
    return true;
  }
}

class ShapeFont extends Obj {
  readonly typeName = "Font";
  constructor(readonly shape: ShapeObj) { super(); }
  protected member(k: string): Got {
    const sh = this.shape.sh;
    switch (k) {
      case "bold": return !!sh.fontBold;
      case "size": return sh.fontSize ?? 11;
      case "name": return sh.fontName ?? "Calibri";
      case "color": return colorToVba({ rgb: sh.fontColor ?? "000000" });
      case "fill": return new FontFill(this.shape);
      case "italic": return false;
    }
    return NOPE;
  }
  protected assign(k: string, _a: Args, v: Value): boolean {
    const sh = this.shape.sh;
    switch (k) {
      case "bold": sh.fontBold = toBool(v) || undefined; break;
      case "size": sh.fontSize = toNumber(v); break;
      case "name": sh.fontName = toStr(v); break;
      case "color": sh.fontColor = colorFromVba(toLong(v)).rgb!.slice(2); break;
      case "italic": case "underline": case "colorindex": break;
      default: return false;
    }
    this.shape.s.ws.workbook.markDirty(this.shape.s.ws);
    return true;
  }
}

class FontFill extends Obj {
  readonly typeName = "FillFormat";
  constructor(readonly shape: ShapeObj) { super(); }
  protected member(k: string): Got {
    if (k === "forecolor") return new ColorFormat(() => this.shape.sh.fontColor, (c) => { this.shape.sh.fontColor = c; });
    if (k === "visible") return -1;
    return NOPE;
  }
  protected assign(k: string): boolean { return k === "visible" || k === "solid"; }
}

class FillFormat extends Obj {
  readonly typeName = "FillFormat";
  constructor(readonly shape: ShapeObj, readonly which: "fill" | "line") { super(); }
  private get key(): "fill" | "line" { return this.which; }
  protected member(k: string): Got {
    const sh = this.shape.sh;
    switch (k) {
      case "forecolor": return new ColorFormat(() => sh[this.key], (c) => { sh[this.key] = c; this.shape.s.ws.workbook.markDirty(this.shape.s.ws); });
      case "backcolor": return new ColorFormat(() => sh[this.key], () => undefined);
      case "visible": return sh[this.key] ? -1 : 0;
      case "weight": return sh.lineWeight ?? 0.75;
      case "transparency": return 0;
      case "solid": return undefined;
    }
    return NOPE;
  }
  protected assign(k: string, _a: Args, v: Value): boolean {
    const sh = this.shape.sh;
    switch (k) {
      case "visible": {
        const on = typeof v === "boolean" ? v : toLong(v) !== 0;
        if (!on) sh[this.key] = undefined;
        else if (!sh[this.key]) sh[this.key] = this.key === "fill" ? "4472C4" : "2F528F";
        break;
      }
      case "weight": sh.lineWeight = toNumber(v); break;
      case "transparency": case "dashstyle": case "style": break;
      default: return false;
    }
    this.shape.s.ws.workbook.markDirty(this.shape.s.ws);
    return true;
  }
}

class ColorFormat extends Obj {
  readonly typeName = "ColorFormat";
  constructor(readonly read: () => string | undefined, readonly write: (rgb: string) => void) { super(); }
  protected member(k: string): Got {
    if (k === "rgb" || k === "") return colorToVba({ rgb: this.read() ?? "000000" });
    if (k === "objectthemecolor" || k === "schemecolor" || k === "tintandshade" || k === "brightness") return 0;
    return NOPE;
  }
  protected assign(k: string, _a: Args, v: Value): boolean {
    if (k === "rgb" || k === "") { this.write(colorFromVba(toLong(v)).rgb!.slice(2)); return true; }
    return ["objectthemecolor", "schemecolor", "tintandshade", "brightness"].includes(k);
  }
}

export { cellToVba, VbDate, contains };
