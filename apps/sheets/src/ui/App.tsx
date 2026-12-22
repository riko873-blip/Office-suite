import { useCallback, useEffect, useMemo, useRef, useState, type ReactNode } from "react";
import {
  AppShell, Dialog, PhoneButton, PhoneCmd, PhoneGrid, PhoneGroup, PhoneIconBtn, PhoneIconRow, PhoneShell,
  Ribbon, RibbonButton, RibbonGroup, useIsPhone, type PhoneMenuItem,
} from "@office/ui";
import {
  Workbook, WorkbookSession, cellKey, cellText, clearRange, formatRange, keyCol, keyRow, parseRange,
  pointsToWidth, setDynamic, shiftAxis, shiftFormula, vbaToCell, writeXlsx, MAX_COLS, MAX_ROWS,
  type Cell, type MacroResult, type RangeRef, type Shape, type Style, type Worksheet,
} from "@office/sheets";
import { Grid, editTextOf, expandMerges, type EditState, type GridHandle } from "../grid/Grid";
import { buildGeometry, PT_TO_PX } from "../grid/geometry";
import type { SelectionState } from "../grid/paint";
import { makeServices } from "../host";
import { FUNCTION_NAMES } from "./functions";
import { confirmDiscard, isTauri, openPath, pickAndOpen, saveBytes, startupFile } from "./files";

const ACCENT = "#1a7f4b";

interface Doc {
  session: WorkbookSession;
  name: string;
  path: string | null;
  dirty: boolean;
  macrosEnabled: boolean;
}

interface UndoEntry {
  ws: Worksheet;
  cells: Map<number, Cell | undefined>;
  sel: SelectionState;
}

interface Clip {
  ws: Worksheet;
  area: RangeRef;
  cells: Map<number, Cell>;
  text: string;
  cut: boolean;
}

const NUMBER_FORMATS: { label: string; fmt: string }[] = [
  { label: "General", fmt: "General" },
  { label: "Number", fmt: "#,##0.00" },
  { label: "Currency", fmt: '"$"#,##0.00' },
  { label: "Accounting", fmt: '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)' },
  { label: "Short date", fmt: "m/d/yyyy" },
  { label: "Long date", fmt: "dddd, mmmm d, yyyy" },
  { label: "Time", fmt: "h:mm:ss AM/PM" },
  { label: "Percentage", fmt: "0.00%" },
  { label: "Fraction", fmt: "# ?/?" },
  { label: "Scientific", fmt: "0.00E+00" },
  { label: "Text", fmt: "@" },
];

const SWATCHES = ["FFFFFF", "000000", "E7E6E6", "44546A", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47", "FF0000", "FFFF00", "C6EFCE", "FFC7CE", "FFEB9C", "DDEBF7"];

function blankDoc(services: ReturnType<typeof makeServices>): Doc {
  const wb = new Workbook();
  wb.fileName = "Book1.xlsx";
  wb.addSheet("Sheet1");
  return { session: new WorkbookSession(wb, services), name: "Book1.xlsx", path: null, dirty: false, macrosEnabled: false };
}

function selectionOf(doc: Doc, ws: Worksheet): SelectionState {
  const areas = doc.session.app.selection.get(ws) ?? (ws.view.selection ?? "").split(/\s+/).map((s) => parseRange(s)).filter((x): x is RangeRef => !!x);
  const ac = parseRange(ws.view.activeCell ?? "") ?? (areas[0] ? { r1: areas[0].r1, c1: areas[0].c1 } : { r1: 1, c1: 1 });
  return { areas: areas.length ? areas : [{ r1: ac.r1, c1: ac.c1, r2: ac.r1, c2: ac.c1 }], active: { row: ac.r1, col: ac.c1 } };
}

const trustKey = (name: string) => `sheets.trust.${name.toLowerCase()}`;

/** Cells of a range that exist (bounded so whole-column selections stay cheap). */
function* cellsIn(ws: Worksheet, a: RangeRef): Generator<[number, number]> {
  const n = (a.r2 - a.r1 + 1) * (a.c2 - a.c1 + 1);
  if (n <= 50_000) {
    for (let r = a.r1; r <= a.r2; r++) for (let c = a.c1; c <= a.c2; c++) yield [r, c];
    return;
  }
  for (const k of [...ws.cells.keys()]) {
    const r = keyRow(k), c = keyCol(k);
    if (r >= a.r1 && r <= a.r2 && c >= a.c1 && c <= a.c2) yield [r, c];
  }
}

export function App() {
  const phone = useIsPhone();
  const [status, setStatus] = useState<string | false>(false);
  const pdfJobs = useRef<{ sheets: Worksheet[]; path: string }[]>([]);
  const services = useMemo(
    () => makeServices({ setStatus: (t) => setStatus(t), queuePdf: (sheets, path) => pdfJobs.current.push({ sheets, path }) }),
    [],
  );
  const [doc, setDoc] = useState<Doc>(() => blankDoc(services));
  const [version, setVersion] = useState(0);
  // Every repaint first brings formula results up to date (a no-op when nothing changed).
  const bump = useCallback(() => {
    docRef.current?.session.workbook.recalc();
    setVersion((v) => v + 1);
  }, []);
  const wb = doc.session.workbook;
  const ws = wb.sheets[wb.activeSheet] ?? wb.sheets[0];
  const [sel, setSelState] = useState<SelectionState>(() => selectionOf(doc, ws));
  const [edit, setEdit] = useState<EditState | null>(null);
  const [dialog, setDialog] = useState<ReactNode>(null);
  const [macroBar, setMacroBar] = useState(false);
  const [busy, setBusy] = useState<string | null>(null);
  const undo = useRef<UndoEntry[]>([]);
  const redo = useRef<UndoEntry[]>([]);
  const clip = useRef<Clip | null>(null);
  const grid = useRef<GridHandle>(null);
  const docRef = useRef(doc);
  docRef.current = doc;
  const selRef = useRef(sel);
  selRef.current = sel;
  const editRef = useRef(edit);
  editRef.current = edit;
  const zoom = (ws.view.zoom || 100) / 100;

  // Keep the workbook's dirty flag in sync with edits from macros or the UI.
  useEffect(() => {
    wb.onChange = () => {
      if (!docRef.current.dirty) setDoc((d) => ({ ...d, dirty: true }));
    };
    return () => { wb.onChange = undefined; };
  }, [wb]);

  // Title bar
  useEffect(() => {
    document.title = `${doc.name}${doc.dirty ? " •" : ""} - Sheets`;
  }, [doc.name, doc.dirty]);

  // Re-read the selection when the sheet changes or a macro ran.
  useEffect(() => {
    setSelState(selectionOf(doc, ws));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [ws, doc.session]);

  // ---- selection ---------------------------------------------------------------------

  const setSel = useCallback((s: SelectionState, fireEvent = true) => {
    const d = docRef.current;
    const sheet = d.session.workbook.sheets[d.session.workbook.activeSheet];
    d.session.app.selection.set(sheet, s.areas.map((a) => ({ ...a })));
    sheet.view.activeCell = formatRange({ r1: s.active.row, c1: s.active.col, r2: s.active.row, c2: s.active.col });
    sheet.view.selection = s.areas.map((a) => formatRange(a)).join(" ");
    setSelState(s);
    if (fireEvent && d.macrosEnabled) {
      const r = d.session.fireSheetEvent(sheet, "SelectionChange", s.areas);
      if (r) afterMacro(r, "Worksheet_SelectionChange");
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  const moveActive = (dr: number, dc: number, extend = false, jump = false) => {
    const s = selRef.current;
    const geom = buildGeometryCached(ws);
    if (extend) {
      const last = s.areas[s.areas.length - 1];
      // Extend the far corner of the last area away from the active cell.
      let farR = last.r1 === s.active.row ? last.r2 : last.r1;
      let farC = last.c1 === s.active.col ? last.c2 : last.c1;
      if (jump) { [farR, farC] = jumpEdge(ws, farR, farC, dr, dc); }
      else { farR = clamp(farR + dr, 1, MAX_ROWS); farC = clamp(farC + dc, 1, MAX_COLS); }
      const a = expandMerges(geom, { r1: Math.min(s.active.row, farR), c1: Math.min(s.active.col, farC), r2: Math.max(s.active.row, farR), c2: Math.max(s.active.col, farC) });
      setSel({ areas: [a], active: s.active });
      grid.current?.ensureVisible(farR, farC);
      return;
    }
    let row = s.active.row, col = s.active.col;
    if (jump) [row, col] = jumpEdge(ws, row, col, dr, dc);
    else {
      // Step over merged areas and hidden rows/columns.
      const m = geom.mergeAt.get(cellKey(row, col));
      if (m) { if (dr > 0) row = m.r2; if (dc > 0) col = m.c2; if (dr < 0) row = m.r1; if (dc < 0) col = m.c1; }
      do { row = clamp(row + dr, 1, MAX_ROWS); } while (dr && geom.rows.size(row) === 0 && row > 1 && row < MAX_ROWS);
      do { col = clamp(col + dc, 1, MAX_COLS); } while (dc && geom.cols.size(col) === 0 && col > 1 && col < MAX_COLS);
    }
    const a = expandMerges(geom, { r1: row, c1: col, r2: row, c2: col });
    setSel({ areas: [a], active: { row: a.r1, col: a.c1 } });
    grid.current?.ensureVisible(row, col);
  };

  /** Enter/Tab inside a multi-cell selection cycle within it, like Excel. */
  const advance = (dir: "down" | "up" | "right" | "left") => {
    const s = selRef.current;
    const a = s.areas[s.areas.length - 1];
    const multi = s.areas.length === 1 && (a.r1 !== a.r2 || a.c1 !== a.c2) && (a.r2 - a.r1) * (a.c2 - a.c1) < 1e6;
    if (!multi) return moveActive(dir === "down" ? 1 : dir === "up" ? -1 : 0, dir === "right" ? 1 : dir === "left" ? -1 : 0);
    let { row, col } = s.active;
    if (dir === "down") { row++; if (row > a.r2) { row = a.r1; col = col >= a.c2 ? a.c1 : col + 1; } }
    else if (dir === "up") { row--; if (row < a.r1) { row = a.r2; col = col <= a.c1 ? a.c2 : col - 1; } }
    else if (dir === "right") { col++; if (col > a.c2) { col = a.c1; row = row >= a.r2 ? a.r1 : row + 1; } }
    else { col--; if (col < a.c1) { col = a.c2; row = row <= a.r1 ? a.r2 : row - 1; } }
    setSel({ areas: s.areas, active: { row, col } });
    grid.current?.ensureVisible(row, col);
  };

  // ---- undo --------------------------------------------------------------------------

  const snapshot = (sheet: Worksheet, areas: RangeRef[]): UndoEntry => {
    const cells = new Map<number, Cell | undefined>();
    for (const a of areas) for (const [r, c] of cellsIn(sheet, a)) {
      const k = cellKey(r, c);
      if (!cells.has(k)) { const cell = sheet.cells.get(k); cells.set(k, cell ? structuredClone(cell) : undefined); }
    }
    return { ws: sheet, cells, sel: selRef.current };
  };
  const pushUndo = (e: UndoEntry) => {
    undo.current.push(e);
    if (undo.current.length > 100) undo.current.shift();
    redo.current = [];
  };
  const restore = (e: UndoEntry, into: UndoEntry[]) => {
    const back: UndoEntry = { ws: e.ws, cells: new Map(), sel: selRef.current };
    for (const [k, c] of e.cells) {
      const cur = e.ws.cells.get(k);
      back.cells.set(k, cur ? structuredClone(cur) : undefined);
      if (c) e.ws.cells.set(k, structuredClone(c));
      else e.ws.cells.delete(k);
    }
    into.push(back);
    e.ws.workbook.markDirty(e.ws);
    const i = wb.sheets.indexOf(e.ws);
    if (i >= 0) wb.activeSheet = i;
    setSel(e.sel, false);
    bump();
  };
  const doUndo = () => { const e = undo.current.pop(); if (e) restore(e, redo.current); };
  const doRedo = () => { const e = redo.current.pop(); if (e) restore(e, undo.current); };

  // ---- macros ------------------------------------------------------------------------

  const showError = (title: string, message: string) =>
    setDialog(
      <Dialog title={title} onClose={() => setDialog(null)} actions={[{ label: "OK", primary: true, onClick: () => setDialog(null) }]}>
        <div className="msg">{message}</div>
      </Dialog>,
    );

  function afterMacro(r: MacroResult, name: string) {
    const d = docRef.current;
    const book = d.session.workbook;
    // Macros may have switched sheets, selected ranges or scrolled.
    if (!book.sheets[book.activeSheet] || book.sheets[book.activeSheet].state !== "visible") {
      const vis = book.sheets.findIndex((s) => s.state === "visible");
      book.activeSheet = Math.max(0, vis);
    }
    const sheet = book.sheets[book.activeSheet];
    setSelState(selectionOf(d, sheet));
    undo.current = [];
    redo.current = [];
    bump();
    if (!r.ok && r.error) {
      showError("Macro error", `Run-time error '${r.error.number}':\n\n${r.error.message}\n\n(in ${name})`);
    }
    const jobs = pdfJobs.current.splice(0);
    if (jobs.length) void runPdfJobs(jobs);
  }

  const runPdfJobs = async (jobs: { sheets: Worksheet[]; path: string }[]) => {
    const { exportPdf } = await import("./pdf");
    for (const j of jobs) {
      try {
        await exportPdf(j.sheets, j.path);
      } catch (e) {
        showError("PDF export", `Couldn't create ${j.path}: ${e instanceof Error ? e.message : String(e)}`);
      }
    }
  };

  const runMacro = (name: string, caller?: string) => {
    const d = docRef.current;
    if (!d.macrosEnabled) {
      setMacroBar(true);
      showError("Macros are disabled", "Enable macros for this workbook first (the bar above the sheet).");
      return;
    }
    commitEdit("none");
    setBusy(`Running ${name}…`);
    // Let the "Running" status paint before the macro takes over the thread.
    setTimeout(() => {
      const r = d.session.run(name, [], caller);
      setBusy(null);
      setStatus(d.session.app.statusBarText);
      afterMacro(r, name);
    }, 30);
  };

  const onShape = (shape: Shape) => {
    if (shape.macro) runMacro(shape.macro, shape.name);
  };

  const enableMacros = (always: boolean) => {
    const d = docRef.current;
    if (always) localStorage.setItem(trustKey(d.name), "1");
    setMacroBar(false);
    setDoc({ ...d, macrosEnabled: true });
    docRef.current = { ...d, macrosEnabled: true };
    const r = d.session.fireOpen();
    if (r) afterMacro(r, "Workbook_Open");
  };

  const openMacros = () => {
    const list = doc.session.macros();
    setDialog(<MacrosDialog list={list} onClose={() => setDialog(null)} onRun={(n) => { setDialog(null); runMacro(n); }} enabled={doc.macrosEnabled} />);
  };

  // ---- editing ----------------------------------------------------------------------

  const commitEdit = (move: "down" | "up" | "right" | "left" | "none") => {
    const e = editRef.current;
    if (!e) return;
    setEdit(null);
    editRef.current = null;
    const d = docRef.current;
    const sheet = d.session.workbook.sheets[d.session.workbook.activeSheet];
    const before = editTextOf(sheet, e.row, e.col);
    if (e.text !== before) {
      const target = { r1: e.row, c1: e.col, r2: e.row, c2: e.col };
      pushUndo(snapshot(sheet, [target]));
      vbaToCell(sheet, e.row, e.col, e.text);
      // Typed formulas are dynamic-array formulas, as in Excel 365.
      if (e.text.startsWith("=")) setDynamic(sheet, e.row, e.col);
      sheet.compact?.();
      bump();
      if (d.macrosEnabled) {
        const r = d.session.fireSheetEvent(sheet, "Change", [target]);
        if (r) afterMacro(r, "Worksheet_Change");
      }
    }
    if (move !== "none") advance(move);
    grid.current?.focus();
  };

  const clearSelection = () => {
    const s = selRef.current;
    pushUndo(snapshot(ws, s.areas));
    for (const a of s.areas) for (const [r, c] of cellsIn(ws, a)) {
      const cell = ws.getCell(r, c);
      if (cell) { cell.v = undefined; cell.f = undefined; cell.rich = undefined; }
    }
    ws.compact?.();
    wb.markDirty(ws);
    bump();
    if (doc.macrosEnabled) {
      const r = doc.session.fireSheetEvent(ws, "Change", s.areas);
      if (r) afterMacro(r, "Worksheet_Change");
    }
  };

  // ---- formatting -------------------------------------------------------------------

  const activeStyle: Style = wb.styles.get(ws.styleAt(sel.active.row, sel.active.col));

  const applyStyle = (fn: (s: Style) => Style) => {
    const s = selRef.current;
    pushUndo(snapshot(ws, s.areas));
    for (const a of s.areas) {
      const whole = a.r1 === 1 && a.r2 === MAX_ROWS;
      const wholeRow = a.c1 === 1 && a.c2 === MAX_COLS;
      if (whole && !wholeRow) for (let c = a.c1; c <= Math.min(a.c2, a.c1 + 1000); c++) { const ci = ws.cols.get(c) ?? {}; ci.style = wb.styles.derive(ci.style ?? 0, fn); ws.cols.set(c, ci); }
      if (wholeRow && !whole) for (let r = a.r1; r <= Math.min(a.r2, a.r1 + 5000); r++) { const ri = ws.rows.get(r) ?? {}; ri.style = wb.styles.derive(ri.style ?? 0, fn); ws.rows.set(r, ri); }
      for (const [r, c] of cellsIn(ws, a)) {
        const cell = ws.ensureCell(r, c);
        cell.s = wb.styles.derive(cell.s, fn);
      }
    }
    wb.markDirty(ws);
    bump();
  };

  const toggleFont = (key: "bold" | "italic" | "strike") => {
    const on = !activeStyle.font[key];
    applyStyle((s) => ({ ...s, font: { ...s.font, [key]: on || undefined } }));
  };
  const toggleUnderline = () => {
    const on = !activeStyle.font.underline;
    applyStyle((s) => ({ ...s, font: { ...s.font, underline: on ? "single" : undefined } }));
  };
  const setAlign = (h: "left" | "center" | "right") => {
    const cur = activeStyle.alignment.horizontal;
    applyStyle((s) => ({ ...s, alignment: { ...s.alignment, horizontal: cur === h ? undefined : h } }));
  };
  const toggleWrap = () => {
    const on = !activeStyle.alignment.wrapText;
    applyStyle((s) => ({ ...s, alignment: { ...s.alignment, wrapText: on || undefined } }));
  };
  const setFill = (hex: string | null) =>
    applyStyle((s) => ({ ...s, fill: hex ? { pattern: "solid", fg: { rgb: "FF" + hex }, bg: { indexed: 64 } } : { pattern: "none" } }));
  const setFontColor = (hex: string | null) => applyStyle((s) => ({ ...s, font: { ...s.font, color: hex ? { rgb: "FF" + hex } : undefined } }));
  const setFontSize = (size: number) => applyStyle((s) => ({ ...s, font: { ...s.font, size } }));
  const setNumFmt = (fmt: string) => applyStyle((s) => ({ ...s, numFmt: fmt }));
  const setBorders = (kind: "all" | "outline" | "none" | "bottom") => {
    const s = selRef.current;
    pushUndo(snapshot(ws, s.areas));
    const edge = { style: "thin" as const };
    for (const a of s.areas) for (const [r, c] of cellsIn(ws, a)) {
      const cell = ws.ensureCell(r, c);
      cell.s = wb.styles.derive(cell.s, (st) => {
        const b = kind === "none" ? {} : { ...st.border };
        if (kind === "all") Object.assign(b, { left: edge, right: edge, top: edge, bottom: edge });
        if (kind === "outline") { if (r === a.r1) b.top = edge; if (r === a.r2) b.bottom = edge; if (c === a.c1) b.left = edge; if (c === a.c2) b.right = edge; }
        if (kind === "bottom" && r === a.r2) b.bottom = edge;
        return { ...st, border: b };
      });
    }
    wb.markDirty(ws);
    bump();
  };
  const toggleMerge = () => {
    const a = selRef.current.areas[selRef.current.areas.length - 1];
    const existing = ws.merges.findIndex((m) => m.r1 === a.r1 && m.c1 === a.c1 && m.r2 === a.r2 && m.c2 === a.c2);
    if (existing >= 0) ws.merges.splice(existing, 1);
    else if (a.r1 !== a.r2 || a.c1 !== a.c2) {
      ws.merges = ws.merges.filter((m) => m.r2 < a.r1 || m.r1 > a.r2 || m.c2 < a.c1 || m.c1 > a.c2);
      ws.merges.push({ ...a });
      const cell = ws.ensureCell(a.r1, a.c1);
      cell.s = wb.styles.derive(cell.s, (s) => ({ ...s, alignment: { ...s.alignment, horizontal: "center" } }));
    }
    undo.current = [];
    wb.markDirty(ws);
    bump();
  };

  const insertFunction = () =>
    setDialog(
      <FunctionPicker
        onClose={() => setDialog(null)}
        onPick={(name) => {
          setDialog(null);
          const e = editRef.current;
          const a = selRef.current.active;
          const base = e ? e.text : "=";
          setEdit({ row: e?.row ?? a.row, col: e?.col ?? a.col, text: `${base === "" ? "=" : base}${name}(`, where: phone ? "bar" : "cell" });
        }}
      />,
    );

  /** Σ AutoSum: sum the numbers above (or to the left of) the active cell. */
  const autoSum = () => {
    const { row, col } = selRef.current.active;
    const isNum = (r: number, c: number) => typeof ws.getCell(r, c)?.v === "number";
    let r1 = row - 1;
    while (r1 >= 1 && !isNum(r1, col) && row - r1 < 3) r1--;
    let ref = "";
    if (r1 >= 1 && isNum(r1, col)) {
      let top = r1;
      while (top > 1 && isNum(top - 1, col)) top--;
      ref = formatRange({ r1: top, c1: col, r2: r1, c2: col });
    } else if (col > 1 && isNum(row, col - 1)) {
      let left = col - 1;
      while (left > 1 && isNum(row, left - 1)) left--;
      ref = formatRange({ r1: row, c1: left, r2: row, c2: col - 1 });
    }
    setEdit({ row, col, text: `=SUM(${ref})`, where: "cell" });
  };

  const insertDelete = (axis: "row" | "col", del: boolean) => {
    const a = selRef.current.areas[selRef.current.areas.length - 1];
    const at = axis === "row" ? a.r1 : a.c1;
    const count = axis === "row" ? a.r2 - a.r1 + 1 : a.c2 - a.c1 + 1;
    if (count > 10000) return;
    shiftAxis(ws, axis, at, del ? -count : count);
    undo.current = [];
    wb.markDirty(ws);
    grid.current?.refresh();
    bump();
  };

  const resize = (kind: "col" | "row", index: number, px: number) => {
    const s = selRef.current;
    // Resizing one of several selected whole columns/rows resizes them all.
    const targets = new Set<number>([index]);
    for (const a of s.areas) {
      if (kind === "col" && a.r1 === 1 && a.r2 === MAX_ROWS && index >= a.c1 && index <= a.c2) for (let c = a.c1; c <= Math.min(a.c2, a.c1 + 500); c++) targets.add(c);
      if (kind === "row" && a.c1 === 1 && a.c2 === MAX_COLS && index >= a.r1 && index <= a.r2) for (let r = a.r1; r <= Math.min(a.r2, a.r1 + 5000); r++) targets.add(r);
    }
    for (const i of targets) {
      if (kind === "col") {
        const ci = ws.cols.get(i) ?? {};
        ci.width = pointsToWidth(px / PT_TO_PX);
        ci.customWidth = true;
        ci.hidden = px <= 0 || undefined;
        ws.cols.set(i, ci);
      } else {
        const ri = ws.rows.get(i) ?? {};
        ri.height = Math.round((px / PT_TO_PX) * 4) / 4;
        ri.customHeight = true;
        ri.hidden = px <= 0 || undefined;
        ws.rows.set(i, ri);
      }
    }
    wb.markDirty(ws);
    bump();
  };

  const toggleFreeze = () => {
    const v = ws.view;
    if (v.frozenRows || v.frozenCols) { v.frozenRows = 0; v.frozenCols = 0; }
    else {
      const tl = parseRange(v.topLeftCell ?? "A1") ?? { r1: 1, c1: 1 };
      v.frozenRows = Math.max(0, sel.active.row - 1);
      v.frozenCols = Math.max(0, sel.active.col - 1);
      if (tl.r1 > 1 || tl.c1 > 1) v.topLeftCell = undefined;
    }
    wb.markDirty(ws);
    bump();
  };

  const setZoom = (pct: number) => {
    ws.view.zoom = clamp(Math.round(pct), 25, 400);
    bump();
  };

  // ---- clipboard ---------------------------------------------------------------------

  const copy = (cut: boolean): string => {
    const s = selRef.current;
    const a = s.areas[s.areas.length - 1];
    const used = ws.usedRange();
    const area = used ? { r1: a.r1, c1: a.c1, r2: Math.min(a.r2, Math.max(used.r2, a.r1)), c2: Math.min(a.c2, Math.max(used.c2, a.c1)) } : a;
    const lines: string[] = [];
    const cells = new Map<number, Cell>();
    for (let r = area.r1; r <= area.r2; r++) {
      const row: string[] = [];
      for (let c = area.c1; c <= area.c2; c++) {
        const t = cellText(ws, r, c);
        row.push(/[\t\n"]/.test(t) ? `"${t.replace(/"/g, '""')}"` : t);
        const cell = ws.getCell(r, c);
        if (cell) cells.set(cellKey(r - area.r1, c - area.c1 + 1), structuredClone(cell));
      }
      lines.push(row.join("\t"));
    }
    const text = lines.join("\r\n");
    clip.current = { ws, area, cells, text, cut };
    return text;
  };

  const paste = (text: string | null) => {
    const s = selRef.current;
    const at = { row: s.active.row, col: s.active.col };
    const c = clip.current;
    const norm = (t: string) => t.replace(/\r\n/g, "\n").replace(/\n$/, "");
    if (c && (text === null || norm(text) === norm(c.text))) {
      const h = c.area.r2 - c.area.r1, w = c.area.c2 - c.area.c1;
      const target = { r1: at.row, c1: at.col, r2: at.row + h, c2: at.col + w };
      const areas = c.cut ? [target, c.area] : [target];
      const u = snapshot(ws, [target]);
      if (c.cut) for (const [k, v] of snapshot(c.ws, [c.area]).cells) u.cells.set(k, v);
      pushUndo(u);
      const sameBook = c.ws.workbook === wb;
      if (c.cut) clearRange(c.ws, c.area, { contents: true, formats: true });
      for (let r = 0; r <= h; r++) for (let cc = 0; cc <= w; cc++) {
        const src = c.cells.get(cellKey(r, cc + 1));
        const k = cellKey(at.row + r, at.col + cc);
        if (src) {
          const copy = { ...structuredClone(src), s: sameBook ? src.s : 0 };
          // Copied formulas move their relative references; cut formulas don't.
          if (copy.f && !c.cut) copy.f = shiftFormula(copy.f, at.row - c.area.r1, at.col - c.area.c1);
          if (copy.fa) copy.fa = formatRange({ r1: at.row + r, c1: at.col + cc, r2: at.row + r, c2: at.col + cc });
          ws.cells.set(k, copy);
        }
        else ws.cells.delete(k);
      }
      if (c.cut) clip.current = null;
      wb.markDirty(ws);
      setSel({ areas: [target], active: at }, false);
      bump();
      if (doc.macrosEnabled) { const r = doc.session.fireSheetEvent(ws, "Change", areas); if (r) afterMacro(r, "Worksheet_Change"); }
      return;
    }
    if (!text) return;
    const rows = parseTsv(text);
    const h = rows.length - 1, w = Math.max(...rows.map((r) => r.length)) - 1;
    const target = { r1: at.row, c1: at.col, r2: at.row + h, c2: at.col + w };
    pushUndo(snapshot(ws, [target]));
    rows.forEach((row, r) => row.forEach((v, cc) => vbaToCell(ws, at.row + r, at.col + cc, v)));
    setSel({ areas: [target], active: at }, false);
    bump();
    if (doc.macrosEnabled) { const r = doc.session.fireSheetEvent(ws, "Change", [target]); if (r) afterMacro(r, "Worksheet_Change"); }
  };

  useEffect(() => {
    const onCopy = (e: ClipboardEvent) => {
      if (editRef.current || !(document.activeElement as HTMLElement | null)?.classList.contains("grid-keysink")) return;
      e.clipboardData?.setData("text/plain", copy(e.type === "cut"));
      e.preventDefault();
    };
    const onPaste = (e: ClipboardEvent) => {
      if (editRef.current || !(document.activeElement as HTMLElement | null)?.classList.contains("grid-keysink")) return;
      e.preventDefault();
      paste(e.clipboardData?.getData("text/plain") ?? null);
    };
    document.addEventListener("copy", onCopy);
    document.addEventListener("cut", onCopy);
    document.addEventListener("paste", onPaste);
    return () => {
      document.removeEventListener("copy", onCopy);
      document.removeEventListener("cut", onCopy);
      document.removeEventListener("paste", onPaste);
    };
  });

  const copyButton = async (cut: boolean) => {
    const t = copy(cut);
    try { await navigator.clipboard.writeText(t); } catch { /* internal clipboard still works */ }
  };
  const pasteButton = async () => {
    let t: string | null = null;
    try { t = await navigator.clipboard.readText(); } catch { /* use the internal clipboard */ }
    paste(t);
  };

  // ---- keyboard ----------------------------------------------------------------------

  const onKey = (e: KeyboardEvent): boolean => {
    const ctrl = e.ctrlKey || e.metaKey;
    const k = e.key;
    const dirs: Record<string, [number, number]> = { ArrowDown: [1, 0], ArrowUp: [-1, 0], ArrowRight: [0, 1], ArrowLeft: [0, -1] };
    if (dirs[k]) { moveActive(dirs[k][0], dirs[k][1], e.shiftKey, ctrl); return true; }
    if (k === "Enter") { advance(e.shiftKey ? "up" : "down"); return true; }
    if (k === "Tab") { advance(e.shiftKey ? "left" : "right"); return true; }
    if (k === "PageDown" || k === "PageUp") { moveActive(k === "PageDown" ? 25 : -25, 0, e.shiftKey); return true; }
    if (k === "Home") { if (ctrl) setSel({ areas: [{ r1: 1, c1: 1, r2: 1, c2: 1 }], active: { row: 1, col: 1 } }); else moveActive(0, 1 - sel.active.col); grid.current?.ensureVisible(ctrl ? 1 : sel.active.row, 1); return true; }
    if (k === "Delete" || k === "Backspace") {
      if (k === "Backspace") { setEdit({ row: sel.active.row, col: sel.active.col, text: "", where: "cell" }); return true; }
      clearSelection();
      return true;
    }
    if (k === "F2") { setEdit({ row: sel.active.row, col: sel.active.col, text: editTextOf(ws, sel.active.row, sel.active.col), where: "cell" }); return true; }
    if (ctrl) {
      switch (k.toLowerCase()) {
        case "z": doUndo(); return true;
        case "y": doRedo(); return true;
        case "s": void save(e.shiftKey); return true;
        case "o": void open(); return true;
        case "n": void newBook(); return true;
        case "b": toggleFont("bold"); return true;
        case "i": toggleFont("italic"); return true;
        case "u": toggleUnderline(); return true;
        case "a": setSel({ areas: [{ r1: 1, c1: 1, r2: MAX_ROWS, c2: MAX_COLS }], active: sel.active }); return true;
        case "pagedown": switchSheet(1); return true;
        case "pageup": switchSheet(-1); return true;
        case "c": case "x": case "v": return false; // native copy/cut/paste events
      }
      if (k === "F8" || (e.altKey && k === "F8")) { openMacros(); return true; }
    }
    if (e.altKey && k === "F8") { openMacros(); return true; }
    if (k === "Escape" && clip.current?.cut) { clip.current = null; return true; }
    return false;
  };

  // ---- files -------------------------------------------------------------------------

  const loadBytes = (bytes: Uint8Array, name: string, path: string | null) => {
    try {
      const session = WorkbookSession.open(bytes, name, services);
      if (path) session.workbook.filePath = path;
      const hasMacros = !!session.runtime;
      const trusted = hasMacros && localStorage.getItem(trustKey(name)) === "1";
      const d: Doc = { session, name, path, dirty: false, macrosEnabled: false };
      docRef.current = d;
      setDoc(d);
      undo.current = [];
      redo.current = [];
      clip.current = null;
      setEdit(null);
      setStatus(false);
      setMacroBar(hasMacros && !trusted);
      if (session.loadError) showError("Macros", `This workbook's macros couldn't be read: ${session.loadError}`);
      bump();
      if (trusted) setTimeout(() => enableMacros(false), 0);
    } catch (e) {
      showError("Couldn't open the file", `${name}: ${e instanceof Error ? e.message : String(e)}`);
    }
  };

  const confirmIfDirty = async () => !docRef.current.dirty || (await confirmDiscard(docRef.current.name));

  const open = async () => {
    if (!(await confirmIfDirty())) return;
    try {
      const f = await pickAndOpen();
      if (f) loadBytes(f.bytes, f.name, f.path);
    } catch (e) {
      showError("Couldn't open the file", e instanceof Error ? e.message : String(e));
    }
  };

  const newBook = async () => {
    if (!(await confirmIfDirty())) return;
    const d = blankDoc(services);
    docRef.current = d;
    setDoc(d);
    setMacroBar(false);
    undo.current = [];
    bump();
  };

  const save = async (saveAs = false) => {
    commitEdit("none");
    const d = docRef.current;
    if (d.macrosEnabled && d.session.fireBeforeSave()) return;
    const macroEnabled = !!d.session.workbook.vbaProject;
    try {
      const bytes = writeXlsx(d.session.workbook, { macroEnabled });
      let name = d.name;
      if (macroEnabled && /\.xlsx$/i.test(name)) name = name.replace(/\.xlsx$/i, ".xlsm");
      const path = await saveBytes(bytes, saveAs ? null : d.path, name, macroEnabled);
      if (path === false) return;
      const newName = path ? (path.split(/[\\/]/).pop() ?? name) : name;
      const nd = { ...d, path: path ?? d.path, name: /^content:/i.test(path ?? "") ? d.name : newName, dirty: false };
      d.session.workbook.fileName = nd.name;
      if (path) d.session.workbook.filePath = path;
      docRef.current = nd;
      setDoc(nd);
      setStatus(`Saved ${nd.name}`);
      setTimeout(() => setStatus((s) => (s === `Saved ${nd.name}` ? false : s)), 3000);
    } catch (e) {
      showError("Couldn't save", e instanceof Error ? e.message : String(e));
    }
  };

  // Open a file passed on the command line (double-clicked in Explorer).
  useEffect(() => {
    void (async () => {
      try {
        const p = await startupFile();
        if (p) { const f = await openPath(p); loadBytes(f.bytes, f.name, f.path); }
      } catch (e) {
        showError("Couldn't open the file", e instanceof Error ? e.message : String(e));
      }
    })();
    // Dev/test hook: open a workbook from a URL (?open=/path.xlsm).
    const q = new URLSearchParams(location.search).get("open");
    if (q && !isTauri) void fetch(q).then((r) => r.arrayBuffer()).then((b) => loadBytes(new Uint8Array(b), q.split("/").pop()!, null));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // Warn before closing with unsaved changes (browser/dev); Tauri closes the window directly.
  useEffect(() => {
    const f = (e: BeforeUnloadEvent) => { if (docRef.current.dirty) e.preventDefault(); };
    window.addEventListener("beforeunload", f);
    return () => window.removeEventListener("beforeunload", f);
  }, []);

  // ---- sheets ------------------------------------------------------------------------

  const visibleSheets = wb.sheets.map((s, i) => ({ s, i })).filter((x) => x.s.state === "visible");

  const activateSheet = (i: number) => {
    if (i === wb.activeSheet) return;
    commitEdit("none");
    const from = ws;
    wb.activeSheet = i;
    bump();
    if (doc.macrosEnabled) {
      const r1 = doc.session.fireSheetEvent(from, "Deactivate");
      const r2 = doc.session.fireSheetEvent(wb.sheets[i], "Activate");
      const r = r1 && !r1.ok ? r1 : r2;
      if (r) afterMacro(r, "Worksheet_Activate");
    }
  };
  const switchSheet = (delta: number) => {
    const pos = visibleSheets.findIndex((x) => x.i === wb.activeSheet);
    const next = visibleSheets[clamp(pos + delta, 0, visibleSheets.length - 1)];
    if (next) activateSheet(next.i);
  };
  const addSheet = () => {
    let n = wb.sheets.length + 1;
    while (wb.sheet(`Sheet${n}`)) n++;
    wb.addSheet(`Sheet${n}`, wb.activeSheet + 1);
    wb.activeSheet = wb.activeSheet + 1;
    wb.markDirty(wb.sheets[wb.activeSheet]);
    bump();
  };
  const renameSheet = (i: number) => {
    const cur = wb.sheets[i].name;
    const name = window.prompt("Rename sheet", cur);
    if (!name || name === cur) return;
    if (/[\\/?*[\]:]/.test(name) || name.length > 31) return showError("Rename sheet", "Sheet names can't contain \\ / ? * [ ] : and must be 31 characters or fewer.");
    if (wb.sheet(name)) return showError("Rename sheet", `There's already a sheet named '${name}'.`);
    wb.sheets[i].name = name;
    wb.markDirty(wb.sheets[i]);
    bump();
  };

  // ---- status ------------------------------------------------------------------------

  const stats = useMemo(() => {
    let sum = 0, count = 0, nums = 0;
    const seen = new Set<number>();
    for (const a of sel.areas) {
      if (a.r1 === a.r2 && a.c1 === a.c2 && sel.areas.length === 1) return null;
      for (const [r, c] of cellsIn(ws, a)) {
        const k = cellKey(r, c);
        if (seen.has(k)) continue;
        seen.add(k);
        const v = ws.cells.get(k)?.v;
        if (v === undefined || v === "") continue;
        count++;
        if (typeof v === "number") { sum += v; nums++; }
      }
    }
    if (count < 2 && nums < 1) return null;
    return { sum, count, avg: nums ? sum / nums : 0, nums };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [sel, ws, version]);

  // ---- render ------------------------------------------------------------------------

  const barText = edit ? edit.text : editTextOf(ws, sel.active.row, sel.active.col);
  const nameBox = (() => {
    const a = sel.areas[sel.areas.length - 1];
    const single = a.r1 === a.r2 && a.c1 === a.c2;
    return single ? formatRange({ r1: sel.active.row, c1: sel.active.col, r2: sel.active.row, c2: sel.active.col }) : formatRange(a);
  })();

  const goTo = (text: string) => {
    const r = parseRange(text.trim());
    const name = !r ? wb.findName(text.trim(), wb.activeSheet) : undefined;
    const target = r ?? (name ? parseRange(name.ref.split("!").pop() ?? "") : undefined);
    if (!target) return;
    setSel({ areas: [target], active: { row: target.r1, col: target.c1 } });
    grid.current?.ensureVisible(target.r1, target.c1);
    grid.current?.focus();
  };

  const formulaBar = (
    <div className="fbar">
      <input className="fbar-name" defaultValue={nameBox} key={nameBox} onKeyDown={(e) => { if (e.key === "Enter") goTo(e.currentTarget.value); }} aria-label="Name box" />
      <span className="fbar-fx">fx</span>
      <input
        className="fbar-input"
        data-formula-bar="1"
        value={barText}
        aria-label="Formula bar"
        onFocus={() => { if (!edit) setEdit({ row: sel.active.row, col: sel.active.col, text: barText, where: "bar" }); }}
        onChange={(e) => setEdit({ row: sel.active.row, col: sel.active.col, ...(edit ?? {}), text: e.target.value, where: "bar" })}
        onKeyDown={(e) => {
          if (e.key === "Enter") { e.preventDefault(); commitEdit("down"); }
          else if (e.key === "Tab") { e.preventDefault(); commitEdit("right"); }
          else if (e.key === "Escape") { setEdit(null); grid.current?.focus(); }
        }}
      />
    </div>
  );

  const sheetTabs = (
    <div className="tabs">
      <div className="tabs-scroll">
        {visibleSheets.map(({ s, i }) => (
          <button
            key={i}
            className={"tab" + (i === wb.activeSheet ? " active" : "")}
            style={s.tabColor ? { borderBottomColor: `#${s.tabColor.slice(-6)}` } : undefined}
            onClick={() => activateSheet(i)}
            onDoubleClick={() => renameSheet(i)}
          >
            {s.name}
          </button>
        ))}
      </div>
      <button className="tab add" onClick={addSheet} aria-label="New sheet" title="New sheet">+</button>
    </div>
  );

  const macroBanner = macroBar && (
    <div className="macrobar">
      <span><b>Macros are disabled.</b> This workbook contains macros. Only enable them if you trust where the file came from.</span>
      <button onClick={() => enableMacros(false)}>Enable macros</button>
      <button onClick={() => enableMacros(true)}>Always for this file</button>
      <button className="x" onClick={() => setMacroBar(false)} aria-label="Close">×</button>
    </div>
  );

  const gridEl = (
    <Grid
      ref={grid}
      ws={ws}
      version={version}
      zoom={zoom}
      phone={phone}
      selection={sel}
      onSelect={(s) => setSel(s)}
      edit={edit}
      onEditChange={setEdit}
      onCommit={commitEdit}
      onShape={onShape}
      onResize={resize}
      onKey={onKey}
    />
  );

  const fmtSelect = (
    <select className="os-select" value={NUMBER_FORMATS.find((f) => f.fmt === activeStyle.numFmt)?.fmt ?? ""} onChange={(e) => setNumFmt(e.target.value)} title="Number format">
      {!NUMBER_FORMATS.some((f) => f.fmt === activeStyle.numFmt) && <option value="">Custom</option>}
      {NUMBER_FORMATS.map((f) => <option key={f.label} value={f.fmt}>{f.label}</option>)}
    </select>
  );
  const sizeSelect = (
    <select className="os-select" value={activeStyle.font.size} onChange={(e) => setFontSize(Number(e.target.value))} title="Font size">
      {[8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72].concat([activeStyle.font.size]).filter((v, i, a) => a.indexOf(v) === i).sort((a, b) => a - b).map((s) => <option key={s} value={s}>{s}</option>)}
    </select>
  );
  const fillRgb = activeStyle.fill.pattern === "solid" ? activeStyle.fill.fg?.rgb?.slice(-6) : undefined;

  const fileMenu: PhoneMenuItem[] = [
    { icon: "📄", label: "New", onClick: () => void newBook() },
    { icon: "📂", label: "Open…", onClick: () => void open() },
    { icon: "💾", label: "Save", onClick: () => void save() },
    { icon: "📝", label: "Save as…", onClick: () => void save(true) },
  ];

  if (phone) {
    const tabs = [
      {
        id: "home", label: "Home", content: (
          <>
            <PhoneGroup>
              <PhoneIconRow>
                <PhoneIconBtn icon={<b>B</b>} label="Bold" active={!!activeStyle.font.bold} onClick={() => toggleFont("bold")} />
                <PhoneIconBtn icon={<i>I</i>} label="Italic" active={!!activeStyle.font.italic} onClick={() => toggleFont("italic")} />
                <PhoneIconBtn icon={<u>U</u>} label="Underline" active={!!activeStyle.font.underline} onClick={toggleUnderline} />
                <PhoneIconBtn icon={<s>S</s>} label="Strikethrough" active={!!activeStyle.font.strike} onClick={() => toggleFont("strike")} />
              </PhoneIconRow>
              <PhoneIconRow>
                <PhoneIconBtn icon="⇤" label="Align left" active={activeStyle.alignment.horizontal === "left"} onClick={() => setAlign("left")} />
                <PhoneIconBtn icon="≡" label="Center" active={activeStyle.alignment.horizontal === "center"} onClick={() => setAlign("center")} />
                <PhoneIconBtn icon="⇥" label="Align right" active={activeStyle.alignment.horizontal === "right"} onClick={() => setAlign("right")} />
                <PhoneIconBtn icon="↵" label="Wrap text" active={!!activeStyle.alignment.wrapText} onClick={toggleWrap} />
              </PhoneIconRow>
            </PhoneGroup>
            <PhoneGroup title="Fill colour">
              <div className="swatches">{SWATCHES.map((c) => <button key={c} className={"swatch" + (fillRgb === c ? " on" : "")} style={{ background: `#${c}` }} onClick={() => setFill(c === "FFFFFF" ? null : c)} aria-label={`Fill ${c}`} />)}</div>
            </PhoneGroup>
            <PhoneGroup title="Font colour">
              <div className="swatches">{SWATCHES.map((c) => <button key={c} className="swatch" style={{ background: `#${c}` }} onClick={() => setFontColor(c === "000000" ? null : c)} aria-label={`Font ${c}`} />)}</div>
            </PhoneGroup>
            <PhoneGroup>
              <PhoneCmd icon="⎘" label="Copy" onClick={() => void copyButton(false)} />
              <PhoneCmd icon="✂" label="Cut" onClick={() => void copyButton(true)} />
              <PhoneCmd icon="📋" label="Paste" onClick={() => void pasteButton()} />
            </PhoneGroup>
            <PhoneGroup>
              <PhoneCmd icon="🔢" label="Number format" detail={fmtSelect} onClick={() => {}} />
              <PhoneCmd icon="A" label="Font size" detail={sizeSelect} onClick={() => {}} />
              <PhoneCmd icon="⊞" label="All borders" onClick={() => setBorders("all")} />
              <PhoneCmd icon="▭" label="Outside borders" onClick={() => setBorders("outline")} />
              <PhoneCmd icon="⊟" label="No borders" onClick={() => setBorders("none")} />
              <PhoneCmd icon="⇔" label="Merge & center" onClick={toggleMerge} />
              <PhoneCmd icon="Σ" label="AutoSum" onClick={autoSum} />
              <PhoneCmd icon="ƒx" label="Insert function" onClick={insertFunction} />
              <PhoneCmd icon="⌫" label="Clear contents" onClick={clearSelection} />
            </PhoneGroup>
          </>
        ),
      },
      {
        id: "insert", label: "Insert", content: (
          <PhoneGroup>
            <PhoneCmd icon="↧" label="Insert rows" onClick={() => insertDelete("row", false)} />
            <PhoneCmd icon="↦" label="Insert columns" onClick={() => insertDelete("col", false)} />
            <PhoneCmd icon="✕" label="Delete rows" onClick={() => insertDelete("row", true)} />
            <PhoneCmd icon="✕" label="Delete columns" onClick={() => insertDelete("col", true)} />
            <PhoneCmd icon="＋" label="New sheet" onClick={addSheet} />
          </PhoneGroup>
        ),
      },
      {
        id: "view", label: "View", content: (
          <PhoneGroup>
            <PhoneCmd icon="❄" label={ws.view.frozenRows || ws.view.frozenCols ? "Unfreeze panes" : "Freeze panes"} onClick={toggleFreeze} />
            <PhoneCmd icon="#" label="Gridlines" active={ws.view.showGridLines} onClick={() => { ws.view.showGridLines = !ws.view.showGridLines; bump(); }} />
            <PhoneCmd icon="🔍" label="Zoom in" detail={`${Math.round(zoom * 100)}%`} onClick={() => setZoom(zoom * 100 + 10)} />
            <PhoneCmd icon="🔎" label="Zoom out" onClick={() => setZoom(zoom * 100 - 10)} />
          </PhoneGroup>
        ),
      },
      {
        id: "macros", label: "Macros", content: (
          <PhoneGroup>
            {!doc.macrosEnabled && doc.session.runtime && <PhoneCmd icon="✔" label="Enable macros" onClick={() => enableMacros(false)} />}
            {doc.session.macros().map((m) => (
              <PhoneCmd key={`${m.module}.${m.name}`} icon="▶" label={m.name} detail={m.module} disabled={!doc.macrosEnabled} onClick={() => runMacro(`${m.module}.${m.name}`)} />
            ))}
            {!doc.session.runtime && <div className="muted pad">This workbook has no macros.</div>}
          </PhoneGroup>
        ),
      },
    ];
    return (
      <PhoneShell
        appName="Sheets"
        docName={doc.name}
        dirty={doc.dirty}
        accentColor={ACCENT}
        menu={fileMenu}
        actions={
          <>
            <button className="os-phone-iconbtn" aria-label="Undo" onClick={doUndo}>↶</button>
            <button className="os-phone-iconbtn" aria-label="Redo" onClick={doRedo}>↷</button>
          </>
        }
        tabs={tabs}
        topStrip={<>{macroBanner}{formulaBar}</>}
        bottomStrip={<>{busy && <div className="busy">{busy}</div>}{sheetTabs}</>}
        toolbar={
          <>
            <PhoneButton icon={<b>B</b>} label="Bold" active={!!activeStyle.font.bold} onClick={() => toggleFont("bold")} />
            <PhoneButton icon="🎨" label="Fill" onClick={() => setFill(fillRgb === "FFFF00" ? null : "FFFF00")} />
            <PhoneButton icon="✎" label="Edit" onClick={() => setEdit({ row: sel.active.row, col: sel.active.col, text: editTextOf(ws, sel.active.row, sel.active.col), where: "cell" })} />
            <PhoneButton icon="▶" label="Macros" onClick={openMacros} />
          </>
        }
      >
        {gridEl}
        {dialog}
      </PhoneShell>
    );
  }

  const ribbon = (
    <Ribbon
      onFile={() => setDialog(<FileDialog items={fileMenu} onClose={() => setDialog(null)} />)}
      tabs={[
        {
          id: "home", label: "Home", content: (
            <>
              <RibbonGroup label="Clipboard">
                <RibbonButton large icon="📋" label="Paste" onClick={() => void pasteButton()} />
                <RibbonButton icon="✂" label="Cut" onClick={() => void copyButton(true)} />
                <RibbonButton icon="⎘" label="Copy" onClick={() => void copyButton(false)} />
              </RibbonGroup>
              <RibbonGroup label="Font">
                {sizeSelect}
                <RibbonButton iconOnly icon={<b>B</b>} label="Bold (Ctrl+B)" pressed={!!activeStyle.font.bold} onClick={() => toggleFont("bold")} />
                <RibbonButton iconOnly icon={<i>I</i>} label="Italic (Ctrl+I)" pressed={!!activeStyle.font.italic} onClick={() => toggleFont("italic")} />
                <RibbonButton iconOnly icon={<u>U</u>} label="Underline (Ctrl+U)" pressed={!!activeStyle.font.underline} onClick={toggleUnderline} />
                <ColorPick label="Fill colour" icon="🪣" onPick={setFill} />
                <ColorPick label="Font colour" icon={<span style={{ borderBottom: "3px solid #c00" }}>A</span>} onPick={setFontColor} />
                <RibbonButton iconOnly icon="⊞" label="All borders" onClick={() => setBorders("all")} />
                <RibbonButton iconOnly icon="▭" label="Outside borders" onClick={() => setBorders("outline")} />
                <RibbonButton iconOnly icon="⊟" label="No borders" onClick={() => setBorders("none")} />
              </RibbonGroup>
              <RibbonGroup label="Alignment">
                <RibbonButton iconOnly icon="⇤" label="Align left" pressed={activeStyle.alignment.horizontal === "left"} onClick={() => setAlign("left")} />
                <RibbonButton iconOnly icon="≡" label="Center" pressed={activeStyle.alignment.horizontal === "center"} onClick={() => setAlign("center")} />
                <RibbonButton iconOnly icon="⇥" label="Align right" pressed={activeStyle.alignment.horizontal === "right"} onClick={() => setAlign("right")} />
                <RibbonButton icon="↵" label="Wrap text" pressed={!!activeStyle.alignment.wrapText} onClick={toggleWrap} />
                <RibbonButton icon="⇔" label="Merge & center" onClick={toggleMerge} />
              </RibbonGroup>
              <RibbonGroup label="Number">{fmtSelect}</RibbonGroup>
              <RibbonGroup label="Cells">
                <RibbonButton icon="↧" label="Insert rows" onClick={() => insertDelete("row", false)} />
                <RibbonButton icon="↦" label="Insert columns" onClick={() => insertDelete("col", false)} />
                <RibbonButton icon="✕" label="Delete rows" onClick={() => insertDelete("row", true)} />
                <RibbonButton icon="✕" label="Delete columns" onClick={() => insertDelete("col", true)} />
              </RibbonGroup>
              <RibbonGroup label="Editing">
                <RibbonButton icon="↶" label="Undo" onClick={doUndo} disabled={!undo.current.length} />
                <RibbonButton icon="↷" label="Redo" onClick={doRedo} disabled={!redo.current.length} />
                <RibbonButton icon="Σ" label="AutoSum" onClick={autoSum} />
                <RibbonButton icon="ƒx" label="Insert function" onClick={insertFunction} />
                <RibbonButton icon="⌫" label="Clear" onClick={clearSelection} />
              </RibbonGroup>
            </>
          ),
        },
        {
          id: "view", label: "View", content: (
            <>
              <RibbonGroup label="Window">
                <RibbonButton large icon="❄" label={ws.view.frozenRows || ws.view.frozenCols ? "Unfreeze panes" : "Freeze panes"} onClick={toggleFreeze} />
              </RibbonGroup>
              <RibbonGroup label="Show">
                <RibbonButton icon="#" label="Gridlines" pressed={ws.view.showGridLines} onClick={() => { ws.view.showGridLines = !ws.view.showGridLines; bump(); }} />
                <RibbonButton icon="A1" label="Headings" pressed={ws.view.showHeaders !== false} onClick={() => { ws.view.showHeaders = ws.view.showHeaders === false ? undefined : false; bump(); }} />
              </RibbonGroup>
              <RibbonGroup label="Zoom">
                <RibbonButton icon="−" label="Zoom out" onClick={() => setZoom(zoom * 100 - 10)} />
                <RibbonButton icon="100" label="100%" onClick={() => setZoom(100)} />
                <RibbonButton icon="+" label="Zoom in" onClick={() => setZoom(zoom * 100 + 10)} />
              </RibbonGroup>
            </>
          ),
        },
        {
          id: "dev", label: "Developer", content: (
            <RibbonGroup label="Code">
              <RibbonButton large icon="▶" label="Macros" onClick={openMacros} />
              {!doc.macrosEnabled && doc.session.runtime && <RibbonButton large icon="✔" label="Enable macros" onClick={() => enableMacros(false)} />}
            </RibbonGroup>
          ),
        },
      ]}
    />
  );

  return (
    <div className="sheets-desktop" style={{ "--accent": ACCENT } as React.CSSProperties}>
      <AppShell
        appName="Sheets"
        docName={doc.name}
        dirty={doc.dirty}
        ribbon={ribbon}
        status={
          <>
            <span className="status-text">{busy ?? (status || (doc.macrosEnabled ? "Ready · macros on" : "Ready"))}</span>
            <span className="spacer" />
            {stats && (
              <span className="stats">
                {stats.nums > 0 && <>Average: {fmtNum(stats.avg)}&nbsp;&nbsp;</>}Count: {stats.count}{stats.nums > 0 && <>&nbsp;&nbsp;Sum: {fmtNum(stats.sum)}</>}
              </span>
            )}
            <span className="zoom">
              <button onClick={() => setZoom(zoom * 100 - 10)} aria-label="Zoom out">−</button>
              <input type="range" min={25} max={400} value={Math.round(zoom * 100)} onChange={(e) => setZoom(Number(e.target.value))} aria-label="Zoom" />
              <button onClick={() => setZoom(zoom * 100 + 10)} aria-label="Zoom in">+</button>
              <span className="zoom-pct">{Math.round(zoom * 100)}%</span>
            </span>
          </>
        }
      >
        <div className="sheet-area">
          {macroBanner}
          {formulaBar}
          {gridEl}
          {sheetTabs}
        </div>
      </AppShell>
      {dialog}
    </div>
  );
}

// ---- small components -------------------------------------------------------------------

function MacrosDialog({ list, onRun, onClose, enabled }: { list: { module: string; name: string }[]; onRun(n: string): void; onClose(): void; enabled: boolean }) {
  const [pick, setPick] = useState(list[0] ? `${list[0].module}.${list[0].name}` : "");
  return (
    <Dialog
      title="Macros"
      onClose={onClose}
      actions={[
        { label: "Run", primary: true, onClick: () => pick && onRun(pick) },
        { label: "Cancel", onClick: onClose },
      ]}
    >
      {!enabled && list.length > 0 && <div className="muted">Macros are disabled for this workbook. Running one will ask you to enable them.</div>}
      {list.length === 0 ? (
        <div className="muted">This workbook has no macros.</div>
      ) : (
        <div className="macro-list" role="listbox">
          {list.map((m) => {
            const id = `${m.module}.${m.name}`;
            return (
              <div key={id} role="option" aria-selected={pick === id} className={"macro-item" + (pick === id ? " on" : "")} onClick={() => setPick(id)} onDoubleClick={() => onRun(id)}>
                <span>{m.name}</span>
                <span className="muted">{m.module}</span>
              </div>
            );
          })}
        </div>
      )}
    </Dialog>
  );
}

function FunctionPicker({ onPick, onClose }: { onPick(name: string): void; onClose(): void }) {
  const [q, setQ] = useState("");
  const list = FUNCTION_NAMES.filter((n) => n.includes(q.trim().toUpperCase())).slice(0, 300);
  return (
    <Dialog title="Insert function" onClose={onClose} actions={[{ label: "Cancel", onClick: onClose }]}>
      <input className="os-input fn-search" autoFocus placeholder="Search functions" value={q} onChange={(e) => setQ(e.target.value)} onKeyDown={(e) => { if (e.key === "Enter" && list[0]) onPick(list[0]); }} />
      <div className="macro-list fn-list">
        {list.map((n) => <div key={n} className="macro-item" onClick={() => onPick(n)}>{n}</div>)}
        {list.length === 0 && <div className="muted pad">No function matches.</div>}
      </div>
    </Dialog>
  );
}

function FileDialog({ items, onClose }: { items: PhoneMenuItem[]; onClose(): void }) {
  return (
    <Dialog title="File" onClose={onClose} actions={[{ label: "Close", onClick: onClose }]}>
      <div className="file-list">
        {items.map((m) => (
          <button key={m.label} className="os-btn file-item" onClick={() => { onClose(); m.onClick(); }}>
            <span>{m.icon}</span> {m.label}
          </button>
        ))}
      </div>
    </Dialog>
  );
}

function ColorPick({ label, icon, onPick }: { label: string; icon: ReactNode; onPick(hex: string | null): void }) {
  const [open, setOpen] = useState(false);
  return (
    <span className="colorpick">
      <RibbonButton iconOnly icon={icon} label={label} onClick={() => setOpen((o) => !o)} />
      {open && (
        <div className="colorpop" onMouseLeave={() => setOpen(false)}>
          <button className="os-btn" onClick={() => { setOpen(false); onPick(null); }}>No colour</button>
          <div className="swatches">
            {SWATCHES.map((c) => <button key={c} className="swatch" style={{ background: `#${c}` }} onMouseDown={(e) => e.preventDefault()} onClick={() => { setOpen(false); onPick(c); }} aria-label={c} />)}
          </div>
        </div>
      )}
    </span>
  );
}

// ---- helpers --------------------------------------------------------------------------

function clamp(v: number, lo: number, hi: number): number {
  return Math.max(lo, Math.min(hi, v));
}

function fmtNum(n: number): string {
  return Math.abs(n) >= 1e15 || (Math.abs(n) < 1e-4 && n !== 0) ? n.toExponential(4) : String(+n.toFixed(10));
}

const geomCache = new WeakMap<Worksheet, { at: number; g: ReturnType<typeof buildGeometry> }>();
function buildGeometryCached(ws: Worksheet) {
  const c = geomCache.get(ws);
  const now = Date.now();
  if (c && now - c.at < 300) return c.g;
  const g = buildGeometry(ws);
  geomCache.set(ws, { at: now, g });
  return g;
}

/** Ctrl+Arrow: jump to the edge of the current data region. */
function jumpEdge(ws: Worksheet, row: number, col: number, dr: number, dc: number): [number, number] {
  const has = (r: number, c: number) => { const v = ws.getCell(r, c)?.v; return v !== undefined && v !== ""; };
  const used = ws.usedRange();
  const maxR = Math.max(used?.r2 ?? 1, row), maxC = Math.max(used?.c2 ?? 1, col);
  let r = row, c = col;
  const step = () => { r += dr; c += dc; };
  const inside = () => r >= 1 && c >= 1 && r <= maxR + 1 && c <= maxC + 1;
  const next = () => [r + dr, c + dc] as const;
  const [nr, nc] = next();
  if (has(r, c) && nr >= 1 && nc >= 1 && has(nr, nc)) {
    while (inside()) { const [a, b] = next(); if (a < 1 || b < 1 || !has(a, b)) break; step(); }
  } else {
    step();
    while (inside() && !has(r, c)) step();
    if (!inside()) {
      if (dr > 0) return [MAX_ROWS, col];
      if (dc > 0) return [row, MAX_COLS];
      return [Math.max(1, r), Math.max(1, c)];
    }
  }
  return [clamp(r, 1, MAX_ROWS), clamp(c, 1, MAX_COLS)];
}

function parseTsv(text: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [], field = "", q = false;
  const t = text.replace(/\r\n/g, "\n").replace(/\n$/, "");
  for (let i = 0; i < t.length; i++) {
    const ch = t[i];
    if (q) {
      if (ch === '"' && t[i + 1] === '"') { field += '"'; i++; }
      else if (ch === '"') q = false;
      else field += ch;
    } else if (ch === '"' && field === "") q = true;
    else if (ch === "\t") { row.push(field); field = ""; }
    else if (ch === "\n") { row.push(field); rows.push(row); row = []; field = ""; }
    else field += ch;
  }
  row.push(field);
  rows.push(row);
  return rows;
}
