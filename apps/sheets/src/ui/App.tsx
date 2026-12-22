import { useCallback, useEffect, useMemo, useRef, useState, type ReactNode } from "react";
import {
  AppShell, Dialog, DropMenu, PhoneButton, PhoneCmd, PhoneGrid, PhoneGroup, PhoneIconBtn, PhoneIconRow, PhoneShell,
  Ribbon, RibbonButton, useIsPhone, type MenuAnchor, type MenuEntry, type PhoneMenuItem,
} from "@office/ui";
import {
  Workbook, WorkbookSession, cellKey, cellText, clearRange, formatRange, keyCol, keyRow, parseRange,
  pointsToWidth, quoteSheet, colToLetters, setDynamic, shiftAxis, shiftBlock, shiftFormula, vbaToCell, writeXlsx, MAX_COLS, MAX_ROWS,
  type Cell, type MacroResult, type RangeRef, type Shape, type Style, type Worksheet,
} from "@office/sheets";
import { Grid, autoFitWidth, editTextOf, expandMerges, type EditState, type GridHandle } from "../grid/Grid";
import { buildGeometry, PT_TO_PX } from "../grid/geometry";
import { showFormulas, type SelectionState } from "../grid/paint";
import { makeServices } from "../host";
import { FUNCTION_NAMES } from "./functions";
import { FN_CATEGORIES, MORE_CATEGORIES } from "./fncats";
import { CELL_STYLES, I, cellMenu, commandList, desktopTabs, tabMenu, type Actions, type AggFn, type BorderKind, type ClearKind, type FreezeKind } from "./ribbon";
import { FindDialog, FormatCellsDialog, InfoDialog, InputDialog, ListDialog, NoteDialog, SpellDialog, ZoomDialog, type FindApi } from "./dialogs";
import { Backstage, type BackstagePage } from "./office/Backstage";
import { adjustDecimals, compareForSort, currentRegion, cellMatches, findNext, hasHeader, renameSheetInFormula, replaceIn, toggleAnchor, SHORTCUTS } from "./sheetops";
import { addUserWord, loadSpeller, spellingIssues } from "./spell";
import "./office/office.css";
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

  // After a ribbon or menu command, typing goes back to the sheet (as in Excel).
  useEffect(() => {
    const back = (e: Event) => {
      const t = e.target as HTMLElement;
      if (!t.closest?.(".os-ribbon, .os-menu, .os-qat, .tabs, .viewbtns, .fbar-btn")) return;
      if (t.closest("input, select, textarea")) return;
      setTimeout(() => {
        const a = document.activeElement as HTMLElement | null;
        if (editRef.current || document.querySelector(".os-menu, .os-dialog, .find-pop, .ox-backstage")) return;
        if (a && a.matches("input, select, textarea") && !a.classList.contains("grid-keysink")) return;
        grid.current?.focus();
      }, 0);
    };
    window.addEventListener("click", back, true);
    return () => window.removeEventListener("click", back, true);
  }, []);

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
    lastCmd.current = () => applyStyle(fn);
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

  const insertFunctionNamed = (name: string) => {
    const e = editRef.current;
    const a = selRef.current.active;
    const base = e ? e.text : "=";
    setEdit({ row: e?.row ?? a.row, col: e?.col ?? a.col, text: `${base === "" ? "=" : base}${name}(`, where: "bar" });
    setTimeout(() => { const el = document.querySelector<HTMLInputElement>("[data-formula-bar]"); el?.focus(); el?.setSelectionRange(el.value.length, el.value.length); });
  };

  /** Σ AutoSum: sum (or average, count…) the numbers above or to the left of the active cell. */
  const autoSum = (fn: AggFn = "SUM") => {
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
    setEdit({ row, col, text: `=${fn}(${ref})`, where: "cell" });
  };

  const insertDelete = (axis: "row" | "col", del: boolean) => {
    lastCmd.current = () => insertDelete(axis, del);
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
    ws.view.zoom = clamp(Math.round(pct), 10, 400);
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

  // ---- more Excel shortcuts ------------------------------------------------------------

  const [addMode, setAddMode] = useState(false);
  const lastCmd = useRef<(() => void) | null>(null);
  const repeatLast = () => lastCmd.current?.();

  /** Insert/Delete cells (Ctrl+Shift++ / Ctrl+-): whole rows/columns directly, otherwise ask how to shift. */
  const insertCellsDialog = (del: boolean) => {
    const a = lastArea();
    if (a.c1 === 1 && a.c2 === MAX_COLS) return insertDelete("row", del);
    if (a.r1 === 1 && a.r2 === MAX_ROWS) return insertDelete("col", del);
    const opts = del
      ? [["Shift cells left", "left"], ["Shift cells up", "up"], ["Entire row", "row"], ["Entire column", "col"]]
      : [["Shift cells right", "right"], ["Shift cells down", "down"], ["Entire row", "row"], ["Entire column", "col"]];
    setDialog(<ListDialog title={del ? "Delete" : "Insert"} empty="" items={opts.map((o) => o[0])} onClose={closeDialog} onPick={(i) => {
      const how = opts[i][1];
      if (how === "row" || how === "col") return insertDelete(how, del);
      undo.current = [];
      shiftBlock(ws, a, how as "up" | "down" | "left" | "right");
      wb.calc?.markFull();
      wb.markDirty(ws);
      grid.current?.refresh();
      bump();
    }} />);
  };

  /** Ctrl+F3: name the selected range. */
  const defineName = () => {
    const ref = `${quoteSheet(ws.name)}!${formatRange(lastArea()).replace(/([A-Z]+)(\d+)/g, "$$$1$$$2")}`;
    ask("New Name", `Name for ${ref}:`, "", (name) => {
      wb.names = wb.names.filter((n) => !(n.name.toLowerCase() === name.toLowerCase() && n.localSheet === undefined));
      wb.names.push({ name, ref });
      wb.calc?.markFull();
      wb.markDirty(ws);
      bump();
    }, (v) => (!/^[A-Za-z_\\][A-Za-z0-9_.]*$/.test(v) || /^[A-Za-z]{1,3}\d+$/.test(v) || /^[rRcC]$/.test(v) ? "Names start with a letter or underscore, have no spaces, and can't look like a cell reference." : null));
  };

  /** Shift+F2: add or edit the active cell's note. */
  const editNote = () => {
    const { row, col } = sel.active;
    const k = cellKey(row, col);
    const cur = ws.notes.get(k);
    setDialog(<NoteDialog initial={cur?.text ?? ""} cell={formatRange({ r1: row, c1: col, r2: row, c2: col })} onClose={closeDialog}
      onDelete={cur ? () => { ws.notes.delete(k); wb.markDirty(ws); bump(); } : undefined}
      onOk={(text) => { if (text.trim()) ws.notes.set(k, { text, author: cur?.author }); else ws.notes.delete(k); wb.markDirty(ws); bump(); }} />);
  };
  const deleteNotes = () => {
    for (const a of selRef.current.areas) for (const k of [...ws.notes.keys()]) { const r = keyRow(k), c = keyCol(k); if (r >= a.r1 && r <= a.r2 && c >= a.c1 && c <= a.c2) ws.notes.delete(k); }
    wb.markDirty(ws); bump();
  };

  /** Shift+Alt+Right/Left: group or ungroup the selected rows (or columns). */
  const groupSel = (group: boolean) => {
    const a = lastArea();
    const cols = a.r1 === 1 && a.r2 === MAX_ROWS && !(a.c1 === 1 && a.c2 === MAX_COLS);
    const apply = (axis: "row" | "col") => {
      const [lo, hi] = axis === "row" ? [a.r1, Math.min(a.r2, a.r1 + 20000)] : [a.c1, Math.min(a.c2, a.c1 + 2000)];
      const map = axis === "row" ? ws.rows : ws.cols;
      for (let i = lo; i <= hi; i++) {
        const info = map.get(i) ?? {};
        const lvl = clamp((info.outline ?? 0) + (group ? 1 : -1), 0, 7);
        info.outline = lvl || undefined;
        if (!lvl) info.hidden = undefined;
        map.set(i, info);
      }
      wb.markDirty(ws);
      bump();
      setStatus(`${group ? "Grouped" : "Ungrouped"} ${axis === "row" ? "rows" : "columns"} ${axis === "row" ? `${lo}:${hi}` : `${colToLetters(lo)}:${colToLetters(hi)}`}`);
    };
    if (cols) return apply("col");
    if (a.c1 === 1 && a.c2 === MAX_COLS) return apply("row");
    setDialog(<ListDialog title={group ? "Group" : "Ungroup"} empty="" items={["Rows", "Columns"]} onClose={closeDialog} onPick={(i) => apply(i ? "col" : "row")} />);
  };
  /** Hide or show the grouped rows/columns around the active cell (Data > Outline). */
  const outlineDetail = (show: boolean) => {
    const { row, col } = sel.active;
    const tryAxis = (axis: "row" | "col") => {
      const map = axis === "row" ? ws.rows : ws.cols;
      const at = axis === "row" ? row : col;
      if (!(map.get(at)?.outline ?? 0)) return false;
      let lo = at, hi = at;
      while (lo > 1 && (map.get(lo - 1)?.outline ?? 0) > 0) lo--;
      while ((map.get(hi + 1)?.outline ?? 0) > 0) hi++;
      for (let i = lo; i <= hi; i++) { const info = map.get(i)!; info.hidden = show ? undefined : true; }
      return true;
    };
    if (!tryAxis("row") && !tryAxis("col")) return showError(show ? "Show Detail" : "Hide Detail", "The active cell isn't in a group. Group rows or columns first (Shift+Alt+Right Arrow).");
    wb.markDirty(ws);
    bump();
  };

  /** Shift+F10 / menu key: the right-click menu at the active cell. */
  const openCellMenuAtActive = () => {
    const r = grid.current?.cellRect(sel.active.row, sel.active.col);
    setCtx({ anchor: r ? { x: r.left + r.width / 2, y: r.bottom } : { x: 200, y: 200 }, items: cellMenu(x, "cell") });
  };

  /** F7: check spelling of the text cells on this sheet. */
  const spellCheck = () => {
    setBusy("Loading the dictionary…");
    void loadSpeller().then((sp) => {
      setBusy(null);
      const issues = spellingIssues(ws, sp, sel.active);
      if (!issues.length) return info("Spelling", <div className="msg">The spelling check is complete. Nothing to fix.</div>);
      setDialog(<SpellDialog issues={issues} suggest={(w) => sp.suggest(w)} onAdd={(w) => addUserWord(sp, w)} onClose={closeDialog} onGo={(row, col) => { setSel({ areas: [{ r1: row, c1: col, r2: row, c2: col }], active: { row, col } }); grid.current?.ensureVisible(row, col); }}
        onChange={(row, col, from, to, all) => {
          const targets = all ? issues.filter((i) => i.word === from) : [{ row, col }];
          pushUndo(snapshot(ws, targets.map((t) => ({ r1: t.row, c1: t.col, r2: t.row, c2: t.col }))));
          for (const t of targets) {
            const v = ws.getCell(t.row, t.col)?.v;
            if (typeof v === "string") vbaToCell(ws, t.row, t.col, v.replace(new RegExp(`\\b${from.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}\\b`, "g"), to));
          }
          wb.markDirty(ws);
          bump();
        }} />);
    }).catch((e) => { setBusy(null); showError("Spelling", `The dictionary couldn't be loaded: ${e instanceof Error ? e.message : String(e)}`); });
  };

  /** Key tips: tap Alt, then letters (Alt, H, 0 = Increase Decimal), like Excel. */
  const keySeq = useRef<string | null>(null);
  const altTap = useRef(false);
  useEffect(() => {
    const up = (e: KeyboardEvent) => {
      if (e.key !== "Alt" || !altTap.current) return;
      altTap.current = false;
      const t = e.target as HTMLElement | null;
      if (t && t !== document.body && (t.tagName === "INPUT" || t.tagName === "SELECT") || (t?.tagName === "TEXTAREA" && !t.classList.contains("grid-keysink"))) return;
      e.preventDefault();
      keySeq.current = keySeq.current === null ? "" : null;
      setStatus(keySeq.current === "" ? "Key tips: H Home, N Insert, P Page Layout, M Formulas, A Data, R Review, W View, L Developer, F File" : false);
    };
    const blur = () => { altTap.current = false; };
    const down = (e: KeyboardEvent) => { altTap.current = e.key === "Alt" && !e.repeat ? true : e.key === "Alt" ? altTap.current : false; };
    window.addEventListener("keydown", down, true);
    window.addEventListener("keyup", up);
    window.addEventListener("blur", blur);
    return () => { window.removeEventListener("keydown", down, true); window.removeEventListener("keyup", up); window.removeEventListener("blur", blur); };
  }, []);
  const keyTips = (): Record<string, () => void> => ({
    H0: () => decimals(1), H9: () => decimals(-1), HW: toggleWrap, HMC: () => merge("center"), HMA: () => merge("across"), HMM: () => merge("cells"), HMU: () => merge("unmerge"),
    HAL: () => setAlign("left"), HAC: () => setAlign("center"), HAR: () => setAlign("right"), HAT: () => setVAlign("top"), HAM: () => setVAlign("center"), HAB: () => setVAlign("bottom"),
    H5: () => indent(1), H6: () => indent(-1), HP: () => setNumFmt("0%"), HK: () => setNumFmt('_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)'),
    HBA: () => setBordersX("all"), HBO: () => setBordersX("bottom"), HBP: () => setBordersX("top"), HBL: () => setBordersX("left"), HBR: () => setBordersX("right"),
    HBN: () => setBordersX("none"), HBS: () => setBordersX("outline"), HBT: () => setBordersX("thickOutline"), HBB: () => setBordersX("doubleBottom"), HBH: () => setBordersX("thickBottom"),
    HOI: () => autofit("col"), HOA: () => autofit("row"), HOH: rowHeight, HOW: colWidth, HOR: () => renameSheetX(), HOM: () => {}, HII: () => insertCellsDialog(false), HIR: () => insertDelete("row", false),
    HIC: () => insertDelete("col", false), HIS: addSheet, HDD: () => insertCellsDialog(true), HDR: () => insertDelete("row", true), HDC: () => insertDelete("col", true), HDS: deleteSheet,
    HEA: () => clearX("all"), HEF: () => clearX("formats"), HEC: () => clearX("contents"), HEM: deleteNotes, HFDF: () => setFindOpen(false), HFDR: () => setFindOpen(true), HFDG: goToDialog,
    HSS: () => sortX(false), HSO: () => sortX(true), HUS: () => autoSum(), HUA: () => autoSum("AVERAGE"), HUC: () => autoSum("COUNT"), HUM: () => autoSum("MAX"), HUI: () => autoSum("MIN"),
    HFI: () => fillDir("down"), H1: () => toggleFont("bold"), H2: () => toggleFont("italic"), H3: () => setUnderline(), HFG: () => growFont(1), HFK: () => growFont(-1), HFM: () => formatCells("font"),
    HFN: () => formatCells("number"), HFA: () => formatCells("alignment"), HH: () => setFill(fillRgb ?? "FFFF00"), HFC: () => setFontColor("D13438"),
    WFF: () => freeze("panes"), WFR: () => freeze("top"), WFC: () => freeze("first"), WG: x.toggleGridlines, WH: x.toggleHeadings, WF1: x.toggleFormulaBar, WQ: x.zoomDialog, WJ: () => setZoom(100), WG2: zoomToSelection, WMV: openMacros,
    ASA: () => sortX(false), ASD: () => sortX(true), AM: removeDuplicates, AGG: () => groupSel(true), AUU: () => groupSel(false), AH: () => outlineDetail(false), AJ: () => outlineDetail(true), AR: calcNow,
    MF: () => insertFunction(), MUS: () => autoSum(), MH: toggleShowFormulas, MB: calcNow, MN: nameManager, MMD: defineName,
    PO: () => x.orientation(ws.pageSetup.orientation === "landscape" ? "portrait" : "landscape"), PM: () => x.margins("normal"), PVG: x.togglePrintGridlines,
    RS: spellCheck, RC: editNote, RT: () => editNote(), RD: deleteNotes, LPM: openMacros, FS: () => void save(), FA: () => void save(true), FO: () => void open(), FN: () => void newBook(), FC: () => void newBook(), FE: () => void exportPdfNow(),
    YK: shortcuts,
  });
  const keyTip = (e: KeyboardEvent): boolean => {
    const k = e.key;
    const KEYTIPS = keyTips();
    if (k === "Alt") return true;
    const holding = e.altKey && !e.ctrlKey && !e.shiftKey && /^[a-zA-Z0-9]$/.test(k);
    if (keySeq.current === null && !holding) return false;
    if (k === "Escape") { keySeq.current = null; setStatus(false); return true; }
    if (!/^[a-zA-Z0-9]$/.test(k)) { keySeq.current = null; setStatus(false); return false; }
    const seq = (keySeq.current ?? "") + k.toUpperCase();
    if (KEYTIPS[seq] && !Object.keys(KEYTIPS).some((s) => s !== seq && s.startsWith(seq))) { keySeq.current = null; setStatus(false); KEYTIPS[seq](); return true; }
    if (Object.keys(KEYTIPS).some((s) => s.startsWith(seq))) { keySeq.current = seq; setStatus(`Key tips: ${seq.split("").join(", ")}…`); if (KEYTIPS[seq]) setTimeout(() => { if (keySeq.current === seq) { keySeq.current = null; setStatus(false); KEYTIPS[seq](); } }, 900); return true; }
    keySeq.current = null;
    setStatus(false);
    return true;
  };

  const onKey = (e: KeyboardEvent): boolean => {
    const ctrl = e.ctrlKey || e.metaKey;
    const k = e.key;
    const code = e.code;
    if (keyTip(e)) return true;
    const dirs: Record<string, [number, number]> = { ArrowDown: [1, 0], ArrowUp: [-1, 0], ArrowRight: [0, 1], ArrowLeft: [0, -1] };
    if (e.altKey && e.shiftKey && (k === "ArrowRight" || k === "ArrowLeft")) { groupSel(k === "ArrowRight"); return true; }
    if (dirs[k]) { moveActive(dirs[k][0], dirs[k][1], e.shiftKey, ctrl); return true; }
    if (k === "Enter") { advance(e.shiftKey ? "up" : "down"); return true; }
    if (k === "Tab") { advance(e.shiftKey ? "left" : "right"); return true; }
    if (k === "PageDown" || k === "PageUp") { if (ctrl) { switchSheet(k === "PageDown" ? 1 : -1); return true; } moveActive(k === "PageDown" ? 25 : -25, 0, e.shiftKey); return true; }
    if (k === "Home") { if (ctrl) setSel({ areas: [{ r1: 1, c1: 1, r2: 1, c2: 1 }], active: { row: 1, col: 1 } }); else moveActive(0, 1 - sel.active.col); grid.current?.ensureVisible(ctrl ? 1 : sel.active.row, 1); return true; }
    if (k === "End" && ctrl) { const u = ws.usedRange(); if (u) { setSel({ areas: [{ r1: u.r2, c1: u.c2, r2: u.r2, c2: u.c2 }], active: { row: u.r2, col: u.c2 } }); grid.current?.ensureVisible(u.r2, u.c2); } return true; }
    if (k === " " && (e.shiftKey || ctrl) && !e.altKey) {
      const a = lastArea();
      if (ctrl && e.shiftKey) setSel({ areas: [{ r1: 1, c1: 1, r2: MAX_ROWS, c2: MAX_COLS }], active: sel.active });
      else if (e.shiftKey) setSel({ areas: [{ r1: a.r1, c1: 1, r2: a.r2, c2: MAX_COLS }], active: sel.active });
      else setSel({ areas: [{ r1: 1, c1: a.c1, r2: MAX_ROWS, c2: a.c2 }], active: sel.active });
      return true;
    }
    if (k === "Delete" || k === "Backspace") {
      if (k === "Backspace") { setEdit({ row: sel.active.row, col: sel.active.col, text: "", where: "cell" }); return true; }
      clearSelection();
      return true;
    }
    if (k === "F2" && e.shiftKey) { editNote(); return true; }
    if (k === "F2") { setEdit({ row: sel.active.row, col: sel.active.col, text: editTextOf(ws, sel.active.row, sel.active.col), where: "cell" }); return true; }
    if (ctrl) {
      // Digits by key position, so Ctrl+Shift+9 works whatever symbol Shift+9 types.
      const digit = /^Digit(\d)$/.exec(code)?.[1] ?? /^Numpad(\d)$/.exec(code)?.[1];
      if (digit === "9") { hide("row", !e.shiftKey); return true; }
      if (digit === "0") { hide("col", !e.shiftKey); return true; }
      if (e.shiftKey && digit) {
        switch (digit) {
          case "1": setNumFmt("#,##0.00"); return true;
          case "2": setNumFmt("h:mm AM/PM"); return true;
          case "3": setNumFmt("d-mmm-yy"); return true;
          case "4": setNumFmt('"$"#,##0.00_);("$"#,##0.00)'); return true;
          case "5": setNumFmt("0%"); return true;
          case "6": setNumFmt("0.00E+00"); return true;
          case "7": setBordersX("outline"); return true;
        }
      }
      if (code === "Backquote" && e.shiftKey) { setNumFmt("General"); return true; }
      if (code === "Backquote") { toggleShowFormulas(); return true; }
      if (k === "+" || k === "=" && e.shiftKey || code === "NumpadAdd") { insertCellsDialog(false); return true; }
      if (k === "-" || code === "NumpadSubtract") { insertCellsDialog(true); return true; }
      if (k === "F3") { defineName(); return true; }
      switch (k.toLowerCase()) {
        case "z": doUndo(); return true;
        case "y": doRedo(); return true;
        case "s": void save(e.shiftKey); return true;
        case "o": void open(); return true;
        case "n": void newBook(); return true;
        case "w": void newBook(); return true;
        case "p": void exportPdfNow(); return true;
        case "b": case "2": toggleFont("bold"); return true;
        case "i": case "3": toggleFont("italic"); return true;
        case "u": case "4": toggleUnderline(); return true;
        case "5": toggleFont("strike"); return true;
        case "a": setSel({ areas: [{ r1: 1, c1: 1, r2: MAX_ROWS, c2: MAX_COLS }], active: sel.active }); return true;
        case "f": setFindOpen(false); return true;
        case "h": setFindOpen(true); return true;
        case "g": goToDialog(); return true;
        case "d": fillDir("down"); return true;
        case "r": fillDir("right"); return true;
        case "1": formatCells(); return true;
        case ";": insertNow("date"); return true;
        case ":": insertNow("time"); return true;
        case "c": case "x": case "v": return false; // native copy/cut/paste events
      }
    }
    if (e.altKey && k === "F8") { openMacros(); return true; }
    if (k === "F4" && !ctrl) { repeatLast(); return true; }
    if (k === "F7") { spellCheck(); return true; }
    if (k === "F8" && e.shiftKey) { setAddMode((m) => !m); return true; }
    if (k === "F9") { calcNow(); return true; }
    if (k === "F10" && e.shiftKey || k === "ContextMenu") { openCellMenuAtActive(); return true; }
    if (k === "F12") { void save(true); return true; }
    if (k === "F11" && e.shiftKey) { addSheet(); return true; }
    if (k === "F3" && e.shiftKey) { insertFunction(); return true; }
    if (k === "F5") { goToDialog(); return true; }
    if (k === "=" && e.altKey) { autoSum(); return true; }
    if (k === "Escape") { if (addMode) setAddMode(false); if (clip.current?.cut) clip.current = null; return true; }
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
      if (path) rememberRecent(name, path);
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

  const openRecent = async (path: string) => {
    if (!(await confirmIfDirty())) return;
    try { const f = await openPath(path); loadBytes(f.bytes, f.name, f.path); }
    catch (e) { forgetRecent(path); showError("Couldn't open the file", `${path}: ${e instanceof Error ? e.message : String(e)}`); }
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
      if (nd.path) rememberRecent(nd.name, nd.path);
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

  // ---- Excel commands (ribbon, menus, search) ----------------------------------------------

  const [formulaBarOn, setFormulaBarOn] = useState(true);
  const [ctx, setCtx] = useState<{ anchor: MenuAnchor; items: MenuEntry[] } | null>(null);
  const [findOpen, setFindOpen] = useState<null | boolean>(null);
  const lastArea = () => selRef.current.areas[selRef.current.areas.length - 1];
  const closeDialog = () => setDialog(null);
  useEffect(() => {
    if (dialog) return;
    const t = setTimeout(() => {
      if (editRef.current || document.querySelector(".os-dialog, .find-pop, .ox-backstage, .os-menu")) return;
      const a = document.activeElement;
      if (!a || a === document.body) grid.current?.focus();
    }, 0);
    return () => clearTimeout(t);
  }, [dialog]);
  const ask = (title: string, label: string, initial: string, onOk: (v: string) => void, validate?: (v: string) => string | null, type?: "text" | "number") =>
    setDialog(<InputDialog title={title} label={label} initial={initial} onOk={onOk} onClose={closeDialog} validate={validate} type={type} />);
  const info = (title: string, body: ReactNode) => setDialog(<InfoDialog title={title} onClose={closeDialog}>{body}</InfoDialog>);

  const setFontName = (name: string) => applyStyle((s) => ({ ...s, font: { ...s.font, name, scheme: undefined } }));
  const SIZE_STEPS = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
  const growFont = (d: number) => {
    const cur = activeStyle.font.size;
    const next = d > 0 ? SIZE_STEPS.find((s) => s > cur) ?? cur + 10 : [...SIZE_STEPS].reverse().find((s) => s < cur) ?? Math.max(1, cur - 1);
    setFontSize(next);
  };
  const setUnderline = (kind?: "single" | "double") => {
    const want = kind ?? "single";
    const on = activeStyle.font.underline !== want || !kind ? !activeStyle.font.underline || !!kind : false;
    applyStyle((s) => ({ ...s, font: { ...s.font, underline: on ? want : undefined } }));
  };
  const setVAlign = (v: "top" | "center" | "bottom") => applyStyle((s) => ({ ...s, alignment: { ...s.alignment, vertical: v === "bottom" ? undefined : v } }));
  const indent = (d: number) => applyStyle((s) => {
    const n = clamp((s.alignment.indent ?? 0) + d, 0, 15);
    const h = s.alignment.horizontal;
    return { ...s, alignment: { ...s.alignment, indent: n || undefined, horizontal: n && (!h || h === "general" || h === "center") ? "left" : h } };
  });
  const decimals = (d: number) => {
    const sample = ws.getCell(sel.active.row, sel.active.col)?.v;
    applyStyle((s) => ({ ...s, numFmt: adjustDecimals(s.numFmt || "General", d, typeof sample === "number" ? sample : undefined) }));
  };
  const cellStyle = (name: string) => {
    const p = CELL_STYLES.find((c) => c.name === name);
    if (!p) return;
    applyStyle((s) => {
      const base = wb.styles.get(0);
      const thick = { style: "thick" as const, color: { rgb: "FF4472C4" } };
      const thin = { style: "thin" as const, color: { rgb: "FF4472C4" } };
      return {
        ...s,
        font: { ...base.font, bold: p.bold || undefined, italic: p.italic || undefined, size: p.size ?? base.font.size, color: p.color ? { rgb: "FF" + p.color } : undefined },
        fill: p.fill ? { pattern: "solid", fg: { rgb: "FF" + p.fill }, bg: { indexed: 64 } } : { pattern: "none" },
        border: p.border === "bottomThick" ? { bottom: thick } : p.border === "topBottom" ? { top: thin, bottom: { style: "double", color: { rgb: "FF4472C4" } } } : name === "Normal" ? {} : s.border,
      };
    });
  };
  const setBordersX = (kind: BorderKind, line: string = "thin", color?: string) => {
    lastCmd.current = () => setBordersX(kind, line, color);
    if (["all", "outline", "none", "bottom"].includes(kind) && line === "thin" && !color) return setBorders(kind as "all");
    const s = selRef.current;
    pushUndo(snapshot(ws, s.areas));
    const edge = (st: string) => ({ style: st as "thin", color: color ? { rgb: "FF" + color } : undefined });
    for (const a of s.areas) for (const [r, c] of cellsIn(ws, a)) {
      const cell = ws.ensureCell(r, c);
      cell.s = wb.styles.derive(cell.s, (st) => {
        const b = kind === "none" ? {} : { ...st.border };
        const e = edge(line);
        const top = r === a.r1, bot = r === a.r2, left = c === a.c1, right = c === a.c2;
        switch (kind) {
          case "all": Object.assign(b, { left: e, right: e, top: e, bottom: e }); break;
          case "outline": if (top) b.top = e; if (bot) b.bottom = e; if (left) b.left = e; if (right) b.right = e; break;
          case "inside": if (!top) b.top = e; if (!bot) b.bottom = e; if (!left) b.left = e; if (!right) b.right = e; break;
          case "thickOutline": { const t = edge("medium"); if (top) b.top = t; if (bot) b.bottom = t; if (left) b.left = t; if (right) b.right = t; break; }
          case "thickBottom": if (bot) b.bottom = edge("medium"); break;
          case "doubleBottom": if (bot) b.bottom = edge("double"); break;
          case "top": if (top) b.top = e; break;
          case "bottom": if (bot) b.bottom = e; break;
          case "left": if (left) b.left = e; break;
          case "right": if (right) b.right = e; break;
        }
        return { ...st, border: b };
      });
    }
    wb.markDirty(ws);
    bump();
  };
  const merge = (kind: "center" | "across" | "cells" | "unmerge") => {
    const a = lastArea();
    const overlaps = (m: RangeRef) => !(m.r2 < a.r1 || m.r1 > a.r2 || m.c2 < a.c1 || m.c1 > a.c2);
    if (kind === "unmerge" || (kind === "center" && ws.merges.some((m) => m.r1 === a.r1 && m.c1 === a.c1 && m.r2 === a.r2 && m.c2 === a.c2))) {
      ws.merges = ws.merges.filter((m) => !overlaps(m));
    } else if (a.r1 !== a.r2 || a.c1 !== a.c2) {
      ws.merges = ws.merges.filter((m) => !overlaps(m));
      if (kind === "across") { if (a.c1 !== a.c2) for (let r = a.r1; r <= Math.min(a.r2, a.r1 + 5000); r++) ws.merges.push({ r1: r, c1: a.c1, r2: r, c2: a.c2 }); }
      else ws.merges.push({ ...a });
      if (kind === "center") { const cell = ws.ensureCell(a.r1, a.c1); cell.s = wb.styles.derive(cell.s, (s) => ({ ...s, alignment: { ...s.alignment, horizontal: "center" } })); }
    }
    undo.current = [];
    wb.markDirty(ws);
    bump();
  };

  const formatCells = (tab?: string) => {
    const v = ws.getCell(sel.active.row, sel.active.col)?.v;
    setDialog(
      <FormatCellsDialog
        style={activeStyle}
        sample={v}
        tab={tab}
        colors={SWATCHES}
        onClose={closeDialog}
        onOk={(fn, b) => { applyStyle(fn); if (b) setBordersX(b.kind as BorderKind, b.line, b.color === "000000" ? undefined : b.color); }}
      />,
    );
  };

  const pasteValues = async () => {
    let t: string | null = null;
    try { t = await navigator.clipboard.readText(); } catch { /* fall back to the internal clipboard */ }
    const c = clip.current;
    if (c && (t === null || t.replace(/\r\n/g, "\n").replace(/\n$/, "") === c.text.replace(/\r\n/g, "\n").replace(/\n$/, ""))) {
      const at = selRef.current.active;
      const h = c.area.r2 - c.area.r1, w = c.area.c2 - c.area.c1;
      const target = { r1: at.row, c1: at.col, r2: at.row + h, c2: at.col + w };
      pushUndo(snapshot(ws, [target]));
      for (let r = 0; r <= h; r++) for (let cc = 0; cc <= w; cc++) {
        const v = c.cells.get(cellKey(r, cc + 1))?.v;
        const cell = ws.ensureCell(at.row + r, at.col + cc);
        cell.f = undefined; cell.fa = undefined; cell.rich = undefined; cell.v = v;
        wb.noteCell(ws, at.row + r, at.col + cc);
      }
      wb.markDirty(ws);
      setSel({ areas: [target], active: at }, false);
      bump();
      return;
    }
    paste(t);
  };

  const deleteSheet = () => {
    if (visibleSheets.length <= 1) return showError("Delete sheet", "A workbook must contain at least one visible worksheet.");
    const target = ws;
    setDialog(
      <Dialog title="Delete sheet" onClose={closeDialog} actions={[
        { label: "Delete", primary: true, onClick: () => { closeDialog(); wb.removeSheet(target); const v = wb.sheets.findIndex((s) => s.state === "visible"); if (wb.sheets[wb.activeSheet]?.state !== "visible") wb.activeSheet = Math.max(0, v); wb.calc?.markFull(); undo.current = []; wb.markDirty(wb.sheets[wb.activeSheet]); bump(); } },
        { label: "Cancel", onClick: closeDialog },
      ]}>
        <div className="msg">'{target.name}' will be permanently deleted. Do you want to continue?</div>
      </Dialog>,
    );
  };
  const renameSheetX = (i = wb.activeSheet) => {
    const cur = wb.sheets[i].name;
    ask("Rename sheet", "Sheet name:", cur, (name) => {
      if (name === cur) return;
      const old = wb.sheets[i].name;
      wb.sheets[i].name = name;
      // Formulas that point at the sheet follow the new name.
      for (const s of wb.sheets) for (const c of s.cells.values()) if (c.f) c.f = renameSheetInFormula(c.f, old, name);
      wb.calc?.markFull();
      wb.markDirty(wb.sheets[i]);
      bump();
    }, (name) => (!name.trim() ? "Enter a name." : /[\\/?*[\]:]/.test(name) || name.length > 31 ? "Sheet names can't contain \\ / ? * [ ] : and must be 31 characters or fewer." : name !== cur && wb.sheet(name) ? `There's already a sheet named '${name}'.` : null));
  };
  const hideSheet = () => {
    if (visibleSheets.length <= 1) return showError("Hide sheet", "A workbook must contain at least one visible worksheet.");
    ws.state = "hidden";
    const v = wb.sheets.findIndex((s) => s.state === "visible");
    wb.activeSheet = v;
    wb.markDirty(ws);
    bump();
  };
  const unhideSheet = () => {
    const hidden = wb.sheets.map((s, i) => ({ s, i })).filter((x) => x.s.state === "hidden");
    setDialog(<ListDialog title="Unhide" empty="No sheets are hidden." items={hidden.map((h) => h.s.name)} onClose={closeDialog} onPick={(k) => { const h = hidden[k]; h.s.state = "visible"; wb.activeSheet = h.i; wb.markDirty(h.s); bump(); }} />);
  };
  const tabColor = (hex: string | null) => { ws.tabColor = hex ? "FF" + hex : undefined; wb.markDirty(ws); bump(); };

  const rowsOfSel = () => { const a = lastArea(); return a.c1 === 1 && a.c2 === MAX_COLS && a.r1 === 1 && a.r2 === MAX_ROWS ? { r1: 1, r2: 1 } : { r1: a.r1, r2: Math.min(a.r2, a.r1 + 5000) }; };
  const colsOfSel = () => { const a = lastArea(); return { c1: a.c1, c2: Math.min(a.c2, a.c1 + 1000) }; };
  const rowHeight = () => {
    const { r1 } = rowsOfSel();
    ask("Row Height", "Row height (points):", String(ws.rowHeight(r1)), (v) => {
      const n = Number(v);
      const { r1: a, r2: b } = rowsOfSel();
      for (let r = a; r <= b; r++) resize("row", r, n * PT_TO_PX);
    }, (v) => (isNaN(Number(v)) || Number(v) < 0 || Number(v) > 409 ? "Enter a number from 0 to 409." : null), "number");
  };
  const colWidth = () => {
    const { c1 } = colsOfSel();
    ask("Column Width", "Column width (characters):", String(Math.round((ws.colWidth(c1) ?? 8.43) * 100) / 100), (v) => {
      const n = Number(v);
      const { c1: a, c2: b } = colsOfSel();
      for (let c = a; c <= b; c++) { const ci = ws.cols.get(c) ?? {}; ci.width = n; ci.customWidth = true; ci.hidden = n <= 0 || undefined; ws.cols.set(c, ci); }
      wb.markDirty(ws);
      bump();
    }, (v) => (isNaN(Number(v)) || Number(v) < 0 || Number(v) > 255 ? "Enter a number from 0 to 255." : null), "number");
  };
  const autofit = (axis: "row" | "col") => {
    if (axis === "col") { const { c1, c2 } = colsOfSel(); for (let c = c1; c <= c2; c++) resize("col", c, autoFitWidth(ws, c)); return; }
    const { r1, r2 } = rowsOfSel();
    for (let r = r1; r <= r2; r++) { const ri = ws.rows.get(r); if (ri) { ri.height = undefined; ri.customHeight = undefined; ri.hidden = undefined; } }
    wb.markDirty(ws);
    bump();
  };
  const hide = (axis: "row" | "col", on: boolean) => {
    if (axis === "row") { const { r1, r2 } = rowsOfSel(); for (let r = r1; r <= r2; r++) { const ri = ws.rows.get(r) ?? {}; ri.hidden = on || undefined; ws.rows.set(r, ri); } }
    else { const { c1, c2 } = colsOfSel(); for (let c = c1; c <= c2; c++) { const ci = ws.cols.get(c) ?? {}; ci.hidden = on || undefined; if (!on && ci.width === 0) ci.width = undefined; ws.cols.set(c, ci); } }
    wb.markDirty(ws);
    bump();
  };

  const fillDir = (dir: "down" | "right") => {
    const a = lastArea();
    if (dir === "down" ? a.r1 === a.r2 : a.c1 === a.c2) return;
    pushUndo(snapshot(ws, [a]));
    for (let r = a.r1; r <= Math.min(a.r2, a.r1 + 20000); r++) for (let c = a.c1; c <= Math.min(a.c2, a.c1 + 500); c++) {
      if (dir === "down" ? r === a.r1 : c === a.c1) continue;
      const src = dir === "down" ? ws.getCell(a.r1, c) : ws.getCell(r, a.c1);
      const k = cellKey(r, c);
      if (!src) { ws.cells.delete(k); wb.noteCell(ws, r, c); continue; }
      const copy = structuredClone(src);
      if (copy.f) copy.f = shiftFormula(copy.f, dir === "down" ? r - a.r1 : 0, dir === "right" ? c - a.c1 : 0);
      if (copy.fa) copy.fa = formatRange({ r1: r, c1: c, r2: r, c2: c });
      ws.cells.set(k, copy);
      wb.noteCell(ws, r, c);
    }
    wb.markDirty(ws);
    bump();
  };
  const clearX = (k: ClearKind) => {
    if (k === "contents") return clearSelection();
    const s = selRef.current;
    pushUndo(snapshot(ws, s.areas));
    for (const a of s.areas) clearRange(ws, a, { contents: k === "all", formats: true });
    wb.markDirty(ws);
    bump();
  };
  const sortX = (desc: boolean) => {
    const a = currentRegion(ws, lastArea(), sel.active);
    if (a.r2 - a.r1 < 1) return;
    const keyCol = clamp(sel.active.col, a.c1, a.c2);
    const header = hasHeader(ws, a);
    const top = a.r1 + (header ? 1 : 0);
    const rows: { r: number; cells: (Cell | undefined)[] }[] = [];
    for (let r = top; r <= a.r2; r++) rows.push({ r, cells: Array.from({ length: a.c2 - a.c1 + 1 }, (_, i) => ws.getCell(r, a.c1 + i)) });
    const kv = (x: (typeof rows)[number]) => x.cells[keyCol - a.c1]?.v;
    rows.sort((p, q) => compareForSort(kv(p), kv(q), desc));
    pushUndo(snapshot(ws, [a]));
    rows.forEach((row, i) => row.cells.forEach((cell, j) => {
      const r = top + i, c = a.c1 + j, k = cellKey(r, c);
      if (!cell) ws.cells.delete(k);
      else {
        const copy = structuredClone(cell);
        if (copy.f) copy.f = shiftFormula(copy.f, r - row.r, 0);
        ws.cells.set(k, copy);
      }
      wb.noteCell(ws, r, c);
    }));
    wb.markDirty(ws);
    setSel({ areas: [a], active: { row: top, col: keyCol } }, false);
    bump();
  };
  const removeDuplicates = () => {
    const a = currentRegion(ws, lastArea(), sel.active);
    const header = hasHeader(ws, a);
    const seen = new Set<string>();
    const keep: number[] = [];
    for (let r = a.r1 + (header ? 1 : 0); r <= a.r2; r++) {
      const key = JSON.stringify(Array.from({ length: a.c2 - a.c1 + 1 }, (_, i) => ws.getCell(r, a.c1 + i)?.v ?? null));
      if (!seen.has(key)) { seen.add(key); keep.push(r); }
    }
    const total = a.r2 - a.r1 + 1 - (header ? 1 : 0);
    const removed = total - keep.length;
    if (removed > 0) {
      pushUndo(snapshot(ws, [a]));
      const rowsData = keep.map((r) => Array.from({ length: a.c2 - a.c1 + 1 }, (_, i) => ws.getCell(r, a.c1 + i)));
      for (let r = a.r1 + (header ? 1 : 0); r <= a.r2; r++) for (let c = a.c1; c <= a.c2; c++) { ws.cells.delete(cellKey(r, c)); wb.noteCell(ws, r, c); }
      rowsData.forEach((cells, i) => cells.forEach((cell, j) => { if (cell) ws.cells.set(cellKey(a.r1 + (header ? 1 : 0) + i, a.c1 + j), structuredClone(cell)); }));
      wb.markDirty(ws);
      bump();
    }
    info("Remove Duplicates", <div className="msg">{removed ? `${removed} duplicate value${removed === 1 ? "" : "s"} found and removed; ${keep.length} unique value${keep.length === 1 ? "" : "s"} remain.` : "No duplicate values found."}</div>);
  };

  const findApi: FindApi = {
    next: (q, o) => {
      const hit = findNext(ws, q, o, sel.active);
      if (!hit) return false;
      setSel({ areas: [{ r1: hit.row, c1: hit.col, r2: hit.row, c2: hit.col }], active: hit });
      grid.current?.ensureVisible(hit.row, hit.col);
      return true;
    },
    replace: (q, w, o) => {
      const { row, col } = selRef.current.active;
      if (cellMatches(ws, row, col, q, o)) {
        pushUndo(snapshot(ws, [{ r1: row, c1: col, r2: row, c2: col }]));
        vbaToCell(ws, row, col, replaceIn(editTextOf(ws, row, col), q, w, o));
        wb.markDirty(ws);
        bump();
      }
      return findApi.next(q, o);
    },
    replaceAll: (q, w, o) => {
      const hits = [...ws.cells.keys()].filter((k) => cellMatches(ws, keyRow(k), keyCol(k), q, o));
      if (!hits.length) return 0;
      pushUndo(snapshot(ws, hits.map((k) => ({ r1: keyRow(k), c1: keyCol(k), r2: keyRow(k), c2: keyCol(k) }))));
      for (const k of hits) vbaToCell(ws, keyRow(k), keyCol(k), replaceIn(editTextOf(ws, keyRow(k), keyCol(k)), q, w, o));
      wb.markDirty(ws);
      bump();
      return hits.length;
    },
  };
  const goToDialog = () => ask("Go To", "Reference:", nameBox, goTo, (v) => (parseRange(v.trim()) || wb.findName(v.trim(), wb.activeSheet) ? null : "Enter a cell reference like B12 or a defined name."));

  const calcNow = () => { wb.calc?.markFull(); bump(); setStatus("Calculated"); setTimeout(() => setStatus((s) => (s === "Calculated" ? false : s)), 1500); };
  const toggleShowFormulas = () => { if (showFormulas.has(ws)) showFormulas.delete(ws); else showFormulas.add(ws); bump(); };
  const nameManager = () => info("Name Manager", (
    <table className="dlg-table">
      <thead><tr><th>Name</th><th>Refers To</th><th>Scope</th></tr></thead>
      <tbody>
        {wb.names.filter((n) => !n.hidden && !n.name.startsWith("_xlnm")).map((n) => (
          <tr key={n.name + n.localSheet} onDoubleClick={() => { closeDialog(); goTo(n.name); }}><td>{n.name}</td><td>={n.ref}</td><td>{n.localSheet === undefined ? "Workbook" : wb.sheets[n.localSheet]?.name}</td></tr>
        ))}
        {!wb.names.some((n) => !n.hidden && !n.name.startsWith("_xlnm")) && <tr><td colSpan={3} className="muted">This workbook has no defined names.</td></tr>}
      </tbody>
    </table>
  ));
  const insertNow = (kind: "date" | "time") => {
    const { row, col } = sel.active;
    const now = new Date();
    pushUndo(snapshot(ws, [{ r1: row, c1: col, r2: row, c2: col }]));
    const serial = (now.getTime() - now.getTimezoneOffset() * 60000) / 86400000 + 25569;
    const cell = ws.ensureCell(row, col);
    cell.f = undefined; cell.fa = undefined;
    cell.v = kind === "date" ? Math.floor(serial) : serial - Math.floor(serial);
    cell.s = wb.styles.derive(cell.s, (s) => ({ ...s, numFmt: kind === "date" ? "m/d/yyyy" : "h:mm AM/PM" }));
    wb.noteCell(ws, row, col);
    wb.markDirty(ws);
    bump();
  };

  const page = (fn: (p: Worksheet["pageSetup"]) => void) => { fn(ws.pageSetup); wb.markDirty(ws); bump(); };
  const MARGINS = { normal: { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 }, wide: { left: 1, right: 1, top: 1, bottom: 1, header: 0.5, footer: 0.5 }, narrow: { left: 0.25, right: 0.25, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 } };
  const exportPdfNow = async () => {
    const name = doc.name.replace(/\.\w+$/, "") + ".pdf";
    let path: string | null = name;
    if (isTauri) {
      const { save: pick } = await import("@tauri-apps/plugin-dialog");
      path = await pick({ defaultPath: name, filters: [{ name: "PDF", extensions: ["pdf"] }] });
      if (!path) return;
    }
    await runPdfJobs([{ sheets: [ws], path }]);
  };
  const workbookStats = () => {
    let cells = 0, formulas = 0;
    for (const s of wb.sheets) for (const c of s.cells.values()) { if (c.v !== undefined && c.v !== "") cells++; if (c.f) formulas++; }
    const used = ws.usedRange();
    info("Workbook Statistics", (
      <table className="dlg-table">
        <tbody>
          <tr><th colSpan={2}>Current sheet</th></tr>
          <tr><td>End of sheet</td><td>{used ? formatRange({ r1: used.r2, c1: used.c2, r2: used.r2, c2: used.c2 }) : "A1"}</td></tr>
          <tr><td>Cells with data</td><td>{[...ws.cells.values()].filter((c) => c.v !== undefined && c.v !== "").length}</td></tr>
          <tr><td>Formulas</td><td>{[...ws.cells.values()].filter((c) => c.f).length}</td></tr>
          <tr><th colSpan={2}>Workbook</th></tr>
          <tr><td>Sheets</td><td>{wb.sheets.length}</td></tr>
          <tr><td>Cells with data</td><td>{cells}</td></tr>
          <tr><td>Formulas</td><td>{formulas}</td></tr>
          <tr><td>Macros</td><td>{doc.session.macros().length}</td></tr>
        </tbody>
      </table>
    ));
  };
  const zoomToSelection = () => {
    const a = lastArea();
    const g = buildGeometry(ws);
    const w = g.cols.pos(Math.min(a.c2, 16384) + 1) - g.cols.pos(a.c1), h = g.rows.pos(Math.min(a.r2, 1048576) + 1) - g.rows.pos(a.r1);
    const box = document.querySelector(".grid-wrap")?.getBoundingClientRect();
    if (!box || !w || !h) return;
    setZoom(Math.min(400, Math.max(10, Math.floor(Math.min((box.width - 50) / w, (box.height - 30) / h) * 100))));
    grid.current?.ensureVisible(a.r1, a.c1);
  };
  const freeze = (k: FreezeKind) => {
    const v = ws.view;
    if (k === "none") { v.frozenRows = 0; v.frozenCols = 0; }
    else if (k === "top") { v.frozenRows = 1; v.frozenCols = 0; v.topLeftCell = undefined; }
    else if (k === "first") { v.frozenRows = 0; v.frozenCols = 1; v.topLeftCell = undefined; }
    else { v.frozenRows = 0; v.frozenCols = 0; return toggleFreeze(); }
    wb.markDirty(ws);
    bump();
  };
  const macroSecurity = () => {
    const trusted = localStorage.getItem(trustKey(doc.name)) === "1";
    setDialog(
      <Dialog title="Macro Security" onClose={closeDialog} actions={[
        ...(trusted ? [{ label: "Stop trusting this file", onClick: () => { localStorage.removeItem(trustKey(doc.name)); closeDialog(); } }] : []),
        { label: "OK", primary: true, onClick: closeDialog },
      ]}>
        <div className="msg">
          Macros in workbooks are turned off until you enable them for each file.{"\n\n"}
          {doc.session.runtime ? (trusted ? `'${doc.name}' is trusted: its macros run automatically when it opens.` : doc.macrosEnabled ? `Macros are enabled for '${doc.name}' until you close it.` : `Macros in '${doc.name}' are disabled.`) : "This workbook has no macros."}
        </div>
      </Dialog>,
    );
  };
  const shortcuts = () => info("Keyboard shortcuts", (
    <table className="dlg-table">
      <tbody>
        {SHORTCUTS.map(([k, d]) => <tr key={k}><td><kbd>{k}</kbd></td><td>{d}</td></tr>)}
      </tbody>
    </table>
  ));
  const about = () => info("About Sheets", (
    <div className="msg">
      <b>Sheets</b> — a private, local spreadsheet app. Your files never leave this device.{"\n\n"}
      Formula engine: BetterOffice xlsx-calc 0.7.1 (Apache-2.0), © 2026 Elia Hilse, The OpenOOXML Project.{"\n"}
      {FUNCTION_NAMES.length} worksheet functions available.
    </div>
  ));
  const [backstage, setBackstage] = useState<string | null>(null);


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

  const barInput = (
    <input
      className="fbar-input"
      data-formula-bar="1"
      value={barText}
      aria-label="Formula bar"
      spellCheck={false}
      onFocus={() => { if (!edit) setEdit({ row: sel.active.row, col: sel.active.col, text: barText, where: "bar" }); }}
      onChange={(e) => setEdit({ row: sel.active.row, col: sel.active.col, ...(edit ?? {}), text: e.target.value, where: "bar" })}
      onKeyDown={(e) => {
        if (e.key === "Enter") { e.preventDefault(); commitEdit("down"); }
        else if (e.key === "Tab") { e.preventDefault(); commitEdit("right"); }
        else if (e.key === "Escape") { setEdit(null); grid.current?.focus(); }
        else if (e.key === "F4") {
          e.preventDefault();
          const ta = e.currentTarget, r = toggleAnchor(ta.value, ta.selectionStart ?? 0);
          if (r) { setEdit({ row: sel.active.row, col: sel.active.col, ...(edit ?? {}), text: r.text, where: "bar" }); requestAnimationFrame(() => ta.setSelectionRange(r.caret, r.caret)); }
        }
      }}
    />
  );
  const names = wb.names.filter((n) => !n.hidden && !n.name.startsWith("_xlnm") && (n.localSheet === undefined || n.localSheet === wb.activeSheet));
  const formulaBar = phone ? (
    <div className="fbar">
      <input className="fbar-name" defaultValue={nameBox} key={nameBox} onKeyDown={(e) => { if (e.key === "Enter") goTo(e.currentTarget.value); }} aria-label="Name box" />
      <button className="fbar-btn fx" aria-label="Insert Function" onMouseDown={(e) => e.preventDefault()} onClick={insertFunction}>{I("fx", 20)}</button>
      {barInput}
      {edit && <button className="fbar-btn ok" aria-label="Enter" onMouseDown={(e) => e.preventDefault()} onClick={() => commitEdit("none")}>{I("check2", 22)}</button>}
    </div>
  ) : !formulaBarOn ? null : (
    <div className="fbar xl">
      <span className="fbar-namewrap">
        <input className="fbar-name" defaultValue={nameBox} key={nameBox} onKeyDown={(e) => { if (e.key === "Enter") goTo(e.currentTarget.value); if (e.key === "Escape") { e.currentTarget.value = nameBox; grid.current?.focus(); } }} onFocus={(e) => e.currentTarget.select()} aria-label="Name box" title="Name Box" />
        <button className="fbar-namedd" title="Defined names" aria-label="Defined names" onMouseDown={(e) => e.preventDefault()}
          onClick={(e) => { const r = e.currentTarget.parentElement!.getBoundingClientRect(); setCtx({ anchor: r, items: names.length ? names.map((n) => ({ label: n.name, onClick: () => goTo(n.name) })) : [{ label: "No names defined", disabled: true }] }); }}>
          {I("chevronDown", 10)}
        </button>
      </span>
      <span className="fbar-dots" aria-hidden="true">⋮</span>
      <button className="fbar-btn" title="Cancel" aria-label="Cancel" disabled={!edit} onMouseDown={(e) => e.preventDefault()} onClick={() => { setEdit(null); grid.current?.focus(); }}>{I("cross", 16)}</button>
      <button className="fbar-btn" title="Enter" aria-label="Enter" disabled={!edit} onMouseDown={(e) => e.preventDefault()} onClick={() => commitEdit("none")}>{I("check2", 16)}</button>
      <button className="fbar-btn fx" title="Insert Function" aria-label="Insert Function" onMouseDown={(e) => e.preventDefault()} onClick={insertFunction}>{I("fx", 18)}</button>
      {barInput}
    </div>
  );

  const sheetTabs = (
    <div className="tabs">
      {!phone && (
        <span className="tabs-nav">
          <button aria-label="Previous sheet" title="Previous sheet" onClick={() => switchSheet(-1)}>{I("chevronLeft", 12)}</button>
          <button aria-label="Next sheet" title="Next sheet" onClick={() => switchSheet(1)}>{I("chevronRight", 12)}</button>
        </span>
      )}
      <div className="tabs-scroll">
        {visibleSheets.map(({ s, i }) => (
          <button
            key={i}
            className={"tab" + (i === wb.activeSheet ? " active" : "")}
            style={s.tabColor ? ({ "--tab": `#${s.tabColor.slice(-6)}` } as React.CSSProperties) : undefined}
            onClick={() => activateSheet(i)}
            onDoubleClick={() => renameSheetX(i)}
            onContextMenu={(e) => { e.preventDefault(); activateSheet(i); setCtx({ anchor: { x: e.clientX, y: e.clientY }, items: tabMenu(x) }); }}
          >
            {s.name}
          </button>
        ))}
      </div>
      <button className="tab add" onClick={addSheet} aria-label="New sheet" title="New sheet">{phone ? "+" : I("plus", 14)}</button>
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
      addMode={addMode}
      onContextMenu={(cx, cy, where) => setCtx({ anchor: { x: cx, y: cy }, items: cellMenu(x, where) })}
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
    { icon: "new", label: "New", onClick: () => void newBook() },
    { icon: "open", label: "Open", onClick: () => void open() },
    { icon: "save", label: "Save", onClick: () => void save() },
    { icon: "saveAs", label: "Save As", onClick: () => void save(true) },
    { icon: "pdf", label: "Export to PDF", onClick: () => void exportPdfNow() },
    { icon: "info", label: "About Sheets", onClick: about },
  ];

  const x: Actions = {
    ws, style: activeStyle, fillRgb, canUndo: undo.current.length > 0, canRedo: redo.current.length > 0,
    macrosEnabled: doc.macrosEnabled, hasMacros: !!doc.session.runtime, showingFormulas: showFormulas.has(ws), formulaBarOn, zoomPct: Math.round(zoom * 100),
    numberFormats: NUMBER_FORMATS, swatches: SWATCHES,
    undo: doUndo, redo: doRedo, editNote, deleteNotes, hasNote: ws.notes.has(cellKey(sel.active.row, sel.active.col)), spellCheck, group: groupSel, outlineDetail, defineName, insertCells: insertCellsDialog, copy: (cut) => void copyButton(cut), paste: () => void pasteButton(), pasteValues: () => void pasteValues(),
    setFontName, setFontSize, growFont, toggleFont, toggleUnderline: setUnderline, setFill, setFontColor, setBorders: (k) => setBordersX(k),
    setAlign, setVAlign, indent, toggleWrap, merge, setNumFmt, decimals, formatCells, cellStyle,
    insertDelete, addSheet, deleteSheet, renameSheet: () => renameSheetX(), hideSheet, unhideSheet, tabColor,
    rowHeight, colWidth, autofit, hide, autoSum, fill: fillDir, clear: clearX, sort: sortX,
    find: (r) => setFindOpen(r), goTo: goToDialog, insertFunction: (n) => (n ? insertFunctionNamed(n) : insertFunction()), calcNow, toggleShowFormulas, nameManager,
    removeDuplicates, insertNow, orientation: (o) => page((p) => { p.orientation = o; }), margins: (k) => page((p) => { p.margins = MARGINS[k]; }),
    paperSize: (n) => page((p) => { p.paperSize = n; }), togglePrintGridlines: () => page((p) => { p.printGridlines = !p.printGridlines || undefined; }), exportPdf: () => void exportPdfNow(),
    workbookStats, toggleGridlines: () => { ws.view.showGridLines = !ws.view.showGridLines; wb.markDirty(ws); bump(); },
    toggleHeadings: () => { ws.view.showHeaders = ws.view.showHeaders === false ? undefined : false; wb.markDirty(ws); bump(); },
    toggleFormulaBar: () => setFormulaBarOn((v) => !v), setZoom, zoomDialog: () => setDialog(<ZoomDialog value={Math.round(zoom * 100)} onOk={setZoom} onClose={closeDialog} />),
    zoomToSelection, freeze, macros: openMacros, enableMacros: () => enableMacros(false), macroSecurity,
    newBook: () => void newBook(), open: () => void open(), save: (as) => void save(as), backstage: (p) => setBackstage(p ?? "home"), shortcuts, about,
  };
  const cmds = useMemo(() => commandList(x), [version, doc, ws, sel, formulaBarOn]);

  if (phone) {
    const P = (name: string) => I(name, 22);
    const sq = (icon: string, label: string, onClick: () => void, active?: boolean) => <PhoneIconBtn key={label} icon={P(icon)} label={label} active={active} onClick={onClick} />;
    const fontSel = (
      <select className="os-select" value={activeStyle.font.name || "Calibri"} onChange={(e) => setFontName(e.target.value)} aria-label="Font">
        {[...new Set([activeStyle.font.name || "Calibri", "Aptos", "Arial", "Calibri", "Cambria", "Consolas", "Courier New", "Georgia", "Segoe UI", "Tahoma", "Times New Roman", "Verdana"])].sort().map((f) => <option key={f}>{f}</option>)}
      </select>
    );
    const swatchRow = (pick: (c: string | null) => void, current: string | undefined, noneIs: string) => (
      <div className="swatches">{SWATCHES.map((c) => <button key={c} className={"swatch" + (current === c ? " on" : "")} style={{ background: `#${c}` }} onClick={() => pick(c === noneIs ? null : c)} aria-label={c} />)}</div>
    );
    const tabs = [
      {
        id: "home", label: "Home", content: (
          <>
            <PhoneGroup>
              <div className="ph-fontrow">{fontSel}{sizeSelect}</div>
              <PhoneIconRow>
                {sq("bold", "Bold", () => toggleFont("bold"), !!activeStyle.font.bold)}
                {sq("italic", "Italic", () => toggleFont("italic"), !!activeStyle.font.italic)}
                {sq("underline", "Underline", () => setUnderline(), !!activeStyle.font.underline)}
                {sq("strike", "Strikethrough", () => toggleFont("strike"), !!activeStyle.font.strike)}
                {sq("grow", "Increase font size", () => growFont(1))}
                {sq("shrink", "Decrease font size", () => growFont(-1))}
              </PhoneIconRow>
            </PhoneGroup>
            <PhoneGroup title="Fill Color">{swatchRow(setFill, fillRgb, "FFFFFF")}</PhoneGroup>
            <PhoneGroup title="Font Color">{swatchRow(setFontColor, activeStyle.font.color?.rgb?.slice(-6), "000000")}</PhoneGroup>
            <PhoneGroup title="Alignment">
              <PhoneIconRow>
                {sq("alignLeft", "Align left", () => setAlign("left"), activeStyle.alignment.horizontal === "left")}
                {sq("alignCenter", "Center", () => setAlign("center"), activeStyle.alignment.horizontal === "center")}
                {sq("alignRight", "Align right", () => setAlign("right"), activeStyle.alignment.horizontal === "right")}
                {sq("alignTop", "Top align", () => setVAlign("top"), activeStyle.alignment.vertical === "top")}
                {sq("alignMiddle", "Middle align", () => setVAlign("center"), activeStyle.alignment.vertical === "center")}
                {sq("alignBottom", "Bottom align", () => setVAlign("bottom"), !activeStyle.alignment.vertical || activeStyle.alignment.vertical === "bottom")}
              </PhoneIconRow>
              <PhoneCmd icon={P("wrap")} label="Wrap Text" active={!!activeStyle.alignment.wrapText} onClick={toggleWrap} />
              <PhoneCmd icon={P("merge")} label="Merge & Center" onClick={() => merge("center")} />
            </PhoneGroup>
            <PhoneGroup title="Borders">
              <PhoneIconRow>
                {sq("borderBottom", "Bottom border", () => setBordersX("bottom"))}
                {sq("borderAll", "All borders", () => setBordersX("all"))}
                {sq("borderOutline", "Outside borders", () => setBordersX("outline"))}
                {sq("borderThickBottom", "Thick bottom border", () => setBordersX("thickBottom"))}
                {sq("borderNone", "No border", () => setBordersX("none"))}
              </PhoneIconRow>
            </PhoneGroup>
            <PhoneGroup title="Number Format">
              <PhoneCmd icon={P("currency")} label="Number Format" detail={fmtSelect} onClick={() => {}} />
              <PhoneIconRow>
                {sq("currency", "Accounting", () => setNumFmt(NUMBER_FORMATS[3].fmt))}
                {sq("percent", "Percent", () => setNumFmt("0%"))}
                {sq("comma", "Comma style", () => setNumFmt('_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)'))}
                {sq("decInc", "Increase decimal", () => decimals(1))}
                {sq("decDec", "Decrease decimal", () => decimals(-1))}
              </PhoneIconRow>
            </PhoneGroup>
            <PhoneGroup title="Cells">
              <PhoneCmd icon={P("cellStyles")} label="Cell Styles" onClick={(() => {}) as () => void} detail={
                <select className="os-select" value="" onChange={(e) => e.target.value && cellStyle(e.target.value)} aria-label="Cell style">
                  <option value="">Choose…</option>
                  {CELL_STYLES.map((c) => <option key={c.name}>{c.name}</option>)}
                </select>
              } />
              <PhoneCmd icon={P("insertCells")} label="Insert Rows" onClick={() => insertDelete("row", false)} />
              <PhoneCmd icon={P("insertCells")} label="Insert Columns" onClick={() => insertDelete("col", false)} />
              <PhoneCmd icon={P("deleteCells")} label="Delete Rows" onClick={() => insertDelete("row", true)} />
              <PhoneCmd icon={P("deleteCells")} label="Delete Columns" onClick={() => insertDelete("col", true)} />
              <PhoneCmd icon={P("autofit")} label="AutoFit Column Width" onClick={() => autofit("col")} />
              <PhoneCmd icon={P("clear")} label="Clear Contents" onClick={clearSelection} />
              <PhoneCmd icon={P("formatCells")} label="Clear Formats" onClick={() => clearX("formats")} />
            </PhoneGroup>
            <PhoneGroup title="Editing">
              <PhoneCmd icon={P("autosum")} label="AutoSum" onClick={() => autoSum()} />
              <PhoneCmd icon={P("sortAZ")} label="Sort A to Z" onClick={() => sortX(false)} />
              <PhoneCmd icon={P("sortZA")} label="Sort Z to A" onClick={() => sortX(true)} />
              <PhoneCmd icon={P("find")} label="Find" onClick={() => setFindOpen(false)} />
              <PhoneCmd icon={P("replace")} label="Replace" onClick={() => setFindOpen(true)} />
              <PhoneCmd icon={P("fillDown")} label="Fill Down" onClick={() => fillDir("down")} />
            </PhoneGroup>
          </>
        ),
      },
      {
        id: "insert", label: "Insert", content: (
          <PhoneGroup>
            <PhoneCmd icon={P("insertCells")} label="Rows" onClick={() => insertDelete("row", false)} />
            <PhoneCmd icon={P("insertCells")} label="Columns" onClick={() => insertDelete("col", false)} />
            <PhoneCmd icon={P("newSheet")} label="Sheet" onClick={addSheet} />
            <PhoneCmd icon={P("fx")} label="Function" onClick={insertFunction} />
            <PhoneCmd icon={P("date")} label="Today's Date" onClick={() => insertNow("date")} />
            <PhoneCmd icon={P("recent")} label="Current Time" onClick={() => insertNow("time")} />
          </PhoneGroup>
        ),
      },
      {
        id: "formulas", label: "Formulas", content: (
          <>
            <PhoneGroup>
              <PhoneCmd icon={P("fx")} label="Insert Function" onClick={insertFunction} />
              <PhoneCmd icon={P("autosum")} label="AutoSum" detail="Σ" onClick={() => autoSum()} />
              <PhoneCmd icon={P("autosum")} label="Average" onClick={() => autoSum("AVERAGE")} />
              <PhoneCmd icon={P("autosum")} label="Count Numbers" onClick={() => autoSum("COUNT")} />
              <PhoneCmd icon={P("autosum")} label="Max" onClick={() => autoSum("MAX")} />
              <PhoneCmd icon={P("autosum")} label="Min" onClick={() => autoSum("MIN")} />
            </PhoneGroup>
            <PhoneGroup title="Function Library">
              {[...FN_CATEGORIES, ...MORE_CATEGORIES].map((c) => (
                <PhoneCmd key={c.name} icon={P(c.icon)} label={c.name} detail={
                  <select className="os-select" value="" onChange={(e) => e.target.value && insertFunctionNamed(e.target.value)} aria-label={c.name}>
                    <option value="">{c.fns.length} functions</option>
                    {c.fns.map((f) => <option key={f}>{f}</option>)}
                  </select>
                } onClick={() => {}} />
              ))}
            </PhoneGroup>
            <PhoneGroup>
              <PhoneCmd icon={P("showFormulas")} label="Show Formulas" active={showFormulas.has(ws)} onClick={toggleShowFormulas} />
              <PhoneCmd icon={P("calcNow")} label="Calculate Now" onClick={calcNow} />
              <PhoneCmd icon={P("nameManager")} label="Name Manager" onClick={nameManager} />
            </PhoneGroup>
          </>
        ),
      },
      {
        id: "data", label: "Data", content: (
          <PhoneGroup>
            <PhoneCmd icon={P("sortAZ")} label="Sort A to Z" onClick={() => sortX(false)} />
            <PhoneCmd icon={P("sortZA")} label="Sort Z to A" onClick={() => sortX(true)} />
            <PhoneCmd icon={P("deleteCells")} label="Remove Duplicates" onClick={removeDuplicates} />
            <PhoneCmd icon={P("calcNow")} label="Refresh All" onClick={calcNow} />
          </PhoneGroup>
        ),
      },
      {
        id: "review", label: "Review", content: (
          <PhoneGroup>
            <PhoneCmd icon={P("check")} label="Spelling" onClick={spellCheck} />
            <PhoneCmd icon={P("comment")} label={x.hasNote ? "Edit Note" : "New Note"} onClick={editNote} />
            {x.hasNote && <PhoneCmd icon={P("delete")} label="Delete Note" onClick={deleteNotes} />}
            <PhoneCmd icon={P("stats")} label="Workbook Statistics" onClick={workbookStats} />
          </PhoneGroup>
        ),
      },
      {
        id: "view", label: "View", content: (
          <PhoneGroup>
            <PhoneCmd icon={P("freeze")} label={ws.view.frozenRows || ws.view.frozenCols ? "Unfreeze Panes" : "Freeze Panes"} onClick={toggleFreeze} />
            <PhoneCmd icon={P("freezeTop")} label="Freeze Top Row" onClick={() => freeze("top")} />
            <PhoneCmd icon={P("freezeFirst")} label="Freeze First Column" onClick={() => freeze("first")} />
            <PhoneCmd icon={P("gridlines")} label="Gridlines" active={ws.view.showGridLines} onClick={x.toggleGridlines} />
            <PhoneCmd icon={P("headings")} label="Headings" active={ws.view.showHeaders !== false} onClick={x.toggleHeadings} />
            <PhoneCmd icon={P("zoom")} label="Zoom" detail={`${Math.round(zoom * 100)}%`} onClick={() => setDialog(<ZoomDialog value={Math.round(zoom * 100)} onOk={setZoom} onClose={closeDialog} />)} />
          </PhoneGroup>
        ),
      },
      {
        id: "macros", label: "Macros", content: (
          <PhoneGroup>
            {!doc.macrosEnabled && doc.session.runtime && <PhoneCmd icon={P("shield")} label="Enable Macros" onClick={() => enableMacros(false)} />}
            {doc.session.macros().map((m) => (
              <PhoneCmd key={`${m.module}.${m.name}`} icon={P("macros")} label={m.name} detail={m.module} disabled={!doc.macrosEnabled} onClick={() => runMacro(`${m.module}.${m.name}`)} />
            ))}
            {!doc.session.runtime && <div className="muted pad">This workbook has no macros.</div>}
          </PhoneGroup>
        ),
      },
    ];
    return (
      <PhoneShell
        appName="Sheets"
        appIcon={<span className="sheets-chip">S</span>}
        docName={doc.name}
        dirty={doc.dirty}
        accentColor={ACCENT}
        menu={fileMenu}
        actions={
          <>
            <button className="os-phone-iconbtn" aria-label="Undo" disabled={!undo.current.length} onClick={doUndo}>{I("undo", 22)}</button>
            <button className="os-phone-iconbtn" aria-label="Redo" disabled={!redo.current.length} onClick={doRedo}>{I("redo", 22)}</button>
            <button className="os-phone-iconbtn" aria-label="Find" onClick={() => setFindOpen(false)}>{I("search", 22)}</button>
          </>
        }
        tabs={tabs}
        topStrip={<>{macroBanner}{formulaBar}</>}
        bottomStrip={<>{busy && <div className="busy">{busy}</div>}{sheetTabs}</>}
        toolbar={
          <>
            <PhoneButton icon={P("autosum")} label="AutoSum" onClick={() => autoSum()} />
            <PhoneButton icon={P("fx")} label="Function" onClick={insertFunction} />
            <PhoneButton icon={P("bold")} label="Bold" active={!!activeStyle.font.bold} onClick={() => toggleFont("bold")} />
            <PhoneButton icon={P("fill")} label="Fill" onClick={() => setFill(fillRgb === "FFFF00" ? null : "FFFF00")} />
            <PhoneButton icon={P("sortAZ")} label="Sort" onClick={() => sortX(false)} />
            {doc.session.runtime && <PhoneButton icon={P("macros")} label="Macros" onClick={openMacros} />}
          </>
        }
      >
        {gridEl}
        {findOpen !== null && <FindDialog api={findApi} replace={findOpen} onClose={() => setFindOpen(null)} />}
        {ctx && <DropMenu anchor={ctx.anchor} items={ctx.items} onClose={() => setCtx(null)} />}
        {dialog}
      </PhoneShell>
    );
  }

  const backstagePages: BackstagePage[] = [
    { id: "home", label: "Home", icon: I("home", 20), content: (
      <>
        <div className="ox-bs-tiles">
          <button className="ox-bs-tile" onClick={() => { setBackstage(null); void newBook(); }}><div className="ox-bs-thumb" />Blank workbook</button>
        </div>
        <h2 className="ox-bs-h2">Recent</h2>
        <RecentList onOpen={(p) => { setBackstage(null); void openRecent(p); }} />
      </>
    ) },
    { id: "new", label: "New", icon: I("newDoc", 20), onClick: () => void newBook() },
    { id: "open", label: "Open", icon: I("open", 20), content: (
      <>
        <button className="ox-bs-big" onClick={() => { setBackstage(null); void open(); }}>{I("open", 32)}Browse</button>
        <h2 className="ox-bs-h2">Recent</h2>
        <RecentList onOpen={(p) => { setBackstage(null); void openRecent(p); }} />
      </>
    ) },
    { id: "info", label: "Info", icon: I("info", 20), separatorBefore: true, content: (
      <dl className="ox-bs-props">
        <dt>Name</dt><dd>{doc.name}</dd>
        <dt>Location</dt><dd>{doc.path ?? "Not saved yet"}</dd>
        <dt>Sheets</dt><dd>{wb.sheets.length}</dd>
        <dt>Macros</dt><dd>{doc.session.runtime ? `${doc.session.macros().length} (${doc.macrosEnabled ? "enabled" : "disabled"})` : "None"}</dd>
        <dt>Status</dt><dd>{doc.dirty ? "Unsaved changes" : "Saved"}</dd>
      </dl>
    ) },
    { id: "save", label: "Save", icon: I("save", 20), onClick: () => void save() },
    { id: "saveas", label: "Save As", icon: I("saveAs", 20), onClick: () => void save(true) },
    { id: "export", label: "Export", icon: I("pdf", 20), content: (
      <button className="ox-bs-big" onClick={() => { setBackstage(null); void exportPdfNow(); }}>{I("pdf", 32)}Create PDF</button>
    ) },
    { id: "close", label: "Close", icon: I("close", 20), separatorBefore: true, onClick: () => void newBook() },
  ];

  const ribbon = <Ribbon onFile={() => setBackstage("home")} tabs={desktopTabs(x)} />;
  const zoomPct = Math.round(zoom * 100);

  return (
    <div className="sheets-desktop">
      <AppShell
        appName="Sheets"
        appIcon={<span className="sheets-chip">S</span>}
        accentColor={ACCENT}
        docName={doc.name}
        dirty={doc.dirty}
        saveState={doc.path ? "Saved to this PC" : undefined}
        quickAccess={[
          { icon: "save", label: "Save (Ctrl+S)", onClick: () => void save() },
          { icon: "undo", label: "Undo (Ctrl+Z)", onClick: doUndo, disabled: !undo.current.length },
          { icon: "redo", label: "Redo (Ctrl+Y)", onClick: doRedo, disabled: !redo.current.length },
        ]}
        commands={cmds}
        ribbon={ribbon}
        status={<span className="status-text">{busy ?? (status || (addMode ? "Add to Selection" : edit ? (edit.where === "bar" || edit.text !== editTextOf(ws, edit.row, edit.col) ? "Edit" : "Enter") : doc.macrosEnabled ? "Ready · macros on" : "Ready"))}</span>}
        statusRight={
          <>
            {stats && (
              <span className="stats">
                {stats.nums > 0 && <>Average: {fmtNum(stats.avg)}</>}<span>Count: {stats.count}</span>{stats.nums > 0 && <span>Sum: {fmtNum(stats.sum)}</span>}
              </span>
            )}
            <span className="viewbtns">
              <button className="on" title="Normal" aria-label="Normal view">{I("normalView", 16)}</button>
              <button title="Page Layout (not available yet)" aria-label="Page Layout view" disabled>{I("pageLayoutView", 16)}</button>
              <button title="Page Break Preview (not available yet)" aria-label="Page Break Preview" disabled>{I("pageBreakView", 16)}</button>
            </span>
          </>
        }
        zoom={{ value: zoomPct / 100, onChange: (v) => setZoom(v * 100), min: 0.1, max: 4 }}
      >
        <div className="sheet-area">
          {macroBanner}
          {formulaBar}
          {gridEl}
          {sheetTabs}
        </div>
      </AppShell>
      {findOpen !== null && <FindDialog api={findApi} replace={findOpen} onClose={() => { setFindOpen(null); grid.current?.focus(); }} />}
      {backstage && <Backstage appName="Sheets" pages={backstagePages} initial={backstage} onClose={() => setBackstage(null)} />}
      {ctx && <DropMenu anchor={ctx.anchor} items={ctx.items} onClose={() => setCtx(null)} />}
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

const RECENT_KEY = "sheets.recent";
interface RecentFile { name: string; path: string; at: number }
function recentFiles(): RecentFile[] {
  try { return JSON.parse(localStorage.getItem(RECENT_KEY) ?? "[]") as RecentFile[]; } catch { return []; }
}
function rememberRecent(name: string, path: string) {
  const list = [{ name, path, at: Date.now() }, ...recentFiles().filter((r) => r.path !== path)].slice(0, 15);
  localStorage.setItem(RECENT_KEY, JSON.stringify(list));
}
function forgetRecent(path: string) {
  localStorage.setItem(RECENT_KEY, JSON.stringify(recentFiles().filter((r) => r.path !== path)));
}

function RecentList({ onOpen }: { onOpen(path: string): void }) {
  const list = recentFiles();
  if (!list.length) return <div className="muted">Workbooks you open or save will show up here.</div>;
  return (
    <div className="ox-bs-list">
      {list.map((r) => (
        <button key={r.path} className="ox-bs-row" onClick={() => onOpen(r.path)} title={r.path}>
          {I("sheet", 28)}
          <span>{r.name}<small>{r.path.replace(/[\\/][^\\/]*$/, "")}</small></span>
          <span className="ox-bs-date">{new Date(r.at).toLocaleDateString()}</span>
        </button>
      ))}
    </div>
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
