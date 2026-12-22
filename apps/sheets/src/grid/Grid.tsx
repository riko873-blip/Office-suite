/**
 * The worksheet view: a canvas inside a native scroll container (so mouse
 * wheels, scrollbars and touch momentum all work), with an in-cell editor,
 * column/row resizing, shape/button clicks and data-validation dropdowns.
 */
import { forwardRef, useCallback, useEffect, useImperativeHandle, useLayoutEffect, useMemo, useRef, useState } from "react";
import {
  cellText, formatRange, parseRange, splitSheetRef, MAX_COLS, MAX_ROWS,
  type RangeRef, type Shape, type Worksheet, type DataValidation,
} from "@office/sheets";
import { toggleAnchor } from "../ui/sheetops";
import { buildGeometry, PT_TO_PX, type SheetGeometry } from "./geometry";
import { cellScreenRect, cssFont, headerSizes, hitTest, paint, type SelectionState, type Viewport } from "./paint";

export interface GridHandle {
  focus(): void;
  ensureVisible(row: number, col: number): void;
  /** Rebuild geometry (after structural changes) and repaint. */
  refresh(): void;
  /** Where a cell is on screen (client coordinates). */
  cellRect(row: number, col: number): DOMRect | undefined;
}

export interface EditState {
  row: number;
  col: number;
  text: string;
  /** Where typing happens: in the cell or in the formula bar. */
  where: "cell" | "bar";
}

export interface GridProps {
  ws: Worksheet;
  /** Bumped whenever the workbook changes, to repaint. */
  version: number;
  zoom: number;
  phone: boolean;
  selection: SelectionState;
  onSelect(sel: SelectionState): void;
  edit: EditState | null;
  onEditChange(e: EditState | null): void;
  onCommit(move: "down" | "up" | "right" | "left" | "none"): void;
  onShape(shape: Shape): void;
  onResize(kind: "col" | "row", index: number, px: number): void;
  onKey(e: KeyboardEvent): boolean;
  onScrollCell?(topLeft: string): void;
  /** Right-click: client coordinates and what was hit (the selection is updated first, as in Excel). */
  /** Shift+F8: clicks add to the selection, as if Ctrl were held. */
  addMode?: boolean;
  onContextMenu?(clientX: number, clientY: number, where: "cell" | "colHeader" | "rowHeader" | "corner"): void;
}

type Drag =
  | { kind: "select"; anchor: { row: number; col: number }; add: boolean; base: RangeRef[] }
  | { kind: "cols" | "rows"; anchor: number }
  | { kind: "resize"; axis: "col" | "row"; index: number; start: number; startSize: number; size: number }
  | { kind: "touch"; x: number; y: number; moved: boolean; t: number };

export const Grid = forwardRef<GridHandle, GridProps>(function Grid(props, ref) {
  const { ws, zoom, selection, edit } = props;
  const scrollRef = useRef<HTMLDivElement>(null);
  const spacerRef = useRef<HTMLDivElement>(null);
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const keyRef = useRef<HTMLTextAreaElement>(null);
  const editorRef = useRef<HTMLTextAreaElement>(null);
  const [size, setSize] = useState({ w: 800, h: 600 });
  const [scroll, setScroll] = useState({ x: 0, y: 0 });
  const [hover, setHover] = useState<Shape | undefined>();
  const [cursor, setCursor] = useState("cell");
  const [dropdown, setDropdown] = useState<{ items: string[]; x: number; y: number; w: number } | null>(null);
  const drag = useRef<Drag | null>(null);
  const [resizeGuide, setResizeGuide] = useState<{ axis: "col" | "row"; pos: number } | null>(null);
  const extent = useRef({ rows: 100, cols: 30 });
  const lastTopLeft = useRef<string | undefined>(undefined);
  const propsRef = useRef(props);
  propsRef.current = props;

  const [geomTick, setGeomTick] = useState(0);
  // eslint-disable-next-line react-hooks/exhaustive-deps
  const geom: SheetGeometry = useMemo(() => buildGeometry(ws), [ws, props.version, geomTick]);

  const hdr = useMemo(() => headerSizes(ws, geom, size.h, zoom), [ws, geom, size.h, zoom]);
  const vp: Viewport = useMemo(
    () => ({ width: size.w, height: size.h, dpr: window.devicePixelRatio || 1, zoom, scrollX: scroll.x, scrollY: scroll.y, hdrW: hdr.hdrW, hdrH: hdr.hdrH }),
    [size, zoom, scroll, hdr],
  );
  const vpRef = useRef(vp);
  vpRef.current = vp;
  const geomRef = useRef(geom);
  geomRef.current = geom;

  // ---- sizing and scrolling ----------------------------------------------------------

  const updateSpacer = useCallback(() => {
    const el = scrollRef.current, sp = spacerRef.current;
    if (!el || !sp) return;
    const g = geomRef.current, v = vpRef.current;
    const fr = ws.view.frozenRows, fc = ws.view.frozenCols;
    const fh = fr ? g.rows.pos(fr + 1) * zoom : 0, fw = fc ? g.cols.pos(fc + 1) * zoom : 0;
    const visRows = Math.ceil(el.clientHeight / (g.rows.defaultSize * zoom)) + 1;
    const visCols = Math.ceil(el.clientWidth / (g.cols.defaultSize * zoom)) + 1;
    extent.current.rows = Math.min(MAX_ROWS, Math.max(extent.current.rows, g.usedRows + visRows, fr + visRows));
    extent.current.cols = Math.min(MAX_COLS, Math.max(extent.current.cols, g.usedCols + visCols, fc + visCols));
    // The scrollable pane shows sheet positions [frozen + scroll, ...]; the spacer makes the last row reachable.
    const H = v.hdrH + g.rows.pos(extent.current.rows + 1) * zoom - fh + fh;
    const W = v.hdrW + g.cols.pos(extent.current.cols + 1) * zoom - fw + fw;
    sp.style.width = `${Math.ceil(W)}px`;
    sp.style.height = `${Math.ceil(H)}px`;
  }, [ws, zoom]);

  useLayoutEffect(() => {
    const el = scrollRef.current!;
    const ro = new ResizeObserver(() => setSize({ w: el.clientWidth, h: el.clientHeight }));
    ro.observe(el);
    setSize({ w: el.clientWidth, h: el.clientHeight });
    return () => ro.disconnect();
  }, []);

  useLayoutEffect(updateSpacer, [updateSpacer, geom, size, hdr]);

  /** Scroll so that the sheet's top-left cell (ws.view.topLeftCell) is shown. */
  const scrollToTopLeft = useCallback(() => {
    const el = scrollRef.current;
    if (!el) return;
    const tl = parseRange(ws.view.topLeftCell ?? "") ?? { r1: ws.view.frozenRows + 1, c1: ws.view.frozenCols + 1 };
    const g = geomRef.current;
    const fr = ws.view.frozenRows, fc = ws.view.frozenCols;
    const r = Math.max(tl.r1, fr + 1), c = Math.max(tl.c1, fc + 1);
    extent.current.rows = Math.max(extent.current.rows, r + 60);
    extent.current.cols = Math.max(extent.current.cols, c + 30);
    updateSpacer();
    el.scrollTop = (g.rows.pos(r) - g.rows.pos(fr + 1)) * zoom;
    el.scrollLeft = (g.cols.pos(c) - g.cols.pos(fc + 1)) * zoom;
    lastTopLeft.current = ws.view.topLeftCell;
    setScroll({ x: el.scrollLeft, y: el.scrollTop });
  }, [ws, zoom, updateSpacer]);

  // New sheet: restore its scroll position.
  useLayoutEffect(() => {
    extent.current = { rows: 100, cols: 30 };
    scrollToTopLeft();
    setDropdown(null);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [ws]);

  // A macro moved the window (ActiveWindow.ScrollRow etc.)
  useLayoutEffect(() => {
    if (ws.view.topLeftCell !== lastTopLeft.current) scrollToTopLeft();
  }, [props.version, ws, scrollToTopLeft]);

  const onScroll = () => {
    const el = scrollRef.current!;
    const g = geomRef.current;
    // Grow the scrollable area as the user approaches its end, like Excel.
    let grow = false;
    if (el.scrollTop + el.clientHeight > el.scrollHeight - 400 && extent.current.rows < MAX_ROWS) { extent.current.rows = Math.min(MAX_ROWS, extent.current.rows + 200); grow = true; }
    if (el.scrollLeft + el.clientWidth > el.scrollWidth - 400 && extent.current.cols < MAX_COLS) { extent.current.cols = Math.min(MAX_COLS, extent.current.cols + 20); grow = true; }
    if (grow) updateSpacer();
    setScroll({ x: el.scrollLeft, y: el.scrollTop });
    setDropdown(null);
    const fr = ws.view.frozenRows, fc = ws.view.frozenCols;
    const r = g.rows.indexAt(g.rows.pos(fr + 1) + el.scrollTop / zoom);
    const c = g.cols.indexAt(g.cols.pos(fc + 1) + el.scrollLeft / zoom);
    const tl = formatRange({ r1: r, c1: c, r2: r, c2: c });
    if (tl !== ws.view.topLeftCell) {
      ws.view.topLeftCell = tl;
      lastTopLeft.current = tl;
      props.onScrollCell?.(tl);
    }
  };

  // ---- painting ------------------------------------------------------------------------

  useEffect(() => {
    const cv = canvasRef.current;
    if (!cv) return;
    const w = Math.round(vp.width * vp.dpr), h = Math.round(vp.height * vp.dpr);
    if (cv.width !== w || cv.height !== h) { cv.width = w; cv.height = h; }
    cv.style.width = `${vp.width}px`;
    cv.style.height = `${vp.height}px`;
    const ctx = cv.getContext("2d");
    if (!ctx) return;
    paint(ctx, ws, geom, vp, { selection, hoverShape: hover, editing: !!edit });
  }, [ws, geom, vp, selection, hover, edit, props.version]);

  // Fonts load late; repaint when they arrive.
  useEffect(() => {
    const f = () => setGeomTick((t) => t + 1);
    document.fonts?.addEventListener?.("loadingdone", f);
    return () => document.fonts?.removeEventListener?.("loadingdone", f);
  }, []);

  // ---- imperative API ----------------------------------------------------------------

  const ensureVisible = useCallback((row: number, col: number) => {
    const el = scrollRef.current;
    if (!el) return;
    const g = geomRef.current, v = vpRef.current;
    const fr = ws.view.frozenRows, fc = ws.view.frozenCols;
    if (row > extent.current.rows - 5 || col > extent.current.cols - 3) {
      extent.current.rows = Math.max(extent.current.rows, row + 50);
      extent.current.cols = Math.max(extent.current.cols, col + 10);
      updateSpacer();
    }
    const fh = fr ? g.rows.pos(fr + 1) * zoom : 0, fw = fc ? g.cols.pos(fc + 1) * zoom : 0;
    const paneH = el.clientHeight - v.hdrH - fh, paneW = el.clientWidth - v.hdrW - fw;
    if (row > fr) {
      const top = g.rows.pos(row) * zoom - fh, bottom = g.rows.pos(row + 1) * zoom - fh;
      if (top < el.scrollTop) el.scrollTop = top;
      else if (bottom > el.scrollTop + paneH) el.scrollTop = Math.min(top, bottom - paneH);
    }
    if (col > fc) {
      const left = g.cols.pos(col) * zoom - fw, right = g.cols.pos(col + 1) * zoom - fw;
      if (left < el.scrollLeft) el.scrollLeft = left;
      else if (right > el.scrollLeft + paneW) el.scrollLeft = Math.min(left, right - paneW);
    }
  }, [ws, zoom, updateSpacer]);

  useImperativeHandle(ref, () => ({
    focus: () => (props.phone ? undefined : keyRef.current?.focus({ preventScroll: true })),
    ensureVisible,
    refresh: () => setGeomTick((t) => t + 1),
    cellRect: (row: number, col: number) => {
      const r = cellScreenRect(ws, geomRef.current, vpRef.current, row, col);
      const box = scrollRef.current?.getBoundingClientRect();
      return r && box ? new DOMRect(box.left + r.x, box.top + r.y, r.w, r.h) : undefined;
    },
  }), [ensureVisible, props.phone, ws]);

  // ---- editor --------------------------------------------------------------------------

  const editRect = edit ? cellScreenRect(ws, geom, vp, edit.row, edit.col) : undefined;
  useLayoutEffect(() => {
    if (edit?.where === "cell" && editorRef.current && document.activeElement !== editorRef.current) {
      const ta = editorRef.current;
      ta.focus({ preventScroll: true });
      ta.setSelectionRange(ta.value.length, ta.value.length);
    }
  }, [edit?.where, edit?.row, edit?.col]);

  const onEditorKey = (e: React.KeyboardEvent<HTMLTextAreaElement>) => {
    if (e.key === "Enter" && !e.altKey) { e.preventDefault(); props.onCommit(e.shiftKey ? "up" : "down"); }
    else if (e.key === "Enter" && e.altKey) {
      e.preventDefault();
      const ta = e.currentTarget;
      const s = ta.selectionStart, v = ta.value;
      props.onEditChange({ ...edit!, text: v.slice(0, s) + "\n" + v.slice(ta.selectionEnd) });
      requestAnimationFrame(() => ta.setSelectionRange(s + 1, s + 1));
    } else if (e.key === "Tab") { e.preventDefault(); props.onCommit(e.shiftKey ? "left" : "right"); }
    else if (e.key === "Escape") { e.preventDefault(); props.onEditChange(null); keyRef.current?.focus({ preventScroll: true }); }
    else if (e.key === "F4") {
      e.preventDefault();
      const ta = e.currentTarget, r = toggleAnchor(ta.value, ta.selectionStart);
      if (r) { props.onEditChange({ ...edit!, text: r.text }); requestAnimationFrame(() => ta.setSelectionRange(r.caret, r.caret)); }
    }
  };

  // ---- data validation dropdown -------------------------------------------------------

  const listValidation = useMemo(() => validationAt(ws, selection.active.row, selection.active.col), [ws, selection, props.version]);
  const activeRect = cellScreenRect(ws, geom, vp, selection.active.row, selection.active.col);

  const openDropdown = () => {
    if (!listValidation || !activeRect) return;
    const items = listItems(ws, listValidation);
    setDropdown({ items, x: activeRect.x, y: activeRect.y + activeRect.h, w: Math.max(activeRect.w, 120) });
  };

  // ---- pointer input -------------------------------------------------------------------

  const localXY = (e: { clientX: number; clientY: number }) => {
    const r = scrollRef.current!.getBoundingClientRect();
    return { x: e.clientX - r.left, y: e.clientY - r.top };
  };

  const select = (areas: RangeRef[], active: { row: number; col: number }) => props.onSelect({ areas, active });

  const extendTo = (anchor: { row: number; col: number }, row: number, col: number, base: RangeRef[]) => {
    let a: RangeRef = { r1: Math.min(anchor.row, row), c1: Math.min(anchor.col, col), r2: Math.max(anchor.row, row), c2: Math.max(anchor.col, col) };
    a = expandMerges(geomRef.current, a);
    select([...base, a], anchor);
  };

  const onPointerDown = (e: React.PointerEvent) => {
    if (e.button === 2) return;
    setDropdown(null);
    const { x, y } = localXY(e);
    const v = vpRef.current, g = geomRef.current;
    if (x > v.width || y > v.height) return; // native scrollbar
    if (edit) props.onCommit("none");
    if (e.pointerType === "touch") {
      drag.current = { kind: "touch", x, y, moved: false, t: Date.now() };
      return;
    }
    const hit = hitTest(ws, g, v, x, y);
    if (!hit) return;
    e.preventDefault();
    keyRef.current?.focus({ preventScroll: true });
    const sel = propsRef.current.selection;
    switch (hit.kind) {
      case "shape":
        if (hit.shape.macro) props.onShape(hit.shape);
        return;
      case "corner":
        select([{ r1: 1, c1: 1, r2: MAX_ROWS, c2: MAX_COLS }], sel.active);
        return;
      case "colHeader":
        if (hit.edge) {
          drag.current = { kind: "resize", axis: "col", index: hit.col, start: x, startSize: g.cols.size(hit.col), size: g.cols.size(hit.col) };
          setResizeGuide({ axis: "col", pos: x });
        } else {
          const r = { r1: 1, c1: hit.col, r2: MAX_ROWS, c2: hit.col };
          const first = Math.max(ws.view.frozenRows + 1, geomRef.current.rows.indexAt(0) ?? 1);
          select(e.ctrlKey ? [...sel.areas, r] : [r], { row: e.ctrlKey ? sel.active.row : first, col: hit.col });
          drag.current = { kind: "cols", anchor: hit.col };
        }
        break;
      case "rowHeader":
        if (hit.edge) {
          drag.current = { kind: "resize", axis: "row", index: hit.row, start: y, startSize: g.rows.size(hit.row), size: g.rows.size(hit.row) };
          setResizeGuide({ axis: "row", pos: y });
        } else {
          select(e.ctrlKey ? [...sel.areas, { r1: hit.row, c1: 1, r2: hit.row, c2: MAX_COLS }] : [{ r1: hit.row, c1: 1, r2: hit.row, c2: MAX_COLS }], { row: hit.row, col: 1 });
          drag.current = { kind: "rows", anchor: hit.row };
        }
        break;
      case "cell": {
        if (e.shiftKey) {
          extendTo(sel.active, hit.row, hit.col, sel.areas.slice(0, -1));
          drag.current = { kind: "select", anchor: sel.active, add: false, base: sel.areas.slice(0, -1) };
        } else {
          const base = e.ctrlKey || e.metaKey || props.addMode ? sel.areas : [];
          const m = expandMerges(g, { r1: hit.row, c1: hit.col, r2: hit.row, c2: hit.col });
          select([...base, m], { row: m.r1, col: m.c1 });
          drag.current = { kind: "select", anchor: { row: m.r1, col: m.c1 }, add: !!base.length, base };
        }
      }
    }
    (e.target as Element).setPointerCapture?.(e.pointerId);
  };

  const [noteTip, setNoteTip] = useState<{ k: number; x: number; y: number } | null>(null);
  const onPointerMove = (e: React.PointerEvent) => {
    const { x, y } = localXY(e);
    const d = drag.current;
    const v = vpRef.current, g = geomRef.current;
    if (!d) {
      if (e.pointerType !== "mouse") return;
      const hit = hitTest(ws, g, v, x, y);
      const sh = hit?.kind === "shape" && hit.shape.macro ? hit.shape : undefined;
      if (sh !== hover) setHover(sh);
      const nk = hit?.kind === "cell" && ws.notes.size ? hit.row * 16384 + hit.col - 1 : -1;
      if ((noteTip?.k ?? -1) !== (ws.notes.has(nk) ? nk : -1)) {
        const r = ws.notes.has(nk) && hit?.kind === "cell" ? cellScreenRect(ws, g, v, hit.row, hit.col) : undefined;
        setNoteTip(r ? { k: nk, x: r.x + r.w + 4, y: r.y } : null);
      }
      setCursor(sh ? "pointer" : hit?.kind === "colHeader" && hit.edge ? "col-resize" : hit?.kind === "rowHeader" && hit.edge ? "row-resize" : hit?.kind === "colHeader" ? "s-resize" : hit?.kind === "rowHeader" ? "e-resize" : "cell");
      return;
    }
    if (d.kind === "touch") {
      if (Math.hypot(x - d.x, y - d.y) > 8) d.moved = true;
      return;
    }
    if (d.kind === "resize") {
      const delta = (d.axis === "col" ? x : y) - d.start;
      d.size = Math.max(0, d.startSize + delta / zoom);
      setResizeGuide({ axis: d.axis, pos: d.axis === "col" ? x : y });
      return;
    }
    const hit = hitTest(ws, g, v, Math.max(v.hdrW + 1, Math.min(x, v.width - 1)), Math.max(v.hdrH + 1, Math.min(y, v.height - 1)), false);
    const sel = propsRef.current.selection;
    if (d.kind === "select" && hit?.kind === "cell") {
      extendTo(d.anchor, hit.row, hit.col, d.base);
      autoScroll(x, y);
    } else if (d.kind === "cols") {
      const h = hitTest(ws, g, v, Math.max(v.hdrW + 1, x), 2, false);
      if (h?.kind === "colHeader") select([...sel.areas.slice(0, -1), { r1: 1, c1: Math.min(d.anchor, h.col), r2: MAX_ROWS, c2: Math.max(d.anchor, h.col) }], sel.active);
    } else if (d.kind === "rows") {
      const h = hitTest(ws, g, v, 2, Math.max(v.hdrH + 1, y), false);
      if (h?.kind === "rowHeader") select([...sel.areas.slice(0, -1), { r1: Math.min(d.anchor, h.row), c1: 1, r2: Math.max(d.anchor, h.row), c2: MAX_COLS }], sel.active);
    }
  };

  const autoScroll = (x: number, y: number) => {
    const el = scrollRef.current!;
    const v = vpRef.current;
    if (y > v.height - 10) el.scrollTop += 20;
    else if (y < v.hdrH + 4) el.scrollTop -= 20;
    if (x > v.width - 10) el.scrollLeft += 20;
    else if (x < v.hdrW + 4) el.scrollLeft -= 20;
  };

  const lastTap = useRef<{ t: number; row: number; col: number } | null>(null);

  const onPointerUp = (e: React.PointerEvent) => {
    const d = drag.current;
    drag.current = null;
    if (!d) return;
    if (d.kind === "resize") {
      setResizeGuide(null);
      if (Math.abs(d.size - d.startSize) > 0.5) props.onResize(d.axis, d.index, d.size);
      return;
    }
    if (d.kind === "touch" && !d.moved) {
      const { x, y } = localXY(e);
      const hit = hitTest(ws, geomRef.current, vpRef.current, x, y);
      if (!hit) return;
      if (hit.kind === "shape") { if (hit.shape.macro) props.onShape(hit.shape); return; }
      if (hit.kind === "colHeader") { select([{ r1: 1, c1: hit.col, r2: MAX_ROWS, c2: hit.col }], { row: Math.max(1, ws.view.frozenRows + 1), col: hit.col }); return; }
      if (hit.kind === "rowHeader") { select([{ r1: hit.row, c1: 1, r2: hit.row, c2: MAX_COLS }], { row: hit.row, col: 1 }); return; }
      if (hit.kind !== "cell") return;
      const m = expandMerges(geomRef.current, { r1: hit.row, c1: hit.col, r2: hit.row, c2: hit.col });
      const sel = propsRef.current.selection;
      const again = sel.active.row === m.r1 && sel.active.col === m.c1;
      const now = Date.now();
      if (again && lastTap.current && now - lastTap.current.t < 1500) {
        // Second tap on the selected cell: edit it.
        props.onEditChange({ row: m.r1, col: m.c1, text: editTextOf(ws, m.r1, m.c1), where: "cell" });
      } else select([m], { row: m.r1, col: m.c1 });
      lastTap.current = { t: now, row: m.r1, col: m.c1 };
    }
  };

  const onDoubleClick = (e: React.MouseEvent) => {
    const { x, y } = localXY(e);
    const hit = hitTest(ws, geomRef.current, vpRef.current, x, y);
    if (hit?.kind === "cell") {
      const s = propsRef.current.selection.active;
      props.onEditChange({ row: s.row, col: s.col, text: editTextOf(ws, s.row, s.col), where: "cell" });
    } else if (hit?.kind === "colHeader" && hit.edge) {
      props.onResize("col", hit.col, autoFitWidth(ws, hit.col));
    }
  };

  // ---- keyboard ------------------------------------------------------------------------

  const onKeyDown = (e: React.KeyboardEvent<HTMLTextAreaElement>) => {
    if (dropdown && e.key === "Escape") { setDropdown(null); return; }
    if (e.altKey && e.key === "ArrowDown" && listValidation) { e.preventDefault(); openDropdown(); return; }
    if (props.onKey(e.nativeEvent)) e.preventDefault();
  };

  // Typing into the hidden key sink starts editing with that text (handles IME too).
  const onSinkInput = (e: React.FormEvent<HTMLTextAreaElement>) => {
    const t = e.currentTarget.value;
    e.currentTarget.value = "";
    if (!t) return;
    const a = propsRef.current.selection.active;
    props.onEditChange({ row: a.row, col: a.col, text: t, where: "cell" });
  };

  // ---- render --------------------------------------------------------------------------

  const editStyle = (() => {
    if (!edit || edit.where !== "cell" || !editRect) return undefined;
    const st = ws.workbook.styles.get(ws.styleAt(edit.row, edit.col));
    return {
      left: editRect.x - 1,
      top: editRect.y - 1,
      minWidth: editRect.w + 2,
      minHeight: editRect.h + 2,
      font: cssFont(st.font, zoom),
    } as React.CSSProperties;
  })();

  return (
    <div className="grid-wrap">
      <div
        ref={scrollRef}
        className="grid-scroll"
        onScroll={onScroll}
        onPointerDown={onPointerDown}
        onPointerMove={onPointerMove}
        onPointerUp={onPointerUp}
        onPointerCancel={() => { drag.current = null; setResizeGuide(null); }}
        onDoubleClick={onDoubleClick}
        onContextMenu={(e) => {
          if (!props.onContextMenu) return;
          e.preventDefault();
          const p = localXY(e);
          const hit = hitTest(ws, geomRef.current, vpRef.current, p.x, p.y, false);
          if (!hit || hit.kind === "shape") return;
          const sel = propsRef.current.selection;
          const inSel = (r: number, c: number) => sel.areas.some((a) => r >= a.r1 && r <= a.r2 && c >= a.c1 && c <= a.c2);
          if (hit.kind === "cell" && !inSel(hit.row, hit.col)) select([expandMerges(geomRef.current, { r1: hit.row, c1: hit.col, r2: hit.row, c2: hit.col })], { row: hit.row, col: hit.col });
          if (hit.kind === "colHeader" && !sel.areas.some((a) => a.r1 === 1 && a.r2 === MAX_ROWS && hit.col >= a.c1 && hit.col <= a.c2)) select([{ r1: 1, c1: hit.col, r2: MAX_ROWS, c2: hit.col }], { row: sel.active.row, col: hit.col });
          if (hit.kind === "rowHeader" && !sel.areas.some((a) => a.c1 === 1 && a.c2 === MAX_COLS && hit.row >= a.r1 && hit.row <= a.r2)) select([{ r1: hit.row, c1: 1, r2: hit.row, c2: MAX_COLS }], { row: hit.row, col: sel.active.col });
          props.onContextMenu(e.clientX, e.clientY, hit.kind);
        }}
        style={{ cursor }}
      >
        <div ref={spacerRef} className="grid-spacer">
          <canvas ref={canvasRef} className="grid-canvas" />
        </div>
      </div>
      <textarea
        ref={keyRef}
        className="grid-keysink"
        aria-label="Cell input"
        autoCapitalize="off"
        autoComplete="off"
        spellCheck={false}
        onKeyDown={onKeyDown}
        onInput={onSinkInput}
      />
      {editStyle && (
        <textarea
          ref={editorRef}
          className="grid-editor"
          style={editStyle}
          value={edit!.text}
          spellCheck={false}
          onChange={(e) => props.onEditChange({ ...edit!, text: e.target.value })}
          onKeyDown={onEditorKey}
          onBlur={(e) => {
            // Leaving the editor for the formula bar keeps editing going.
            if ((e.relatedTarget as HTMLElement | null)?.dataset?.formulaBar) return;
          }}
        />
      )}
      {listValidation && activeRect && !edit && (
        <button
          className="grid-dd"
          style={{ left: activeRect.x + activeRect.w + 1, top: activeRect.y + activeRect.h - 18, height: 18 }}
          onPointerDown={(e) => e.stopPropagation()}
          onClick={() => (dropdown ? setDropdown(null) : openDropdown())}
          aria-label="Show list"
        >▾</button>
      )}
      {dropdown && (
        <div className="grid-ddlist" style={{ left: dropdown.x, top: dropdown.y, minWidth: dropdown.w }}>
          {dropdown.items.map((it, i) => (
            <div
              key={i}
              className="grid-dditem"
              onPointerDown={(e) => e.preventDefault()}
              onClick={() => {
                setDropdown(null);
                const a = selection.active;
                props.onEditChange({ row: a.row, col: a.col, text: it, where: "bar" });
                requestAnimationFrame(() => props.onCommit("none"));
              }}
            >{it || "\u00a0"}</div>
          ))}
        </div>
      )}
      {noteTip && ws.notes.has(noteTip.k) && (
        <div className="grid-note" style={{ left: noteTip.x, top: noteTip.y }}>
          {ws.notes.get(noteTip.k)!.author && <b>{ws.notes.get(noteTip.k)!.author}:</b>}
          {ws.notes.get(noteTip.k)!.text}
        </div>
      )}
      {resizeGuide && (
        <div className={`grid-guide ${resizeGuide.axis}`} style={resizeGuide.axis === "col" ? { left: resizeGuide.pos } : { top: resizeGuide.pos }} />
      )}
    </div>
  );
});

// ---- helpers ------------------------------------------------------------------------------

export function expandMerges(geom: SheetGeometry, a: RangeRef): RangeRef {
  let r = { ...a };
  for (let changed = true; changed;) {
    changed = false;
    for (const m of geom.merges) {
      if (m.r2 >= r.r1 && m.r1 <= r.r2 && m.c2 >= r.c1 && m.c1 <= r.c2) {
        const n = { r1: Math.min(r.r1, m.r1), c1: Math.min(r.c1, m.c1), r2: Math.max(r.r2, m.r2), c2: Math.max(r.c2, m.c2) };
        if (n.r1 !== r.r1 || n.c1 !== r.c1 || n.r2 !== r.r2 || n.c2 !== r.c2) { r = n; changed = true; }
      }
    }
  }
  return r;
}

/** Text shown in the editor/formula bar for a cell. */
export function editTextOf(ws: Worksheet, row: number, col: number): string {
  const c = ws.getCell(row, col);
  if (!c) return "";
  if (c.f) return "=" + c.f;
  if (c.v === undefined) return "";
  if (typeof c.v === "boolean") return c.v ? "TRUE" : "FALSE";
  if (typeof c.v === "number") {
    const fmt = ws.workbook.styles.get(c.s).numFmt;
    if (/[dmyhs]/i.test(fmt.replace(/"[^"]*"|\[[^\]]*\]/g, "")) && !/^[#0.,%]+$/.test(fmt) && fmt !== "General") {
      // Dates show as dates; keep it simple and use the cell's text when it parses back.
      const t = cellText(ws, row, col);
      if (t && !/#/.test(t)) return t;
    }
    if (/%$/.test(fmt)) return `${+(c.v * 100).toPrecision(15)}%`;
    return String(+c.v.toPrecision(15));
  }
  return String(c.v);
}

export function validationAt(ws: Worksheet, row: number, col: number): DataValidation | undefined {
  return ws.validations.find((v) => v.type === "list" && !v.showDropDown && v.ranges.some((r) => row >= r.r1 && row <= r.r2 && col >= r.c1 && col <= r.c2));
}

export function listItems(ws: Worksheet, v: DataValidation): string[] {
  const f = (v.formula1 ?? "").trim();
  if (f.startsWith('"')) return f.slice(1, -1).split(",").map((s) => s.trim());
  let ref = f.replace(/^=/, "");
  const wb = ws.workbook;
  const name = wb.findName(ref, wb.sheets.indexOf(ws));
  if (name) ref = name.ref;
  const { sheet, ref: addr } = splitSheetRef(ref);
  const src = sheet ? wb.sheet(sheet) : ws;
  const r = parseRange(addr);
  if (!src || !r) return [];
  const out: string[] = [];
  for (let row = r.r1; row <= Math.min(r.r2, r.r1 + 2000); row++) for (let c = r.c1; c <= r.c2; c++) out.push(cellText(src, row, c));
  // Excel lists blanks too, but trailing blanks just clutter the list.
  while (out.length && !out[out.length - 1]) out.pop();
  return out;
}

let measureCtx: CanvasRenderingContext2D | null = null;
export function autoFitWidth(ws: Worksheet, col: number): number {
  measureCtx ??= document.createElement("canvas").getContext("2d");
  let max = 0;
  for (const [k, c] of ws.cells) {
    if ((k % 16384) + 1 !== col || c.v === undefined) continue;
    const row = Math.floor(k / 16384);
    measureCtx!.font = cssFont(ws.workbook.styles.get(c.s).font);
    max = Math.max(max, measureCtx!.measureText(cellText(ws, row, col)).width);
  }
  return max ? Math.ceil(max + 10) : 64;
}

export { PT_TO_PX };
