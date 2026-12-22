/**
 * Canvas renderer for a worksheet: fills, gridlines, borders, text (with
 * overflow, wrapping and alignment), merged cells, shapes and buttons,
 * headers, frozen panes and the selection.
 */
import { formatGeneral, formatValue } from "@office/numfmt";
import {
  CellError, colToLetters, resolveColor,
  type BorderEdge, type RangeRef, type Shape, type Style, type Worksheet, type Font,
} from "@office/sheets";
import { PT_TO_PX, type SheetGeometry } from "./geometry";

export interface Viewport {
  width: number;
  height: number;
  dpr: number;
  zoom: number;
  /** Scroll offset of the scrollable pane, in zoomed CSS px. */
  scrollX: number;
  scrollY: number;
  hdrW: number;
  hdrH: number;
}

export interface Pane {
  /** Screen rectangle. */
  x: number;
  y: number;
  w: number;
  h: number;
  /** Sheet position (zoomed px) shown at the pane's top-left. */
  sx: number;
  sy: number;
  frozenRow: boolean;
  frozenCol: boolean;
}

export interface SelectionState {
  areas: RangeRef[];
  active: { row: number; col: number };
}

const HEADER_FONT = "11.5px 'Segoe UI', system-ui, sans-serif";
const GRID = "#e1e1e1";
const ACCENT = "#1a7f4b";

export function headerSizes(ws: Worksheet, geom: SheetGeometry, height: number, zoom: number): { hdrW: number; hdrH: number } {
  if (ws.view.showHeaders === false) return { hdrW: 0, hdrH: 0 };
  const lastRow = geom.rows.indexAt(height / zoom + 2000);
  const digits = String(Math.max(lastRow, 999)).length;
  return { hdrW: 12 + digits * 8, hdrH: 22 };
}

export function panesFor(ws: Worksheet, geom: SheetGeometry, vp: Viewport): Pane[] {
  const fr = ws.view.frozenRows, fc = ws.view.frozenCols, z = vp.zoom;
  const fh = fr > 0 ? geom.rows.pos(fr + 1) * z : 0;
  const fw = fc > 0 ? geom.cols.pos(fc + 1) * z : 0;
  const colsP: [number, number, number, boolean][] = []; // x, w, sx, frozen
  const rowsP: [number, number, number, boolean][] = [];
  if (fc > 0) colsP.push([vp.hdrW, Math.min(fw, vp.width - vp.hdrW), 0, true]);
  colsP.push([vp.hdrW + fw, Math.max(0, vp.width - vp.hdrW - fw), fw + vp.scrollX, false]);
  if (fr > 0) rowsP.push([vp.hdrH, Math.min(fh, vp.height - vp.hdrH), 0, true]);
  rowsP.push([vp.hdrH + fh, Math.max(0, vp.height - vp.hdrH - fh), fh + vp.scrollY, false]);
  const out: Pane[] = [];
  for (const [y, h, sy, frR] of rowsP) for (const [x, w, sx, frC] of colsP) out.push({ x, y, w, h, sx, sy, frozenRow: frR, frozenCol: frC });
  return out;
}

/** Rows/cols visible in a pane. */
function paneRange(ws: Worksheet, geom: SheetGeometry, p: Pane, z: number): RangeRef {
  const fr = ws.view.frozenRows, fc = ws.view.frozenCols;
  let r1 = geom.rows.indexAt(p.sy / z), r2 = geom.rows.indexAt((p.sy + p.h) / z);
  let c1 = geom.cols.indexAt(p.sx / z), c2 = geom.cols.indexAt((p.sx + p.w) / z);
  if (p.frozenRow) { r1 = 1; r2 = Math.min(r2, fr); } else r1 = Math.max(r1, fr + 1);
  if (p.frozenCol) { c1 = 1; c2 = Math.min(c2, fc); } else c1 = Math.max(c1, fc + 1);
  return { r1, c1, r2, c2 };
}

// ---- colours and fonts ------------------------------------------------------------------

function colorOf(ws: Worksheet, c: Style["fill"]["fg"]): string | undefined {
  const hex = resolveColor(c, ws.workbook.themeColors, ws.workbook.indexedColors);
  return hex ? `#${hex}` : undefined;
}

function fillOf(ws: Worksheet, st: Style): string | undefined {
  const f = st.fill;
  if (!f || f.pattern === "none") return undefined;
  if (f.pattern === "solid") return colorOf(ws, f.fg) ?? colorOf(ws, f.bg);
  return colorOf(ws, f.fg) ?? colorOf(ws, f.bg) ?? "#d9d9d9";
}

const FALLBACKS = "'Segoe UI', Carlito, Arial, sans-serif";
export function cssFont(f: Font, scale = 1): string {
  const px = (f.size || 11) * PT_TO_PX * scale;
  return `${f.italic ? "italic " : ""}${f.bold ? "bold " : ""}${px.toFixed(2)}px "${f.name || "Calibri"}", Calibri, ${FALLBACKS}`;
}

// ---- cell text ---------------------------------------------------------------------

/** Sheets showing formulas instead of their results (Formulas > Show Formulas). */
export const showFormulas = new WeakSet<Worksheet>();

export function displayText(ws: Worksheet, row: number, col: number, st: Style): { text: string; color?: string; numeric: boolean } | undefined {
  const cell = ws.getCell(row, col);
  if (cell?.f && showFormulas.has(ws)) return { text: "=" + cell.f, numeric: false };
  if (!cell || cell.v === undefined || cell.v === "") return undefined;
  const v = cell.v;
  if (v instanceof CellError) return { text: v.code, numeric: false };
  const r = formatValue(v, st.numFmt || "General", { mode: "excel" });
  return { text: r.text, color: r.color, numeric: typeof v === "number" };
}

function edgeColor(ws: Worksheet, e: BorderEdge): string {
  return colorOf(ws, e.color) ?? "#000";
}

function strokeEdge(ctx: CanvasRenderingContext2D, ws: Worksheet, e: BorderEdge, x1: number, y1: number, x2: number, y2: number, vertical: boolean): void {
  ctx.strokeStyle = edgeColor(ws, e);
  let w = 1;
  let dash: number[] = [];
  switch (e.style) {
    case "medium": w = 2; break;
    case "thick": w = 3; break;
    case "hair": dash = [1, 1]; break;
    case "dotted": dash = [1, 2]; break;
    case "dashed": dash = [3, 2]; break;
    case "mediumDashed": w = 2; dash = [6, 2]; break;
    case "dashDot": dash = [6, 2, 2, 2]; break;
    case "mediumDashDot": case "slantDashDot": w = 2; dash = [6, 2, 2, 2]; break;
    case "dashDotDot": dash = [6, 2, 2, 2, 2, 2]; break;
    case "mediumDashDotDot": w = 2; dash = [6, 2, 2, 2, 2, 2]; break;
  }
  ctx.setLineDash(dash);
  if (e.style === "double") {
    ctx.lineWidth = 1;
    ctx.beginPath();
    if (vertical) { ctx.moveTo(x1 - 1, y1); ctx.lineTo(x2 - 1, y2); ctx.moveTo(x1 + 1, y1); ctx.lineTo(x2 + 1, y2); }
    else { ctx.moveTo(x1, y1 - 1); ctx.lineTo(x2, y2 - 1); ctx.moveTo(x1, y1 + 1); ctx.lineTo(x2, y2 + 1); }
    ctx.stroke();
    return;
  }
  ctx.lineWidth = w;
  ctx.beginPath();
  ctx.moveTo(x1, y1);
  ctx.lineTo(x2, y2);
  ctx.stroke();
}

function wrapLines(ctx: CanvasRenderingContext2D, text: string, maxW: number): string[] {
  const out: string[] = [];
  for (const para of text.split(/\r?\n/)) {
    const words = para.split(/(\s+)/);
    let line = "";
    for (const w of words) {
      const t = line + w;
      if (line && ctx.measureText(t.trimEnd()).width > maxW) {
        out.push(line.trimEnd());
        line = w.trimStart();
        // Break very long words.
        while (line && ctx.measureText(line).width > maxW && line.length > 1) {
          let n = line.length - 1;
          while (n > 1 && ctx.measureText(line.slice(0, n)).width > maxW) n--;
          out.push(line.slice(0, n));
          line = line.slice(n);
        }
      } else line = t;
    }
    out.push(line.trimEnd());
  }
  return out;
}

interface TextBox { x: number; y: number; w: number; h: number }

function drawCellText(
  ctx: CanvasRenderingContext2D, ws: Worksheet, geom: SheetGeometry, row: number, col: number, st: Style,
  box: TextBox, maxCol: number, minCol: number, merged: boolean,
): void {
  const t = displayText(ws, row, col, st);
  if (!t) return;
  const al = st.alignment ?? {};
  const font = st.font;
  ctx.font = cssFont(font);
  const color = t.color ? namedColor(t.color) : colorOf(ws, font.color) ?? "#000";
  const pad = 3 + (al.indent ?? 0) * 9;
  let text = t.text;
  const cell = ws.getCell(row, col);
  let h = al.horizontal ?? "general";
  if (h === "general") h = t.numeric ? "right" : typeof cell?.v === "boolean" || cell?.v instanceof CellError ? "center" : "left";
  if (h === "fill") { const one = ctx.measureText(text).width || 1; text = text.repeat(Math.max(1, Math.floor((box.w - 2) / one))); h = "left"; }
  const wrap = al.wrapText || h === "justify" || h === "distributed";
  const fontPx = (font.size || 11) * PT_TO_PX;
  const lineH = fontPx * 1.22;
  let lines: string[];
  let left = box.x, right = box.x + box.w;
  if (wrap) lines = wrapLines(ctx, text, Math.max(4, box.w - pad * 2));
  else {
    lines = [text.replace(/\r?\n/g, " ")];
    const width = ctx.measureText(lines[0]).width;
    if (t.numeric && width > box.w - 4) {
      // Numbers never spill into neighbours: shrink General, else ####.
      const v = cell!.v as number;
      let fitted: string | undefined;
      if ((st.numFmt || "General") === "General" && Math.abs(v) < 1e15) {
        for (let p = 10; p >= 1 && !fitted; p--) {
          const s = formatGeneral(Number(v.toPrecision(p)));
          if (ctx.measureText(s).width <= box.w - 4) fitted = s;
        }
      }
      lines = [fitted ?? "#".repeat(Math.max(1, Math.floor((box.w - 4) / Math.max(1, ctx.measureText("#").width))))];
    } else if (!merged && width > box.w - pad && !t.numeric) {
      // Text overflows into empty neighbours.
      const needR = h === "left" ? width + pad - box.w : h === "center" ? (width - box.w) / 2 + pad : 0;
      const needL = h === "right" ? width + pad - box.w : h === "center" ? (width - box.w) / 2 + pad : 0;
      let ext = 0;
      for (let c = col + 1; c <= maxCol && ext < needR; c++) {
        if (!isEmpty(ws, geom, row, c)) break;
        ext += geom.cols.size(c);
      }
      right = Math.max(right, box.x + box.w + ext);
      ext = 0;
      for (let c = col - 1; c >= minCol && ext < needL; c--) {
        if (!isEmpty(ws, geom, row, c)) break;
        ext += geom.cols.size(c);
      }
      left = Math.min(left, box.x - ext);
    }
  }
  ctx.save();
  ctx.beginPath();
  ctx.rect(left, box.y, right - left, box.h);
  ctx.clip();
  ctx.fillStyle = color;
  const totalH = lines.length * lineH;
  const v = al.vertical ?? "bottom";
  let y0 = v === "top" ? box.y + 1 : v === "center" ? box.y + (box.h - totalH) / 2 : box.y + box.h - totalH - 1;
  ctx.textBaseline = "alphabetic";
  for (const line of lines) {
    const baseline = y0 + lineH * 0.8;
    const w = ctx.measureText(line).width;
    let x: number;
    if (h === "right") x = box.x + box.w - pad - w;
    else if (h === "center" || h === "centerContinuous") x = box.x + (box.w - w) / 2;
    else x = box.x + pad;
    ctx.fillText(line, x, baseline);
    if (font.underline || font.strike) {
      ctx.fillRect(x, font.strike ? baseline - fontPx * 0.3 : baseline + 1.5, w, 1);
      if (font.underline === "double" || font.underline === "doubleAccounting") ctx.fillRect(x, baseline + 3.5, w, 1);
    }
    y0 += lineH;
  }
  ctx.restore();
}

function namedColor(c: string): string {
  const m: Record<string, string> = { black: "#000", blue: "#0000ff", cyan: "#00ffff", green: "#00ff00", magenta: "#ff00ff", red: "#ff0000", white: "#fff", yellow: "#ffff00" };
  return m[c.toLowerCase()] ?? (c.startsWith("#") ? c : "#000");
}

function isEmpty(ws: Worksheet, geom: SheetGeometry, r: number, c: number): boolean {
  const cell = ws.getCell(r, c);
  return (!cell || cell.v === undefined || cell.v === "") && !geom.mergeAt.has(r * 16384 + c - 1);
}

// ---- shapes ----------------------------------------------------------------------------

export function shapeRect(s: Shape): { x: number; y: number; w: number; h: number } {
  return { x: s.left * PT_TO_PX, y: s.top * PT_TO_PX, w: s.width * PT_TO_PX, h: s.height * PT_TO_PX };
}

function roundRectPath(ctx: CanvasRenderingContext2D, x: number, y: number, w: number, h: number, r: number): void {
  ctx.beginPath();
  ctx.moveTo(x + r, y);
  ctx.arcTo(x + w, y, x + w, y + h, r);
  ctx.arcTo(x + w, y + h, x, y + h, r);
  ctx.arcTo(x, y + h, x, y, r);
  ctx.arcTo(x, y, x + w, y, r);
  ctx.closePath();
}

function drawShape(ctx: CanvasRenderingContext2D, s: Shape, hover: boolean): void {
  if (s.visible === false) return;
  const { x, y, w, h } = shapeRect(s);
  const button = s.kind === "button";
  ctx.save();
  if (button) {
    const g = ctx.createLinearGradient(0, y, 0, y + h);
    g.addColorStop(0, hover ? "#f7f7f7" : "#fdfdfd");
    g.addColorStop(1, hover ? "#dcdcdc" : "#e6e6e6");
    roundRectPath(ctx, x + 0.5, y + 0.5, w - 1, h - 1, 3);
    ctx.fillStyle = g;
    ctx.fill();
    ctx.strokeStyle = "#8a8a8a";
    ctx.lineWidth = 1;
    ctx.stroke();
  } else {
    switch (s.kind) {
      case "roundRect": roundRectPath(ctx, x, y, w, h, Math.min(w, h) * 0.1667); break;
      case "ellipse": ctx.beginPath(); ctx.ellipse(x + w / 2, y + h / 2, w / 2, h / 2, 0, 0, Math.PI * 2); break;
      default: ctx.beginPath(); ctx.rect(x, y, w, h);
    }
    if (s.fill) { ctx.fillStyle = `#${s.fill}`; ctx.fill(); }
    if (hover && s.macro) { ctx.fillStyle = "rgba(255,255,255,0.15)"; ctx.fill(); }
    if (s.line) { ctx.strokeStyle = `#${s.line}`; ctx.lineWidth = (s.lineWeight ?? 0.75) * PT_TO_PX; ctx.setLineDash([]); ctx.stroke(); }
  }
  if (s.text) {
    const size = s.fontSize ?? (button ? 10 : 11);
    const font: Font = { name: s.fontName ?? "Calibri", size, bold: s.fontBold };
    ctx.font = cssFont(font);
    ctx.fillStyle = s.fontColor ? `#${s.fontColor}` : "#000";
    const insetX = button ? 3 : 7.2 * PT_TO_PX, insetY = button ? 2 : 3.6 * PT_TO_PX;
    ctx.beginPath();
    ctx.rect(x, y, w, h);
    ctx.clip();
    const lines = wrapLines(ctx, s.text, Math.max(4, w - insetX * 2));
    const lineH = size * PT_TO_PX * 1.2;
    const total = lines.length * lineH;
    const va = button ? "middle" : s.vAlign ?? "top";
    let ty = va === "middle" ? y + (h - total) / 2 : va === "bottom" ? y + h - insetY - total : y + insetY;
    const ha = button ? "center" : s.hAlign ?? "left";
    for (const line of lines) {
      const lw = ctx.measureText(line).width;
      const tx = ha === "center" ? x + (w - lw) / 2 : ha === "right" ? x + w - insetX - lw : x + insetX;
      ctx.fillText(line, tx, ty + lineH * 0.8);
      ty += lineH;
    }
  }
  ctx.restore();
}

// ---- main paint ------------------------------------------------------------------------

export interface PaintOptions {
  selection: SelectionState;
  hoverShape?: Shape;
  /** Hide the active cell's text while the in-cell editor covers it. */
  editing?: boolean;
}

export function paint(ctx: CanvasRenderingContext2D, ws: Worksheet, geom: SheetGeometry, vp: Viewport, opts: PaintOptions): void {
  const z = vp.zoom;
  ctx.setTransform(vp.dpr, 0, 0, vp.dpr, 0, 0);
  ctx.fillStyle = "#fff";
  ctx.fillRect(0, 0, vp.width, vp.height);
  const panes = panesFor(ws, geom, vp);
  const styles = ws.workbook.styles;

  for (const p of panes) {
    if (p.w <= 0 || p.h <= 0) continue;
    const vr = paneRange(ws, geom, p, z);
    ctx.save();
    ctx.beginPath();
    ctx.rect(p.x, p.y, p.w, p.h);
    ctx.clip();
    ctx.translate(p.x - p.sx, p.y - p.sy);
    ctx.scale(z, z);
    const X = (c: number) => geom.cols.pos(c), Y = (r: number) => geom.rows.pos(r);

    // Gridlines
    if (ws.view.showGridLines) {
      ctx.strokeStyle = GRID;
      ctx.lineWidth = 1 / z;
      ctx.beginPath();
      const top = Y(vr.r1), bottom = Y(vr.r2 + 1), left = X(vr.c1), right = X(vr.c2 + 1);
      for (let c = vr.c1; c <= vr.c2; c++) { const x = X(c + 1) - 0.5 / z; ctx.moveTo(x, top); ctx.lineTo(x, bottom); }
      for (let r = vr.r1; r <= vr.r2; r++) { const y = Y(r + 1) - 0.5 / z; ctx.moveTo(left, y); ctx.lineTo(right, y); }
      ctx.stroke();
    }

    // Fills
    for (let r = vr.r1; r <= vr.r2; r++) {
      const h = geom.rows.size(r);
      if (!h) continue;
      const y = Y(r);
      for (let c = vr.c1; c <= vr.c2; c++) {
        const w = geom.cols.size(c);
        if (!w || geom.mergeAt.has(r * 16384 + c - 1)) continue;
        const fill = fillOf(ws, styles.get(ws.styleAt(r, c)));
        if (fill) { ctx.fillStyle = fill; ctx.fillRect(X(c), y, w, h); }
      }
    }
    const merges = geom.merges.filter((m) => m.r2 >= vr.r1 && m.r1 <= vr.r2 && m.c2 >= vr.c1 && m.c1 <= vr.c2);
    for (const m of merges) {
      ctx.fillStyle = fillOf(ws, styles.get(ws.styleAt(m.r1, m.c1))) ?? "#fff";
      ctx.fillRect(X(m.c1), Y(m.r1), X(m.c2 + 1) - X(m.c1) - 1 / z, Y(m.r2 + 1) - Y(m.r1) - 1 / z);
    }

    // Borders
    for (let r = vr.r1; r <= vr.r2; r++) {
      const h = geom.rows.size(r);
      if (!h) continue;
      const y = Y(r);
      for (let c = vr.c1; c <= vr.c2; c++) {
        const w = geom.cols.size(c);
        if (!w) continue;
        const b = styles.get(ws.styleAt(r, c)).border;
        if (!b || (!b.left && !b.right && !b.top && !b.bottom)) continue;
        const x = X(c);
        if (b.top) strokeEdge(ctx, ws, b.top, x - 0.5, y - 0.5, x + w - 0.5, y - 0.5, false);
        if (b.bottom) strokeEdge(ctx, ws, b.bottom, x - 0.5, y + h - 0.5, x + w - 0.5, y + h - 0.5, false);
        if (b.left) strokeEdge(ctx, ws, b.left, x - 0.5, y - 0.5, x - 0.5, y + h - 0.5, true);
        if (b.right) strokeEdge(ctx, ws, b.right, x + w - 0.5, y - 0.5, x + w - 0.5, y + h - 0.5, true);
      }
    }
    ctx.setLineDash([]);

    // Text
    const active = opts.selection.active;
    // Look a little beyond the pane for text that spills in from off-screen cells.
    const scanL = Math.max(p.frozenCol ? 1 : ws.view.frozenCols + 1, vr.c1 - 12);
    const scanR = p.frozenCol ? vr.c2 : vr.c2 + 12;
    for (let r = vr.r1; r <= vr.r2; r++) {
      const h = geom.rows.size(r);
      if (!h) continue;
      const y = Y(r);
      for (let c = scanL; c <= scanR; c++) {
        const w = geom.cols.size(c);
        if (!w) continue;
        if (geom.mergeAt.has(r * 16384 + c - 1)) continue;
        if (opts.editing && r === active.row && c === active.col) continue;
        const cell = ws.getCell(r, c);
        if (!cell || cell.v === undefined || cell.v === "") continue;
        drawCellText(ctx, ws, geom, r, c, styles.get(cell.s), { x: X(c), y, w, h }, scanR, scanL, false);
      }
    }
    for (const m of merges) {
      if (opts.editing && m.r1 === active.row && m.c1 === active.col) continue;
      const cell = ws.getCell(m.r1, m.c1);
      if (!cell) continue;
      const box = { x: X(m.c1), y: Y(m.r1), w: X(m.c2 + 1) - X(m.c1), h: Y(m.r2 + 1) - Y(m.r1) };
      drawCellText(ctx, ws, geom, m.r1, m.c1, styles.get(cell.s), box, m.c2, m.c1, true);
    }

    // Note indicators (red triangle in the top-right corner)
    if (ws.notes.size) {
      ctx.fillStyle = "#c4314b";
      const t = 6 / z;
      for (const k of ws.notes.keys()) {
        const r = Math.floor(k / 16384), c = (k % 16384) + 1;
        if (r < vr.r1 || r > vr.r2 || c < vr.c1 || c > vr.c2 || !geom.cols.size(c) || !geom.rows.size(r)) continue;
        const xr = X(c + 1) - 1 / z, yt = Y(r);
        ctx.beginPath(); ctx.moveTo(xr - t, yt); ctx.lineTo(xr, yt); ctx.lineTo(xr, yt + t); ctx.closePath(); ctx.fill();
      }
    }

    // Shapes
    for (const s of ws.shapes) drawShape(ctx, s, s === opts.hoverShape);

    // Selection
    drawSelection(ctx, geom, opts.selection, z);
    ctx.restore();
  }

  // Frozen-pane dividers
  const fr = ws.view.frozenRows, fc = ws.view.frozenCols;
  ctx.fillStyle = "#9e9e9e";
  if (fr > 0) ctx.fillRect(vp.hdrW, vp.hdrH + geom.rows.pos(fr + 1) * z - 1, vp.width, 1);
  if (fc > 0) ctx.fillRect(vp.hdrW + geom.cols.pos(fc + 1) * z - 1, vp.hdrH, 1, vp.height);

  if (vp.hdrW > 0) drawHeaders(ctx, ws, geom, vp, panes, opts.selection);
}

function drawSelection(ctx: CanvasRenderingContext2D, geom: SheetGeometry, sel: SelectionState, z: number): void {
  const X = (c: number) => geom.cols.pos(c), Y = (r: number) => geom.rows.pos(r);
  const rectOf = (a: RangeRef) => ({ x: X(a.c1), y: Y(a.r1), w: X(a.c2 + 1) - X(a.c1), h: Y(a.r2 + 1) - Y(a.r1) });
  const single = sel.areas.length === 1 && sel.areas[0].r1 === sel.areas[0].r2 && sel.areas[0].c1 === sel.areas[0].c2;
  const ac = sel.active;
  const am = geom.mergeAt.get(ac.row * 16384 + ac.col - 1) ?? { r1: ac.row, c1: ac.col, r2: ac.row, c2: ac.col };
  const isMergeOnly = sel.areas.length === 1 && sel.areas[0].r1 === am.r1 && sel.areas[0].c1 === am.c1 && sel.areas[0].r2 === am.r2 && sel.areas[0].c2 === am.c2;
  if (!single && !isMergeOnly) {
    // Shade the selection but leave the active cell white (even-odd hole).
    ctx.fillStyle = "rgba(26,127,75,0.12)";
    ctx.beginPath();
    for (const a of sel.areas) { const r = rectOf(a); ctx.rect(r.x, r.y, r.w, r.h); }
    const r = rectOf(am);
    ctx.rect(r.x, r.y, r.w, r.h);
    ctx.fill("evenodd");
  }
  ctx.strokeStyle = ACCENT;
  ctx.lineWidth = 2 / z;
  for (const a of sel.areas.length === 1 ? [isMergeOnly ? am : sel.areas[0]] : sel.areas) {
    const r = rectOf(a);
    ctx.strokeRect(r.x - 0.5 / z, r.y - 0.5 / z, r.w, r.h);
  }
  if (sel.areas.length > 1) {
    ctx.lineWidth = 1 / z;
    const r = rectOf(am);
    ctx.strokeRect(r.x, r.y, r.w - 1 / z, r.h - 1 / z);
  }
}

function drawHeaders(ctx: CanvasRenderingContext2D, ws: Worksheet, geom: SheetGeometry, vp: Viewport, panes: Pane[], sel: SelectionState): void {
  const z = vp.zoom;
  const selCols = new Set<number>(), selRows = new Set<number>();
  for (const a of sel.areas) {
    for (let c = a.c1; c <= Math.min(a.c2, a.c1 + 300); c++) selCols.add(c);
    for (let r = a.r1; r <= Math.min(a.r2, a.r1 + 300); r++) selRows.add(r);
  }
  ctx.font = HEADER_FONT;
  ctx.textBaseline = "middle";
  // Column headers
  ctx.fillStyle = "#f5f5f5";
  ctx.fillRect(0, 0, vp.width, vp.hdrH);
  ctx.fillRect(0, 0, vp.hdrW, vp.height);
  const seenCol = new Set<string>(), seenRow = new Set<string>();
  for (const p of panes) {
    const vr = paneRange(ws, geom, p, z);
    const ck = `${p.x}`;
    if (!seenCol.has(ck)) {
      seenCol.add(ck);
      ctx.save();
      ctx.beginPath();
      ctx.rect(p.x, 0, p.w, vp.hdrH);
      ctx.clip();
      for (let c = vr.c1; c <= vr.c2; c++) {
        const w = geom.cols.size(c) * z;
        if (!w) continue;
        const x = p.x - p.sx + geom.cols.pos(c) * z;
        const on = selCols.has(c);
        if (on) { ctx.fillStyle = "#d3e3d9"; ctx.fillRect(x, 0, w, vp.hdrH); ctx.fillStyle = ACCENT; ctx.fillRect(x, vp.hdrH - 2, w, 2); }
        ctx.fillStyle = "#d4d4d4";
        ctx.fillRect(x + w - 1, 0, 1, vp.hdrH);
        ctx.fillStyle = on ? "#145a32" : "#444";
        ctx.textAlign = "center";
        ctx.fillText(colToLetters(c), x + w / 2, vp.hdrH / 2 + 1);
      }
      ctx.restore();
    }
    const rk = `${p.y}`;
    if (!seenRow.has(rk)) {
      seenRow.add(rk);
      ctx.save();
      ctx.beginPath();
      ctx.rect(0, p.y, vp.hdrW, p.h);
      ctx.clip();
      for (let r = vr.r1; r <= vr.r2; r++) {
        const h = geom.rows.size(r) * z;
        if (!h) continue;
        const y = p.y - p.sy + geom.rows.pos(r) * z;
        const on = selRows.has(r);
        if (on) { ctx.fillStyle = "#d3e3d9"; ctx.fillRect(0, y, vp.hdrW, h); ctx.fillStyle = ACCENT; ctx.fillRect(vp.hdrW - 2, y, 2, h); }
        ctx.fillStyle = "#d4d4d4";
        ctx.fillRect(0, y + h - 1, vp.hdrW, 1);
        ctx.fillStyle = on ? "#145a32" : "#444";
        ctx.textAlign = "right";
        if (h > 8) ctx.fillText(String(r), vp.hdrW - 5, y + h / 2 + 1);
      }
      ctx.restore();
    }
  }
  ctx.textAlign = "left";
  ctx.fillStyle = "#c8c8c8";
  ctx.fillRect(0, vp.hdrH - 1, vp.width, 1);
  ctx.fillRect(vp.hdrW - 1, 0, 1, vp.height);
  ctx.fillStyle = "#f5f5f5";
  ctx.fillRect(0, 0, vp.hdrW - 1, vp.hdrH - 1);
  // Select-all triangle in the corner, as in Excel.
  ctx.fillStyle = "#b4b4b4";
  ctx.beginPath();
  ctx.moveTo(vp.hdrW - 4, vp.hdrH - 4);
  ctx.lineTo(vp.hdrW - 4, Math.max(3, vp.hdrH - 14));
  ctx.lineTo(Math.max(3, vp.hdrW - 14), vp.hdrH - 4);
  ctx.closePath();
  ctx.fill();
}

// ---- hit testing -----------------------------------------------------------------------

export type Hit =
  | { kind: "cell"; row: number; col: number; pane: Pane }
  | { kind: "shape"; shape: Shape; pane: Pane }
  | { kind: "colHeader"; col: number; edge: boolean }
  | { kind: "rowHeader"; row: number; edge: boolean }
  | { kind: "corner" };

export function hitTest(ws: Worksheet, geom: SheetGeometry, vp: Viewport, x: number, y: number, withShapes = true): Hit | undefined {
  const z = vp.zoom;
  if (x < vp.hdrW && y < vp.hdrH) return { kind: "corner" };
  const panes = panesFor(ws, geom, vp);
  if (y < vp.hdrH) {
    const p = panes.find((p) => x >= p.x && x < p.x + p.w);
    if (!p) return undefined;
    const sx = (x - p.x + p.sx) / z;
    const col = geom.cols.indexAt(sx);
    const right = geom.cols.pos(col + 1);
    const left = geom.cols.pos(col);
    if (Math.abs(sx - right) * z <= 4) return { kind: "colHeader", col, edge: true };
    if (Math.abs(sx - left) * z <= 4 && col > 1) return { kind: "colHeader", col: prevVisible(geom.cols, col), edge: true };
    return { kind: "colHeader", col, edge: false };
  }
  if (x < vp.hdrW) {
    const p = panes.find((p) => y >= p.y && y < p.y + p.h);
    if (!p) return undefined;
    const sy = (y - p.y + p.sy) / z;
    const row = geom.rows.indexAt(sy);
    if (Math.abs(sy - geom.rows.pos(row + 1)) * z <= 3) return { kind: "rowHeader", row, edge: true };
    if (Math.abs(sy - geom.rows.pos(row)) * z <= 3 && row > 1) return { kind: "rowHeader", row: prevVisible(geom.rows, row), edge: true };
    return { kind: "rowHeader", row, edge: false };
  }
  const p = panes.find((p) => x >= p.x && x < p.x + p.w && y >= p.y && y < p.y + p.h);
  if (!p) return undefined;
  const sx = (x - p.x + p.sx) / z, sy = (y - p.y + p.sy) / z;
  if (withShapes) {
    for (let i = ws.shapes.length - 1; i >= 0; i--) {
      const s = ws.shapes[i];
      if (s.visible === false) continue;
      const r = shapeRect(s);
      if (sx >= r.x && sx <= r.x + r.w && sy >= r.y && sy <= r.y + r.h) return { kind: "shape", shape: s, pane: p };
    }
  }
  let row = geom.rows.indexAt(sy), col = geom.cols.indexAt(sx);
  if (!p.frozenRow) row = Math.max(row, ws.view.frozenRows + 1);
  if (!p.frozenCol) col = Math.max(col, ws.view.frozenCols + 1);
  return { kind: "cell", row, col, pane: p };
}

function prevVisible(axis: SheetGeometry["rows"], i: number): number {
  let j = i - 1;
  while (j > 1 && axis.size(j) === 0) j--;
  return Math.max(1, j);
}

/** Screen rectangle of a cell (or its merged area), or undefined when scrolled out of view. */
export function cellScreenRect(ws: Worksheet, geom: SheetGeometry, vp: Viewport, row: number, col: number): { x: number; y: number; w: number; h: number; clip: Pane } | undefined {
  const m = geom.mergeAt.get(row * 16384 + col - 1) ?? { r1: row, c1: col, r2: row, c2: col };
  const panes = panesFor(ws, geom, vp);
  const p = panes.find((p) => p.frozenRow === (m.r1 <= ws.view.frozenRows) && p.frozenCol === (m.c1 <= ws.view.frozenCols));
  if (!p) return undefined;
  const z = vp.zoom;
  const x = p.x - p.sx + geom.cols.pos(m.c1) * z, y = p.y - p.sy + geom.rows.pos(m.r1) * z;
  return { x, y, w: (geom.cols.pos(m.c2 + 1) - geom.cols.pos(m.c1)) * z, h: (geom.rows.pos(m.r2 + 1) - geom.rows.pos(m.r1)) * z, clip: p };
}
