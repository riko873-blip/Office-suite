/**
 * ExportAsFixedFormat / "Save as PDF": renders each sheet's print area with the
 * same canvas painter the grid uses, splits it into pages following the
 * sheet's PageSetup (orientation, paper, margins, Zoom / FitToPagesWide), and
 * writes a PDF with one image per page.
 */
import { writeFile } from "@tauri-apps/plugin-fs";
import { parseRange, splitSheetRef, type RangeRef, type Worksheet } from "@office/sheets";
import { buildGeometry, PT_TO_PX } from "../grid/geometry";
import { paint } from "../grid/paint";
import { downloadBytes, isTauri } from "../host";

/** Paper sizes in points (Excel's xlPaperSize codes). */
const PAPER: Record<number, [number, number]> = { 1: [612, 792], 5: [612, 1008], 8: [842, 1191], 9: [595, 842], 11: [420, 595] };
const DPI_SCALE = 2; // render at 2 px per point (144 dpi)

interface PageImage { jpeg: Uint8Array; wPx: number; hPx: number; pageW: number; pageH: number; x: number; y: number; w: number; h: number }

function printArea(ws: Worksheet): RangeRef | undefined {
  const idx = ws.workbook.sheets.indexOf(ws);
  const n = ws.workbook.names.find((x) => x.name === "_xlnm.Print_Area" && x.localSheet === idx);
  if (n) {
    const first = n.ref.split(",")[0];
    const r = parseRange(splitSheetRef(first).ref);
    if (r) return r;
  }
  const used = ws.usedRange();
  let r2 = used?.r2 ?? 1, c2 = used?.c2 ?? 1;
  if (ws.shapes.length) {
    const g = buildGeometry(ws);
    for (const s of ws.shapes) {
      if (s.visible === false) continue;
      r2 = Math.max(r2, g.rows.indexAt((s.top + s.height) * PT_TO_PX));
      c2 = Math.max(c2, g.cols.indexAt((s.left + s.width) * PT_TO_PX));
    }
  }
  return { r1: 1, c1: 1, r2, c2 };
}

function renderSheet(ws: Worksheet, pages: PageImage[]): void {
  const area = printArea(ws);
  if (!area) return;
  const ps = ws.pageSetup;
  const [pw, ph] = PAPER[ps.paperSize ?? 1] ?? PAPER[1];
  const landscape = ps.orientation === "landscape";
  const pageW = landscape ? ph : pw, pageH = landscape ? pw : ph;
  const m = ps.margins ?? { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 };
  const mx = m.left * 72, my = m.top * 72;
  const availW = pageW - (m.left + m.right) * 72, availH = pageH - (m.top + m.bottom) * 72;

  // Print without frozen panes, headings or selection.
  const saved = { ...ws.view };
  ws.view.frozenRows = 0;
  ws.view.frozenCols = 0;
  ws.view.showGridLines = !!ps.printGridlines;
  ws.view.showHeaders = false;
  try {
    const g = buildGeometry(ws);
    const x0 = g.cols.pos(area.c1), y0 = g.rows.pos(area.r1);
    const contentW = (g.cols.pos(area.c2 + 1) - x0) / PT_TO_PX; // points
    const contentH = (g.rows.pos(area.r2 + 1) - y0) / PT_TO_PX;
    let scale = (ps.scale ?? 100) / 100;
    if (ps.fitToPage) {
      const wide = ps.fitToWidth ?? 1, tall = ps.fitToHeight ?? 1;
      const sW = wide > 0 ? (availW * wide) / contentW : Infinity;
      const sH = tall > 0 ? (availH * tall) / contentH : Infinity;
      scale = Math.min(1, sW, sH);
    }
    // Page breaks on row/column boundaries.
    const slices = (axis: typeof g.rows, from: number, to: number, avail: number) => {
      const out: [number, number][] = [];
      let start = from;
      while (start <= to) {
        let end = start;
        while (end + 1 <= to && (axis.pos(end + 2) - axis.pos(start)) / PT_TO_PX * scale <= avail + 0.01) end++;
        out.push([start, end]);
        start = end + 1;
      }
      return out;
    };
    const colSlices = slices(g.cols, area.c1, area.c2, availW);
    const rowSlices = slices(g.rows, area.r1, area.r2, availH);
    const canvas = document.createElement("canvas");
    const ctx = canvas.getContext("2d")!;
    // Excel's default page order is down, then over.
    for (const [c1, c2] of colSlices) {
      for (const [r1, r2] of rowSlices) {
        const wPt = (g.cols.pos(c2 + 1) - g.cols.pos(c1)) / PT_TO_PX * scale;
        const hPt = (g.rows.pos(r2 + 1) - g.rows.pos(r1)) / PT_TO_PX * scale;
        const zoom = (scale * DPI_SCALE) / PT_TO_PX; // sheet px -> canvas px
        const wPx = Math.max(1, Math.ceil(wPt * DPI_SCALE)), hPx = Math.max(1, Math.ceil(hPt * DPI_SCALE));
        canvas.width = wPx;
        canvas.height = hPx;
        paint(ctx, ws, g, {
          width: wPx, height: hPx, dpr: 1, zoom,
          scrollX: g.cols.pos(c1) * zoom, scrollY: g.rows.pos(r1) * zoom, hdrW: 0, hdrH: 0,
        }, { selection: { areas: [], active: { row: 0, col: 0 } } });
        const ox = ps.centerHorizontally ? (pageW - wPt) / 2 : mx;
        const oy = ps.centerVertically ? (pageH - hPt) / 2 : my;
        pages.push({ jpeg: dataUrlBytes(canvas.toDataURL("image/jpeg", 0.92)), wPx, hPx, pageW, pageH, x: ox, y: pageH - oy - hPt, w: wPt, h: hPt });
      }
    }
  } finally {
    Object.assign(ws.view, saved);
  }
}

function dataUrlBytes(url: string): Uint8Array {
  const b64 = url.slice(url.indexOf(",") + 1);
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

/** Minimal PDF 1.4 writer: one JPEG image per page. */
export function buildPdf(pages: PageImage[]): Uint8Array {
  const enc = new TextEncoder();
  const chunks: Uint8Array[] = [];
  const offsets: number[] = [];
  let len = 0;
  const push = (b: Uint8Array | string) => { const u = typeof b === "string" ? enc.encode(b) : b; chunks.push(u); len += u.length; };
  push("%PDF-1.4\n%\xE2\xE3\xCF\xD3\n");
  const n = pages.length;
  // Object numbers: 1 catalog, 2 pages, then per page: page, content, image.
  const pageObj = (i: number) => 3 + i * 3;
  const obj = (num: number, body: () => void) => { offsets[num] = len; push(`${num} 0 obj\n`); body(); push("\nendobj\n"); };
  obj(1, () => push("<< /Type /Catalog /Pages 2 0 R >>"));
  obj(2, () => push(`<< /Type /Pages /Count ${n} /Kids [${pages.map((_, i) => `${pageObj(i)} 0 R`).join(" ")}] >>`));
  pages.forEach((p, i) => {
    const po = pageObj(i);
    obj(po, () => push(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${p.pageW} ${p.pageH}] /Resources << /XObject << /Im${i} ${po + 2} 0 R >> >> /Contents ${po + 1} 0 R >>`));
    const content = `q ${p.w.toFixed(3)} 0 0 ${p.h.toFixed(3)} ${p.x.toFixed(3)} ${p.y.toFixed(3)} cm /Im${i} Do Q`;
    obj(po + 1, () => push(`<< /Length ${content.length} >>\nstream\n${content}\nendstream`));
    obj(po + 2, () => {
      push(`<< /Type /XObject /Subtype /Image /Width ${p.wPx} /Height ${p.hPx} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${p.jpeg.length} >>\nstream\n`);
      push(p.jpeg);
      push("\nendstream");
    });
  });
  const total = 3 + n * 3;
  const xref = len;
  let x = `xref\n0 ${total}\n0000000000 65535 f \n`;
  for (let i = 1; i < total; i++) x += `${String(offsets[i]).padStart(10, "0")} 00000 n \n`;
  push(x);
  push(`trailer\n<< /Size ${total} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`);
  const out = new Uint8Array(len);
  let o = 0;
  for (const c of chunks) { out.set(c, o); o += c.length; }
  return out;
}

export function sheetsToPdf(sheets: Worksheet[]): Uint8Array {
  const pages: PageImage[] = [];
  for (const ws of sheets) renderSheet(ws, pages);
  return buildPdf(pages);
}

export async function exportPdf(sheets: Worksheet[], path: string): Promise<void> {
  const bytes = sheetsToPdf(sheets);
  if (isTauri) await writeFile(path, bytes);
  else downloadBytes(bytes, path.split(/[\\/]/).pop() || "Sheet.pdf", "application/pdf");
}
