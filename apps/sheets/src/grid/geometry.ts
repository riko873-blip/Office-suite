/**
 * Row and column positions in CSS pixels at 100% zoom. Sizes are cached as
 * prefix sums up to the last row/column that differs from the default; beyond
 * that, positions are computed arithmetically so the full 1M x 16K sheet works.
 */
import { keyCol, keyRow, widthToPoints, type RangeRef, type Worksheet, MAX_COLS, MAX_ROWS } from "@office/sheets";

export const PT_TO_PX = 96 / 72;

export class Axis {
  /** prefix[i] = position of index i+1 (prefix[0] = 0). */
  private prefix: Float64Array;

  constructor(
    private readonly sizeOf: (i: number) => number,
    readonly explicit: number,
    readonly defaultSize: number,
    readonly max: number,
  ) {
    this.prefix = new Float64Array(explicit + 1);
    for (let i = 1; i <= explicit; i++) this.prefix[i] = this.prefix[i - 1] + sizeOf(i);
  }

  size(i: number): number {
    return i <= this.explicit ? this.prefix[i] - this.prefix[i - 1] : this.defaultSize;
  }

  /** Start position of index i (1-based). */
  pos(i: number): number {
    if (i <= this.explicit + 1) return this.prefix[Math.max(0, i - 1)];
    return this.prefix[this.explicit] + (i - 1 - this.explicit) * this.defaultSize;
  }

  /** Index containing position px (clamped to 1..max). */
  indexAt(px: number): number {
    if (px <= 0) return 1;
    const n = this.explicit;
    if (px >= this.prefix[n]) {
      const i = n + 1 + Math.floor((px - this.prefix[n]) / this.defaultSize);
      return Math.min(i, this.max);
    }
    let lo = 1, hi = n;
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1;
      if (this.prefix[mid - 1] <= px) lo = mid;
      else hi = mid - 1;
    }
    // Skip hidden (zero-size) entries.
    while (lo < n && this.size(lo) === 0) lo++;
    return lo;
  }
}

export interface SheetGeometry {
  rows: Axis;
  cols: Axis;
  /** Merged areas, and a lookup from any covered cell to its area. */
  merges: RangeRef[];
  mergeAt: Map<number, RangeRef>;
  /** Last used row/col, used to size the scrollable area. */
  usedRows: number;
  usedCols: number;
}

export function colPx(ws: Worksheet, c: number): number {
  return Math.round(widthToPoints(ws.colWidth(c)) * PT_TO_PX);
}
export function rowPx(ws: Worksheet, r: number): number {
  return Math.round(ws.rowHeight(r) * PT_TO_PX);
}

export function buildGeometry(ws: Worksheet): SheetGeometry {
  let usedRows = 0, usedCols = 0;
  for (const k of ws.cells.keys()) {
    const r = keyRow(k), c = keyCol(k);
    if (r > usedRows) usedRows = r;
    if (c > usedCols) usedCols = c;
  }
  let maxRow = usedRows, maxCol = usedCols;
  for (const r of ws.rows.keys()) if (r > maxRow && r < MAX_ROWS) maxRow = r;
  for (const c of ws.cols.keys()) if (c > maxCol && c < MAX_COLS) maxCol = c;
  for (const s of ws.shapes) {
    // Make sure shapes are reachable by scrolling.
    usedRows = Math.max(usedRows, Math.ceil((s.top + s.height) / ws.defaultRowHeight));
    usedCols = Math.max(usedCols, Math.ceil((s.left + s.width) / widthToPoints(ws.defaultColWidth)));
  }
  const rows = new Axis((r) => rowPx(ws, r), maxRow, Math.round(ws.defaultRowHeight * PT_TO_PX), MAX_ROWS);
  const cols = new Axis((c) => colPx(ws, c), maxCol, Math.round(widthToPoints(ws.defaultColWidth) * PT_TO_PX), MAX_COLS);
  const mergeAt = new Map<number, RangeRef>();
  for (const m of ws.merges) {
    // Very large merges (whole rows) are rare; cap the lookup so we don't blow up.
    if ((m.r2 - m.r1 + 1) * (m.c2 - m.c1 + 1) > 200_000) continue;
    for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) mergeAt.set(r * 16384 + c - 1, m);
  }
  return { rows, cols, merges: ws.merges, mergeAt, usedRows, usedCols };
}
