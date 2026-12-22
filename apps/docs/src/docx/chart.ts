import { parseXml } from "@office/ooxml";

/**
 * Draws a chart part (word/charts/chartN.xml) as SVG from the values Word
 * caches inside it. Covers bar/column, line, area, pie/doughnut and scatter;
 * anything else gets a labelled placeholder. The chart XML itself is never
 * changed, so saving keeps the original chart.
 */

const C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const PALETTE = ["#4472c4", "#ed7d31", "#a5a5a5", "#ffc000", "#5b9bd5", "#70ad47", "#264478", "#9e480e", "#636363", "#997300"];

interface Series {
  name: string;
  cats: string[];
  vals: (number | null)[];
  xs?: (number | null)[];
  color?: string;
  pointColors: Map<number, string>;
}

const el = (p: Element | Document, ns: string, name: string) => p.getElementsByTagNameNS(ns, name)[0] as Element | undefined;
const kids = (p: Element, ns: string, name: string) => Array.from(p.childNodes).filter((n): n is Element => n.nodeType === 1 && (n as Element).namespaceURI === ns && (n as Element).localName === name);

function cache(ref: Element | undefined): { pts: Map<number, string>; count: number } {
  const pts = new Map<number, string>();
  let count = 0;
  if (!ref) return { pts, count };
  const c = el(ref, C, "numCache") ?? el(ref, C, "strCache") ?? el(ref, C, "numLit") ?? el(ref, C, "strLit");
  if (!c) return { pts, count };
  count = Number(el(c, C, "ptCount")?.getAttribute("val") ?? 0);
  for (const pt of Array.from(c.getElementsByTagNameNS(C, "pt"))) {
    const v = el(pt, C, "v")?.textContent ?? "";
    pts.set(Number(pt.getAttribute("idx")), v);
  }
  count = Math.max(count, ...[...pts.keys()].map((k) => k + 1), 0);
  return { pts, count };
}

function fillOf(spPr: Element | undefined): string | undefined {
  const fill = spPr && kids(spPr, A, "solidFill")[0];
  const rgb = fill && el(fill, A, "srgbClr")?.getAttribute("val");
  return rgb ? `#${rgb}` : undefined;
}

function readSeries(ser: Element): Series {
  const tx = kids(ser, C, "tx")[0];
  const name = tx ? (el(tx, C, "v")?.textContent ?? tx.textContent ?? "").trim() : "";
  const cat = kids(ser, C, "cat")[0] ?? kids(ser, C, "xVal")[0];
  const val = kids(ser, C, "val")[0] ?? kids(ser, C, "yVal")[0];
  const cc = cache(cat);
  const vc = cache(val);
  const n = Math.max(cc.count, vc.count);
  const cats: string[] = [];
  const vals: (number | null)[] = [];
  for (let i = 0; i < n; i++) {
    cats.push(cc.pts.get(i) ?? String(i + 1));
    const v = vc.pts.get(i);
    vals.push(v === undefined || v === "" || isNaN(Number(v)) ? null : Number(v));
  }
  const pointColors = new Map<number, string>();
  for (const dPt of kids(ser, C, "dPt")) {
    const idx = Number(el(dPt, C, "idx")?.getAttribute("val") ?? -1);
    const col = fillOf(kids(dPt, C, "spPr")[0]);
    if (col) pointColors.set(idx, col);
  }
  const xs = kids(ser, C, "xVal").length ? cats.map((c) => (isNaN(Number(c)) ? null : Number(c))) : undefined;
  return { name, cats, vals, xs, color: fillOf(kids(ser, C, "spPr")[0]) ?? lineColor(ser), pointColors };
}

function lineColor(ser: Element): string | undefined {
  const ln = el(ser, A, "ln");
  const rgb = ln && el(ln, A, "srgbClr")?.getAttribute("val");
  return rgb ? `#${rgb}` : undefined;
}

const escText = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

function niceScale(min: number, max: number, ticks = 5): { lo: number; hi: number; step: number } {
  if (min === max) {
    max = min + 1;
    min = Math.min(0, min);
  }
  const span = max - min;
  const raw = span / ticks;
  const mag = Math.pow(10, Math.floor(Math.log10(raw)));
  const step = [1, 2, 2.5, 5, 10].map((f) => f * mag).find((s) => span / s <= ticks) ?? 10 * mag;
  return { lo: Math.floor(min / step) * step, hi: Math.ceil(max / step) * step, step };
}

const fmt = (v: number) => (Math.abs(v) >= 1000 ? v.toLocaleString() : String(Math.round(v * 100) / 100));

export function chartSvg(xml: string, widthPx: number, heightPx: number): string {
  const W = Math.max(120, widthPx);
  const H = Math.max(80, heightPx);
  const doc = parseXml(xml);
  const plot = el(doc, C, "plotArea");
  const titleEl = el(doc, C, "title");
  const autoDeleted = el(doc, C, "autoTitleDeleted")?.getAttribute("val") === "1";
  const title = titleEl ? Array.from(titleEl.getElementsByTagNameNS(A, "t")).map((t) => t.textContent).join("") : "";
  const types = ["barChart", "bar3DChart", "lineChart", "line3DChart", "areaChart", "area3DChart", "pieChart", "pie3DChart", "doughnutChart", "ofPieChart", "scatterChart", "radarChart"];
  const groups = plot ? Array.from(plot.childNodes).filter((n): n is Element => n.nodeType === 1 && types.includes((n as Element).localName)) : [];
  const parts: string[] = [];
  const font = `font-family="Segoe UI, Arial, sans-serif"`;
  parts.push(`<rect width="${W}" height="${H}" fill="#fff" stroke="#d9d9d9"/>`);
  let top = 8;
  if (title && !autoDeleted) {
    parts.push(`<text x="${W / 2}" y="22" text-anchor="middle" font-size="14" fill="#404040" ${font}>${escText(title)}</text>`);
    top = 32;
  }
  if (!groups.length) {
    parts.push(`<text x="${W / 2}" y="${H / 2}" text-anchor="middle" font-size="12" fill="#777" ${font}>Chart</text>`);
    return wrap(W, H, parts);
  }
  const g = groups[0];
  const kind = g.localName;
  const series = kids(g, C, "ser").map(readSeries);
  series.forEach((s, i) => (s.color ??= PALETTE[i % PALETTE.length]));

  const isPie = /pie|doughnut/i.test(kind);
  // Legend on the right.
  const legendItems = isPie ? (series[0]?.cats ?? []).map((c, i) => ({ name: c, color: series[0].pointColors.get(i) ?? PALETTE[i % PALETTE.length] })) : series.map((s) => ({ name: s.name || "Series", color: s.color! }));
  const showLegend = !!el(doc, C, "legend") && legendItems.length > 0;
  const legendW = showLegend ? Math.min(140, Math.max(60, ...legendItems.map((l) => l.name.length * 6.5 + 22))) : 0;
  if (showLegend) {
    const ly = top + (H - top - legendItems.length * 18) / 2;
    legendItems.forEach((l, i) => {
      parts.push(`<rect x="${W - legendW}" y="${ly + i * 18}" width="9" height="9" fill="${l.color}"/>`);
      parts.push(`<text x="${W - legendW + 14}" y="${ly + i * 18 + 9}" font-size="11" fill="#404040" ${font}>${escText(l.name.slice(0, 22))}</text>`);
    });
  }
  const plotW = W - legendW - 12;

  if (isPie) {
    const s = series[0];
    const vals = (s?.vals ?? []).map((v) => Math.max(0, v ?? 0));
    const total = vals.reduce((a, b) => a + b, 0) || 1;
    const r = Math.max(10, Math.min(plotW, H - top) / 2 - 8);
    const cx = plotW / 2 + 6;
    const cy = top + (H - top) / 2;
    let ang = -Math.PI / 2;
    vals.forEach((v, i) => {
      const a2 = ang + (v / total) * Math.PI * 2;
      const large = a2 - ang > Math.PI ? 1 : 0;
      const p1 = [cx + r * Math.cos(ang), cy + r * Math.sin(ang)];
      const p2 = [cx + r * Math.cos(a2), cy + r * Math.sin(a2)];
      const col = s.pointColors.get(i) ?? PALETTE[i % PALETTE.length];
      parts.push(
        v >= total
          ? `<circle cx="${cx}" cy="${cy}" r="${r}" fill="${col}"/>`
          : `<path d="M${cx},${cy} L${p1[0]},${p1[1]} A${r},${r} 0 ${large} 1 ${p2[0]},${p2[1]} Z" fill="${col}" stroke="#fff"/>`,
      );
      ang = a2;
    });
    if (kind === "doughnutChart") parts.push(`<circle cx="${cx}" cy="${cy}" r="${r * 0.5}" fill="#fff"/>`);
    return wrap(W, H, parts);
  }

  const horizontal = el(g, C, "barDir")?.getAttribute("val") === "bar";
  const grouping = el(g, C, "grouping")?.getAttribute("val") ?? "clustered";
  const stacked = grouping === "stacked" || grouping === "percentStacked";
  const percent = grouping === "percentStacked";
  const cats = series[0]?.cats ?? [];
  const n = cats.length;
  let min = 0;
  let max = 0;
  if (stacked) {
    for (let i = 0; i < n; i++) {
      let pos = 0;
      let neg = 0;
      for (const s of series) {
        const v = s.vals[i] ?? 0;
        if (v >= 0) pos += v;
        else neg += v;
      }
      max = Math.max(max, percent ? 100 : pos);
      min = Math.min(min, percent ? 0 : neg);
    }
  } else {
    for (const s of series) for (const v of s.vals) if (v !== null) {
      max = Math.max(max, v);
      min = Math.min(min, v);
    }
  }
  const sc = niceScale(min, max);
  const axisW = 40;
  const x0 = horizontal ? 70 : axisW;
  const x1 = plotW;
  const y0 = top + 6;
  const y1 = H - 26;
  const valPos = (v: number) => (horizontal ? x0 + ((v - sc.lo) / (sc.hi - sc.lo)) * (x1 - x0) : y1 - ((v - sc.lo) / (sc.hi - sc.lo)) * (y1 - y0));
  // Gridlines and value labels.
  for (let v = sc.lo; v <= sc.hi + sc.step / 2; v += sc.step) {
    const p = valPos(v);
    if (horizontal) {
      parts.push(`<line x1="${p}" y1="${y0}" x2="${p}" y2="${y1}" stroke="#e5e5e5"/>`);
      parts.push(`<text x="${p}" y="${y1 + 14}" text-anchor="middle" font-size="10" fill="#595959" ${font}>${fmt(v)}${percent ? "%" : ""}</text>`);
    } else {
      parts.push(`<line x1="${x0}" y1="${p}" x2="${x1}" y2="${p}" stroke="#e5e5e5"/>`);
      parts.push(`<text x="${x0 - 4}" y="${p + 3}" text-anchor="end" font-size="10" fill="#595959" ${font}>${fmt(v)}${percent ? "%" : ""}</text>`);
    }
  }
  const band = (horizontal ? y1 - y0 : x1 - x0) / Math.max(1, n);
  cats.forEach((c, i) => {
    const mid = (horizontal ? y0 : x0) + band * (i + 0.5);
    if (horizontal) parts.push(`<text x="${x0 - 4}" y="${mid + 3}" text-anchor="end" font-size="10" fill="#595959" ${font}>${escText(c.slice(0, 12))}</text>`);
    else parts.push(`<text x="${mid}" y="${y1 + 14}" text-anchor="middle" font-size="10" fill="#595959" ${font}>${escText(c.slice(0, 14))}</text>`);
  });
  const zero = valPos(Math.max(sc.lo, Math.min(sc.hi, 0)));

  if (/bar/i.test(kind)) {
    const inner = band * 0.7;
    const each = stacked ? inner : inner / Math.max(1, series.length);
    for (let i = 0; i < n; i++) {
      let pos = 0;
      let neg = 0;
      const sum = percent ? series.reduce((a, s) => a + Math.abs(s.vals[i] ?? 0), 0) || 1 : 1;
      series.forEach((s, k) => {
        let v = s.vals[i] ?? 0;
        if (percent) v = (v / sum) * 100;
        let a = 0;
        let b = v;
        if (stacked) {
          if (v >= 0) {
            a = pos;
            pos += v;
            b = pos;
          } else {
            a = neg;
            neg += v;
            b = neg;
          }
        }
        const p1 = stacked ? valPos(a) : zero;
        const p2 = valPos(b);
        const off = (horizontal ? y0 : x0) + band * i + (band - inner) / 2 + (stacked ? 0 : each * k);
        const col = s.pointColors.get(i) ?? s.color;
        if (horizontal) parts.push(`<rect x="${Math.min(p1, p2)}" y="${off}" width="${Math.abs(p2 - p1)}" height="${each}" fill="${col}"/>`);
        else parts.push(`<rect x="${off}" y="${Math.min(p1, p2)}" width="${each}" height="${Math.abs(p2 - p1)}" fill="${col}"/>`);
      });
    }
  } else {
    // line, area, scatter, radar (drawn as lines)
    series.forEach((s) => {
      const pts = s.vals.map((v, i) => (v === null ? null : [x0 + band * (i + 0.5), valPos(v)]));
      const d = pts.filter(Boolean).map((p, i) => `${i ? "L" : "M"}${p![0]},${p![1]}`).join(" ");
      if (/area/i.test(kind) && pts.length) {
        const first = pts.find(Boolean)!;
        const last = [...pts].reverse().find(Boolean)!;
        parts.push(`<path d="${d} L${last[0]},${zero} L${first[0]},${zero} Z" fill="${s.color}" opacity="0.8"/>`);
      } else {
        parts.push(`<path d="${d}" fill="none" stroke="${s.color}" stroke-width="2.25"/>`);
        if (kind === "scatterChart") pts.forEach((p) => p && parts.push(`<circle cx="${p[0]}" cy="${p[1]}" r="3" fill="${s.color}"/>`));
      }
    });
  }
  parts.push(horizontal ? `<line x1="${zero}" y1="${y0}" x2="${zero}" y2="${y1}" stroke="#bfbfbf"/>` : `<line x1="${x0}" y1="${zero}" x2="${x1}" y2="${zero}" stroke="#bfbfbf"/>`);
  return wrap(W, H, parts);
}

function wrap(W: number, H: number, parts: string[]): string {
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">${parts.join("")}</svg>`;
}

export const CHART_NS = C;
