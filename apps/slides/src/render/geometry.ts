// SVG path generation for DrawingML preset and custom geometries.
// Coordinates are in output units (px); adjust values follow the spec's
// 1/100000 conventions relative to the shape's shorter side ("ss").

import { NS, child, children, attr, attrNum, type XElement } from "../model/xml";
import type { Geometry } from "../model/scene";

const f = (n: number) => +n.toFixed(2);

function poly(pts: [number, number][]): string {
  return pts.map(([x, y], i) => `${i ? "L" : "M"}${f(x)},${f(y)}`).join(" ") + " Z";
}

function ellipse(cx: number, cy: number, rx: number, ry: number): string {
  return `M${f(cx - rx)},${f(cy)} A${f(rx)},${f(ry)} 0 1 0 ${f(cx + rx)},${f(cy)} A${f(rx)},${f(ry)} 0 1 0 ${f(cx - rx)},${f(cy)} Z`;
}

function star(w: number, h: number, points: number, inner: number): string {
  const pts: [number, number][] = [];
  for (let i = 0; i < points * 2; i++) {
    const a = -Math.PI / 2 + (i * Math.PI) / points;
    const r = i % 2 ? inner : 1;
    pts.push([w / 2 + (w / 2) * r * Math.cos(a), h / 2 + (h / 2) * r * Math.sin(a)]);
  }
  return poly(pts);
}

function regular(w: number, h: number, n: number, rot = -Math.PI / 2): string {
  const pts: [number, number][] = [];
  for (let i = 0; i < n; i++) {
    const a = rot + (i * 2 * Math.PI) / n;
    pts.push([w / 2 + (w / 2) * Math.cos(a), h / 2 + (h / 2) * Math.sin(a)]);
  }
  return poly(pts);
}

/** Whether a path for this geometry is an open line (stroke only). */
export function isLineGeometry(g: Geometry): boolean {
  return ["line", "straightConnector1", "bentConnector2", "bentConnector3", "curvedConnector3", "arc"].includes(g.preset);
}

export function geometryPath(g: Geometry, w: number, h: number): string {
  if (g.custom) return customPath(g.custom, w, h);
  const ss = Math.min(w, h);
  const a = (name: string, def: number) => (g.adj[name] ?? g.adj[name === "adj1" ? "adj" : name] ?? def) / 100000;
  switch (g.preset) {
    case "rect":
    case "flowChartProcess":
    case "textBox":
      return poly([[0, 0], [w, 0], [w, h], [0, h]]);
    case "roundRect": {
      const r = Math.min(ss * a("adj", 16667), ss / 2);
      return `M${f(r)},0 H${f(w - r)} A${f(r)},${f(r)} 0 0 1 ${f(w)},${f(r)} V${f(h - r)} A${f(r)},${f(r)} 0 0 1 ${f(w - r)},${f(h)} H${f(r)} A${f(r)},${f(r)} 0 0 1 0,${f(h - r)} V${f(r)} A${f(r)},${f(r)} 0 0 1 ${f(r)},0 Z`;
    }
    case "flowChartTerminator": {
      const r = Math.min(w, h) / 2;
      return `M${f(r)},0 H${f(w - r)} A${f(r)},${f(h / 2)} 0 0 1 ${f(w - r)},${f(h)} H${f(r)} A${f(r)},${f(h / 2)} 0 0 1 ${f(r)},0 Z`;
    }
    case "snip1Rect": {
      const d = ss * a("adj", 16667);
      return poly([[0, 0], [w - d, 0], [w, d], [w, h], [0, h]]);
    }
    case "round1Rect": {
      const r = ss * a("adj", 16667);
      return `M0,0 H${f(w - r)} A${f(r)},${f(r)} 0 0 1 ${f(w)},${f(r)} V${f(h)} H0 Z`;
    }
    case "round2SameRect": {
      const r = ss * a("adj1", 16667);
      return `M${f(r)},0 H${f(w - r)} A${f(r)},${f(r)} 0 0 1 ${f(w)},${f(r)} V${f(h)} H0 V${f(r)} A${f(r)},${f(r)} 0 0 1 ${f(r)},0 Z`;
    }
    case "ellipse":
    case "flowChartConnector":
      return ellipse(w / 2, h / 2, w / 2, h / 2);
    case "triangle": {
      const x = w * a("adj", 50000);
      return poly([[x, 0], [w, h], [0, h]]);
    }
    case "rtTriangle":
      return poly([[0, 0], [w, h], [0, h]]);
    case "diamond":
    case "flowChartDecision":
      return poly([[w / 2, 0], [w, h / 2], [w / 2, h], [0, h / 2]]);
    case "parallelogram":
    case "flowChartInputOutput": {
      const d = g.preset === "parallelogram" ? ss * a("adj", 25000) : w / 5;
      return poly([[d, 0], [w, 0], [w - d, h], [0, h]]);
    }
    case "trapezoid": {
      const d = ss * a("adj", 25000);
      return poly([[d, 0], [w - d, 0], [w, h], [0, h]]);
    }
    case "pentagon":
      return regular(w, h, 5);
    case "hexagon": {
      const d = ss * a("adj", 25000);
      return poly([[d, 0], [w - d, 0], [w, h / 2], [w - d, h], [d, h], [0, h / 2]]);
    }
    case "heptagon":
      return regular(w, h, 7);
    case "octagon": {
      const d = ss * a("adj", 29289);
      return poly([[d, 0], [w - d, 0], [w, d], [w, h - d], [w - d, h], [d, h], [0, h - d], [0, d]]);
    }
    case "decagon":
      return regular(w, h, 10, 0);
    case "dodecagon":
      return regular(w, h, 12, 0);
    case "homePlate": {
      const d = ss * a("adj", 50000);
      return poly([[0, 0], [w - d, 0], [w, h / 2], [w - d, h], [0, h]]);
    }
    case "chevron": {
      const d = ss * a("adj", 50000);
      return poly([[0, 0], [w - d, 0], [w, h / 2], [w - d, h], [0, h], [d, h / 2]]);
    }
    case "rightArrow":
    case "leftArrow":
    case "upArrow":
    case "downArrow": {
      const vertical = g.preset === "upArrow" || g.preset === "downArrow";
      const L = vertical ? h : w, T = vertical ? w : h;
      const shaft = T * a("adj1", 50000);
      const head = Math.min(ss * a("adj2", 50000), L);
      const y1 = (T - shaft) / 2, y2 = y1 + shaft;
      let pts: [number, number][] = [[0, y1], [L - head, y1], [L - head, 0], [L, T / 2], [L - head, T], [L - head, y2], [0, y2]];
      if (g.preset === "leftArrow" || g.preset === "upArrow") pts = pts.map(([x, y]) => [L - x, y]);
      if (vertical) pts = pts.map(([x, y]) => [y, x]);
      return poly(pts);
    }
    case "leftRightArrow": {
      const shaft = h * a("adj1", 50000);
      const head = Math.min(ss * a("adj2", 50000), w / 2);
      const y1 = (h - shaft) / 2, y2 = y1 + shaft;
      return poly([[0, h / 2], [head, 0], [head, y1], [w - head, y1], [w - head, 0], [w, h / 2], [w - head, h], [w - head, y2], [head, y2], [head, h]]);
    }
    case "plus":
    case "flowChartOr": {
      const d = ss * a("adj", 25000);
      return poly([[d, 0], [w - d, 0], [w - d, d], [w, d], [w, h - d], [w - d, h - d], [w - d, h], [d, h], [d, h - d], [0, h - d], [0, d], [d, d]]);
    }
    case "star4":
      return star(w, h, 4, a("adj", 12500) * 2);
    case "star5":
      return star(w, h, 5, 0.382);
    case "star6":
      return star(w, h, 6, 0.577);
    case "star8":
      return star(w, h, 8, 0.75);
    case "star10":
    case "star12":
    case "star16":
    case "star24":
    case "star32":
      return star(w, h, parseInt(g.preset.slice(4)), 0.8);
    case "frame": {
      const d = ss * a("adj1", 12500);
      return poly([[0, 0], [w, 0], [w, h], [0, h]]) + " " + `M${f(d)},${f(d)} V${f(h - d)} H${f(w - d)} V${f(d)} Z`;
    }
    case "donut": {
      const d = ss * a("adj", 25000);
      return ellipse(w / 2, h / 2, w / 2, h / 2) + " " + ellipse(w / 2, h / 2, w / 2 - d, h / 2 - d);
    }
    case "can": {
      const ry = ss * a("adj", 25000) / 2;
      return `M0,${f(ry)} A${f(w / 2)},${f(ry)} 0 0 1 ${f(w)},${f(ry)} V${f(h - ry)} A${f(w / 2)},${f(ry)} 0 0 1 0,${f(h - ry)} Z M0,${f(ry)} A${f(w / 2)},${f(ry)} 0 0 0 ${f(w)},${f(ry)}`;
    }
    case "heart":
      return `M${f(w / 2)},${f(h / 4)} C${f(w / 2)},0 0,0 0,${f(h / 3)} C0,${f(h * 0.6)} ${f(w / 2)},${f(h * 0.8)} ${f(w / 2)},${f(h)} C${f(w / 2)},${f(h * 0.8)} ${f(w)},${f(h * 0.6)} ${f(w)},${f(h / 3)} C${f(w)},0 ${f(w / 2)},0 ${f(w / 2)},${f(h / 4)} Z`;
    case "line":
    case "straightConnector1":
      return `M0,0 L${f(w)},${f(h)}`;
    case "bentConnector3": {
      const x = w * a("adj1", 50000);
      return `M0,0 H${f(x)} V${f(h)} H${f(w)}`;
    }
    case "bentConnector2":
      return `M0,0 H${f(w)} V${f(h)}`;
    case "curvedConnector3":
      return `M0,0 C${f(w / 2)},0 ${f(w / 2)},${f(h)} ${f(w)},${f(h)}`;
    case "wedgeRectCallout":
    case "wedgeRoundRectCallout": {
      const tx = w / 2 + w * a("adj1", -20833), ty = h / 2 + h * a("adj2", 62500);
      return `M0,0 H${f(w)} V${f(h)} H${f(w * 0.5833)} L${f(tx)},${f(ty)} L${f(w * 0.4167)},${f(h)} H0 Z`;
    }
    case "wedgeEllipseCallout": {
      const tx = w / 2 + w * a("adj1", -20833), ty = h / 2 + h * a("adj2", 62500);
      return ellipse(w / 2, h / 2, w / 2, h / 2) + ` M${f(w * 0.4)},${f(h * 0.95)} L${f(tx)},${f(ty)} L${f(w * 0.6)},${f(h * 0.95)} Z`;
    }
    case "cloud":
    case "cloudCallout":
      return [ellipse(w * 0.3, h * 0.35, w * 0.22, h * 0.25), ellipse(w * 0.55, h * 0.3, w * 0.25, h * 0.27), ellipse(w * 0.75, h * 0.5, w * 0.22, h * 0.25), ellipse(w * 0.5, h * 0.68, w * 0.3, h * 0.27), ellipse(w * 0.25, h * 0.62, w * 0.22, h * 0.22)].join(" ");
    default:
      return poly([[0, 0], [w, 0], [w, h], [0, h]]);
  }
}

/** a:custGeom -> SVG path. Supports literal coordinates and simple "val" guides. */
function customPath(cust: XElement, w: number, h: number): string {
  const guides: Record<string, number> = {};
  for (const gd of children(child(cust, NS.a, "gdLst"), NS.a, "gd")) {
    const m = /^val\s+(-?\d+)/.exec(attr(gd, "fmla") ?? "");
    if (m) guides[attr(gd, "name") ?? ""] = Number(m[1]);
  }
  const num = (v: string | null) => (v == null ? 0 : /^-?\d+(\.\d+)?$/.test(v) ? Number(v) : guides[v] ?? 0);
  const out: string[] = [];
  for (const p of children(child(cust, NS.a, "pathLst"), NS.a, "path")) {
    const pw = attrNum(p, "w") || w;
    const ph = attrNum(p, "h") || h;
    const sx = w / pw, sy = h / ph;
    let cx = 0, cy = 0;
    const pt = (el: XElement): [number, number] => [num(attr(el, "x")) * sx, num(attr(el, "y")) * sy];
    for (const c of children(p, NS.a)) {
      const pts = children(c, NS.a, "pt").map(pt);
      switch (c.localName) {
        case "moveTo":
          [cx, cy] = pts[0];
          out.push(`M${f(cx)},${f(cy)}`);
          break;
        case "lnTo":
          [cx, cy] = pts[0];
          out.push(`L${f(cx)},${f(cy)}`);
          break;
        case "cubicBezTo":
          out.push(`C${pts.map(([x, y]) => `${f(x)},${f(y)}`).join(" ")}`);
          [cx, cy] = pts[2];
          break;
        case "quadBezTo":
          out.push(`Q${pts.map(([x, y]) => `${f(x)},${f(y)}`).join(" ")}`);
          [cx, cy] = pts[1];
          break;
        case "arcTo": {
          const wR = num(attr(c, "wR")) * sx, hR = num(attr(c, "hR")) * sy;
          const st = (num(attr(c, "stAng")) / 60000) * (Math.PI / 180);
          const sw = (num(attr(c, "swAng")) / 60000) * (Math.PI / 180);
          const ocx = cx - wR * Math.cos(st), ocy = cy - hR * Math.sin(st);
          const ex = ocx + wR * Math.cos(st + sw), ey = ocy + hR * Math.sin(st + sw);
          out.push(`A${f(wR)},${f(hR)} 0 ${Math.abs(sw) > Math.PI ? 1 : 0} ${sw > 0 ? 1 : 0} ${f(ex)},${f(ey)}`);
          [cx, cy] = [ex, ey];
          break;
        }
        case "close":
          out.push("Z");
          break;
      }
    }
  }
  return out.join(" ") || poly([[0, 0], [w, 0], [w, h], [0, h]]);
}
