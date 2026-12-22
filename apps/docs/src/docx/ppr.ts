import type { PropList } from "./schema";

/**
 * Small helpers for paragraph properties we keep as raw XML (<w:spacing>,
 * <w:ind>, <w:shd>, <w:pBdr>): read their attributes for display, and build
 * updated elements when the user changes them.
 */

export function propXml(list: PropList | undefined, name: string): string | undefined {
  return list?.find(([n]) => n === name)?.[1];
}

/** w:* attributes of the element's start tag. */
export function attrsOf(xml: string | undefined): Record<string, string> {
  const out: Record<string, string> = {};
  if (!xml) return out;
  const start = xml.match(/^<[^>]*>/)?.[0] ?? "";
  for (const m of start.matchAll(/\sw:([\w]+)="([^"]*)"/g)) out[m[1]] = m[2];
  return out;
}

const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");

export function element(name: string, attrs: Record<string, string | number | null | undefined>, inner = ""): string {
  const a = Object.entries(attrs)
    .filter(([, v]) => v !== null && v !== undefined && v !== "")
    .map(([k, v]) => ` w:${k}="${esc(String(v))}"`)
    .join("");
  return inner ? `<w:${name}${a}>${inner}</w:${name}>` : `<w:${name}${a}/>`;
}

/** Replace (or remove, with null) one entry of a PropList, keeping the others in order. */
export function withProp(list: PropList, name: string, xml: string | null): PropList {
  const rest = list.filter(([n]) => n !== name);
  return xml ? [...rest, [name, xml]] : rest;
}

/** Merge attributes into an existing element (or a new one). Null removes an attribute. */
export function mergeAttrs(xml: string | undefined, name: string, change: Record<string, string | number | null>): string | null {
  const a: Record<string, string | number | null> = { ...attrsOf(xml), ...change };
  for (const k of Object.keys(a)) if (a[k] === null) delete a[k];
  if (Object.keys(a).length === 0) return null;
  return element(name, a);
}

const tw = (v: string | undefined) => (v === undefined ? undefined : Number(v) / 20); // twips -> pt

function borderCss(xml: string, side: string): string | null {
  const m = xml.match(new RegExp(`<w:${side}\\b[^>]*/?>`));
  if (!m) return null;
  const a = attrsOf(m[0]);
  if (!a.val || a.val === "nil" || a.val === "none") return null;
  const width = Math.max(0.5, Number(a.sz ?? 4) / 8);
  const color = a.color && a.color !== "auto" ? `#${a.color}` : "#000";
  const style = a.val === "double" ? "double" : a.val === "dotted" ? "dotted" : a.val === "dashed" ? "dashed" : "solid";
  return `${a.val === "double" ? Math.max(3, width) : width}pt ${style} ${color}`;
}

/** Inline CSS for a paragraph's own spacing, indents, shading and borders. */
export function pPrCss(pPr: PropList | undefined, isList: boolean): string {
  if (!pPr?.length) return "";
  const css: string[] = [];
  const sp = attrsOf(propXml(pPr, "spacing"));
  if (sp.before !== undefined && sp.beforeAutospacing !== "1") css.push(`margin-top:${tw(sp.before)}pt`);
  if (sp.after !== undefined && sp.afterAutospacing !== "1") css.push(`margin-bottom:${tw(sp.after)}pt`);
  if (sp.line !== undefined) {
    const line = Number(sp.line);
    if (!sp.lineRule || sp.lineRule === "auto") css.push(`line-height:${Math.round((line / 240) * 1.15 * 1000) / 1000}`);
    else if (sp.lineRule === "exact") css.push(`line-height:${line / 20}pt`);
    else css.push(`line-height:max(${line / 20}pt, 1.15em)`);
  }
  const ind = attrsOf(propXml(pPr, "ind"));
  const left = ind.left ?? ind.start;
  const right = ind.right ?? ind.end;
  if (left !== undefined && !isList) css.push(`margin-left:${tw(left)}pt`);
  if (right !== undefined) css.push(`margin-right:${tw(right)}pt`);
  if (!isList) {
    if (ind.firstLine !== undefined) css.push(`text-indent:${tw(ind.firstLine)}pt`);
    else if (ind.hanging !== undefined) css.push(`text-indent:-${tw(ind.hanging)}pt`);
  }
  const shd = attrsOf(propXml(pPr, "shd"));
  if (shd.fill && shd.fill !== "auto") css.push(`background:#${shd.fill}`);
  const bdr = propXml(pPr, "pBdr");
  if (bdr) {
    for (const [side, prop] of [["top", "top"], ["bottom", "bottom"], ["left", "left"], ["right", "right"]] as const) {
      const b = borderCss(bdr, side) ?? (side === "left" ? borderCss(bdr, "start") : side === "right" ? borderCss(bdr, "end") : null);
      if (b) css.push(`border-${prop}:${b}`, `padding-${prop}:1pt`);
    }
  }
  return css.join(";");
}

export type BorderKind = "bottom" | "top" | "left" | "right" | "outside" | "all" | "none";

export function bordersXml(kind: BorderKind, existing: string | undefined): string | null {
  if (kind === "none") return null;
  const line = (side: string) => `<w:${side} w:val="single" w:sz="4" w:space="1" w:color="auto"/>`;
  const sides = new Set<string>();
  // Keep existing sides when adding one more, like Word does.
  if (existing && kind !== "outside" && kind !== "all") {
    for (const s of ["top", "left", "bottom", "right", "between"]) if (new RegExp(`<w:${s}\\b`).test(existing)) sides.add(s);
  }
  if (kind === "outside" || kind === "all") ["top", "left", "bottom", "right"].forEach((s) => sides.add(s));
  else sides.add(kind);
  if (kind === "all") sides.add("between");
  const order = ["top", "left", "bottom", "right", "between"];
  return `<w:pBdr>${order.filter((s) => sides.has(s)).map(line).join("")}</w:pBdr>`;
}
