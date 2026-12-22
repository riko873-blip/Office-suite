import { attrsOf, element } from "./ppr";

/**
 * Page setup lives in the body's final <w:sectPr>, kept as a raw string.
 * These helpers replace one child element while keeping everything else
 * (headers, footers, page numbering...) and the schema's child order.
 */

const SECT_ORDER = [
  "headerReference", "footerReference", "footnotePr", "endnotePr", "type", "pgSz", "pgMar", "paperSrc",
  "pgBorders", "lnNumType", "pgNumType", "cols", "formProt", "vAlign", "noEndnote", "titlePg",
  "textDirection", "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange",
];

const DEFAULT_SECT =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:space="720"/></w:sectPr>';

function childRe(name: string): RegExp {
  // Self-closing or with content (cols can contain <w:col/>).
  return new RegExp(`<w:${name}\\b[^>]*?(?:/>|>[\\s\\S]*?</w:${name}>)`);
}

export function sectChild(sectPr: string | null, name: string): string | undefined {
  return (sectPr ?? DEFAULT_SECT).match(childRe(name))?.[0];
}

export function setSectChild(sectPr: string | null, name: string, xml: string | null): string {
  let s = sectPr ?? DEFAULT_SECT;
  if (/^<w:sectPr\b[^>]*\/>$/.test(s)) s = s.replace(/\/>$/, "></w:sectPr>");
  const re = childRe(name);
  if (re.test(s)) return s.replace(re, xml ?? "");
  if (!xml) return s;
  // Insert before the first child that must come after it.
  const after = SECT_ORDER.slice(SECT_ORDER.indexOf(name) + 1);
  let best = -1;
  for (const n of after) {
    const m = s.match(new RegExp(`<w:${n}\\b`));
    if (m && m.index !== undefined && (best < 0 || m.index < best)) best = m.index;
  }
  if (best < 0) best = s.lastIndexOf("</w:sectPr>");
  return s.slice(0, best) + xml + s.slice(best);
}

export interface PaperSize {
  name: string;
  w: number;
  h: number;
  detail: string;
}

export const PAPER_SIZES: PaperSize[] = [
  { name: "Letter", w: 12240, h: 15840, detail: '8.5" × 11"' },
  { name: "Legal", w: 12240, h: 20160, detail: '8.5" × 14"' },
  { name: "Executive", w: 10440, h: 15120, detail: '7.25" × 10.5"' },
  { name: "A4", w: 11906, h: 16838, detail: "21 cm × 29.7 cm" },
  { name: "A5", w: 8391, h: 11906, detail: "14.8 cm × 21 cm" },
  { name: "B5 (JIS)", w: 10319, h: 14571, detail: "18.2 cm × 25.7 cm" },
];

export interface MarginPreset {
  name: string;
  top: number;
  bottom: number;
  left: number;
  right: number;
}

export const MARGINS: MarginPreset[] = [
  { name: "Normal", top: 1440, bottom: 1440, left: 1440, right: 1440 },
  { name: "Narrow", top: 720, bottom: 720, left: 720, right: 720 },
  { name: "Moderate", top: 1440, bottom: 1440, left: 1080, right: 1080 },
  { name: "Wide", top: 1440, bottom: 1440, left: 2880, right: 2880 },
];

export function setPageSize(sectPr: string | null, w: number, h: number): string {
  const old = attrsOf(sectChild(sectPr, "pgSz"));
  const landscape = old.orient === "landscape";
  const [W, H] = landscape ? [Math.max(w, h), Math.min(w, h)] : [Math.min(w, h), Math.max(w, h)];
  return setSectChild(sectPr, "pgSz", element("pgSz", { ...old, w: W, h: H }));
}

export function setOrientation(sectPr: string | null, landscape: boolean): string {
  const old = attrsOf(sectChild(sectPr, "pgSz"));
  const w = Number(old.w ?? 12240);
  const h = Number(old.h ?? 15840);
  const [W, H] = landscape ? [Math.max(w, h), Math.min(w, h)] : [Math.min(w, h), Math.max(w, h)];
  return setSectChild(sectPr, "pgSz", element("pgSz", { ...old, w: W, h: H, orient: landscape ? "landscape" : null }));
}

export function setMargins(sectPr: string | null, m: { top: number; bottom: number; left: number; right: number }): string {
  const old = attrsOf(sectChild(sectPr, "pgMar"));
  return setSectChild(
    sectPr,
    "pgMar",
    element("pgMar", { header: 720, footer: 720, gutter: 0, ...old, top: m.top, right: m.right, bottom: m.bottom, left: m.left }),
  );
}

export type ColumnPreset = "one" | "two" | "three" | "left" | "right";

export function setColumns(sectPr: string | null, preset: ColumnPreset, textWidthTw: number): string {
  const space = 720;
  if (preset === "one") return setSectChild(sectPr, "cols", '<w:cols w:space="720"/>');
  if (preset === "two" || preset === "three") {
    const n = preset === "two" ? 2 : 3;
    return setSectChild(sectPr, "cols", `<w:cols w:num="${n}" w:space="${space}"/>`);
  }
  const narrow = Math.round((textWidthTw - space) / 3);
  const wide = textWidthTw - space - narrow;
  const [a, b] = preset === "left" ? [narrow, wide] : [wide, narrow];
  return setSectChild(
    sectPr,
    "cols",
    `<w:cols w:num="2" w:equalWidth="0" w:space="${space}"><w:col w:w="${a}" w:space="${space}"/><w:col w:w="${b}"/></w:cols>`,
  );
}

export function columnInfo(sectPr: string | null): { num: number; preset: ColumnPreset } {
  const cols = sectChild(sectPr, "cols");
  const a = attrsOf(cols);
  const num = Number(a.num ?? 1) || 1;
  if (num === 2 && a.equalWidth === "0" && cols) {
    const ws = [...cols.matchAll(/<w:col\b[^>]*\bw:w="(\d+)"/g)].map((m) => Number(m[1]));
    if (ws.length === 2) return { num, preset: ws[0] < ws[1] ? "left" : "right" };
  }
  return { num, preset: num >= 3 ? "three" : num === 2 ? "two" : "one" };
}

/** Page colour lives in <w:background> in document.xml, before <w:body>. */
export function pageColorFromDocument(xml: string): string | null {
  const m = xml.match(/<w:background\b[^>]*\bw:color="([0-9A-Fa-f]{6})"/);
  return m ? m[1] : null;
}
