import type { CSSProperties, ReactNode } from "react";

/*
 * Our own line-drawn icon set (20×20 grid), drawn for Office Suite. Strokes use
 * currentColor; the coloured details use --icon-blue / --icon-green / --icon-red /
 * --icon-gold so every app can share them.
 */

const B = "var(--icon-blue, #2f6fc4)";
const G = "var(--icon-green, #2e8b57)";
const R = "var(--icon-red, #c8402f)";
const Y = "var(--icon-gold, #d99a1c)";

const p = (d: string, extra: Partial<Record<"fill" | "stroke" | "sw", string>> = {}) => (
  <path d={d} fill={extra.fill ?? "none"} stroke={extra.stroke ?? "currentColor"} strokeWidth={extra.sw ?? "1.3"} strokeLinecap="round" strokeLinejoin="round" />
);
const f = (d: string, color: string) => <path d={d} fill={color} stroke="none" />;
const t = (x: number, y: number, s: string, size = 9, weight = 700, style?: CSSProperties, color = "currentColor") => (
  <text x={x} y={y} fontSize={size} fontWeight={weight} fill={color} fontFamily="Segoe UI, Arial, sans-serif" textAnchor="middle" style={style}>{s}</text>
);
const lines = (ys: number[], x1: number, x2: number | number[]) => p(ys.map((y, i) => `M${x1} ${y}H${Array.isArray(x2) ? x2[i] : x2}`).join(""));

const ICONS: Record<string, ReactNode> = {
  // ---- clipboard
  paste: <>{p("M6 4H4.5A1.5 1.5 0 0 0 3 5.5v11A1.5 1.5 0 0 0 4.5 18H9")}{p("M14 4h1.5A1.5 1.5 0 0 1 17 5.5V8")}{f("M7 2.5h6v3H7z", Y)}{p("M7 2.5h6v3H7z")}{p("M10 9h7.5v9H10z", { fill: "#fff" })}{lines([12, 14.5], 12, 15.5)}</>,
  cut: <>{p("M6 3l8 10")}{p("M14 3L6 13")}<circle cx="5" cy="15.5" r="2.2" fill="none" stroke={B} strokeWidth="1.4" /><circle cx="15" cy="15.5" r="2.2" fill="none" stroke={B} strokeWidth="1.4" /></>,
  copy: <>{p("M7 6.5h9.5V18H7z", { fill: "#fff" })}{p("M4 14V3h9.5")}{lines([10, 12.5, 15], 9.5, 14)}</>,
  formatPainter: <>{p("M3 3h11v5H3z")}{f("M3 3h11v5H3z", Y)}{p("M14 5.5h2.5v5H9V13")}{p("M8 13h2v5H8z", { fill: "currentColor" })}</>,
  // ---- file
  new: <>{p("M5 2.5h7l4 4v11H5z", { fill: "#fff" })}{p("M12 2.5v4h4")}</>,
  open: <>{p("M2.5 5.5V16h13l2-7H5.5l-2 7")}{p("M2.5 5.5V4h5l1.5 1.5h6.5V9")}{f("M5.5 9h12l-2 7H3.5z", Y)}</>,
  save: <>{p("M3 3h11.5L17 5.5V17H3z")}{f("M6 3h7v4.5H6z", B)}{p("M6 11h8v6H6z", { fill: "#fff" })}</>,
  saveAs: <>{p("M3 3h11.5L17 5.5V10")}{p("M3 3v14h6")}{f("M6 3h7v4.5H6z", B)}{p("M11 17l1-3 5-5 2 2-5 5z", { stroke: G })}</>,
  print: <>{p("M5.5 7V2.5h9V7")}{p("M3 7h14v7h-2.5")}{p("M5.5 14H3")}{p("M5.5 11h9v6.5h-9z", { fill: "#fff" })}{f("M14.5 8.6h1.2v1.2h-1.2z", G)}</>,
  pdf: <>{p("M5 2.5h7l4 4v11H5z", { fill: "#fff" })}{f("M3 10h11v5H3z", R)}{t(8.5, 14, "PDF", 4.2, 700, undefined, "#fff")}</>,
  close: <>{p("M5 5l10 10M15 5L5 15")}</>,
  // ---- edit
  undo: <>{p("M7 4L3.5 7.5 7 11")}{p("M3.5 7.5h8a5 5 0 0 1 0 10H8")}</>,
  redo: <>{p("M13 4l3.5 3.5L13 11")}{p("M16.5 7.5h-8a5 5 0 0 0 0 10H12")}</>,
  find: <><circle cx="8.5" cy="8.5" r="5" fill="none" stroke="currentColor" strokeWidth="1.4" />{p("M12.2 12.2L17 17", { sw: "2" })}</>,
  replace: <>{t(6, 9, "ab", 7.5, 600)}{t(14, 18, "ac", 7.5, 600, undefined, B)}{p("M12 4.5h3.5V9")}{p("M14 7.5l1.5 1.5L17 7.5")}</>,
  selectAll: <>{p("M3 3h14v14H3z", { sw: "1" })}{f("M6 6h8v8H6z", B)}</>,
  delete: <>{p("M4 5.5h12")}{p("M8 5.5V3.5h4v2")}{p("M5.5 5.5l1 11.5h7l1-11.5")}{p("M8.5 8.5v6M11.5 8.5v6")}</>,
  // ---- font
  bold: <>{t(10, 15.5, "B", 14, 800)}</>,
  italic: <>{t(10, 15.5, "I", 14, 500, { fontStyle: "italic" })}</>,
  underline: <>{t(10, 13.5, "U", 12, 500)}{p("M5 17h10")}</>,
  strike: <>{t(10, 15, "ab", 11, 500)}{p("M3 11h14")}</>,
  fontColor: <>{t(10, 13, "A", 12, 600)}{f("M3 15.5h14v3H3z", "var(--swatch, #c00000)")}</>,
  highlight: <>{p("M6 12l6-8 3 2.5-6 8z")}{p("M6 12l-1 3 4-.5")}{f("M3 16h14v2.5H3z", "var(--swatch, #ffe500)")}</>,
  grow: <>{t(8, 15, "A", 13, 600)}{p("M14 7l2-3 2 3", { sw: "1.2" })}</>,
  shrink: <>{t(8, 15, "A", 10, 600)}{p("M14 4l2 3 2-3", { sw: "1.2" })}</>,
  clearFormat: <>{t(8, 14, "A", 12, 600)}{p("M12 11l5 5M17 11l-5 5", { stroke: R })}</>,
  subscript: <>{t(7, 13, "x", 12, 500)}{t(15, 17, "2", 7, 600, undefined, B)}</>,
  superscript: <>{t(7, 16, "x", 12, 500)}{t(15, 8, "2", 7, 600, undefined, B)}</>,
  changeCase: <>{t(10, 14.5, "Aa", 11, 600)}</>,
  // ---- paragraph
  alignLeft: <>{lines([4, 7.5, 11, 14.5], 3, [17, 12, 17, 12])}</>,
  alignCenter: <>{lines([4, 11], 3, 17)}{lines([7.5, 14.5], 5.5, 14.5)}</>,
  alignRight: <>{lines([4, 11], 3, 17)}{lines([7.5, 14.5], 8, 17)}</>,
  justify: <>{lines([4, 7.5, 11, 14.5], 3, 17)}</>,
  bullets: <>{[5, 10, 15].map((y) => <circle key={y} cx="4" cy={y} r="1.4" fill={B} />)}{lines([5, 10, 15], 8, 17)}</>,
  numbering: <>{t(4, 7, "1", 6, 700, undefined, B)}{t(4, 12, "2", 6, 700, undefined, B)}{t(4, 17, "3", 6, 700, undefined, B)}{lines([5, 10, 15], 8, 17)}</>,
  indent: <>{lines([3, 17], 3, 17)}{lines([7.5, 12.5], 9, 17)}{p("M3 7.5l3 2.5-3 2.5", { stroke: B })}</>,
  outdent: <>{lines([3, 17], 3, 17)}{lines([7.5, 12.5], 9, 17)}{p("M6 7.5l-3 2.5 3 2.5", { stroke: B })}</>,
  lineSpacing: <>{lines([4, 8, 12, 16], 9, 17)}{p("M4.5 3v14M2.5 5l2-2 2 2M2.5 15l2 2 2-2", { stroke: B })}</>,
  wrap: <>{p("M3 5h14")}{p("M3 10h11a2.5 2.5 0 0 1 0 5H10")}{p("M11.5 13l-2 2 2 2", { stroke: B })}{p("M3 15h4")}</>,
  // ---- insert
  newSlide: <>{p("M2.5 4h12v9h-12z", { fill: "#fff" })}{f("M4.5 6h8v1.5h-8z", "var(--accent, #c2541d)")}{lines([9.5], 4.5, 10)}{p("M15 13.5v5M12.5 16h5", { stroke: G, sw: "1.8" })}</>,
  layout: <>{p("M2.5 3.5h15v13h-15z")}{f("M4.5 5.5h11v2.5h-11z", B)}{p("M4.5 10h5v4.5h-5zM11 10h4.5v4.5H11z", { sw: "1" })}</>,
  picture: <>{p("M2.5 4h15v12h-15z")}{f("M3 15.5l4.5-5.5 3.5 4 2-2.5 4 4z", G)}<circle cx="13" cy="7.5" r="1.6" fill={Y} /></>,
  table: <>{p("M2.5 3.5h15v13h-15z")}{f("M2.5 3.5h15v3.5h-15z", B)}{p("M2.5 10.5h15M2.5 13.5h15M7.5 7v9.5M12.5 7v9.5", { sw: "1" })}</>,
  shapes: <>{f("M3 9h7v8H3z", B)}<circle cx="13.5" cy="7" r="4.2" fill="none" stroke="currentColor" strokeWidth="1.3" />{p("M10.5 17l3.5-6 3.5 6z", { fill: Y, stroke: "currentColor" })}</>,
  textBox: <>{p("M2.5 3.5h15v13h-15z", { sw: "1" })}{t(10, 14.5, "A", 11, 700, undefined, B)}</>,
  link: <>{p("M8.5 11.5l3-3")}{p("M7 9l-2 2a2.8 2.8 0 0 0 4 4l2-2")}{p("M13 11l2-2a2.8 2.8 0 0 0-4-4L9 7", { stroke: B })}</>,
  chart: <>{p("M3 3v14h14")}{f("M5.5 10h2.5v6H5.5z", B)}{f("M9.5 6h2.5v10H9.5z", G)}{f("M13.5 12h2.5v4h-2.5z", Y)}</>,
  comment: <>{p("M3 4h14v9.5H9l-4 3.5v-3.5H3z", { fill: "#fff" })}{lines([7.5, 10], 6, 14)}</>,
  symbol: <>{t(10, 15, "Ω", 13, 500)}</>,
  headerFooter: <>{p("M4 2.5h12v15H4z")}{f("M5.5 4h9v2.5h-9z", B)}{f("M5.5 13.5h9V16h-9z", B)}</>,
  pageBreak: <>{p("M4 2.5v5h12v-5M4 17.5v-5h12v5")}{p("M2 10h3M7.5 10h2M12 10h2M15.5 10h3", { stroke: B })}</>,
  function: <>{t(10, 15, "fx", 12, 500, { fontStyle: "italic" })}</>,
  // ---- slides
  duplicate: <>{p("M6 6h11v8H6z", { fill: "#fff" })}{p("M3 11V3h11")}</>,
  hideSlide: <>{p("M3 4h14v10H3z", { sw: "1" })}{p("M2 17L18 2", { stroke: R })}</>,
  present: <>{p("M2.5 3.5h15v10h-15z")}{p("M10 13.5V17M7 17.5h6")}{f("M8.5 6v5l4.5-2.5z", "var(--accent, #c2541d)")}</>,
  presentCurrent: <>{p("M2.5 3.5h15v10h-15z")}{p("M10 13.5V17M7 17.5h6")}{f("M7 6h1.5v5H7zM9.5 6v5l4.5-2.5z", "var(--accent, #c2541d)")}</>,
  notes: <>{p("M4 2.5h12v15H4z", { fill: "#fff" })}{lines([6, 9, 12, 15], 6.5, [13.5, 13.5, 13.5, 10])}</>,
  section: <>{p("M3 4h3v12H3z", { fill: B, stroke: "none" })}{p("M8 5h9M8 8.5h9M8 12h9M8 15.5h6")}</>,
  // ---- drawing / arrange
  fill: <>{p("M4 9l5.5-5.5L15 9l-5.5 5.5z")}{p("M9.5 3.5L7 1")}{p("M15.5 11s1.5 2 1.5 3a1.5 1.5 0 0 1-3 0c0-1 1.5-3 1.5-3z", { fill: "currentColor" })}{f("M3 16h14v2.5H3z", "var(--swatch, #2f6fc4)")}</>,
  outline: <>{p("M4 4h12v9.5H4z", { sw: "1.6" })}{f("M3 16h14v2.5H3z", "var(--swatch, #333)")}</>,
  bringFront: <>{p("M2.5 2.5h8v8h-8zM9.5 9.5h8v8h-8z", { sw: "1" })}{f("M6 6h8v8H6z", B)}</>,
  sendBack: <>{f("M2.5 2.5h8v8h-8zM9.5 9.5h8v8h-8z", B)}{p("M6 6h8v8H6z", { fill: "#fff" })}</>,
  group: <>{p("M2.5 2.5h15v15h-15z", { sw: "1", stroke: B })}{p("M5 5h6v5H5z")}<circle cx="13" cy="13" r="2.5" fill="none" stroke="currentColor" strokeWidth="1.3" /></>,
  rotate: <>{p("M15.5 7A6 6 0 1 0 16 12")}{p("M16 3v4h-4", { stroke: B })}</>,
  // ---- sheets
  sum: <>{t(10, 15.5, "Σ", 14, 500)}</>,
  sort: <>{t(6, 8, "A", 6.5, 700, undefined, B)}{t(6, 17, "Z", 6.5, 700)}{p("M14 3v14M11.5 14.5L14 17l2.5-2.5")}</>,
  filter: <>{p("M3 3.5h14l-5.5 6.5v6l-3 1.5V10z", { fill: Y })}</>,
  insertRow: <>{p("M2.5 3.5h15v4h-15zM2.5 12.5h15v4h-15z", { sw: "1" })}{p("M10 8.5v3M8.5 10h3", { stroke: G, sw: "1.8" })}</>,
  deleteRow: <>{p("M2.5 3.5h15v4h-15zM2.5 12.5h15v4h-15z", { sw: "1" })}{p("M8 10h4", { stroke: R, sw: "1.8" })}</>,
  insertColumn: <>{p("M3.5 2.5v15h4v-15zM12.5 2.5v15h4v-15z", { sw: "1" })}{p("M10 8.5v3M8.5 10h3", { stroke: G, sw: "1.8" })}</>,
  merge: <>{p("M2.5 4h15v12h-15z", { sw: "1" })}{p("M5 10h10M7 8l-2 2 2 2M13 8l2 2-2 2", { stroke: B })}</>,
  borders: <>{p("M3 3h14v14H3z", { sw: "1", stroke: "#999" })}{p("M3 17h14", { sw: "2" })}{p("M10 3v14M3 10h14", { sw: "0.8", stroke: "#999" })}</>,
  currency: <>{t(10, 15, "$", 13, 600, undefined, G)}</>,
  percent: <>{t(10, 15, "%", 12, 600)}</>,
  comma: <>{t(10, 14, "000", 6.5, 700)}</>,
  decimalUp: <>{t(9, 10, ".0", 7, 700)}{t(11, 18, ".00", 7, 700, undefined, B)}</>,
  decimalDown: <>{t(9, 10, ".00", 7, 700)}{t(11, 18, ".0", 7, 700, undefined, B)}</>,
  freeze: <>{p("M2.5 2.5h15v15h-15z", { sw: "1" })}{f("M2.5 2.5h15v4h-15zM2.5 2.5h4v15h-4z", B)}</>,
  conditional: <>{p("M2.5 3h15v14h-15z", { sw: "1" })}{f("M4 5h5v2.5H4z", R)}{f("M4 9h8v2.5H4z", Y)}{f("M4 13h11v2.5H4z", G)}</>,
  cellStyles: <>{p("M2.5 4h15v12h-15z", { sw: "1" })}{f("M3 4.5h7v5H3z", G)}{f("M10 10.5h7v5h-7z", Y)}</>,
  macro: <>{p("M4 3h12v14H4z", { sw: "1" })}{f("M8 7v6l5-3z", G)}</>,
  // ---- view
  zoom: <><circle cx="8.5" cy="8.5" r="5" fill="none" stroke="currentColor" strokeWidth="1.4" />{p("M12.2 12.2L17 17", { sw: "2" })}{p("M6.5 8.5h4M8.5 6.5v4", { stroke: B })}</>,
  zoomIn: <>{p("M5 10h10M10 5v10", { sw: "1.6" })}</>,
  zoomOut: <>{p("M5 10h10", { sw: "1.6" })}</>,
  fit: <>{p("M3 7V3h4M13 3h4v4M17 13v4h-4M7 17H3v-4")}{f("M7 7h6v6H7z", B)}</>,
  normalView: <>{p("M2.5 3.5h15v13h-15z", { sw: "1" })}{p("M6.5 3.5v13", { sw: "1" })}{f("M8 5.5h8v7H8z", B)}</>,
  readingView: <>{p("M2.5 4.5l7.5 2 7.5-2V16l-7.5 2-7.5-2z")}{p("M10 6.5V18")}</>,
  pageView: <>{p("M5 2.5h10v15H5z", { fill: "#fff" })}{lines([6, 8.5, 11, 13.5], 7, [13, 13, 13, 11])}</>,
  gridlines: <>{p("M2.5 2.5h15v15h-15zM7.5 2.5v15M12.5 2.5v15M2.5 7.5h15M2.5 12.5h15", { sw: "0.9" })}</>,
  ruler: <>{p("M2 7h16v6H2z")}{p("M5 7v2.5M8 7v3.5M11 7v2.5M14 7v3.5", { sw: "1" })}</>,
  // ---- chrome
  search: <><circle cx="8.5" cy="8.5" r="5" fill="none" stroke="currentColor" strokeWidth="1.4" />{p("M12.2 12.2L17 17", { sw: "1.6" })}</>,
  more: <>{[5, 10, 15].map((x) => <circle key={x} cx={x} cy="10" r="1.3" fill="currentColor" />)}</>,
  chevronDown: <>{p("M5 8l5 5 5-5")}</>,
  chevronUp: <>{p("M5 12l5-5 5 5")}</>,
  chevronRight: <>{p("M8 5l5 5-5 5")}</>,
  chevronLeft: <>{p("M12 5l-5 5 5 5")}</>,
  check: <>{p("M4 10.5l4 4 8-9", { sw: "1.6" })}</>,
  minimize: <>{p("M5 10h10", { sw: "1" })}</>,
  maximize: <>{p("M5 5h10v10H5z", { sw: "1" })}</>,
  restore: <>{p("M5 7.5h7.5V15H5z", { sw: "1" })}{p("M7.5 7.5V5H15v7.5h-2.5", { sw: "1" })}</>,
  windowClose: <>{p("M5 5l10 10M15 5L5 15", { sw: "1" })}</>,
  back: <>{p("M16 10H4M9 5l-5 5 5 5", { sw: "1.6" })}</>,
  menu: <>{p("M3 5.5h14M3 10h14M3 14.5h14", { sw: "1.6" })}</>,
  ribbon: <>{p("M2.5 4h15v6h-15z")}{f("M4.5 6h3v2h-3zM9 6h3v2H9z", B)}{p("M2.5 13h15M2.5 16h9")}</>,
  edit: <>{p("M4 16l1-4 8.5-8.5 3 3L8 15z")}{p("M11.5 5.5l3 3")}{f("M3 17.5h7V19H3z", B)}</>,
  calendar: <>{p("M3 5h14v12H3z", { fill: "#fff" })}{f("M3 5h14v3H3z", R)}{p("M3 5h14v3H3z")}{p("M6.5 3v3.5M13.5 3v3.5")}{p("M6 11h1.5M9.25 11h1.5M12.5 11h1.5M6 14h1.5M9.25 14h1.5", { sw: "1.5" })}</>,
  margins: <>{p("M4.5 2.5h11v15h-11z", { fill: "#fff" })}{p("M7 2.5v15M13 2.5v15M4.5 5h11M4.5 15h11", { stroke: B, sw: "1" })}</>,
  orientation: <>{p("M3 6h9v11.5H3z", { fill: "#fff" })}{p("M8 3h4.5a4 4 0 0 1 4 4v2.5", { stroke: B })}{p("M14.5 7.5l2 2 2-2", { stroke: B })}</>,
  pageSize: <>{p("M4 2.5h9v13H4z", { fill: "#fff" })}{p("M7 6h9.5v11.5H7z", { fill: "#fff" })}{p("M9.5 15l5-5M14.5 13v-3h-3", { stroke: B })}</>,
  columns: <>{p("M3 3h14v14H3z", { fill: "#fff" })}{lines([6, 8.5, 11, 13.5], 5, 9)}{lines([6, 8.5, 11, 13.5], 11, 15)}</>,
  keyboard: <>{p("M2.5 5.5h15v9h-15z", { fill: "#fff" })}{p("M5 8h1M8 8h1M11 8h1M14 8h1M5 10.5h1M8 10.5h1M11 10.5h1M14 10.5h1M7 12.5h6", { sw: "1.4" })}</>,
  info: <><circle cx="10" cy="10" r="7.5" fill="none" stroke="currentColor" strokeWidth="1.3" />{p("M10 9v5", { sw: "1.6" })}<circle cx="10" cy="6.3" r="1" fill="currentColor" /></>,
  settings: <><circle cx="10" cy="10" r="2.6" fill="none" stroke="currentColor" strokeWidth="1.3" />{p("M10 2v2.5M10 15.5V18M2 10h2.5M15.5 10H18M4.3 4.3l1.8 1.8M13.9 13.9l1.8 1.8M4.3 15.7l1.8-1.8M13.9 6.1l1.8-1.8")}</>,
  share: <>{p("M10 13V3M6.5 6.5L10 3l3.5 3.5")}{p("M5 9H3.5v8.5h13V9H15")}</>,
  launcher: <>{p("M9 4H4v12h12v-5", { sw: "1.2" })}{p("M9 9l7 7M11 16h5v-5", { sw: "1.2" })}</>,
  plus: <>{p("M10 4v12M4 10h12", { sw: "1.6" })}</>,
  minus: <>{p("M4 10h12", { sw: "1.6" })}</>,
  arrowUp: <>{p("M10 16V4M5 9l5-5 5 5", { sw: "1.5" })}</>,
  arrowDown: <>{p("M10 4v12M5 11l5 5 5-5", { sw: "1.5" })}</>,
};

export type IconName = keyof typeof ICONS;
export const iconNames = Object.keys(ICONS);

export interface IconProps {
  name: string;
  size?: number;
  /** Colour for icons with a colour bar (font colour, fill, highlight). */
  swatch?: string;
  className?: string;
  title?: string;
}

/** One of our own line-drawn icons. Unknown names render an empty square so layouts don't jump. */
export function Icon({ name, size = 20, swatch, className, title }: IconProps) {
  return (
    <svg
      className={"os-svgicon" + (className ? " " + className : "")}
      width={size}
      height={size}
      viewBox="0 0 20 20"
      aria-hidden={title ? undefined : true}
      role={title ? "img" : undefined}
      style={swatch ? ({ "--swatch": swatch } as CSSProperties) : undefined}
    >
      {title && <title>{title}</title>}
      {ICONS[name] ?? null}
    </svg>
  );
}
