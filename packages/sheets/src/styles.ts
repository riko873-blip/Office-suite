/** Cell formatting: fonts, fills, borders, alignment, number formats. Styles are interned. */

export interface Color {
  /** ARGB hex, e.g. "FFFF0000" */
  rgb?: string;
  theme?: number;
  tint?: number;
  indexed?: number;
  auto?: boolean;
}

export interface Font {
  name: string;
  size: number;
  bold?: boolean;
  italic?: boolean;
  underline?: "single" | "double" | "singleAccounting" | "doubleAccounting";
  strike?: boolean;
  color?: Color;
  vertAlign?: "superscript" | "subscript";
  family?: number;
  scheme?: string;
}

export interface Fill {
  pattern: string; // "none", "solid", "gray125", ...
  fg?: Color;
  bg?: Color;
}

export type BorderStyle =
  | "thin" | "medium" | "thick" | "dashed" | "dotted" | "double" | "hair"
  | "mediumDashed" | "dashDot" | "mediumDashDot" | "dashDotDot" | "mediumDashDotDot" | "slantDashDot";

export interface BorderEdge { style: BorderStyle; color?: Color }

export interface Border {
  left?: BorderEdge;
  right?: BorderEdge;
  top?: BorderEdge;
  bottom?: BorderEdge;
  diagonal?: BorderEdge;
  diagonalUp?: boolean;
  diagonalDown?: boolean;
}

export interface Alignment {
  horizontal?: "general" | "left" | "center" | "right" | "fill" | "justify" | "centerContinuous" | "distributed";
  vertical?: "top" | "center" | "bottom" | "justify" | "distributed";
  wrapText?: boolean;
  shrinkToFit?: boolean;
  indent?: number;
  textRotation?: number;
}

export interface Style {
  font: Font;
  fill: Fill;
  border: Border;
  numFmt: string;
  alignment: Alignment;
  locked: boolean;
  hidden: boolean;
}

export const DEFAULT_FONT: Font = { name: "Calibri", size: 11, family: 2, scheme: "minor" };

export function defaultStyle(font: Font = DEFAULT_FONT): Style {
  return { font, fill: { pattern: "none" }, border: {}, numFmt: "General", alignment: {}, locked: true, hidden: false };
}

/** Stable JSON for interning (drops undefined/false noise). */
function keyOf(o: unknown): string {
  return JSON.stringify(o, (_k, v) => (v === undefined || v === false ? undefined : v));
}

/** Interned list of styles; cells store an index into it. Index 0 is the workbook default. */
export class StyleTable {
  private list: Style[] = [];
  private index = new Map<string, number>();

  constructor(defaultFont: Font = DEFAULT_FONT) {
    this.intern(defaultStyle(defaultFont));
  }

  get count(): number { return this.list.length; }
  get(id: number): Style { return this.list[id] ?? this.list[0]; }
  all(): readonly Style[] { return this.list; }

  intern(s: Style): number {
    const k = keyOf(s);
    let id = this.index.get(k);
    if (id === undefined) {
      id = this.list.length;
      this.list.push(freeze(s));
      this.index.set(k, id);
    }
    return id;
  }

  /** Return the id of `base` with a change applied. */
  derive(base: number, change: (s: Style) => Style): number {
    return this.intern(change(structuredClone(this.get(base)) as Style));
  }

  /** Replace the whole table (used by the reader). */
  reset(styles: Style[]): number[] {
    this.list = [];
    this.index.clear();
    return styles.map((s) => this.intern(s));
  }
}

function freeze<T>(o: T): T {
  return o;
}

// ---- colors -----------------------------------------------------------------

/** Excel's default 64-colour indexed palette (ColorIndex 1..56 map to indexes 8..63). */
export const INDEXED_COLORS = [
  "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
  "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
  "800000", "008000", "000080", "808000", "800080", "008080", "C0C0C0", "808080",
  "9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF",
  "000080", "FF00FF", "FFFF00", "00FFFF", "800080", "800000", "008080", "0000FF",
  "00CCFF", "CCFFFF", "CCFFCC", "FFFF99", "99CCFF", "FF99CC", "CC99FF", "FFCC99",
  "3366FF", "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699", "969696",
  "003366", "339966", "003300", "333300", "993300", "993366", "333399", "333333",
];

/** Office default theme colours (dk1, lt1, dk2, lt2, accent1..6, hlink, folHlink). */
export const THEME_COLORS = ["000000", "FFFFFF", "44546A", "E7E6E6", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47", "0563C1", "954F72"];

function applyTint(hex: string, tint: number): string {
  if (!tint) return hex;
  const ch = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255);
  // RGB -> HSL
  const max = Math.max(...ch), min = Math.min(...ch);
  let h = 0, s = 0;
  let l = (max + min) / 2;
  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    const [r, g, b] = ch;
    h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
    h /= 6;
  }
  l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
  const hue = (p: number, q: number, t: number) => {
    if (t < 0) t += 1; if (t > 1) t -= 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  let out: number[];
  if (s === 0) out = [l, l, l];
  else {
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
    const p = 2 * l - q;
    out = [hue(p, q, h + 1 / 3), hue(p, q, h), hue(p, q, h - 1 / 3)];
  }
  return out.map((v) => Math.round(v * 255).toString(16).padStart(2, "0")).join("").toUpperCase();
}

/** Resolve a Color to "RRGGBB" (undefined for automatic). */
export function resolveColor(c: Color | undefined, theme: string[] = THEME_COLORS, indexed: string[] = INDEXED_COLORS): string | undefined {
  if (!c || c.auto) return undefined;
  let hex: string | undefined;
  if (c.rgb) hex = c.rgb.length === 8 ? c.rgb.slice(2) : c.rgb;
  else if (c.theme !== undefined) hex = theme[c.theme];
  else if (c.indexed !== undefined) {
    if (c.indexed === 64) return undefined; // system foreground
    hex = indexed[c.indexed];
  }
  if (!hex) return undefined;
  return applyTint(hex.toUpperCase(), c.tint ?? 0);
}

/** VBA colour (BGR long) <-> Color */
export function colorFromVba(v: number): Color {
  const r = v & 255, g = (v >> 8) & 255, b = (v >> 16) & 255;
  return { rgb: "FF" + [r, g, b].map((x) => x.toString(16).padStart(2, "0")).join("").toUpperCase() };
}
export function colorToVba(c: Color | undefined, fallback = 0): number {
  const hex = resolveColor(c);
  if (!hex) return fallback;
  const r = parseInt(hex.slice(0, 2), 16), g = parseInt(hex.slice(2, 4), 16), b = parseInt(hex.slice(4, 6), 16);
  return r + g * 256 + b * 65536;
}

/** Rough text width in points for a font (used where no canvas is available: AutoFit, row heights). */
export function estimateTextWidth(text: string, font: Font): number {
  let units = 0;
  for (const ch of text) {
    if (/[il.,:;'|!]/.test(ch)) units += 0.3;
    else if (/[fjtrI ]/.test(ch)) units += 0.4;
    else if (/[mwMW@]/.test(ch)) units += 0.9;
    else if (/[A-Z0-9#$%&]/.test(ch)) units += 0.65;
    else units += 0.55;
  }
  return units * font.size * (font.bold ? 1.07 : 1);
}

