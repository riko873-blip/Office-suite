import { NS, children, attr, attrNum, type XElement } from "./xml";

export interface ColorContext {
  /** Theme colour scheme: dk1, lt1, dk2, lt2, accent1..6, hlink, folHlink -> RRGGBB */
  scheme: Record<string, string>;
  /** Master colour map: bg1 -> lt1, tx1 -> dk1 ... */
  clrMap: Record<string, string>;
  /** Placeholder colour when resolving theme style-matrix entries. */
  phClr?: string;
}

export interface RGBA {
  r: number;
  g: number;
  b: number;
  a: number;
}

const PRESET: Record<string, string> = {
  black: "000000", white: "FFFFFF", red: "FF0000", green: "008000", blue: "0000FF", yellow: "FFFF00",
  cyan: "00FFFF", magenta: "FF00FF", gray: "808080", grey: "808080", darkGray: "A9A9A9", lightGray: "D3D3D3",
  orange: "FFA500", purple: "800080", navy: "000080", maroon: "800000", olive: "808000", teal: "008080",
  silver: "C0C0C0", lime: "00FF00", darkBlue: "00008B", darkRed: "8B0000", darkGreen: "006400",
};

const SYS: Record<string, string> = { windowText: "000000", window: "FFFFFF", btnFace: "F0F0F0", highlight: "0078D7", highlightText: "FFFFFF", grayText: "6D6D6D" };

const COLOR_TAGS = new Set(["srgbClr", "schemeClr", "sysClr", "prstClr", "scrgbClr", "hslClr"]);

/** Find the first colour element among el's children (e.g. inside a:solidFill). */
export function findColorEl(el: XElement | null | undefined): XElement | null {
  for (const c of children(el, NS.a)) if (COLOR_TAGS.has(c.localName!)) return c;
  return null;
}

export function hexToRgba(hex: string, a = 1): RGBA {
  const h = hex.replace("#", "").padStart(6, "0");
  return { r: parseInt(h.slice(0, 2), 16), g: parseInt(h.slice(2, 4), 16), b: parseInt(h.slice(4, 6), 16), a };
}

export function rgbaToCss(c: RGBA): string {
  const r = Math.round(clamp(c.r, 0, 255)), g = Math.round(clamp(c.g, 0, 255)), b = Math.round(clamp(c.b, 0, 255));
  return c.a >= 1 ? `rgb(${r},${g},${b})` : `rgba(${r},${g},${b},${+c.a.toFixed(3)})`;
}

export function rgbaToHex(c: RGBA): string {
  const h = (v: number) => Math.round(clamp(v, 0, 255)).toString(16).padStart(2, "0");
  return (h(c.r) + h(c.g) + h(c.b)).toUpperCase();
}

function clamp(v: number, lo: number, hi: number) {
  return Math.min(hi, Math.max(lo, v));
}

function schemeHex(name: string, ctx: ColorContext): string | undefined {
  if (name === "phClr") return ctx.phClr ?? "000000";
  const mapped = ctx.clrMap[name] ?? name;
  return ctx.scheme[mapped] ?? ctx.scheme[name];
}

/** Resolve a colour element (srgbClr, schemeClr, ...) to RGBA, applying modifiers. */
export function resolveColor(el: XElement | null | undefined, ctx: ColorContext): RGBA | null {
  if (!el) return null;
  let base: RGBA | null = null;
  switch (el.localName) {
    case "srgbClr":
      base = hexToRgba(attr(el, "val") ?? "000000");
      break;
    case "schemeClr": {
      const hex = schemeHex(attr(el, "val") ?? "", ctx);
      base = hexToRgba(hex ?? "000000");
      break;
    }
    case "sysClr":
      base = hexToRgba(attr(el, "lastClr") ?? SYS[attr(el, "val") ?? ""] ?? "000000");
      break;
    case "prstClr":
      base = hexToRgba(PRESET[attr(el, "val") ?? ""] ?? "000000");
      break;
    case "scrgbClr": {
      const lin = (v: number) => {
        const x = v / 100000;
        return 255 * (x <= 0.0031308 ? 12.92 * x : 1.055 * Math.pow(x, 1 / 2.4) - 0.055);
      };
      base = { r: lin(attrNum(el, "r") ?? 0), g: lin(attrNum(el, "g") ?? 0), b: lin(attrNum(el, "b") ?? 0), a: 1 };
      break;
    }
    case "hslClr": {
      const [r, g, b] = hslToRgb((attrNum(el, "hue") ?? 0) / 60000, (attrNum(el, "sat") ?? 0) / 100000, (attrNum(el, "lum") ?? 0) / 100000);
      base = { r, g, b, a: 1 };
      break;
    }
    default:
      return null;
  }
  return applyModifiers(base, el);
}

export function resolveColorIn(parent: XElement | null | undefined, ctx: ColorContext): RGBA | null {
  return resolveColor(findColorEl(parent), ctx);
}

function applyModifiers(c: RGBA, el: XElement): RGBA {
  let { r, g, b, a } = c;
  for (const m of children(el, NS.a)) {
    const v = (attrNum(m, "val") ?? 0) / 100000;
    switch (m.localName) {
      case "alpha":
        a = v;
        break;
      case "alphaMod":
        a *= v;
        break;
      case "alphaOff":
        a += v;
        break;
      case "tint": // blend towards white
        r = r * v + 255 * (1 - v);
        g = g * v + 255 * (1 - v);
        b = b * v + 255 * (1 - v);
        break;
      case "shade": // blend towards black
        r *= v;
        g *= v;
        b *= v;
        break;
      case "lumMod":
      case "lumOff":
      case "satMod":
      case "satOff":
      case "hueMod":
      case "hueOff":
      case "lum":
      case "sat":
      case "hue": {
        let [h, s, l] = rgbToHsl(r, g, b);
        if (m.localName === "lumMod") l *= v;
        else if (m.localName === "lumOff") l += v;
        else if (m.localName === "lum") l = v;
        else if (m.localName === "satMod") s *= v;
        else if (m.localName === "satOff") s += v;
        else if (m.localName === "sat") s = v;
        else if (m.localName === "hueMod") h *= v;
        else if (m.localName === "hueOff") h += (attrNum(m, "val") ?? 0) / 60000;
        else if (m.localName === "hue") h = (attrNum(m, "val") ?? 0) / 60000;
        [r, g, b] = hslToRgb(((h % 6) + 6) % 6, clamp(s, 0, 1), clamp(l, 0, 1));
        break;
      }
      case "inv":
        r = 255 - r;
        g = 255 - g;
        b = 255 - b;
        break;
      case "gray": {
        const y = 0.299 * r + 0.587 * g + 0.114 * b;
        r = g = b = y;
        break;
      }
      case "comp": {
        const [h, s, l] = rgbToHsl(r, g, b);
        [r, g, b] = hslToRgb((h + 3) % 6, s, l);
        break;
      }
    }
  }
  return { r, g, b, a: clamp(a, 0, 1) };
}

/** h in [0,6), s,l in [0,1] */
function rgbToHsl(r: number, g: number, b: number): [number, number, number] {
  r /= 255;
  g /= 255;
  b /= 255;
  const max = Math.max(r, g, b), min = Math.min(r, g, b);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  let h: number;
  if (max === r) h = (g - b) / d + (g < b ? 6 : 0);
  else if (max === g) h = (b - r) / d + 2;
  else h = (r - g) / d + 4;
  return [h, s, l];
}

function hslToRgb(h: number, s: number, l: number): [number, number, number] {
  if (s === 0) return [l * 255, l * 255, l * 255];
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const f = (t: number) => {
    t = ((t % 6) + 6) % 6;
    if (t < 1) return p + (q - p) * t;
    if (t < 3) return q;
    if (t < 4) return p + (q - p) * (4 - t);
    return p;
  };
  return [f(h + 2) * 255, f(h) * 255, f(h - 2) * 255];
}
