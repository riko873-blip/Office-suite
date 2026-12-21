import { NS, OpcPackage, REL, childElements, parseXml } from "@office/ooxml";

export interface LevelDef {
  fmt: string; // decimal, bullet, lowerLetter, upperRoman...
  text: string; // lvlText, e.g. "%1." or "•"
  start: number;
  indentTw: number;
}

export interface NumberingInfo {
  /** numId -> levels (index = ilvl) */
  nums: Map<string, LevelDef[]>;
  /** numId -> abstractNumId, so restart-free counters are shared per abstract list */
  abstractOf: Map<string, string>;
}

const W = NS.w;
const isW = (el: Element, local: string) => el.namespaceURI === W && el.localName === local;
const wAttr = (el: Element, local: string) => el.getAttributeNS(W, local) ?? el.getAttribute(`w:${local}`);
const child = (el: Element | undefined, local: string) => (el ? childElements(el).find((c) => isW(c, local)) : undefined);

/** numIds the editor uses for lists created here; replaced with real ids on save. */
export const NEW_BULLET = "new-bullet";
export const NEW_DECIMAL = "new-decimal";

export function numberingPath(pkg: OpcPackage, mainPath: string): string | undefined {
  const rel = pkg.getRels(mainPath).find((r) => r.type === REL.numbering);
  return rel ? pkg.resolveTarget(mainPath, rel.target) : undefined;
}

function readLevels(abs: Element): LevelDef[] {
  const out: LevelDef[] = [];
  for (const lvl of childElements(abs)) {
    if (!isW(lvl, "lvl")) continue;
    const i = Number(wAttr(lvl, "ilvl") ?? 0);
    const ind = child(child(lvl, "pPr"), "ind");
    out[i] = {
      fmt: wAttr(child(lvl, "numFmt") ?? lvl, "val") ?? "decimal",
      text: wAttr(child(lvl, "lvlText") ?? lvl, "val") ?? "",
      start: Number(wAttr(child(lvl, "start") ?? lvl, "val") ?? 1) || 1,
      indentTw: Number((ind && (wAttr(ind, "left") ?? wAttr(ind, "start"))) ?? 720 * (i + 1)),
    };
  }
  return out;
}

export function readNumbering(pkg: OpcPackage, mainPath: string): NumberingInfo {
  const info: NumberingInfo = { nums: new Map(), abstractOf: new Map() };
  const path = numberingPath(pkg, mainPath);
  const text = path && pkg.getText(path);
  if (text) {
    const root = parseXml(text).documentElement;
    const abstracts = new Map<string, LevelDef[]>();
    for (const el of childElements(root)) {
      if (isW(el, "abstractNum")) abstracts.set(wAttr(el, "abstractNumId") ?? "", readLevels(el));
    }
    for (const el of childElements(root)) {
      if (!isW(el, "num")) continue;
      const id = wAttr(el, "numId") ?? "";
      const absId = wAttr(child(el, "abstractNumId") ?? el, "val") ?? "";
      const levels = [...(abstracts.get(absId) ?? [])];
      // Level overrides (start values only, which is what lists usually use).
      for (const ov of childElements(el)) {
        if (!isW(ov, "lvlOverride")) continue;
        const i = Number(wAttr(ov, "ilvl") ?? 0);
        const so = child(ov, "startOverride");
        const lvl = child(ov, "lvl");
        if (lvl) levels[i] = readLevels(ov)[i] ?? levels[i];
        if (so && levels[i]) levels[i] = { ...levels[i], start: Number(wAttr(so, "val")) || 1 };
      }
      info.nums.set(id, levels);
      info.abstractOf.set(id, absId);
    }
  }
  info.nums.set(NEW_BULLET, BULLET_LEVELS);
  info.nums.set(NEW_DECIMAL, DECIMAL_LEVELS);
  return info;
}

const BULLETS = ["•", "o", "▪"];
const BULLET_LEVELS: LevelDef[] = Array.from({ length: 9 }, (_, i) => ({ fmt: "bullet", text: BULLETS[i % 3], start: 1, indentTw: 720 * (i + 1) }));
const DEC_FMTS = ["decimal", "lowerLetter", "lowerRoman"];
const DECIMAL_LEVELS: LevelDef[] = Array.from({ length: 9 }, (_, i) => ({ fmt: DEC_FMTS[i % 3], text: `%${i + 1}.`, start: 1, indentTw: 720 * (i + 1) }));

function roman(n: number): string {
  const map: [number, string][] = [[1000, "m"], [900, "cm"], [500, "d"], [400, "cd"], [100, "c"], [90, "xc"], [50, "l"], [40, "xl"], [10, "x"], [9, "ix"], [5, "v"], [4, "iv"], [1, "i"]];
  let s = "";
  for (const [v, r] of map) while (n >= v) { s += r; n -= v; }
  return s;
}

function letter(n: number): string {
  let s = "";
  while (n > 0) { n--; s = String.fromCharCode(97 + (n % 26)) + s; n = Math.floor(n / 26); }
  return s;
}

export function formatNumber(n: number, fmt: string): string {
  switch (fmt) {
    case "lowerLetter": return letter(n);
    case "upperLetter": return letter(n).toUpperCase();
    case "lowerRoman": return roman(n);
    case "upperRoman": return roman(n).toUpperCase();
    case "decimalZero": return n < 10 ? `0${n}` : String(n);
    case "none": return "";
    default: return String(n);
  }
}

/** Tracks list counters through a document, in order. */
export class ListCounter {
  private counters = new Map<string, number[]>();
  constructor(private info: NumberingInfo) {}

  next(numId: string, ilvl: number): { marker: string; indentTw: number } | null {
    const levels = this.info.nums.get(numId);
    if (!levels || numId === "0") return null;
    const key = this.info.abstractOf.get(numId) ?? numId;
    const c = this.counters.get(key) ?? [];
    for (let i = 0; i <= ilvl; i++) if (c[i] === undefined) c[i] = (levels[i]?.start ?? 1) - 1;
    c[ilvl] += 1;
    c.length = ilvl + 1; // deeper levels restart
    this.counters.set(key, c);
    const lvl = levels[ilvl] ?? levels[0];
    if (!lvl) return null;
    if (lvl.fmt === "bullet") return { marker: bulletGlyph(lvl.text), indentTw: lvl.indentTw };
    const marker = lvl.text.replace(/%(\d)/g, (_, d) => {
      const i = Number(d) - 1;
      return formatNumber(c[i] ?? levels[i]?.start ?? 1, levels[i]?.fmt ?? "decimal");
    });
    return { marker, indentTw: lvl.indentTw };
  }
}

/** Symbol/Wingdings bullets are private-use characters; show a normal bullet. */
function bulletGlyph(t: string): string {
  if (!t) return "•";
  const code = t.charCodeAt(0);
  if (code >= 0xf000) return code === 0xf0a7 ? "▪" : code === 0xf0d8 ? "➢" : "•";
  return t;
}

// ---- writing new list definitions --------------------------------------------

const NUMBERING_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml";

function abstractXml(id: number, kind: "bullet" | "decimal"): string {
  const lvls = Array.from({ length: 9 }, (_, i) => {
    const ind = `<w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr>`;
    if (kind === "bullet") {
      const glyph = ["\uF0B7", "o", "\uF0A7"][i % 3];
      const font = ["Symbol", "Courier New", "Wingdings"][i % 3];
      return `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="${glyph}"/><w:lvlJc w:val="left"/>${ind}<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:hint="default"/></w:rPr></w:lvl>`;
    }
    return `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="${DEC_FMTS[i % 3]}"/><w:lvlText w:val="%${i + 1}."/><w:lvlJc w:val="left"/>${ind}</w:lvl>`;
  }).join("");
  return `<w:abstractNum w:abstractNumId="${id}"><w:multiLevelType w:val="hybridMultilevel"/>${lvls}</w:abstractNum>`;
}

/**
 * Adds numbering definitions for lists created in the editor and returns the
 * real numIds to use for NEW_BULLET / NEW_DECIMAL.
 */
export function allocateNewLists(pkg: OpcPackage, mainPath: string, need: { bullet: boolean; decimal: boolean }): Record<string, string> {
  const ids: Record<string, string> = {};
  if (!need.bullet && !need.decimal) return ids;
  let path = numberingPath(pkg, mainPath);
  if (!path) {
    path = "word/numbering.xml";
    pkg.setText(path, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:numbering xmlns:w="${W}"></w:numbering>`);
    pkg.addRel(mainPath, REL.numbering, "numbering.xml");
    pkg.setOverride(path, NUMBERING_CT);
  }
  let text = pkg.getText(path)!;
  const maxOf = (re: RegExp) => Math.max(0, ...[...text.matchAll(re)].map((m) => Number(m[1])));
  let absId = maxOf(/w:abstractNumId="(\d+)"/g) + 1;
  let numId = maxOf(/<w:num\b[^>]*w:numId="(\d+)"/g) + 1;
  let abstracts = "";
  let nums = "";
  for (const kind of ["bullet", "decimal"] as const) {
    if (!need[kind]) continue;
    abstracts += abstractXml(absId, kind);
    nums += `<w:num w:numId="${numId}"><w:abstractNumId w:val="${absId}"/></w:num>`;
    ids[kind === "bullet" ? NEW_BULLET : NEW_DECIMAL] = String(numId);
    absId++;
    numId++;
  }
  // Schema order: all abstractNum before any num.
  const firstNum = text.search(/<w:num\b/);
  if (firstNum >= 0) text = text.slice(0, firstNum) + abstracts + text.slice(firstNum);
  else text = text.replace(/<\/w:numbering>/, abstracts + "</w:numbering>");
  const close = text.lastIndexOf("</w:numbering>");
  const lastNumEnd = text.lastIndexOf("</w:num>");
  const insertAt = lastNumEnd >= 0 ? lastNumEnd + "</w:num>".length : close;
  text = text.slice(0, insertAt) + nums + text.slice(insertAt);
  pkg.setText(path, text);
  return ids;
}
