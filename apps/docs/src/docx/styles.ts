import { NS, OpcPackage, REL, childElements, parseXml } from "@office/ooxml";

export interface ParaStyle {
  id: string;
  name: string;
  basedOn: string | null;
  /** CSS declarations resolved through basedOn and docDefaults. */
  css: Record<string, string>;
  /** List numbering inherited from the style (e.g. "List Bullet"). */
  numId: string | null;
  ilvl: number;
}

export interface StyleInfo {
  paragraph: ParaStyle[];
  defaultParaStyle: string | null;
  baseCss: Record<string, string>;
}

const W = NS.w;
const isW = (el: Element, local: string) => el.namespaceURI === W && el.localName === local;
const wAttr = (el: Element, local: string) => el.getAttributeNS(W, local) ?? el.getAttribute(`w:${local}`);
const child = (el: Element | undefined, local: string) => (el ? childElements(el).find((c) => isW(c, local)) : undefined);
const on = (el: Element | undefined) => !!el && !["0", "false", "off"].includes(wAttr(el, "val") ?? "1");

interface ThemeFonts {
  major: string;
  minor: string;
}

function readTheme(pkg: OpcPackage, mainPath: string): ThemeFonts {
  const fonts = { major: "Calibri Light", minor: "Calibri" };
  const rel = pkg.getRels(mainPath).find((r) => r.type.endsWith("/theme"));
  if (!rel) return fonts;
  const doc = pkg.getXml(pkg.resolveTarget(mainPath, rel.target));
  if (!doc) return fonts;
  const latin = (tag: string) => doc.getElementsByTagNameNS(NS.a, tag)[0]?.getElementsByTagNameNS(NS.a, "latin")[0]?.getAttribute("typeface");
  fonts.major = latin("majorFont") || fonts.major;
  fonts.minor = latin("minorFont") || fonts.minor;
  return fonts;
}

const SERIF = /times|cambria|georgia|garamond|book|serif|roman/i;

/** A CSS font stack with sensible fallbacks when the document's font isn't installed. */
export function fontStack(name: string): string {
  const safe = name.replace(/["\\]/g, "");
  return SERIF.test(safe) ? `"${safe}", Cambria, "Times New Roman", serif` : `"${safe}", Calibri, "Segoe UI", Carlito, sans-serif`;
}

function propsToCss(pPr: Element | undefined, rPr: Element | undefined, theme: ThemeFonts): Record<string, string> {
  const css: Record<string, string> = {};
  if (rPr) {
    const sz = child(rPr, "sz");
    if (sz) css["font-size"] = `${Number(wAttr(sz, "val")) / 2}pt`;
    const b = child(rPr, "b");
    if (b) css["font-weight"] = on(b) ? "bold" : "normal";
    const i = child(rPr, "i");
    if (i) css["font-style"] = on(i) ? "italic" : "normal";
    const color = child(rPr, "color");
    const cv = color && wAttr(color, "val");
    if (cv && cv !== "auto") css.color = `#${cv}`;
    const caps = child(rPr, "caps");
    if (caps) css["text-transform"] = on(caps) ? "uppercase" : "none";
    const sc = child(rPr, "smallCaps");
    if (sc) css["font-variant"] = on(sc) ? "small-caps" : "normal";
    const fonts = child(rPr, "rFonts");
    if (fonts) {
      const t = wAttr(fonts, "asciiTheme");
      const name = wAttr(fonts, "ascii") ?? (t ? (t.startsWith("major") ? theme.major : theme.minor) : null);
      if (name) css["font-family"] = fontStack(name);
    }
  }
  if (pPr) {
    const sp = child(pPr, "spacing");
    if (sp) {
      const before = wAttr(sp, "before");
      const after = wAttr(sp, "after");
      const line = wAttr(sp, "line");
      const rule = wAttr(sp, "lineRule") ?? "auto";
      if (before !== null) css["margin-top"] = `${Number(before) / 20}pt`;
      if (after !== null) css["margin-bottom"] = `${Number(after) / 20}pt`;
      if (line !== null) css["line-height"] = rule === "auto" ? `${(Number(line) / 240) * 1.15}` : `${Number(line) / 20}pt`;
    }
    const ind = child(pPr, "ind");
    if (ind) {
      const left = wAttr(ind, "left") ?? wAttr(ind, "start");
      const right = wAttr(ind, "right") ?? wAttr(ind, "end");
      const first = wAttr(ind, "firstLine");
      const hanging = wAttr(ind, "hanging");
      if (left !== null) css["padding-left"] = `${Number(left) / 20}pt`;
      if (right !== null) css["padding-right"] = `${Number(right) / 20}pt`;
      if (first !== null) css["text-indent"] = `${Number(first) / 20}pt`;
      if (hanging !== null) css["text-indent"] = `-${Number(hanging) / 20}pt`;
    }
    const jc = child(pPr, "jc");
    const j = jc && wAttr(jc, "val");
    if (j) css["text-align"] = j === "both" ? "justify" : j === "center" ? "center" : j === "right" || j === "end" ? "right" : "left";
  }
  return css;
}

export function readStyles(pkg: OpcPackage, mainPath: string): StyleInfo {
  const theme = readTheme(pkg, mainPath);
  const info: StyleInfo = { paragraph: [], defaultParaStyle: null, baseCss: { "font-family": fontStack(theme.minor), "font-size": "10pt" } };
  const rel = pkg.getRels(mainPath).find((r) => r.type === REL.styles);
  const text = rel ? pkg.getText(pkg.resolveTarget(mainPath, rel.target)) : undefined;
  if (!text) return info;
  const doc = parseXml(text);
  const root = doc.documentElement;

  const defaults = child(root, "docDefaults");
  const defR = child(child(defaults, "rPrDefault"), "rPr");
  const defP = child(child(defaults, "pPrDefault"), "pPr");
  Object.assign(info.baseCss, propsToCss(defP, defR, theme));
  if (!defR || !child(defR, "rFonts")) info.baseCss["font-family"] = fontStack(theme.minor);

  const raw = new Map<string, { name: string; basedOn: string | null; css: Record<string, string>; numId: string | null; ilvl: number | null }>();
  for (const s of childElements(root)) {
    if (!isW(s, "style") || wAttr(s, "type") !== "paragraph") continue;
    const id = wAttr(s, "styleId");
    if (!id) continue;
    const name = wAttr(child(s, "name")!, "val") ?? id;
    const basedOnEl = child(s, "basedOn");
    const numPr = child(child(s, "pPr"), "numPr");
    const numIdEl = child(numPr, "numId");
    const ilvlEl = child(numPr, "ilvl");
    raw.set(id, {
      numId: numIdEl ? wAttr(numIdEl, "val") : null,
      ilvl: ilvlEl ? Number(wAttr(ilvlEl, "val") ?? 0) : null,
      name,
      basedOn: basedOnEl ? wAttr(basedOnEl, "val") : null,
      css: propsToCss(child(s, "pPr"), child(s, "rPr"), theme),
    });
    if (wAttr(s, "default") === "1" || wAttr(s, "default") === "true") info.defaultParaStyle = id;
  }

  const resolve = (id: string, depth = 0): Record<string, string> => {
    const s = raw.get(id);
    if (!s || depth > 20) return {};
    return { ...(s.basedOn ? resolve(s.basedOn, depth + 1) : {}), ...s.css };
  };
  const resolveNum = (id: string, depth = 0): { numId: string | null; ilvl: number } => {
    const s = raw.get(id);
    if (!s || depth > 20) return { numId: null, ilvl: 0 };
    if (s.numId !== null) return { numId: s.numId, ilvl: s.ilvl ?? 0 };
    return s.basedOn ? resolveNum(s.basedOn, depth + 1) : { numId: null, ilvl: 0 };
  };
  for (const [id, s] of raw) {
    info.paragraph.push({ id, name: s.name, basedOn: s.basedOn, css: resolve(id), ...resolveNum(id) });
  }
  return info;
}

/** Stylesheet for the editor, scoped under `scope`. */
export function stylesToCss(info: StyleInfo, scope: string): string {
  const decl = (css: Record<string, string>) =>
    Object.entries(css)
      .map(([k, v]) => `${k}:${v}`)
      .join(";");
  const rules = [`${scope} { ${decl(info.baseCss)} }`];
  const def = info.paragraph.find((p) => p.id === info.defaultParaStyle);
  rules.push(`${scope} p.w-p { margin:0; ${def ? decl(def.css) : ""} }`);
  for (const p of info.paragraph) {
    const id = p.id.replace(/["\\]/g, "");
    rules.push(`${scope} p.w-p[data-style="${id}"] { ${decl(p.css)} }`);
  }
  return rules.join("\n");
}

/** Built-in styles we always offer, in Word's usual order. */
export const QUICK_STYLES = ["Normal", "Title", "Subtitle", "Heading1", "Heading2", "Heading3", "Quote", "ListParagraph"];
