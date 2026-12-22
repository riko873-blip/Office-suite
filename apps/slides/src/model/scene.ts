// Turns slide XML (plus its layout, master and theme) into a flat render model.
// Every SceneShape keeps a pointer to its source element so the editor can
// write changes straight back into the XML.

import { NS, child, children, path, attr, attrNum, attrBool, rAttr, parseXml, type XElement } from "./xml";
import { resolveColor, resolveColorIn, findColorEl, rgbaToCss, type ColorContext } from "./color";
import { PptxDocument, readClrMapOverride, EMU_PER_PT, type Theme } from "./presentation";

export type Fill =
  | { type: "none" }
  | { type: "solid"; color: string }
  | { type: "gradient"; angle: number; path?: "circle" | "rect" | "shape"; stops: { pos: number; color: string }[] }
  | { type: "image"; part: string; tile: boolean; crop?: Crop; alpha?: number };

export interface Crop {
  l: number;
  t: number;
  r: number;
  b: number;
}

export interface Line {
  color: string;
  width: number; // EMU
  dash: string;
  headEnd?: string;
  tailEnd?: string;
}

export interface Geometry {
  preset: string;
  adj: Record<string, number>;
  custom?: XElement;
}

export interface Run {
  kind: "r" | "br" | "fld";
  el: XElement;
  text: string;
  size: number; // pt
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike: boolean;
  color: string;
  font: string;
  baseline: number; // percent, + superscript
  caps: "none" | "all" | "small";
  highlight?: string;
  spacing?: number; // pt
  link?: string;
}

export type Bullet =
  | { kind: "char"; char: string; font?: string; color?: string; sizePct: number }
  | { kind: "num"; text: string; font?: string; color?: string; sizePct: number };

export interface Paragraph {
  el: XElement;
  level: number;
  align: "l" | "ctr" | "r" | "just" | "dist";
  marL: number; // EMU
  indent: number; // EMU
  lineSpacing: { pct?: number; pts?: number };
  spaceBefore: { pct?: number; pts?: number };
  spaceAfter: { pct?: number; pts?: number };
  bullet: Bullet | null;
  runs: Run[];
  /** Size of the end-of-paragraph mark, used for empty paragraphs. */
  endSize: number;
  endFont: string;
}

export interface TextBody {
  el: XElement;
  insets: { l: number; t: number; r: number; b: number };
  anchor: "t" | "ctr" | "b";
  anchorCtr: boolean;
  wrap: boolean;
  vert: string;
  autofit: "none" | "norm" | "shape";
  fontScale: number; // 0..1
  lnSpcReduction: number; // 0..1
  columns: number;
  paragraphs: Paragraph[];
  /** Placeholder prompt text when the placeholder is empty (editing only). */
  prompt?: string;
}

export interface TableCell {
  text: TextBody;
  fill: Fill | null;
  borders: { l?: Line; r?: Line; t?: Line; b?: Line };
  gridSpan: number;
  rowSpan: number;
  hMerge: boolean;
  vMerge: boolean;
}

export interface TableModel {
  cols: number[];
  rows: { h: number; cells: TableCell[] }[];
}

export type ShapeKind = "shape" | "picture" | "group" | "table" | "chart" | "unsupported";

export interface SceneShape {
  key: string;
  owner: "slide" | "layout" | "master";
  el: XElement;
  part: string;
  kind: ShapeKind;
  name: string;
  x: number;
  y: number;
  w: number;
  h: number;
  rot: number;
  flipH: boolean;
  flipV: boolean;
  geometry: Geometry;
  fill: Fill;
  line: Line | null;
  shadow?: string;
  text?: TextBody;
  image?: { part: string; crop?: Crop; alpha?: number; unsupported?: boolean };
  children?: SceneShape[];
  /** For groups: child coordinate space. */
  childOffset?: { x: number; y: number; w: number; h: number };
  table?: TableModel;
  placeholder?: { type: string; idx?: string };
  hidden?: boolean;
  label?: string;
}

export interface Scene {
  width: number;
  height: number;
  background: Fill;
  shapes: SceneShape[];
  slideNumber: number;
}

export interface SceneOptions {
  /** Show prompt text in empty placeholders (edit view), not in slideshow. */
  showPrompts?: boolean;
}

interface Ctx {
  doc: PptxDocument;
  slidePart: string;
  layoutPart: string | null;
  masterPart: string | null;
  theme: Theme;
  colors: ColorContext;
  slideNumber: number;
  layoutRoot: XElement | null;
  masterRoot: XElement | null;
  opts: SceneOptions;
}

// ---------------------------------------------------------------------------

export function buildScene(doc: PptxDocument, slidePart: string, opts: SceneOptions = {}): Scene {
  const slideRoot = doc.slideXml(slidePart);
  const layoutPart = doc.layoutOf(slidePart);
  const masterPart = layoutPart ? doc.masterOf(layoutPart) : null;
  const layoutRoot = layoutPart ? doc.slideXml(layoutPart) : null;
  const masterRoot = masterPart ? doc.slideXml(masterPart) : null;
  const mi = masterPart ? doc.masterInfo(masterPart) : null;
  const theme = mi?.theme ?? doc.theme("");
  const clrMap = readClrMapOverride(slideRoot) ?? readClrMapOverride(layoutRoot) ?? mi?.clrMap ?? { bg1: "lt1", tx1: "dk1", bg2: "lt2", tx2: "dk2" };
  const slideNumber = doc.slides.findIndex((s) => s.part === slidePart) + 1;
  const ctx: Ctx = { doc, slidePart, layoutPart, masterPart, theme, colors: { scheme: theme.scheme, clrMap }, slideNumber, layoutRoot, masterRoot, opts };

  const { cx, cy } = doc.slideSize;
  const shapes: SceneShape[] = [];
  const showMaster = attr(slideRoot, "showMasterSp") !== "0" && attr(layoutRoot, "showMasterSp") !== "0";
  if (masterRoot && masterPart && showMaster) shapes.push(...buildTree(ctx, masterRoot, masterPart, "master", true));
  if (layoutRoot && layoutPart && attr(slideRoot, "showMasterSp") !== "0") shapes.push(...buildTree(ctx, layoutRoot, layoutPart, "layout", true));
  shapes.push(...buildTree(ctx, slideRoot, slidePart, "slide", false));

  return { width: cx, height: cy, background: resolveBackground(ctx, [slideRoot, layoutRoot, masterRoot]), shapes, slideNumber };
}

function buildTree(ctx: Ctx, root: XElement, part: string, owner: SceneShape["owner"], skipPlaceholders: boolean): SceneShape[] {
  const tree = path(root, "p:cSld", "p:spTree");
  const out: SceneShape[] = [];
  let i = 0;
  for (const el of shapeElements(tree)) {
    if (skipPlaceholders && placeholderOf(el)) continue;
    const s = buildShape(ctx, el, part, owner, `${owner}:${i++}`);
    if (s) out.push(s);
  }
  return out;
}

/** Shape-like children of an spTree/grpSp, unwrapping mc:AlternateContent. */
export function shapeElements(tree: XElement | null): XElement[] {
  const out: XElement[] = [];
  for (const c of children(tree)) {
    if (c.namespaceURI === NS.mc && c.localName === "AlternateContent") {
      const choice = child(c, NS.mc, "Choice");
      const fallback = child(c, NS.mc, "Fallback");
      // We understand p14/a14 choices poorly; fallback content is always plain p:/a: markup.
      const pick = fallback ?? choice;
      out.push(...children(pick).filter((e) => e.namespaceURI === NS.p));
    } else if (c.namespaceURI === NS.p && ["sp", "pic", "grpSp", "graphicFrame", "cxnSp", "contentPart"].includes(c.localName!)) {
      out.push(c);
    }
  }
  return out;
}

function nvPr(el: XElement): XElement | null {
  const nv = children(el, NS.p).find((c) => c.localName!.startsWith("nv"));
  return child(nv, NS.p, "nvPr");
}

function cNvPr(el: XElement): XElement | null {
  const nv = children(el, NS.p).find((c) => c.localName!.startsWith("nv"));
  return child(nv, NS.p, "cNvPr");
}

export function placeholderOf(el: XElement): { type: string; idx?: string } | null {
  const ph = child(nvPr(el), NS.p, "ph");
  if (!ph) return null;
  return { type: attr(ph, "type") ?? "obj", idx: attr(ph, "idx") ?? undefined };
}

function normType(t: string): string {
  if (t === "ctrTitle") return "title";
  if (t === "subTitle" || t === "obj" || t === "body") return "body";
  return t;
}

function findPlaceholder(root: XElement | null, ph: { type: string; idx?: string }, byIdx: boolean): XElement | null {
  if (!root) return null;
  const tree = path(root, "p:cSld", "p:spTree");
  const candidates = shapeElements(tree).filter((e) => placeholderOf(e));
  if (byIdx && ph.idx != null) {
    const m = candidates.find((e) => placeholderOf(e)!.idx === ph.idx);
    if (m) return m;
  }
  const t = normType(ph.type);
  return candidates.find((e) => normType(placeholderOf(e)!.type) === t) ?? null;
}

/** The chain of elements a shape inherits from: [self, layout placeholder, master placeholder]. */
function inheritanceChain(ctx: Ctx, el: XElement, owner: SceneShape["owner"]): XElement[] {
  const chain = [el];
  const ph = placeholderOf(el);
  if (!ph) return chain;
  if (owner === "slide") {
    const lay = findPlaceholder(ctx.layoutRoot, ph, true);
    if (lay) chain.push(lay);
    const mas = findPlaceholder(ctx.masterRoot, lay ? placeholderOf(lay)! : ph, false);
    if (mas) chain.push(mas);
  } else if (owner === "layout") {
    const mas = findPlaceholder(ctx.masterRoot, ph, false);
    if (mas) chain.push(mas);
  }
  return chain;
}

function spPr(el: XElement): XElement | null {
  return child(el, NS.p, "spPr") ?? child(el, NS.p, "grpSpPr");
}

function readXfrm(x: XElement | null) {
  const off = child(x, NS.a, "off");
  const ext = child(x, NS.a, "ext");
  if (!off || !ext) return null;
  return {
    x: attrNum(off, "x") ?? 0,
    y: attrNum(off, "y") ?? 0,
    w: attrNum(ext, "cx") ?? 0,
    h: attrNum(ext, "cy") ?? 0,
    rot: (attrNum(x, "rot") ?? 0) / 60000,
    flipH: !!attrBool(x, "flipH"),
    flipV: !!attrBool(x, "flipV"),
  };
}

function buildShape(ctx: Ctx, el: XElement, part: string, owner: SceneShape["owner"], key: string): SceneShape | null {
  const local = el.localName!;
  const chain = inheritanceChain(ctx, el, owner);
  const nv = cNvPr(el);
  const hidden = attrBool(nv, "hidden") === true;

  let xf = null as ReturnType<typeof readXfrm>;
  if (local === "graphicFrame") xf = readXfrm(child(el, NS.p, "xfrm"));
  else for (const c of chain) if ((xf = readXfrm(child(spPr(c), NS.a, "xfrm")))) break;
  xf ??= { x: 0, y: 0, w: 0, h: 0, rot: 0, flipH: false, flipV: false };

  const base: SceneShape = {
    key,
    owner,
    el,
    part,
    kind: "shape",
    name: attr(nv, "name") ?? "",
    ...xf,
    geometry: readGeometry(chain),
    fill: { type: "none" },
    line: null,
    placeholder: placeholderOf(el) ?? undefined,
    hidden,
  };

  if (local === "grpSp") {
    const gx = child(spPr(el), NS.a, "xfrm");
    const chOff = child(gx, NS.a, "chOff");
    const chExt = child(gx, NS.a, "chExt");
    base.kind = "group";
    base.childOffset = { x: attrNum(chOff, "x") ?? 0, y: attrNum(chOff, "y") ?? 0, w: attrNum(chExt, "cx") ?? xf.w, h: attrNum(chExt, "cy") ?? xf.h };
    base.children = shapeElements(el)
      .map((c, i) => buildShape(ctx, c, part, owner, `${key}.${i}`))
      .filter((s): s is SceneShape => !!s);
    return base;
  }

  if (local === "graphicFrame") {
    const data = path(el, "a:graphic", "a:graphicData");
    const tbl = child(data, NS.a, "tbl");
    if (tbl) {
      base.kind = "table";
      base.table = readTable(ctx, tbl);
    } else if (attr(data, "uri") === NS.c) {
      base.kind = "chart";
      base.label = "Chart";
    } else {
      base.kind = "unsupported";
      base.label = /diagram/.test(attr(data, "uri") ?? "") ? "SmartArt" : "Object";
    }
    return base;
  }

  if (local === "contentPart") return null;

  base.fill = readFill(ctx, chain, el);
  base.line = readLine(ctx, chain, el);
  base.shadow = readShadow(ctx, chain);

  if (local === "pic") {
    base.kind = "picture";
    const blipFill = child(el, NS.p, "blipFill");
    const blip = child(blipFill, NS.a, "blip");
    const embed = rAttr(blip, "embed") ?? rAttr(blip, "link");
    const rel = embed ? ctx.doc.pkg.rel(part, embed) : undefined;
    if (rel && !rel.external) {
      const alphaMod = child(blip, NS.a, "alphaModFix");
      base.image = {
        part: rel.target,
        crop: readCrop(child(blipFill, NS.a, "srcRect")),
        alpha: alphaMod ? (attrNum(alphaMod, "amt") ?? 100000) / 100000 : undefined,
        unsupported: /\.(emf|wmf|tiff?)$/i.test(rel.target),
      };
    }
    // Pictures may be placeholders with text prompts; ignore text.
    return base;
  }

  const txBody = child(el, NS.p, "txBody");
  if (txBody || base.placeholder) base.text = readTextBody(ctx, el, chain, owner);
  return base;
}

// ---------------------------------------------------------------------------
// Geometry, fill, line

function readGeometry(chain: XElement[]): Geometry {
  for (const c of chain) {
    const pr = spPr(c);
    const prst = child(pr, NS.a, "prstGeom");
    if (prst) {
      const adj: Record<string, number> = {};
      for (const gd of children(path(prst, "a:avLst"), NS.a, "gd")) {
        const m = /val\s+(-?\d+)/.exec(attr(gd, "fmla") ?? "");
        if (m) adj[attr(gd, "name") ?? ""] = Number(m[1]);
      }
      return { preset: attr(prst, "prst") ?? "rect", adj };
    }
    const cust = child(pr, NS.a, "custGeom");
    if (cust) return { preset: "custom", adj: {}, custom: cust };
  }
  return { preset: "rect", adj: {} };
}

function styleRef(el: XElement, name: "fillRef" | "lnRef" | "effectRef" | "fontRef"): XElement | null {
  return path(el, "p:style", "a:" + name);
}

const FILL_TAGS = ["noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"];

function fillElementIn(pr: XElement | null): XElement | null {
  for (const c of children(pr, NS.a)) if (FILL_TAGS.includes(c.localName!)) return c;
  return null;
}

export function parseFill(ctx: { colors: ColorContext; doc: PptxDocument }, f: XElement | null, part: string): Fill | null {
  if (!f) return null;
  switch (f.localName) {
    case "noFill":
      return { type: "none" };
    case "solidFill": {
      const c = resolveColorIn(f, ctx.colors);
      return c ? { type: "solid", color: rgbaToCss(c) } : { type: "none" };
    }
    case "gradFill": {
      const stops = children(path(f, "a:gsLst"), NS.a, "gs")
        .map((gs) => ({ pos: (attrNum(gs, "pos") ?? 0) / 1000, color: rgbaToCss(resolveColorIn(gs, ctx.colors) ?? { r: 0, g: 0, b: 0, a: 1 }) }))
        .sort((a, b) => a.pos - b.pos);
      const lin = child(f, NS.a, "lin");
      const p = child(f, NS.a, "path");
      return { type: "gradient", angle: (attrNum(lin, "ang") ?? 0) / 60000, path: p ? ((attr(p, "path") as any) ?? "circle") : undefined, stops };
    }
    case "blipFill": {
      const blip = child(f, NS.a, "blip");
      const rel = ctx.doc.pkg.rel(part, rAttr(blip, "embed") ?? "");
      if (!rel || rel.external) return { type: "none" };
      const alphaMod = child(blip, NS.a, "alphaModFix");
      return { type: "image", part: rel.target, tile: !!child(f, NS.a, "tile"), crop: readCrop(child(f, NS.a, "srcRect")), alpha: alphaMod ? (attrNum(alphaMod, "amt") ?? 100000) / 100000 : undefined };
    }
    case "pattFill": {
      // Approximate a pattern by its foreground colour at partial strength.
      const fg = resolveColorIn(child(f, NS.a, "fgClr"), ctx.colors);
      const bg = resolveColorIn(child(f, NS.a, "bgClr"), ctx.colors);
      if (!fg) return { type: "none" };
      if (!bg) return { type: "solid", color: rgbaToCss(fg) };
      return { type: "solid", color: rgbaToCss({ r: (fg.r + bg.r) / 2, g: (fg.g + bg.g) / 2, b: (fg.b + bg.b) / 2, a: 1 }) };
    }
    default:
      return null; // grpFill handled by caller (treated as none for now)
  }
}

function readCrop(src: XElement | null): Crop | undefined {
  if (!src) return undefined;
  const v = (n: string) => (attrNum(src, n) ?? 0) / 100000;
  const c = { l: v("l"), t: v("t"), r: v("r"), b: v("b") };
  return c.l || c.t || c.r || c.b ? c : undefined;
}

function readFill(ctx: Ctx, chain: XElement[], el: XElement): Fill {
  for (const c of chain) {
    const f = parseFill(ctx, fillElementIn(spPr(c)), partOfShape(ctx, c));
    if (f) return f;
  }
  const ref = styleRef(el, "fillRef");
  if (ref) {
    const idx = attrNum(ref, "idx") ?? 0;
    const phClr = resolveColor(findColorEl(ref), ctx.colors);
    const list = idx >= 1000 ? ctx.theme.bgFillStyles : ctx.theme.fillStyles;
    const styleEl = list[(idx >= 1000 ? idx - 1000 : idx) - 1];
    if (styleEl && idx !== 0) {
      const f = parseFill({ doc: ctx.doc, colors: { ...ctx.colors, phClr: phClr ? hex(phClr) : undefined } }, styleEl, ctx.theme.part);
      if (f) return f;
    }
  }
  return { type: "none" };
}

function hex(c: { r: number; g: number; b: number }) {
  return [c.r, c.g, c.b].map((v) => Math.round(v).toString(16).padStart(2, "0")).join("");
}

/** Which part an element lives in (for resolving relationship ids). */
function partOfShape(ctx: Ctx, el: XElement): string {
  const root = el.ownerDocument?.documentElement;
  if (root === ctx.layoutRoot && ctx.layoutPart) return ctx.layoutPart;
  if (root === ctx.masterRoot && ctx.masterPart) return ctx.masterPart;
  return ctx.slidePart;
}

export function parseLine(ctx: { colors: ColorContext; doc: PptxDocument }, ln: XElement | null, part: string): Line | null | undefined {
  if (!ln) return undefined;
  const f = fillElementIn(ln);
  if (f?.localName === "noFill") return null;
  const fill = f ? parseFill(ctx, f, part) : null;
  const color = fill?.type === "solid" ? fill.color : fill?.type === "gradient" ? fill.stops[0]?.color : undefined;
  return {
    color: color ?? "",
    width: attrNum(ln, "w") ?? 0,
    dash: attr(child(ln, NS.a, "prstDash"), "val") ?? "solid",
    headEnd: attr(child(ln, NS.a, "headEnd"), "type") ?? undefined,
    tailEnd: attr(child(ln, NS.a, "tailEnd"), "type") ?? undefined,
  };
}

function readLine(ctx: Ctx, chain: XElement[], el: XElement): Line | null {
  // Merge explicit properties over the theme style line.
  let result: Partial<Line> = {};
  let explicitNone = false;
  for (const c of chain) {
    const l = parseLine(ctx, child(spPr(c), NS.a, "ln"), partOfShape(ctx, c));
    if (l === null) {
      explicitNone = true;
      break;
    }
    if (l) {
      result = { ...pickDefined(l), ...pickDefined(result) };
      if (result.color) break;
    }
  }
  if (explicitNone) return null;
  const ref = styleRef(el, "lnRef");
  if (ref && (attrNum(ref, "idx") ?? 0) > 0) {
    const phClr = resolveColor(findColorEl(ref), ctx.colors);
    const styleEl = ctx.theme.lineStyles[(attrNum(ref, "idx") ?? 1) - 1];
    const l = parseLine({ doc: ctx.doc, colors: { ...ctx.colors, phClr: phClr ? hex(phClr) : undefined } }, styleEl ?? null, ctx.theme.part);
    if (l) result = { ...pickDefined(l), ...pickDefined(result) };
  }
  if (!result.color) return null;
  return { color: result.color, width: result.width || 9525, dash: result.dash ?? "solid", headEnd: result.headEnd, tailEnd: result.tailEnd };
}

function pickDefined<T extends object>(o: T): Partial<T> {
  const out: Partial<T> = {};
  for (const [k, v] of Object.entries(o)) if (v !== undefined && v !== "" && !(k === "width" && v === 0) && !(k === "dash" && v === "solid")) (out as any)[k] = v;
  return out;
}

function readShadow(ctx: Ctx, chain: XElement[]): string | undefined {
  for (const c of chain) {
    const eff = child(spPr(c), NS.a, "effectLst");
    if (!eff) continue;
    const sh = child(eff, NS.a, "outerShdw");
    if (!sh) return undefined;
    const col = resolveColorIn(sh, ctx.colors);
    if (!col) return undefined;
    const dist = (attrNum(sh, "dist") ?? 0) / EMU_PER_PT;
    const dir = ((attrNum(sh, "dir") ?? 0) / 60000) * (Math.PI / 180);
    const blur = (attrNum(sh, "blurRad") ?? 0) / EMU_PER_PT;
    return `${(Math.cos(dir) * dist).toFixed(2)}pt ${(Math.sin(dir) * dist).toFixed(2)}pt ${blur.toFixed(2)}pt ${rgbaToCss(col)}`;
  }
  return undefined;
}

function resolveBackground(ctx: Ctx, roots: (XElement | null)[]): Fill {
  for (const root of roots) {
    const bg = path(root, "p:cSld", "p:bg");
    if (!bg) continue;
    const part = partOfShape(ctx, bg);
    const bgPr = child(bg, NS.p, "bgPr");
    if (bgPr) {
      const f = parseFill(ctx, fillElementIn(bgPr), part);
      if (f) return f;
    }
    const ref = child(bg, NS.p, "bgRef");
    if (ref) {
      const idx = attrNum(ref, "idx") ?? 0;
      const phClr = resolveColor(findColorEl(ref), ctx.colors);
      const list = idx >= 1000 ? ctx.theme.bgFillStyles : ctx.theme.fillStyles;
      const st = list[(idx >= 1000 ? idx - 1000 : idx) - 1];
      const f = st ? parseFill({ doc: ctx.doc, colors: { ...ctx.colors, phClr: phClr ? hex(phClr) : undefined } }, st, ctx.theme.part) : null;
      if (f) return f;
      if (phClr) return { type: "solid", color: rgbaToCss(phClr) };
    }
  }
  return { type: "solid", color: "#ffffff" };
}

// ---------------------------------------------------------------------------
// Text

const LEVEL_TAGS = ["lvl1pPr", "lvl2pPr", "lvl3pPr", "lvl4pPr", "lvl5pPr", "lvl6pPr", "lvl7pPr", "lvl8pPr", "lvl9pPr"];

/** All pPr-like elements that apply to a paragraph at `level`, most specific first. */
function levelStyleChain(ctx: Ctx, chain: XElement[], ph: { type: string } | null, level: number): { styles: XElement[]; own: number } {
  const tag = LEVEL_TAGS[level] ?? "lvl1pPr";
  const out: XElement[] = [];
  for (const c of chain) {
    const l = child(path(c, "p:txBody", "a:lstStyle"), NS.a, tag);
    if (l) out.push(l);
  }
  const own = out.length;
  const txStyles = path(ctx.masterRoot, "p:txStyles");
  const presDefault = path(ctx.doc.presXml.documentElement, "p:defaultTextStyle");
  let section: XElement | null;
  if (ph) {
    const t = normType(ph.type);
    section = t === "title" ? child(txStyles, NS.p, "titleStyle") : ["dt", "ftr", "sldNum", "hdr"].includes(t) ? child(txStyles, NS.p, "otherStyle") : child(txStyles, NS.p, "bodyStyle");
    const l = child(section, NS.a, tag);
    if (l) out.push(l);
  } else {
    const d = child(presDefault, NS.a, tag);
    if (d) out.push(d);
    const o = child(child(txStyles, NS.p, "otherStyle"), NS.a, tag);
    if (o) out.push(o);
  }
  const d = child(presDefault, NS.a, tag);
  if (d && !out.includes(d)) out.push(d);
  return { styles: out, own };
}

function firstAttr(els: (XElement | null)[], name: string): string | null {
  for (const e of els) {
    const v = attr(e, name);
    if (v != null) return v;
  }
  return null;
}

function firstChild(els: (XElement | null)[], names: string[]): XElement | null {
  for (const e of els) {
    for (const c of children(e, NS.a)) if (names.includes(c.localName!)) return c;
  }
  return null;
}

function spacing(el: XElement | null): { pct?: number; pts?: number } {
  if (!el) return {};
  const pct = child(el, NS.a, "spcPct");
  if (pct) return { pct: (attrNum(pct, "val") ?? 100000) / 100000 };
  const pts = child(el, NS.a, "spcPts");
  if (pts) return { pts: (attrNum(pts, "val") ?? 0) / 100 };
  return {};
}

function resolveFont(ctx: Ctx, typeface: string | null | undefined, fallback: string): string {
  if (!typeface) return fallback;
  if (typeface.startsWith("+mj")) return ctx.theme.majorFont;
  if (typeface.startsWith("+mn")) return ctx.theme.minorFont;
  return typeface;
}

function readTextBody(ctx: Ctx, el: XElement, chain: XElement[], owner: SceneShape["owner"]): TextBody {
  const txBody = child(el, NS.p, "txBody")!;
  const ph = placeholderOf(el);
  const bodyPrs = chain.map((c) => path(c, "p:txBody", "a:bodyPr"));
  const num = (n: string, d: number) => {
    const v = firstAttr(bodyPrs, n);
    return v == null ? d : Number(v);
  };
  const bp = bodyPrs[0];
  const autofitEl = firstChild(bodyPrs, ["normAutofit", "spAutoFit", "noAutofit"]);
  const autofit = autofitEl?.localName === "normAutofit" ? "norm" : autofitEl?.localName === "spAutoFit" ? "shape" : "none";
  const normAutofit = autofitEl?.localName === "normAutofit" && bodyPrs.indexOf(autofitEl.parentNode as XElement) === 0 ? autofitEl : null;

  const fontRef = styleRef(el, "fontRef");
  const fontRefColor = fontRef ? resolveColor(findColorEl(fontRef), ctx.colors) : null;
  const fontRefFont = fontRef ? (attr(fontRef, "idx") === "major" ? ctx.theme.majorFont : ctx.theme.minorFont) : null;
  const isTitle = ph && normType(ph.type) === "title";
  const defaultFont = isTitle ? ctx.theme.majorFont : ctx.theme.minorFont;

  const paragraphs: Paragraph[] = [];
  const autoNumCounters: number[] = [];
  const pEls = children(txBody, NS.a, "p");
  for (const p of pEls) {
    const pPr = child(p, NS.a, "pPr");
    const level = attrNum(pPr, "lvl") ?? 0;
    const lsc = levelStyleChain(ctx, chain, ph, level);
    const styles = [pPr, ...lsc.styles];
    const defRPrs = styles.map((s) => (s === pPr ? null : child(s, NS.a, "defRPr")));

    const runProps = (rPr: XElement | null): Omit<Run, "kind" | "el" | "text"> => {
      const els = [rPr, ...defRPrs];
      const size = Number(firstAttr(els, "sz") ?? 1800) / 100;
      // Colour precedence: run props, the shape's own list styles, the shape
      // style's fontRef colour, then inherited placeholder/master styles.
      const fillOf = (e: XElement | null) => child(e, NS.a, "solidFill");
      const ownEls = [rPr, ...defRPrs.slice(1, 1 + lsc.own)];
      const inheritedEls = defRPrs.slice(1 + lsc.own);
      let color: string | undefined;
      const ownFill = ownEls.map(fillOf).find((x) => x);
      if (ownFill) color = rgbaToCss(resolveColorIn(ownFill, ctx.colors) ?? { r: 0, g: 0, b: 0, a: 1 });
      else if (fontRefColor) color = rgbaToCss(fontRefColor);
      else {
        const inh = inheritedEls.map(fillOf).find((x) => x);
        color = rgbaToCss((inh ? resolveColorIn(inh, ctx.colors) : null) ?? resolveColor(schemeEl("tx1"), ctx.colors)!);
      }
      const latin = firstChildAttr(els, "latin", "typeface");
      const u = firstAttr(els, "u");
      const strike = firstAttr(els, "strike");
      const cap = firstAttr(els, "cap");
      const hl = rPr ? resolveColorIn(child(rPr, NS.a, "highlight"), ctx.colors) : null;
      const linkEl = rPr ? child(rPr, NS.a, "hlinkClick") : null;
      return {
        size: size * (normAutofit ? (attrNum(normAutofit, "fontScale") ?? 100000) / 100000 : 1),
        bold: firstAttr(els, "b") === "1",
        italic: firstAttr(els, "i") === "1",
        underline: u != null && u !== "none",
        strike: strike != null && strike !== "noStrike",
        color: color!,
        font: resolveFont(ctx, latin, fontRefFont ?? defaultFont),
        baseline: Number(firstAttr(els, "baseline") ?? 0) / 1000,
        caps: cap === "all" ? "all" : cap === "small" ? "small" : "none",
        highlight: hl ? rgbaToCss(hl) : undefined,
        spacing: firstAttr(els, "spc") != null ? Number(firstAttr(els, "spc")) / 100 : undefined,
        link: linkEl ? rAttr(linkEl, "id") ?? undefined : undefined,
      };
    };

    const runs: Run[] = [];
    for (const r of children(p, NS.a)) {
      if (r.localName === "r" || r.localName === "fld") {
        let text = child(r, NS.a, "t")?.textContent ?? "";
        if (r.localName === "fld") {
          const t = attr(r, "type") ?? "";
          if (t === "slidenum") text = String(ctx.slideNumber);
          else if (t.startsWith("datetime")) text = new Date().toLocaleDateString();
        }
        runs.push({ kind: r.localName, el: r, text, ...runProps(child(r, NS.a, "rPr")) });
      } else if (r.localName === "br") {
        runs.push({ kind: "br", el: r, text: "\n", ...runProps(child(r, NS.a, "rPr")) });
      }
    }
    const endProps = runProps(child(p, NS.a, "endParaRPr"));

    // Bullets
    let bullet: Bullet | null = null;
    const hasText = runs.some((r) => r.text.trim());
    const bu = firstChild(styles, ["buNone", "buChar", "buAutoNum", "buBlip"]);
    const firstRun = runs.find((r) => r.kind !== "br") ?? { ...endProps };
    if (bu && bu.localName !== "buNone" && hasText) {
      const buFont = firstChild(styles, ["buFont", "buFontTx"]);
      const buClr = firstChild(styles, ["buClr", "buClrTx"]);
      const buSz = firstChild(styles, ["buSzPct", "buSzPts", "buSzTx"]);
      const color = buClr?.localName === "buClr" ? rgbaToCss(resolveColorIn(buClr, ctx.colors) ?? { r: 0, g: 0, b: 0, a: 1 }) : undefined;
      const font = buFont?.localName === "buFont" ? resolveFont(ctx, attr(buFont, "typeface"), firstRun.font) : undefined;
      const sizePct = buSz?.localName === "buSzPct" ? (attrNum(buSz, "val") ?? 100000) / 100000 : buSz?.localName === "buSzPts" ? (attrNum(buSz, "val") ?? 0) / 100 / (firstRun.size || 18) : 1;
      if (bu.localName === "buChar") bullet = { kind: "char", char: attr(bu, "char") ?? "•", font, color, sizePct };
      else if (bu.localName === "buAutoNum") {
        autoNumCounters.length = level + 1;
        const start = attrNum(bu, "startAt") ?? 1;
        autoNumCounters[level] = (autoNumCounters[level] ?? start - 1) + 1;
        bullet = { kind: "num", text: formatAutoNum(attr(bu, "type") ?? "arabicPeriod", autoNumCounters[level]), font, color, sizePct };
      } else bullet = { kind: "char", char: "•", font, color, sizePct };
    }
    if (!bullet || bullet.kind !== "num") autoNumCounters.length = Math.min(autoNumCounters.length, level);

    let lineSpacing = spacing(firstChild(styles, ["lnSpc"]));
    if (normAutofit && lineSpacing.pct) {
      lineSpacing = { pct: lineSpacing.pct - (attrNum(normAutofit, "lnSpcReduction") ?? 0) / 100000 };
    } else if (normAutofit && !lineSpacing.pts && attrNum(normAutofit, "lnSpcReduction")) {
      lineSpacing = { pct: 1 - (attrNum(normAutofit, "lnSpcReduction") ?? 0) / 100000 };
    }

    paragraphs.push({
      el: p,
      level,
      align: (firstAttr(styles, "algn") as Paragraph["align"]) ?? "l",
      marL: Number(firstAttr(styles, "marL") ?? 0),
      indent: Number(firstAttr(styles, "indent") ?? 0),
      lineSpacing,
      spaceBefore: spacing(firstChild(styles, ["spcBef"])),
      spaceAfter: spacing(firstChild(styles, ["spcAft"])),
      bullet,
      runs,
      endSize: endProps.size,
      endFont: endProps.font,
    });
  }

  const isEmpty = paragraphs.every((p) => p.runs.every((r) => !r.text));
  let prompt: string | undefined;
  if (isEmpty && ph && owner === "slide" && ctx.opts.showPrompts) {
    prompt = promptFor(ctx, chain, ph.type);
  }

  return {
    el: txBody,
    insets: { l: num("lIns", 91440), t: num("tIns", 45720), r: num("rIns", 91440), b: num("bIns", 45720) },
    anchor: (firstAttr(bodyPrs, "anchor") as TextBody["anchor"]) ?? "t",
    anchorCtr: firstAttr(bodyPrs, "anchorCtr") === "1",
    wrap: firstAttr(bodyPrs, "wrap") !== "none",
    vert: firstAttr(bodyPrs, "vert") ?? "horz",
    autofit,
    fontScale: normAutofit ? (attrNum(normAutofit, "fontScale") ?? 100000) / 100000 : 1,
    lnSpcReduction: normAutofit ? (attrNum(normAutofit, "lnSpcReduction") ?? 0) / 100000 : 0,
    columns: attrNum(bp, "numCol") ?? 1,
    paragraphs,
    prompt,
  };
}

function firstChildAttr(els: (XElement | null)[], local: string, name: string): string | null {
  for (const e of els) {
    const c = child(e, NS.a, local);
    const v = attr(c, name);
    if (v) return v;
  }
  return null;
}

const schemeElCache: Record<string, XElement> = {};
/** A detached a:schemeClr element so theme lookups reuse the normal colour path. */
function schemeEl(val: string): XElement {
  return (schemeElCache[val] ??= parseXml(`<a:schemeClr xmlns:a="${NS.a}" val="${val}"/>`).documentElement);
}

function promptFor(_ctx: Ctx, chain: XElement[], type: string): string {
  // Layouts can carry their own prompt text (p:ph customPrompt="1"); otherwise PowerPoint's defaults.
  const lay = chain[1];
  const ph = lay ? child(nvPr(lay), NS.p, "ph") : null;
  if (lay && attr(ph, "customPrompt") === "1") {
    const text = children(path(lay, "p:txBody"), NS.a, "p")
      .map((p) => children(p, NS.a, "r").map((r) => child(r, NS.a, "t")?.textContent ?? "").join(""))
      .find((t) => t.trim());
    if (text) return text;
  }
  if (type === "subTitle") return "Click to add subtitle";
  const t = normType(type);
  return t === "title" ? "Click to add title" : t === "body" ? "Click to add text" : "";
}

const ROMAN = [
  [1000, "m"], [900, "cm"], [500, "d"], [400, "cd"], [100, "c"], [90, "xc"], [50, "l"], [40, "xl"], [10, "x"], [9, "ix"], [5, "v"], [4, "iv"], [1, "i"],
] as const;

function formatAutoNum(type: string, n: number): string {
  let core: string;
  if (type.startsWith("roman")) {
    let s = "";
    let v = n;
    for (const [k, r] of ROMAN) while (v >= k) {
      s += r;
      v -= k;
    }
    core = type.startsWith("romanUc") ? s.toUpperCase() : s;
  } else if (type.startsWith("alpha")) {
    let s = "";
    let v = n;
    while (v > 0) {
      s = String.fromCharCode(97 + ((v - 1) % 26)) + s;
      v = Math.floor((v - 1) / 26);
    }
    core = type.startsWith("alphaUc") ? s.toUpperCase() : s;
  } else core = String(n);
  if (type.endsWith("ParenBoth")) return `(${core})`;
  if (type.endsWith("ParenR")) return `${core})`;
  if (type.endsWith("Period")) return `${core}.`;
  if (type.endsWith("Plain")) return core;
  return `${core}.`;
}

// ---------------------------------------------------------------------------
// Tables

function readTable(ctx: Ctx, tbl: XElement): TableModel {
  const cols = children(path(tbl, "a:tblGrid"), NS.a, "gridCol").map((g) => attrNum(g, "w") ?? 0);
  const tblPr = child(tbl, NS.a, "tblPr");
  const styled = !!path(tblPr, "a:tableStyleId") || children(tblPr).length === 0;
  const firstRow = attrBool(tblPr, "firstRow") ?? false;
  const bandRow = attrBool(tblPr, "bandRow") ?? false;
  const accent = rgbaToCss(resolveColor(schemeEl("accent1"), ctx.colors)!);
  const rows = children(tbl, NS.a, "tr").map((tr, ri) => ({
    h: attrNum(tr, "h") ?? 0,
    cells: children(tr, NS.a, "tc").map((tc) => {
      const tcPr = child(tc, NS.a, "tcPr");
      const fakeShape = tc; // a:tc has a:txBody like a shape
      const text = readCellText(ctx, fakeShape);
      let fill = parseFill(ctx, fillElementIn(tcPr), ctx.slidePart);
      // Default "Medium Style 2 - Accent 1" look when the cell isn't explicitly filled.
      if (!fill && styled) {
        if (firstRow && ri === 0) fill = { type: "solid", color: accent };
        else fill = { type: "solid", color: bandRow && ri % 2 === (firstRow ? 1 : 0) ? "rgba(207,213,234,1)" : "rgba(233,235,245,1)" };
        if (firstRow && ri === 0) for (const p of text.paragraphs) for (const r of p.runs) if (!child(child(r.el, NS.a, "rPr"), NS.a, "solidFill")) {
          r.color = "#ffffff";
          r.bold = true;
        }
      }
      const border = (n: string) => {
        const l = parseLine(ctx, child(tcPr, NS.a, n), ctx.slidePart);
        return l ?? undefined;
      };
      const borders = { l: border("lnL"), r: border("lnR"), t: border("lnT"), b: border("lnB") };
      if (styled && !borders.b) borders.b = { color: "#ffffff", width: 12700, dash: "solid" };
      if (styled && !borders.r) borders.r = { color: "#ffffff", width: 12700, dash: "solid" };
      return {
        text,
        fill,
        borders,
        gridSpan: attrNum(tc, "gridSpan") ?? 1,
        rowSpan: attrNum(tc, "rowSpan") ?? 1,
        hMerge: attrBool(tc, "hMerge") ?? false,
        vMerge: attrBool(tc, "vMerge") ?? false,
      };
    }),
  }));
  return { cols, rows };
}

function readCellText(ctx: Ctx, tc: XElement): TextBody {
  const txBody = child(tc, NS.a, "txBody");
  // Reuse the shape text reader by viewing the cell as a shape with p:txBody.
  const tcPr = child(tc, NS.a, "tcPr");
  const body: TextBody = {
    el: txBody!,
    insets: { l: attrNum(tcPr, "marL") ?? 91440, r: attrNum(tcPr, "marR") ?? 91440, t: attrNum(tcPr, "marT") ?? 45720, b: attrNum(tcPr, "marB") ?? 45720 },
    anchor: (attr(tcPr, "anchor") as TextBody["anchor"]) ?? "t",
    anchorCtr: false,
    wrap: true,
    vert: "horz",
    autofit: "none",
    fontScale: 1,
    lnSpcReduction: 0,
    columns: 1,
    paragraphs: [],
  };
  if (!txBody) return body;
  // Build a throwaway wrapper so readTextBody can find p:txBody children.
  const proxy = { localName: "tc" } as unknown as XElement;
  void proxy;
  const tb = readTextBodyFrom(ctx, txBody);
  body.paragraphs = tb.paragraphs;
  return body;
}

function readTextBodyFrom(ctx: Ctx, txBody: XElement): TextBody {
  // Tables use presentation default text styles (otherStyle-like).
  const doc = txBody.ownerDocument!;
  const wrapper = doc.createElementNS(NS.p, "p:sp");
  const pTx = doc.createElementNS(NS.p, "p:txBody");
  wrapper.appendChild(pTx);
  // Move children temporarily (keeps element identity for editing).
  const kids = children(txBody);
  for (const k of kids) pTx.appendChild(k);
  try {
    const tb = readTextBody(ctx, wrapper, [wrapper], "slide");
    return tb;
  } finally {
    for (const k of kids) txBody.appendChild(k);
  }
}
