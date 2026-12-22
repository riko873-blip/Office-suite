import { NS, OpcPackage, childElements, parseXml, serializeXml } from "@office/ooxml";
import type { Node as PMNode, Mark } from "prosemirror-model";
import { schema, type PropList } from "./schema";
import { readNumbering, type NumberingInfo } from "./numbering";
import { readStyles, type StyleInfo } from "./styles";
import { CHART_NS, chartSvg } from "./chart";
import { readComments, type CommentStore } from "./comments";
import { readNotes, type NoteStore } from "./notes";

function settingsHas(pkg: OpcPackage, mainPath: string, name: string): boolean {
  const rel = pkg.getRels(mainPath).find((r) => r.type.endsWith("/settings"));
  const text = rel ? pkg.getText(pkg.resolveTarget(mainPath, rel.target)) : undefined;
  return !!text && new RegExp(`<w:${name}\\b(?![^>]*w:val="(?:0|false)")`).test(text);
}

export interface PageSetup {
  widthTw: number;
  heightTw: number;
  marginTw: { top: number; right: number; bottom: number; left: number };
}

export interface DocxDocument {
  pkg: OpcPackage;
  mainPath: string;
  doc: PMNode;
  /** Final body-level <w:sectPr>, serialized. */
  sectPr: string | null;
  styles: StyleInfo;
  numbering: NumberingInfo;
  page: PageSetup;
  hasMacros: boolean;
  /** Page colour (hex without #); undefined = leave document.xml's <w:background> as it is. */
  pageColor?: string | null;
  header: HeaderFooterPart;
  footer: HeaderFooterPart;
  notes: NoteStore;
  comments: CommentStore;
  /** Review > Track Changes setting; undefined = leave settings.xml as it is. */
  trackRevisions?: boolean;
  /** Whether settings.xml had <w:trackRevisions/> when opened. */
  trackingOnOpen: boolean;
}

export interface ImportOptions {
  /** Turn image bytes into something an <img src> can show (blob: URL in the app). */
  imageUrl?: (path: string, bytes: Uint8Array) => string;
}

const W = NS.w;

/** Serializes elements and drops namespace declarations the root already has. */
class RawWriter {
  private decls: RegExp[] = [];
  constructor(rootStartTag: string) {
    for (const m of rootStartTag.matchAll(/\sxmlns(:[\w.-]+)?="([^"]*)"/g)) {
      const esc = m[0].replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
      this.decls.push(new RegExp(esc, "g"));
    }
  }
  raw(el: Element): string {
    let s = serializeXml(el);
    for (const re of this.decls) s = s.replace(re, "");
    return s;
  }
}

const isW = (el: Element, local: string) => el.namespaceURI === W && el.localName === local;
const wAttr = (el: Element, local: string) => el.getAttributeNS(W, local) ?? el.getAttribute(`w:${local}`);

/** Treat "0", "false", "off" as false for on/off properties. */
function onOff(el: Element): boolean {
  const v = wAttr(el, "val");
  return v === null || v === "" || !["0", "false", "off"].includes(v);
}

export function importDocx(bytes: Uint8Array, opts: ImportOptions = {}): DocxDocument {
  const pkg = OpcPackage.load(bytes);
  const mainPath = pkg.mainPartPath();
  const text = pkg.getText(mainPath);
  if (!text) throw new Error("Document part is missing");
  const xml = parseXml(text);
  const root = xml.documentElement;
  if (root.namespaceURI !== W || root.prefix !== "w") {
    throw new Error("This document uses Strict Open XML, which isn't supported yet. Save it as a normal Word Document (.docx) and try again.");
  }
  const rootTag = text.match(/<[\w:]*document\b[^>]*>/)?.[0] ?? "";
  const rw = new RawWriter(rootTag);
  const body = childElements(root).find((e) => isW(e, "body"));
  if (!body) throw new Error("Document has no body");

  const imageUrl = opts.imageUrl ?? ((p: string) => p);
  const ctx: Ctx = { pkg, mainPath, rw, imageUrl };

  let sectPr: string | null = null;
  const blocks: PMNode[] = [];
  for (const el of childElements(body)) {
    if (isW(el, "sectPr")) sectPr = rw.raw(el);
    else blocks.push(...readBlock(ctx, el));
  }
  if (blocks.length === 0) blocks.push(schema.nodes.paragraph.create());

  const doc = schema.nodes.doc.create(null, blocks);
  doc.check();

  return {
    pkg,
    mainPath,
    doc,
    sectPr,
    styles: readStyles(pkg, mainPath),
    numbering: readNumbering(pkg, mainPath),
    page: readPage(sectPr),
    hasMacros: pkg.list().some((p) => /vbaProject\.bin$/i.test(p)),
    comments: readComments(pkg, mainPath),
    header: readHeaderFooter(ctx, sectPr, "header"),
    footer: readHeaderFooter(ctx, sectPr, "footer"),
    notes: readNotes(pkg, mainPath),
    trackingOnOpen: settingsHas(pkg, mainPath, "trackRevisions"),
  };
}

export interface HeaderFooterPart {
  kind: "header" | "footer";
  /** Package path, or null for one the editor will create. */
  path: string | null;
  /** Root start tag (<w:hdr ...>) with its namespace declarations. */
  rootTag: string;
  doc: PMNode;
  changed: boolean;
}

/** The default header and footer of the document's last section. */
function readHeaderFooter(ctx: Ctx, sectPr: string | null, kind: "header" | "footer"): HeaderFooterPart {
  const m = sectPr?.match(new RegExp(`<w:${kind}Reference\\b[^>]*w:type="default"[^>]*/>`)) ?? sectPr?.match(new RegExp(`<w:${kind}Reference\\b(?![^>]*w:type=)[^>]*/>`));
  const rid = m?.[0].match(/r:id="([^"]+)"/)?.[1];
  const path = rid ? ctx.pkg.getRelTargetPath(ctx.mainPath, rid) ?? null : null;
  const text = path ? ctx.pkg.getText(path) : undefined;
  const empty = { kind, path: null, rootTag: "", doc: schema.nodes.doc.create(null, schema.nodes.paragraph.create()), changed: false };
  if (!path || !text) return empty;
  const root = parseXml(text).documentElement;
  const rootTag = text.match(new RegExp(`<w:${kind === "header" ? "hdr" : "ftr"}\\b[^>]*>`))?.[0] ?? "";
  const sub: Ctx = { ...ctx, mainPath: path, rw: new RawWriter(rootTag), openComments: new Set(), usedComments: new Set() };
  const blocks = childElements(root).flatMap((el) => readBlock(sub, el));
  if (!blocks.length) blocks.push(schema.nodes.paragraph.create());
  return { kind, path, rootTag, doc: schema.nodes.doc.create(null, blocks), changed: false };
}

interface Ctx {
  /** Comments whose range is open at this point of the document. */
  openComments?: Set<string>;
  /** Comments that have marked some content. */
  usedComments?: Set<string>;
  pkg: OpcPackage;
  mainPath: string;
  rw: RawWriter;
  imageUrl: (path: string, bytes: Uint8Array) => string;
}

function readBlock(ctx: Ctx, el: Element): PMNode[] {
  if (isW(el, "p")) return [readParagraph(ctx, el)];
  if (isW(el, "tbl")) return [readTable(ctx, el)];
  return [schema.nodes.opaque_block.create({ xml: ctx.rw.raw(el), label: labelFor(el) })];
}

function labelFor(el: Element): string {
  const text = textOf(el).trim();
  if (text) return text.length > 200 ? text.slice(0, 200) + "…" : text;
  return `[${el.localName}]`;
}

/** Visible text of an element (w:t, w:delText, tabs as spaces). */
function textOf(el: Element): string {
  let out = "";
  const walk = (n: Element) => {
    for (const c of childElements(n)) {
      if (isW(c, "t") || isW(c, "delText")) out += c.textContent ?? "";
      else if (isW(c, "tab")) out += "\t";
      else if (isW(c, "instrText") || isW(c, "delInstrText")) continue;
      else walk(c);
    }
  };
  walk(el);
  return out;
}

function propList(ctx: Ctx, pr: Element | undefined, skip: Set<string>): PropList {
  if (!pr) return [];
  return childElements(pr)
    .filter((c) => !(c.namespaceURI === W && skip.has(c.localName)))
    .map((c) => [c.localName, ctx.rw.raw(c)] as [string, string]);
}

function rawAttrs(el: Element): string {
  let s = "";
  for (let i = 0; i < el.attributes.length; i++) {
    const a = el.attributes[i];
    if (a.name.startsWith("xmlns")) continue;
    s += ` ${a.name}="${a.value.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;")}"`;
  }
  return s;
}

const MANAGED_PPR = new Set(["pStyle", "jc", "numPr"]);

function readParagraph(ctx: Ctx, p: Element): PMNode {
  const pPr = childElements(p).find((e) => isW(e, "pPr"));
  const attrs: Record<string, unknown> = { pAttrs: rawAttrs(p) };
  if (pPr) {
    for (const c of childElements(pPr)) {
      if (isW(c, "pStyle")) attrs.styleId = wAttr(c, "val");
      else if (isW(c, "jc")) attrs.align = wAttr(c, "val");
      else if (isW(c, "numPr")) {
        const numId = childElements(c).find((e) => isW(e, "numId"));
        const ilvl = childElements(c).find((e) => isW(e, "ilvl"));
        if (numId) attrs.numId = wAttr(numId, "val");
        if (ilvl) attrs.ilvl = Number(wAttr(ilvl, "val") ?? 0);
      }
    }
    attrs.pPr = propList(ctx, pPr, MANAGED_PPR);
  }
  const content: PMNode[] = [];
  for (const c of childElements(p)) {
    if (isW(c, "pPr")) continue;
    content.push(...readInline(ctx, c, commentMarks(ctx)));
  }
  return schema.nodes.paragraph.create(attrs, content);
}

function commentMarks(ctx: Ctx): readonly Mark[] {
  let marks: readonly Mark[] = [];
  for (const id of ctx.openComments ?? []) marks = schema.marks.comment.create({ id }).addToSet([...marks]);
  return marks;
}

/** Replace the comment marks in `outer` with the comments open right now. */
function withComments(ctx: Ctx, outer: readonly Mark[]): readonly Mark[] {
  let marks: readonly Mark[] = outer.filter((m) => m.type !== schema.marks.comment);
  for (const m of commentMarks(ctx)) marks = m.addToSet([...marks]);
  return marks;
}

function trackMark(el: Element, type: "insertion" | "deletion"): Mark {
  return schema.marks[type].create({ id: wAttr(el, "id"), author: wAttr(el, "author") ?? "", date: wAttr(el, "date") });
}

function readInline(ctx: Ctx, el: Element, outer: readonly Mark[]): PMNode[] {
  outer = withComments(ctx, outer);
  if (isW(el, "r")) {
    const nodes = readRun(ctx, el, outer);
    for (const n of nodes) for (const m of n.marks) if (m.type === schema.marks.comment) (ctx.usedComments ??= new Set()).add(m.attrs.id);
    return nodes;
  }
  if (isW(el, "commentRangeStart")) {
    const id = wAttr(el, "id");
    if (id !== null) (ctx.openComments ??= new Set()).add(id);
    return [];
  }
  if (isW(el, "commentRangeEnd")) {
    const id = wAttr(el, "id");
    if (id !== null) ctx.openComments?.delete(id);
    return [];
  }
  if ((isW(el, "ins") || isW(el, "del")) && childElements(el).every((c) => isW(c, "r") || isW(c, "commentRangeStart") || isW(c, "commentRangeEnd") || isW(c, "proofErr") || isW(c, "bookmarkStart") || isW(c, "bookmarkEnd"))) {
    // Tracked change: keep the runs editable with a mark; the exporter writes <w:ins>/<w:del> back.
    const mark = trackMark(el, isW(el, "ins") ? "insertion" : "deletion");
    return childElements(el).flatMap((c) => (isW(c, "bookmarkStart") || isW(c, "bookmarkEnd") ? [schema.nodes.opaque_inline.create({ xml: ctx.rw.raw(c), text: "", kind: c.localName }, null, keepMarks(mark.addToSet(outer)))] : readInline(ctx, c, mark.addToSet(outer))));
  }
  if (isW(el, "hyperlink")) {
    const rId = el.getAttributeNS(NS.r, "id");
    const anchor = wAttr(el, "anchor");
    let href: string | null = null;
    if (rId) href = ctx.pkg.getRels(ctx.mainPath).find((r) => r.id === rId)?.target ?? null;
    const link = schema.marks.link.create({ href, rId, anchor, hAttrs: rawAttrs(el) });
    const marks = link.addToSet(outer);
    return childElements(el).flatMap((c) => readInline(ctx, c, marks));
  }
  if (isW(el, "proofErr") || isW(el, "lastRenderedPageBreak")) return []; // spell-check/layout hints Word regenerates
  if (isW(el, "smartTag") || isW(el, "customXml")) {
    // Wrappers: keep the text editable, drop the wrapper (Word does the same when editing).
    return childElements(el).flatMap((c) => (isW(c, "smartTagPr") || isW(c, "customXmlPr") ? [] : readInline(ctx, c, outer)));
  }
  const kind = el.localName;
  const text = textOf(el);
  return [schema.nodes.opaque_inline.create({ xml: ctx.rw.raw(el), text, kind }, null, linkOnly(outer))];
}

const MANAGED_RPR = new Set(["b", "i", "u", "strike", "sz", "rFonts", "color", "highlight", "vertAlign"]);

function readRunMarks(ctx: Ctx, rPr: Element | undefined, outer: readonly Mark[]): readonly Mark[] {
  let marks = outer;
  if (!rPr) return marks;
  const m = schema.marks;
  const extra: PropList = [];
  for (const c of childElements(rPr)) {
    const name = c.localName;
    if (c.namespaceURI !== W || !MANAGED_RPR.has(name)) {
      extra.push([name, ctx.rw.raw(c)]);
      continue;
    }
    switch (name) {
      case "b":
        if (onOff(c)) marks = m.bold.create().addToSet(marks);
        else extra.push([name, ctx.rw.raw(c)]);
        break;
      case "i":
        if (onOff(c)) marks = m.italic.create().addToSet(marks);
        else extra.push([name, ctx.rw.raw(c)]);
        break;
      case "strike":
        if (onOff(c)) marks = m.strike.create().addToSet(marks);
        else extra.push([name, ctx.rw.raw(c)]);
        break;
      case "u": {
        const val = wAttr(c, "val") ?? "single";
        if (val === "none") extra.push([name, ctx.rw.raw(c)]);
        else marks = m.underline.create({ val, xml: ctx.rw.raw(c) }).addToSet(marks);
        break;
      }
      case "sz": {
        const hp = Number(wAttr(c, "val"));
        if (hp > 0) marks = m.fontSize.create({ hp }).addToSet(marks);
        break;
      }
      case "rFonts": {
        const nameAttr = wAttr(c, "ascii") ?? wAttr(c, "hAnsi");
        if (nameAttr) marks = m.fontFamily.create({ name: nameAttr, xml: ctx.rw.raw(c) }).addToSet(marks);
        else extra.push([name, ctx.rw.raw(c)]); // theme fonts only
        break;
      }
      case "color": {
        const val = wAttr(c, "val") ?? "auto";
        marks = m.color.create({ val, xml: ctx.rw.raw(c) }).addToSet(marks);
        break;
      }
      case "highlight": {
        const val = wAttr(c, "val") ?? "none";
        if (val !== "none") marks = m.highlight.create({ val }).addToSet(marks);
        else extra.push([name, ctx.rw.raw(c)]);
        break;
      }
      case "vertAlign": {
        const val = wAttr(c, "val") ?? "baseline";
        if (val === "superscript" || val === "subscript") marks = m.vertAlign.create({ val }).addToSet(marks);
        else extra.push([name, ctx.rw.raw(c)]);
        break;
      }
    }
  }
  // sz and szCs: szCs is kept in extra so complex-script sizing round-trips.
  if (extra.length) marks = m.rPrExtra.create({ items: extra }).addToSet(marks);
  return marks;
}

function readRun(ctx: Ctx, r: Element, outer: readonly Mark[]): PMNode[] {
  const kids = childElements(r);
  const rPr = kids.find((e) => isW(e, "rPr"));
  const marks = readRunMarks(ctx, rPr, outer);
  const out: PMNode[] = [];
  for (const c of kids) {
    if (c === rPr) continue;
    if (isW(c, "t") || isW(c, "delText")) {
      const t = c.textContent ?? "";
      if (t) out.push(schema.text(t, marks));
    } else if (isW(c, "tab")) {
      out.push(schema.nodes.tab.create(null, null, marks));
    } else if (isW(c, "br") || isW(c, "cr")) {
      const type = wAttr(c, "type");
      if (type && type !== "textWrapping" && type !== "page") {
        out.push(opaqueRunChild(ctx, rPr, c, marks));
      } else {
        out.push(schema.nodes.hard_break.create({ type: type === "page" ? "page" : null }, null, marks));
      }
    } else if (isW(c, "drawing")) {
      out.push(readDrawing(ctx, c, rPr, marks));
    } else if (isW(c, "lastRenderedPageBreak") || isW(c, "annotationRef")) {
      continue;
    } else if (isW(c, "commentReference")) {
      // The exporter writes the reference after the comment's range. A comment with no
      // text in its range (a point comment) is kept as it was.
      const id = wAttr(c, "id");
      if (id !== null && !ctx.usedComments?.has(id)) {
        out.push(schema.nodes.opaque_inline.create({ xml: `<w:commentRangeStart w:id="${id}"/><w:commentRangeEnd w:id="${id}"/><w:r>${rPr ? ctx.rw.raw(rPr) : ""}${ctx.rw.raw(c)}</w:r>`, text: "", kind: "comment" }, null, keepMarks(marks)));
      }
    } else if (isW(c, "noBreakHyphen")) {
      out.push(schema.text("\u2011", marks));
    } else if (isW(c, "softHyphen")) {
      out.push(schema.text("\u00ad", marks));
    } else {
      out.push(opaqueRunChild(ctx, rPr, c, marks));
    }
  }
  return out;
}

/** Keep one run child verbatim, wrapped back into its run on export. */
function opaqueRunChild(ctx: Ctx, rPr: Element | undefined, c: Element, marks: readonly Mark[]): PMNode {
  const xml = `<w:r>${rPr ? ctx.rw.raw(rPr) : ""}${ctx.rw.raw(c)}</w:r>`;
  let text = "";
  if (isW(c, "sym")) {
    const code = parseInt(wAttr(c, "char") ?? "", 16);
    text = Number.isFinite(code) ? String.fromCharCode(code >= 0xf000 ? code - 0xf000 : code) : "";
  } else if (isW(c, "footnoteReference") || isW(c, "endnoteReference")) {
    text = ""; // numbered with a CSS counter, like Word numbers them in order
  } else if (!isW(c, "instrText") && !isW(c, "fldChar")) {
    text = textOf(c);
  }
  // Formatting travels inside xml; only a surrounding hyperlink is kept as a mark.
  return schema.nodes.opaque_inline.create({ xml, text, kind: c.localName }, null, linkOnly(marks));
}

const EMU_PER_PX = 9525;

function linkOnly(marks: readonly Mark[]): readonly Mark[] {
  return keepMarks(marks);
}

/** Marks an atom keeps: its hyperlink, comments and tracked-change state (formatting lives in its XML). */
function keepMarks(marks: readonly Mark[]): readonly Mark[] {
  const m = schema.marks;
  return marks.filter((x) => x.type === m.link || x.type === m.comment || x.type === m.insertion || x.type === m.deletion);
}

function readDrawing(ctx: Ctx, drawing: Element, rPr: Element | undefined, marks: readonly Mark[]): PMNode {
  const xml = ctx.rw.raw(drawing);
  let src = "";
  let width: number | null = null;
  let height: number | null = null;
  let cx: number | null = null;
  let cy: number | null = null;
  const extent = drawing.getElementsByTagNameNS(NS.wp, "extent")[0];
  if (extent) {
    cx = Number(extent.getAttribute("cx"));
    cy = Number(extent.getAttribute("cy"));
    width = Math.round(cx / EMU_PER_PX);
    height = Math.round(cy / EMU_PER_PX);
  }
  const alt = drawing.getElementsByTagNameNS(NS.wp, "docPr")[0]?.getAttribute("descr") ?? "";
  const blip = drawing.getElementsByTagNameNS(NS.a, "blip")[0];
  const embed = blip?.getAttributeNS(NS.r, "embed");
  if (embed) {
    const path = ctx.pkg.getRelTargetPath(ctx.mainPath, embed);
    const bytes = path ? ctx.pkg.getBytes(path) : undefined;
    if (path && bytes) src = ctx.imageUrl(path, bytes);
  }
  if (!src) {
    const chart = drawing.getElementsByTagNameNS(CHART_NS, "chart")[0];
    const rid = chart?.getAttributeNS(NS.r, "id");
    const chartPath = rid ? ctx.pkg.getRelTargetPath(ctx.mainPath, rid) : undefined;
    const chartXml = chartPath ? ctx.pkg.getText(chartPath) : undefined;
    if (chartXml && width && height) {
      try {
        const svg = chartSvg(chartXml, width, height);
        src = "data:image/svg+xml;charset=utf-8," + encodeURIComponent(svg);
        return schema.nodes.image.create({ xml, src, width, height, cx, cy, alt: alt || "Chart" }, null, marks);
      } catch {
        // fall through to the placeholder
      }
    }
  }
  if (!src) {
    // Shapes, SmartArt: keep, show a placeholder.
    const xmlRun = `<w:r>${rPr ? ctx.rw.raw(rPr) : ""}${xml}</w:r>`;
    return schema.nodes.opaque_inline.create({ xml: xmlRun, text: "[drawing]", kind: "drawing" }, null, linkOnly(marks));
  }
  return schema.nodes.image.create({ xml, src, width, height, cx, cy, alt }, null, marks);
}

function readTable(ctx: Ctx, tbl: Element): PMNode {
  const kids = childElements(tbl);
  const tblPr = kids.find((e) => isW(e, "tblPr"));
  const tblGrid = kids.find((e) => isW(e, "tblGrid"));
  const rows: PMNode[] = [];
  const extra: string[] = [];
  for (const tr of kids) {
    if (tr === tblPr || tr === tblGrid) continue;
    if (!isW(tr, "tr")) {
      extra.push(ctx.rw.raw(tr));
      continue;
    }
    const trKids = childElements(tr);
    const trPr = trKids.find((e) => isW(e, "trPr"));
    const cells: PMNode[] = [];
    const rowExtra: string[] = [];
    for (const tc of trKids) {
      if (tc === trPr) continue;
      if (!isW(tc, "tc")) {
        rowExtra.push(ctx.rw.raw(tc));
        continue;
      }
      const tcKids = childElements(tc);
      const tcPr = tcKids.find((e) => isW(e, "tcPr"));
      let colspan = 1;
      const gridSpan = tcPr && childElements(tcPr).find((e) => isW(e, "gridSpan"));
      if (gridSpan) colspan = Number(wAttr(gridSpan, "val")) || 1;
      const content = tcKids.filter((e) => e !== tcPr).flatMap((e) => readBlock(ctx, e));
      if (content.length === 0) content.push(schema.nodes.paragraph.create());
      cells.push(
        schema.nodes.table_cell.create(
          { colspan, tcPr: propList(ctx, tcPr, new Set(["gridSpan"])) },
          content,
        ),
      );
    }
    if (cells.length === 0) continue;
    rows.push(schema.nodes.table_row.create({ trPr: trPr ? ctx.rw.raw(trPr) : null, extra: rowExtra }, cells));
  }
  if (rows.length === 0) return schema.nodes.opaque_block.create({ xml: ctx.rw.raw(tbl), label: "[empty table]" });
  return schema.nodes.table.create(
    { tblPr: tblPr ? ctx.rw.raw(tblPr) : null, tblGrid: tblGrid ? ctx.rw.raw(tblGrid) : null, extra },
    rows,
  );
}

export function readPage(sectPr: string | null): PageSetup {
  const page: PageSetup = {
    widthTw: 12240,
    heightTw: 15840,
    marginTw: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
  };
  if (!sectPr) return page;
  const num = (re: RegExp) => {
    const m = sectPr.match(re);
    return m ? Number(m[1]) : undefined;
  };
  page.widthTw = num(/<w:pgSz\b[^>]*\bw:w="(\d+)"/) ?? page.widthTw;
  page.heightTw = num(/<w:pgSz\b[^>]*\bw:h="(\d+)"/) ?? page.heightTw;
  for (const side of ["top", "right", "bottom", "left"] as const) {
    const v = num(new RegExp(`<w:pgMar\\b[^>]*\\bw:${side}="(-?\\d+)"`));
    if (v !== undefined) page.marginTw[side] = Math.abs(v);
  }
  return page;
}
