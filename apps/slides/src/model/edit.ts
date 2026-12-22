// Mutations on the presentation XML. Every function edits the DOM in place and
// marks the touched parts dirty; callers wrap them in undo snapshots.

import { NS, REL, child, children, path, attr, attrNum, createEl, ensureChild, parseXml, serializeXml, type XElement } from "./xml";
import { PptxDocument, CT, relsOf } from "./presentation";
import { placeholderOf, shapeElements, type SceneShape } from "./scene";
import { relsPartFor } from "./opc";

const SPPR_ORDER = ["a:xfrm", "a:custGeom", "a:prstGeom", "a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill", "a:ln", "a:effectLst", "a:effectDag", "a:scene3d", "a:sp3d", "a:extLst"];
const RPR_ORDER = ["a:ln", "a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill", "a:effectLst", "a:effectDag", "a:highlight", "a:uLnTx", "a:uLn", "a:uFillTx", "a:uFill", "a:latin", "a:ea", "a:cs", "a:sym", "a:hlinkClick", "a:hlinkMouseOver", "a:rtl", "a:extLst"];
const PPR_ORDER = ["a:lnSpc", "a:spcBef", "a:spcAft", "a:buClrTx", "a:buClr", "a:buSzTx", "a:buSzPct", "a:buSzPts", "a:buFontTx", "a:buFont", "a:buNone", "a:buAutoNum", "a:buChar", "a:buBlip", "a:tabLst", "a:defRPr", "a:extLst"];
const FILLS = ["noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"];

function partOf(doc: PptxDocument, el: XElement): string {
  const root = el.ownerDocument!.documentElement;
  for (const s of doc.slides) if (doc.slideXml(s.part) === root) return s.part;
  throw new Error("Element is not on a slide");
}

// ---------------------------------------------------------------------------
// Position / size

export interface Box {
  x: number;
  y: number;
  w: number;
  h: number;
}

export function setBox(doc: PptxDocument, shape: SceneShape, box: Box) {
  if (shape.owner !== "slide") return;
  const el = shape.el;
  const r = (n: number) => String(Math.round(n));
  let xfrm: XElement;
  if (el.localName === "graphicFrame") {
    xfrm = child(el, NS.p, "xfrm") ?? el.insertBefore(createEl(el.ownerDocument!, "p:xfrm"), child(el, NS.a, "graphic")) as XElement;
  } else {
    const pr = el.localName === "grpSp" ? ensureChild(el, "p:grpSpPr") : ensureSpPr(el);
    xfrm = ensureChild(pr, "a:xfrm", SPPR_ORDER);
  }
  const off = ensureChild(xfrm, "a:off", ["a:off", "a:ext", "a:chOff", "a:chExt"]);
  const ext = ensureChild(xfrm, "a:ext", ["a:off", "a:ext", "a:chOff", "a:chExt"]);
  off.setAttribute("x", r(box.x));
  off.setAttribute("y", r(box.y));
  ext.setAttribute("cx", r(Math.max(0, box.w)));
  ext.setAttribute("cy", r(Math.max(0, box.h)));
  if (el.localName === "grpSp") {
    // Keep child coordinate space; if it was never set, pin it to the old box so children scale.
    if (!child(xfrm, NS.a, "chOff")) {
      const co = ensureChild(xfrm, "a:chOff", ["a:off", "a:ext", "a:chOff", "a:chExt"]);
      co.setAttribute("x", r(shape.childOffset?.x ?? shape.x));
      co.setAttribute("y", r(shape.childOffset?.y ?? shape.y));
      const ce = ensureChild(xfrm, "a:chExt", ["a:off", "a:ext", "a:chOff", "a:chExt"]);
      ce.setAttribute("cx", r(shape.childOffset?.w ?? shape.w));
      ce.setAttribute("cy", r(shape.childOffset?.h ?? shape.h));
    }
  }
  if (el.localName === "graphicFrame") scaleTable(el, shape, box);
  doc.pkg.markDirty(shape.part);
}

function scaleTable(frame: XElement, shape: SceneShape, box: Box) {
  const tbl = path(frame, "a:graphic", "a:graphicData", "a:tbl");
  if (!tbl || !shape.w || !shape.h) return;
  const sx = box.w / shape.w, sy = box.h / shape.h;
  for (const g of children(path(tbl, "a:tblGrid"), NS.a, "gridCol")) g.setAttribute("w", String(Math.round((attrNum(g, "w") ?? 0) * sx)));
  for (const tr of children(tbl, NS.a, "tr")) tr.setAttribute("h", String(Math.round((attrNum(tr, "h") ?? 0) * sy)));
}

function ensureSpPr(el: XElement): XElement {
  const existing = child(el, NS.p, "spPr");
  if (existing) return existing;
  const spPr = createEl(el.ownerDocument!, "p:spPr");
  const nv = children(el, NS.p).find((c) => c.localName!.startsWith("nv"));
  el.insertBefore(spPr, nv ? nv.nextSibling : el.firstChild);
  return spPr;
}

// ---------------------------------------------------------------------------
// Text

/** One edited paragraph: runs refer back to the source runs they came from. */
export interface ParagraphEdit {
  /** Source a:p to copy paragraph properties from. */
  source?: XElement;
  runs: { text: string; kind: "r" | "br" | "fld"; source?: XElement; format?: RunFormat }[];
}

export function ensureTxBody(el: XElement): XElement {
  const existing = child(el, NS.p, "txBody");
  if (existing) return existing;
  const d = el.ownerDocument!;
  const tx = createEl(d, "p:txBody");
  tx.appendChild(createEl(d, "a:bodyPr"));
  tx.appendChild(createEl(d, "a:lstStyle"));
  el.appendChild(tx);
  return tx;
}

/** Replace the text of a shape (or table cell txBody) with edited paragraphs, keeping formatting. */
export function setParagraphs(doc: PptxDocument, txBody: XElement, edits: ParagraphEdit[]) {
  const d = txBody.ownerDocument!;
  const old = children(txBody, NS.a, "p");
  const fallbackP = old[old.length - 1];
  for (const p of old) txBody.removeChild(p);
  if (edits.length === 0) edits = [{ source: fallbackP, runs: [] }];
  let lastRunSource: XElement | undefined;
  for (const e of edits) {
    const src = e.source ?? fallbackP;
    const p = createEl(d, "a:p");
    const pPr = child(src, NS.a, "pPr");
    if (pPr) p.appendChild(pPr.cloneNode(true));
    for (const r of e.runs) {
      if (r.kind === "br") {
        const br = createEl(d, "a:br");
        const rp = child(r.source ?? lastRunSource ?? null, NS.a, "rPr");
        if (rp) br.appendChild(rp.cloneNode(true));
        p.appendChild(br);
        continue;
      }
      if (!r.text) continue;
      if (r.kind === "fld" && r.source) {
        p.appendChild(r.source.cloneNode(true));
        continue;
      }
      const run = createEl(d, "a:r");
      const srcRun = r.source ?? lastRunSource ?? firstRunOf(src);
      const rPr = child(srcRun ?? null, NS.a, "rPr") ?? child(src ?? null, NS.a, "endParaRPr");
      if (rPr) {
        const c = rPr.cloneNode(true) as XElement;
        if (c.localName === "endParaRPr") {
          const n = createEl(d, "a:rPr");
          for (let i = 0; i < c.attributes.length; i++) n.setAttribute(c.attributes[i].name, c.attributes[i].value);
          for (const k of children(c)) n.appendChild(k);
          run.appendChild(n);
        } else run.appendChild(c);
      }
      if (r.format) {
        let rp = child(run, NS.a, "rPr");
        if (!rp) {
          rp = createEl(d, "a:rPr");
          rp.setAttribute("lang", "en-US");
          run.appendChild(rp);
        }
        applyToRPr(rp, r.format);
      }
      const t = createEl(d, "a:t");
      t.appendChild(d.createTextNode(r.text));
      run.appendChild(t);
      p.appendChild(run);
      if (r.source) lastRunSource = r.source;
    }
    const endSrc = child(src ?? null, NS.a, "endParaRPr");
    if (endSrc) p.appendChild(endSrc.cloneNode(true));
    txBody.appendChild(p);
  }
  doc.pkg.markDirty(partOf(doc, txBody));
}

function firstRunOf(p: XElement | undefined): XElement | undefined {
  return p ? children(p, NS.a, "r")[0] : undefined;
}

export interface RunFormat {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  size?: number; // pt
  color?: string | null; // RRGGBB, null = inherit
  font?: string;
}

function applyToRPr(rPr: XElement, f: RunFormat) {
  if (f.bold !== undefined) rPr.setAttribute("b", f.bold ? "1" : "0");
  if (f.italic !== undefined) rPr.setAttribute("i", f.italic ? "1" : "0");
  if (f.underline !== undefined) rPr.setAttribute("u", f.underline ? "sng" : "none");
  if (f.strike !== undefined) rPr.setAttribute("strike", f.strike ? "sngStrike" : "noStrike");
  if (f.size !== undefined) rPr.setAttribute("sz", String(Math.round(f.size * 100)));
  if (f.color !== undefined) {
    for (const c of children(rPr, NS.a)) if (FILLS.includes(c.localName!)) rPr.removeChild(c);
    if (f.color) {
      const sf = ensureChild(rPr, "a:solidFill", RPR_ORDER);
      const c = createEl(rPr.ownerDocument!, "a:srgbClr");
      c.setAttribute("val", f.color.replace("#", "").toUpperCase());
      sf.appendChild(c);
    }
  }
  if (f.font !== undefined) {
    for (const tag of ["latin", "ea", "cs"]) {
      const el = ensureChild(rPr, "a:" + tag, RPR_ORDER);
      el.setAttribute("typeface", f.font);
      if (tag !== "latin") rPr.removeChild(el); // only latin needed; avoid adding ea/cs
    }
  }
}

/** Apply character formatting to every run (and end-of-paragraph mark) of a text body. */
export function formatAllRuns(doc: PptxDocument, txBody: XElement, f: RunFormat) {
  for (const p of children(txBody, NS.a, "p")) {
    for (const r of children(p)) {
      if (r.namespaceURI !== NS.a) continue;
      if (r.localName === "r" || r.localName === "fld" || r.localName === "br") {
        const rPr = ensureChild(r, "a:rPr");
        if (r.firstChild !== rPr) r.insertBefore(rPr, r.firstChild);
        if (!rPr.hasAttribute("lang")) rPr.setAttribute("lang", "en-US");
        applyToRPr(rPr, f);
      }
    }
    const end = ensureChild(p, "a:endParaRPr");
    applyToRPr(end, f);
  }
  doc.pkg.markDirty(partOf(doc, txBody));
}

/** Apply formatting to specific runs (by element). */
export function formatRuns(doc: PptxDocument, runs: XElement[], f: RunFormat) {
  for (const r of runs) {
    const rPr = ensureChild(r, "a:rPr");
    if (r.firstChild !== rPr) r.insertBefore(rPr, r.firstChild);
    applyToRPr(rPr, f);
  }
  if (runs[0]) doc.pkg.markDirty(partOf(doc, runs[0]));
}

export function setAlignment(doc: PptxDocument, txBody: XElement, algn: "l" | "ctr" | "r" | "just") {
  for (const p of children(txBody, NS.a, "p")) {
    const pPr = child(p, NS.a, "pPr") ?? p.insertBefore(createEl(p.ownerDocument!, "a:pPr"), p.firstChild) as XElement;
    pPr.setAttribute("algn", algn);
  }
  doc.pkg.markDirty(partOf(doc, txBody));
}

export function setBullets(doc: PptxDocument, txBody: XElement, kind: "none" | "bullet" | "number") {
  for (const p of children(txBody, NS.a, "p")) {
    const pPr = child(p, NS.a, "pPr") ?? p.insertBefore(createEl(p.ownerDocument!, "a:pPr"), p.firstChild) as XElement;
    for (const c of children(pPr, NS.a)) if (["buNone", "buChar", "buAutoNum", "buBlip", "buFont"].includes(c.localName!)) pPr.removeChild(c);
    if (kind === "none") ensureChild(pPr, "a:buNone", PPR_ORDER);
    else {
      if (!pPr.hasAttribute("marL")) pPr.setAttribute("marL", String(342900 + 457200 * (attrNum(pPr, "lvl") ?? 0)));
      if (!pPr.hasAttribute("indent")) pPr.setAttribute("indent", "-342900");
      if (kind === "bullet") {
        const f = ensureChild(pPr, "a:buFont", PPR_ORDER);
        f.setAttribute("typeface", "Arial");
        ensureChild(pPr, "a:buChar", PPR_ORDER).setAttribute("char", "•");
      } else ensureChild(pPr, "a:buAutoNum", PPR_ORDER).setAttribute("type", "arabicPeriod");
    }
  }
  doc.pkg.markDirty(partOf(doc, txBody));
}

// ---------------------------------------------------------------------------
// Shape fill / line

export function setShapeFill(doc: PptxDocument, shape: SceneShape, color: string | null) {
  const spPr = ensureSpPr(shape.el);
  for (const c of children(spPr, NS.a)) if (FILLS.includes(c.localName!)) spPr.removeChild(c);
  if (color === null) ensureChild(spPr, "a:noFill", SPPR_ORDER);
  else {
    const sf = ensureChild(spPr, "a:solidFill", SPPR_ORDER);
    const c = createEl(spPr.ownerDocument!, "a:srgbClr");
    c.setAttribute("val", color.replace("#", "").toUpperCase());
    sf.appendChild(c);
  }
  doc.pkg.markDirty(shape.part);
}

export function setShapeLine(doc: PptxDocument, shape: SceneShape, color: string | null, widthPt?: number) {
  const spPr = ensureSpPr(shape.el);
  const ln = ensureChild(spPr, "a:ln", SPPR_ORDER);
  for (const c of children(ln, NS.a)) if (FILLS.includes(c.localName!)) ln.removeChild(c);
  const fill = color === null ? createEl(ln.ownerDocument!, "a:noFill") : createEl(ln.ownerDocument!, "a:solidFill");
  if (color !== null) {
    const c = createEl(ln.ownerDocument!, "a:srgbClr");
    c.setAttribute("val", color.replace("#", "").toUpperCase());
    fill.appendChild(c);
  }
  ln.insertBefore(fill, ln.firstChild);
  if (widthPt !== undefined) ln.setAttribute("w", String(Math.round(widthPt * 12700)));
  doc.pkg.markDirty(shape.part);
}

// ---------------------------------------------------------------------------
// Shapes: insert / delete / order

function spTreeOf(doc: PptxDocument, slidePart: string): XElement {
  return path(doc.slideXml(slidePart), "p:cSld", "p:spTree")!;
}

function nextShapeId(root: XElement): number {
  let max = 1;
  const all = root.getElementsByTagNameNS(NS.p, "cNvPr");
  for (let i = 0; i < all.length; i++) max = Math.max(max, attrNum(all[i] as XElement, "id") ?? 0);
  return max + 1;
}

function frag(xml: string): XElement {
  return parseXml(`<root xmlns:a="${NS.a}" xmlns:p="${NS.p}" xmlns:r="${NS.r}">${xml}</root>`).documentElement.firstChild as XElement;
}

function adopt(tree: XElement, el: XElement): XElement {
  const imported = tree.ownerDocument!.importNode(el, true) as XElement;
  tree.appendChild(imported);
  return imported;
}

const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

export function insertShape(doc: PptxDocument, slidePart: string, prst: string, box: Box, text = ""): XElement {
  const tree = spTreeOf(doc, slidePart);
  const id = nextShapeId(doc.slideXml(slidePart));
  const name = prst === "rect" ? "Rectangle" : prst === "ellipse" ? "Oval" : prst;
  const el = frag(`<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${esc(name)} ${id - 1}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr><a:xfrm><a:off x="${Math.round(box.x)}" y="${Math.round(box.y)}"/><a:ext cx="${Math.round(box.w)}" cy="${Math.round(box.h)}"/></a:xfrm><a:prstGeom prst="${esc(prst)}"><a:avLst/></a:prstGeom></p:spPr>` +
    `<p:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>` +
    `<p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/>${text ? `<a:r><a:rPr lang="en-US" dirty="0"/><a:t>${esc(text)}</a:t></a:r>` : ""}<a:endParaRPr lang="en-US" dirty="0"/></a:p></p:txBody></p:sp>`);
  const out = adopt(tree, el);
  doc.pkg.markDirty(slidePart);
  return out;
}

export function insertTextBox(doc: PptxDocument, slidePart: string, box: Box, text = ""): XElement {
  const tree = spTreeOf(doc, slidePart);
  const id = nextShapeId(doc.slideXml(slidePart));
  const el = frag(`<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="TextBox ${id - 1}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr><a:xfrm><a:off x="${Math.round(box.x)}" y="${Math.round(box.y)}"/><a:ext cx="${Math.round(box.w)}" cy="${Math.round(box.h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>` +
    `<p:txBody><a:bodyPr wrap="square" rtlCol="0"><a:spAutoFit/></a:bodyPr><a:lstStyle/><a:p>${text ? `<a:r><a:rPr lang="en-US" dirty="0"/><a:t>${esc(text)}</a:t></a:r>` : ""}<a:endParaRPr lang="en-US" dirty="0"/></a:p></p:txBody></p:sp>`);
  const out = adopt(tree, el);
  doc.pkg.markDirty(slidePart);
  return out;
}

/** A new table with a filled header row, in the theme's accent colour (explicit cell fills, so every viewer shows the same thing). */
export function insertTable(doc: PptxDocument, slidePart: string, rows: number, cols: number, box: Box): XElement {
  const tree = spTreeOf(doc, slidePart);
  const id = nextShapeId(doc.slideXml(slidePart));
  const colW = Math.round(box.w / cols);
  const rowH = Math.round(box.h / rows);
  const cell = (r: number) => {
    const fill = r === 0 ? `<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>` : `<a:solidFill><a:schemeClr val="accent1"><a:tint val="${r % 2 ? 20000 : 40000}"/></a:schemeClr></a:solidFill>`;
    const end = r === 0
      ? `<a:endParaRPr lang="en-US" sz="1800" b="1" dirty="0"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:endParaRPr>`
      : `<a:endParaRPr lang="en-US" sz="1800" dirty="0"><a:solidFill><a:schemeClr val="dk1"/></a:solidFill></a:endParaRPr>`;
    const ln = (tag: string) => `<a:${tag} w="12700"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:${tag}>`;
    return `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p>${end}</a:p></a:txBody><a:tcPr>${ln("lnL")}${ln("lnR")}${ln("lnT")}${ln("lnB")}${fill}</a:tcPr></a:tc>`;
  };
  const grid = Array.from({ length: cols }, () => `<a:gridCol w="${colW}"/>`).join("");
  const body = Array.from({ length: rows }, (_, r) => `<a:tr h="${rowH}">${Array.from({ length: cols }, () => cell(r)).join("")}</a:tr>`).join("");
  const el = frag(`<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Table ${id - 1}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>` +
    `<p:xfrm><a:off x="${Math.round(box.x)}" y="${Math.round(box.y)}"/><a:ext cx="${colW * cols}" cy="${rowH * rows}"/></p:xfrm>` +
    `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>${grid}</a:tblGrid>${body}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`);
  const out = adopt(tree, el);
  doc.pkg.markDirty(slidePart);
  return out;
}

const IMAGE_TYPES: Record<string, string> = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", bmp: "image/bmp", svg: "image/svg+xml", webp: "image/webp" };

export function insertPicture(doc: PptxDocument, slidePart: string, data: Uint8Array, ext: string, box: Box, name = "Picture"): XElement {
  ext = ext.toLowerCase();
  const ct = IMAGE_TYPES[ext];
  if (!ct) throw new Error(`Unsupported image type .${ext}`);
  let n = 1;
  while (doc.pkg.has(`/ppt/media/image${n}.${ext}`)) n++;
  const mediaPart = `/ppt/media/image${n}.${ext}`;
  doc.pkg.setBinary(mediaPart, data);
  doc.pkg.ensureDefaultContentType(ext, ct);
  const rId = doc.pkg.addRel(slidePart, REL.image, mediaPart);
  const tree = spTreeOf(doc, slidePart);
  const id = nextShapeId(doc.slideXml(slidePart));
  const el = frag(`<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="${esc(name)} ${id - 1}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>` +
    `<p:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
    `<p:spPr><a:xfrm><a:off x="${Math.round(box.x)}" y="${Math.round(box.y)}"/><a:ext cx="${Math.round(box.w)}" cy="${Math.round(box.h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`);
  const out = adopt(tree, el);
  doc.pkg.markDirty(slidePart);
  return out;
}

export function deleteShape(doc: PptxDocument, shape: SceneShape) {
  if (shape.owner !== "slide") return;
  const el = shape.el;
  // Unwrap from mc:AlternateContent if that's what holds it.
  let target: XElement = el;
  const parent = el.parentNode as XElement;
  if (parent?.namespaceURI === NS.mc) target = parent.parentNode as XElement;
  target.parentNode!.removeChild(target);
  doc.pkg.markDirty(shape.part);
}

export function reorderShape(doc: PptxDocument, shape: SceneShape, where: "front" | "back" | "forward" | "backward") {
  const el = shape.el;
  const tree = el.parentNode as XElement;
  const siblings = shapeElements(tree).filter((s) => s.parentNode === tree);
  const i = siblings.indexOf(el);
  if (i < 0) return;
  tree.removeChild(el);
  if (where === "front") tree.appendChild(el);
  else if (where === "back") tree.insertBefore(el, siblings[0] === el ? siblings[1] ?? null : siblings[0]);
  else if (where === "forward") {
    const next = siblings[i + 1];
    tree.insertBefore(el, next ? next.nextSibling : null);
    if (!next) tree.appendChild(el);
  } else {
    const prev = siblings[i - 1];
    tree.insertBefore(el, prev ?? siblings[i + 1] ?? null);
  }
  doc.pkg.markDirty(shape.part);
}

// ---------------------------------------------------------------------------
// Slides

function sldIdLst(doc: PptxDocument): XElement {
  const pres = doc.presXml.documentElement;
  const order = ["p:sldMasterIdLst", "p:notesMasterIdLst", "p:handoutMasterIdLst", "p:sldIdLst", "p:sldSz", "p:notesSz"];
  return ensureChild(pres, "p:sldIdLst", order);
}

function nextSlidePart(doc: PptxDocument): string {
  let n = 1;
  while (doc.pkg.has(`/ppt/slides/slide${n}.xml`)) n++;
  return `/ppt/slides/slide${n}.xml`;
}

/** Parts a slide-level structural change may touch (for undo snapshots). */
export function slideStructureParts(doc: PptxDocument, extra: string[] = []): string[] {
  return [...doc.structuralParts(), ...extra];
}

/** Name the next new slide part will get, so callers can snapshot it. */
export function plannedSlidePart(doc: PptxDocument): string {
  return nextSlidePart(doc);
}

function registerSlide(doc: PptxDocument, part: string, afterIndex: number): number {
  const rId = doc.pkg.addRel(doc.presPart, REL.slide, part);
  const lst = sldIdLst(doc);
  const ids = children(lst, NS.p, "sldId");
  const newId = Math.max(255, ...ids.map((s) => attrNum(s, "id") ?? 0)) + 1;
  const el = createEl(doc.presXml, "p:sldId");
  el.setAttribute("id", String(newId));
  el.setAttributeNS(NS.r, "r:id", rId);
  const ref = ids[afterIndex + 1] ?? null;
  lst.insertBefore(el, ref);
  // Keep PowerPoint 2010+ sections consistent: put the new slide in the same section as its predecessor.
  const prevId = ids[afterIndex] ? attr(ids[afterIndex], "id") : null;
  for (const sec of sectionSlideLists(doc)) {
    const entries = children(sec, NS.p14, "sldId");
    const hit = entries.find((e) => attr(e, "id") === prevId);
    if (hit || (!prevId && sec === sectionSlideLists(doc)[0])) {
      const n = sec.ownerDocument!.createElementNS(NS.p14, "p14:sldId");
      n.setAttribute("id", String(newId));
      sec.insertBefore(n, hit ? hit.nextSibling : sec.firstChild);
      break;
    }
  }
  doc.pkg.markDirty(doc.presPart);
  return newId;
}

function sectionSlideLists(doc: PptxDocument): XElement[] {
  const all = doc.presXml.getElementsByTagNameNS(NS.p14, "sldIdLst");
  const out: XElement[] = [];
  for (let i = 0; i < all.length; i++) out.push(all[i] as XElement);
  return out;
}

/** Add a new slide based on a layout, after position `afterIndex` (-1 = first). Returns the new part name. */
export function addSlide(doc: PptxDocument, layoutPart: string, afterIndex: number): string {
  const layout = doc.slideXml(layoutPart);
  const part = nextSlidePart(doc);
  let id = 2;
  const shapes: string[] = [];
  for (const el of shapeElements(path(layout, "p:cSld", "p:spTree"))) {
    const ph = placeholderOf(el);
    if (!ph || ["dt", "ftr", "sldNum", "hdr"].includes(ph.type)) continue;
    const name = attr(path(el, "p:nvSpPr", "p:cNvPr"), "name") ?? "Placeholder";
    const phAttrs = (ph.type !== "obj" ? ` type="${ph.type}"` : "") + (ph.idx ? ` idx="${ph.idx}"` : "");
    if (el.localName !== "sp") continue;
    shapes.push(`<p:sp><p:nvSpPr><p:cNvPr id="${id++}" name="${esc(name)}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph${phAttrs}/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US" dirty="0"/></a:p></p:txBody></p:sp>`);
  }
  const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<p:sld xmlns:a="${NS.a}" xmlns:r="${NS.r}" xmlns:p="${NS.p}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>${shapes.join("")}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
  doc.pkg.setXml(part, xml, CT.slide);
  doc.pkg.addRel(part, REL.slideLayout, layoutPart);
  registerSlide(doc, part, afterIndex);
  return part;
}

export function duplicateSlide(doc: PptxDocument, index: number): string {
  const src = doc.slides[index];
  const part = nextSlidePart(doc);
  doc.pkg.setXml(part, serializeXml(doc.pkg.getXml(src.part)!), CT.slide);
  const srcRels = doc.pkg.getXml(relsPartFor(src.part));
  if (srcRels) {
    const copy = parseXml(serializeXml(srcRels));
    // Notes belong to exactly one slide; the copy starts without notes.
    for (const r of children(copy.documentElement, NS.rel, "Relationship")) {
      if (attr(r, "Type") === REL.notesSlide) copy.documentElement.removeChild(r);
    }
    doc.pkg.setXml(relsPartFor(part), copy);
  }
  registerSlide(doc, part, index);
  return part;
}

export function deleteSlide(doc: PptxDocument, index: number) {
  const s = doc.slides[index];
  if (!s) return;
  const lst = sldIdLst(doc);
  for (const e of children(lst, NS.p, "sldId")) if (attrNum(e, "id") === s.id) lst.removeChild(e);
  for (const sec of sectionSlideLists(doc)) for (const e of children(sec, NS.p14, "sldId")) if (attrNum(e, "id") === s.id) sec.removeChild(e);
  doc.pkg.removeRel(doc.presPart, s.rId);
  const notes = doc.notesOf(s.part);
  if (notes) doc.pkg.removePart(notes);
  doc.pkg.removePart(s.part);
  doc.pkg.markDirty(doc.presPart);
}

export function moveSlide(doc: PptxDocument, from: number, to: number) {
  const lst = sldIdLst(doc);
  const ids = children(lst, NS.p, "sldId");
  const el = ids[from];
  if (!el || to < 0 || to >= ids.length || from === to) return;
  lst.removeChild(el);
  const rest = children(lst, NS.p, "sldId");
  lst.insertBefore(el, rest[to] ?? null);
  doc.pkg.markDirty(doc.presPart);
}

/** Parts touched by deleting slide `index` (for undo). */
export function slideParts(doc: PptxDocument, index: number): string[] {
  const s = doc.slides[index];
  if (!s) return [];
  const notes = doc.notesOf(s.part);
  return [s.part, relsOf(s.part), ...(notes ? [notes, relsOf(notes)] : [])];
}

// ---------------------------------------------------------------------------
// Speaker notes (read-only for now)

export function notesText(doc: PptxDocument, slidePart: string): string {
  const notes = doc.notesOf(slidePart);
  if (!notes) return "";
  const root = doc.pkg.getXml(notes)?.documentElement;
  for (const sp of shapeElements(path(root, "p:cSld", "p:spTree"))) {
    if (placeholderOf(sp)?.type !== "body") continue;
    return children(child(sp, NS.p, "txBody"), NS.a, "p")
      .map((p) => children(p, NS.a).filter((r) => r.localName === "r" || r.localName === "fld").map((r) => child(r, NS.a, "t")?.textContent ?? "").join(""))
      .join("\n");
  }
  return "";
}


// ---------------------------------------------------------------------------
// Clipboard

export interface ShapeClip {
  xml: string;
  part: string;
}

export function copyShape(shape: SceneShape): ShapeClip {
  return { xml: serializeXml(shape.el as unknown as Document), part: shape.part };
}

/** Paste a copied shape onto a slide, remapping relationship ids and shape ids. Returns the new element. */
export function pasteShape(doc: PptxDocument, slidePart: string, clip: ShapeClip, offset: number): XElement {
  const tree = spTreeOf(doc, slidePart);
  const el = tree.ownerDocument!.importNode(parseXml(clip.xml).documentElement, true) as XElement;
  // New ids for this shape and any children.
  let id = nextShapeId(doc.slideXml(slidePart));
  const ids = el.getElementsByTagNameNS(NS.p, "cNvPr");
  for (let i = 0; i < ids.length; i++) (ids[i] as XElement).setAttribute("id", String(id++));
  // Relationship ids (pictures, links) must point to rels of the target slide.
  const remap = new Map<string, string>();
  const all = [el, ...Array.from(el.getElementsByTagName("*") as unknown as ArrayLike<XElement>)];
  for (const node of all) {
    for (let i = 0; i < node.attributes.length; i++) {
      const a = node.attributes[i];
      if (a.namespaceURI !== NS.r) continue;
      if (clip.part === slidePart) continue;
      let next = remap.get(a.value);
      if (!next) {
        const rel = doc.pkg.rel(clip.part, a.value);
        if (!rel) continue;
        next = rel.external ? doc.pkg.addExternalRel(slidePart, rel.type, rel.target) : doc.pkg.addRel(slidePart, rel.type, rel.target);
        remap.set(a.value, next);
      }
      a.value = next;
    }
  }
  if (offset) {
    const off = path(child(el, NS.p, "spPr") ?? child(el, NS.p, "grpSpPr"), "a:xfrm", "a:off") ?? path(child(el, NS.p, "xfrm"), "a:off");
    if (off) {
      off.setAttribute("x", String((attrNum(off, "x") ?? 0) + offset));
      off.setAttribute("y", String((attrNum(off, "y") ?? 0) + offset));
    }
  }
  tree.appendChild(el);
  doc.pkg.markDirty(slidePart);
  return el;
}

export function setSlideHidden(doc: PptxDocument, slidePart: string, hidden: boolean) {
  const root = doc.slideXml(slidePart);
  if (hidden) root.setAttribute("show", "0");
  else root.removeAttribute("show");
  doc.pkg.markDirty(slidePart);
}
