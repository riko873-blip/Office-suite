import { REL, escapeAttr, escapeText, type OpcPackage } from "@office/ooxml";
import type { Mark, Node as PMNode } from "prosemirror-model";
import type { DocxDocument } from "./import";
import { allocateNewLists, NEW_BULLET, NEW_DECIMAL } from "./numbering";
import type { PropList } from "./schema";
import { writeComments } from "./comments";
import { writeNotes } from "./notes";
import type { HeaderFooterPart } from "./import";
import { EMU_PER_PX, getPicture, resizeDrawingXml, writeNewPicture } from "./pictures";

// Child order required by the WordprocessingML schema. Word refuses files
// whose property children are out of order, so everything we write is sorted.
const PPR_ORDER = [
  "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr",
  "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
  "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
  "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
  "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
  "sectPr", "pPrChange",
];
const RPR_ORDER = [
  "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline",
  "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing",
  "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText",
  "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath", "rPrChange",
];
const TCPR_ORDER = [
  "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap", "tcMar",
  "textDirection", "tcFitText", "vAlign", "hideMark", "headers", "cellIns", "cellDel", "cellMerge",
  "tcPrChange",
];

function sortProps(items: PropList, order: string[]): string {
  const rank = (n: string) => {
    const i = order.indexOf(n);
    return i < 0 ? order.length - 1 : i; // unknown: just before the *Change element
  };
  return items
    .map((it, i) => ({ it, i }))
    .sort((a, b) => rank(a.it[0]) - rank(b.it[0]) || a.i - b.i)
    .map((x) => x.it[1])
    .join("");
}

/** Remove characters XML 1.0 can't contain. */
function clean(s: string): string {
  // eslint-disable-next-line no-control-regex
  return s.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, "");
}

interface ExportCtx {
  d: DocxDocument;
  pkg: OpcPackage;
  listIds: Record<string, string>;
  docPrSeq?: number;
  textWidthTw: number;
  /** Running index of inline nodes in document order (matches commentBounds). */
  inlineIdx: number;
  commentStarts: Map<number, string[]>;
  commentEnds: Map<number, string[]>;
  usedComments: Set<string>;
  /** Next w:id for <w:ins>/<w:del>. */
  revId: number;
  /** Part being written (document.xml, or a header/footer), for relationships. */
  partPath: string;
}

/**
 * Writes `doc` into a copy of the document's original package. The original
 * stays untouched, so saving repeatedly always starts from the file as opened.
 */
export function exportDocx(d: DocxDocument, doc: PMNode): Uint8Array {
  const pkg = d.pkg.clone();
  const { mainPath } = d;

  // Lists started in the editor need real numbering definitions.
  const need = { bullet: false, decimal: false };
  doc.descendants((n) => {
    if (n.type.name === "paragraph") {
      if (n.attrs.numId === NEW_BULLET) need.bullet = true;
      if (n.attrs.numId === NEW_DECIMAL) need.decimal = true;
    }
  });
  const listIds = allocateNewLists(pkg, mainPath, need);
  const ctx: ExportCtx = {
    d,
    pkg,
    listIds,
    textWidthTw: d.page.widthTw - d.page.marginTw.left - d.page.marginTw.right,
    inlineIdx: 0,
    commentStarts: new Map(),
    commentEnds: new Map(),
    usedComments: new Set(),
    revId: 9000,
    partPath: mainPath,
  };
  commentBounds(doc, ctx);

  let body = "";
  doc.forEach((block) => (body += writeBlock(ctx, block)));
  if (doc.lastChild?.type.name === "table") body += "<w:p/>";
  let sectPr = d.sectPr;
  for (const hf of [d.header, d.footer]) if (hf?.changed) sectPr = writeHeaderFooter(ctx, hf, sectPr);
  if (sectPr) body += sectPr;

  const text = pkg.getText(mainPath)!;
  const open = text.match(/<w:body\b[^>]*>/);
  const close = text.lastIndexOf("</w:body>");
  let out: string;
  if (open && open.index !== undefined && close > open.index) {
    const start = open.index + open[0].length;
    out = text.slice(0, start) + body + text.slice(close);
  } else {
    // <w:body/> or missing: insert a body before </w:document>.
    out = text.replace(/<w:body\s*\/>/, "").replace(/<\/w:document>\s*$/, `<w:body>${body}</w:body></w:document>`);
  }
  if (d.pageColor !== undefined) out = writePageColor(pkg, mainPath, out, d.pageColor);
  if (d.comments) writeComments(pkg, mainPath, d.comments, ctx.usedComments);
  if (d.notes) {
    const used = { footnote: new Set<string>(), endnote: new Set<string>() };
    for (const m of body.matchAll(/<w:(footnote|endnote)Reference w:id="([^"]+)"/g)) used[m[1] as "footnote" | "endnote"].add(m[2]);
    writeNotes(pkg, mainPath, d.notes, used);
  }
  if (d.trackRevisions !== undefined) writeTrackRevisions(pkg, mainPath, d.trackRevisions);
  pkg.setText(mainPath, out);
  return pkg.save();
}

function writeBlock(ctx: ExportCtx, node: PMNode): string {
  switch (node.type.name) {
    case "paragraph":
      return writeParagraph(ctx, node);
    case "table":
      return writeTable(ctx, node);
    case "opaque_block":
      return node.attrs.xml;
    default:
      return "";
  }
}

function writeParagraph(ctx: ExportCtx, p: PMNode): string {
  const a = p.attrs;
  const props: PropList = [...(a.pPr as PropList)];
  if (a.styleId) props.push(["pStyle", `<w:pStyle w:val="${escapeAttr(a.styleId)}"/>`]);
  if (a.numId) {
    const numId = ctx.listIds[a.numId] ?? a.numId;
    props.push(["numPr", `<w:numPr><w:ilvl w:val="${a.ilvl ?? 0}"/><w:numId w:val="${escapeAttr(numId)}"/></w:numPr>`]);
  }
  if (a.align) props.push(["jc", `<w:jc w:val="${escapeAttr(a.align)}"/>`]);
  const pPr = props.length ? `<w:pPr>${sortProps(props, PPR_ORDER)}</w:pPr>` : "";
  return `<w:p${a.pAttrs ?? ""}>${pPr}${writeInlines(ctx, p)}</w:p>`;
}

function linkOf(marks: readonly Mark[]): Mark | undefined {
  return marks.find((m) => m.type.name === "link");
}

function trackOf(marks: readonly Mark[]): Mark | undefined {
  return marks.find((m) => m.type.name === "insertion" || m.type.name === "deletion");
}

function sameMark(a: Mark | undefined, b: Mark | undefined): boolean {
  return a === b || (!!a && !!b && a.eq(b));
}

function writeInlines(ctx: ExportCtx, parent: PMNode): string {
  // Three nesting levels, like Word writes them: paragraph > hyperlink > ins/del > run.
  let out = "";
  let currentLink: Mark | undefined;
  let linkBuf = "";
  let currentTrack: Mark | undefined;
  let trackBuf = "";
  // Pending run, merged while consecutive pieces share the same rPr.
  let runPr: string | null = null;
  let runBody = "";

  const flushRun = () => {
    if (runPr !== null) trackBuf += `<w:r>${runPr}${runBody}</w:r>`;
    runPr = null;
    runBody = "";
  };
  const flushTrack = () => {
    flushRun();
    if (currentTrack && trackBuf) {
      const t = currentTrack.attrs;
      const tag = currentTrack.type.name === "insertion" ? "w:ins" : "w:del";
      linkBuf += `<${tag} w:id="${ctx.revId++}" w:author="${escapeAttr(t.author || "Docs")}"${t.date ? ` w:date="${escapeAttr(t.date)}"` : ""}>${trackBuf}</${tag}>`;
    } else linkBuf += trackBuf;
    trackBuf = "";
  };
  const flushLink = () => {
    flushTrack();
    if (currentLink) out += `<w:hyperlink${hyperlinkAttrs(ctx, currentLink)}>${linkBuf}</w:hyperlink>`;
    else out += linkBuf;
    linkBuf = "";
  };
  const addToRun = (rPr: string, content: string) => {
    if (runPr !== rPr) flushRun();
    runPr = rPr;
    runBody += content;
  };

  parent.forEach((node) => {
    const idx = ctx.inlineIdx++;
    const link = linkOf(node.marks);
    if (!sameMark(link, currentLink)) {
      flushLink();
      currentLink = link;
    }
    const track = trackOf(node.marks);
    if (!sameMark(track, currentTrack)) {
      flushTrack();
      currentTrack = track;
    }
    const starts = ctx.commentStarts.get(idx);
    if (starts) {
      flushRun();
      for (const id of starts) trackBuf += `<w:commentRangeStart w:id="${escapeAttr(id)}"/>`;
    }
    const deleted = track?.type.name === "deletion";
    switch (node.type.name) {
      case "text":
        addToRun(writeRPr(node.marks), textContent(node.text ?? "", deleted));
        break;
      case "tab":
        addToRun(writeRPr(node.marks), "<w:tab/>");
        break;
      case "hard_break":
        addToRun(writeRPr(node.marks), node.attrs.type === "page" ? '<w:br w:type="page"/>' : "<w:br/>");
        break;
      case "image":
        addToRun(writeRPr(node.marks), imageXml(ctx, node));
        break;
      case "opaque_inline":
        flushRun();
        trackBuf += node.attrs.xml;
        break;
    }
    const ends = ctx.commentEnds.get(idx);
    if (ends) {
      flushTrack();
      for (const id of ends) linkBuf += `<w:commentRangeEnd w:id="${escapeAttr(id)}"/><w:r><w:commentReference w:id="${escapeAttr(id)}"/></w:r>`;
    }
  });
  flushLink();
  return out;
}

/** First and last inline (in document order) of every comment's range. */
function commentBounds(doc: PMNode, ctx: ExportCtx): void {
  let idx = 0;
  const first = new Map<string, number>();
  const last = new Map<string, number>();
  doc.descendants((n) => {
    if (!n.isInline) return true;
    for (const m of n.marks) {
      if (m.type.name !== "comment") continue;
      const id = String(m.attrs.id);
      if (!first.has(id)) first.set(id, idx);
      last.set(id, idx);
    }
    if (n.type.name === "opaque_inline") for (const m of (n.attrs.xml as string).matchAll(/<w:commentReference w:id="([^"]+)"/g)) ctx.usedComments.add(m[1]);
    idx++;
    return false;
  });
  for (const [id, i] of first) {
    ctx.usedComments.add(id);
    ctx.commentStarts.set(i, [...(ctx.commentStarts.get(i) ?? []), id]);
  }
  for (const [id, i] of last) ctx.commentEnds.set(i, [...(ctx.commentEnds.get(i) ?? []), id]);
}

function imageXml(ctx: ExportCtx, node: PMNode): string {
  const a = node.attrs;
  const w = Math.max(1, Math.round(a.width ?? 100));
  const h = Math.max(1, Math.round(a.height ?? 100));
  if (a.newId) {
    const pic = getPicture(a.newId);
    if (!pic) return "";
    return writeNewPicture(ctx.pkg, ctx.partPath, pic, w, h, nextDocPrId(ctx), a.alt ?? "");
  }
  // Unchanged size: write the original XML byte for byte.
  if (a.cx == null || Math.round(a.cx / EMU_PER_PX) === w) {
    if (a.cy == null || Math.round(a.cy / EMU_PER_PX) === h) return a.xml;
  }
  return resizeDrawingXml(a.xml, Math.round(w * EMU_PER_PX), Math.round(h * EMU_PER_PX));
}

/** docPr ids must be unique in the document; start above any already used. */
function nextDocPrId(ctx: ExportCtx): number {
  if (ctx.docPrSeq === undefined) {
    const text = ctx.pkg.getText(ctx.partPath) ?? "";
    ctx.docPrSeq = Math.max(0, ...[...text.matchAll(/<wp:docPr\b[^>]*\bid="(\d+)"/g)].map((m) => Number(m[1])));
  }
  return ++ctx.docPrSeq;
}

function hyperlinkAttrs(ctx: ExportCtx, link: Mark): string {
  if (link.attrs.hAttrs) return link.attrs.hAttrs;
  if (link.attrs.anchor) return ` w:anchor="${escapeAttr(link.attrs.anchor)}"`;
  if (link.attrs.href) {
    const id = ctx.pkg.addRel(ctx.partPath, REL.hyperlink, link.attrs.href, true);
    return ` r:id="${id}"`;
  }
  return "";
}

/** Text to run content: splits out tabs, breaks and special hyphens. */
function textContent(text: string, deleted = false): string {
  let out = "";
  for (const part of clean(text).split(/([\t\n\u2011\u00ad])/)) {
    if (part === "") continue;
    if (part === "\t") out += "<w:tab/>";
    else if (part === "\n") out += "<w:br/>";
    else if (part === "\u2011") out += "<w:noBreakHyphen/>";
    else if (part === "\u00ad") out += "<w:softHyphen/>";
    else {
      const tag = deleted ? "w:delText" : "w:t";
      out += `<${tag}${/^\s|\s$/.test(part) ? ' xml:space="preserve"' : ""}>${escapeText(part)}</${tag}>`;
    }
  }
  return out;
}

function writeRPr(marks: readonly Mark[]): string {
  const managed: PropList = [];
  let extra: PropList = [];
  for (const m of marks) {
    const a = m.attrs;
    switch (m.type.name) {
      case "bold": managed.push(["b", "<w:b/>"]); break;
      case "italic": managed.push(["i", "<w:i/>"]); break;
      case "strike": managed.push(["strike", "<w:strike/>"]); break;
      case "underline":
        managed.push(["u", a.xml && a.xml.includes(`w:val="${a.val}"`) ? a.xml : `<w:u w:val="${escapeAttr(a.val)}"/>`]);
        break;
      case "fontSize": managed.push(["sz", `<w:sz w:val="${Math.round(a.hp)}"/>`]); break;
      case "fontFamily": {
        const n = escapeAttr(a.name);
        managed.push(["rFonts", a.xml && a.xml.includes(`w:ascii="${n}"`) ? a.xml : `<w:rFonts w:ascii="${n}" w:hAnsi="${n}" w:cs="${n}"/>`]);
        break;
      }
      case "color":
        managed.push(["color", a.xml && a.xml.includes(`w:val="${a.val}"`) ? a.xml : `<w:color w:val="${escapeAttr(a.val)}"/>`]);
        break;
      case "highlight": managed.push(["highlight", `<w:highlight w:val="${escapeAttr(a.val)}"/>`]); break;
      case "vertAlign": managed.push(["vertAlign", `<w:vertAlign w:val="${escapeAttr(a.val)}"/>`]); break;
      case "rPrExtra": extra = a.items as PropList; break;
    }
  }
  const names = new Set(managed.map(([n]) => n));
  // A font set in the editor replaces theme-font attributes kept in extra.
  const all = [...extra.filter(([n]) => !names.has(n)), ...managed];
  return all.length ? `<w:rPr>${sortProps(all, RPR_ORDER)}</w:rPr>` : "";
}

const DEFAULT_TBLPR =
  '<w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>' +
  ["top", "left", "bottom", "right", "insideH", "insideV"].map((s) => `<w:${s} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`).join("") +
  '</w:tblBorders><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr>';

function writeTable(ctx: ExportCtx, t: PMNode): string {
  let cols = 0;
  t.firstChild?.forEach((c) => (cols += c.attrs.colspan ?? 1));
  let grid = t.attrs.tblGrid as string | null;
  const gridCols = grid ? (grid.match(/<w:gridCol\b/g) ?? []).length : -1;
  if (!grid || gridCols !== cols) {
    const w = Math.floor(ctx.textWidthTw / Math.max(cols, 1));
    grid = `<w:tblGrid>${`<w:gridCol w:w="${w}"/>`.repeat(cols)}</w:tblGrid>`;
  }
  let rows = "";
  t.forEach((row) => {
    let cells = "";
    row.forEach((cell) => {
      const props: PropList = [...((cell.attrs.tcPr as PropList) ?? [])];
      if ((cell.attrs.colspan ?? 1) > 1) props.push(["gridSpan", `<w:gridSpan w:val="${cell.attrs.colspan}"/>`]);
      const tcPr = props.length ? `<w:tcPr>${sortProps(props, TCPR_ORDER)}</w:tcPr>` : "";
      let content = "";
      cell.forEach((b) => (content += writeBlock(ctx, b)));
      if (cell.lastChild?.type.name !== "paragraph") content += "<w:p/>";
      cells += `<w:tc>${tcPr}${content}</w:tc>`;
    });
    rows += `<w:tr>${row.attrs.trPr ?? ""}${cells}${(row.attrs.extra as string[]).join("")}</w:tr>`;
  });
  return `<w:tbl>${t.attrs.tblPr ?? DEFAULT_TBLPR}${grid}${rows}${(t.attrs.extra as string[]).join("")}</w:tbl>`;
}

/** Design > Page Color: <w:background> before the body, and settings so Word shows it. */
function writePageColor(pkg: OpcPackage, mainPath: string, xml: string, color: string | null): string {
  xml = xml.replace(/<w:background\b[^>]*?(?:\/>|>[\s\S]*?<\/w:background>)/, "");
  if (color) xml = xml.replace(/<w:body\b/, `<w:background w:color="${color}"/><w:body`);
  const rel = pkg.getRels(mainPath).find((r) => r.type.endsWith("/settings"));
  const path = rel ? pkg.resolveTarget(mainPath, rel.target) : undefined;
  const settings = path ? pkg.getText(path) : undefined;
  if (path && settings && color && !/<w:displayBackgroundShape\b/.test(settings)) {
    // displayBackgroundShape comes early in CT_Settings: after writeProtection/view/zoom/removePersonalInformation/removeDateAndTime.
    const after = settings.match(/<w:(?:doNotDisplayPageBoundaries|removeDateAndTime|removePersonalInformation|zoom|view|writeProtection)\b[^>]*?(?:\/>|>[\s\S]*?<\/w:(?:zoom|view|writeProtection)>)/g);
    let out: string;
    if (after) {
      const last = after[after.length - 1];
      const i = settings.indexOf(last) + last.length;
      out = settings.slice(0, i) + "<w:displayBackgroundShape/>" + settings.slice(i);
    } else out = settings.replace(/(<w:settings\b[^>]*>)/, "$1<w:displayBackgroundShape/>");
    pkg.setText(path, out);
  }
  return xml;
}

/** Review > Track Changes: <w:trackRevisions/> in settings, so Word keeps tracking. */
function writeTrackRevisions(pkg: OpcPackage, mainPath: string, on: boolean): void {
  const rel = pkg.getRels(mainPath).find((r) => r.type.endsWith("/settings"));
  const path = rel ? pkg.resolveTarget(mainPath, rel.target) : undefined;
  const settings = path ? pkg.getText(path) : undefined;
  if (!path || !settings) return;
  const has = /<w:trackRevisions\b[^>]*\/>/.test(settings);
  if (on === has) return;
  if (!on) return pkg.setText(path, settings.replace(/<w:trackRevisions\b[^>]*\/>/, ""));
  // CT_Settings order: ... removeDateAndTime, doNotDisplayPageBoundaries, displayBackgroundShape, printPostScriptOverText, ... mirrorMargins, alignBordersAndEdges, ... gutterAtTop, hideSpellingErrors, hideGrammaticalErrors, activeWritingStyle, proofState, formsDesign, attachedTemplate, linkStyles, stylePaneFormatFilter, stylePaneSortMethod, documentType, mailMerge, revisionView, trackRevisions
  const before = settings.match(/<w:(?:doNotTrackMoves|doNotTrackFormatting|documentProtection|autoFormatOverride|styleLockTheme|styleLockQFSet|defaultTabStop)\b/);
  const out = before && before.index !== undefined ? settings.slice(0, before.index) + "<w:trackRevisions/>" + settings.slice(before.index) : settings.replace(/(<w:settings\b[^>]*>)/, "$1<w:trackRevisions/>");
  pkg.setText(path, out);
}

const HF = {
  header: { root: "w:hdr", rel: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header", ct: "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml" },
  footer: { root: "w:ftr", rel: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer", ct: "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml" },
};

/** Write an edited header/footer part; returns the sectPr, with a reference added for a new part. */
function writeHeaderFooter(ctx: ExportCtx, hf: HeaderFooterPart, sectPr: string | null): string | null {
  const info = HF[hf.kind];
  let path = hf.path;
  if (!path) {
    let n = 1;
    while (ctx.pkg.has(`word/${hf.kind}${n}.xml`)) n++;
    path = `word/${hf.kind}${n}.xml`;
  }
  const sub: ExportCtx = { ...ctx, partPath: path, inlineIdx: 0, commentStarts: new Map(), commentEnds: new Map() };
  let body = "";
  hf.doc.forEach((b) => (body += writeBlock(sub, b)));
  if (hf.doc.lastChild?.type.name !== "paragraph") body += "<w:p/>";
  ctx.revId = sub.revId;
  const end = `</${info.root}>`;
  const old = hf.path ? ctx.pkg.getText(hf.path) : undefined;
  if (old && hf.rootTag) {
    const start = old.indexOf(hf.rootTag) + hf.rootTag.length;
    const close = old.lastIndexOf(end);
    ctx.pkg.setText(path, old.slice(0, start) + body + old.slice(close));
    return sectPr;
  }
  const rootTag = `<${info.root} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">`;
  ctx.pkg.setText(path, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${rootTag}${body}${end}`);
  ctx.pkg.setOverride(path, info.ct);
  const rid = ctx.pkg.addRel(ctx.d.mainPath, info.rel, path.replace(/^word\//, ""));
  const ref = `<w:${hf.kind}Reference w:type="default" r:id="${rid}"/>`;
  let s = sectPr ?? '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
  if (/^<w:sectPr\b[^>]*\/>$/.test(s)) s = s.replace(/\/>$/, "></w:sectPr>");
  // headerReferences first, then footerReferences, then the rest.
  const refs = [...s.matchAll(/<w:(?:headerReference|footerReference)\b[^>]*\/>/g)];
  const lastHeader = [...s.matchAll(/<w:headerReference\b[^>]*\/>/g)].pop();
  let at: number;
  if (hf.kind === "header") at = lastHeader ? lastHeader.index! + lastHeader[0].length : s.indexOf(">") + 1;
  else {
    const last = refs.pop();
    at = last ? last.index! + last[0].length : s.indexOf(">") + 1;
  }
  return s.slice(0, at) + ref + s.slice(at);
}
