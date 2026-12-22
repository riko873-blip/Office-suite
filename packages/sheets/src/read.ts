import { OpcPackage, childElements, serializeXml } from "@office/ooxml";
import { BUILTIN_FORMATS } from "@office/numfmt";
import { cellKey, formatCell, keyCol, keyRow, lettersToCol, parseRange, type RangeRef } from "./address";
import { fromFileFormula, shiftFormula } from "./formula-text";
import { CellError, Workbook, Worksheet, type Cell, type DataValidation, type ErrorCode, type SheetState } from "./model";
import { DEFAULT_FONT, type Alignment, type Border, type BorderEdge, type Color, type Fill, type Font, type Style } from "./styles";

const REL_WORKSHEET = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";
const REL_SST = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings";
const REL_STYLES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";
const REL_VBA = "http://schemas.microsoft.com/office/2006/relationships/vbaProject";
const REL_THEME = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme";

function kids(el: Element, name?: string): Element[] {
  return childElements(el).filter((c) => !name || c.localName === name);
}
function kid(el: Element, name: string): Element | undefined {
  return childElements(el).find((c) => c.localName === name);
}
function attr(el: Element | undefined, name: string): string | undefined {
  if (!el) return undefined;
  const v = el.getAttribute(name);
  return v === null || v === "" && !el.hasAttribute(name) ? undefined : v;
}
function bool(el: Element | undefined, name: string, def = false): boolean {
  const v = attr(el, name);
  if (v === undefined) return def;
  return v === "1" || v === "true";
}
function num(el: Element | undefined, name: string): number | undefined {
  const v = attr(el, name);
  return v === undefined ? undefined : Number(v);
}
/** Elements like <b/> mean true unless val="0". */
function flag(el: Element | undefined): boolean {
  if (!el) return false;
  const v = el.getAttribute("val");
  return v === null || v === "" || v === "1" || v === "true";
}
function textOf(el: Element | undefined): string {
  return el?.textContent ?? "";
}

/** Decode _xHHHH_ escapes used in OOXML strings. */
function unescapeX(s: string): string {
  return s.includes("_x") ? s.replace(/_x([0-9A-Fa-f]{4})_/g, (_, h) => String.fromCharCode(parseInt(h, 16))) : s;
}

/** Text of a shared/inline string item: plain <t> or rich-text runs. */
function stringItem(si: Element): string {
  let out = "";
  for (const c of kids(si)) {
    if (c.localName === "t") out += textOf(c);
    else if (c.localName === "r") out += textOf(kid(c, "t"));
  }
  return unescapeX(out);
}

function readColor(el: Element | undefined): Color | undefined {
  if (!el) return undefined;
  const c: Color = {};
  if (attr(el, "rgb")) c.rgb = attr(el, "rgb")!.toUpperCase();
  if (attr(el, "theme") !== undefined) c.theme = num(el, "theme");
  if (attr(el, "indexed") !== undefined) c.indexed = num(el, "indexed");
  if (bool(el, "auto")) c.auto = true;
  const tint = num(el, "tint");
  if (tint) c.tint = tint;
  return Object.keys(c).length ? c : undefined;
}

function readFont(el: Element): Font {
  const f: Font = { name: attr(kid(el, "name"), "val") ?? DEFAULT_FONT.name, size: num(kid(el, "sz"), "val") ?? DEFAULT_FONT.size };
  if (flag(kid(el, "b"))) f.bold = true;
  if (flag(kid(el, "i"))) f.italic = true;
  if (flag(kid(el, "strike"))) f.strike = true;
  const u = kid(el, "u");
  if (u) {
    const v = attr(u, "val") ?? "single";
    if (v !== "none") f.underline = v as Font["underline"];
  }
  const va = attr(kid(el, "vertAlign"), "val");
  if (va === "superscript" || va === "subscript") f.vertAlign = va;
  const color = readColor(kid(el, "color"));
  if (color) f.color = color;
  const fam = num(kid(el, "family"), "val");
  if (fam !== undefined) f.family = fam;
  const sch = attr(kid(el, "scheme"), "val");
  if (sch) f.scheme = sch;
  return f;
}

function readFill(el: Element): Fill {
  const pf = kid(el, "patternFill");
  if (!pf) return { pattern: "none" };
  const fill: Fill = { pattern: attr(pf, "patternType") ?? (kid(pf, "fgColor") ? "solid" : "none") };
  const fg = readColor(kid(pf, "fgColor"));
  const bg = readColor(kid(pf, "bgColor"));
  if (fg) fill.fg = fg;
  if (bg) fill.bg = bg;
  return fill;
}

function readEdge(el: Element | undefined): BorderEdge | undefined {
  const st = attr(el, "style");
  if (!el || !st || st === "none") return undefined;
  const e: BorderEdge = { style: st as BorderEdge["style"] };
  const c = readColor(kid(el, "color"));
  if (c) e.color = c;
  return e;
}

function readBorder(el: Element): Border {
  const b: Border = {};
  const l = readEdge(kid(el, "left") ?? kid(el, "start"));
  const r = readEdge(kid(el, "right") ?? kid(el, "end"));
  const t = readEdge(kid(el, "top"));
  const bo = readEdge(kid(el, "bottom"));
  const d = readEdge(kid(el, "diagonal"));
  if (l) b.left = l;
  if (r) b.right = r;
  if (t) b.top = t;
  if (bo) b.bottom = bo;
  if (d) b.diagonal = d;
  if (bool(el, "diagonalUp")) b.diagonalUp = true;
  if (bool(el, "diagonalDown")) b.diagonalDown = true;
  return b;
}

function readStyles(pkg: OpcPackage, path: string | undefined, wb: Workbook): number[] {
  const doc = path ? pkg.getXml(path) : undefined;
  if (!doc) return [0];
  const root = doc.documentElement;
  const numFmts = new Map<number, string>();
  for (const nf of kids(kid(root, "numFmts") ?? root, "numFmt")) numFmts.set(num(nf, "numFmtId")!, attr(nf, "formatCode") ?? "General");
  const fonts = kids(kid(root, "fonts") ?? root, "font").map(readFont);
  const fills = kids(kid(root, "fills") ?? root, "fill").map(readFill);
  const borders = kids(kid(root, "borders") ?? root, "border").map(readBorder);
  const dxfs = kid(root, "dxfs");
  if (dxfs) wb.rawDxfs = serializeXml(dxfs);
  const colors = kid(root, "colors");
  const idx = colors && kid(colors, "indexedColors");
  if (idx) wb.indexedColors = kids(idx, "rgbColor").map((c) => (attr(c, "rgb") ?? "FF000000").slice(-6));
  const styles: Style[] = [];
  const xfs = kids(kid(root, "cellXfs") ?? root, "xf");
  for (const xf of xfs) {
    const fid = num(xf, "numFmtId") ?? 0;
    const al = kid(xf, "alignment");
    const alignment: Alignment = {};
    if (al) {
      const h = attr(al, "horizontal"); if (h) alignment.horizontal = h as Alignment["horizontal"];
      const v = attr(al, "vertical"); if (v) alignment.vertical = v as Alignment["vertical"];
      if (bool(al, "wrapText")) alignment.wrapText = true;
      if (bool(al, "shrinkToFit")) alignment.shrinkToFit = true;
      const ind = num(al, "indent"); if (ind) alignment.indent = ind;
      const rot = num(al, "textRotation"); if (rot) alignment.textRotation = rot;
    }
    const pr = kid(xf, "protection");
    styles.push({
      font: fonts[num(xf, "fontId") ?? 0] ?? DEFAULT_FONT,
      fill: fills[num(xf, "fillId") ?? 0] ?? { pattern: "none" },
      border: borders[num(xf, "borderId") ?? 0] ?? {},
      numFmt: numFmts.get(fid) ?? BUILTIN_FORMATS[fid] ?? "General",
      alignment,
      locked: pr ? bool(pr, "locked", true) : true,
      hidden: pr ? bool(pr, "hidden") : false,
    });
  }
  if (!styles.length) return [0];
  return wb.styles.reset(styles);
}

function readTheme(pkg: OpcPackage, path: string | undefined): string[] | undefined {
  const doc = path ? pkg.getXml(path) : undefined;
  if (!doc) return undefined;
  const scheme = doc.getElementsByTagNameNS("*", "clrScheme")[0];
  if (!scheme) return undefined;
  const order = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];
  const map = new Map<string, string>();
  for (const c of kids(scheme)) {
    const inner = kids(c)[0];
    if (!inner) continue;
    map.set(c.localName, (attr(inner, "lastClr") ?? attr(inner, "val") ?? "000000").toUpperCase());
  }
  // Excel's theme index order swaps dk1/lt1 and dk2/lt2.
  const vals = order.map((k) => map.get(k) ?? "000000");
  return [vals[1], vals[0], vals[3], vals[2], ...vals.slice(4)];
}

/** Worksheet elements we model; everything else is preserved verbatim. */
const MODELED = new Set(["sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "mergeCells", "dataValidations", "pageMargins", "pageSetup", "printOptions", "headerFooter", "autoFilter", "drawing", "legacyDrawing"]);

function readSheet(pkg: OpcPackage, path: string, ws: Worksheet, sst: string[], styleMap: number[]): void {
  const doc = pkg.getXml(path);
  if (!doc) return;
  const root = doc.documentElement;
  const sm = (s: string | undefined) => styleMap[s ? Number(s) : 0] ?? 0;

  const pr = kid(root, "sheetPr");
  if (pr) {
    ws.codeName = attr(pr, "codeName");
    const tc = readColor(kid(pr, "tabColor"));
    if (tc?.rgb) ws.tabColor = tc.rgb.slice(-6);
  }
  const view = kid(kid(root, "sheetViews") ?? root, "sheetView");
  if (view) {
    ws.view.showGridLines = bool(view, "showGridLines", true);
    ws.view.zoom = num(view, "zoomScale") ?? 100;
    ws.view.rightToLeft = bool(view, "rightToLeft");
    if (attr(view, "showRowColHeaders") === "0") ws.view.showHeaders = false;
    const pane = kid(view, "pane");
    if (pane && (attr(pane, "state") === "frozen" || attr(pane, "state") === "frozenSplit")) {
      ws.view.frozenRows = num(pane, "ySplit") ?? 0;
      ws.view.frozenCols = num(pane, "xSplit") ?? 0;
    }
    ws.view.topLeftCell = attr(view, "topLeftCell");
    const sel = kids(view, "selection").pop();
    if (sel) { ws.view.activeCell = attr(sel, "activeCell"); ws.view.selection = attr(sel, "sqref"); }
  }
  const fmt = kid(root, "sheetFormatPr");
  if (fmt) {
    ws.defaultRowHeight = num(fmt, "defaultRowHeight") ?? 15;
    const dcw = num(fmt, "defaultColWidth") ?? (num(fmt, "baseColWidth") !== undefined ? num(fmt, "baseColWidth")! + 0.71 : undefined);
    if (dcw !== undefined) ws.defaultColWidth = dcw;
  }
  for (const c of kids(kid(root, "cols") ?? root, "col")) {
    const min = num(c, "min")!, max = Math.min(num(c, "max")!, 16384);
    const info = {
      width: num(c, "width"),
      hidden: bool(c, "hidden") || undefined,
      style: attr(c, "style") !== undefined ? sm(attr(c, "style")) : undefined,
      customWidth: bool(c, "customWidth") || undefined,
      outline: num(c, "outlineLevel"),
    };
    // Ranges covering the rest of the sheet: store as default instead of 16k entries.
    if (max - min > 1000) {
      if (info.width !== undefined) ws.defaultColWidth = info.width;
      for (let k = min; k <= Math.min(max, min + 255); k++) ws.cols.set(k, { ...info });
      continue;
    }
    for (let k = min; k <= max; k++) ws.cols.set(k, { ...info });
  }
  const data = kid(root, "sheetData");
  const sharedMasters = new Map<string, { row: number; col: number; text: string }>();
  if (data) {
    let rowNum = 0;
    for (const r of kids(data, "row")) {
      rowNum = num(r, "r") ?? rowNum + 1;
      const ht = num(r, "ht");
      const hidden = bool(r, "hidden");
      const custom = bool(r, "customFormat");
      if (ht !== undefined || hidden || custom || attr(r, "outlineLevel")) {
        ws.rows.set(rowNum, {
          height: bool(r, "customHeight") || ht !== undefined ? ht : undefined,
          customHeight: bool(r, "customHeight") || undefined,
          hidden: hidden || undefined,
          style: custom ? sm(attr(r, "s")) : undefined,
          outline: num(r, "outlineLevel"),
        });
      }
      let colNum = 0;
      for (const c of kids(r, "c")) {
        const ref = attr(c, "r");
        let col: number;
        if (ref) {
          const m = /^([A-Z]+)(\d+)$/.exec(ref);
          col = m ? lettersToCol(m[1]) : colNum + 1;
        } else col = colNum + 1;
        colNum = col;
        const t = attr(c, "t") ?? "n";
        const vEl = kid(c, "v");
        const fEl = kid(c, "f");
        const cell: Cell = { v: undefined, s: sm(attr(c, "s")) };
        const raw = vEl ? textOf(vEl) : undefined;
        switch (t) {
          case "s": cell.v = raw !== undefined ? sst[Number(raw)] ?? "" : undefined; break;
          case "str": cell.v = raw !== undefined ? unescapeX(raw) : ""; break;
          case "inlineStr": { const is = kid(c, "is"); cell.v = is ? stringItem(is) : ""; break; }
          case "b": cell.v = raw === "1" || raw === "true"; break;
          case "e": cell.v = new CellError((raw ?? "#N/A") as ErrorCode); break;
          case "d": { const d = raw ? Date.parse(raw) : NaN; cell.v = isNaN(d) ? raw : d / 86400000 + 25569; break; }
          default: cell.v = raw !== undefined && raw !== "" ? Number(raw) : undefined;
        }
        if (fEl) {
          const ft = attr(fEl, "t");
          const text = textOf(fEl);
          if (ft === "shared" && !text) {
            // Shared formula follower: expanded from its master below.
            cell.f = `\u0000shared:${attr(fEl, "si")}`;
          } else if (text) {
            cell.f = fromFileFormula(text);
            if (ft === "shared") sharedMasters.set(attr(fEl, "si") ?? "", { row: rowNum, col, text: cell.f });
            if (ft === "array") cell.fa = attr(fEl, "ref") ?? formatCell(rowNum, col);
          }
        }
        ws.cells.set(cellKey(rowNum, col), cell);
      }
    }
  }
  // Expand shared formulas: each follower is its master moved by the offset.
  if (sharedMasters.size) {
    for (const [k, c] of ws.cells) {
      if (!c.f?.startsWith("\u0000shared:")) continue;
      const m = sharedMasters.get(c.f.slice(8));
      c.f = m ? shiftFormula(m.text, keyRow(k) - m.row, keyCol(k) - m.col) : undefined;
    }
  }
  for (const m of kids(kid(root, "mergeCells") ?? root, "mergeCell")) {
    const r = parseRange(attr(m, "ref") ?? "");
    if (r) ws.merges.push(r);
  }
  for (const dv of kids(kid(root, "dataValidations") ?? root, "dataValidation")) {
    const ranges = (attr(dv, "sqref") ?? "").split(/\s+/).map(parseRange).filter(Boolean) as RangeRef[];
    const v: DataValidation = {
      ranges,
      type: (attr(dv, "type") ?? "any") as DataValidation["type"],
      operator: attr(dv, "operator"),
      formula1: kid(dv, "formula1") ? textOf(kid(dv, "formula1")) : undefined,
      formula2: kid(dv, "formula2") ? textOf(kid(dv, "formula2")) : undefined,
      allowBlank: bool(dv, "allowBlank"),
      showDropDown: bool(dv, "showDropDown"),
      showErrorMessage: bool(dv, "showErrorMessage"),
      showInputMessage: bool(dv, "showInputMessage"),
      errorStyle: attr(dv, "errorStyle") as DataValidation["errorStyle"],
      errorTitle: attr(dv, "errorTitle"),
      error: attr(dv, "error"),
      promptTitle: attr(dv, "promptTitle"),
      prompt: attr(dv, "prompt"),
    };
    ws.validations.push(v);
  }
  const af = kid(root, "autoFilter");
  if (af) ws.autoFilter = parseRange(attr(af, "ref") ?? "");
  const ps = kid(root, "pageSetup");
  const po = kid(root, "printOptions");
  const pm = kid(root, "pageMargins");
  const hf = kid(root, "headerFooter");
  if (ps) {
    const o = attr(ps, "orientation");
    if (o === "landscape" || o === "portrait") ws.pageSetup.orientation = o;
    ws.pageSetup.paperSize = num(ps, "paperSize");
    ws.pageSetup.scale = num(ps, "scale");
    ws.pageSetup.fitToWidth = num(ps, "fitToWidth");
    ws.pageSetup.fitToHeight = num(ps, "fitToHeight");
  }
  if (pr && kid(pr, "pageSetUpPr") && bool(kid(pr, "pageSetUpPr"), "fitToPage")) ws.pageSetup.fitToPage = true;
  if (po) {
    ws.pageSetup.centerHorizontally = bool(po, "horizontalCentered") || undefined;
    ws.pageSetup.centerVertically = bool(po, "verticalCentered") || undefined;
    ws.pageSetup.printGridlines = bool(po, "gridLines") || undefined;
  }
  if (pm) {
    ws.pageSetup.margins = { left: num(pm, "left") ?? 0.7, right: num(pm, "right") ?? 0.7, top: num(pm, "top") ?? 0.75, bottom: num(pm, "bottom") ?? 0.75, header: num(pm, "header") ?? 0.3, footer: num(pm, "footer") ?? 0.3 };
  }
  if (hf) {
    const oh = kid(hf, "oddHeader"), of = kid(hf, "oddFooter");
    if (oh) ws.pageSetup.header = textOf(oh);
    if (of) ws.pageSetup.footer = textOf(of);
  }
  // Keep everything we don't model.
  const rels = pkg.getRels(path);
  // Notes (comments part).
  for (const r of rels) {
    if (r.external || !r.type.endsWith("/comments")) continue;
    const cdoc = pkg.getXml(pkg.resolveTarget(path, r.target));
    if (!cdoc) continue;
    const authors = kids(kid(cdoc.documentElement, "authors") ?? cdoc.documentElement, "author").map((a) => a.textContent ?? "");
    const list = kid(cdoc.documentElement, "commentList");
    for (const c of list ? kids(list, "comment") : []) {
      const ref = parseRange(attr(c, "ref") ?? "");
      if (!ref) continue;
      const author = authors[Number(attr(c, "authorId") ?? 0)];
      let text = textOf(kid(c, "text"));
      // Excel starts the text with a bold "Author:" line; keep only the note itself.
      if (author && text.startsWith(author + ":")) text = text.slice(author.length + 1).replace(/^\r?\n/, "");
      ws.notes.set(cellKey(ref.r1, ref.c1), { text, author: author || undefined });
    }
  }
  for (const el of kids(root)) {
    if (MODELED.has(el.localName)) continue;
    ws.preserved.set(el.localName, (ws.preserved.get(el.localName) ?? "") + serializeXml(el));
  }
  if (ws.preserved.size) {
    const allXml = [...ws.preserved.values()].join("");
    for (const r of rels) if (allXml.includes(`"${r.id}"`)) ws.preservedRels.push({ ...r, target: r.external ? r.target : pkg.resolveTarget(path, r.target) });
  }
}

/** Load a .xlsx / .xlsm file into a Workbook. */
export function readXlsx(bytes: Uint8Array, fileName = "Book1.xlsx"): Workbook {
  const pkg = OpcPackage.load(bytes);
  const wb = new Workbook();
  wb.source = pkg;
  wb.fileName = fileName;
  const main = pkg.mainPartPath();
  const rels = pkg.getRels(main);
  const relPath = (type: string) => {
    const r = rels.find((x) => x.type === type);
    return r ? pkg.resolveTarget(main, r.target) : undefined;
  };
  wb.themeColors = readTheme(pkg, relPath(REL_THEME));
  const styleMap = readStyles(pkg, relPath(REL_STYLES), wb);
  const sstPath = relPath(REL_SST);
  const sst: string[] = [];
  const sstDoc = sstPath ? pkg.getXml(sstPath) : undefined;
  if (sstDoc) for (const si of kids(sstDoc.documentElement, "si")) sst.push(stringItem(si));
  const vbaPath = relPath(REL_VBA);
  if (vbaPath) wb.vbaProject = pkg.getBytes(vbaPath);

  const doc = pkg.getXml(main)!;
  const root = doc.documentElement;
  const wbPr = kid(root, "workbookPr");
  if (wbPr) {
    wb.date1904 = bool(wbPr, "date1904");
    wb.codeName = attr(wbPr, "codeName") ?? "ThisWorkbook";
  }
  const sheetEls = kids(kid(root, "sheets") ?? root, "sheet");
  for (const se of sheetEls) {
    const rid = se.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id") ?? se.getAttribute("r:id");
    const rel = rels.find((r) => r.id === rid);
    if (!rel || rel.type !== REL_WORKSHEET) continue; // chartsheets/dialogsheets: not yet supported
    const ws = wb.addSheet(attr(se, "name") ?? `Sheet${wb.sheets.length + 1}`);
    ws.state = (attr(se, "state") ?? "visible") as SheetState;
    readSheet(pkg, pkg.resolveTarget(main, rel.target), ws, sst, styleMap);
  }
  const bv = kid(kid(root, "bookViews") ?? root, "workbookView");
  const at = num(bv, "activeTab") ?? 0;
  wb.activeSheet = at >= 0 && at < wb.sheets.length ? at : 0;
  if (wb.sheets[wb.activeSheet]?.state !== "visible") wb.activeSheet = Math.max(0, wb.sheets.findIndex((s) => s.state === "visible"));
  for (const dn of kids(kid(root, "definedNames") ?? root, "definedName")) {
    wb.names.push({
      name: attr(dn, "name") ?? "",
      ref: textOf(dn),
      localSheet: num(dn, "localSheetId"),
      hidden: bool(dn, "hidden") || undefined,
      comment: attr(dn, "comment"),
    });
  }
  // Print areas / titles are stored as names
  for (const n of wb.names) {
    if (n.localSheet === undefined) continue;
    const ws = wb.sheets[n.localSheet];
    if (!ws) continue;
    if (n.name === "_xlnm.Print_Titles") {
      for (const part of n.ref.split(",")) {
        const ref = part.split("!").pop() ?? "";
        if (/^\$?\d+:\$?\d+$/.test(ref)) ws.pageSetup.printTitleRows = ref;
        else ws.pageSetup.printTitleCols = ref;
      }
    }
  }
  // Formulas keep their cached results until something changes.
  if (wb.hasFormulas()) wb.attachCalc();
  return wb;
}
