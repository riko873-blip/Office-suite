import { toFileFormula } from "./formula-text";
import { strToU8, zipSync } from "fflate";
import { OpcPackage, escapeAttr } from "@office/ooxml";
import { BUILTIN_FORMATS } from "@office/numfmt";
import { formatCell, formatRange, keyCol, keyRow, quoteSheet } from "./address";
import { CellError, Workbook, Worksheet, type Cell, type DataValidation, type Shape } from "./model";
import type { Border, BorderEdge, Color, Fill, Font, Style } from "./styles";

const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const REL_BASE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
const REL_WORKSHEET = REL_BASE + "worksheet";
const REL_SST = REL_BASE + "sharedStrings";
const REL_STYLES = REL_BASE + "styles";
const REL_DRAWING = REL_BASE + "drawing";
const REL_VBA = "http://schemas.microsoft.com/office/2006/relationships/vbaProject";
const CT_SHEET = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
const CT_SST = "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml";
const CT_STYLES = "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml";
const CT_DRAWING = "application/vnd.openxmlformats-officedocument.drawing+xml";
const REL_COMMENTS = REL_BASE + "comments";
const REL_VML = REL_BASE + "vmlDrawing";
const CT_COMMENTS = "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml";
const CT_VML = "application/vnd.openxmlformats-officedocument.vmlDrawing";
const CT_MAIN_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
const CT_MAIN_XLSM = "application/vnd.ms-excel.sheet.macroEnabled.main+xml";
const CT_VBA = "application/vnd.ms-office.vbaProject";
const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';

function esc(s: string): string {
  // Escape XML specials and characters that are invalid in XML 1.0 using _xHHHH_.
  return s
    .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, (c) => `_x${c.charCodeAt(0).toString(16).padStart(4, "0").toUpperCase()}_`);
}
const ea = (s: string) => escapeAttr(s);

function fmtNum(n: number): string {
  if (Number.isInteger(n)) return String(n);
  return String(Number(n.toPrecision(17)) === n ? n : n);
}

// ---- styles -----------------------------------------------------------------

function colorXml(tag: string, c: Color | undefined): string {
  if (!c) return "";
  const a: string[] = [];
  if (c.auto) a.push('auto="1"');
  if (c.rgb) a.push(`rgb="${c.rgb}"`);
  if (c.theme !== undefined) a.push(`theme="${c.theme}"`);
  if (c.indexed !== undefined) a.push(`indexed="${c.indexed}"`);
  if (c.tint) a.push(`tint="${c.tint}"`);
  return `<${tag} ${a.join(" ")}/>`;
}

function fontXml(f: Font): string {
  return "<font>" +
    (f.bold ? "<b/>" : "") + (f.italic ? "<i/>" : "") + (f.strike ? "<strike/>" : "") +
    (f.underline ? (f.underline === "single" ? "<u/>" : `<u val="${f.underline}"/>`) : "") +
    (f.vertAlign ? `<vertAlign val="${f.vertAlign}"/>` : "") +
    `<sz val="${f.size}"/>` + colorXml("color", f.color) + `<name val="${ea(f.name)}"/>` +
    (f.family !== undefined ? `<family val="${f.family}"/>` : "") + (f.scheme ? `<scheme val="${f.scheme}"/>` : "") +
    "</font>";
}

function fillXml(f: Fill): string {
  if (f.pattern === "none" && !f.fg) return '<fill><patternFill patternType="none"/></fill>';
  return `<fill><patternFill patternType="${f.pattern}">${colorXml("fgColor", f.fg)}${colorXml("bgColor", f.bg)}</patternFill></fill>`;
}

function edgeXml(tag: string, e: BorderEdge | undefined): string {
  if (!e) return `<${tag}/>`;
  return `<${tag} style="${e.style}">${colorXml("color", e.color)}</${tag}>`;
}

function borderXml(b: Border): string {
  const a = (b.diagonalUp ? ' diagonalUp="1"' : "") + (b.diagonalDown ? ' diagonalDown="1"' : "");
  return `<border${a}>${edgeXml("left", b.left)}${edgeXml("right", b.right)}${edgeXml("top", b.top)}${edgeXml("bottom", b.bottom)}${edgeXml("diagonal", b.diagonal)}</border>`;
}

function stylesXml(wb: Workbook): string {
  const fonts: string[] = [], fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'], borders: string[] = [];
  const fontIdx = new Map<string, number>(), fillIdx = new Map<string, number>([[fills[0], 0], [fills[1], 1]]), borderIdx = new Map<string, number>();
  const intern = (list: string[], map: Map<string, number>, x: string) => {
    let i = map.get(x);
    if (i === undefined) { i = list.length; list.push(x); map.set(x, i); }
    return i;
  };
  const builtinIds = new Map<string, number>();
  for (const [id, code] of Object.entries(BUILTIN_FORMATS)) if (!builtinIds.has(code)) builtinIds.set(code, Number(id));
  const customFmts = new Map<string, number>();
  let nextFmt = 164;
  const xfs: string[] = [];
  const all = wb.styles.all() as Style[];
  // Ensure the default font/border are index 0
  intern(fonts, fontIdx, fontXml(all[0].font));
  intern(borders, borderIdx, borderXml({}));
  for (const s of all) {
    const fo = intern(fonts, fontIdx, fontXml(s.font));
    const fi = intern(fills, fillIdx, fillXml(s.fill));
    const bo = intern(borders, borderIdx, borderXml(s.border));
    let nf = builtinIds.get(s.numFmt);
    if (nf === undefined) {
      nf = customFmts.get(s.numFmt);
      if (nf === undefined) { nf = nextFmt++; customFmts.set(s.numFmt, nf); }
    }
    const al = s.alignment;
    const alAttrs = [
      al.horizontal ? `horizontal="${al.horizontal}"` : "", al.vertical ? `vertical="${al.vertical}"` : "",
      al.wrapText ? 'wrapText="1"' : "", al.shrinkToFit ? 'shrinkToFit="1"' : "",
      al.indent ? `indent="${al.indent}"` : "", al.textRotation ? `textRotation="${al.textRotation}"` : "",
    ].filter(Boolean).join(" ");
    const prot = !s.locked || s.hidden ? `<protection${s.locked ? "" : ' locked="0"'}${s.hidden ? ' hidden="1"' : ""}/>` : "";
    xfs.push(
      `<xf numFmtId="${nf}" fontId="${fo}" fillId="${fi}" borderId="${bo}" xfId="0"` +
      (nf ? ' applyNumberFormat="1"' : "") + (fo ? ' applyFont="1"' : "") + (fi ? ' applyFill="1"' : "") + (bo ? ' applyBorder="1"' : "") +
      (alAttrs ? ' applyAlignment="1"' : "") + (prot ? ' applyProtection="1"' : "") +
      (alAttrs || prot ? `>${alAttrs ? `<alignment ${alAttrs}/>` : ""}${prot}</xf>` : "/>"),
    );
  }
  const numFmts = [...customFmts].map(([code, id]) => `<numFmt numFmtId="${id}" formatCode="${ea(code)}"/>`).join("");
  const colors = wb.indexedColors ? `<colors><indexedColors>${wb.indexedColors.map((c) => `<rgbColor rgb="FF${c}"/>`).join("")}</indexedColors></colors>` : "";
  return DECL + `<styleSheet xmlns="${NS_MAIN}">` +
    (customFmts.size ? `<numFmts count="${customFmts.size}">${numFmts}</numFmts>` : "") +
    `<fonts count="${fonts.length}">${fonts.join("")}</fonts>` +
    `<fills count="${fills.length}">${fills.join("")}</fills>` +
    `<borders count="${borders.length}">${borders.join("")}</borders>` +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    `<cellXfs count="${xfs.length}">${xfs.join("")}</cellXfs>` +
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
    (wb.rawDxfs ?? '<dxfs count="0"/>') + colors +
    "</styleSheet>";
}

// ---- worksheets ---------------------------------------------------------------

/** Schema order of CT_Worksheet children. */
const ORDER = [
  "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr", "sheetProtection", "protectedRanges",
  "scenarios", "autoFilter", "sortState", "dataConsolidate", "customSheetViews", "mergeCells", "phoneticPr", "conditionalFormatting",
  "dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks",
  "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing", "legacyDrawing", "legacyDrawingHF", "picture",
  "oleObjects", "controls", "webPublishItems", "tableParts", "extLst",
];

class SharedStrings {
  list: string[] = [];
  map = new Map<string, number>();
  count = 0;
  idx(s: string): number {
    this.count++;
    let i = this.map.get(s);
    if (i === undefined) { i = this.list.length; this.list.push(s); this.map.set(s, i); }
    return i;
  }
  xml(): string {
    return DECL + `<sst xmlns="${NS_MAIN}" count="${this.count}" uniqueCount="${this.list.length}">` +
      this.list.map((s) => `<si><t${/^\s|\s$|\n/.test(s) ? ' xml:space="preserve"' : ""}>${esc(s)}</t></si>`).join("") + "</sst>";
  }
}

function cellXml(row: number, col: number, c: Cell, sst: SharedStrings): string {
  const r = formatCell(row, col);
  const s = c.s ? ` s="${c.s}"` : "";
  const f = c.f && !c.f.startsWith("\u0000") ? (c.fa ? `<f t="array" ref="${c.fa}">${esc(toFileFormula(c.f))}</f>` : `<f>${esc(toFileFormula(c.f))}</f>`) : "";
  const v = c.v;
  if (v === undefined) return f ? `<c r="${r}"${s}>${f}</c>` : `<c r="${r}"${s}/>`;
  if (typeof v === "number") {
    if (!isFinite(v)) return `<c r="${r}"${s} t="e">${f}<v>#NUM!</v></c>`;
    return `<c r="${r}"${s}>${f}<v>${fmtNum(v)}</v></c>`;
  }
  if (typeof v === "boolean") return `<c r="${r}"${s} t="b">${f}<v>${v ? 1 : 0}</v></c>`;
  if (v instanceof CellError) return `<c r="${r}"${s} t="e">${f}<v>${esc(v.code)}</v></c>`;
  if (f) return `<c r="${r}"${s} t="str">${f}<v>${esc(v)}</v></c>`;
  return `<c r="${r}"${s} t="s"><v>${sst.idx(v)}</v></c>`;
}

function validationXml(v: DataValidation): string {
  const a = [
    v.type !== "any" ? `type="${v.type}"` : "", v.errorStyle && v.errorStyle !== "stop" ? `errorStyle="${v.errorStyle}"` : "",
    v.operator && v.operator !== "between" ? `operator="${v.operator}"` : "", v.allowBlank ? 'allowBlank="1"' : "",
    v.showDropDown ? 'showDropDown="1"' : "", v.showInputMessage ? 'showInputMessage="1"' : "", v.showErrorMessage ? 'showErrorMessage="1"' : "",
    v.errorTitle ? `errorTitle="${ea(v.errorTitle)}"` : "", v.error ? `error="${ea(v.error)}"` : "",
    v.promptTitle ? `promptTitle="${ea(v.promptTitle)}"` : "", v.prompt ? `prompt="${ea(v.prompt)}"` : "",
    `sqref="${v.ranges.map((r) => formatRange(r)).join(" ")}"`,
  ].filter(Boolean).join(" ");
  return `<dataValidation ${a}>${v.formula1 !== undefined ? `<formula1>${esc(v.formula1)}</formula1>` : ""}${v.formula2 !== undefined ? `<formula2>${esc(v.formula2)}</formula2>` : ""}</dataValidation>`;
}

function sheetXml(ws: Worksheet, index: number, active: boolean, sst: SharedStrings, drawingRelId?: string, vmlRelId?: string): string {
  const parts = new Map<string, string>(ws.preserved);
  // sheetPr
  const prAttrs = ws.codeName ? ` codeName="${ea(ws.codeName)}"` : "";
  const prKids = (ws.tabColor ? `<tabColor rgb="FF${ws.tabColor}"/>` : "") + (ws.pageSetup.fitToPage ? '<pageSetUpPr fitToPage="1"/>' : "");
  parts.set("sheetPr", prKids ? `<sheetPr${prAttrs}>${prKids}</sheetPr>` : prAttrs ? `<sheetPr${prAttrs}/>` : "");
  const used = ws.usedRange();
  parts.set("dimension", `<dimension ref="${used ? formatRange(used) : "A1"}"/>`);
  // sheetViews
  const v = ws.view;
  const vAttrs = [
    !v.showGridLines ? 'showGridLines="0"' : "", v.showHeaders === false ? 'showRowColHeaders="0"' : "", v.rightToLeft ? 'rightToLeft="1"' : "",
    active ? 'tabSelected="1"' : "", v.zoom !== 100 ? `zoomScale="${v.zoom}" zoomScaleNormal="${v.zoom}"` : "", 'workbookViewId="0"',
  ].filter(Boolean).join(" ");
  let pane = "";
  let sel = v.activeCell ? `<selection activeCell="${v.activeCell}" sqref="${v.selection ?? v.activeCell}"/>` : "";
  if (v.frozenRows || v.frozenCols) {
    const tl = formatCell(v.frozenRows + 1, v.frozenCols + 1);
    const ap = v.frozenRows && v.frozenCols ? "bottomRight" : v.frozenRows ? "bottomLeft" : "topRight";
    pane = `<pane${v.frozenCols ? ` xSplit="${v.frozenCols}"` : ""}${v.frozenRows ? ` ySplit="${v.frozenRows}"` : ""} topLeftCell="${tl}" activePane="${ap}" state="frozen"/>`;
    sel = `<selection pane="${ap}" activeCell="${v.activeCell ?? tl}" sqref="${v.selection ?? v.activeCell ?? tl}"/>`;
  }
  parts.set("sheetViews", `<sheetViews><sheetView ${vAttrs}>${pane}${sel}</sheetView></sheetViews>`);
  parts.set("sheetFormatPr", `<sheetFormatPr defaultRowHeight="${ws.defaultRowHeight}"${ws.defaultRowHeight !== 15 ? ' customHeight="1"' : ""} defaultColWidth="${ws.defaultColWidth}"/>`);
  // cols: merge consecutive identical entries
  const colKeys = [...ws.cols.keys()].sort((a, b) => a - b);
  const colXml: string[] = [];
  for (let i = 0; i < colKeys.length; ) {
    const c0 = colKeys[i];
    const info = ws.cols.get(c0)!;
    const sig = JSON.stringify(info);
    let j = i;
    while (j + 1 < colKeys.length && colKeys[j + 1] === colKeys[j] + 1 && JSON.stringify(ws.cols.get(colKeys[j + 1])) === sig) j++;
    const width = info.width ?? ws.defaultColWidth;
    colXml.push(`<col min="${c0}" max="${colKeys[j]}" width="${width}"${info.customWidth || info.width !== undefined ? ' customWidth="1"' : ""}${info.style ? ` style="${info.style}"` : ""}${info.hidden ? ' hidden="1"' : ""}${info.outline ? ` outlineLevel="${info.outline}"` : ""}/>`);
    i = j + 1;
  }
  parts.set("cols", colXml.length ? `<cols>${colXml.join("")}</cols>` : "");
  // sheetData
  const byRow = new Map<number, number[]>();
  for (const k of ws.cells.keys()) {
    const r = keyRow(k);
    let a = byRow.get(r);
    if (!a) byRow.set(r, (a = []));
    a.push(k);
  }
  for (const r of ws.rows.keys()) if (!byRow.has(r)) byRow.set(r, []);
  const rowsXml: string[] = [];
  for (const r of [...byRow.keys()].sort((a, b) => a - b)) {
    const info = ws.rows.get(r);
    const keys = byRow.get(r)!.sort((a, b) => a - b);
    const ra = [
      `r="${r}"`, info?.style !== undefined ? `s="${info.style}" customFormat="1"` : "",
      info?.height !== undefined ? `ht="${info.height}" customHeight="1"` : "", info?.hidden ? 'hidden="1"' : "",
      info?.outline ? `outlineLevel="${info.outline}"` : "",
    ].filter(Boolean).join(" ");
    const cellsXml = keys.map((k) => cellXml(r, keyCol(k), ws.cells.get(k)!, sst)).join("");
    rowsXml.push(cellsXml ? `<row ${ra}>${cellsXml}</row>` : `<row ${ra}/>`);
  }
  parts.set("sheetData", `<sheetData>${rowsXml.join("")}</sheetData>`);
  parts.set("autoFilter", ws.autoFilter ? `<autoFilter ref="${formatRange(ws.autoFilter)}"/>` : "");
  parts.set("mergeCells", ws.merges.length ? `<mergeCells count="${ws.merges.length}">${ws.merges.map((m) => `<mergeCell ref="${formatRange(m)}"/>`).join("")}</mergeCells>` : "");
  parts.set("dataValidations", ws.validations.length ? `<dataValidations count="${ws.validations.length}">${ws.validations.map(validationXml).join("")}</dataValidations>` : "");
  const ps = ws.pageSetup;
  const po = [ps.centerHorizontally ? 'horizontalCentered="1"' : "", ps.centerVertically ? 'verticalCentered="1"' : "", ps.printGridlines ? 'gridLines="1"' : ""].filter(Boolean).join(" ");
  parts.set("printOptions", po ? `<printOptions ${po}/>` : "");
  const m = ps.margins ?? { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 };
  parts.set("pageMargins", `<pageMargins left="${m.left}" right="${m.right}" top="${m.top}" bottom="${m.bottom}" header="${m.header}" footer="${m.footer}"/>`);
  const psa = [
    ps.paperSize ? `paperSize="${ps.paperSize}"` : "", ps.scale ? `scale="${ps.scale}"` : "",
    ps.fitToWidth !== undefined ? `fitToWidth="${ps.fitToWidth}"` : "", ps.fitToHeight !== undefined ? `fitToHeight="${ps.fitToHeight}"` : "",
    ps.orientation ? `orientation="${ps.orientation}"` : "",
  ].filter(Boolean).join(" ");
  parts.set("pageSetup", psa ? `<pageSetup ${psa}/>` : "");
  parts.set("headerFooter", ps.header || ps.footer ? `<headerFooter>${ps.header ? `<oddHeader>${esc(ps.header)}</oddHeader>` : ""}${ps.footer ? `<oddFooter>${esc(ps.footer)}</oddFooter>` : ""}</headerFooter>` : "");
  if (drawingRelId) parts.set("drawing", `<drawing r:id="${drawingRelId}"/>`);
  if (vmlRelId) parts.set("legacyDrawing", `<legacyDrawing r:id="${vmlRelId}"/>`);
  void index;
  const body = ORDER.map((k) => parts.get(k) ?? "").join("");
  return DECL + `<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_R}">${body}</worksheet>`;
}

// ---- notes (comments + their VML boxes) ----------------------------------------

function commentsXml(ws: Worksheet): string {
  const authors: string[] = [];
  const aid = (a: string) => { let i = authors.indexOf(a); if (i < 0) { i = authors.length; authors.push(a); } return i; };
  const list = [...ws.notes].sort((a, b) => a[0] - b[0]).map(([k, n]) => {
    const author = n.author ?? "";
    const runs = (author ? `<r><rPr><b/><sz val="9"/><rFont val="Tahoma"/></rPr><t xml:space="preserve">${xe(author)}:\n</t></r>` : "") +
      `<r><rPr><sz val="9"/><rFont val="Tahoma"/></rPr><t xml:space="preserve">${xe(n.text)}</t></r>`;
    return `<comment ref="${formatCell(keyRow(k), keyCol(k))}" authorId="${aid(author)}"><text>${runs}</text></comment>`;
  });
  if (!authors.length) authors.push("");
  return DECL + `<comments xmlns="${NS_MAIN}"><authors>${authors.map((a) => `<author>${xe(a)}</author>`).join("")}</authors><commentList>${list.join("")}</commentList></comments>`;
}

function vmlXml(ws: Worksheet): string {
  const shapes = [...ws.notes.keys()].map((k, i) => {
    const r = keyRow(k) - 1, c = keyCol(k) - 1;
    return `<v:shape id="_x0000_s${1025 + i}" type="#_x0000_t202" style="position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:${i + 1};visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">` +
      `<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>` +
      `<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${c + 1}, 15, ${r}, 2, ${c + 3}, 15, ${r + 4}, 16</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${r}</x:Row><x:Column>${c}</x:Column></x:ClientData></v:shape>`;
  });
  return `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">` +
    `<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>` +
    `<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>` +
    shapes.join("") + `</xml>`;
}

const xe = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

// ---- drawings (shapes and buttons) ----------------------------------------------

const EMU = 12700; // per point

function shapeXml(sh: Shape, macroPrefix: string): string {
  const geom = sh.kind === "button" ? "roundRect" : sh.kind;
  const solid = (hex: string) => `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;
  const fill = sh.kind === "button" ? solid(sh.fill ?? "F0F0F0") : sh.fill ? solid(sh.fill) : "<a:noFill/>";
  const line = sh.kind === "button" ? `<a:ln w="${9525}">${solid(sh.line ?? "A0A0A0")}</a:ln>` : sh.line ? `<a:ln w="${Math.round((sh.lineWeight ?? 0.75) * EMU)}">${solid(sh.line)}</a:ln>` : "<a:ln><a:noFill/></a:ln>";
  const anchor = sh.vAlign === "top" ? "t" : sh.vAlign === "bottom" ? "b" : "ctr";
  const algn = sh.hAlign === "left" ? "l" : sh.hAlign === "right" ? "r" : "ctr";
  const runPr = `<a:rPr lang="en-US" sz="${Math.round((sh.fontSize ?? (sh.kind === "button" ? 10 : 11)) * 100)}"${sh.fontBold ? ' b="1"' : ""}>${solid(sh.fontColor ?? "000000")}${sh.fontName ? `<a:latin typeface="${ea(sh.fontName)}"/>` : ""}</a:rPr>`;
  const paras = (sh.text ?? "").split(/\r\n|\r|\n/).map((t) => `<a:p><a:pPr algn="${algn}"/>${t ? `<a:r>${runPr}<a:t>${esc(t)}</a:t></a:r>` : `<a:endParaRPr lang="en-US"/>`}</a:p>`).join("");
  const macro = sh.macro ? ` macro="${ea(macroPrefix + sh.macro)}"` : ' macro=""';
  return `<xdr:absoluteAnchor><xdr:pos x="${Math.round(sh.left * EMU)}" y="${Math.round(sh.top * EMU)}"/><xdr:ext cx="${Math.round(sh.width * EMU)}" cy="${Math.round(sh.height * EMU)}"/>` +
    `<xdr:sp${macro} textlink=""><xdr:nvSpPr><xdr:cNvPr id="${sh.id + 1}" name="${ea(sh.name)}"${sh.visible === false ? ' hidden="1"' : ""}/><xdr:cNvSpPr/></xdr:nvSpPr>` +
    `<xdr:spPr><a:xfrm><a:off x="${Math.round(sh.left * EMU)}" y="${Math.round(sh.top * EMU)}"/><a:ext cx="${Math.round(sh.width * EMU)}" cy="${Math.round(sh.height * EMU)}"/></a:xfrm><a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom>${fill}${line}</xdr:spPr>` +
    `<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" wrap="square" lIns="36000" tIns="18000" rIns="36000" bIns="18000" rtlCol="0" anchor="${anchor}"/><a:lstStyle/>${paras || "<a:p/>"}</xdr:txBody></xdr:sp><xdr:clientData/></xdr:absoluteAnchor>`;
}

function drawingXml(shapes: Shape[], macroPrefix: string): string {
  return DECL + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
    shapes.map((s) => shapeXml(s, macroPrefix)).join("") + "</xdr:wsDr>";
}

// ---- workbook -----------------------------------------------------------------

function workbookXml(wb: Workbook, sheetRelIds: string[]): string {
  const sheets = wb.sheets.map((ws, i) => `<sheet name="${ea(ws.name)}" sheetId="${i + 1}"${ws.state !== "visible" ? ` state="${ws.state}"` : ""} r:id="${sheetRelIds[i]}"/>`).join("");
  const names = [...wb.names];
  // Print titles from page setup
  wb.sheets.forEach((ws, i) => {
    const ps = ws.pageSetup;
    const refs = [ps.printTitleCols, ps.printTitleRows].filter(Boolean).map((r) => `${quoteSheet(ws.name)}!${r}`);
    const existing = names.findIndex((n) => n.name === "_xlnm.Print_Titles" && n.localSheet === i);
    if (refs.length) {
      const dn = { name: "_xlnm.Print_Titles", ref: refs.join(","), localSheet: i };
      if (existing >= 0) names[existing] = dn; else names.push(dn);
    } else if (existing >= 0) names.splice(existing, 1);
  });
  names.sort((a, b) => a.name.toLowerCase() < b.name.toLowerCase() ? -1 : a.name.toLowerCase() > b.name.toLowerCase() ? 1 : (a.localSheet ?? -1) - (b.localSheet ?? -1));
  const dn = names.map((n) => `<definedName name="${ea(n.name)}"${n.localSheet !== undefined ? ` localSheetId="${n.localSheet}"` : ""}${n.hidden ? ' hidden="1"' : ""}${n.comment ? ` comment="${ea(n.comment)}"` : ""}>${esc(n.ref)}</definedName>`).join("");
  const firstVisible = Math.max(0, wb.sheets.findIndex((s) => s.state === "visible"));
  const active = wb.sheets[wb.activeSheet]?.state === "visible" ? wb.activeSheet : firstVisible;
  return DECL + `<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_R}">` +
    `<workbookPr${wb.codeName ? ` codeName="${ea(wb.codeName)}"` : ""}${wb.date1904 ? ' date1904="1"' : ""}/>` +
    `<bookViews><workbookView activeTab="${active}" firstSheet="0"/></bookViews>` +
    `<sheets>${sheets}</sheets>` + (dn ? `<definedNames>${dn}</definedNames>` : "") +
    '<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>';
}

export interface WriteOptions {
  /** Write as macro-enabled (.xlsm). Defaults to true when the workbook has a VBA project. */
  macroEnabled?: boolean;
}

/** Serialize a Workbook to .xlsx/.xlsm bytes. Parts we don't model are copied from the source file. */
export function writeXlsx(wb: Workbook, opts: WriteOptions = {}): Uint8Array {
  const macro = opts.macroEnabled ?? !!wb.vbaProject;
  const pkg = wb.source ? OpcPackage.load(wb.source.save()) : newPackage();
  const main = wb.source ? pkg.mainPartPath() : "xl/workbook.xml";
  const dir = main.slice(0, main.lastIndexOf("/") + 1);

  // Remove parts we regenerate: worksheets (+rels), sharedStrings, calcChain, our old drawings.
  const oldRels = pkg.getRels(main);
  const keepTargets = new Set<string>();
  for (const ws of wb.sheets) for (const r of ws.preservedRels) if (!r.external) keepTargets.add(r.target);
  for (const r of oldRels) {
    const target = pkg.resolveTarget(main, r.target);
    if (r.type === REL_WORKSHEET) {
      for (const sr of pkg.getRels(target)) {
        const t = pkg.resolveTarget(target, sr.target);
        if (!sr.external && (sr.type === REL_DRAWING || sr.type === REL_COMMENTS || sr.type === REL_VML) && !keepTargets.has(t)) { pkg.delete(t); pkg.delete(t.replace(/([^/]+)$/, "_rels/$1.rels")); }
      }
      pkg.delete(target);
      pkg.delete(target.replace(/([^/]+)$/, "_rels/$1.rels"));
    }
    if (r.type === REL_SST || r.type.endsWith("/calcChain")) pkg.delete(target);
  }
  const ctText = pkg.getText("[Content_Types].xml")!;
  pkg.setText("[Content_Types].xml", ctText.replace(/<Override[^>]*PartName="\/[^"]*(worksheets\/[^"]+|sharedStrings\.xml|calcChain\.xml)"[^>]*\/>/g, ""));

  // Workbook relationships: keep non-sheet ones, then add sheets, styles, sst
  const rels: { id: string; type: string; target: string }[] = oldRels
    .filter((r) => r.type !== REL_WORKSHEET && r.type !== REL_SST && !r.type.endsWith("/calcChain") && !(r.type === REL_VBA && !macro))
    .map((r) => ({ id: r.id, type: r.type, target: r.target }));
  let n = 1;
  const usedIds = new Set(rels.map((r) => r.id));
  const newId = () => { while (usedIds.has(`rId${n}`)) n++; usedIds.add(`rId${n}`); return `rId${n}`; };

  const sst = new SharedStrings();
  const sheetRelIds: string[] = [];
  let drawingNo = 1;
  while (pkg.has(`${dir}drawings/drawing${drawingNo}.xml`)) drawingNo++;
  const macroPrefix = "";
  wb.sheets.forEach((ws, i) => {
    const path = `${dir}worksheets/sheet${i + 1}.xml`;
    const sheetRels: { id: string; type: string; target: string; external: boolean }[] = ws.preservedRels.map((r) => ({
      ...r, target: r.external ? r.target : relative(path, r.target),
    }));
    let drawingRelId: string | undefined;
    if (ws.shapes.length && !ws.preserved.has("drawing")) {
      const dPath = `${dir}drawings/drawing${drawingNo++}.xml`;
      pkg.setText(dPath, drawingXml(ws.shapes, macroPrefix));
      pkg.setOverride(dPath, CT_DRAWING);
      const ids = new Set(sheetRels.map((r) => r.id));
      let k = 1;
      while (ids.has(`rId${k}`)) k++;
      drawingRelId = `rId${k}`;
      sheetRels.push({ id: drawingRelId, type: REL_DRAWING, target: relative(path, dPath), external: false });
    }
    let vmlRelId: string | undefined;
    if (ws.notes.size) {
      const n = i + 1;
      const cPath = `${dir}comments${n}.xml`, vPath = `${dir}drawings/vmlDrawing${n}.vml`;
      pkg.setText(cPath, commentsXml(ws));
      pkg.setOverride(cPath, CT_COMMENTS);
      pkg.setText(vPath, vmlXml(ws));
      pkg.ensureDefault("vml", CT_VML);
      const ids = new Set(sheetRels.map((r) => r.id));
      let k = 1;
      const next = () => { while (ids.has(`rId${k}`)) k++; ids.add(`rId${k}`); return `rId${k}`; };
      vmlRelId = next();
      sheetRels.push({ id: vmlRelId, type: REL_VML, target: relative(path, vPath), external: false });
      sheetRels.push({ id: next(), type: REL_COMMENTS, target: relative(path, cPath), external: false });
    }
    pkg.setText(path, sheetXml(ws, i, i === wb.activeSheet, sst, drawingRelId, vmlRelId));
    pkg.setOverride(path, CT_SHEET);
    if (sheetRels.length) {
      const relsPath = path.replace(/([^/]+)$/, "_rels/$1.rels");
      pkg.setText(relsPath, DECL + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheetRels.map((r) => `<Relationship Id="${r.id}" Type="${r.type}" Target="${ea(r.target)}"${r.external ? ' TargetMode="External"' : ""}/>`).join("")}</Relationships>`);
    }
    const id = newId();
    sheetRelIds.push(id);
    rels.push({ id, type: REL_WORKSHEET, target: `worksheets/sheet${i + 1}.xml` });
  });

  // Styles
  let stylesRel = rels.find((r) => r.type === REL_STYLES);
  if (!stylesRel) { stylesRel = { id: newId(), type: REL_STYLES, target: "styles.xml" }; rels.push(stylesRel); }
  const stylesPath = pkg.resolveTarget(main, stylesRel.target);
  pkg.setText(stylesPath, stylesXml(wb));
  pkg.setOverride(stylesPath, CT_STYLES);
  // Shared strings (written after sheets so it's complete)
  if (sst.list.length) {
    rels.push({ id: newId(), type: REL_SST, target: "sharedStrings.xml" });
    pkg.setText(`${dir}sharedStrings.xml`, sst.xml());
    pkg.setOverride(`${dir}sharedStrings.xml`, CT_SST);
  }
  // VBA
  if (macro && wb.vbaProject) {
    let vr = rels.find((r) => r.type === REL_VBA);
    if (!vr) { vr = { id: newId(), type: REL_VBA, target: "vbaProject.bin" }; rels.push(vr); }
    pkg.setBytes(pkg.resolveTarget(main, vr.target), wb.vbaProject);
    pkg.ensureDefault("bin", CT_VBA);
  } else {
    const vr = oldRels.find((r) => r.type === REL_VBA);
    if (vr) pkg.delete(pkg.resolveTarget(main, vr.target));
  }
  pkg.setOverride(main, macro ? CT_MAIN_XLSM : CT_MAIN_XLSX);
  pkg.setText(main.replace(/([^/]+)$/, "_rels/$1.rels"), DECL + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.map((r) => `<Relationship Id="${r.id}" Type="${r.type}" Target="${ea(r.target)}"/>`).join("")}</Relationships>`);
  pkg.setText(main, workbookXml(wb, sheetRelIds));
  return pkg.save();
}

/** Relative path from a part to another part (both package-absolute without leading slash). */
function relative(from: string, to: string): string {
  const a = from.split("/").slice(0, -1);
  const b = to.split("/");
  let i = 0;
  while (i < a.length && i < b.length - 1 && a[i] === b[i]) i++;
  return [...a.slice(i).map(() => ".."), ...b.slice(i)].join("/");
}

function newPackage(): OpcPackage {
  const files: Record<string, string> = {
    "[Content_Types].xml": `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${CT_MAIN_XLSX}"/></Types>`,
    "_rels/.rels": `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL_BASE}officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    "xl/workbook.xml": `${DECL}<workbook xmlns="${NS_MAIN}"/>`,
  };
  return OpcPackage.load(zipSync(Object.fromEntries(Object.entries(files).map(([k, v]) => [k, strToU8(v)]))));
}
