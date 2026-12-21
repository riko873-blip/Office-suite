// A blank 16:9 presentation built from scratch (our own theme, no Microsoft template).
import { zipSync, strToU8 } from "fflate";

const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const P = "http://schemas.openxmlformats.org/presentationml/2006/main";
const PR = "http://schemas.openxmlformats.org/package/2006/relationships";
const RT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const CTP = "application/vnd.openxmlformats-officedocument";
const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const NSDECL = `xmlns:a="${A}" xmlns:r="${R}" xmlns:p="${P}"`;

const W = 12192000, H = 6858000;

function rels(list: [string, string][]) {
  return DECL + `<Relationships xmlns="${PR}">` + list.map(([type, target], i) => `<Relationship Id="rId${i + 1}" Type="${RT}/${type}" Target="${target}"/>`).join("") + "</Relationships>";
}

function xfrm(x: number, y: number, w: number, h: number) {
  return `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm>`;
}

function ph(id: number, name: string, type: string | null, idx: number | null, box: [number, number, number, number] | null, text: string, extra = "", bodyPr = "<a:bodyPr/>") {
  const attrs = (type ? ` type="${type}"` : "") + (idx != null ? ` idx="${idx}"` : "") + (type === "dt" || type === "ftr" || type === "sldNum" ? ' sz="quarter"' : "");
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph${attrs}/></p:nvPr></p:nvSpPr>` +
    `<p:spPr>${box ? xfrm(...box) : ""}${extra}</p:spPr><p:txBody>${bodyPr}<a:lstStyle/>${text}</p:txBody></p:sp>`;
}

const para = (t: string, lvl = 0) => `<a:p>${lvl ? `<a:pPr lvl="${lvl}"/>` : ""}<a:r><a:rPr lang="en-US"/><a:t>${t}</a:t></a:r></a:p>`;
const emptyPara = '<a:p><a:endParaRPr lang="en-US"/></a:p>';
const grpHeader = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';

const TITLE_BOX: [number, number, number, number] = [838200, 365125, 10515600, 1325563];
const BODY_BOX: [number, number, number, number] = [838200, 1825625, 10515600, 4351338];

function lvl(n: number, sizeHundredths: number, marL: number, bullet: boolean) {
  return `<a:lvl${n}pPr marL="${marL}" indent="${bullet ? -228600 : 0}" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPts val="${n === 1 ? 1000 : 500}"/></a:spcBef>${bullet ? '<a:buFont typeface="Arial"/><a:buChar char="&#8226;"/>' : "<a:buNone/>"}<a:defRPr sz="${sizeHundredths}" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl${n}pPr>`;
}

const theme = DECL + `<a:theme xmlns:a="${A}" name="Office Suite"><a:themeElements>` +
  `<a:clrScheme name="Office Suite"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="1F2A44"/></a:dk2><a:lt2><a:srgbClr val="E8E8E8"/></a:lt2>` +
  `<a:accent1><a:srgbClr val="2F6DB5"/></a:accent1><a:accent2><a:srgbClr val="D9732B"/></a:accent2><a:accent3><a:srgbClr val="8C8C8C"/></a:accent3><a:accent4><a:srgbClr val="E6B422"/></a:accent4><a:accent5><a:srgbClr val="4A9BD6"/></a:accent5><a:accent6><a:srgbClr val="5FA349"/></a:accent6><a:hlink><a:srgbClr val="1F5FBF"/></a:hlink><a:folHlink><a:srgbClr val="7B4F9E"/></a:folHlink></a:clrScheme>` +
  `<a:fontScheme name="Office Suite"><a:majorFont><a:latin typeface="Segoe UI Semibold"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Segoe UI"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>` +
  `<a:fmtScheme name="Office Suite"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:tint val="70000"/></a:schemeClr></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:shade val="80000"/></a:schemeClr></a:solidFill></a:fillStyleLst>` +
  `<a:lnStyleLst><a:ln w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln><a:ln w="12700" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln><a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln></a:lnStyleLst>` +
  `<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>` +
  `<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:tint val="95000"/></a:schemeClr></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:shade val="90000"/></a:schemeClr></a:solidFill></a:bgFillStyleLst></a:fmtScheme>` +
  `</a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`;

const footerPhs = (start: number) =>
  ph(start, "Date Placeholder", "dt", 10, [838200, 6356350, 2743200, 365125], emptyPara) +
  ph(start + 1, "Footer Placeholder", "ftr", 11, [4038600, 6356350, 4114800, 365125], emptyPara) +
  ph(start + 2, "Slide Number Placeholder", "sldNum", 12, [8610600, 6356350, 2743200, 365125], `<a:p><a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr lang="en-US"/><a:t>&lt;#&gt;</a:t></a:fld><a:endParaRPr lang="en-US"/></a:p>`);

const LAYOUTS = ["Title Slide", "Title and Content", "Title Only", "Blank"];

const master = DECL + `<p:sldMaster ${NSDECL}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>${grpHeader}` +
  ph(2, "Title Placeholder", "title", null, TITLE_BOX, para("Click to edit Master title style"), "", '<a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0" anchor="ctr"><a:normAutofit/></a:bodyPr>') +
  ph(3, "Text Placeholder", "body", 1, BODY_BOX, para("Click to edit Master text styles") + para("Second level", 1) + para("Third level", 2) + para("Fourth level", 3) + para("Fifth level", 4), "", '<a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0"><a:normAutofit/></a:bodyPr>') +
  footerPhs(4) +
  `</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>` +
  `<p:sldLayoutIdLst>${LAYOUTS.map((_, i) => `<p:sldLayoutId id="${2147483649 + i}" r:id="rId${i + 1}"/>`).join("")}</p:sldLayoutIdLst>` +
  `<p:txStyles><p:titleStyle><a:lvl1pPr algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPct val="0"/></a:spcBef><a:buNone/><a:defRPr sz="4400" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mj-lt"/><a:ea typeface="+mj-ea"/><a:cs typeface="+mj-cs"/></a:defRPr></a:lvl1pPr></p:titleStyle>` +
  `<p:bodyStyle>${lvl(1, 2800, 228600, true)}${lvl(2, 2400, 685800, true)}${lvl(3, 2000, 1143000, true)}${lvl(4, 1800, 1600200, true)}${lvl(5, 1800, 2057400, true)}</p:bodyStyle>` +
  `<p:otherStyle><a:defPPr><a:defRPr lang="en-US"/></a:defPPr>${lvl(1, 1800, 0, false)}</p:otherStyle></p:txStyles></p:sldMaster>`;

function layout(name: string, type: string, shapes: string) {
  return DECL + `<p:sldLayout ${NSDECL} type="${type}" preserve="1"><p:cSld name="${name}"><p:spTree>${grpHeader}${shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`;
}

const layouts = [
  layout("Title Slide", "title",
    ph(2, "Title 1", "ctrTitle", null, [1524000, 1122363, 9144000, 2387600], emptyPara, "", '<a:bodyPr anchor="b"/>').replace("<a:lstStyle/>", '<a:lstStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="6000"/></a:lvl1pPr></a:lstStyle>') +
    ph(3, "Subtitle 2", "subTitle", 1, [1524000, 3602038, 9144000, 1655762], emptyPara).replace("<a:lstStyle/>", '<a:lstStyle><a:lvl1pPr marL="0" indent="0" algn="ctr"><a:buNone/><a:defRPr sz="2400"/></a:lvl1pPr></a:lstStyle>') +
    footerPhs(4)),
  layout("Title and Content", "obj", ph(2, "Title 1", "title", null, null, emptyPara) + ph(3, "Content Placeholder 2", null, 1, null, emptyPara) + footerPhs(4)),
  layout("Title Only", "titleOnly", ph(2, "Title 1", "title", null, null, emptyPara) + footerPhs(3)),
  layout("Blank", "blank", footerPhs(2)),
];

const slide1 = DECL + `<p:sld ${NSDECL}><p:cSld><p:spTree>${grpHeader}` +
  `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="ctrTitle"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${emptyPara}</p:txBody></p:sp>` +
  `<p:sp><p:nvSpPr><p:cNvPr id="3" name="Subtitle 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="subTitle" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${emptyPara}</p:txBody></p:sp>` +
  `</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;

const presentation = DECL + `<p:presentation ${NSDECL} saveSubsetFonts="1"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>` +
  `<p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst><p:sldSz cx="${W}" cy="${H}"/><p:notesSz cx="6858000" cy="9144000"/>` +
  `<p:defaultTextStyle><a:defPPr><a:defRPr lang="en-US"/></a:defPPr>${[1, 2, 3, 4, 5, 6, 7, 8, 9].map((n) => `<a:lvl${n}pPr marL="${(n - 1) * 457200}" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl${n}pPr>`).join("")}</p:defaultTextStyle></p:presentation>`;

const contentTypes = DECL + `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
  `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>` +
  `<Override PartName="/ppt/presentation.xml" ContentType="${CTP}.presentationml.presentation.main+xml"/>` +
  `<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="${CTP}.presentationml.slideMaster+xml"/>` +
  layouts.map((_, i) => `<Override PartName="/ppt/slideLayouts/slideLayout${i + 1}.xml" ContentType="${CTP}.presentationml.slideLayout+xml"/>`).join("") +
  `<Override PartName="/ppt/slides/slide1.xml" ContentType="${CTP}.presentationml.slide+xml"/>` +
  `<Override PartName="/ppt/theme/theme1.xml" ContentType="${CTP}.theme+xml"/>` +
  `<Override PartName="/ppt/presProps.xml" ContentType="${CTP}.presentationml.presProps+xml"/>` +
  `<Override PartName="/ppt/viewProps.xml" ContentType="${CTP}.presentationml.viewProps+xml"/>` +
  `<Override PartName="/ppt/tableStyles.xml" ContentType="${CTP}.presentationml.tableStyles+xml"/>` +
  `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>` +
  `<Override PartName="/docProps/app.xml" ContentType="${CTP}.extended-properties+xml"/></Types>`;

export function blankPresentation(): Uint8Array {
  const now = new Date().toISOString().replace(/\.\d+Z$/, "Z");
  const files: Record<string, string> = {
    "[Content_Types].xml": contentTypes,
    "_rels/.rels": DECL + `<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${RT}/officeDocument" Target="ppt/presentation.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="${RT}/extended-properties" Target="docProps/app.xml"/></Relationships>`,
    "docProps/core.xml": DECL + `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>Presentation</dc:title><dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`,
    "docProps/app.xml": DECL + `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Office Suite Slides</Application><Slides>1</Slides></Properties>`,
    "ppt/presentation.xml": presentation,
    "ppt/_rels/presentation.xml.rels": rels([["slideMaster", "slideMasters/slideMaster1.xml"], ["slide", "slides/slide1.xml"], ["theme", "theme/theme1.xml"], ["presProps", "presProps.xml"], ["viewProps", "viewProps.xml"], ["tableStyles", "tableStyles.xml"]]),
    "ppt/presProps.xml": DECL + `<p:presentationPr ${NSDECL}/>`,
    "ppt/viewProps.xml": DECL + `<p:viewPr ${NSDECL}><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr><p:gridSpacing cx="76200" cy="76200"/></p:viewPr>`,
    "ppt/tableStyles.xml": DECL + `<a:tblStyleLst xmlns:a="${A}" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`,
    "ppt/theme/theme1.xml": theme,
    "ppt/slideMasters/slideMaster1.xml": master,
    "ppt/slideMasters/_rels/slideMaster1.xml.rels": rels([...layouts.map((_, i) => ["slideLayout", `../slideLayouts/slideLayout${i + 1}.xml`] as [string, string]), ["theme", "../theme/theme1.xml"]]),
    "ppt/slides/slide1.xml": slide1,
    "ppt/slides/_rels/slide1.xml.rels": rels([["slideLayout", "../slideLayouts/slideLayout1.xml"]]),
  };
  layouts.forEach((l, i) => {
    files[`ppt/slideLayouts/slideLayout${i + 1}.xml`] = l;
    files[`ppt/slideLayouts/_rels/slideLayout${i + 1}.xml.rels`] = rels([["slideMaster", "../slideMasters/slideMaster1.xml"]]);
  });
  const z: Record<string, Uint8Array> = {};
  z["[Content_Types].xml"] = strToU8(files["[Content_Types].xml"]);
  for (const [k, v] of Object.entries(files)) if (k !== "[Content_Types].xml") z[k] = strToU8(v);
  return zipSync(z, { level: 6 });
}
