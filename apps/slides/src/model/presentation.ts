import { OpcPackage } from "./opc";
import { NS, REL, child, children, path, attr, attrNum, rAttr, type XElement, type XDocument } from "./xml";

export const EMU_PER_PT = 12700;
export const EMU_PER_INCH = 914400;

export const CT = {
  slide: "application/vnd.openxmlformats-officedocument.presentationml.slide+xml",
  presentationMain: "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
  macroPresentationMain: "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml",
};

export interface SlideRef {
  /** p:sldId/@id, stable for the life of the slide */
  id: number;
  rId: string;
  part: string;
}

export interface Theme {
  part: string;
  name: string;
  scheme: Record<string, string>;
  majorFont: string;
  minorFont: string;
  fillStyles: XElement[];
  lineStyles: XElement[];
  bgFillStyles: XElement[];
}

export interface MasterInfo {
  part: string;
  theme: Theme;
  clrMap: Record<string, string>;
}

/** A loaded .pptx/.pptm. Owns the package and gives typed access to its parts. */
export class PptxDocument {
  readonly presPart: string;
  private themeCache = new Map<string, Theme>();

  private constructor(readonly pkg: OpcPackage) {
    const main = pkg.relsByType("/", REL.officeDocument)[0];
    if (!main) throw new Error("This file is not a PowerPoint presentation (no main document part).");
    this.presPart = main.target;
    if (!pkg.getXml(this.presPart)) throw new Error("This file is not a PowerPoint presentation.");
  }

  static async load(data: Uint8Array | ArrayBuffer): Promise<PptxDocument> {
    let pkg: OpcPackage;
    try {
      pkg = await OpcPackage.load(data);
    } catch {
      throw new Error("This file could not be read. It may be damaged, or it may be an old .ppt file (only .pptx and .pptm are supported).");
    }
    return new PptxDocument(pkg);
  }

  get presXml(): XDocument {
    return this.pkg.getXml(this.presPart)!;
  }

  get isMacroEnabled(): boolean {
    return this.pkg.contentType(this.presPart) === CT.macroPresentationMain;
  }

  get hasVbaProject(): boolean {
    return this.pkg.partNames().some((p) => /vbaProject\.bin$/i.test(p));
  }

  get slideSize(): { cx: number; cy: number } {
    const sz = path(this.presXml.documentElement, "p:sldSz");
    return { cx: attrNum(sz, "cx") ?? 12192000, cy: attrNum(sz, "cy") ?? 6858000 };
  }

  get slides(): SlideRef[] {
    const lst = path(this.presXml.documentElement, "p:sldIdLst");
    return children(lst, NS.p, "sldId").map((s) => {
      const rId = rAttr(s, "id") ?? "";
      const rel = this.pkg.rel(this.presPart, rId);
      return { id: attrNum(s, "id") ?? 0, rId, part: rel?.target ?? "" };
    });
  }

  slideXml(part: string): XElement {
    return this.pkg.getXml(part)!.documentElement;
  }

  layoutOf(slidePart: string): string | null {
    return this.pkg.relsByType(slidePart, REL.slideLayout)[0]?.target ?? null;
  }

  masterOf(layoutPart: string): string | null {
    return this.pkg.relsByType(layoutPart, REL.slideMaster)[0]?.target ?? null;
  }

  notesOf(slidePart: string): string | null {
    return this.pkg.relsByType(slidePart, REL.notesSlide)[0]?.target ?? null;
  }

  masters(): string[] {
    return this.pkg.relsByType(this.presPart, REL.slideMaster).map((r) => r.target);
  }

  layoutsOfMaster(masterPart: string): string[] {
    const master = this.slideXml(masterPart);
    const lst = path(master, "p:sldLayoutIdLst");
    return children(lst, NS.p, "sldLayoutId")
      .map((l) => this.pkg.rel(masterPart, rAttr(l, "id") ?? "")?.target)
      .filter((x): x is string => !!x);
  }

  layoutName(layoutPart: string): string {
    return attr(path(this.slideXml(layoutPart), "p:cSld"), "name") ?? "Layout";
  }

  theme(masterPart: string): Theme {
    const themePart = this.pkg.relsByType(masterPart, REL.theme)[0]?.target ?? "";
    let t = this.themeCache.get(themePart);
    if (t) return t;
    t = parseTheme(themePart, this.pkg.getXml(themePart)?.documentElement ?? null);
    this.themeCache.set(themePart, t);
    return t;
  }

  masterInfo(masterPart: string): MasterInfo {
    const master = this.slideXml(masterPart);
    return { part: masterPart, theme: this.theme(masterPart), clrMap: readClrMap(child(master, NS.p, "clrMap")) };
  }

  /** Parts that edits to a slide may touch, for undo snapshots. */
  structuralParts(): string[] {
    return [this.presPart, relsOf(this.presPart), "/[Content_Types].xml"];
  }
}

export function relsOf(part: string) {
  const i = part.lastIndexOf("/");
  return part.substring(0, i) + "/_rels/" + part.substring(i + 1) + ".rels";
}

function readClrMap(el: XElement | null): Record<string, string> {
  const m: Record<string, string> = { bg1: "lt1", tx1: "dk1", bg2: "lt2", tx2: "dk2" };
  if (!el) return m;
  for (let i = 0; i < el.attributes.length; i++) {
    const a = el.attributes[i];
    m[a.localName ?? a.name] = a.value;
  }
  return m;
}

export function readClrMapOverride(el: XElement | null): Record<string, string> | null {
  const o = path(el, "p:clrMapOvr", "a:overrideClrMapping");
  return o ? readClrMap(o) : null;
}

function parseTheme(part: string, root: XElement | null): Theme {
  const elements = path(root, "a:themeElements");
  const clr = path(elements, "a:clrScheme");
  const scheme: Record<string, string> = {};
  for (const c of children(clr, NS.a)) {
    const v = children(c, NS.a)[0];
    if (!v) continue;
    scheme[c.localName!] = v.localName === "sysClr" ? attr(v, "lastClr") ?? (attr(v, "val") === "window" ? "FFFFFF" : "000000") : attr(v, "val") ?? "000000";
  }
  const fonts = path(elements, "a:fontScheme");
  const fmt = path(elements, "a:fmtScheme");
  return {
    part,
    name: attr(root, "name") ?? "Theme",
    scheme: {
      dk1: "000000", lt1: "FFFFFF", dk2: "44546A", lt2: "E7E6E6", accent1: "4472C4", accent2: "ED7D31", accent3: "A5A5A5",
      accent4: "FFC000", accent5: "5B9BD5", accent6: "70AD47", hlink: "0563C1", folHlink: "954F72",
      ...scheme,
    },
    majorFont: attr(path(fonts, "a:majorFont", "a:latin"), "typeface") ?? "Calibri Light",
    minorFont: attr(path(fonts, "a:minorFont", "a:latin"), "typeface") ?? "Calibri",
    fillStyles: children(path(fmt, "a:fillStyleLst"), NS.a),
    lineStyles: children(path(fmt, "a:lnStyleLst"), NS.a),
    bgFillStyles: children(path(fmt, "a:bgFillStyleLst"), NS.a),
  };
}
