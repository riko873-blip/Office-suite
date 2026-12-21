import { OpcPackage as BasePackage } from "@office/ooxml";
import { NS, parseXml, serializeXml, children, attr, type XDocument } from "./xml";

// PresentationML view over the shared @office/ooxml package. The shared package
// stores raw part bytes (so untouched parts round-trip byte for byte); here we
// add a parsed-DOM cache with dirty tracking, and flush only edited parts on save.
// Part names here are absolute ("/ppt/slides/slide1.xml"); the base uses "ppt/...".

export interface Relationship {
  id: string;
  type: string;
  /** Absolute part name (e.g. /ppt/slides/slide1.xml) for internal targets, raw target for external. */
  target: string;
  external: boolean;
}

export function resolvePartName(sourcePart: string, target: string): string {
  if (target.startsWith("/")) return normalize(target);
  const base = sourcePart.substring(0, sourcePart.lastIndexOf("/") + 1);
  return normalize(base + target);
}

function normalize(p: string): string {
  const out: string[] = [];
  for (const seg of p.split("/")) {
    if (seg === "" || seg === ".") continue;
    if (seg === "..") out.pop();
    else out.push(seg);
  }
  return "/" + out.join("/");
}

export function relsPartFor(partName: string): string {
  const i = partName.lastIndexOf("/");
  return partName.substring(0, i) + "/_rels/" + partName.substring(i + 1) + ".rels";
}

/** Relative target from sourcePart's folder to targetPart. */
export function relativeTarget(sourcePart: string, targetPart: string): string {
  const from = sourcePart.split("/").slice(1, -1);
  const to = targetPart.split("/").slice(1);
  let i = 0;
  while (i < from.length && i < to.length - 1 && from[i] === to[i]) i++;
  return [...from.slice(i).map(() => ".."), ...to.slice(i)].join("/");
}

const strip = (p: string) => (p.startsWith("/") ? p.substring(1) : p);
const decoder = new TextDecoder();
const encoder = new TextEncoder();

export class OpcPackage {
  private docs = new Map<string, XDocument>();
  private dirty = new Set<string>();

  private constructor(private base: BasePackage) {}

  static async load(data: Uint8Array | ArrayBuffer): Promise<OpcPackage> {
    return new OpcPackage(BasePackage.load(data instanceof Uint8Array ? data : new Uint8Array(data)));
  }

  has(partName: string): boolean {
    return this.docs.has(partName) || this.base.has(strip(partName));
  }

  partNames(): string[] {
    const names = new Set(this.base.list().map((n) => "/" + n));
    for (const n of this.docs.keys()) names.add(n);
    return [...names];
  }

  getXml(partName: string): XDocument | null {
    let doc = this.docs.get(partName);
    if (doc) return doc;
    const bytes = this.base.getBytes(strip(partName));
    if (!bytes) return null;
    let text = decoder.decode(bytes);
    if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);
    doc = parseXml(text);
    this.docs.set(partName, doc);
    return doc;
  }

  /** Create or replace an XML part and register its content type. */
  setXml(partName: string, doc: XDocument | string, contentType?: string) {
    const d = typeof doc === "string" ? parseXml(doc) : doc;
    this.docs.set(partName, d);
    this.dirty.add(partName);
    if (!this.base.has(strip(partName))) this.base.setBytes(strip(partName), new Uint8Array());
    if (contentType) this.setContentTypeOverride(partName, contentType);
  }

  markDirty(partName: string) {
    if (!this.docs.has(partName)) this.getXml(partName);
    this.dirty.add(partName);
  }

  async getBinary(partName: string): Promise<Uint8Array | null> {
    return this.base.getBytes(strip(partName)) ?? null;
  }

  setBinary(partName: string, data: Uint8Array) {
    this.base.setBytes(strip(partName), data);
  }

  removePart(partName: string) {
    this.docs.delete(partName);
    this.dirty.delete(partName);
    this.base.delete(strip(partName));
    const ct = this.getXml("/[Content_Types].xml");
    if (ct) {
      for (const o of children(ct.documentElement, NS.ct, "Override")) {
        if (attr(o, "PartName")?.toLowerCase() === partName.toLowerCase()) {
          ct.documentElement.removeChild(o);
          this.markDirty("/[Content_Types].xml");
        }
      }
    }
    const rels = relsPartFor(partName);
    if (this.has(rels)) this.removePart(rels);
  }

  // ---- relationships -----------------------------------------------------

  rels(sourcePart: string): Relationship[] {
    const doc = this.getXml(relsPartFor(sourcePart));
    if (!doc) return [];
    return children(doc.documentElement, NS.rel, "Relationship").map((r) => {
      const external = attr(r, "TargetMode") === "External";
      const target = attr(r, "Target") ?? "";
      return {
        id: attr(r, "Id") ?? "",
        type: attr(r, "Type") ?? "",
        target: external ? target : resolvePartName(sourcePart === "/" ? "/x" : sourcePart, target),
        external,
      };
    });
  }

  rel(sourcePart: string, id: string): Relationship | undefined {
    return this.rels(sourcePart).find((r) => r.id === id);
  }

  relsByType(sourcePart: string, type: string): Relationship[] {
    return this.rels(sourcePart).filter((r) => r.type === type);
  }

  addRel(sourcePart: string, type: string, targetPart: string): string {
    const relsName = relsPartFor(sourcePart);
    let doc = this.getXml(relsName);
    if (!doc) {
      doc = parseXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS.rel}"/>`);
      this.setXml(relsName, doc);
    }
    const used = new Set(children(doc.documentElement, NS.rel, "Relationship").map((r) => attr(r, "Id")));
    let n = used.size + 1;
    while (used.has("rId" + n)) n++;
    const id = "rId" + n;
    const r = doc.createElementNS(NS.rel, "Relationship");
    r.setAttribute("Id", id);
    r.setAttribute("Type", type);
    r.setAttribute("Target", relativeTarget(sourcePart, targetPart));
    doc.documentElement.appendChild(r);
    this.markDirty(relsName);
    return id;
  }

  addExternalRel(sourcePart: string, type: string, target: string): string {
    const id = this.addRel(sourcePart, type, "/__ext__");
    const doc = this.getXml(relsPartFor(sourcePart))!;
    for (const r of children(doc.documentElement, NS.rel, "Relationship")) {
      if (attr(r, "Id") === id) {
        r.setAttribute("Target", target);
        r.setAttribute("TargetMode", "External");
      }
    }
    return id;
  }

  removeRel(sourcePart: string, id: string) {
    const relsName = relsPartFor(sourcePart);
    const doc = this.getXml(relsName);
    if (!doc) return;
    for (const r of children(doc.documentElement, NS.rel, "Relationship")) {
      if (attr(r, "Id") === id) doc.documentElement.removeChild(r);
    }
    this.markDirty(relsName);
  }

  // ---- content types -----------------------------------------------------

  contentType(partName: string): string | null {
    const ct = this.getXml("/[Content_Types].xml");
    if (!ct) return null;
    for (const o of children(ct.documentElement, NS.ct, "Override")) {
      if (attr(o, "PartName")?.toLowerCase() === partName.toLowerCase()) return attr(o, "ContentType");
    }
    const ext = partName.substring(partName.lastIndexOf(".") + 1).toLowerCase();
    for (const d of children(ct.documentElement, NS.ct, "Default")) {
      if (attr(d, "Extension")?.toLowerCase() === ext) return attr(d, "ContentType");
    }
    return null;
  }

  setContentTypeOverride(partName: string, contentType: string) {
    const ct = this.getXml("/[Content_Types].xml")!;
    for (const o of children(ct.documentElement, NS.ct, "Override")) {
      if (attr(o, "PartName")?.toLowerCase() === partName.toLowerCase()) {
        o.setAttribute("ContentType", contentType);
        this.markDirty("/[Content_Types].xml");
        return;
      }
    }
    const o = ct.createElementNS(NS.ct, "Override");
    o.setAttribute("PartName", partName);
    o.setAttribute("ContentType", contentType);
    ct.documentElement.appendChild(o);
    this.markDirty("/[Content_Types].xml");
  }

  ensureDefaultContentType(ext: string, contentType: string) {
    const ct = this.getXml("/[Content_Types].xml")!;
    for (const d of children(ct.documentElement, NS.ct, "Default")) {
      if (attr(d, "Extension")?.toLowerCase() === ext.toLowerCase()) return;
    }
    const d = ct.createElementNS(NS.ct, "Default");
    d.setAttribute("Extension", ext);
    d.setAttribute("ContentType", contentType);
    ct.documentElement.insertBefore(d, ct.documentElement.firstChild);
    this.markDirty("/[Content_Types].xml");
  }

  // ---- snapshots (undo) --------------------------------------------------

  /** Serialise the given parts so they can be restored later. */
  snapshot(parts: string[]): Map<string, string | null> {
    const snap = new Map<string, string | null>();
    for (const p of parts) {
      const d = this.getXml(p);
      snap.set(p, d ? serializeXml(d) : null);
    }
    return snap;
  }

  restore(snap: Map<string, string | null>) {
    for (const [p, text] of snap) {
      if (text == null) this.removePart(p);
      else this.setXml(p, text);
    }
  }

  // ---- save --------------------------------------------------------------

  async save(): Promise<Uint8Array> {
    for (const name of this.dirty) this.base.setBytes(strip(name), encoder.encode(serializeXml(this.docs.get(name)!)));
    this.dirty.clear();
    return this.base.save();
  }
}
