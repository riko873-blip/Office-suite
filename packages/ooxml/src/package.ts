import { unzipSync, zipSync, strFromU8, strToU8, type Zippable } from "fflate";
import { NS, REL, childElements, escapeAttr, parseXml } from "./xml";

export interface Relationship {
  id: string;
  type: string;
  target: string;
  external: boolean;
}

const CT_PATH = "[Content_Types].xml";

/** Normalize "/word/../word/a.xml" -> "word/a.xml". */
export function normalizePath(p: string): string {
  const out: string[] = [];
  for (const seg of p.replace(/\\/g, "/").split("/")) {
    if (seg === "" || seg === ".") continue;
    if (seg === "..") out.pop();
    else out.push(seg);
  }
  return out.join("/");
}

function dirOf(p: string): string {
  const i = p.lastIndexOf("/");
  return i < 0 ? "" : p.slice(0, i);
}

export function relsPathFor(partPath: string): string {
  const dir = dirOf(partPath);
  const name = partPath.slice(dir ? dir.length + 1 : 0);
  return (dir ? dir + "/" : "") + "_rels/" + name + ".rels";
}

/**
 * An Open Packaging Conventions container (.docx/.xlsx/.pptx and macro variants).
 * Parts are kept as raw bytes; anything we never touch is written back verbatim,
 * which is what keeps round-trips lossless.
 */
export class OpcPackage {
  private parts = new Map<string, Uint8Array>();

  static load(bytes: Uint8Array): OpcPackage {
    const pkg = new OpcPackage();
    const files = unzipSync(bytes);
    for (const [name, data] of Object.entries(files)) {
      if (name.endsWith("/")) continue; // directory entries
      pkg.parts.set(normalizePath(name), data);
    }
    if (!pkg.parts.has(CT_PATH)) throw new Error("Not an Office file: [Content_Types].xml missing");
    return pkg;
  }

  /** Independent copy (part bytes are shared; they're never mutated in place). */
  clone(): OpcPackage {
    const c = new OpcPackage();
    for (const [k, v] of this.parts) c.parts.set(k, v);
    return c;
  }

  list(): string[] {
    return [...this.parts.keys()];
  }

  has(path: string): boolean {
    return this.parts.has(normalizePath(path));
  }

  getBytes(path: string): Uint8Array | undefined {
    return this.parts.get(normalizePath(path));
  }

  getText(path: string): string | undefined {
    const b = this.getBytes(path);
    if (!b) return undefined;
    // Strip a UTF-8 BOM if present.
    const s = strFromU8(b);
    return s.charCodeAt(0) === 0xfeff ? s.slice(1) : s;
  }

  getXml(path: string): Document | undefined {
    const t = this.getText(path);
    return t === undefined ? undefined : parseXml(t);
  }

  setBytes(path: string, data: Uint8Array): void {
    this.parts.set(normalizePath(path), data);
  }

  setText(path: string, text: string): void {
    this.setBytes(path, strToU8(text));
  }

  delete(path: string): void {
    this.parts.delete(normalizePath(path));
  }

  // ---- relationships -------------------------------------------------------

  getRels(partPath: string): Relationship[] {
    const doc = this.getXml(relsPathFor(normalizePath(partPath)));
    if (!doc) return [];
    return childElements(doc.documentElement).map((el) => ({
      id: el.getAttribute("Id") ?? "",
      type: el.getAttribute("Type") ?? "",
      target: el.getAttribute("Target") ?? "",
      external: el.getAttribute("TargetMode") === "External",
    }));
  }

  /** Resolve a relationship target relative to its source part. */
  resolveTarget(partPath: string, target: string): string {
    if (target.startsWith("/")) return normalizePath(target);
    return normalizePath(dirOf(normalizePath(partPath)) + "/" + target);
  }

  getRelTargetPath(partPath: string, relId: string): string | undefined {
    const rel = this.getRels(partPath).find((r) => r.id === relId);
    if (!rel || rel.external) return undefined;
    return this.resolveTarget(partPath, rel.target);
  }

  addRel(partPath: string, type: string, target: string, external = false): string {
    const rels = this.getRels(partPath);
    let n = rels.length + 1;
    const ids = new Set(rels.map((r) => r.id));
    while (ids.has(`rId${n}`)) n++;
    const id = `rId${n}`;
    rels.push({ id, type, target, external });
    this.writeRels(partPath, rels);
    return id;
  }

  private writeRels(partPath: string, rels: Relationship[]): void {
    const body = rels
      .map(
        (r) =>
          `<Relationship Id="${escapeAttr(r.id)}" Type="${escapeAttr(r.type)}" Target="${escapeAttr(r.target)}"${
            r.external ? ' TargetMode="External"' : ""
          }/>`,
      )
      .join("");
    this.setText(
      relsPathFor(normalizePath(partPath)),
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="${NS.pr}">${body}</Relationships>`,
    );
    this.ensureDefault("rels", "application/vnd.openxmlformats-package.relationships+xml");
  }

  /** Path of the main part (word/document.xml, xl/workbook.xml, ppt/presentation.xml). */
  mainPartPath(): string {
    // Strict Open XML uses a purl.oclc.org namespace for the same relationship.
    const rel = this.getRels("").find((r) => r.type === REL.officeDocument || r.type.endsWith("/relationships/officeDocument"));
    if (!rel) throw new Error("Package has no main document relationship");
    return normalizePath(rel.target);
  }

  // ---- content types -------------------------------------------------------

  getContentType(path: string): string | undefined {
    const doc = this.getXml(CT_PATH)!;
    const p = "/" + normalizePath(path);
    const els = childElements(doc.documentElement);
    for (const el of els) {
      if (el.localName === "Override" && el.getAttribute("PartName")?.toLowerCase() === p.toLowerCase()) {
        return el.getAttribute("ContentType") ?? undefined;
      }
    }
    const ext = p.slice(p.lastIndexOf(".") + 1).toLowerCase();
    for (const el of els) {
      if (el.localName === "Default" && el.getAttribute("Extension")?.toLowerCase() === ext) {
        return el.getAttribute("ContentType") ?? undefined;
      }
    }
    return undefined;
  }

  ensureDefault(ext: string, contentType: string): void {
    const text = this.getText(CT_PATH)!;
    const re = new RegExp(`<Default[^>]*Extension="${ext}"`, "i");
    if (re.test(text)) return;
    this.setText(
      CT_PATH,
      text.replace(/<Types([^>]*)>/, `<Types$1><Default Extension="${escapeAttr(ext)}" ContentType="${escapeAttr(contentType)}"/>`),
    );
  }

  setOverride(path: string, contentType: string): void {
    const p = "/" + normalizePath(path);
    let text = this.getText(CT_PATH)!;
    const re = new RegExp(`<Override[^>]*PartName="${p.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}"[^>]*/>`, "i");
    const el = `<Override PartName="${escapeAttr(p)}" ContentType="${escapeAttr(contentType)}"/>`;
    text = re.test(text) ? text.replace(re, el) : text.replace("</Types>", el + "</Types>");
    this.setText(CT_PATH, text);
  }

  // ---- save ----------------------------------------------------------------

  save(): Uint8Array {
    const z: Zippable = {};
    // Office expects [Content_Types].xml first.
    z[CT_PATH] = [this.parts.get(CT_PATH)!, { level: 6 }];
    for (const [name, data] of this.parts) {
      if (name === CT_PATH) continue;
      const stored = /\.(png|jpe?g|gif|bin|wdp)$/i.test(name);
      z[name] = [data, { level: stored ? 0 : 6 }];
    }
    return zipSync(z);
  }
}
