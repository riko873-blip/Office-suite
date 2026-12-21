import { DOMParser, XMLSerializer } from "@xmldom/xmldom";

// We use @xmldom/xmldom everywhere (browser and Node tests) so that parsing
// and serialisation behave identically and round-trip namespaces faithfully.
type XDocument = globalThis.Document;
type XElement = globalThis.Element;

export const NS = {
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  p: "http://schemas.openxmlformats.org/presentationml/2006/main",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  rel: "http://schemas.openxmlformats.org/package/2006/relationships",
  ct: "http://schemas.openxmlformats.org/package/2006/content-types",
  mc: "http://schemas.openxmlformats.org/markup-compatibility/2006",
  c: "http://schemas.openxmlformats.org/drawingml/2006/chart",
  p14: "http://schemas.microsoft.com/office/powerpoint/2010/main",
  a14: "http://schemas.microsoft.com/office/drawing/2010/main",
} as const;

export const REL = {
  officeDocument: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
  slide: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide",
  slideLayout: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout",
  slideMaster: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster",
  theme: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme",
  notesSlide: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide",
  image: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
} as const;

export function parseXml(text: string): XDocument {
  return new DOMParser().parseFromString(text, "application/xml") as unknown as XDocument;
}

export function serializeXml(doc: XDocument): string {
  let s = new XMLSerializer().serializeToString(doc as any);
  if (!s.startsWith("<?xml")) s = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + s;
  return s;
}

/** Direct child elements, optionally filtered by namespace + local name. */
export function children(el: XElement | null | undefined, ns?: string, local?: string): XElement[] {
  const out: XElement[] = [];
  if (!el) return out;
  for (let n = el.firstChild; n; n = n.nextSibling) {
    if (n.nodeType !== 1) continue;
    const e = n as XElement;
    if (ns && e.namespaceURI !== ns) continue;
    if (local && e.localName !== local) continue;
    out.push(e);
  }
  return out;
}

export function child(el: XElement | null | undefined, ns: string, local: string): XElement | null {
  if (!el) return null;
  for (let n = el.firstChild; n; n = n.nextSibling) {
    if (n.nodeType === 1 && (n as XElement).namespaceURI === ns && (n as XElement).localName === local) return n as XElement;
  }
  return null;
}

/** Follow a path of a:/p: children, e.g. path(sp, "p:spPr", "a:xfrm"). */
export function path(el: XElement | null | undefined, ...steps: string[]): XElement | null {
  let cur: XElement | null = el ?? null;
  for (const step of steps) {
    if (!cur) return null;
    const [prefix, local] = step.split(":");
    cur = child(cur, (NS as any)[prefix], local);
  }
  return cur;
}

export function attr(el: XElement | null | undefined, name: string): string | null {
  if (!el) return null;
  return el.hasAttribute(name) ? el.getAttribute(name) : null;
}

export function attrNum(el: XElement | null | undefined, name: string): number | undefined {
  const v = attr(el, name);
  if (v == null || v === "") return undefined;
  const n = Number(v);
  return Number.isFinite(n) ? n : undefined;
}

export function attrBool(el: XElement | null | undefined, name: string): boolean | undefined {
  const v = attr(el, name);
  if (v == null) return undefined;
  return v === "1" || v === "true" || v === "on";
}

export function rAttr(el: XElement | null | undefined, local: string): string | null {
  if (!el) return null;
  const v = el.getAttributeNS(NS.r, local);
  return v || null;
}

/** Create an element in the same document using the given prefix (a, p, r). */
export function createEl(doc: XDocument, qname: string): XElement {
  const [prefix] = qname.split(":");
  return doc.createElementNS((NS as any)[prefix], qname);
}

/** Get or create a child element, inserting it according to an optional schema order. */
export function ensureChild(el: XElement, qname: string, order?: string[]): XElement {
  const [prefix, local] = qname.split(":");
  const existing = child(el, (NS as any)[prefix], local);
  if (existing) return existing;
  const created = createEl(el.ownerDocument!, qname);
  if (order) {
    const idx = order.indexOf(qname);
    if (idx >= 0) {
      for (const c of children(el)) {
        const ci = order.indexOf(c.prefix + ":" + c.localName);
        if (ci > idx) {
          el.insertBefore(created, c);
          return created;
        }
      }
    }
  }
  el.appendChild(created);
  return created;
}

export function removeChildren(el: XElement, ns: string, local: string) {
  for (const c of children(el, ns, local)) el.removeChild(c);
}

export type { XDocument, XElement };
