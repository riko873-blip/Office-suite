/**
 * Thin XML helpers. In the app we use the webview's native DOMParser and
 * XMLSerializer; in Node (tests, tooling) call setXmlImplementation() with
 * @xmldom/xmldom's classes.
 */

export const NS = {
  w: "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  wp: "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  pic: "http://schemas.openxmlformats.org/drawingml/2006/picture",
  ct: "http://schemas.openxmlformats.org/package/2006/content-types",
  pr: "http://schemas.openxmlformats.org/package/2006/relationships",
  mc: "http://schemas.openxmlformats.org/markup-compatibility/2006",
  xml: "http://www.w3.org/XML/1998/namespace",
} as const;

export const REL = {
  officeDocument:
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
  styles: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
  numbering: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering",
  image: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
  hyperlink: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
  vbaProject: "http://schemas.microsoft.com/office/2006/relationships/vbaProject",
} as const;

interface XmlImpl {
  DOMParser: { new (): { parseFromString(s: string, type: string): Document } };
  XMLSerializer: { new (): { serializeToString(n: Node): string } };
}

let impl: XmlImpl | undefined =
  typeof globalThis.DOMParser !== "undefined" && typeof globalThis.XMLSerializer !== "undefined"
    ? { DOMParser: globalThis.DOMParser, XMLSerializer: globalThis.XMLSerializer }
    : undefined;

export function setXmlImplementation(next: XmlImpl): void {
  impl = next;
}

function getImpl(): XmlImpl {
  if (!impl) throw new Error("No XML implementation: call setXmlImplementation() first");
  return impl;
}

export function parseXml(text: string): Document {
  const doc = new (getImpl().DOMParser)().parseFromString(text, "application/xml");
  const err = doc.getElementsByTagName("parsererror")[0];
  if (err) throw new Error(`Invalid XML: ${err.textContent ?? ""}`);
  return doc;
}

export function serializeXml(node: Node): string {
  return new (getImpl().XMLSerializer)().serializeToString(node);
}

const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';

/** Serialize a whole document with the declaration Office writes. */
export function serializeDocument(doc: Document): string {
  const s = serializeXml(doc).replace(/^<\?xml[^?]*\?>\s*/, "");
  return XML_DECL + s;
}

/** Element children only (skips text, comments, PIs). */
export function childElements(el: Element | Document): Element[] {
  const out: Element[] = [];
  const nodes = el.childNodes;
  for (let i = 0; i < nodes.length; i++) {
    const n = nodes[i];
    if (n.nodeType === 1) out.push(n as Element);
  }
  return out;
}

export function isEl(el: Node, ns: string, local: string): el is Element {
  return el.nodeType === 1 && (el as Element).namespaceURI === ns && (el as Element).localName === local;
}

export function firstChild(el: Element, ns: string, local: string): Element | undefined {
  return childElements(el).find((c) => isEl(c, ns, local));
}

export function attr(el: Element, ns: string | null, local: string): string | null {
  return ns ? el.getAttributeNS(ns, local) : el.getAttribute(local);
}

export function escapeText(s: string): string {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

export function escapeAttr(s: string): string {
  return escapeText(s).replace(/"/g, "&quot;");
}
