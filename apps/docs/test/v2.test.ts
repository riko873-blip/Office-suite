import { readFileSync } from "node:fs";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { OpcPackage, setXmlImplementation } from "@office/ooxml";
import { EditorState, NodeSelection, TextSelection } from "prosemirror-state";
import { beforeAll, describe, expect, it } from "vitest";
import { exportDocx } from "../src/docx/export";
import { importDocx } from "../src/docx/import";
import { addPicture } from "../src/docx/pictures";
import { schema } from "../src/docx/schema";
import { linkAt, removeLink, setLink } from "../src/ui/links";
import { resizePicture } from "../src/ui/pictureCommands";

beforeAll(() => setXmlImplementation({ DOMParser: DOMParser as never, XMLSerializer: XMLSerializer as never }));
const sample = () => new Uint8Array(readFileSync(new URL("./fixtures/sample.docx", import.meta.url)));
// 1x1 PNG
const PNG = Uint8Array.from(atob("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="), (c) => c.charCodeAt(0));

describe("v2: pictures and links", () => {
  it("saves an inserted picture as a media part with a relationship", () => {
    const d = importDocx(sample());
    const newId = addPicture({ bytes: PNG, ext: "png", name: "dot.png" });
    const para = schema.nodes.paragraph.create(null, [schema.nodes.image.create({ src: "blob:x", width: 40, height: 20, newId })]);
    const out = exportDocx(d, d.doc.copy(d.doc.content.addToEnd(para)));
    const pkg = OpcPackage.load(out);
    const media = pkg.list().filter((p) => p.startsWith("word/media/"));
    expect(media.length).toBe(2);
    const xml = pkg.getText("word/document.xml")!;
    const rel = pkg.getRels("word/document.xml").find((r) => r.target.startsWith("media/") && !OpcPackage.load(sample()).getRels("word/document.xml").some((o) => o.id === r.id));
    expect(rel).toBeTruthy();
    expect(xml).toContain(`r:embed="${rel!.id}"`);
    expect(xml).toContain(`cx="${40 * 9525}"`);
    // Reopens with two pictures.
    let n = 0;
    importDocx(out).doc.descendants((x) => void (x.type.name === "image" && n++));
    expect(n).toBe(2);
  });

  it("rewrites the size only for resized pictures", () => {
    const d = importDocx(sample());
    let pos = -1;
    d.doc.descendants((n, p) => {
      if (n.type.name === "image") pos = p;
    });
    let state = EditorState.create({ doc: d.doc });
    state = state.apply(state.tr.setSelection(NodeSelection.create(state.doc, pos)));
    resizePicture(2, 1000)(state, (tr) => (state = state.apply(tr)));
    const xml = OpcPackage.load(exportDocx(d, state.doc)).getText("word/document.xml")!;
    const img = state.doc.nodeAt(pos)!;
    expect(xml).toContain(`<wp:extent cx="${img.attrs.width * 9525}" cy="${img.attrs.height * 9525}"`);
    expect(img.attrs.width).toBe(192);
  });

  it("adds, edits and removes links", () => {
    const d = importDocx(sample());
    let state = EditorState.create({ doc: d.doc });
    // Select "Heading One" text
    let from = -1;
    state.doc.descendants((n, p) => {
      if (n.isText && n.text === "Heading One") from = p;
    });
    state = state.apply(state.tr.setSelection(TextSelection.create(state.doc, from, from + 11)));
    setLink("example.com", "")(state, (tr) => (state = state.apply(tr)));
    state = state.apply(state.tr.setSelection(TextSelection.create(state.doc, from + 3)));
    expect(linkAt(state)?.mark.attrs.href).toBe("https://example.com");
    expect(linkAt(state)!.to - linkAt(state)!.from).toBe(11);
    const out = exportDocx(d, state.doc);
    const pkg = OpcPackage.load(out);
    const rel = pkg.getRels("word/document.xml").find((r) => r.target === "https://example.com");
    expect(rel?.external).toBe(true);
    expect(pkg.getText("word/document.xml")).toContain(`<w:hyperlink r:id="${rel!.id}">`);
    expect(importDocx(out).doc.textContent).toContain("Heading One");
    removeLink(state, (tr) => (state = state.apply(tr)));
    expect(linkAt(state)).toBeNull();
  });
});
