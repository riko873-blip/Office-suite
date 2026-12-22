import { readFileSync, writeFileSync } from "node:fs";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { OpcPackage, setXmlImplementation } from "@office/ooxml";
import { EditorState, TextSelection } from "prosemirror-state";
import { beforeAll, describe, expect, it } from "vitest";
import { exportDocx } from "../src/docx/export";
import { importDocx } from "../src/docx/import";
import { noteReferenceXml } from "../src/docx/notes";
import { schema } from "../src/docx/schema";
import { findToc, insertToc, tocNodes } from "../src/ui/toc";

beforeAll(() => setXmlImplementation({ DOMParser: DOMParser as never, XMLSerializer: XMLSerializer as never }));
const fixture = (n: string) => new Uint8Array(readFileSync(new URL(`./fixtures/${n}`, import.meta.url)));

// pageNumberDoc lives in a .tsx with React; rebuild the same paragraph here.
const pageField = schema.nodes.opaque_inline.create({ xml: '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>', text: "1", kind: "fldSimple" });

describe("v5: headers, footers, notes, table of contents", () => {
  it("creates a footer with a page number and a header, and reads them back", () => {
    const d = importDocx(fixture("sample.docx"));
    d.footer.doc = schema.nodes.doc.create(null, schema.nodes.paragraph.create({ align: "center" }, [pageField]));
    d.footer.changed = true;
    d.header.doc = schema.nodes.doc.create(null, schema.nodes.paragraph.create(null, schema.text("My header")));
    d.header.changed = true;
    const out = exportDocx(d, d.doc);
    writeFileSync("/tmp/v5-hf.docx", out);
    const pkg = OpcPackage.load(out);
    const xml = pkg.getText("word/document.xml")!;
    expect(xml).toMatch(/<w:sectPr[^>]*><w:headerReference w:type="default" r:id="rId\d+"\/><w:footerReference w:type="default" r:id="rId\d+"\/><w:pgSz/);
    expect(pkg.getText("word/footer1.xml")).toContain('w:instr=" PAGE "');
    const back = importDocx(out);
    expect(back.header.doc.textContent).toBe("My header");
    expect(back.footer.doc.textContent).toBe("1");
    // Editing again rewrites the same part.
    back.header.doc = schema.nodes.doc.create(null, schema.nodes.paragraph.create(null, schema.text("Changed")));
    back.header.changed = true;
    const again = OpcPackage.load(exportDocx(back, back.doc));
    expect(again.list().filter((p) => /header\d*\.xml$/.test(p)).length).toBe(1);
    expect(importDocx(exportDocx(back, back.doc)).header.doc.textContent).toBe("Changed");
  });

  it("adds a footnote with a new footnotes part", () => {
    const d = importDocx(fixture("sample.docx"));
    d.notes.footnote.push({ id: "1", text: "A note", xml: null });
    d.notes.dirty = true;
    const ref = schema.nodes.opaque_inline.create({ xml: noteReferenceXml("footnote", "1"), text: "", kind: "footnoteReference" });
    const st = EditorState.create({ doc: d.doc, selection: TextSelection.create(d.doc, 7) });
    const doc = st.apply(st.tr.replaceSelectionWith(ref, false)).doc;
    const out = exportDocx(d, doc);
    writeFileSync("/tmp/v5-fn.docx", out);
    const pkg = OpcPackage.load(out);
    expect(pkg.getText("word/document.xml")).toContain('<w:footnoteReference w:id="1"/>');
    expect(pkg.getText("word/footnotes.xml")).toMatch(/w:type="separator" w:id="-1".*<w:footnote w:id="1">.*A note/);
    expect(pkg.getText("word/settings.xml")).toContain("<w:footnotePr>");
    expect(importDocx(out).notes.footnote.map((n) => n.text)).toEqual(["A note"]);
  });

  it("inserts a TOC field listing the headings", () => {
    const d = importDocx(fixture("sample.docx"));
    const st = EditorState.create({ doc: d.doc, selection: TextSelection.create(d.doc, 1) });
    let next = st;
    insertToc(tocNodes(st.doc, d.styles, () => 1))(st, (tr) => (next = st.apply(tr)));
    expect(findToc(next.doc)).not.toBeNull();
    const out = exportDocx(d, next.doc);
    writeFileSync("/tmp/v5-toc.docx", out);
    const xml = OpcPackage.load(out).getText("word/document.xml")!;
    expect(xml).toMatch(/<w:fldChar w:fldCharType="begin" w:dirty="true"\/><\/w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u <\/w:instrText>.*Heading One<\/w:t>.*<w:fldChar w:fldCharType="end"\/>/);
  });
});
