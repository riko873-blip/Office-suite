import { readFileSync } from "node:fs";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { OpcPackage, setXmlImplementation } from "@office/ooxml";
import { EditorState, TextSelection } from "prosemirror-state";
import { beforeAll, describe, expect, it } from "vitest";
import { exportDocx } from "../src/docx/export";
import { importDocx } from "../src/docx/import";
import { schema } from "../src/docx/schema";
import { acceptAll, countChanges, rejectAll, trackChangesPlugin } from "../src/ui/trackChanges";

beforeAll(() => setXmlImplementation({ DOMParser: DOMParser as never, XMLSerializer: XMLSerializer as never }));
const fixture = (n: string) => new Uint8Array(readFileSync(new URL(`./fixtures/${n}`, import.meta.url)));

function tracked(text: string) {
  const doc = schema.nodes.doc.create(null, schema.nodes.paragraph.create(null, schema.text(text)));
  return EditorState.create({ doc, plugins: [trackChangesPlugin(() => ({ on: true, author: "Tester" }))] });
}

describe("v5: track changes", () => {
  it("marks typing as inserted and keeps deleted text struck through", () => {
    let st = tracked("Hello world");
    // Type " big" after "Hello".
    st = st.apply(st.tr.setSelection(TextSelection.create(st.doc, 6)));
    st = st.apply(st.tr.insertText(" big"));
    // Backspace over "d" of "world".
    const end = st.doc.content.size - 1;
    st = st.apply(st.tr.setSelection(TextSelection.create(st.doc, end)));
    st = st.apply(st.tr.delete(end - 1, end));
    expect(st.doc.textContent).toBe("Hello big world");
    expect(st.selection.from).toBe(end - 1);
    expect(countChanges(st)).toBe(2);

    const d = importDocx(fixture("sample.docx"));
    const xml = OpcPackage.load(exportDocx(d, st.doc)).getText("word/document.xml")!;
    expect(xml).toMatch(/<w:ins w:id="\d+" w:author="Tester" w:date="[^"]+"><w:r><w:t xml:space="preserve"> big<\/w:t><\/w:r><\/w:ins>/);
    expect(xml).toMatch(/<w:del w:id="\d+" w:author="Tester"[^>]*><w:r><w:delText>d<\/w:delText><\/w:r><\/w:del>/);

    // Reopen: the changes come back as marks.
    require("node:fs").writeFileSync("/tmp/v5-track.docx", exportDocx(d, st.doc));
    const again = importDocx(exportDocx(d, st.doc));
    const st2 = EditorState.create({ doc: again.doc });
    expect(countChanges(st2)).toBe(2);
    let acc = st2;
    acceptAll(st2, (tr) => (acc = st2.apply(tr)));
    expect(acc.doc.textContent).toContain("Hello big worl");
    expect(acc.doc.textContent).not.toContain("world");
    let rej = st2;
    rejectAll(st2, (tr) => (rej = st2.apply(tr)));
    expect(rej.doc.textContent).toContain("Hello world");
  });

  it("removes your own insertion when you delete it", () => {
    let st = tracked("ab");
    st = st.apply(st.tr.setSelection(TextSelection.create(st.doc, 2)));
    st = st.apply(st.tr.insertText("X"));
    st = st.apply(st.tr.delete(2, 3));
    expect(st.doc.textContent).toBe("ab");
    expect(countChanges(st)).toBe(0);
  });
});

describe("v5: comments", () => {
  it("adds a comment with a reply and writes comments.xml and commentsExtended.xml", () => {
    const d = importDocx(fixture("sample.docx"));
    const st = EditorState.create({ doc: d.doc });
    // Comment on "Sample" in the title.
    const tr = st.tr.addMark(1, 7, schema.marks.comment.create({ id: "0" })).addMark(1, 7, schema.marks.comment.create({ id: "1" }));
    d.comments.list.push(
      { id: "0", author: "Tester", initials: "T", date: "2026-12-22T10:00:00Z", text: "Check this", paraId: "1A2B3C4D", parentParaId: null, done: false, xml: null },
      { id: "1", author: "Other", initials: "O", date: "2026-12-22T11:00:00Z", text: "Done", paraId: "2A2B3C4D", parentParaId: "1A2B3C4D", done: true, xml: null },
    );
    d.comments.dirty = true;
    const out = exportDocx(d, tr.doc);
    const pkg = OpcPackage.load(out);
    const xml = pkg.getText("word/document.xml")!;
    expect(xml).toMatch(/<w:commentRangeStart w:id="0"\/><w:commentRangeStart w:id="1"\/><w:r><w:t>Sample<\/w:t><\/w:r><w:commentRangeEnd w:id="0"\/><w:r><w:commentReference w:id="0"\/><\/w:r><w:commentRangeEnd w:id="1"\/><w:r><w:commentReference w:id="1"\/><\/w:r>/);
    expect(pkg.getText("word/comments.xml")).toContain('w:author="Tester"');
    expect(pkg.getText("word/commentsExtended.xml")).toContain('w15:paraIdParent="1A2B3C4D"');
    expect(pkg.getText("[Content_Types].xml")).toContain("comments+xml");
    const back = importDocx(out);
    expect(back.comments.list.map((c) => [c.text, c.done, c.parentParaId])).toEqual([["Check this", false, null], ["Done", true, "1A2B3C4D"]]);
    let marked = "";
    back.doc.descendants((n) => void (n.isText && n.marks.some((m) => m.type.name === "comment") && (marked += n.text)));
    expect(marked).toBe("Sample");
    require("node:fs").writeFileSync("/tmp/v5-comments.docx", out);
  });
});
