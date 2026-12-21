import { readFileSync } from "node:fs";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { OpcPackage, setXmlImplementation } from "@office/ooxml";
import { describe, expect, it, beforeAll } from "vitest";
import { importDocx } from "../src/docx/import";
import { exportDocx } from "../src/docx/export";
import { schema } from "../src/docx/schema";
import { ListCounter, NEW_BULLET } from "../src/docx/numbering";

beforeAll(() => setXmlImplementation({ DOMParser: DOMParser as never, XMLSerializer: XMLSerializer as never }));

const sample = () => new Uint8Array(readFileSync(new URL("./fixtures/sample.docx", import.meta.url)));

/** Inject extra body XML into the sample, for constructs python-docx can't write. */
function withBody(extra: string): Uint8Array {
  const pkg = OpcPackage.load(sample());
  const xml = pkg.getText("word/document.xml")!;
  const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  pkg.setText("word/document.xml", xml.replace("<w:body>", `<w:body>${extra.replace(/\{ns\}/g, ns)}`));
  return pkg.save();
}

function blocksText(bytes: Uint8Array): string[] {
  const d = importDocx(bytes);
  const out: string[] = [];
  d.doc.descendants((n) => {
    if (n.type.name === "paragraph") {
      out.push(n.textContent);
      return false;
    }
    return true;
  });
  return out;
}

describe("docx round-trip", () => {
  it("imports the sample's content and formatting", () => {
    const d = importDocx(sample());
    const text = d.doc.textContent;
    expect(text).toContain("Sample Title");
    expect(text).toContain("R1C2");
    let bold = false;
    let size = 0;
    d.doc.descendants((n) => {
      if (n.isText && n.text === "bold") bold = n.marks.some((m) => m.type.name === "bold");
      if (n.isText && n.text === "italic red 14pt") size = n.marks.find((m) => m.type.name === "fontSize")?.attrs.hp;
    });
    expect(bold).toBe(true);
    expect(size).toBe(28);
    let images = 0;
    d.doc.descendants((n) => void (n.type.name === "image" && images++));
    expect(images).toBe(1);
    expect(d.styles.paragraph.some((s) => s.id === "Heading1")).toBe(true);
  });

  it("saves an unchanged document with identical text and untouched other parts", () => {
    const before = sample();
    const d = importDocx(before);
    const after = exportDocx(d, d.doc);
    expect(blocksText(after)).toEqual(blocksText(before));
    const a = OpcPackage.load(before);
    const b = OpcPackage.load(after);
    for (const p of a.list()) {
      if (p === "word/document.xml") continue;
      expect(b.getBytes(p), p).toEqual(a.getBytes(p));
    }
    // Same document structure on a second round.
    const d2 = importDocx(after);
    expect(d2.doc.toJSON()).toEqual(importDocx(exportDocx(d2, d2.doc)).doc.toJSON());
  });

  it("keeps edits", () => {
    const d = importDocx(sample());
    const tr = d.doc.type.schema;
    // Replace first paragraph text and add a bold paragraph at the end.
    const first = d.doc.firstChild!;
    const edited = d.doc.replace(
      1,
      1 + first.content.size,
      d.doc.slice(0, 0),
    );
    const para = schema.nodes.paragraph.create({ styleId: "Heading2", numId: NEW_BULLET }, schema.text("New & <bold>", [schema.marks.bold.create()]));
    const doc = edited.copy(edited.content.addToEnd(para));
    void tr;
    const out = importDocx(exportDocx(d, doc));
    const last = out.doc.lastChild!;
    expect(last.textContent).toBe("New & <bold>");
    expect(last.attrs.styleId).toBe("Heading2");
    expect(last.attrs.numId).toMatch(/^\d+$/);
    expect(out.doc.firstChild!.textContent).toBe("");
    expect(out.numbering.nums.get(last.attrs.numId)?.[0].fmt).toBe("bullet");
  });

  it("preserves hyperlinks, fields, bookmarks, tracked changes and content controls", () => {
    const bytes = withBody(
      `<w:p><w:bookmarkStart w:id="9" w:name="here"/><w:r><w:t>Start </w:t></w:r><w:bookmarkEnd w:id="9"/>` +
        `<w:hyperlink w:anchor="here"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>link text</w:t></w:r></w:hyperlink>` +
        `<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>` +
        `<w:ins w:id="3" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:t>inserted</w:t></w:r></w:ins>` +
        `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> DATE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>today</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>` +
        `<w:sdt><w:sdtPr><w:alias w:val="Box"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>In control</w:t></w:r></w:p></w:sdtContent></w:sdt>`,
    );
    const d = importDocx(bytes);
    const out = exportDocx(d, d.doc);
    const xml = OpcPackage.load(out).getText("word/document.xml")!;
    expect(xml).toContain('<w:hyperlink w:anchor="here">');
    expect(xml).toContain('w:instr=" PAGE "');
    expect(xml).toContain("<w:ins ");
    expect(xml).toContain("DATE");
    expect(xml).toContain('<w:alias w:val="Box"/>');
    expect(xml).toContain('<w:bookmarkStart w:id="9" w:name="here"/>');
    expect(blocksText(out)[0]).toBe("Start link text1insertedtoday");
    // No duplicated namespace declarations leaking into the body.
    expect(xml.split("xmlns:w=").length).toBe(2);
  });

  it("writes run properties in schema order", () => {
    const d = importDocx(sample());
    const out = OpcPackage.load(exportDocx(d, d.doc)).getText("word/document.xml")!;
    for (const m of out.matchAll(/<w:rPr>(.*?)<\/w:rPr>/g)) {
      const names = [...m[1].matchAll(/<w:(\w+)/g)].map((x) => x[1]);
      const iB = names.indexOf("b");
      const iSz = names.indexOf("sz");
      const iColor = names.indexOf("color");
      if (iB >= 0 && iSz >= 0) expect(iB).toBeLessThan(iSz);
      if (iColor >= 0 && iSz >= 0) expect(iColor).toBeLessThan(iSz);
    }
  });

  it("numbers list paragraphs", () => {
    const d = importDocx(sample());
    const c = new ListCounter(d.numbering);
    const firstNum = [...d.numbering.nums.keys()].find((k) => d.numbering.nums.get(k)?.[0]?.fmt === "decimal" && /^\d+$/.test(k));
    if (!firstNum) return;
    expect(c.next(firstNum, 0)?.marker).toBe("1.");
    expect(c.next(firstNum, 0)?.marker).toBe("2.");
  });
});
