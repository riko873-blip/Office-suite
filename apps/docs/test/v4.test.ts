import { readFileSync } from "node:fs";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { OpcPackage, setXmlImplementation } from "@office/ooxml";
import { EditorState, TextSelection } from "prosemirror-state";
import { beforeAll, describe, expect, it } from "vitest";
import { exportDocx } from "../src/docx/export";
import { importDocx, readPage } from "../src/docx/import";
import { pPrCss } from "../src/docx/ppr";
import { schema } from "../src/docx/schema";
import { columnInfo, setColumns, setMargins, setOrientation, setPageSize, MARGINS } from "../src/docx/section";
import { chartSvg } from "../src/docx/chart";
import { changeCase, growFont, indentAny, setBorders, setLineSpacing, setShading, sortParagraphs, toggleSpace } from "../src/ui/paraFormat";
import { insertSectionBreak } from "../src/ui/insertCommands";

beforeAll(() => setXmlImplementation({ DOMParser: DOMParser as never, XMLSerializer: XMLSerializer as never }));
const fixture = (n: string) => new Uint8Array(readFileSync(new URL(`./fixtures/${n}`, import.meta.url)));

const p = (text: string) => schema.nodes.paragraph.create(null, text ? schema.text(text) : null);
function stateOf(...texts: string[]) {
  const doc = schema.nodes.doc.create(null, texts.map(p));
  return EditorState.create({ doc, selection: TextSelection.create(doc, 1, doc.content.size - 1) });
}
const apply = (st: EditorState, cmd: (s: EditorState, d: (tr: import("prosemirror-state").Transaction) => void) => boolean) => {
  let out = st;
  expect(cmd(st, (tr) => (out = st.apply(tr)))).toBe(true);
  return out;
};

describe("v4: paragraph formatting", () => {
  it("sets line spacing, space before, shading and borders and saves them in schema order", () => {
    let st = stateOf("one", "two");
    st = apply(st, setLineSpacing(1.5));
    st = apply(st, toggleSpace("before"));
    st = apply(st, setShading("#ffff00"));
    st = apply(st, setBorders("bottom"));
    st = apply(st, indentAny(1));
    const para = st.doc.firstChild!;
    const css = pPrCss(para.attrs.pPr, false);
    expect(css).toContain("line-height:1.725");
    expect(css).toContain("margin-top:12pt");
    expect(css).toContain("background:#FFFF00");
    expect(css).toContain("border-bottom");
    expect(css).toContain("margin-left:36pt");

    const d = importDocx(fixture("sample.docx"));
    const xml = OpcPackage.load(exportDocx(d, st.doc)).getText("word/document.xml")!;
    const pPr = xml.match(/<w:pPr>.*?<\/w:pPr>/)![0];
    expect(pPr).toMatch(/<w:pBdr>.*<w:shd .*<w:spacing [^>]*w:line="360"[^>]*w:before="240".*<w:ind w:left="720"\/>/);
  });

  it("sorts paragraphs and changes case without losing marks", () => {
    let st = stateOf("pear", "apple", "fig");
    st = apply(st, sortParagraphs(false));
    expect(st.doc.textContent).toBe("applefigpear");
    st = apply(st, changeCase("upper"));
    expect(st.doc.textContent).toBe("APPLEFIGPEAR");
    st = apply(st, changeCase("sentence"));
    expect(st.doc.firstChild!.textContent).toBe("Apple");
  });

  it("grows the font through Word's size steps", () => {
    let st = stateOf("text");
    st = apply(st, growFont(1, 22));
    let hp = 0;
    st.doc.descendants((n) => void n.marks.forEach((m) => m.type === schema.marks.fontSize && (hp = m.attrs.hp)));
    expect(hp).toBe(24);
    st = apply(st, growFont(-1, 22));
    st = apply(st, growFont(-1, 22));
    st.doc.descendants((n) => void n.marks.forEach((m) => m.type === schema.marks.fontSize && (hp = m.attrs.hp)));
    expect(hp).toBe(21);
  });
});

describe("v4: page setup", () => {
  it("changes margins, orientation, size and columns in sectPr", () => {
    let s = setMargins(null, MARGINS[1]);
    s = setOrientation(s, true);
    s = setPageSize(s, 11906, 16838);
    s = setColumns(s, "two", 9000);
    const page = readPage(s);
    expect(page.widthTw).toBe(16838);
    expect(page.heightTw).toBe(11906);
    expect(page.marginTw.left).toBe(720);
    expect(columnInfo(s).num).toBe(2);
    expect(s.indexOf("<w:pgSz")).toBeLessThan(s.indexOf("<w:pgMar"));
    expect(s.indexOf("<w:pgMar")).toBeLessThan(s.indexOf("<w:cols"));
    expect(s).toContain('w:orient="landscape"');
  });

  it("writes page colour and a section break that Word can open", () => {
    const d = importDocx(fixture("sample.docx"));
    d.pageColor = "FFF2CC";
    let st = EditorState.create({ doc: d.doc, selection: TextSelection.create(d.doc, 3) });
    st = apply(st, insertSectionBreak("nextPage", () => d.sectPr));
    const pkg = OpcPackage.load(exportDocx(d, st.doc));
    const xml = pkg.getText("word/document.xml")!;
    expect(xml).toMatch(/<w:background w:color="FFF2CC"\/><w:body>/);
    expect(xml).toMatch(/<w:pPr><w:pStyle w:val="Title"\/><w:sectPr[^>]*><w:type w:val="nextPage"\/><w:pgSz.*?<\/w:sectPr><\/w:pPr><w:r><w:t>Sa</);
    expect(pkg.getText("word/settings.xml")).toContain("<w:displayBackgroundShape/>");
  });
});

describe("v4: charts", () => {
  it("draws a chart from its cached values and saves the chart unchanged", () => {
    const d = importDocx(fixture("chart.docx"));
    let img: import("prosemirror-model").Node | null = null;
    d.doc.descendants((n) => void (n.type.name === "image" && (img = n)));
    expect(img).toBeTruthy();
    const src = decodeURIComponent(img!.attrs.src as string);
    expect(src).toContain("<svg");
    expect(src).toContain("Column 2");
    expect((src.match(/<rect /g) ?? []).length).toBeGreaterThan(12);
    const out = OpcPackage.load(exportDocx(d, d.doc));
    expect(out.getText("word/charts/chart1.xml")).toBe(OpcPackage.load(fixture("chart.docx")).getText("word/charts/chart1.xml"));
    expect(out.getText("word/document.xml")).toContain('r:id="rIdChart1"');
  });

  it("draws pie charts", () => {
    const xml = `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:pieChart><c:ser><c:cat><c:strLit><c:ptCount val="2"/><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>B</c:v></c:pt></c:strLit></c:cat><c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>3</c:v></c:pt></c:numLit></c:val></c:ser></c:pieChart></c:plotArea><c:legend/></c:chart></c:chartSpace>`;
    const svg = chartSvg(xml, 300, 200);
    expect((svg.match(/<path /g) ?? []).length).toBe(2);
  });
});
