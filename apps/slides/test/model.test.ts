import { describe, it, expect } from "vitest";
import { readFileSync } from "node:fs";
import { unzipSync } from "fflate";
import { PptxDocument } from "../src/model/presentation";
import { buildScene } from "../src/model/scene";
import * as edit from "../src/model/edit";

const sample = () => new Uint8Array(readFileSync(new URL("./fixtures/sample.pptx", import.meta.url)));
const texts = (s: ReturnType<typeof buildScene>) => s.shapes.filter((x) => x.owner === "slide").map((x) => x.text?.paragraphs.map((p) => p.runs.map((r) => r.text).join("")).join("|") ?? "");

describe("pptx model", () => {
  it("reads slides, size and text", async () => {
    const doc = await PptxDocument.load(sample());
    expect(doc.slides).toHaveLength(3);
    expect(doc.slideSize.cx).toBe(12191695);
    const s1 = buildScene(doc, doc.slides[0].part);
    expect(texts(s1)).toEqual(["Quarterly Review", "Shop scheduling update"]);
    // Title placeholder inherits its position from the layout.
    const title = s1.shapes.find((s) => s.placeholder?.type === "ctrTitle")!;
    expect(title.w).toBeGreaterThan(0);
    expect(title.text!.paragraphs[0].runs[0].size).toBeGreaterThan(30);
    expect(title.text!.paragraphs[0].align).toBe("ctr");
  });

  it("resolves bullets, levels and bold", async () => {
    const doc = await PptxDocument.load(sample());
    const s2 = buildScene(doc, doc.slides[1].part);
    const body = s2.shapes.find((s) => s.placeholder?.idx === "1")!;
    const ps = body.text!.paragraphs;
    expect(ps.map((p) => p.level)).toEqual([0, 1, 1, 0]);
    expect(ps[0].bullet?.kind).toBe("char");
    expect(ps[0].runs[0].bold).toBe(true);
    expect(ps[1].marL).toBeGreaterThan(ps[0].marL);
    expect(edit.notesText(doc, doc.slides[1].part)).toBe("Remember to mention overtime.");
  });

  it("reads shapes, pictures, tables and groups", async () => {
    const doc = await PptxDocument.load(sample());
    const s3 = buildScene(doc, doc.slides[2].part);
    const kinds = s3.shapes.filter((s) => s.owner === "slide").map((s) => s.kind);
    expect(kinds).toEqual(["shape", "shape", "shape", "shape", "picture", "table", "group"]);
    const rounded = s3.shapes.find((s) => s.geometry.preset === "roundRect")!;
    expect(rounded.fill).toEqual({ type: "solid", color: "rgb(46,117,182)" });
    const oval = s3.shapes.find((s) => s.geometry.preset === "ellipse")!;
    expect(oval.fill.type).not.toBe("none"); // from theme style fillRef
    expect(oval.line).not.toBeNull();
    const table = s3.shapes.find((s) => s.kind === "table")!;
    expect(table.table!.rows).toHaveLength(3);
    expect(table.table!.rows[1].cells[2].text.paragraphs[0].runs[0].text).toBe("R1C2");
    const group = s3.shapes.find((s) => s.kind === "group")!;
    expect(group.children).toHaveLength(2);
    const pic = s3.shapes.find((s) => s.kind === "picture")!;
    expect(pic.image!.part).toMatch(/^\/ppt\/media\/image\d+\.png$/);
  });

  it("saves untouched files byte-for-byte", async () => {
    const original = sample();
    const doc = await PptxDocument.load(original);
    buildScene(doc, doc.slides[2].part);
    const saved = await doc.pkg.save();
    const a = unzipSync(original), b = unzipSync(saved);
    expect(Object.keys(b).sort()).toEqual(Object.keys(a).sort());
    for (const k of Object.keys(a)) expect(Buffer.from(b[k]).equals(Buffer.from(a[k])), k).toBe(true);
  });

  it("edits text, position and formatting and reloads them", async () => {
    const doc = await PptxDocument.load(sample());
    let s = buildScene(doc, doc.slides[1].part);
    const body = s.shapes.find((x) => x.placeholder?.idx === "1")!;
    const ps = body.text!.paragraphs;
    edit.setParagraphs(doc, body.text!.el, [
      { source: ps[0].el, runs: [{ kind: "r", text: "Open work orders", source: ps[0].runs[0].el }] },
      { source: ps[1].el, runs: [{ kind: "r", text: "Backlog <50>", source: ps[1].runs[0].el }] },
    ]);
    edit.setBox(doc, body, { x: 100, y: 200, w: 3000000, h: 2000000 });
    const title = s.shapes.find((x) => x.placeholder?.type === "title")!;
    edit.formatAllRuns(doc, title.text!.el, { italic: true, color: "FF0000", size: 40 });

    const re = await PptxDocument.load(await doc.pkg.save());
    s = buildScene(re, re.slides[1].part);
    const b2 = s.shapes.find((x) => x.placeholder?.idx === "1")!;
    expect(b2.text!.paragraphs.map((p) => p.runs.map((r) => r.text).join(""))).toEqual(["Open work orders", "Backlog <50>"]);
    expect(b2.text!.paragraphs[0].runs[0].bold).toBe(true);
    expect(b2.text!.paragraphs[1].level).toBe(1);
    expect([b2.x, b2.y, b2.w, b2.h]).toEqual([100, 200, 3000000, 2000000]);
    const t2 = s.shapes.find((x) => x.placeholder?.type === "title")!.text!.paragraphs[0].runs[0];
    expect(t2).toMatchObject({ italic: true, color: "rgb(255,0,0)", size: 40 });
  });

  it("adds, duplicates, moves and deletes slides", async () => {
    const doc = await PptxDocument.load(sample());
    const layout = doc.layoutOf(doc.slides[1].part)!;
    const added = edit.addSlide(doc, layout, 0);
    expect(doc.slides.map((s) => s.part)[1]).toBe(added);
    const sc = buildScene(doc, added, { showPrompts: true });
    expect(sc.shapes.filter((s) => s.owner === "slide").map((s) => s.text?.prompt)).toEqual(["Click to add title", "Click to add text"]);
    const dup = edit.duplicateSlide(doc, 2);
    expect(doc.slides[3].part).toBe(dup);
    edit.moveSlide(doc, 3, 0);
    expect(doc.slides[0].part).toBe(dup);
    edit.deleteSlide(doc, 4); // original slide 3 (shapes)
    const saved = await doc.pkg.save();
    const re = await PptxDocument.load(saved);
    expect(re.slides).toHaveLength(4);
    expect(texts(buildScene(re, re.slides[0].part))[0]).toBe("Agenda");
    const files = Object.keys(unzipSync(saved));
    expect(files).toContain(added.substring(1));
    const ct = new TextDecoder().decode(unzipSync(saved)["[Content_Types].xml"]);
    expect(ct).toContain(`PartName="${added}"`);
  });

  it("inserts shapes, text boxes and pictures", async () => {
    const doc = await PptxDocument.load(sample());
    const part = doc.slides[0].part;
    edit.insertShape(doc, part, "ellipse", { x: 0, y: 0, w: 914400, h: 914400 }, "Hi");
    edit.insertTextBox(doc, part, { x: 0, y: 0, w: 914400, h: 400000 }, "Note");
    const png = new Uint8Array(readFileSync(new URL("./fixtures/sample.pptx", import.meta.url))).slice(0, 10);
    edit.insertPicture(doc, part, png, "png", { x: 0, y: 0, w: 100, h: 100 });
    const re = await PptxDocument.load(await doc.pkg.save());
    const s = buildScene(re, re.slides[0].part);
    const own = s.shapes.filter((x) => x.owner === "slide");
    expect(own.map((x) => x.kind)).toEqual(["shape", "shape", "shape", "shape", "picture"]);
    expect(own[2].geometry.preset).toBe("ellipse");
    expect(own[2].text!.paragraphs[0].runs[0].color).toBe("rgb(255,255,255)");
    expect(own[3].text!.paragraphs[0].runs[0].text).toBe("Note");
  });
});

import { blankPresentation } from "../src/model/template";
import { writeFileSync, mkdirSync } from "node:fs";

describe("blank presentation", () => {
  it("builds a valid deck we can edit", async () => {
    const doc = await PptxDocument.load(blankPresentation());
    expect(doc.slides).toHaveLength(1);
    const s = buildScene(doc, doc.slides[0].part, { showPrompts: true });
    const own = s.shapes.filter((x) => x.owner === "slide");
    expect(own.map((x) => x.text?.prompt)).toEqual(["Click to add title", "Click to add subtitle"]);
    expect(own[0].text!.paragraphs[0].endSize).toBe(60);
    const layouts = doc.layoutsOfMaster(doc.masters()[0]);
    expect(layouts.map((l) => doc.layoutName(l))).toEqual(["Title Slide", "Title and Content", "Title Only", "Blank"]);
    edit.addSlide(doc, layouts[1], 0);
    const s2 = buildScene(doc, doc.slides[1].part, { showPrompts: true });
    expect(s2.shapes.filter((x) => x.owner === "slide").map((x) => x.text?.prompt)).toEqual(["Click to add title", "Click to add text"]);
    mkdirSync("/tmp/slides-out", { recursive: true });
    writeFileSync("/tmp/slides-out/blank.pptx", await doc.pkg.save());
  });
});

describe("changes the slide engine has no command for", () => {
  it("inserts a table and hides a slide, and both survive a save", async () => {
    const doc = await PptxDocument.load(sample());
    const part = doc.slides[0].part;
    edit.insertTable(doc, part, 3, 4, { x: 914400, y: 914400, w: 8 * 914400, h: 3 * 457200 });
    edit.setSlideHidden(doc, part, true);
    const again = await PptxDocument.load(await doc.pkg.save());
    const s = buildScene(again, again.slides[0].part);
    const table = s.shapes.find((x) => x.kind === "table")!;
    expect(table).toBeTruthy();
    expect(table.table!.rows).toHaveLength(3);
    expect(table.table!.rows[0].cells).toHaveLength(4);
    expect(again.slideXml(again.slides[0].part).getAttribute("show")).toBe("0");
  });
});
