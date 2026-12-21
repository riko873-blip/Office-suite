import { beforeAll, describe, expect, it } from "vitest";
import { existsSync, readFileSync, readdirSync, writeFileSync, mkdirSync } from "node:fs";
import { join } from "node:path";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { setXmlImplementation } from "@office/ooxml";
import { CellError, Workbook, readXlsx, writeXlsx, parseRange, formatRange, colToLetters, lettersToCol, resolveColor } from "../src";

beforeAll(() => setXmlImplementation({ DOMParser: DOMParser as never, XMLSerializer: XMLSerializer as never }));

describe("addresses", () => {
  it("columns", () => {
    expect(colToLetters(1)).toBe("A");
    expect(colToLetters(28)).toBe("AB");
    expect(colToLetters(16384)).toBe("XFD");
    expect(lettersToCol("XFD")).toBe(16384);
  });
  it("ranges", () => {
    expect(parseRange("$B$2:A1")).toEqual({ r1: 1, c1: 1, r2: 2, c2: 2 });
    expect(formatRange(parseRange("C:D")!)).toBe("C:D");
    expect(formatRange(parseRange("3:5")!)).toBe("3:5");
  });
  it("theme tint", () => expect(resolveColor({ theme: 4, tint: 0.3999755851924192 })).toBe("8FAADC"));
});

describe("new workbook", () => {
  it("writes and reads back values, styles, merges, names", () => {
    const wb = new Workbook();
    const ws = wb.addSheet("Data");
    ws.setValue(1, 1, "Hello & <world>");
    ws.setValue(2, 1, 42.5);
    ws.setValue(3, 1, true);
    ws.setValue(4, 1, new CellError("#N/A"));
    ws.setValue(5, 1, 3, "A2*2");
    const bold = wb.styles.derive(0, (s) => ({ ...s, font: { ...s.font, bold: true, color: { rgb: "FFFF0000" } }, numFmt: "0.0", fill: { pattern: "solid", fg: { rgb: "FFFFFF00" } } }));
    ws.ensureCell(2, 1).s = bold;
    ws.merges.push(parseRange("B1:C2")!);
    ws.cols.set(2, { width: 20 });
    ws.rows.set(3, { height: 30 });
    ws.view.frozenRows = 1;
    ws.view.showGridLines = false;
    ws.shapes.push({ id: 1, name: "Button 1", kind: "button", left: 10, top: 10, width: 100, height: 24, text: "Run", macro: "Main" });
    wb.addSheet("Hidden").state = "veryHidden";
    wb.names.push({ name: "myName", ref: "Data!$A$1" });
    const bytes = writeXlsx(wb);
    const back = readXlsx(bytes);
    const d = back.sheet("Data")!;
    expect(d.getCell(1, 1)?.v).toBe("Hello & <world>");
    expect(d.getCell(2, 1)?.v).toBe(42.5);
    expect(d.getCell(3, 1)?.v).toBe(true);
    expect((d.getCell(4, 1)?.v as CellError).code).toBe("#N/A");
    expect(d.getCell(5, 1)?.f).toBe("A2*2");
    const st = back.styles.get(d.getCell(2, 1)!.s);
    expect(st.font.bold).toBe(true);
    expect(st.numFmt).toBe("0.0");
    expect(st.fill.fg?.rgb).toBe("FFFFFF00");
    expect(d.merges).toHaveLength(1);
    expect(d.cols.get(2)?.width).toBe(20);
    expect(d.rows.get(3)?.height).toBe(30);
    expect(d.view.frozenRows).toBe(1);
    expect(d.view.showGridLines).toBe(false);
    expect(back.sheet("Hidden")?.state).toBe("veryHidden");
    expect(back.names[0]).toMatchObject({ name: "myName", ref: "Data!$A$1" });
    expect(back.source!.list().some((p) => p.includes("drawings/drawing1.xml"))).toBe(true);
  });
});

const samples = process.env.OFFICE_SAMPLES;
describe.skipIf(!samples || !existsSync(samples))("real workbooks round-trip", () => {
  const files = samples ? readdirSync(samples).filter((f) => /\.xls[xm]$/i.test(f)) : [];
  for (const f of files) {
    it(f, () => {
      const wb = readXlsx(new Uint8Array(readFileSync(join(samples!, f))), f);
      expect(wb.vbaProject).toBeDefined();
      const out = writeXlsx(wb);
      if (process.env.OFFICE_OUT) { mkdirSync(process.env.OFFICE_OUT, { recursive: true }); writeFileSync(join(process.env.OFFICE_OUT, f), out); }
      const back = readXlsx(out, f);
      expect(back.sheets.map((s) => [s.name, s.state, s.codeName])).toEqual(wb.sheets.map((s) => [s.name, s.state, s.codeName]));
      const byName = (a: { name: string }, b: { name: string }) => a.name.localeCompare(b.name);
      expect([...back.names].sort(byName)).toEqual([...wb.names].sort(byName));
      expect(back.vbaProject).toEqual(wb.vbaProject);
      wb.sheets.forEach((ws, i) => {
        const b = back.sheets[i];
        expect(b.cells.size).toBe(ws.cells.size);
        for (const [k, c] of ws.cells) {
          const bc = b.cells.get(k)!;
          expect(bc.v).toEqual(c.v);
          expect(back.styles.get(bc.s)).toEqual(wb.styles.get(c.s));
        }
        expect(b.merges).toEqual(ws.merges);
        expect(b.validations).toEqual(ws.validations);
        expect(b.view).toEqual(ws.view);
      });
    });
  }
});
