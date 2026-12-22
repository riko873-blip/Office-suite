import { beforeAll, describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { setXmlImplementation } from "@office/ooxml";
import { Runtime } from "@office/vba";
import { CellError, ExcelApp, Workbook, cellText, readXlsx, setDynamic, vbaToCell, writeXlsx } from "@office/sheets";
import { initFormulasSync } from "../src";

beforeAll(() => {
  setXmlImplementation({ DOMParser: DOMParser as never, XMLSerializer: XMLSerializer as never });
  initFormulasSync(readFileSync(new URL("../pkg/calc_bg.wasm", import.meta.url)));
});

function book() {
  const wb = new Workbook();
  const s1 = wb.addSheet("Sheet1");
  const s2 = wb.addSheet("Data Sheet");
  return { wb, s1, s2 };
}

const put = (ws: ReturnType<typeof book>["s1"], a1: string, v: string | number | boolean) => {
  const m = /^([A-Z]+)(\d+)$/.exec(a1)!;
  const col = [...m[1]].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  vbaToCell(ws, Number(m[2]), col, v);
  // Typed in the app, formulas are dynamic-array formulas like in Excel 365.
  setDynamic(ws, Number(m[2]), col);
};
const val = (ws: ReturnType<typeof book>["s1"], row: number, col: number) => {
  ws.workbook.recalc();
  return ws.getCell(row, col)?.v;
};

describe("formula engine", () => {
  it("calculates typed formulas and recalculates on edits", () => {
    const { wb, s1 } = book();
    put(s1, "A1", 2);
    put(s1, "A2", 3);
    put(s1, "A3", "=SUM(A1:A2)*10");
    expect(wb.calc).toBeDefined();
    expect(val(s1, 3, 1)).toBe(50);
    put(s1, "A1", 7);
    expect(val(s1, 3, 1)).toBe(100);
  });

  it("handles cross-sheet references, text, logic and errors", () => {
    const { s1, s2 } = book();
    put(s2, "B2", 10);
    put(s1, "A1", "='Data Sheet'!B2/4");
    put(s1, "A2", '=IF(A1>2,"big","small")&"!"');
    put(s1, "A3", "=1/0");
    put(s1, "A4", "=IFERROR(A3,-1)");
    put(s1, "A5", '=TEXT(45000,"yyyy-mm-dd")');
    put(s1, "A6", "=XLOOKUP(10,'Data Sheet'!B1:B3,'Data Sheet'!B1:B3)");
    expect(val(s1, 1, 1)).toBe(2.5);
    expect(val(s1, 2, 1)).toBe("big!");
    expect((val(s1, 3, 1) as CellError).code).toBe("#DIV/0!");
    expect(val(s1, 4, 1)).toBe(-1);
    expect(val(s1, 5, 1)).toBe("2023-03-15");
    expect(val(s1, 6, 1)).toBe(10);
  });

  it("spills dynamic arrays and supports LET and LAMBDA", () => {
    const { s1 } = book();
    put(s1, "A1", "=SEQUENCE(3,2)");
    put(s1, "D1", "=LET(x,5,y,6,x*y)");
    put(s1, "E1", "=REDUCE(0,SEQUENCE(4),LAMBDA(a,b,a+b*b))");
    put(s1, "F1", "=SUM(A1#)");
    expect(val(s1, 3, 2)).toBe(6);
    expect(val(s1, 1, 4)).toBe(30);
    expect(val(s1, 1, 5)).toBe(30);
    expect(val(s1, 1, 6)).toBe(21);
    // Shrink the spill: old cells empty out.
    put(s1, "A1", "=SEQUENCE(2)");
    expect(val(s1, 3, 2)).toBeUndefined();
    expect(val(s1, 2, 1)).toBe(2);
  });

  it("keeps working after structural changes and sheet renames", () => {
    const { wb, s1, s2 } = book();
    put(s2, "A1", 4);
    put(s1, "A1", "='Data Sheet'!A1+1");
    expect(val(s1, 1, 1)).toBe(5);
    s2.name = "Other";
    s1.getCell(1, 1)!.f = "Other!A1+2";
    wb.markDirty(s1);
    expect(val(s1, 1, 1)).toBe(6);
  });

  it("serves VBA: formulas written by macros, Evaluate and Calculate", () => {
    const { wb, s1 } = book();
    s1.codeName = "Sheet1";
    const app = new ExcelApp(wb, {});
    const rt = new Runtime([{ name: "M", kind: "standard", source: `
Function Go()
  Range("A1").Value = 5
  Range("A2").Formula = "=A1*2"
  Range("A1").Value = 6
  Go = Range("A2").Value & "|" & Application.Evaluate("SUM(1,2,3)") & "|" & [A2] & "|" & Range("A2").Text
End Function` }], app);
    expect(rt.run("Go")).toBe("12|6|12|12");
  });

  it("round-trips formulas through xlsx", () => {
    const { wb, s1 } = book();
    put(s1, "A1", 3);
    put(s1, "B1", "=A1^2");
    wb.recalc();
    const back = readXlsx(writeXlsx(wb));
    expect(back.sheets[0].getCell(1, 2)?.f).toBe("A1^2");
    expect(back.sheets[0].getCell(1, 2)?.v).toBe(9);
    expect(cellText(back.sheets[0], 1, 2)).toBe("9");
    put(back.sheets[0], "A1", 4);
    expect(val(back.sheets[0], 1, 2)).toBe(16);
  });
});
