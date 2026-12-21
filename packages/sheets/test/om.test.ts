import { beforeAll, describe, expect, it } from "vitest";
import { existsSync, readFileSync, readdirSync } from "node:fs";
import { join } from "node:path";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { setXmlImplementation } from "@office/ooxml";
import { Runtime } from "@office/vba";
import { ExcelApp, Workbook, WorkbookSession, cellText, readXlsx, writeXlsx } from "../src";

beforeAll(() => setXmlImplementation({ DOMParser: DOMParser as never, XMLSerializer: XMLSerializer as never }));

function setup(code: string) {
  const wb = new Workbook();
  wb.addSheet("Sheet1").codeName = "Sheet1";
  wb.addSheet("Data").codeName = "Sheet2";
  const msgs: string[] = [];
  const app = new ExcelApp(wb, { msgBox: (p) => { msgs.push(p); return 1; } });
  const rt = new Runtime([{ name: "Module1", kind: "standard", source: code }], app);
  return { wb, app, rt, msgs, s1: wb.sheets[0], s2: wb.sheets[1] };
}

describe("Excel object model", () => {
  it("values, Cells, Offset, Resize, arrays", () => {
    const { rt, s1 } = setup(`Function Main()
  Range("A1").Value = "Name"
  Cells(2, 1).Value = 42
  Range("B1:C2").Value = 7
  Range("A1").Offset(2, 0).Value = "=A2*2"
  Dim a(1 To 2, 1 To 2)
  a(1, 1) = "x": a(2, 2) = True
  Range("E1").Resize(2, 2).Value = a
  Dim v: v = Range("B1:C2").Value
  Main = UBound(v, 1) & UBound(v, 2) & v(2, 2) & Cells(2, 1) + 1
End Function`);
    expect(rt.run("Main")).toBe("22743");
    expect(s1.getCell(1, 1)?.v).toBe("Name");
    expect(s1.getCell(3, 1)?.f).toBe("A2*2");
    expect(s1.getCell(2, 6)?.v).toBe(true);
  });
  it("typed text is parsed like Excel", () => {
    const { rt, s1, wb } = setup(`Sub Main()
  Range("A1").Value = "12.5"
  Range("A2").Value = "1/15/2026"
  Range("A3").NumberFormat = "@"
  Range("A3").Value = "007"
  Range("A4").Value = DateSerial(2026, 3, 5)
  Range("A5").Value = "'123"
End Sub`);
    rt.run("Main");
    expect(s1.getCell(1, 1)?.v).toBe(12.5);
    expect(typeof s1.getCell(2, 1)?.v).toBe("number");
    expect(s1.getCell(3, 1)?.v).toBe("007");
    expect(wb.styles.get(s1.getCell(4, 1)!.s).numFmt).toBe("m/d/yyyy");
    expect(cellText(s1, 4, 1)).toBe("3/5/2026");
    expect(s1.getCell(5, 1)?.v).toBe("123");
  });
  it("formatting: font, interior, borders, alignment, number format, merge", () => {
    const { rt, s1, wb } = setup(`Sub Main()
  With Range("A1:C2")
    .Font.Bold = True
    .Font.Color = RGB(255, 0, 0)
    .Interior.Color = RGB(0, 0, 255)
    .HorizontalAlignment = xlCenter
    .NumberFormat = "0.0"
    .Borders(xlEdgeBottom).LineStyle = xlContinuous
    .Borders(xlEdgeBottom).Weight = xlMedium
  End With
  Range("A4:C4").Merge
  Columns("B").ColumnWidth = 20
  Rows(3).RowHeight = 30
End Sub`);
    rt.run("Main");
    const st = (r: number, c: number) => wb.styles.get(s1.getCell(r, c)!.s);
    expect(st(1, 1).font.bold).toBe(true);
    expect(st(1, 1).font.color?.rgb).toBe("FFFF0000");
    expect(st(2, 3).fill.fg?.rgb).toBe("FF0000FF");
    expect(st(1, 2).alignment.horizontal).toBe("center");
    expect(st(2, 2).border.bottom?.style).toBe("medium");
    expect(st(1, 2).border.bottom).toBeUndefined();
    expect(s1.merges).toEqual([{ r1: 4, c1: 1, r2: 4, c2: 3 }]);
    expect(s1.cols.get(2)?.width).toBe(20);
    expect(s1.rows.get(3)?.height).toBe(30);
  });
  it("End, UsedRange, Rows.Count idioms", () => {
    const { rt } = setup(`Function Main()
  Dim i As Long
  For i = 1 To 10: Cells(i, 2).Value = i: Next
  Cells(1, 5).Value = "x"
  Main = Cells(Rows.Count, 2).End(xlUp).Row & "," & Cells(1, Columns.Count).End(xlToLeft).Column & "," & ActiveSheet.UsedRange.Address & "," & Range("B1").End(xlDown).Row
End Function`);
    expect(rt.run("Main")).toBe("10,5,$B$1:$E$10,10");
  });
  it("sheets, names, document modules", () => {
    const wb = new Workbook();
    const ws = wb.addSheet("Setup");
    ws.codeName = "shSetup";
    wb.names.push({ name: "set_Title", ref: "Setup!$C$4" });
    const app = new ExcelApp(wb);
    const rt = new Runtime([{ name: "Module1", kind: "standard", source: `Function Main()
  ThisWorkbook.Names("set_Title").RefersToRange.Value = "Hello"
  Dim w As Worksheet
  Set w = Worksheets.Add(After:=Worksheets(Worksheets.Count))
  w.Name = "Report"
  w.Visible = xlSheetHidden
  shSetup.Range("A1").Value = 1
  Main = Range("set_Title").Value & Worksheets.Count & Worksheets("Report").Index & shSetup.Name
End Function` }], app);
    expect(rt.run("Main")).toBe("Hello22Setup");
    expect(wb.sheet("Report")?.state).toBe("hidden");
  });
  it("buttons and shapes survive save", () => {
    const { rt, s1, wb } = setup(`Sub Main()
  Dim b, s
  Set b = ActiveSheet.Buttons.Add(10, 10, 100, 25)
  b.Caption = "Run it"
  b.OnAction = "Main"
  b.Name = "btnRun"
  Set s = ActiveSheet.Shapes.AddShape(5, 10, 50, 80, 20)
  s.Fill.ForeColor.RGB = RGB(200, 230, 200)
  s.TextFrame.Characters.Text = "Card"
End Sub`);
    rt.run("Main");
    expect(s1.shapes.map((x) => x.name)).toEqual(["btnRun", "Rounded Rectangle 2"]);
    const back = readXlsx(writeXlsx(wb));
    const drawing = back.source!.getText("xl/drawings/drawing1.xml")!;
    expect(drawing).toContain('macro="Main"');
    expect(drawing).toContain("Run it");
    expect(drawing).toContain("C8E6C8");
  });
});

const samples = process.env.OFFICE_SAMPLES;
describe.skipIf(!samples || !existsSync(samples))("real macros", () => {
  for (const f of samples ? readdirSync(samples).filter((x) => /\.xlsm$/i.test(x)) : []) {
    it(`${f}: Workbook_Open, ProcessRawData, BuildSchedule`, () => {
      const msgs: string[] = [];
      const s = WorkbookSession.open(new Uint8Array(readFileSync(join(samples!, f))), f, { msgBox: (p) => { msgs.push(p); return 1; } });
      expect(s.fireOpen()?.ok ?? true).toBe(true);
      for (const m of ["ProcessRawData", "BuildSchedule"]) {
        const r = s.run(m);
        expect(r.error).toBeUndefined();
      }
      expect(msgs.some((m) => /Schedule built/.test(m))).toBe(true);
      expect(readXlsx(s.save()).sheets.length).toBe(s.workbook.sheets.length);
    }, 120_000);
  }
});
