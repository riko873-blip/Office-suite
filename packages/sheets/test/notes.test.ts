import { beforeAll, expect, it } from "vitest";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { setXmlImplementation } from "@office/ooxml";
import { Workbook, cellKey, readXlsx, shiftAxis, writeXlsx } from "../src";

beforeAll(() => setXmlImplementation({ DOMParser: DOMParser as never, XMLSerializer: XMLSerializer as never }));

it("round-trips notes and moves them with inserted rows", () => {
  const wb = new Workbook();
  const ws = wb.addSheet("S");
  ws.ensureCell(2, 2).v = 5;
  ws.notes.set(cellKey(2, 2), { text: "Check <this> & that\nline 2", author: "Erik" });
  const back = readXlsx(writeXlsx(wb));
  expect(back.sheets[0].notes.get(cellKey(2, 2))).toEqual({ text: "Check <this> & that\nline 2", author: "Erik" });
  shiftAxis(back.sheets[0], "row", 1, 2);
  expect(back.sheets[0].notes.get(cellKey(4, 2))?.text).toContain("Check");
  const again = readXlsx(writeXlsx(back));
  expect(again.sheets[0].notes.size).toBe(1);
});
