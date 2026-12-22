import { describe, expect, it } from "vitest";
import { shiftFormula, toFileFormula, fromFileFormula, toEngineFormula } from "../src";
it("shifts", () => {
  expect(shiftFormula("SUM(A1:B2)*$C$3+C$4+$D5", 2, 1)).toBe("SUM(B3:C4)*$C$3+D$4+$D7");
  expect(shiftFormula('IF(A1="B2",LOG10(A1),Sheet2!A1)', 1, 0)).toBe('IF(A2="B2",LOG10(A2),Sheet2!A2)');
  expect(shiftFormula("SUM(A:A)+SUM(1:1)+'My Sheet'!B2", 1, 1)).toBe("SUM(B:B)+SUM(2:2)+'My Sheet'!C3");
  expect(shiftFormula("A1", -1, 0)).toBe("#REF!");
  expect(toFileFormula("SUM(A1#)+XLOOKUP(1,B:B,C:C)+FILTER(A1:A3,B1:B3)")).toBe("SUM(_xlfn.ANCHORARRAY(A1))+_xlfn.XLOOKUP(1,B:B,C:C)+_xlfn._xlws.FILTER(A1:A3,B1:B3)");
  expect(fromFileFormula("SUM(_xlfn.ANCHORARRAY(A1))+_xlfn.XLOOKUP(1,B:B,C:C)+_xlfn._xlws.FILTER(A1:A3,B1:B3)")).toBe("SUM(A1#)+XLOOKUP(1,B:B,C:C)+FILTER(A1:A3,B1:B3)");
  expect(toEngineFormula('SUM(Sheet2!B3#)&"#"')).toBe('SUM(ANCHORARRAY(Sheet2!B3))&"#"');
});

import { adjustFormulaForShift as adj } from "../src/formula-text";
describe("adjustFormulaForShift", () => {
  it("moves, shrinks and breaks references", () => {
    expect(adj("=SUM(A1:A10)+B5", "S", "S", "row", 3, 2)).toBe("=SUM(A1:A12)+B7");
    expect(adj("=SUM(A1:A10)+B5", "S", "S", "row", 4, -2)).toBe("=SUM(A1:A8)+#REF!");
    expect(adj("=Other!C3+C3", "S", "Other", "col", 2, 1)).toBe("=Other!D3+C3");
    expect(adj("='My Sheet'!$B$2", "S", "my sheet", "col", 1, 1)).toBe("='My Sheet'!$C$2");
    expect(adj("=\"A5\"&A5", "S", "S", "row", 1, 1)).toBe("=\"A5\"&A6");
  });
});
