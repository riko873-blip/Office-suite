import { describe, expect, it } from "vitest";
import { formatValue as fv, formatGeneral, isDateFormat } from "../src";

const x = (v: number | string | boolean, f: string, mode: "excel" | "vba" = "excel") => fv(v, f, { mode }).text;
// 2026-03-05 14:07:09 as an Excel/OLE serial
const D = 46086 + (14 * 3600 + 7 * 60 + 9) / 86400;

describe("numbers", () => {
  it.each([
    [1234.567, "0", "1235"], [1234.567, "0.0", "1234.6"], [1234.567, "#,##0", "1,235"], [1234.567, "#,##0.00", "1,234.57"],
    [0.256, "0%", "26%"], [0.256, "0.0%", "25.6%"], [-5, "0.0", "-5.0"], [-5, "0.0;[Red]-0.0;-", "-5.0"], [0, "0.0;[Red]-0.0;-", "-"],
    [7, "0000", "0007"], [0.5, "#.##", ".5"], [12345678, "#,##0,", "12,346"], [1234.5, "$#,##0.00", "$1,234.50"],
    [-1234.5, '"$"#,##0.00_);("$"#,##0.00)', "($1,234.50)"], [12345, "0.00E+00", "1.23E+04"], [0.00012, "0.0E+0", "1.2E-4"],
    [5551234567, "000-000-0000", "555-123-4567"], [1.005, "0.00", "1.01"], [-0.001, "0.00", "0.00"], [0.75, "# ?/?", " 3/4"],
    [1.5, "# ?/?", "1 1/2"], [42, '0" pcs"', "42 pcs"], [3, "@", "3"],
  ])("%s with %s -> %s", (v, f, want) => expect(x(v, f)).toBe(want));
  it("conditional sections", () => {
    expect(x(150, "[>100]0.0;0")).toBe("150.0");
    expect(x(50, "[>100]0.0;0")).toBe("50");
  });
  it("colors", () => expect(fv(-1, "0;[Red]-0").color).toBe("red"));
});

describe("dates", () => {
  it.each([
    ["dd-mmm", "05-Mar"], ["dd-mmm-yyyy", "05-Mar-2026"], ["dd-mmm-yyyy hh:mm", "05-Mar-2026 14:07"], ["ddd dd-mmm", "Thu 05-Mar"],
    ["dddd", "Thursday"], ["yyyy-mm-dd", "2026-03-05"], ["m/d/yyyy", "3/5/2026"], ["h:mm AM/PM", "2:07 PM"], ["h:mm:ss", "14:07:09"],
    ["mmmm d, yyyy", "March 5, 2026"], ["[h]:mm", "1106078:07"],
  ])("%s", (f, want) => expect(x(D, f)).toBe(want));
  it("Excel 1900 leap bug", () => expect(x(60, "yyyy-mm-dd")).toBe("1900-02-29"));
  it("Excel serial 61", () => expect(x(61, "yyyy-mm-dd")).toBe("1900-03-01"));
  it("VBA serial 1", () => expect(x(1, "yyyy-mm-dd", "vba")).toBe("1899-12-31"));
  it("VBA nn minutes and named formats", () => {
    expect(x(D, "hh:nn", "vba")).toBe("14:07");
    expect(x(D, "Short Date", "vba")).toBe("3/5/2026");
    expect(x(D, "Long Date", "vba")).toBe("Thursday, March 5, 2026");
  });
  it("detects date formats", () => {
    expect(isDateFormat("dd-mmm-yyyy")).toBe(true);
    expect(isDateFormat("0.0")).toBe(false);
    expect(isDateFormat('"m"0')).toBe(false);
    expect(isDateFormat("General")).toBe(false);
  });
});

describe("general & text", () => {
  it("general", () => {
    expect(formatGeneral(1234.5)).toBe("1234.5");
    expect(formatGeneral(1 / 3)).toBe("0.333333333");
    expect(formatGeneral(123456789012)).toBe("1.23457E+11");
  });
  it("text sections", () => {
    expect(x("abc", '0;-0;0;"<"@">"')).toBe("<abc>");
    expect(x("abc", "0.0")).toBe("abc");
  });
  it("booleans", () => {
    expect(x(true, "0")).toBe("TRUE");
    expect(x(true, "Yes/No", "vba")).toBe("Yes");
  });
});
