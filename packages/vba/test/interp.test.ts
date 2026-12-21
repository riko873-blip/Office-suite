import { describe, expect, it } from "vitest";
import { Runtime, VbArray, VbDate, toStr, type VbaHost, type Value, type VbObject, VbaError } from "../src";

function run(code: string, entry = "Main", host?: VbaHost): Value {
  const rt = new Runtime([{ name: "Module1", kind: "standard", source: code }], host);
  return rt.run(entry);
}
const fn = (body: string) => run(`Function Main()\n${body}\nEnd Function`);

describe("expressions", () => {
  it("arithmetic and precedence", () => {
    expect(fn("Main = 2 + 3 * 4 ^ 2 / 8")).toBe(8);
    expect(fn("Main = -2 ^ 2")).toBe(-4);
    expect(fn("Main = 7 \\ 2 + 7 Mod 3")).toBe(4);
    expect(fn('Main = "a" & 1 & True')).toBe("a1True");
    expect(fn('Main = "1" + 2')).toBe(3);
    expect(fn('Main = "1" + "2"')).toBe("12");
  });
  it("comparison and logic", () => {
    expect(fn('Main = ("abc" < "abd") And Not (1 > 2)')).toBe(true);
    expect(fn("Main = 6 And 3")).toBe(2);
    expect(fn('Main = "ABC" Like "A?C"')).toBe(true);
    expect(fn('Main = "x12" Like "x##"')).toBe(true);
    expect(fn('Main = "b" Like "[!a]"')).toBe(true);
  });
  it("integer types round like VBA", () => {
    expect(fn("Dim x As Long: x = 2.5: Main = x")).toBe(2);
    expect(fn("Dim x As Long: x = 3.5: Main = x")).toBe(4);
    expect(fn("Main = CInt(-2.5)")).toBe(-2);
  });
  it("dates", () => {
    expect(toStr(fn("Main = DateSerial(2026, 2, 30)"))).toBe("3/2/2026");
    expect(fn("Main = Weekday(DateSerial(2026, 12, 21), vbMonday)")).toBe(1);
    expect(fn('Main = Format$(DateSerial(2026, 3, 5), "ddd dd-mmm-yyyy")')).toBe("Thu 05-Mar-2026");
    expect(fn("Main = DateDiff(\"d\", #1/1/2026#, #3/1/2026#)")).toBe(59);
    expect(fn("Main = Format(#1/31/2026# + 1, \"yyyy-mm-dd\")")).toBe("2026-02-01");
    expect(toStr(fn("Main = DateAdd(\"m\", 1, #1/31/2026#)"))).toBe("2/28/2026");
  });
  it("strings", () => {
    expect(fn('Main = Mid$("Hello", 2, 3) & Left("abc", 1) & Right$("xyz", 2)')).toBe("ellayz");
    expect(fn('Main = InStr(1, "aXbX", "x", vbTextCompare)')).toBe(2);
    expect(fn('Main = InStr("abc", "c")')).toBe(3);
    expect(fn('Main = InStrRev("a.b.c", ".")')).toBe(4);
    expect(fn('Main = Replace("a-b-c", "-", "+")')).toBe("a+b+c");
    expect(fn('Main = UBound(Split("a,b,c", ","))')).toBe(2);
    expect(fn('Main = Join(Array(1, 2, 3), "|")')).toBe("1|2|3");
    expect(fn('Main = Trim$("  x  ") & "|"')).toBe("x|");
    expect(fn('Main = Format(1234.5, "#,##0.0")')).toBe("1,234.5");
    expect(fn('Main = Format(0.256, "0%")')).toBe("26%");
    expect(fn('Main = Format(7, "0000")')).toBe("0007");
    expect(fn("Main = CStr(1/3)")).toBe("0.333333333333333");
    expect(fn('Main = Val("12abc")')).toBe(12);
  });
});

describe("statements", () => {
  it("loops", () => {
    expect(fn("Dim i As Long, s As Long\nFor i = 1 To 10 Step 2: s = s + i: Next i\nMain = s")).toBe(25);
    expect(fn("Dim i As Long, s As Long\nFor i = 10 To 1 Step -1\nIf i = 5 Then Exit For\ns = s + i\nNext\nMain = s")).toBe(40);
    expect(fn("Dim i As Long\nDo While i < 5\ni = i + 1\nLoop\nMain = i")).toBe(5);
    expect(fn("Dim i As Long\nDo\ni = i + 1\nLoop Until i >= 3\nMain = i")).toBe(3);
    expect(fn("Dim i As Long\nWhile i < 4\ni = i + 2\nWend\nMain = i")).toBe(4);
    expect(fn("Dim v, s\nFor Each v In Array(1, 2, 3)\ns = s + v\nNext\nMain = s")).toBe(6);
  });
  it("select case", () => {
    const code = (x: string) => fn(`Select Case ${x}\nCase 1, 2: Main = "low"\nCase 3 To 5: Main = "mid"\nCase Is > 5: Main = "high"\nCase Else: Main = "neg"\nEnd Select`);
    expect(code("2")).toBe("low");
    expect(code("4")).toBe("mid");
    expect(code("9")).toBe("high");
    expect(code("-1")).toBe("neg");
  });
  it("single-line if with else", () => {
    expect(fn('If 1 > 2 Then Main = "a" Else Main = "b"')).toBe("b");
    expect(fn('Dim x: If True Then x = 1: Main = x + 1')).toBe(2);
  });
  it("arrays and ReDim Preserve", () => {
    expect(fn("Dim a() As Long\nReDim a(1 To 3)\na(3) = 7\nReDim Preserve a(1 To 5)\na(5) = 1\nMain = a(3) + a(5) + UBound(a)")).toBe(13);
    expect(fn("Dim a(1 To 2, 1 To 3) As Long\na(2, 3) = 9\nMain = a(2, 3) + UBound(a, 2)")).toBe(12);
    expect(fn("Dim a() As String\nOn Error Resume Next\nMain = UBound(a)\nMain = Err.Number")).toBe(9);
  });
  it("ByRef and ByVal", () => {
    const code = `
Sub Inc(x As Long): x = x + 1: End Sub
Sub IncV(ByVal x As Long): x = x + 1: End Sub
Sub Fill(a() As Long): a(1) = 42: End Sub
Function Main()
  Dim n As Long, arr(1 To 2) As Long
  Inc n: Inc n: IncV n
  Fill arr
  Main = n * 100 + arr(1)
End Function`;
    expect(run(code)).toBe(242);
  });
  it("recursion and optional args", () => {
    const code = `
Function Fact(ByVal n As Long) As Long
  If n <= 1 Then Fact = 1 Else Fact = n * Fact(n - 1)
End Function
Function Opt(Optional ByVal x As Long = 5, Optional y) As String
  Opt = x & "/" & IsMissing(y)
End Function
Function Main()
  Main = Fact(5) & " " & Opt() & " " & Opt(y:=1)
End Function`;
    expect(run(code)).toBe("120 5/True 5/False");
  });
  it("error handling", () => {
    const code = `
Function Main()
  On Error GoTo eh
  Dim x As Long
  x = 1 / 0
  Main = "no"
  Exit Function
eh:
  Main = "err " & Err.Number & ": " & Err.Description
End Function`;
    expect(run(code)).toBe("err 11: Division by zero");
    expect(fn("On Error Resume Next\nDim x As Long\nx = 1 / 0\nMain = Err.Number\nErr.Clear\nMain = Main & Err.Number")).toBe("110");
    expect(fn('On Error Resume Next\nErr.Raise 513, , "custom"\nMain = Err.Description')).toBe("custom");
  });
  it("goto", () => {
    expect(fn("Dim i As Long\nagain:\ni = i + 1\nIf i < 3 Then GoTo again\nMain = i")).toBe(3);
  });
  it("collections", () => {
    const code = `Function Main()
  Dim c As New Collection, v, s As String
  c.Add "a", "k1"
  c.Add "b", "K2"
  c.Add "z", Before:=1
  For Each v In c: s = s & v: Next
  On Error Resume Next
  c.Add "dup", "k1"
  Main = s & c("k2") & c.Count & Err.Number
End Function`;
    expect(run(code)).toBe("zabb3457");
  });
  it("user-defined types and module state", () => {
    const code = `
Private Type Pt
  X As Long
  Y As Long
End Type
Private total As Long
Public Const K As Long = 10
Sub Add(ByVal n As Long): total = total + n: End Sub
Function Main()
  Dim p As Pt
  p.X = 3: p.Y = 4
  Add p.X: Add p.Y
  Main = total + K
End Function`;
    expect(run(code)).toBe(17);
  });
  it("cross-module calls and class modules", () => {
    const rt = new Runtime([
      { name: "modA", kind: "standard", source: "Public counter As Long\nPublic Function Twice(ByVal x As Long) As Long\nTwice = x * 2\nEnd Function" },
      { name: "Counter", kind: "class", source: "Private n As Long\nPublic Sub Bump()\nn = n + 1\nEnd Sub\nPublic Property Get Value() As Long\nValue = n\nEnd Property" },
      { name: "modB", kind: "standard", source: "Function Main()\nDim c As Counter\nSet c = New Counter\nc.Bump: c.Bump\ncounter = 5\nMain = modA.Twice(c.Value) + Twice(1) + modA.counter\nEnd Function" },
    ]);
    expect(rt.run("Main")).toBe(11);
  });
  it("With blocks on host objects", () => {
    const log: string[] = [];
    const font: VbObject = { typeName: "Font", get: () => undefined, set: (n, _a, v) => { log.push(`font.${n}=${toStr(v)}`); } };
    const range: VbObject = {
      typeName: "Range",
      get: (n) => (n.toLowerCase() === "font" ? font : n === "" ? 5 : undefined),
      set: (n, _a, v) => { log.push(`range.${n || "Value"}=${toStr(v)}`); },
    };
    const host: VbaHost = {
      hasGlobal: (n) => ["range", "cells", "xlcenter"].includes(n.toLowerCase()),
      getGlobal: (n) => (n.toLowerCase() === "xlcenter" ? -4108 : range),
    };
    const code = `Sub Main()
  With Range("A1")
    .Value = "hi"
    .Font.Bold = True
    .HorizontalAlignment = xlCenter
  End With
  Cells(1, 2) = Range("A1") + 1
End Sub`;
    run(code, "Main", host);
    expect(log).toEqual(["range.Value=hi", "font.Bold=True", "range.HorizontalAlignment=-4108", "range.Value=6"]);
  });
  it("call statement with parenthesised single arg", () => {
    expect(fn('Dim c As New Collection\nc.Add ("x")\nMain = c(1)')).toBe("x");
  });
  it("reports undefined procedures", () => {
    expect(() => run("Sub Main()\nNope 1\nEnd Sub")).toThrow(VbaError);
  });
  it("arrays are copied on assignment", () => {
    expect(fn("Dim a, b\na = Array(1, 2)\nb = a\nb(0) = 9\nMain = a(0)")).toBe(1);
    expect(fn("Dim a\na = Array(1, 2)\nMain = IsArray(a) And TypeName(a) = \"Variant()\"")).toBe(true);
  });
  it("dates compare and add", () => {
    const d = fn("Main = #3/5/2026# + 1") as VbDate;
    expect(d).toBeInstanceOf(VbDate);
    expect(fn("Main = #3/5/2026# < #3/6/2026#")).toBe(true);
  });
});

void VbArray;
