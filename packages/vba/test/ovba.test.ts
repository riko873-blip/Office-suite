import { describe, expect, it } from "vitest";
import { existsSync, readdirSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { OpcPackage } from "@office/ooxml";
import { Runtime, decompress, readVbaProject, visibleCode } from "../src";

const hex = (s: string) => Uint8Array.from(s.trim().split(/\s+/).map((h) => parseInt(h, 16)));
const text = (b: Uint8Array) => new TextDecoder("latin1").decode(b);

describe("decompress", () => {
  it("handles a literal-only chunk", () => {
    const c = hex("01 19 B0 00 61 62 63 64 65 66 67 68 00 69 6A 6B 6C 6D 6E 6F 70 00 71 72 73 74 75 76 2E");
    expect(text(decompress(c))).toBe("abcdefghijklmnopqrstuv.");
  });
  it("handles a copy token", () => {
    // "abc" then copy(offset 3, length 6)
    expect(text(decompress(hex("01 05 B0 08 61 62 63 03 20")))).toBe("abcabcabc");
  });
  it("rejects a bad signature", () => {
    expect(() => decompress(hex("02 00 00"))).toThrow();
  });
});

// Real workbooks are private and never committed. Point OFFICE_SAMPLES at a
// folder of .xlsm files to run these checks locally.
const samples = process.env.OFFICE_SAMPLES;
describe.skipIf(!samples || !existsSync(samples))("real .xlsm files", () => {
  const files = samples ? readdirSync(samples).filter((f) => /\.xlsm$/i.test(f)) : [];
  for (const f of files) {
    it(`extracts every module from ${f}`, () => {
      const pkg = OpcPackage.load(new Uint8Array(readFileSync(join(samples!, f))));
      const bin = pkg.getBytes("xl/vbaProject.bin");
      expect(bin).toBeDefined();
      const proj = readVbaProject(bin!);
      expect(proj.modules.length).toBeGreaterThan(0);
      for (const m of proj.modules) {
        expect(m.source).toMatch(/Attribute VB_Name = "/);
        expect(visibleCode(m.source)).not.toMatch(/^Attribute VB_/m);
      }
      // Every module parses and module-level constants evaluate.
      const rt = new Runtime(proj.modules.map((m) => ({ name: m.name, kind: m.kind, source: m.source })));
      expect(rt.listMacros().length).toBeGreaterThan(0);
    });
  }
});
