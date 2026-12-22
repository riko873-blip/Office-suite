import { describe, expect, it } from "vitest";
import { nextCase, SLIDES_SHORTCUTS } from "../src/shortcuts";

describe("Shift+F3 change case", () => {
  it("cycles lowercase, UPPERCASE, Capitalize Each Word", () => {
    expect(nextCase("Quarterly Review")).toBe("quarterly review");
    expect(nextCase("quarterly review")).toBe("QUARTERLY REVIEW");
    expect(nextCase("QUARTERLY REVIEW")).toBe("Quarterly Review");
  });
  it("sends mixed case to UPPERCASE first", () => {
    expect(nextCase("hello World")).toBe("HELLO WORLD");
  });
  it("keeps apostrophes inside words", () => {
    expect(nextCase("DON'T STOP")).toBe("Don't Stop");
  });
});

describe("shortcut list", () => {
  it("lists every PowerPoint shortcut once per section", () => {
    for (const s of SLIDES_SHORTCUTS) {
      const keys = s.items.map(([k]) => k);
      expect(new Set(keys).size, s.title).toBe(keys.length);
    }
    const all = SLIDES_SHORTCUTS.flatMap((s) => s.items.map(([k]) => k)).join(" ");
    for (const k of ["Ctrl+M", "Ctrl+D", "F5", "Shift+F5", "Ctrl+F", "Ctrl+H", "Shift+F3", "Ctrl+=", "Ctrl+L", "Ctrl+E", "Ctrl+R", "Ctrl+J", "B or .", "W or ,", "Number+Enter"]) expect(all).toContain(k);
  });
});
