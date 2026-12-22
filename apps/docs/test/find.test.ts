import { describe, expect, it } from "vitest";
import { EditorState } from "prosemirror-state";
import { schema } from "../src/docx/schema";
import { findMatches, findPlugin, goTo, replaceAll, replaceCurrent, setFind, findKey } from "../src/ui/find";

const p = (...parts: Parameters<typeof schema.text>[0][]) => schema.nodes.paragraph.create(null, parts.map((t) => schema.text(t)));
const doc = schema.nodes.doc.create(null, [
  schema.nodes.paragraph.create(null, [schema.text("The cat sat. "), schema.text("Cat", [schema.marks.bold.create()]), schema.text(" again")]),
  p("concatenate the CAT"),
]);

describe("find and replace", () => {
  it("finds case-insensitively across differently formatted text", () => {
    expect(findMatches(doc, { query: "cat", matchCase: false, wholeWord: false })).toHaveLength(4);
    expect(findMatches(doc, { query: "cat", matchCase: true, wholeWord: false })).toHaveLength(2);
    expect(findMatches(doc, { query: "cat", matchCase: false, wholeWord: true })).toHaveLength(3);
  });

  it("replaces one, then all, keeping formatting", () => {
    let state = EditorState.create({ doc, plugins: [findPlugin()] });
    state = state.apply(setFind(state.tr, { query: "cat", wholeWord: true }));
    expect(findKey.getState(state)!.matches).toHaveLength(3);
    state = state.apply(goTo(state, 1)!);
    state = state.apply(replaceCurrent(state, "Dog")!);
    expect(state.doc.firstChild!.textContent).toBe("The cat sat. Dog again");
    let bold = false;
    state.doc.firstChild!.forEach((n) => { if (n.text === "Dog") bold = n.marks.some((m) => m.type.name === "bold"); });
    expect(bold).toBe(true);
    const r = replaceAll(state, "bird")!;
    expect(r.count).toBe(2);
    state = state.apply(r.tr);
    expect(state.doc.textContent).toBe("The bird sat. Dog againconcatenate the bird");
    expect(findKey.getState(state)!.matches).toHaveLength(0);
  });
});
