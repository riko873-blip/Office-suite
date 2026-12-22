import type { Mark, Node as PMNode } from "prosemirror-model";
import { TextSelection, type Command, type EditorState } from "prosemirror-state";
import { attrsOf, bordersXml, mergeAttrs, propXml, withProp, type BorderKind } from "../docx/ppr";
import { schema, type PropList } from "../docx/schema";
import { activeMark, selectedParagraphs, setMark, setParaAttrs } from "./editor";

/** Change one <w:pPr> child on every selected paragraph. */
function updatePPr(name: string, fn: (xml: string | undefined, p: PMNode) => string | null): Command {
  return setParaAttrs((p) => {
    const list: PropList = p.attrs.pPr ?? [];
    return { pPr: withProp(list, name, fn(propXml(list, name), p)) };
  });
}

export const LINE_SPACINGS = [1, 1.15, 1.5, 2, 2.5, 3];

export const setLineSpacing = (mult: number): Command =>
  updatePPr("spacing", (xml) => mergeAttrs(xml, "spacing", { line: Math.round(mult * 240), lineRule: "auto" }));

/** Word's "Add/Remove Space Before/After Paragraph". */
export const toggleSpace = (side: "before" | "after"): Command => (state, dispatch) => {
  const first = selectedParagraphs(state)[0]?.node;
  const cur = attrsOf(propXml(first?.attrs.pPr, "spacing"))[side];
  const on = cur !== undefined && Number(cur) > 0;
  return updatePPr("spacing", (xml) => mergeAttrs(xml, "spacing", { [side]: on ? 0 : 240 }))(state, dispatch);
};

export const setSpacingPt = (side: "before" | "after", pt: number): Command =>
  updatePPr("spacing", (xml) => mergeAttrs(xml, "spacing", { [side]: Math.max(0, Math.round(pt * 20)) }));

export const setIndentPt = (side: "left" | "right" | "firstLine", pt: number): Command =>
  updatePPr("ind", (xml) => {
    if (side === "firstLine") {
      const v = Math.round(pt * 20);
      return mergeAttrs(xml, "ind", v >= 0 ? { firstLine: v, hanging: null } : { hanging: -v, firstLine: null });
    }
    return mergeAttrs(xml, "ind", { [side]: Math.round(pt * 20), [side === "left" ? "start" : "end"]: null });
  });

export function paraSpacing(state: EditorState | undefined) {
  const p = state ? selectedParagraphs(state)[0]?.node : undefined;
  const sp = attrsOf(propXml(p?.attrs.pPr, "spacing"));
  const ind = attrsOf(propXml(p?.attrs.pPr, "ind"));
  const pt = (v: string | undefined) => (v === undefined ? null : Number(v) / 20);
  return {
    line: sp.line && (!sp.lineRule || sp.lineRule === "auto") ? Number(sp.line) / 240 : null,
    before: pt(sp.before),
    after: pt(sp.after),
    left: pt(ind.left ?? ind.start),
    right: pt(ind.right ?? ind.end),
    firstLine: ind.hanging !== undefined ? -Number(ind.hanging) / 20 : pt(ind.firstLine),
    shading: attrsOf(propXml(p?.attrs.pPr, "shd")).fill ?? null,
  };
}

/** Increase/decrease indent: list level for list paragraphs, left indent by 0.5" otherwise. */
export function indentAny(delta: 1 | -1): Command {
  return setParaAttrs((p) => {
    if (p.attrs.numId) return { ilvl: Math.max(0, Math.min(8, (p.attrs.ilvl ?? 0) + delta)) };
    const list: PropList = p.attrs.pPr ?? [];
    const xml = propXml(list, "ind");
    const a = attrsOf(xml);
    const left = Number(a.left ?? a.start ?? 0);
    const next = Math.max(0, Math.round((left + delta * 720) / 720) * 720);
    return { pPr: withProp(list, "ind", mergeAttrs(xml, "ind", { left: next || null, start: null })) };
  });
}

export const setShading = (hex: string | null): Command =>
  updatePPr("shd", () => (hex ? `<w:shd w:val="clear" w:color="auto" w:fill="${hex.replace("#", "").toUpperCase()}"/>` : null));

export const setBorders = (kind: BorderKind): Command => updatePPr("pBdr", (xml) => bordersXml(kind, xml));

/** Sort the selected paragraphs by their text. */
export function sortParagraphs(descending: boolean): Command {
  return (state, dispatch) => {
    const paras = selectedParagraphs(state);
    if (paras.length < 2) return false;
    // Only sort a run of sibling paragraphs (not across table cells).
    const $first = state.doc.resolve(paras[0].pos);
    const parent = $first.parent;
    if (!paras.every(({ pos }) => state.doc.resolve(pos).parent === parent)) return false;
    const start = paras[0].pos;
    const last = paras[paras.length - 1];
    const end = last.pos + last.node.nodeSize;
    // Make sure nothing else sits between them.
    let inner = 0;
    state.doc.nodesBetween(start, end, (n, pos) => {
      if (state.doc.resolve(pos).parent === parent) inner++;
      return false;
    });
    if (inner !== paras.length) return false;
    const collator = new Intl.Collator(undefined, { numeric: true, sensitivity: "base" });
    const sorted = paras.map((p) => p.node).sort((a, b) => collator.compare(a.textContent, b.textContent) * (descending ? -1 : 1));
    if (dispatch) {
      const tr = state.tr.replaceWith(start, end, sorted);
      // Keep the sorted paragraphs selected, like Word.
      tr.setSelection(TextSelection.create(tr.doc, start + 1, start + sorted.reduce((n, p) => n + p.nodeSize, 0) - 1));
      dispatch(tr.scrollIntoView());
    }
    return true;
  };
}

export type CaseMode = "sentence" | "lower" | "upper" | "title" | "toggle";

function recase(text: string, mode: CaseMode, atSentenceStart: { v: boolean }): string {
  switch (mode) {
    case "lower":
      return text.toLowerCase();
    case "upper":
      return text.toUpperCase();
    case "toggle":
      return [...text].map((c) => (c === c.toUpperCase() ? c.toLowerCase() : c.toUpperCase())).join("");
    case "title":
      return text.toLowerCase().replace(/(^|[\s\-(“"])(\p{L})/gu, (_, a, b) => a + b.toUpperCase());
    case "sentence": {
      let out = "";
      for (const c of text.toLowerCase()) {
        if (atSentenceStart.v && /\p{L}/u.test(c)) {
          out += c.toUpperCase();
          atSentenceStart.v = false;
        } else {
          out += c;
          if (/[.!?]/.test(c)) atSentenceStart.v = true;
        }
      }
      return out;
    }
  }
}

/** Word's Change Case (Aa) for the selection, keeping formatting. */
export function changeCase(mode: CaseMode): Command {
  return (state, dispatch) => {
    const { from, to, empty } = state.selection;
    if (empty) return false;
    if (dispatch) {
      const tr = state.tr;
      const flag = { v: true };
      let lastBlock: PMNode | null = null;
      state.doc.nodesBetween(from, to, (node, pos, parent) => {
        if (!node.isText) return true;
        if (parent !== lastBlock) {
          flag.v = true;
          lastBlock = parent;
        }
        const s = Math.max(from, pos);
        const e = Math.min(to, pos + node.nodeSize);
        const text = node.text!.slice(s - pos, e - pos);
        const next = recase(text, mode, flag);
        // Case changes that alter length (e.g. ß -> SS) are skipped to keep positions stable.
        if (next !== text && next.length === text.length) tr.replaceWith(s, e, schema.text(next, node.marks));
        return false;
      });
      dispatch(tr);
    }
    return true;
  };
}

const SIZE_STEPS = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];

/** Grow/shrink font (Ctrl+Shift+> / <). defaultHp is the style's size in half-points. */
export function growFont(dir: 1 | -1, defaultHp: number): Command {
  return (state, dispatch) => {
    const cur = (activeMark(state, schema.marks.fontSize)?.attrs.hp as number | undefined) ?? defaultHp;
    const pt = cur / 2;
    let next: number;
    if (dir > 0) next = SIZE_STEPS.find((s) => s > pt) ?? Math.min(1638, pt + 10);
    else next = [...SIZE_STEPS].reverse().find((s) => s < pt) ?? Math.max(1, pt - 1);
    return setMark(schema.marks.fontSize, { hp: Math.round(next * 2) })(state, dispatch);
  };
}

/** Character formatting marks the format painter copies (not links). */
export function formatMarks(state: EditorState): readonly Mark[] {
  const { $from } = state.selection;
  const marks = state.storedMarks ?? $from.marks();
  return marks.filter((m) => m.type !== schema.marks.link);
}

export function applyFormat(marks: readonly Mark[], paraAttrs: Record<string, unknown> | null): Command {
  return (state, dispatch) => {
    const { from, to, empty } = state.selection;
    if (empty) return false;
    if (dispatch) {
      const tr = state.tr;
      for (const t of Object.values(schema.marks)) if (t !== schema.marks.link) tr.removeMark(from, to, t);
      for (const m of marks) tr.addMark(from, to, m);
      if (paraAttrs) {
        state.doc.nodesBetween(from, to, (n, pos) => {
          if (n.type === schema.nodes.paragraph) {
            tr.setNodeMarkup(pos, undefined, { ...n.attrs, ...paraAttrs });
            return false;
          }
          return true;
        });
      }
      dispatch(tr);
    }
    return true;
  };
}
