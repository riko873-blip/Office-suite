import type { Command } from "prosemirror-state";
import { schema, type PropList } from "../docx/schema";
import { setSectChild } from "../docx/section";
import { withProp } from "../docx/ppr";

export const SYMBOLS = ["©", "®", "™", "§", "¶", "€", "£", "¥", "°", "±", "×", "÷", "≠", "≤", "≥", "≈", "∞", "√", "µ", "½", "¼", "¾", "•", "…", "–", "—", "←", "→", "↑", "↓", "✓", "★"];
export const EMOJI = ["😀", "😂", "😊", "😍", "👍", "👏", "🙏", "🎉", "❤️", "🔥", "✅", "❌", "⭐", "📌", "📅", "📞", "✉️", "💡", "⚠️", "➡️"];

export const insertText = (text: string): Command => (state, dispatch) => {
  if (dispatch) dispatch(state.tr.insertText(text).scrollIntoView());
  return true;
};

export const insertColumnBreak: Command = (state, dispatch) => {
  const node = schema.nodes.opaque_inline.create({ xml: '<w:r><w:br w:type="column"/></w:r>', text: "", kind: "br" });
  if (dispatch) dispatch(state.tr.replaceSelectionWith(node).scrollIntoView());
  return true;
};

/**
 * Section break: split the paragraph at the cursor; the first half ends the
 * section, so it carries a copy of the document's page setup with the break type.
 */
export function insertSectionBreak(kind: "nextPage" | "continuous" | "evenPage" | "oddPage", bodySectPr: () => string | null): Command {
  return (state, dispatch) => {
    const { $from } = state.selection;
    if ($from.parent.type !== schema.nodes.paragraph) return false;
    if (dispatch) {
      const tr = state.tr.deleteSelection();
      const pos = tr.selection.from;
      const $pos = tr.doc.resolve(pos);
      const para = $pos.parent;
      tr.split(pos, 1, [{ type: schema.nodes.paragraph, attrs: { ...para.attrs, pPr: (para.attrs.pPr as PropList).filter(([n]) => n !== "sectPr") } }]);
      // The paragraph before the split point ends the section.
      const firstPos = $pos.before();
      const first = tr.doc.nodeAt(firstPos)!;
      const sect = setSectChild(bodySectPr(), "type", `<w:type w:val="${kind}"/>`);
      tr.setNodeMarkup(firstPos, undefined, { ...first.attrs, pPr: withProp(first.attrs.pPr ?? [], "sectPr", sect) });
      dispatch(tr.scrollIntoView());
    }
    return true;
  };
}

const pad = (n: number) => String(n).padStart(2, "0");

export function dateFormats(d = new Date()): string[] {
  const long = d.toLocaleDateString(undefined, { weekday: "long", year: "numeric", month: "long", day: "numeric" });
  const medium = d.toLocaleDateString(undefined, { year: "numeric", month: "long", day: "numeric" });
  const short = d.toLocaleDateString();
  const iso = `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  const time = d.toLocaleTimeString(undefined, { hour: "numeric", minute: "2-digit" });
  return [short, long, medium, iso, `${short} ${time}`, time];
}
