import type { Mark } from "prosemirror-model";
import { TextSelection, type Command, type EditorState } from "prosemirror-state";
import { schema } from "../docx/schema";

/** The link under the cursor and the range it covers. */
export function linkAt(state: EditorState): { mark: Mark; from: number; to: number } | null {
  const { $from } = state.selection;
  const type = schema.marks.link;
  const mark = type.isInSet($from.marks()) ?? ($from.nodeAfter ? type.isInSet($from.nodeAfter.marks) : undefined);
  if (!mark) return null;
  const parent = $from.parent;
  const start = $from.start();
  // Find the contiguous run of children carrying this mark that contains the cursor.
  let runStart = -1;
  let runEnd = -1;
  let result: { from: number; to: number } | null = null;
  parent.forEach((child, offset) => {
    const pos = start + offset;
    if (!mark.isInSet(child.marks)) {
      runStart = -1;
      return;
    }
    if (runStart < 0 || runEnd !== pos) runStart = pos;
    runEnd = pos + child.nodeSize;
    if (result && result.from === runStart) result.to = runEnd;
    else if (!result && runStart <= $from.pos && $from.pos <= runEnd) result = { from: runStart, to: runEnd };
  });
  return result ? { mark, ...(result as { from: number; to: number }) } : null;
}

export function normalizeHref(href: string): string {
  const h = href.trim();
  if (!h) return h;
  if (/^[a-z][a-z0-9+.-]*:/i.test(h)) return h;
  if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(h)) return `mailto:${h}`;
  return `https://${h}`;
}

/**
 * Set a link on the selection (or the link under the cursor), or insert
 * `text` as a new link when nothing is selected.
 */
export function setLink(href: string, text: string): Command {
  return (state, dispatch) => {
    const url = normalizeHref(href);
    // A changed link gets a fresh relationship on save.
    const mark = schema.marks.link.create({ href: url, rId: null, anchor: null, hAttrs: "" });
    const existing = linkAt(state);
    let { from, to } = state.selection;
    if (state.selection.empty && existing) ({ from, to } = existing);
    if (!dispatch) return true;
    const tr = state.tr;
    if (from === to) {
      const label = text.trim() || url;
      tr.insert(from, schema.text(label, [...state.selection.$from.marks().filter((m) => m.type !== schema.marks.link), mark]));
      tr.setSelection(TextSelection.create(tr.doc, from + label.length));
    } else {
      if (text.trim() && text !== state.doc.textBetween(from, to)) {
        const marks = state.doc.resolve(from + 1).marks().filter((m) => m.type !== schema.marks.link);
        tr.replaceWith(from, to, schema.text(text, [...marks, mark]));
      } else {
        tr.removeMark(from, to, schema.marks.link).addMark(from, to, mark);
      }
    }
    tr.removeStoredMark(schema.marks.link);
    dispatch(tr.scrollIntoView());
    return true;
  };
}

export const removeLink: Command = (state, dispatch) => {
  const l = linkAt(state);
  const { from, to, empty } = state.selection;
  const range = empty ? l : { from, to };
  if (!range) return false;
  if (dispatch) dispatch(state.tr.removeMark(range.from, range.to, schema.marks.link));
  return true;
};
