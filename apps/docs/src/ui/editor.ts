import { baseKeymap, chainCommands, setBlockType, splitBlockAs, toggleMark } from "prosemirror-commands";
import { dropCursor } from "prosemirror-dropcursor";
import { gapCursor } from "prosemirror-gapcursor";
import { history, redo, undo } from "prosemirror-history";
import { keymap } from "prosemirror-keymap";
import type { Mark, MarkType, Node as PMNode } from "prosemirror-model";
import { EditorState, Plugin, PluginKey, TextSelection, type Command, type Transaction } from "prosemirror-state";
import { addColumnAfter, addRowAfter, addRowBefore, addColumnBefore, deleteColumn, deleteRow, goToNextCell, tableEditing } from "prosemirror-tables";
import { Decoration, DecorationSet } from "prosemirror-view";
import { schema } from "../docx/schema";
import { findPlugin } from "./find";
import { ListCounter, NEW_BULLET, NEW_DECIMAL, type NumberingInfo } from "../docx/numbering";
import type { StyleInfo } from "../docx/styles";

export interface DocContext {
  numbering: NumberingInfo;
  styles: StyleInfo;
}

const listKey = new PluginKey<DecorationSet>("listMarkers");

/** Numbering for a paragraph: its own numPr, or one inherited from its style. */
export function effectiveNum(ctx: DocContext, p: PMNode): { numId: string; ilvl: number } | null {
  if (p.attrs.numId) return p.attrs.numId === "0" ? null : { numId: p.attrs.numId, ilvl: p.attrs.ilvl ?? 0 };
  const st = ctx.styles.paragraph.find((s) => s.id === (p.attrs.styleId ?? ctx.styles.defaultParaStyle));
  return st?.numId && st.numId !== "0" ? { numId: st.numId, ilvl: st.ilvl } : null;
}

/** Draws list bullets/numbers as decorations, recomputed on every change. */
function listMarkers(getCtx: () => DocContext): Plugin {
  const build = (doc: PMNode) => {
    const ctx = getCtx();
    const counter = new ListCounter(ctx.numbering);
    const decos: Decoration[] = [];
    doc.descendants((node, pos) => {
      if (node.type !== schema.nodes.paragraph) return true;
      const num = effectiveNum(ctx, node);
      if (num) {
        const m = counter.next(num.numId, num.ilvl);
        if (m) {
          decos.push(
            Decoration.node(pos, pos + node.nodeSize, {
              class: "w-list",
              "data-marker": m.marker,
              style: `padding-left:${m.indentTw / 20}pt`,
            }),
          );
        }
      }
      return false;
    });
    return DecorationSet.create(doc, decos);
  };
  return new Plugin({
    key: listKey,
    state: {
      init: (_, state) => build(state.doc),
      apply: (tr, old, _o, state) => (tr.docChanged || tr.getMeta(listKey) ? build(state.doc) : old),
    },
    props: { decorations: (state) => listKey.getState(state) },
  });
}

/** Paragraphs touched by the selection. */
export function selectedParagraphs(state: EditorState): { node: PMNode; pos: number }[] {
  const out: { node: PMNode; pos: number }[] = [];
  const { from, to } = state.selection;
  state.doc.nodesBetween(from, to, (node, pos) => {
    if (node.type === schema.nodes.paragraph) {
      out.push({ node, pos });
      return false;
    }
    return true;
  });
  return out;
}

export function setParaAttrs(fn: (p: PMNode) => Record<string, unknown> | null): Command {
  return (state, dispatch) => {
    const paras = selectedParagraphs(state);
    if (!paras.length) return false;
    if (dispatch) {
      const tr = state.tr;
      for (const { node, pos } of paras) {
        const next = fn(node);
        if (next) tr.setNodeMarkup(pos, undefined, { ...node.attrs, ...next });
      }
      dispatch(tr.scrollIntoView());
    }
    return true;
  };
}

export const setAlign = (align: string | null) => setParaAttrs(() => ({ align }));
export const setStyle = (styleId: string | null) => setParaAttrs(() => ({ styleId }));

export function toggleList(kind: "bullet" | "decimal", getCtx: () => DocContext): Command {
  return (state, dispatch) => {
    const ctx = getCtx();
    const paras = selectedParagraphs(state);
    const isKind = (p: PMNode) => {
      const n = effectiveNum(ctx, p);
      const fmt = n && ctx.numbering.nums.get(n.numId)?.[n.ilvl]?.fmt;
      return !!n && (kind === "bullet" ? fmt === "bullet" : fmt !== "bullet");
    };
    const allOn = paras.length > 0 && paras.every(({ node }) => isKind(node));
    const id = kind === "bullet" ? NEW_BULLET : NEW_DECIMAL;
    // Reuse a list just above the selection so numbering continues.
    let reuse: string | null = null;
    if (!allOn && paras.length) {
      const $p = state.doc.resolve(paras[0].pos);
      const before = $p.nodeBefore;
      if (before && before.type === schema.nodes.paragraph && isKind(before)) reuse = effectiveNum(ctx, before)!.numId;
    }
    return setParaAttrs((p) => {
      if (allOn) {
        // Style-based list (e.g. "List Bullet"): switch back to Normal; direct list: clear numbering.
        if (!p.attrs.numId) return { styleId: null, numId: null, ilvl: 0 };
        return { numId: null, ilvl: 0 };
      }
      return { numId: reuse ?? id, ilvl: p.attrs.numId ? p.attrs.ilvl : 0 };
    })(state, dispatch);
  };
}

export function changeIndent(delta: 1 | -1): Command {
  return (state, dispatch) => {
    const paras = selectedParagraphs(state);
    if (!paras.length || !paras.every(({ node }) => node.attrs.numId)) return false;
    return setParaAttrs((p) => ({ ilvl: Math.max(0, Math.min(8, (p.attrs.ilvl ?? 0) + delta)) }))(state, dispatch);
  };
}

/** Apply (or remove, when attrs is null) a mark with attributes across the selection. */
export function setMark(type: MarkType, attrs: Record<string, unknown> | null): Command {
  return (state, dispatch) => {
    const { from, to, empty } = state.selection;
    if (dispatch) {
      const tr = state.tr;
      if (empty) {
        const marks = type.removeFromSet(state.storedMarks ?? state.selection.$from.marks());
        tr.setStoredMarks(attrs ? type.create(attrs).addToSet(marks) : marks);
      } else {
        tr.removeMark(from, to, type);
        if (attrs) tr.addMark(from, to, type.create(attrs));
      }
      dispatch(tr.scrollIntoView());
    }
    return true;
  };
}

export function activeMark(state: EditorState, type: MarkType): Mark | undefined {
  const { from, $from, to, empty } = state.selection;
  if (empty) return type.isInSet(state.storedMarks ?? $from.marks()) ?? undefined;
  let found: Mark | undefined;
  state.doc.nodesBetween(from, to, (n) => {
    if (!found && n.isInline) found = type.isInSet(n.marks) ?? undefined;
  });
  return found;
}

export function currentParagraph(state: EditorState): PMNode | null {
  const $from = state.selection.$from;
  for (let d = $from.depth; d >= 0; d--) {
    const n = $from.node(d);
    if (n.type === schema.nodes.paragraph) return n;
  }
  return null;
}

export const insertPageBreak: Command = (state, dispatch) => {
  if (dispatch) dispatch(state.tr.replaceSelectionWith(schema.nodes.hard_break.create({ type: "page" })).scrollIntoView());
  return true;
};

export function insertTable(rows: number, cols: number): Command {
  return (state, dispatch) => {
    const cell = () => schema.nodes.table_cell.create(null, schema.nodes.paragraph.create());
    const row = () => schema.nodes.table_row.create(null, Array.from({ length: cols }, cell));
    const table = schema.nodes.table.create(null, Array.from({ length: rows }, row));
    if (dispatch) {
      const pos = state.selection.from;
      const tr = state.tr.replaceSelectionWith(table);
      // Put the cursor in the first cell.
      const sel = TextSelection.findFrom(tr.doc.resolve(tr.mapping.map(pos, -1)), 1);
      if (sel) tr.setSelection(sel);
      dispatch(tr.scrollIntoView());
    }
    return true;
  };
}

export const tableCommands = { addRowAfter, addRowBefore, addColumnAfter, addColumnBefore, deleteRow, deleteColumn };

/** Enter on an empty list item ends the list (Word behaviour). */
const exitEmptyList: Command = (state, dispatch) => {
  const { $from, empty } = state.selection;
  const p = $from.parent;
  if (!empty || p.type !== schema.nodes.paragraph || p.content.size > 0 || !p.attrs.numId) return false;
  if (dispatch) dispatch(state.tr.setNodeMarkup($from.before(), undefined, { ...p.attrs, numId: null, ilvl: 0 }));
  return true;
};

/** Enter after a heading continues with a Normal paragraph. */
const splitResetHeading: Command = (state, dispatch) => {
  const { $from } = state.selection;
  const p = $from.parent;
  if (p.type !== schema.nodes.paragraph || !/^(Heading\d|Title|Subtitle)$/.test(p.attrs.styleId ?? "")) return false;
  if ($from.parentOffset !== p.content.size) return false;
  if (dispatch) {
    const tr = state.tr.split($from.pos, 1, [{ type: schema.nodes.paragraph, attrs: { styleId: null } }]);
    dispatch(tr.scrollIntoView());
  }
  return true;
};

/** Enter keeps the paragraph's style, list and alignment, and the current formatting, like Word. */
const splitKeep: Command = (state, dispatch) =>
  splitBlockAs((n) => ({ type: n.type, attrs: { ...n.attrs, pAttrs: "" } }))(
    state,
    dispatch &&
      ((tr) => {
        const marks = state.storedMarks || (state.selection.$to.parentOffset && state.selection.$from.marks());
        if (marks) tr.ensureMarks(marks);
        dispatch(tr);
      }),
  );

export function createState(doc: PMNode, getCtx: () => DocContext, fileKeys: Record<string, Command>, extra: Plugin[] = []): EditorState {
  const m = schema.marks;
  return EditorState.create({
    doc,
    plugins: [
      ...extra,
      findPlugin(),
      listMarkers(getCtx),
      history(),
      keymap({
        ...fileKeys,
        "Mod-z": undo,
        "Mod-y": redo,
        "Mod-Shift-z": redo,
        "Mod-b": toggleMark(m.bold),
        "Mod-i": toggleMark(m.italic),
        "Mod-u": toggleMark(m.underline),
        "Mod-e": setAlign("center"),
        "Mod-l": setAlign(null),
        "Mod-r": setAlign("right"),
        "Mod-j": setAlign("both"),
        "Mod-Alt-1": setStyle("Heading1"),
        "Mod-Alt-2": setStyle("Heading2"),
        "Mod-Alt-3": setStyle("Heading3"),
        "Mod-Enter": insertPageBreak,
        "Shift-Enter": (state, dispatch) => {
          if (dispatch) dispatch(state.tr.replaceSelectionWith(schema.nodes.hard_break.create()).scrollIntoView());
          return true;
        },
        Enter: chainCommands(exitEmptyList, splitResetHeading, splitKeep),
        Tab: chainCommands(goToNextCell(1), changeIndent(1), (state, dispatch) => {
          if (dispatch) dispatch(state.tr.replaceSelectionWith(schema.nodes.tab.create(), true).scrollIntoView());
          return true;
        }),
        "Shift-Tab": chainCommands(goToNextCell(-1), changeIndent(-1)),
      }),
      keymap(baseKeymap),
      dropCursor(),
      gapCursor(),
      tableEditing(),
    ],
  });
}

export function refreshLists(tr: Transaction): Transaction {
  return tr.setMeta(listKey, true);
}

export { setBlockType };
