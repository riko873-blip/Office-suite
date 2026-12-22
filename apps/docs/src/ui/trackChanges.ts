import { Fragment, Slice, type Mark, type Node as PMNode } from "prosemirror-model";
import { Plugin, PluginKey, TextSelection, type Command, type EditorState, type Transaction } from "prosemirror-state";
import { ReplaceStep } from "prosemirror-transform";
import { schema } from "../docx/schema";

/**
 * Track Changes. While recording, typed text gets an insertion mark and
 * deleted text stays in the document with a deletion mark (shown struck
 * through) until someone accepts or rejects the change, like Word.
 */

export interface TrackConfig {
  on: boolean;
  author: string;
}

export const trackKey = new PluginKey<TrackConfig>("trackChanges");
const NO_TRACK = "noTrack";

const now = () => new Date().toISOString().replace(/\.\d+Z$/, "Z");

function mapSlice(slice: Slice, fn: (n: PMNode) => PMNode | null): Slice {
  const walk = (frag: Fragment): Fragment => {
    const out: PMNode[] = [];
    frag.forEach((n) => {
      if (n.isInline) {
        const r = fn(n);
        if (r) out.push(r);
      } else out.push(n.copy(walk(n.content)));
    });
    return Fragment.fromArray(out);
  };
  return new Slice(walk(slice.content), slice.openStart, slice.openEnd);
}

function withMark(n: PMNode, mark: Mark): PMNode {
  return n.mark(mark.addToSet(n.marks.filter((m) => m.type !== schema.marks.insertion && m.type !== schema.marks.deletion)));
}

export function trackChangesPlugin(getConfig: () => TrackConfig): Plugin {
  return new Plugin<TrackConfig>({
    key: trackKey,
    appendTransaction(trs, oldState, newState) {
      const cfg = getConfig();
      if (!cfg.on) return null;
      if (trs.length !== 1) return null;
      const t = trs[0];
      if (!t.docChanged || t.getMeta(NO_TRACK) || t.getMeta("history$") || t.getMeta("addToHistory") === false) return null;
      if (!t.steps.every((s) => s instanceof ReplaceStep)) return null;
      const ins = schema.marks.insertion.create({ author: cfg.author, date: now() });
      const del = schema.marks.deletion.create({ author: cfg.author, date: now() });
      const out = newState.tr.setMeta(NO_TRACK, true);
      let caret: number | null = null;
      t.steps.forEach((step, i) => {
        const st = step as ReplaceStep & { from: number; to: number; slice: Slice };
        const after = t.mapping.slice(i + 1);
        const insSize = st.slice.size;
        // 1. Mark what was inserted.
        if (insSize > 0) {
          const a = out.mapping.map(after.map(st.from, -1), -1);
          const b = out.mapping.map(after.map(st.from + insSize, 1), 1);
          out.removeMark(a, b, schema.marks.deletion);
          out.addMark(a, b, ins);
          caret = b;
        }
        // 2. Put back what was deleted, marked as deleted (own insertions really go away).
        // Skipped while a phone keyboard is composing a word: changing the text under it breaks typing.
        if (st.to > st.from && !t.getMeta("composition")) {
          const deleted = t.docs[i].slice(st.from, st.to);
          let kept = false;
          const back = mapSlice(deleted, (n) => {
            if (n.marks.some((m) => m.type === schema.marks.insertion && m.attrs.author === cfg.author)) return null;
            kept = true;
            if (n.marks.some((m) => m.type === schema.marks.deletion)) return n;
            return withMark(n, del);
          });
          const at = out.mapping.map(after.map(st.from, -1), -1);
          if (kept) {
            const before = out.doc.content.size;
            out.replace(at, at, back);
            const added = out.doc.content.size - before;
            const sel = oldState.selection;
            // Backspace leaves the cursor before the deleted text; Delete and typing over a selection after it.
            if (insSize === 0) caret = sel.empty && sel.head === st.to ? at : at + added;
            else caret = out.mapping.map(caret ?? at + added, 1);
          } else if (insSize === 0) caret = at;
        }
      });
      if (!out.docChanged) return null;
      if (caret !== null) out.setSelection(TextSelection.create(out.doc, Math.max(0, Math.min(caret, out.doc.content.size))));
      return out;
    },
  });
}

/** Ranges of insertion/deletion marks inside [from, to] (or the change at the cursor). */
function changeRanges(state: EditorState, from: number, to: number) {
  const out: { from: number; to: number; mark: Mark }[] = [];
  state.doc.nodesBetween(from, to, (n, pos) => {
    if (!n.isInline) return true;
    const m = n.marks.find((x) => x.type === schema.marks.insertion || x.type === schema.marks.deletion);
    if (m) out.push({ from: pos, to: pos + n.nodeSize, mark: m });
    return false;
  });
  return out;
}

function resolve(accept: boolean, range: "all" | "selection"): Command {
  return (state, dispatch) => {
    let { from, to } = state.selection;
    if (range === "all") {
      from = 0;
      to = state.doc.content.size;
    } else if (from === to) {
      // The change touching the cursor.
      const $p = state.doc.resolve(from);
      from = Math.max($p.start(), from - 1);
      to = Math.min($p.end(), to + 1);
    }
    const ranges = changeRanges(state, from, to);
    if (!ranges.length) return false;
    if (dispatch) {
      const tr = state.tr.setMeta(NO_TRACK, true);
      // Work backwards so earlier positions stay valid.
      for (const r of ranges.reverse()) {
        const isIns = r.mark.type === schema.marks.insertion;
        if (isIns === accept) tr.removeMark(r.from, r.to, r.mark.type);
        else tr.delete(r.from, r.to);
      }
      dispatch(tr.scrollIntoView());
    }
    return true;
  };
}

export const acceptAll = resolve(true, "all");
export const rejectAll = resolve(false, "all");
export const acceptHere = resolve(true, "selection");
export const rejectHere = resolve(false, "selection");

/** Jump to the next (dir 1) or previous (-1) tracked change. */
export function nextChange(dir: 1 | -1): Command {
  return (state, dispatch) => {
    const all = changeRanges(state, 0, state.doc.content.size);
    if (!all.length) return false;
    const here = state.selection.to;
    const target = dir > 0 ? all.find((r) => r.from >= here) ?? all[0] : [...all].reverse().find((r) => r.to <= state.selection.from) ?? all[all.length - 1];
    // Extend over neighbouring pieces of the same change.
    let end = target.to;
    for (const r of all) if (r.from === end && r.mark.eq(target.mark)) end = r.to;
    if (dispatch) dispatch(state.tr.setSelection(TextSelection.create(state.doc, target.from, end)).scrollIntoView());
    return true;
  };
}

export function countChanges(state: EditorState): number {
  let n = 0;
  let prev: Mark | null = null;
  state.doc.descendants((node) => {
    if (!node.isInline) {
      prev = null;
      return true;
    }
    const m = node.marks.find((x) => x.type === schema.marks.insertion || x.type === schema.marks.deletion) ?? null;
    if (m && !(prev && m.eq(prev))) n++;
    prev = m;
    return false;
  });
  return n;
}

export const untracked = (tr: Transaction) => tr.setMeta(NO_TRACK, true);
