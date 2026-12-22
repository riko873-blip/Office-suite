/**
 * Find and replace over the editor document. Matches are found per textblock
 * (so a match never spans paragraphs), case-insensitive by default, and shown
 * as decorations. Behaviour follows Word / GenOffice's find panel: Enter goes
 * to the next match, Replace changes the current match and moves on.
 */
import type { Node as PMNode } from "prosemirror-model";
import { Plugin, PluginKey, TextSelection, type EditorState, type Transaction } from "prosemirror-state";
import { Decoration, DecorationSet } from "prosemirror-view";

export interface FindOptions {
  query: string;
  matchCase: boolean;
  wholeWord: boolean;
}

export interface Match {
  from: number;
  to: number;
}

interface FindState extends FindOptions {
  matches: Match[];
  current: number;
  decos: DecorationSet;
}

export const findKey = new PluginKey<FindState>("find");

const escape = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");

export function findMatches(doc: PMNode, o: FindOptions): Match[] {
  if (!o.query) return [];
  const re = new RegExp(o.wholeWord ? `\\b${escape(o.query)}\\b` : escape(o.query), o.matchCase ? "gu" : "giu");
  const out: Match[] = [];
  doc.descendants((node, pos) => {
    if (!node.isTextblock) return true;
    // Map each character of the block's text to a document position; atoms count as one char.
    let text = "";
    const map: number[] = [];
    node.forEach((child, offset) => {
      const start = pos + 1 + offset;
      if (child.isText) {
        for (let i = 0; i < child.text!.length; i++) map.push(start + i);
        text += child.text;
      } else {
        map.push(start);
        text += "\ufffc";
      }
    });
    map.push(pos + 1 + node.content.size);
    for (const m of text.matchAll(re)) {
      if (!m[0].length) continue;
      out.push({ from: map[m.index!], to: map[m.index! + m[0].length - 1] + 1 });
    }
    return false;
  });
  return out;
}

function build(doc: PMNode, o: FindOptions, current: number): FindState {
  const matches = findMatches(doc, o);
  const cur = matches.length ? Math.min(Math.max(current, 0), matches.length - 1) : -1;
  const decos = DecorationSet.create(
    doc,
    matches.map((m, i) => Decoration.inline(m.from, m.to, { class: i === cur ? "find-hit current" : "find-hit" })),
  );
  return { ...o, matches, current: cur, decos };
}

const EMPTY: FindOptions = { query: "", matchCase: false, wholeWord: false };

export function findPlugin(): Plugin<FindState> {
  return new Plugin<FindState>({
    key: findKey,
    state: {
      init: (_, state) => build(state.doc, EMPTY, -1),
      apply(tr, prev, _old, state) {
        const meta = tr.getMeta(findKey) as Partial<FindOptions> & { current?: number } | undefined;
        if (meta) return build(state.doc, { ...prev, ...meta }, meta.current ?? (meta.query !== undefined ? firstAfter(state, { ...prev, ...meta }) : prev.current));
        if (tr.docChanged && prev.query) return build(state.doc, prev, prev.current);
        return prev;
      },
    },
    props: { decorations: (state) => findKey.getState(state)?.decos },
  });
}

/** Index of the first match at or after the cursor. */
function firstAfter(state: EditorState, o: FindOptions): number {
  const ms = findMatches(state.doc, o);
  const i = ms.findIndex((m) => m.from >= state.selection.from);
  return i < 0 ? 0 : i;
}

export function setFind(tr: Transaction, o: Partial<FindOptions> & { current?: number }): Transaction {
  return tr.setMeta(findKey, o);
}

/** Select and scroll to match `index`. */
export function goTo(state: EditorState, index: number): Transaction | null {
  const fs = findKey.getState(state);
  if (!fs || !fs.matches.length) return null;
  const n = fs.matches.length;
  const i = ((index % n) + n) % n;
  const m = fs.matches[i];
  return setFind(state.tr.setSelection(TextSelection.create(state.doc, m.from, m.to)), { current: i }).scrollIntoView();
}

export function replaceCurrent(state: EditorState, replacement: string): Transaction | null {
  const fs = findKey.getState(state);
  if (!fs || fs.current < 0) return null;
  const m = fs.matches[fs.current];
  const marks = state.doc.resolve(m.from + 1).marks();
  const tr = state.tr;
  if (replacement) tr.replaceWith(m.from, m.to, state.schema.text(replacement, marks));
  else tr.delete(m.from, m.to);
  // Stay on the same index: the next match slides into it.
  return setFind(tr, { current: fs.current }).scrollIntoView();
}

export function replaceAll(state: EditorState, replacement: string): { tr: Transaction; count: number } | null {
  const fs = findKey.getState(state);
  if (!fs || !fs.matches.length) return null;
  const tr = state.tr;
  // Back to front so earlier positions stay valid.
  for (const m of [...fs.matches].reverse()) {
    const marks = state.doc.resolve(m.from + 1).marks();
    if (replacement) tr.replaceWith(m.from, m.to, state.schema.text(replacement, marks));
    else tr.delete(m.from, m.to);
  }
  return { tr: setFind(tr, { current: 0 }), count: fs.matches.length };
}
