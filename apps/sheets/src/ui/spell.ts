/** Spell check (F7) using nspell (MIT) with the en_US Hunspell dictionary (MIT/BSD, see public/dict). */
import type NSpell from "nspell";
import type { Worksheet } from "@office/sheets";

let speller: Promise<NSpell> | undefined;
const IGNORE_KEY = "sheets.dictionary";

export function loadSpeller(): Promise<NSpell> {
  speller ??= (async () => {
    const base = import.meta.env.BASE_URL ?? "/";
    const [{ default: nspell }, aff, dic] = await Promise.all([
      import("nspell"),
      fetch(`${base}dict/en_US.aff`).then((r) => r.text()),
      fetch(`${base}dict/en_US.dic`).then((r) => r.text()),
    ]);
    const sp = nspell(aff, dic);
    for (const w of userWords()) sp.add(w);
    return sp;
  })();
  speller.catch(() => { speller = undefined; });
  return speller;
}

export function userWords(): string[] {
  try { return JSON.parse(localStorage.getItem(IGNORE_KEY) ?? "[]"); } catch { return []; }
}
export function addUserWord(sp: NSpell, w: string): void {
  sp.add(w);
  localStorage.setItem(IGNORE_KEY, JSON.stringify([...new Set([...userWords(), w])]));
}

export interface SpellIssue { row: number; col: number; word: string; text: string }

/** Misspelled words in text constants, starting at the active cell and wrapping, like Excel. */
export function spellingIssues(ws: Worksheet, sp: NSpell, from: { row: number; col: number }): SpellIssue[] {
  const out: SpellIssue[] = [];
  for (const [k, cell] of ws.cells) {
    if (cell.f || typeof cell.v !== "string") continue;
    const row = Math.floor(k / 16384), col = (k % 16384) + 1;
    for (const m of cell.v.matchAll(/[A-Za-z][A-Za-z']*[A-Za-z]|[A-Za-z]/g)) {
      const w = m[0];
      if (w.length < 2 || /[A-Z]{2,}/.test(w) || sp.correct(w)) continue;
      out.push({ row, col, word: w, text: cell.v });
    }
  }
  const pos = (i: SpellIssue) => { const p = i.row * 16384 + i.col, a = from.row * 16384 + from.col; return p >= a ? p - a : p - a + 1e12; };
  return out.sort((a, b) => pos(a) - pos(b));
}
