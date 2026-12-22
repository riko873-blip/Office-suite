import { NS, type OpcPackage, escapeText, parseXml } from "@office/ooxml";

/**
 * Footnotes and endnotes (word/footnotes.xml, word/endnotes.xml). The body
 * keeps each reference as a preserved run; this store holds the note texts so
 * the editor can list, add and edit them. Unchanged notes are written back
 * byte for byte.
 */

export type NoteKind = "footnote" | "endnote";

export interface Note {
  id: string;
  text: string;
  /** Original XML; null for new or edited notes. */
  xml: string | null;
}

export interface NoteStore {
  footnote: Note[];
  endnote: Note[];
  dirty: boolean;
}

const REL = {
  footnote: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes",
  endnote: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes",
};
const CT = {
  footnote: "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
  endnote: "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml",
};

function partPath(pkg: OpcPackage, mainPath: string, kind: NoteKind): string | undefined {
  const rel = pkg.getRels(mainPath).find((r) => r.type === REL[kind]);
  return rel ? pkg.resolveTarget(mainPath, rel.target) : undefined;
}

export function readNotes(pkg: OpcPackage, mainPath: string): NoteStore {
  const store: NoteStore = { footnote: [], endnote: [], dirty: false };
  for (const kind of ["footnote", "endnote"] as const) {
    const path = partPath(pkg, mainPath, kind);
    const text = path ? pkg.getText(path) : undefined;
    if (!text) continue;
    const raws = [...text.matchAll(new RegExp(`<w:${kind}\\b[^>]*?(?:/>|>[\\s\\S]*?</w:${kind}>)`, "g"))].map((m) => m[0]);
    const els = Array.from(parseXml(text).getElementsByTagNameNS(NS.w, kind));
    els.forEach((el, i) => {
      const type = el.getAttributeNS(NS.w, "type");
      if (type && type !== "normal") return; // separators
      store[kind].push({
        id: el.getAttributeNS(NS.w, "id") ?? "",
        text: Array.from(el.getElementsByTagNameNS(NS.w, "p"))
          .map((p) => Array.from(p.getElementsByTagNameNS(NS.w, "t")).map((t) => t.textContent).join(""))
          .join("\n")
          .trim(),
        xml: raws[i] ?? null,
      });
    });
  }
  return store;
}

export function nextNoteId(store: NoteStore, kind: NoteKind): string {
  return String(Math.max(0, ...store[kind].map((n) => Number(n.id)).filter(Number.isFinite)) + 1);
}

/** The run placed in the body for a new note. */
export function noteReferenceXml(kind: NoteKind, id: string): string {
  return `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${kind}Reference w:id="${id}"/></w:r>`;
}

function noteXml(kind: NoteKind, n: Note): string {
  const lines = n.text.split("\n");
  const ref = `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${kind}Ref/></w:r>`;
  const paras = lines.map((l, i) => `<w:p>${i === 0 ? ref + '<w:r><w:t xml:space="preserve"> </w:t></w:r>' : ""}<w:r><w:t xml:space="preserve">${escapeText(l)}</w:t></w:r></w:p>`).join("");
  return `<w:${kind} w:id="${n.id}">${paras}</w:${kind}>`;
}

const SEPARATORS = (kind: NoteKind) =>
  `<w:${kind} w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></w:${kind}>` +
  `<w:${kind} w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:${kind}>`;

/** Rewrite footnotes.xml / endnotes.xml when notes were added or edited. */
export function writeNotes(pkg: OpcPackage, mainPath: string, store: NoteStore, used: Record<NoteKind, Set<string>>): void {
  if (!store.dirty) return;
  for (const kind of ["footnote", "endnote"] as const) {
    const notes = store[kind].filter((n) => used[kind].has(n.id) || n.xml);
    let path = partPath(pkg, mainPath, kind);
    const old = path ? pkg.getText(path) : undefined;
    const changed = notes.some((n) => !n.xml);
    if (!changed && notes.length === store[kind].length) continue;
    if (!path) {
      if (!notes.length) continue;
      path = mainPath.replace(/[^/]+$/, `${kind}s.xml`);
      pkg.addRel(mainPath, REL[kind], `${kind}s.xml`);
      pkg.setOverride(path, CT[kind]);
      addNotePr(pkg, mainPath, kind);
    }
    const root = old?.match(new RegExp(`<w:${kind}s\\b[^>]*>`))?.[0] ?? `<w:${kind}s xmlns:w="${NS.w}" xmlns:r="${NS.r}">`;
    const seps = old ? [...old.matchAll(new RegExp(`<w:${kind}\\b[^>]*w:type="(?:separator|continuationSeparator|continuationNotice)"[\\s\\S]*?</w:${kind}>`, "g"))].map((m) => m[0]).join("") : SEPARATORS(kind);
    pkg.setText(path, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${root}${seps}${notes.map((n) => n.xml ?? noteXml(kind, n)).join("")}</w:${kind}s>`);
  }
}

/** Word lists the separator notes in settings.xml (<w:footnotePr>); add it for a new notes part. */
function addNotePr(pkg: OpcPackage, mainPath: string, kind: NoteKind): void {
  const rel = pkg.getRels(mainPath).find((r) => r.type.endsWith("/settings"));
  const path = rel ? pkg.resolveTarget(mainPath, rel.target) : undefined;
  const s = path ? pkg.getText(path) : undefined;
  if (!path || !s || new RegExp(`<w:${kind}Pr\\b`).test(s)) return;
  const el = `<w:${kind}Pr><w:${kind} w:id="-1"/><w:${kind} w:id="0"/></w:${kind}Pr>`;
  // footnotePr comes before endnotePr, and both before compat/docVars/rsids/mathPr/... in CT_Settings.
  const after = kind === "footnote" ? /<w:(?:endnotePr|compat|docVars|rsids)\b|<m:mathPr\b|<w:(?:attachedSchema|themeFontLang|clrSchemeMapping|doNotIncludeSubdocsInStats|doNotAutoCompressPictures|forceUpgrade|captions|readModeInkLockDown|smartTagType|decimalSymbol|listSeparator)\b/ : /<w:(?:compat|docVars|rsids)\b|<m:mathPr\b|<w:(?:attachedSchema|themeFontLang|clrSchemeMapping|doNotIncludeSubdocsInStats|doNotAutoCompressPictures|forceUpgrade|captions|readModeInkLockDown|smartTagType|decimalSymbol|listSeparator)\b/;
  const m = s.match(after);
  pkg.setText(path, m && m.index !== undefined ? s.slice(0, m.index) + el + s.slice(m.index) : s.replace(/<\/w:settings>/, el + "</w:settings>"));
}
