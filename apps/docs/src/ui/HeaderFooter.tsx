import { baseKeymap, toggleMark } from "prosemirror-commands";
import { history, redo, undo } from "prosemirror-history";
import { keymap } from "prosemirror-keymap";
import { EditorState } from "prosemirror-state";
import { EditorView } from "prosemirror-view";
import { useEffect, useRef } from "react";
import type { HeaderFooterPart } from "../docx/import";
import { schema } from "../docx/schema";
import { setAlign } from "./editor";

/**
 * A small editor for the default header or footer, drawn in the page's top or
 * bottom margin like Word's Print Layout. It edits the part's own document.
 */
export function HeaderFooterEditor({ part, version, onChange, onFocus, active }: { part: HeaderFooterPart; version: number; onChange: () => void; onFocus: () => void; active: boolean }) {
  const mount = useRef<HTMLDivElement>(null);
  const viewRef = useRef<EditorView | null>(null);
  useEffect(() => {
    if (!mount.current) return;
    const v = new EditorView(mount.current, {
      state: EditorState.create({
        doc: part.doc,
        plugins: [
          history(),
          keymap({
            "Mod-z": undo,
            "Mod-y": redo,
            "Mod-b": toggleMark(schema.marks.bold),
            "Mod-i": toggleMark(schema.marks.italic),
            "Mod-u": toggleMark(schema.marks.underline),
            "Mod-e": setAlign("center"),
            "Mod-l": setAlign(null),
            "Mod-r": setAlign("right"),
          }),
          keymap(baseKeymap),
        ],
      }),
      attributes: { "aria-label": part.kind === "header" ? "Header" : "Footer" },
      dispatchTransaction(tr) {
        v.updateState(v.state.apply(tr));
        if (tr.docChanged) {
          part.doc = v.state.doc;
          part.changed = true;
          onChange();
        }
      },
      handleDOMEvents: { focus: () => (onFocus(), false) },
    });
    viewRef.current = v;
    return () => v.destroy();
    // version changes when the part is replaced from outside (page numbers, remove).
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [part, version]);
  useEffect(() => {
    if (active) viewRef.current?.focus();
  }, [active]);
  const empty = part.doc.childCount === 1 && part.doc.firstChild!.childCount === 0;
  return (
    <div className={`docs-hf docs-${part.kind}${active ? " active" : ""}${empty ? " empty" : ""}`}>
      <span className="docs-hf-label">{part.kind === "header" ? "Header" : "Footer"}</span>
      <div ref={mount} className="ProseMirror-host" />
    </div>
  );
}

/** A paragraph with a PAGE field (and optionally "of NUMPAGES"), aligned like Word's Page Number gallery. */
export function pageNumberDoc(align: "left" | "center" | "right", withTotal: boolean) {
  const field = (instr: string, shown: string) =>
    schema.nodes.opaque_inline.create({ xml: `<w:fldSimple w:instr=" ${instr} "><w:r><w:t>${shown}</w:t></w:r></w:fldSimple>`, text: shown, kind: "fldSimple" });
  const content = withTotal ? [schema.text("Page "), field("PAGE", "1"), schema.text(" of "), field("NUMPAGES", "1")] : [field("PAGE", "1")];
  return schema.nodes.doc.create(null, schema.nodes.paragraph.create({ align: align === "left" ? null : align }, content));
}
