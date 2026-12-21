import { getCurrentWindow } from "@tauri-apps/api/window";
import { toggleMark } from "prosemirror-commands";
import { redo, undo } from "prosemirror-history";
import type { Command, EditorState } from "prosemirror-state";
import { EditorView } from "prosemirror-view";
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { blankDocx } from "../docx/blank";
import { exportDocx } from "../docx/export";
import { importDocx, type DocxDocument } from "../docx/import";
import { HIGHLIGHT_CSS, schema } from "../docx/schema";
import { QUICK_STYLES, stylesToCss } from "../docx/styles";
import {
  activeMark,
  createState,
  currentParagraph,
  effectiveNum,
  insertPageBreak,
  insertTable,
  setAlign,
  setMark,
  setStyle,
  tableCommands,
  toggleList,
  changeIndent,
  type DocContext,
} from "./editor";
import { useIsPhone } from "./useIsPhone";
import { Icon } from "./phone/icons";
import { PhoneRibbon, type RibbonItem, type RibbonTab } from "./phone/PhoneRibbon";
import { FilePage, rememberRecent } from "./phone/FilePage";
import { baseName, confirmDiscard, isTauri, openPath, pickAndOpen, saveBytes, startupFile } from "./files";

interface OpenDoc {
  docx: DocxDocument;
  name: string;
  path: string | null;
}

const MIME: Record<string, string> = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", bmp: "image/bmp", svg: "image/svg+xml", webp: "image/webp" };

function load(bytes: Uint8Array, name: string, path: string | null): OpenDoc {
  const docx = importDocx(bytes, {
    imageUrl: (p, data) => {
      const ext = p.slice(p.lastIndexOf(".") + 1).toLowerCase();
      return URL.createObjectURL(new Blob([data as BlobPart], { type: MIME[ext] ?? "application/octet-stream" }));
    },
  });
  return { docx, name, path };
}

const FONTS = ["Aptos", "Calibri", "Cambria", "Arial", "Times New Roman", "Georgia", "Verdana", "Segoe UI", "Courier New", "Consolas"];
const SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72];
const COLORS = ["000000", "C00000", "FF0000", "FFC000", "00B050", "0070C0", "002060", "7030A0", "808080"];

export function App() {
  const [current, setCurrent] = useState<OpenDoc>(() => load(blankDocx(), "Document1.docx", null));
  const [dirty, setDirty] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [, setTick] = useState(0);
  const phone = useIsPhone();
  const [menuOpen, setMenuOpen] = useState(false);
  const mount = useRef<HTMLDivElement>(null);
  const view = useRef<EditorView | null>(null);
  const currentRef = useRef(current);
  currentRef.current = current;
  const dirtyRef = useRef(dirty);
  dirtyRef.current = dirty;

  const ctx = useCallback((): DocContext => ({ numbering: currentRef.current.docx.numbering, styles: currentRef.current.docx.styles }), []);

  // ---- file commands -------------------------------------------------------

  const guard = async () => !dirtyRef.current || (await confirmDiscard(currentRef.current.name));

  const doOpen = useCallback(async (path?: string) => {
    try {
      if (!(await guard())) return;
      const f = path ? await openPath(path) : await pickAndOpen();
      if (!f) return;
      setCurrent(load(f.bytes, f.name, f.path));
      rememberRecent(f.name, f.path);
      setDirty(false);
      setError(null);
    } catch (e) {
      setError(`Couldn't open the file: ${(e as Error).message}`);
    }
  }, []);

  const doNew = useCallback(async () => {
    if (!(await guard())) return;
    setCurrent(load(blankDocx(), "Document1.docx", null));
    setDirty(false);
  }, []);

  const doSave = useCallback(async (saveAs = false) => {
    const v = view.current;
    if (!v) return;
    const cur = currentRef.current;
    try {
      // Export from a fresh copy of the original package so repeated saves stay clean.
      const bytes = exportDocx(cur.docx, v.state.doc);
      const written = await saveBytes(bytes, saveAs ? null : cur.path, cur.name, cur.docx.hasMacros);
      if (written === false) return;
      if (written) {
        setCurrent({ ...cur, path: written, name: baseName(written) });
        rememberRecent(baseName(written), written);
      }
      setDirty(false);
      setError(null);
    } catch (e) {
      setError(`Couldn't save: ${(e as Error).message}`);
    }
  }, []);

  const fileKeys = useMemo<Record<string, Command>>(() => {
    const run = (fn: () => void): Command => () => {
      fn();
      return true;
    };
    return {
      "Mod-o": run(() => void doOpen()),
      "Mod-s": run(() => void doSave()),
      "Mod-Shift-s": run(() => void doSave(true)),
      "Mod-n": run(() => void doNew()),
      "Mod-p": run(() => window.print()),
    };
  }, [doOpen, doSave, doNew]);

  // ---- editor lifecycle ----------------------------------------------------

  useEffect(() => {
    if (!mount.current) return;
    const state = createState(current.docx.doc, ctx, fileKeys);
    const v = new EditorView(mount.current, {
      state,
      dispatchTransaction(tr) {
        const next: EditorState = v.state.apply(tr);
        v.updateState(next);
        if (tr.docChanged) setDirty(true);
        setTick((t) => t + 1);
      },
    });
    view.current = v;
    v.focus();
    return () => {
      v.destroy();
      view.current = null;
    };
  }, [current.docx, ctx, fileKeys]);

  // Open a file passed on the command line (double-clicking a .docx).
  useEffect(() => {
    void startupFile().then((p) => {
      if (p) void doOpen(p);
    });
  }, [doOpen]);

  useEffect(() => {
    const title = `${current.name}${dirty ? " •" : ""} - Docs`;
    document.title = title;
    if (isTauri) void getCurrentWindow().setTitle(title);
  }, [current.name, dirty]);

  useEffect(() => {
    if (!isTauri) {
      const h = (e: BeforeUnloadEvent) => {
        if (dirtyRef.current) e.preventDefault();
      };
      window.addEventListener("beforeunload", h);
      return () => window.removeEventListener("beforeunload", h);
    }
    const w = getCurrentWindow();
    const p = w.onCloseRequested(async (e) => {
      if (dirtyRef.current && !(await confirmDiscard(currentRef.current.name))) e.preventDefault();
    });
    return () => void p.then((un) => un());
  }, []);

  // ---- toolbar state -------------------------------------------------------

  const state = view.current?.state;
  const run = (cmd: Command) => {
    const v = view.current;
    if (!v) return;
    cmd(v.state, v.dispatch, v);
    v.focus();
  };
  const m = schema.marks;
  const has = (t: (typeof m)[keyof typeof m]) => (state ? !!activeMark(state, t) : false);
  const para = state ? currentParagraph(state) : null;
  const styleId = para?.attrs.styleId ?? current.docx.styles.defaultParaStyle ?? "Normal";
  const size = state ? activeMark(state, m.fontSize)?.attrs.hp : undefined;
  const font = state ? activeMark(state, m.fontFamily)?.attrs.name : undefined;
  const num = para ? effectiveNum(ctx(), para) : null;
  const numFmt = num ? current.docx.numbering.nums.get(num.numId)?.[num.ilvl]?.fmt : undefined;

  const styleOptions = useMemo(() => {
    const all = current.docx.styles.paragraph;
    const quick = QUICK_STYLES.filter((id) => all.some((s) => s.id === id));
    const rest = all.filter((s) => !QUICK_STYLES.includes(s.id)).map((s) => s.id);
    return [...quick, ...rest].map((id) => ({ id, name: all.find((s) => s.id === id)?.name ?? id }));
  }, [current.docx]);

  const css = useMemo(() => stylesToCss(current.docx.styles, ".page .ProseMirror"), [current.docx]);
  const pg = current.docx.page;
  const pageStyle = {
    width: "100%",
    maxWidth: `${pg.widthTw / 15}px`,
    minHeight: `${pg.heightTw / 15}px`,
    padding: `${pg.marginTw.top / 15}px ${pg.marginTw.right / 15}px ${pg.marginTw.bottom / 15}px ${pg.marginTw.left / 15}px`,
  };

  const btn = (label: string, title: string, active: boolean, cmd: Command, cls = "") => (
    <button className={`tb ${active ? "on" : ""} ${cls}`} title={title} onMouseDown={(e) => e.preventDefault()} onClick={() => run(cmd)}>
      {label}
    </button>
  );

  const [readMode, setReadMode] = useState(false);
  useEffect(() => {
    view.current?.setProps({ editable: () => !readMode });
  }, [readMode, current.docx]);

  const cmdBtn = (id: string, label: string, icon: React.ReactNode, cmd: Command, active = false): RibbonItem => ({ id, label, icon, active, onTap: () => run(cmd) });
  const a = para?.attrs.align;
  const isVA = (v: string) => (state ? activeMark(state, m.vertAlign)?.attrs.val === v : false);
  const B = {
    bold: cmdBtn("b", "Bold", Icon.bold, toggleMark(m.bold), has(m.bold)),
    italic: cmdBtn("i", "Italic", Icon.italic, toggleMark(m.italic), has(m.italic)),
    underline: cmdBtn("u", "Underline", Icon.underline, toggleMark(m.underline), has(m.underline)),
    strike: cmdBtn("s", "Strikethrough", Icon.strike, toggleMark(m.strike), has(m.strike)),
    sup: cmdBtn("sup", "Superscript", Icon.sup, setMark(m.vertAlign, isVA("superscript") ? null : { val: "superscript" }), isVA("superscript")),
    sub: cmdBtn("sub", "Subscript", Icon.sub, setMark(m.vertAlign, isVA("subscript") ? null : { val: "subscript" }), isVA("subscript")),
    clear: cmdBtn("clear", "Clear formatting", Icon.clear, (st, d) => {
      if (d) d(st.tr.removeMark(st.selection.from, st.selection.to).setStoredMarks([]));
      return true;
    }),
    bullets: cmdBtn("ul", "Bullets", Icon.bullets, toggleList("bullet", ctx), numFmt === "bullet"),
    numbering: cmdBtn("ol", "Numbering", Icon.numbering, toggleList("decimal", ctx), !!numFmt && numFmt !== "bullet"),
    outdent: cmdBtn("out", "Decrease indent", Icon.outdent, changeIndent(-1)),
    indent: cmdBtn("in", "Increase indent", Icon.indent, changeIndent(1)),
    left: cmdBtn("al", "Align left", Icon.alignLeft, setAlign(null), !a || a === "left" || a === "start"),
    center: cmdBtn("ac", "Center", Icon.alignCenter, setAlign("center"), a === "center"),
    right: cmdBtn("ar", "Align right", Icon.alignRight, setAlign("right"), a === "right" || a === "end"),
    justify: cmdBtn("aj", "Justify", Icon.justify, setAlign("both"), a === "both"),
  };
  const sizeSelect: RibbonItem = {
    id: "size",
    custom: (
      <select className="rb-select" aria-label="Font size" value={size ? String(size / 2) : ""} onChange={(e) => run(setMark(m.fontSize, e.target.value ? { hp: Number(e.target.value) * 2 } : null))}>
        <option value="">Size</option>
        {size && !SIZES.includes(size / 2) && <option value={String(size / 2)}>{size / 2}</option>}
        {SIZES.map((s) => (
          <option key={s} value={String(s)}>{s}</option>
        ))}
      </select>
    ),
  };
  const fontSelect: RibbonItem = {
    id: "font",
    wide: true,
    custom: (
      <select className="rb-select" aria-label="Font" value={font ?? ""} onChange={(e) => run(setMark(m.fontFamily, e.target.value ? { name: e.target.value } : null))}>
        <option value="">Style font</option>
        {font && !FONTS.includes(font) && <option value={font}>{font}</option>}
        {FONTS.map((f) => (
          <option key={f} value={f}>{f}</option>
        ))}
      </select>
    ),
  };
  const colorItems: RibbonItem[] = [
    { id: "auto", label: "Automatic", icon: <span className="swatch" style={{ background: "#000" }} />, onTap: () => run(setMark(m.color, null)) },
    ...COLORS.slice(1).map((c) => ({ id: c, label: `#${c}`, icon: <span className="swatch" style={{ background: `#${c}` }} />, onTap: () => run(setMark(m.color, { val: c })) })),
  ];
  const highlightItems: RibbonItem[] = [
    { id: "none", label: "None", icon: <span className="swatch none" />, onTap: () => run(setMark(m.highlight, null)) },
    ...["yellow", "green", "cyan", "magenta", "red", "lightGray"].map((c) => ({ id: c, label: c, icon: <span className="swatch" style={{ background: HIGHLIGHT_CSS[c] }} />, onTap: () => run(setMark(m.highlight, { val: c })) })),
  ];
  const styleChips: RibbonItem = {
    id: "styles",
    wide: true,
    custom: (
      <div className="style-chips">
        {styleOptions.slice(0, 12).map((s) => {
          const st = current.docx.styles.paragraph.find((p) => p.id === s.id);
          const css = st?.css ?? {};
          return (
            <button
              key={s.id}
              className={`style-chip ${s.id === styleId ? "on" : ""}`}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => run(setStyle(s.id === current.docx.styles.defaultParaStyle ? null : s.id))}
              style={{ color: css.color, fontWeight: css["font-weight"] as never, fontStyle: css["font-style"] as never, fontFamily: css["font-family"] }}
            >
              {s.name.replace(/^heading (\d)$/i, "Heading $1")}
            </button>
          );
        })}
      </div>
    ),
  };

  const ribbonTabs: RibbonTab[] = [
    {
      id: "home",
      label: "Home",
      quick: [B.bold, B.italic, B.underline, B.bullets, B.numbering, B.center],
      groups: [
        { label: "Styles", items: [styleChips] },
        { label: "Font", items: [fontSelect, sizeSelect, B.bold, B.italic, B.underline, B.strike, B.sup, B.sub, B.clear] },
        { label: "Font color", items: colorItems },
        { label: "Highlight", items: highlightItems },
        { label: "Paragraph", items: [B.bullets, B.numbering, B.outdent, B.indent, B.left, B.center, B.right, B.justify] },
      ],
    },
    {
      id: "insert",
      label: "Insert",
      quick: [cmdBtn("tbl", "Table", Icon.table, insertTable(3, 3)), cmdBtn("pb", "Page break", Icon.pageBreak, insertPageBreak)],
      groups: [
        {
          label: "Insert",
          items: [
            cmdBtn("tbl", "Table", Icon.table, insertTable(3, 3)),
            cmdBtn("pb", "Page break", Icon.pageBreak, insertPageBreak),
            cmdBtn("br", "Line break", Icon.lineBreak, (st, d) => {
              if (d) d(st.tr.replaceSelectionWith(schema.nodes.hard_break.create()).scrollIntoView());
              return true;
            }),
          ],
        },
        {
          label: "Table",
          items: [
            cmdBtn("ra", "Add row", Icon.rowAdd, tableCommands.addRowAfter),
            cmdBtn("ca", "Add column", Icon.colAdd, tableCommands.addColumnAfter),
            cmdBtn("rd", "Delete row", Icon.rowDel, tableCommands.deleteRow),
            cmdBtn("cd", "Delete column", Icon.colDel, tableCommands.deleteColumn),
          ],
        },
      ],
    },
    {
      id: "view",
      label: "View",
      quick: [{ id: "read", label: readMode ? "Edit" : "Read mode", icon: readMode ? Icon.edit : Icon.read, active: readMode, onTap: () => setReadMode((r) => !r) }],
      groups: [
        {
          label: "View",
          items: [{ id: "read", label: readMode ? "Edit" : "Read mode", icon: readMode ? Icon.edit : Icon.read, active: readMode, onTap: () => setReadMode((r) => !r) }],
        },
        { label: "Statistics", items: [{ id: "wc", custom: <div className="rb-info">{state ? countWords(state) : 0} words</div>, wide: true }] },
      ],
    },
  ];

  const phoneTop = (
    <header className="phone-top">
      <button className="pb" aria-label="File" onClick={() => setMenuOpen(true)}>{Icon.menu}</button>
      <div className="phone-title">
        <span className="phone-name">{current.name.replace(/\.(docx|docm)$/i, "")}</span>
        <span className="phone-sub">{dirty ? "Edited" : "Saved"}</span>
      </div>
      <button className="pb" aria-label="Undo" onMouseDown={(e) => e.preventDefault()} onClick={() => run(undo)}>{Icon.undo}</button>
      <button className="pb" aria-label="Redo" onMouseDown={(e) => e.preventDefault()} onClick={() => run(redo)}>{Icon.redo}</button>
      {readMode ? (
        <button className="pb" aria-label="Edit" onClick={() => setReadMode(false)}>{Icon.edit}</button>
      ) : (
        <button className="pb" aria-label="Save" onClick={() => void doSave()}>{Icon.save}</button>
      )}
    </header>
  );

  const phoneBottom = <PhoneRibbon tabs={ribbonTabs} hidden={readMode} />;

  return (
    <div className={`app ${phone ? "phone" : ""}`}>
      <style>{css}</style>
      {phone ? phoneTop : (
      <header className="ribbon">
        <div className="group">
          <button className="tb" title="New (Ctrl+N)" onClick={() => void doNew()}>New</button>
          <button className="tb" title="Open (Ctrl+O)" onClick={() => void doOpen()}>Open</button>
          <button className="tb" title="Save (Ctrl+S)" onClick={() => void doSave()}>Save</button>
          <button className="tb" title="Save As (Ctrl+Shift+S)" onClick={() => void doSave(true)}>Save As</button>
        </div>
        <div className="group">
          {btn("↶", "Undo (Ctrl+Z)", false, undo)}
          {btn("↷", "Redo (Ctrl+Y)", false, redo)}
        </div>
        <div className="group">
          <select title="Style" value={styleId} onChange={(e) => run(setStyle(e.target.value === current.docx.styles.defaultParaStyle ? null : e.target.value))}>
            {!styleOptions.some((s) => s.id === styleId) && <option value={styleId}>{styleId}</option>}
            {styleOptions.map((s) => (
              <option key={s.id} value={s.id}>{s.name}</option>
            ))}
          </select>
          <select title="Font" value={font ?? ""} onChange={(e) => run(setMark(m.fontFamily, e.target.value ? { name: e.target.value } : null))}>
            <option value="">(Style font)</option>
            {font && !FONTS.includes(font) && <option value={font}>{font}</option>}
            {FONTS.map((f) => (
              <option key={f} value={f} style={{ fontFamily: f }}>{f}</option>
            ))}
          </select>
          <select title="Font size" className="narrow" value={size ? String(size / 2) : ""} onChange={(e) => run(setMark(m.fontSize, e.target.value ? { hp: Number(e.target.value) * 2 } : null))}>
            <option value="">–</option>
            {size && !SIZES.includes(size / 2) && <option value={String(size / 2)}>{size / 2}</option>}
            {SIZES.map((s) => (
              <option key={s} value={String(s)}>{s}</option>
            ))}
          </select>
        </div>
        <div className="group">
          {btn("B", "Bold (Ctrl+B)", has(m.bold), toggleMark(m.bold), "b")}
          {btn("I", "Italic (Ctrl+I)", has(m.italic), toggleMark(m.italic), "i")}
          {btn("U", "Underline (Ctrl+U)", has(m.underline), toggleMark(m.underline), "u")}
          {btn("S", "Strikethrough", has(m.strike), toggleMark(m.strike), "s")}
          {btn("x²", "Superscript", state ? activeMark(state, m.vertAlign)?.attrs.val === "superscript" : false, setMark(m.vertAlign, state && activeMark(state, m.vertAlign)?.attrs.val === "superscript" ? null : { val: "superscript" }))}
          {btn("x₂", "Subscript", state ? activeMark(state, m.vertAlign)?.attrs.val === "subscript" : false, setMark(m.vertAlign, state && activeMark(state, m.vertAlign)?.attrs.val === "subscript" ? null : { val: "subscript" }))}
          <select title="Font color" className="narrow" value="" onChange={(e) => run(setMark(m.color, e.target.value === "auto" ? null : { val: e.target.value }))}>
            <option value="" disabled>A</option>
            <option value="auto">Automatic</option>
            {COLORS.map((c) => (
              <option key={c} value={c} style={{ color: `#${c}` }}>■ #{c}</option>
            ))}
          </select>
          <select title="Highlight" className="narrow" value="" onChange={(e) => run(setMark(m.highlight, e.target.value === "none" ? null : { val: e.target.value }))}>
            <option value="" disabled>🖍</option>
            <option value="none">No highlight</option>
            {["yellow", "green", "cyan", "magenta", "red", "lightGray"].map((c) => (
              <option key={c} value={c} style={{ background: HIGHLIGHT_CSS[c] }}>{c}</option>
            ))}
          </select>
        </div>
        <div className="group">
          {btn("⯇", "Align left (Ctrl+L)", !para?.attrs.align || para.attrs.align === "left" || para.attrs.align === "start", setAlign(null))}
          {btn("≡", "Center (Ctrl+E)", para?.attrs.align === "center", setAlign("center"))}
          {btn("⯈", "Align right (Ctrl+R)", para?.attrs.align === "right" || para?.attrs.align === "end", setAlign("right"))}
          {btn("☰", "Justify (Ctrl+J)", para?.attrs.align === "both", setAlign("both"))}
        </div>
        <div className="group">
          {btn("•", "Bullets", numFmt === "bullet", toggleList("bullet", ctx))}
          {btn("1.", "Numbering", !!numFmt && numFmt !== "bullet", toggleList("decimal", ctx))}
          {btn("⇤", "Decrease indent (Shift+Tab)", false, changeIndent(-1))}
          {btn("⇥", "Increase indent (Tab)", false, changeIndent(1))}
        </div>
        <div className="group">
          {btn("▦", "Insert 3×3 table", false, insertTable(3, 3))}
          {btn("+Row", "Add row below", false, tableCommands.addRowAfter)}
          {btn("+Col", "Add column right", false, tableCommands.addColumnAfter)}
          {btn("−Row", "Delete row", false, tableCommands.deleteRow)}
          {btn("−Col", "Delete column", false, tableCommands.deleteColumn)}
          {btn("⤓", "Page break (Ctrl+Enter)", false, insertPageBreak)}
        </div>
      </header>
      )}
      {error && (
        <div className="error" onClick={() => setError(null)}>
          {error}
        </div>
      )}
      {current.docx.hasMacros && <div className="notice">This document contains macros. They are kept when you save; running them is coming in a later version.</div>}
      <main className="canvas">
        <div className="page" style={pageStyle}>
          <div ref={mount} />
        </div>
      </main>
      {phone ? phoneBottom : (
        <footer className="status">
          <span>{current.path ?? current.name}</span>
          <span>{dirty ? "Unsaved changes" : "Saved"}</span>
          <span>{state ? `${countWords(state)} words` : ""}</span>
        </footer>
      )}
      {menuOpen && (
        <FilePage
          onClose={() => setMenuOpen(false)}
          onNew={() => void doNew()}
          onOpen={() => void doOpen()}
          onOpenRecent={(r) => void doOpen(r.path)}
          onSave={() => void doSave()}
          onSaveAs={() => void doSave(true)}
          status={`${current.name} · ${dirty ? "Unsaved changes" : "Saved"}`}
        />
      )}
    </div>
  );
}

function countWords(state: EditorState): number {
  const text = state.doc.textBetween(0, state.doc.content.size, " ", " ");
  return (text.match(/\S+/g) ?? []).length;
}
