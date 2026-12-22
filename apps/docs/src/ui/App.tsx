import { getCurrentWindow } from "@tauri-apps/api/window";
import { toggleMark } from "prosemirror-commands";
import { redo, undo } from "prosemirror-history";
import type { Command, EditorState } from "prosemirror-state";
import { EditorView } from "prosemirror-view";
import { lazy, Suspense, useCallback, useEffect, useMemo, useRef, useState } from "react";

const PageView = lazy(() => import("./PageView"));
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
import { FindBar } from "./FindBar";
import { LinkBar, LinkDialog } from "./LinkUI";
import { linkAt, removeLink, setLink } from "./links";
import { pictureInsertCommand, resizePicture, selectedImage } from "./pictureCommands";
import { Icon } from "./phone/icons";
import { PhoneRibbon, type RibbonItem, type RibbonTab } from "./phone/PhoneRibbon";
import { FilePage, rememberRecent } from "./phone/FilePage";
import { openExternal, pickImage } from "./files";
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
  const [tick, setTick] = useState(0);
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

  // fileKeys is memoised before find state exists; reach the setter through a ref.
  const linkDialogRef = useRef<() => void>(() => {});
  const setFindRef = useRef<(v: { replace: boolean } | null) => void>(() => {});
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
      "Mod-f": run(() => setFindRef.current({ replace: false })),
      "Mod-h": run(() => setFindRef.current({ replace: true })),
      "Mod-k": run(() => linkDialogRef.current()),
    };
  }, [doOpen, doSave, doNew]);

  // ---- editor lifecycle ----------------------------------------------------

  useEffect(() => {
    if (!mount.current) return;
    const state = createState(current.docx.doc, ctx, fileKeys);
    const v = new EditorView(mount.current, {
      state,
      // Lets the phone keyboard / OS spell checker underline mistakes.
      attributes: { spellcheck: "true", autocorrect: "on", autocapitalize: "sentences" },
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
  const [find, setFind] = useState<null | { replace: boolean }>(null);
  setFindRef.current = setFind;
  const [linkDialog, setLinkDialog] = useState<null | { href: string; text: string }>(null);
  const [zoom, setZoom] = useState(1);
  const textWidthPx = Math.max(120, Math.min((pg.widthTw - pg.marginTw.left - pg.marginTw.right) / 15, phone ? window.innerWidth - 40 : Infinity));

  const doInsertPicture = async (camera = false) => {
    try {
      const pic = await pickImage(camera);
      if (!pic) return;
      run(await pictureInsertCommand(pic, textWidthPx));
    } catch (e) {
      setError(`Couldn't insert the picture: ${(e as Error).message}`);
    }
  };
  const openLinkDialog = () => {
    const st = view.current?.state;
    if (!st) return;
    const l = linkAt(st);
    const { from, to, empty } = st.selection;
    const text = empty ? (l ? st.doc.textBetween(l.from, l.to) : "") : st.doc.textBetween(from, to);
    setLinkDialog({ href: l?.mark.attrs.href ?? "", text });
  };
  linkDialogRef.current = openLinkDialog;
  const currentLink = state ? linkAt(state) : null;
  const linkHref: string | null = currentLink ? currentLink.mark.attrs.href ?? (currentLink.mark.attrs.anchor ? `#${currentLink.mark.attrs.anchor}` : null) : null;
  const imageSel = state ? selectedImage(state) : null;

  // Pinch to zoom the page on touch screens.
  const pinch = useRef<{ d: number; z: number } | null>(null);
  const touchDist = (t: React.TouchList) => Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY);
  const onTouchStart = (e: React.TouchEvent) => {
    if (e.touches.length === 2) pinch.current = { d: touchDist(e.touches), z: zoom };
  };
  const onTouchMove = (e: React.TouchEvent) => {
    if (e.touches.length === 2 && pinch.current) {
      const z = Math.min(3, Math.max(0.5, (pinch.current.z * touchDist(e.touches)) / pinch.current.d));
      setZoom(Math.round(z * 20) / 20);
    }
  };
  const onTouchEnd = () => {
    pinch.current = null;
  };
  const [pageBytes, setPageBytes] = useState<Uint8Array | null>(null);
  const showPages = () => {
    const v = view.current;
    if (!v) return;
    try {
      setPageBytes(exportDocx(currentRef.current.docx, v.state.doc));
    } catch (e) {
      setError(`Couldn't prepare page view: ${(e as Error).message}`);
    }
  };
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
        {
          label: "Editing",
          items: [
            { id: "find", label: "Find", icon: Icon.search, onTap: () => setFind({ replace: false }) },
            { id: "replace", label: "Replace", icon: Icon.search, onTap: () => setFind({ replace: true }) },
          ],
        },
        { label: "Paragraph", items: [B.bullets, B.numbering, B.outdent, B.indent, B.left, B.center, B.right, B.justify] },
      ],
    },
    {
      id: "insert",
      label: "Insert",
      quick: [
        { id: "pic", label: "Picture", icon: Icon.picture, onTap: () => void doInsertPicture() },
        { id: "cam", label: "Camera", icon: Icon.camera, onTap: () => void doInsertPicture(true) },
        { id: "link", label: "Link", icon: Icon.link, onTap: openLinkDialog },
        cmdBtn("tbl", "Table", Icon.table, insertTable(3, 3)),
        cmdBtn("pb", "Page break", Icon.pageBreak, insertPageBreak),
      ],
      groups: [
        {
          label: "Insert",
          items: [
            { id: "pic", label: "Picture", icon: Icon.picture, onTap: () => void doInsertPicture() },
            { id: "cam", label: "Camera", icon: Icon.camera, onTap: () => void doInsertPicture(true) },
            { id: "link", label: "Link", icon: Icon.link, onTap: openLinkDialog },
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
      quick: [
        { id: "pages", label: "Page view", icon: Icon.pages, onTap: showPages },
        { id: "read", label: readMode ? "Edit" : "Read mode", icon: readMode ? Icon.edit : Icon.read, active: readMode, onTap: () => setReadMode((r) => !r) },
      ],
      groups: [
        {
          label: "View",
          items: [
            { id: "pages", label: "Page view", icon: Icon.pages, onTap: showPages },
            { id: "read", label: readMode ? "Edit" : "Read mode", icon: readMode ? Icon.edit : Icon.read, active: readMode, onTap: () => setReadMode((r) => !r) },
          ],
        },
        {
          label: `Zoom ${Math.round(zoom * 100)}%`,
          items: [
            { id: "zo", label: "Zoom out", icon: Icon.zoomOut, onTap: () => setZoom((z) => Math.max(0.5, Math.round((z - 0.1) * 10) / 10)) },
            { id: "z1", label: "100%", icon: <span className="ic-text">1:1</span>, onTap: () => setZoom(1) },
            { id: "zi", label: "Zoom in", icon: Icon.zoomIn, onTap: () => setZoom((z) => Math.min(3, Math.round((z + 0.1) * 10) / 10)) },
          ],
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
      <button className="pb" aria-label="Find" onClick={() => setFind({ replace: false })}>{Icon.search}</button>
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
        <div className="group">
          <button className="tb" title="Insert picture" onClick={() => void doInsertPicture()}>Picture</button>
          <button className="tb" title="Insert link (Ctrl+K)" onClick={openLinkDialog}>Link</button>
        </div>
        <div className="group">
          <button className="tb" title="Find (Ctrl+F)" onClick={() => setFind({ replace: false })}>Find</button>
          <button className="tb" title="Replace (Ctrl+H)" onClick={() => setFind({ replace: true })}>Replace</button>
          <button className="tb" title="Page view: see the real pages" onClick={showPages}>Page view</button>
        </div>
      </header>
      )}
      {find && view.current && <FindBar key={String(find.replace)} view={view.current} withReplace={find.replace} tick={tick} onClose={() => { setFind(null); view.current?.focus(); }} />}
      {error && (
        <div className="error" onClick={() => setError(null)}>
          {error}
        </div>
      )}
      {current.docx.hasMacros && <div className="notice">This document contains macros. They are kept when you save; running them is coming in a later version.</div>}
      <main className="canvas" onTouchStart={onTouchStart} onTouchMove={onTouchMove} onTouchEnd={onTouchEnd}>
        <div className="page" style={{ ...pageStyle, zoom }}>
          <div ref={mount} />
        </div>
      </main>
      {linkHref && !linkDialog && (
        <LinkBar
          href={linkHref}
          onOpen={() => {
            if (linkHref.startsWith("#")) return;
            openExternal(linkHref).catch((e) => setError(`Couldn't open the link: ${(e as Error).message}`));
          }}
          onEdit={openLinkDialog}
          onRemove={() => run(removeLink)}
        />
      )}
      {imageSel && !readMode && (
        <div className="picbar" onMouseDown={(e) => e.preventDefault()}>
          <span className="picbar-label">Picture {imageSel.node.attrs.width}×{imageSel.node.attrs.height}</span>
          <button className="fb-text" onClick={() => run(resizePicture(0.8, textWidthPx))}>Smaller</button>
          <button className="fb-text" onClick={() => run(resizePicture(1.25, textWidthPx))}>Larger</button>
          <button className="fb-text" onClick={() => run(resizePicture("fit", textWidthPx))}>Fit width</button>
          <button className="fb-text" onClick={() => run((st, d) => { if (d) d(st.tr.deleteSelection()); return true; })}>Delete</button>
        </div>
      )}
      {phone ? phoneBottom : (
        <footer className="status">
          <span>{current.path ?? current.name}</span>
          <span>{dirty ? "Unsaved changes" : "Saved"}</span>
          <span>{state ? `${countWords(state)} words` : ""}</span>
        </footer>
      )}
      {linkDialog && (
        <LinkDialog
          initialHref={linkDialog.href}
          initialText={linkDialog.text}
          onCancel={() => {
            setLinkDialog(null);
            view.current?.focus();
          }}
          onSave={(href, text) => {
            setLinkDialog(null);
            run(setLink(href, text));
          }}
        />
      )}
      {pageBytes && (
        <div className="pv-overlay" role="dialog" aria-label="Page view">
          <header className={phone ? "phone-top" : "pv-top"}>
            <button className={phone ? "pb" : "tb"} aria-label="Back to editing" onClick={() => setPageBytes(null)}>
              {phone ? Icon.back : "← Back to editing"}
            </button>
            <div className="phone-title">
              <span className="phone-name">Page view</span>
              <span className="phone-sub">{current.name}</span>
            </div>
          </header>
          <Suspense fallback={<div className="pv-loading">Laying out pages…</div>}>
            <PageView bytes={pageBytes} name={current.name} onError={(m) => setError(m)} />
          </Suspense>
        </div>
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
