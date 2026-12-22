import { getCurrentWindow } from "@tauri-apps/api/window";
import { toggleMark } from "prosemirror-commands";
import { redo, redoDepth, undo, undoDepth } from "prosemirror-history";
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

import { FindBar } from "./FindBar";
import { LinkBar, LinkDialog } from "./LinkUI";
import { linkAt, removeLink, setLink } from "./links";
import { pictureInsertCommand, resizePicture, selectedImage } from "./pictureCommands";
import { Icon } from "./phone/icons";
import { FilePage, loadRecent, rememberRecent } from "./phone/FilePage";
import { useIsPhone, AppShell, PhoneButton, PhoneCmd, PhoneGroup, PhoneIconBtn, PhoneIconRow, PhoneShell, Ribbon, ColorGrid, RibbonButton, RibbonGroup, RibbonStack, Icon as UiIcon, type CommandDef } from "@office/ui";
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
/** Docs' own accent colour (not Microsoft's). */
const ACCENT = "#1f5fb4";
const HIGHLIGHTS = ["yellow", "green", "cyan", "magenta", "red", "blue", "lightGray"];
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


  const [readMode, setReadMode] = useState(false);
  const [find, setFind] = useState<null | { replace: boolean }>(null);
  setFindRef.current = setFind;
  const [linkDialog, setLinkDialog] = useState<null | { href: string; text: string }>(null);
  const [zoom, setZoom] = useState(1);
  const [lastColor, setLastColor] = useState("#c00000");
  const [lastHighlight, setLastHighlight] = useState("yellow");
  const [spell, setSpell] = useState(true);
  const [info, setInfo] = useState<string | null>(null);
  useEffect(() => {
    view.current?.dom.setAttribute("spellcheck", String(spell));
  }, [spell, current.docx]);
  const wordCountText = () => {
    const st = view.current?.state;
    if (!st) return "";
    const text = st.doc.textBetween(0, st.doc.content.size, "\n", " ");
    const words = (text.match(/\S+/g) ?? []).length;
    const chars = text.replace(/\n/g, "").length;
    const charsNoSpaces = text.replace(/\s/g, "").length;
    let paras = 0;
    st.doc.descendants((n) => {
      if (n.type === schema.nodes.paragraph) {
        if (n.textContent.trim()) paras++;
        return false;
      }
      return true;
    });
    return `${words.toLocaleString()} words · ${chars.toLocaleString()} characters (${charsNoSpaces.toLocaleString()} without spaces) · ${paras.toLocaleString()} paragraphs`;
  };
  const clipboardCommand = (cmd: "cut" | "copy") => {
    view.current?.focus();
    if (!document.execCommand(cmd)) setError(`Use Ctrl+${cmd === "cut" ? "X" : "C"} to ${cmd}.`);
  };
  const pasteFromClipboard = async () => {
    const v = view.current;
    if (!v) return;
    try {
      const text = await navigator.clipboard.readText();
      v.focus();
      if (text) v.pasteText(text);
    } catch {
      setError("Use Ctrl+V to paste.");
    }
  };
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

  // ---- commands shared by the desktop ribbon and the phone ribbon ---------------

  const a = para?.attrs.align;
  const isVA = (v: string) => (state ? activeMark(state, m.vertAlign)?.attrs.val === v : false);
  interface Cmd {
    label: string;
    icon: React.ReactNode;
    run: () => void;
    active?: boolean;
    title?: string;
  }
  const c = (label: string, icon: React.ReactNode, cmd: Command, active = false, title?: string): Cmd => ({ label, icon, run: () => run(cmd), active, title });
  const clearFormatting: Command = (st, d) => {
    if (d) d(st.tr.removeMark(st.selection.from, st.selection.to).setStoredMarks([]));
    return true;
  };
  const lineBreak: Command = (st, d) => {
    if (d) d(st.tr.replaceSelectionWith(schema.nodes.hard_break.create()).scrollIntoView());
    return true;
  };
  const K = {
    bold: c("Bold", "bold", toggleMark(m.bold), has(m.bold), "Bold (Ctrl+B)"),
    italic: c("Italic", "italic", toggleMark(m.italic), has(m.italic), "Italic (Ctrl+I)"),
    underline: c("Underline", "underline", toggleMark(m.underline), has(m.underline), "Underline (Ctrl+U)"),
    strike: c("Strikethrough", "strike", toggleMark(m.strike), has(m.strike)),
    sup: c("Superscript", "superscript", setMark(m.vertAlign, isVA("superscript") ? null : { val: "superscript" }), isVA("superscript")),
    sub: c("Subscript", "subscript", setMark(m.vertAlign, isVA("subscript") ? null : { val: "subscript" }), isVA("subscript")),
    clear: c("Clear formatting", "clearFormat", clearFormatting),
    bullets: c("Bullets", "bullets", toggleList("bullet", ctx), numFmt === "bullet"),
    numbering: c("Numbering", "numbering", toggleList("decimal", ctx), !!numFmt && numFmt !== "bullet"),
    outdent: c("Decrease indent", "outdent", changeIndent(-1), false, "Decrease indent (Shift+Tab)"),
    indent: c("Increase indent", "indent", changeIndent(1), false, "Increase indent (Tab)"),
    left: c("Align left", "alignLeft", setAlign(null), !a || a === "left" || a === "start", "Align left (Ctrl+L)"),
    center: c("Center", "alignCenter", setAlign("center"), a === "center", "Center (Ctrl+E)"),
    right: c("Align right", "alignRight", setAlign("right"), a === "right" || a === "end", "Align right (Ctrl+R)"),
    justify: c("Justify", "justify", setAlign("both"), a === "both", "Justify (Ctrl+J)"),
    table: c("Table", "table", insertTable(3, 3)),
    rowAdd: c("Insert row", "insertRow", tableCommands.addRowAfter),
    colAdd: c("Insert column", "insertColumn", tableCommands.addColumnAfter),
    rowDel: c("Delete row", "deleteRow", tableCommands.deleteRow),
    colDel: c("Delete column", Icon.colDel, tableCommands.deleteColumn),
    pageBreak: c("Page break", "pageBreak", insertPageBreak, false, "Page break (Ctrl+Enter)"),
    lineBreak: c("Line break", Icon.lineBreak, lineBreak, false, "Line break (Shift+Enter)"),
    picture: { label: "Pictures", icon: "picture", run: () => void doInsertPicture() } as Cmd,
    camera: { label: "Camera", icon: Icon.camera, run: () => void doInsertPicture(true) } as Cmd,
    link: { label: "Link", icon: "link", run: openLinkDialog, title: "Link (Ctrl+K)" } as Cmd,
    find: { label: "Find", icon: "find", run: () => setFind({ replace: false }), title: "Find (Ctrl+F)" } as Cmd,
    replace: { label: "Replace", icon: "replace", run: () => setFind({ replace: true }), title: "Replace (Ctrl+H)" } as Cmd,
    pages: { label: "Page view", icon: "pageView", run: showPages } as Cmd,
    read: { label: "Read mode", icon: "readingView", run: () => setReadMode((r) => !r), active: readMode } as Cmd,
    zoomOut: { label: "Zoom out", icon: "zoomOut", run: () => setZoom((z) => Math.max(0.5, Math.round((z - 0.1) * 10) / 10)) } as Cmd,
    zoom100: { label: "100%", icon: "zoom", run: () => setZoom(1) } as Cmd,
    zoomIn: { label: "Zoom in", icon: "zoomIn", run: () => setZoom((z) => Math.min(3, Math.round((z + 0.1) * 10) / 10)) } as Cmd,
    spell: { label: "Spelling", icon: Icon.spell, run: () => setSpell((s) => !s), active: spell, title: "Underline spelling mistakes" } as Cmd,
    wordCount: { label: "Word count", icon: Icon.wordCount, run: () => setInfo(wordCountText()) } as Cmd,
  };

  const pickStyle = (id: string) => run(setStyle(id === current.docx.styles.defaultParaStyle ? null : id));
  const styleName = (n: string) => n.replace(/^heading (\d)$/i, "Heading $1").replace(/^title$/i, "Title");
  const fontSelect = (cls: string) => (
    <select className={cls} aria-label="Font" title="Font" value={font ?? ""} onChange={(e) => run(setMark(m.fontFamily, e.target.value ? { name: e.target.value } : null))}>
      <option value="">(Style font)</option>
      {font && !FONTS.includes(font) && <option value={font}>{font}</option>}
      {FONTS.map((f) => (
        <option key={f} value={f}>{f}</option>
      ))}
    </select>
  );
  const sizeSelect = (cls: string) => (
    <select className={cls} aria-label="Font size" title="Font size" value={size ? String(size / 2) : ""} onChange={(e) => run(setMark(m.fontSize, e.target.value ? { hp: Number(e.target.value) * 2 } : null))}>
      <option value="">–</option>
      {size && !SIZES.includes(size / 2) && <option value={String(size / 2)}>{size / 2}</option>}
      {SIZES.map((s) => (
        <option key={s} value={String(s)}>{s}</option>
      ))}
    </select>
  );
  const colorSelect = (cls: string) => (
    <select className={cls} aria-label="Font color" title="Font color" value="" onChange={(e) => run(setMark(m.color, e.target.value === "auto" ? null : { val: e.target.value }))}>
      <option value="" disabled>Font color</option>
      <option value="auto">Automatic</option>
      {COLORS.map((col) => (
        <option key={col} value={col} style={{ color: `#${col}` }}>■ #{col}</option>
      ))}
    </select>
  );
  const highlightSelect = (cls: string) => (
    <select className={cls} aria-label="Highlight" title="Text highlight color" value="" onChange={(e) => run(setMark(m.highlight, e.target.value === "none" ? null : { val: e.target.value }))}>
      <option value="" disabled>Highlight</option>
      <option value="none">No highlight</option>
      {HIGHLIGHTS.map((col) => (
        <option key={col} value={col} style={{ background: HIGHLIGHT_CSS[col] }}>{col}</option>
      ))}
    </select>
  );

  // ---- desktop: Office-style ribbon ------------------------------------------------

  const rb = (k: Cmd, opts: { large?: boolean; iconOnly?: boolean } = {}) => (
    <RibbonButton key={k.label} label={k.label} title={k.title ?? k.label} icon={k.icon} pressed={k.active} large={opts.large} iconOnly={opts.iconOnly} onClick={k.run} />
  );
  const styleGallery = (
    <div className="docs-style-gallery" role="listbox" aria-label="Styles">
      {styleOptions.slice(0, 8).map((s) => {
        const css = current.docx.styles.paragraph.find((p) => p.id === s.id)?.css ?? {};
        return (
          <button
            key={s.id}
            role="option"
            aria-selected={s.id === styleId}
            className={"docs-style" + (s.id === styleId ? " on" : "")}
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => pickStyle(s.id)}
            title={styleName(s.name)}
          >
            <span style={{ color: css.color, fontWeight: css["font-weight"] as never, fontStyle: css["font-style"] as never, fontFamily: css["font-family"] }}>AaBbCc</span>
            <span className="docs-style-name">{styleName(s.name)}</span>
          </button>
        );
      })}
      <select className="os-select docs-style-more" aria-label="All styles" value={styleId} onChange={(e) => pickStyle(e.target.value)}>
        {!styleOptions.some((s) => s.id === styleId) && <option value={styleId}>{styleId}</option>}
        {styleOptions.map((s) => (
          <option key={s.id} value={s.id}>{styleName(s.name)}</option>
        ))}
      </select>
    </div>
  );

  const ribbon = (
    <Ribbon
      onFile={() => setMenuOpen(true)}
      tabs={[
        {
          id: "home",
          label: "Home",
          content: (
            <>
              <RibbonGroup label="Clipboard">
                <RibbonButton large icon="paste" label="Paste" onClick={() => void pasteFromClipboard()} />
                <RibbonStack rows={2}>
                  <RibbonButton icon="cut" label="Cut" onClick={() => clipboardCommand("cut")} />
                  <RibbonButton icon="copy" label="Copy" onClick={() => clipboardCommand("copy")} />
                </RibbonStack>
              </RibbonGroup>
              <RibbonGroup label="Font">
                <div className="docs-col">
                  <div className="docs-row">{fontSelect("os-select docs-font")}{sizeSelect("os-select docs-size")}</div>
                  <div className="docs-row">
                    {[K.bold, K.italic, K.underline, K.strike, K.sub, K.sup].map((k) => rb(k, { iconOnly: true }))}
                    <RibbonButton
                      label="Font Color"
                      icon="fontColor"
                      iconOnly
                      split
                      swatch={lastColor}
                      title="Font Color"
                      onClick={() => run(setMark(m.color, { val: lastColor.slice(1).toUpperCase() }))}
                      menuContent={(close) => (
                        <ColorGrid
                          automaticLabel="Automatic"
                          onPick={(hex) => {
                            close();
                            if (hex) setLastColor(hex);
                            run(setMark(m.color, hex ? { val: hex.slice(1).toUpperCase() } : null));
                          }}
                        />
                      )}
                    />
                    <RibbonButton
                      label="Text Highlight Color"
                      icon="highlight"
                      iconOnly
                      split
                      swatch={HIGHLIGHT_CSS[lastHighlight]}
                      onClick={() => run(setMark(m.highlight, { val: lastHighlight }))}
                      menu={[
                        ...HIGHLIGHTS.map((h) => ({ label: h[0].toUpperCase() + h.slice(1).replace(/([A-Z])/g, " $1").toLowerCase(), onClick: () => { setLastHighlight(h); run(setMark(m.highlight, { val: h })); } })),
                        "separator" as const,
                        { label: "No Color", onClick: () => run(setMark(m.highlight, null)) },
                      ]}
                    />
                    {rb(K.clear, { iconOnly: true })}
                  </div>
                </div>
              </RibbonGroup>
              <RibbonGroup label="Paragraph">
                <div className="docs-col">
                  <div className="docs-row">{[K.bullets, K.numbering, K.outdent, K.indent].map((k) => rb(k, { iconOnly: true }))}</div>
                  <div className="docs-row">{[K.left, K.center, K.right, K.justify].map((k) => rb(k, { iconOnly: true }))}</div>
                </div>
              </RibbonGroup>
              <RibbonGroup label="Styles">{styleGallery}</RibbonGroup>
              <RibbonGroup label="Editing">
                <div className="docs-col">
                  {rb(K.find)}
                  {rb(K.replace)}
                </div>
              </RibbonGroup>
            </>
          ),
        },
        {
          id: "insert",
          label: "Insert",
          content: (
            <>
              <RibbonGroup label="Pages">{rb(K.pageBreak, { large: true })}</RibbonGroup>
              <RibbonGroup label="Tables">
                {rb(K.table, { large: true })}
                <div className="docs-col">
                  {rb(K.rowAdd)}
                  {rb(K.colAdd)}
                </div>
                <div className="docs-col">
                  {rb(K.rowDel)}
                  {rb(K.colDel)}
                </div>
              </RibbonGroup>
              <RibbonGroup label="Illustrations">{rb(K.picture, { large: true })}</RibbonGroup>
              <RibbonGroup label="Links">{rb(K.link, { large: true })}</RibbonGroup>
              <RibbonGroup label="Text">{rb(K.lineBreak, { large: true })}</RibbonGroup>
            </>
          ),
        },
        {
          id: "review",
          label: "Review",
          content: (
            <RibbonGroup label="Proofing">
              {rb(K.spell, { large: true })}
              {rb(K.wordCount, { large: true })}
            </RibbonGroup>
          ),
        },
        {
          id: "view",
          label: "View",
          content: (
            <>
              <RibbonGroup label="Views">
                {rb(K.read, { large: true })}
                {rb(K.pages, { large: true })}
              </RibbonGroup>
              <RibbonGroup label="Zoom">
                {rb(K.zoomOut, { large: true })}
                {rb(K.zoom100, { large: true })}
                {rb(K.zoomIn, { large: true })}
              </RibbonGroup>
            </>
          ),
        },
      ]}
    />
  );

  const statusBar = (
    <>
      <span>{state ? `${countWords(state).toLocaleString()} words` : ""}</span>
      {current.docx.hasMacros && <span title="Macros are kept when you save">Contains macros (kept, not run)</span>}
    </>
  );
  const statusRight = (
    <>
      <button className={"os-statusbtn" + (readMode ? " on" : "")} title="Read Mode" aria-label="Read mode" onClick={() => setReadMode((r) => !r)}><UiIcon name="readingView" size={14} /></button>
      <button className={"os-statusbtn" + (readMode ? "" : " on")} title="Print Layout (editing)" aria-label="Editing view" onClick={() => setReadMode(false)}><UiIcon name="edit" size={14} /></button>
      <button className="os-statusbtn" title="Page view" aria-label="Page view" onClick={showPages}><UiIcon name="pageView" size={14} /></button>
    </>
  );
  const commands: CommandDef[] = [
    ...Object.values(K).map((k) => ({ label: k.label, icon: typeof k.icon === "string" ? k.icon : undefined, run: k.run })),
    { label: "New document", icon: "new", keywords: "blank create", run: () => void doNew() },
    { label: "Open", icon: "open", keywords: "file", run: () => void doOpen() },
    { label: "Save", icon: "save", run: () => void doSave() },
    { label: "Save a copy", icon: "saveAs", keywords: "save as", run: () => void doSave(true) },
    { label: "Paste", icon: "paste", run: () => void pasteFromClipboard() },
    { label: "Cut", icon: "cut", run: () => clipboardCommand("cut") },
    { label: "Copy", icon: "copy", run: () => clipboardCommand("copy") },
  ];

  // ---- phone: shared Office-mobile shell ------------------------------------------

  const pi = (k: Cmd) => <PhoneIconBtn key={k.label} icon={k.icon} label={k.label} active={k.active} onClick={k.run} />;
  const pc = (k: Cmd, detail?: React.ReactNode) => <PhoneCmd key={k.label} icon={k.icon} label={k.label} active={k.active} detail={detail} onClick={k.run} />;
  const phoneTabs = [
    {
      id: "home",
      label: "Home",
      content: (
        <>
          <PhoneGroup title="Font">
            <PhoneIconRow>{[K.bold, K.italic, K.underline, K.strike, K.sup, K.sub].map(pi)}</PhoneIconRow>
            <div className="docs-phone-selects">
              {fontSelect("docs-phone-select")}
              {sizeSelect("docs-phone-select narrow")}
            </div>
            <div className="docs-phone-selects">
              {colorSelect("docs-phone-select")}
              {highlightSelect("docs-phone-select")}
            </div>
            {pc(K.clear)}
          </PhoneGroup>
          <PhoneGroup title="Paragraph">
            <PhoneIconRow>{[K.bullets, K.numbering, K.outdent, K.indent].map(pi)}</PhoneIconRow>
            <PhoneIconRow>{[K.left, K.center, K.right, K.justify].map(pi)}</PhoneIconRow>
          </PhoneGroup>
          <PhoneGroup title="Styles">
            {styleOptions.slice(0, 8).map((s) => (
              <PhoneCmd key={s.id} label={styleName(s.name)} active={s.id === styleId} detail={s.id === styleId ? "✓" : undefined} onClick={() => pickStyle(s.id)} />
            ))}
          </PhoneGroup>
          <PhoneGroup title="Editing">
            {pc(K.find)}
            {pc(K.replace)}
          </PhoneGroup>
        </>
      ),
    },
    {
      id: "insert",
      label: "Insert",
      content: (
        <>
          <PhoneGroup>
            {pc(K.picture)}
            {pc(K.camera)}
            {pc(K.link)}
            {pc(K.table)}
            {pc(K.pageBreak)}
            {pc(K.lineBreak)}
          </PhoneGroup>
          <PhoneGroup title="Table">
            {pc(K.rowAdd)}
            {pc(K.colAdd)}
            {pc(K.rowDel)}
            {pc(K.colDel)}
          </PhoneGroup>
        </>
      ),
    },
    {
      id: "review",
      label: "Review",
      content: (
        <PhoneGroup>
          {pc(K.spell, spell ? "On" : "Off")}
          {pc(K.wordCount, state ? countWords(state).toLocaleString() : "")}
        </PhoneGroup>
      ),
    },
    {
      id: "view",
      label: "View",
      content: (
        <>
          <PhoneGroup>
            {pc(K.pages)}
            {pc(K.read, readMode ? "On" : "Off")}
          </PhoneGroup>
          <PhoneGroup title={`Zoom ${Math.round(zoom * 100)}%`}>
            <PhoneIconRow>{[K.zoomOut, K.zoom100, K.zoomIn].map(pi)}</PhoneIconRow>
          </PhoneGroup>
        </>
      ),
    },
  ];
  const phoneActions = (
    <>
      <button className="os-phone-iconbtn" aria-label="Find" title="Find" onClick={K.find.run}><UiIcon name="find" size={22} /></button>
      <button className="os-phone-iconbtn" aria-label="Undo" title="Undo" onPointerDown={(e) => e.preventDefault()} onClick={() => run(undo)}><UiIcon name="undo" size={22} /></button>
      <button className="os-phone-iconbtn" aria-label="Redo" title="Redo" onPointerDown={(e) => e.preventDefault()} onClick={() => run(redo)}><UiIcon name="redo" size={22} /></button>
    </>
  );
  const phoneToolbar = (
    <>
      {[K.bold, K.italic, K.underline, K.bullets, K.numbering].map((k) => (
        <PhoneButton key={k.label} icon={k.icon} label={k.label} active={k.active} onClick={k.run} />
      ))}
    </>
  );
  const phoneMenu = [
    { label: "New", icon: <UiIcon name="new" size={22} />, onClick: () => void doNew() },
    { label: "Open", icon: <UiIcon name="open" size={22} />, onClick: () => void doOpen() },
    { label: "Save", icon: <UiIcon name="save" size={22} />, onClick: () => void doSave() },
    { label: "Save a copy", icon: <UiIcon name="saveAs" size={22} />, onClick: () => void doSave(true) },
    ...loadRecent()
      .slice(0, 6)
      .map((r) => ({ label: r.name, icon: Icon.recent, onClick: () => void doOpen(r.path) })),
  ];

  // ---- the document area, the same in both layouts ----------------------------------

  const bars = (
    <>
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
    </>
  );
  const findBar = find && view.current && <FindBar key={String(find.replace)} view={view.current} withReplace={find.replace} tick={tick} onClose={() => { setFind(null); view.current?.focus(); }} />;
  const documentArea = (
    <div className="docs-main">
      {!phone && findBar}
      {error && (
        <div className="error" onClick={() => setError(null)}>
          {error}
        </div>
      )}
      {info && (
        <div className="notice" onClick={() => setInfo(null)}>
          {info}
        </div>
      )}
      {current.docx.hasMacros && <div className="notice">This document contains macros. They are kept when you save; running them is coming in a later version.</div>}
      <main className="canvas" onTouchStart={onTouchStart} onTouchMove={onTouchMove} onTouchEnd={onTouchEnd}>
        <div className="page" style={{ ...pageStyle, zoom }}>
          <div ref={mount} />
        </div>
      </main>
      {!phone && bars}
    </div>
  );

  return (
    <div className={`app docs-app ${phone ? "phone" : ""}`} style={{ "--accent": ACCENT } as React.CSSProperties}>
      <style>{css}</style>
      {phone ? (
        <PhoneShell
          appName="Docs"
          docName={current.name}
          dirty={dirty}
          accentColor={ACCENT}
          menu={phoneMenu}
          actions={phoneActions}
          tabs={readMode ? undefined : phoneTabs}
          toolbar={readMode ? undefined : phoneToolbar}
          topStrip={findBar}
          bottomStrip={bars}
        >
          {documentArea}
        </PhoneShell>
      ) : (
        <AppShell
          appName="Docs"
          appIcon="D"
          accentColor={ACCENT}
          docName={current.name}
          dirty={dirty}
          saveState={dirty ? "Unsaved changes" : current.path ? "Saved to this PC" : undefined}
          quickAccess={[
            { icon: "save", label: "Save (Ctrl+S)", onClick: () => void doSave() },
            { icon: "undo", label: "Undo (Ctrl+Z)", onClick: () => run(undo), disabled: !state || !undoDepthOk(state, "undo") },
            { icon: "redo", label: "Redo (Ctrl+Y)", onClick: () => run(redo), disabled: !state || !undoDepthOk(state, "redo") },
          ]}
          commands={commands}
          ribbon={ribbon}
          status={statusBar}
          statusRight={statusRight}
          zoom={{ value: zoom, min: 0.5, max: 3, onChange: (z) => setZoom(Math.max(0.5, Math.min(3, Math.round(z * 10) / 10))), onFit: () => setZoom(1) }}
        >
          {documentArea}
        </AppShell>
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
          <header className={phone ? "os-phone-bar" : "pv-top"}>
            <button className={phone ? "os-phone-iconbtn" : "os-btn"} aria-label="Back to editing" onClick={() => setPageBytes(null)}>
              {Icon.back}
              {!phone && <span>Back to editing</span>}
            </button>
            <div className="os-phone-title">
              <span className="os-phone-app">Page view</span>
              <span className="os-phone-doc">{current.name}</span>
            </div>
          </header>
          <Suspense fallback={<div className="pv-loading">Laying out pages…</div>}>
            <PageView bytes={pageBytes} name={current.name} onError={(msg) => setError(msg)} />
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

function undoDepthOk(state: EditorState, which: "undo" | "redo"): boolean {
  return (which === "undo" ? undoDepth(state) : redoDepth(state)) > 0;
}

function countWords(state: EditorState): number {
  const text = state.doc.textBetween(0, state.doc.content.size, " ", " ");
  return (text.match(/\S+/g) ?? []).length;
}
