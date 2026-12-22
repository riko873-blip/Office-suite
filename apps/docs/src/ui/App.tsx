import { getCurrentWindow } from "@tauri-apps/api/window";
import { toggleMark } from "prosemirror-commands";
import { redo, redoDepth, undo, undoDepth } from "prosemirror-history";
import { AllSelection, TextSelection, type Command, type EditorState } from "prosemirror-state";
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
  setParaAttrs,
  setStyle,
  tableCommands,
  toggleList,
  changeIndent,
  type DocContext,
} from "./editor";

import { FindBar } from "./FindBar";
import { CommentsPane, type Anchor } from "./CommentsPane";
import { acceptAll, acceptHere, countChanges, nextChange, rejectAll, rejectHere, trackChangesPlugin, untracked, type TrackConfig } from "./trackChanges";
import { initialsOf, newParaId, nextCommentId } from "../docx/comments";
import { nextNoteId, noteReferenceXml, type NoteKind } from "../docx/notes";
import { HeaderFooterEditor, pageNumberDoc } from "./HeaderFooter";
import { findToc, headings, insertToc, tocNodes, updateToc } from "./toc";
import { applyFormat, changeCase, formatMarks, growFont, indentAny, LINE_SPACINGS, paraSpacing, setBorders, setIndentPt, setLineSpacing, setShading, setSpacingPt, sortParagraphs, toggleSpace, type CaseMode } from "./paraFormat";
import { columnInfo, MARGINS, PAPER_SIZES, pageColorFromDocument, setColumns, setMargins, setOrientation, setPageSize, type ColumnPreset } from "../docx/section";
import { readPage } from "../docx/import";
import { SYMBOLS, EMOJI, insertText, insertColumnBreak, insertSectionBreak, dateFormats } from "./insertCommands";
import { WORD_KEYMAP, WORD_SHORTCUTS } from "./shortcuts";
import { LinkBar, LinkDialog } from "./LinkUI";
import { linkAt, removeLink, setLink } from "./links";
import { pictureInsertCommand, resizePicture, selectedImage } from "./pictureCommands";
import { Icon } from "./phone/icons";
import { FilePage, loadRecent, rememberRecent } from "./phone/FilePage";
import { useIsPhone, AppShell, PhoneButton, PhoneCmd, PhoneGroup, PhoneIconBtn, PhoneIconRow, PhoneShell, Ribbon, ColorGrid, RibbonButton, RibbonGroup, RibbonStack, RibbonRow, ShortcutsDialog, Dialog, Icon as UiIcon, type CommandDef, type MenuEntry } from "@office/ui";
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

  const [author, setAuthorState] = useState(() => localStorage.getItem("docs.author") ?? "");
  const [tracking, setTracking] = useState(false);
  const trackRef = useRef<TrackConfig>({ on: false, author: "" });
  trackRef.current = { on: tracking, author: author || "Docs user" };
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
  /** App-level actions the Word shortcuts call; refreshed every render. */
  const actionsRef = useRef<Record<string, () => void>>({});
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
      F12: run(() => void doSave(true)),
      "Mod-w": run(() => void doNew()),
      ...Object.fromEntries(
        Object.entries(WORD_KEYMAP).map(([key, action]) => [key, run(() => actionsRef.current[action]?.())]),
      ),
    };
  }, [doOpen, doSave, doNew]);

  // ---- editor lifecycle ----------------------------------------------------

  useEffect(() => {
    if (!mount.current) return;
    const state = createState(current.docx.doc, ctx, fileKeys, [trackChangesPlugin(() => trackRef.current)]);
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
  const [painter, setPainter] = useState<null | { marks: readonly import("prosemirror-model").Mark[]; sticky: boolean }>(null);
  const [showMarks, setShowMarks] = useState(false);
  const [gridlines, setGridlines] = useState(false);
  const [focusMode, setFocusMode] = useState(false);
  const [autoSave, setAutoSave] = useState(() => localStorage.getItem("docs.autosave") === "1");
  const [helpOpen, setHelpOpen] = useState(false);
  const [pageInfo, setPageInfo] = useState({ page: 1, pages: 1 });
  /** Page of each top-level block, from the last layout measurement. */
  const blockPages = useRef<number[]>([]);
  const [hfActive, setHfActive] = useState<null | "header" | "footer">(null);
  const [hfVersion, setHfVersion] = useState(0);
  const [navPane, setNavPane] = useState(false);
  const [dark, setDark] = useState(() => localStorage.getItem("docs.dark") === "1");
  const [noteDialog, setNoteDialog] = useState<null | { kind: NoteKind; id: string | null; text: string }>(null);
  const [pageColor, setPageColorState] = useState<string | null>(null);
  const [showComments, setShowComments] = useState(false);
  const [draftId, setDraftId] = useState<string | null>(null);
  const [markup, setMarkup] = useState<"all" | "none" | "original">("all");
  useEffect(() => {
    setTracking(current.docx.trackingOnOpen);
    setShowComments(current.docx.comments.list.length > 0 && !phone);
    setDraftId(null);
  }, [current.docx]);
  const setAuthor = (name: string) => {
    setAuthorState(name);
    localStorage.setItem("docs.author", name);
  };
  const toggleTracking = () => {
    const on = !tracking;
    setTracking(on);
    current.docx.trackRevisions = on;
    setDirty(true);
  };
  useEffect(() => {
    setPageColorState(current.docx.pageColor !== undefined ? current.docx.pageColor : pageColorFromDocument(current.docx.pkg.getText(current.docx.mainPath) ?? ""));
  }, [current.docx]);
  const setPageColor = (hex: string | null) => {
    const c = hex ? hex.replace("#", "").toUpperCase() : null;
    current.docx.pageColor = c;
    setPageColorState(c);
    setDirty(true);
  };
  /** Change the final section's page setup (margins, size, columns...). */
  const updateSection = (fn: (sectPr: string | null) => string) => {
    const d = current.docx;
    d.sectPr = fn(d.sectPr);
    d.page = readPage(d.sectPr);
    setCurrent({ ...current });
    setDirty(true);
    view.current?.focus();
  };

  // F1 and F12 work wherever the focus is, like Word.
  useEffect(() => {
    const k = (e: KeyboardEvent) => {
      if (e.key === "F1") {
        e.preventDefault();
        setHelpOpen(true);
      } else if (e.key === "F12" && !e.ctrlKey && !(e.target as HTMLElement).closest?.(".ProseMirror")) {
        e.preventDefault();
        void doSave(true);
      }
    };
    window.addEventListener("keydown", k);
    return () => window.removeEventListener("keydown", k);
  }, [doSave]);
  // Esc leaves Focus mode; Ctrl+mouse wheel zooms, like Word.
  useEffect(() => {
    if (!focusMode) return;
    const k = (e: KeyboardEvent) => e.key === "Escape" && setFocusMode(false);
    window.addEventListener("keydown", k);
    return () => window.removeEventListener("keydown", k);
  }, [focusMode]);
  useEffect(() => {
    const w = (e: WheelEvent) => {
      if (!e.ctrlKey || !(e.target as HTMLElement).closest?.(".canvas")) return;
      e.preventDefault();
      setZoom((z) => Math.max(0.5, Math.min(3, Math.round((z + (e.deltaY < 0 ? 0.1 : -0.1)) * 10) / 10)));
    };
    window.addEventListener("wheel", w, { passive: false });
    return () => window.removeEventListener("wheel", w);
  }, []);

  // Format painter: apply on the next selection made with the mouse or finger.
  useEffect(() => {
    if (!painter) return;
    const up = () => {
      setTimeout(() => {
        const v = view.current;
        if (!v || v.state.selection.empty) return;
        applyFormat(painter.marks, null)(v.state, v.dispatch);
        if (!painter.sticky) setPainter(null);
      }, 0);
    };
    const esc = (e: KeyboardEvent) => e.key === "Escape" && setPainter(null);
    document.addEventListener("pointerup", up);
    document.addEventListener("keydown", esc);
    return () => {
      document.removeEventListener("pointerup", up);
      document.removeEventListener("keydown", esc);
    };
  }, [painter]);

  // AutoSave: write to the file on this device a couple of seconds after a change.
  useEffect(() => {
    localStorage.setItem("docs.autosave", autoSave ? "1" : "0");
  }, [autoSave]);
  useEffect(() => {
    if (!autoSave || !dirty || !current.path) return;
    const t = setTimeout(() => void doSave(), 2000);
    return () => clearTimeout(t);
  }, [autoSave, dirty, tick, current.path, doSave]);
  const toggleAutoSave = () => {
    if (!autoSave && !current.path) {
      setInfo("AutoSave works once the document is saved on this device. Choose where to save it first.");
      void doSave(true).then(() => setAutoSave(true));
      return;
    }
    setAutoSave((a) => !a);
  };

  // Page X of Y, measured from the laid-out paragraphs.
  useEffect(() => {
    const raf = requestAnimationFrame(() => {
      const v = view.current;
      if (!v) return;
      const pgSet = current.docx.page;
      const contentH = Math.max(100, (pgSet.heightTw - pgSet.marginTw.top - pgSet.marginTw.bottom) / 15) * zoom;
      let pages = 1;
      let start = 0;
      let caretPage = 1;
      const caretTop = (() => {
        try {
          return v.coordsAtPos(v.state.selection.head).top - v.dom.getBoundingClientRect().top;
        } catch {
          return 0;
        }
      })();
      const kids = Array.from(v.dom.children) as HTMLElement[];
      const top0 = v.dom.getBoundingClientRect().top;
      blockPages.current = [];
      for (const el of kids) {
        const r = el.getBoundingClientRect();
        const top = r.top - top0;
        const bottom = r.bottom - top0;
        if (bottom - start > contentH && top > start) {
          pages++;
          start = top;
        }
        if (caretTop >= top && caretTop <= bottom) caretPage = pages;
        blockPages.current.push(pages);
        const br = el.querySelector(".w-page-break, [data-sect]");
        if (br || el.hasAttribute("data-sect")) {
          pages++;
          start = bottom;
        }
      }
      // A page break at the very end doesn't start a visible page in Word unless it has content; keep it simple.
      setPageInfo((old) => (old.page === caretPage && old.pages === pages ? old : { page: Math.min(caretPage, pages), pages }));
    });
    return () => cancelAnimationFrame(raf);
  }, [tick, zoom, current]);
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

  // ---- v4: Word desktop extras ------------------------------------------------------

  const styleCss = current.docx.styles.paragraph.find((p) => p.id === styleId)?.css ?? {};
  const defaultHp = Math.round(parseFloat(String(styleCss["font-size"] ?? "11pt")) * 2) || 22;
  const spacing = paraSpacing(state);
  const cols = columnInfo(current.docx.sectPr);
  const landscape = pg.widthTw > pg.heightTw;
  const textWidthTw = pg.widthTw - pg.marginTw.left - pg.marginTw.right;
  const CASES: { mode: CaseMode; label: string }[] = [
    { mode: "sentence", label: "Sentence case." },
    { mode: "lower", label: "lowercase" },
    { mode: "upper", label: "UPPERCASE" },
    { mode: "title", label: "Capitalize Each Word" },
    { mode: "toggle", label: "tOGGLE cASE" },
  ];
  const caseCycle = useRef(0);
  const painterClip = useRef<readonly import("prosemirror-model").Mark[] | null>(null);
  const moveParagraph = (dir: -1 | 1): Command => (st, d) => {
    const { $from } = st.selection;
    const depth = $from.depth;
    if (depth < 1) return false;
    const idx = $from.index(depth - 1);
    const parent = $from.node(depth - 1);
    const other = idx + dir;
    if (other < 0 || other >= parent.childCount) return false;
    if (d) {
      const start = $from.before(depth);
      const node = $from.node(depth);
      const tr = st.tr.delete(start, start + node.nodeSize);
      const sib = parent.child(other);
      const insertAt = dir < 0 ? start - sib.nodeSize : start + sib.nodeSize;
      tr.insert(insertAt, node);
      const offset = st.selection.from - start;
      tr.setSelection(TextSelection.create(tr.doc, insertAt + offset));
      d(tr.scrollIntoView());
    }
    return true;
  };
  const clearPara: Command = setParaAttrs(() => ({ styleId: null, align: null, numId: null, ilvl: 0, pPr: [] }));
  const hanging = (on: boolean): Command => setIndentPt("firstLine", on ? -36 : 0);
  const focusSelect = (label: string) => (document.querySelector(`select[aria-label="${label}"]`) as HTMLSelectElement | null)?.focus();
  // ---- v5: comments and track changes -------------------------------------------

  const store = current.docx.comments;
  const anchors = new Map<string, Anchor>();
  state?.doc.descendants((n, pos) => {
    if (!n.isInline) return true;
    for (const mk of n.marks) {
      if (mk.type !== m.comment) continue;
      const id = String(mk.attrs.id);
      const a = anchors.get(id);
      if (a) {
        a.to = pos + n.nodeSize;
        a.text += n.isText ? n.text : "";
      } else anchors.set(id, { from: pos, to: pos + n.nodeSize, text: n.isText ? n.text ?? "" : "" });
    }
    return false;
  });
  const activeComment = state ? (state.selection.$from.marks().find((x) => x.type === m.comment)?.attrs.id as string | undefined) ?? null : null;
  const changes = state ? countChanges(state) : 0;
  const commentsChanged = () => {
    store.dirty = true;
    setDirty(true);
    setTick((t) => t + 1);
  };
  const runUntracked = (fn: (st: EditorState) => import("prosemirror-state").Transaction | null) => {
    const v = view.current;
    if (!v) return;
    const tr = fn(v.state);
    if (tr) v.dispatch(untracked(tr));
  };
  const newComment = () => {
    const v = view.current;
    if (!v) return;
    let { from, to } = v.state.selection;
    if (from === to) {
      // Like Word: comment on the word at the cursor.
      const $p = v.state.selection.$from;
      const text = $p.parent.textContent;
      const off = $p.parentOffset;
      let a = off;
      let b = off;
      while (a > 0 && /\w/.test(text[a - 1])) a--;
      while (b < text.length && /\w/.test(text[b])) b++;
      if (a === b) {
        setInfo("Select some text to comment on.");
        return;
      }
      from = $p.start() + a;
      to = $p.start() + b;
    }
    const id = nextCommentId(store);
    const name = author || "Docs user";
    store.list.push({ id, author: name, initials: initialsOf(name), date: new Date().toISOString().replace(/\.\d+Z$/, "Z"), text: "", paraId: newParaId(), parentParaId: null, done: false, xml: null });
    runUntracked((st) => {
      const tr = st.tr.addMark(from, to, m.comment.create({ id }));
      return tr.setSelection(TextSelection.create(tr.doc, to));
    });
    setDraftId(id);
    setShowComments(true);
  };
  const removeCommentMarks = (ids: Set<string>) =>
    runUntracked((st) => {
      const tr = st.tr;
      st.doc.descendants((n, pos) => {
        if (!n.isInline) return true;
        for (const mk of n.marks) if (mk.type === m.comment && ids.has(String(mk.attrs.id))) tr.removeMark(pos, pos + n.nodeSize, mk);
        return false;
      });
      return tr.docChanged ? tr : null;
    });
  const deleteComment = (id: string) => {
    const c = store.list.find((x) => x.id === id);
    if (!c) return;
    const ids = new Set([id, ...store.list.filter((r) => r.parentParaId && r.parentParaId === c.paraId).map((r) => r.id)]);
    store.list = store.list.filter((x) => !ids.has(x.id));
    removeCommentMarks(ids);
    if (draftId === id) setDraftId(null);
    commentsChanged();
  };
  const deleteAllComments = () => {
    const ids = new Set(store.list.map((c) => c.id));
    store.list = [];
    removeCommentMarks(ids);
    commentsChanged();
  };
  const selectComment = (id: string) => {
    const a = anchors.get(id);
    const v = view.current;
    if (!a || !v) return;
    v.dispatch(v.state.tr.setSelection(TextSelection.create(v.state.doc, a.from, a.to)).scrollIntoView());
    v.focus();
  };
  const commentOrder = [...anchors.entries()].filter(([id]) => store.list.some((c) => c.id === id && !c.parentParaId)).sort((a, b) => a[1].from - b[1].from);
  const stepComment = (dir: 1 | -1) => {
    if (!commentOrder.length || !state) return;
    const here = state.selection.from;
    const next = dir > 0 ? commentOrder.find(([, a]) => a.from > here) ?? commentOrder[0] : [...commentOrder].reverse().find(([, a]) => a.from < here) ?? commentOrder[commentOrder.length - 1];
    setShowComments(true);
    selectComment(next[0]);
  };
  const commentsPane = showComments && (
    <CommentsPane
      comments={store.list}
      anchors={anchors}
      activeId={activeComment}
      draftId={draftId}
      author={author}
      onAuthor={setAuthor}
      onSelect={selectComment}
      onSaveDraft={(id, text) => {
        const c = store.list.find((x) => x.id === id);
        if (c) c.text = text;
        setDraftId(null);
        commentsChanged();
      }}
      onCancelDraft={(id) => {
        setDraftId(null);
        deleteComment(id);
      }}
      onReply={(id, text) => {
        const parent = store.list.find((x) => x.id === id);
        const a = anchors.get(id);
        if (!parent || !a) return;
        if (!parent.paraId) parent.paraId = newParaId();
        const rid = nextCommentId(store);
        const name = author || "Docs user";
        store.list.push({ id: rid, author: name, initials: initialsOf(name), date: new Date().toISOString().replace(/\.\d+Z$/, "Z"), text, paraId: newParaId(), parentParaId: parent.paraId, done: false, xml: null });
        runUntracked((st) => st.tr.addMark(a.from, a.to, m.comment.create({ id: rid })));
        commentsChanged();
      }}
      onResolve={(id, done) => {
        const c = store.list.find((x) => x.id === id);
        if (c) {
          c.done = done;
          commentsChanged();
        }
      }}
      onDelete={deleteComment}
      onClose={() => setShowComments(false)}
    />
  );

  // ---- v5: headers/footers, references, navigation ---------------------------------

  const pageOf = (pos: number) => {
    const st = view.current?.state;
    if (!st) return 1;
    return blockPages.current[st.doc.resolve(Math.min(pos, st.doc.content.size)).index(0)] ?? 1;
  };
  const hfChanged = () => {
    setDirty(true);
    setTick((t) => t + 1);
  };
  const setHf = (kind: "header" | "footer", doc: import("prosemirror-model").Node | null) => {
    const part = current.docx[kind];
    part.doc = doc ?? schema.nodes.doc.create(null, schema.nodes.paragraph.create());
    part.changed = true;
    setHfVersion((v) => v + 1);
    hfChanged();
  };
  const pageNumberMenu: MenuEntry[] = [
    { heading: "Top of Page" },
    ...(["left", "center", "right"] as const).map((a) => ({ label: `Plain Number (${a})`, onClick: () => setHf("header", pageNumberDoc(a, false)) })),
    { heading: "Bottom of Page" },
    ...(["left", "center", "right"] as const).map((a) => ({ label: `Plain Number (${a})`, onClick: () => setHf("footer", pageNumberDoc(a, false)) })),
    { label: "Page X of Y (center)", onClick: () => setHf("footer", pageNumberDoc("center", true)) },
    "separator" as const,
    { label: "Remove Page Numbers", onClick: () => { for (const k of ["header", "footer"] as const) { const p = current.docx[k]; let has = false; p.doc.descendants((n) => void (/PAGE/.test(n.attrs?.xml ?? "") && (has = true))); if (has) setHf(k, null); } } },
  ];
  const buildToc = (doc: import("prosemirror-model").Node) => tocNodes(doc, current.docx.styles, pageOf);
  const tocMenu: MenuEntry[] = [
    { label: "Automatic Table", description: "Headings 1 to 3, with page numbers", onClick: () => { const st = view.current?.state; if (st) run(insertToc(buildToc(st.doc))); } },
    { label: "Update Table", disabled: !state || !findToc(state.doc), onClick: () => run(updateToc(buildToc)) },
    { label: "Remove Table of Contents", disabled: !state || !findToc(state.doc), onClick: () => run((st, d) => { const t = findToc(st.doc); if (!t) return false; if (d) d(st.tr.delete(t.from, t.to)); return true; }) },
  ];
  const notes = current.docx.notes;
  const noteRefs = (kind: NoteKind) => {
    const ids: string[] = [];
    state?.doc.descendants((n) => {
      if (n.type === schema.nodes.opaque_inline) for (const mm of (n.attrs.xml as string).matchAll(new RegExp(`<w:${kind}Reference w:id="([^"]+)"`, "g"))) ids.push(mm[1]);
      return true;
    });
    return ids;
  };
  const insertNote = (kind: NoteKind) => setNoteDialog({ kind, id: null, text: "" });
  const saveNote = () => {
    if (!noteDialog) return;
    const { kind, id, text } = noteDialog;
    if (id) {
      const n = notes[kind].find((x) => x.id === id);
      if (n && n.text !== text) {
        n.text = text;
        n.xml = null;
      }
    } else {
      const nid = nextNoteId(notes, kind);
      notes[kind].push({ id: nid, text, xml: null });
      run((st, d) => {
        if (d) d(st.tr.replaceSelectionWith(schema.nodes.opaque_inline.create({ xml: noteReferenceXml(kind, nid), text: "", kind: `${kind}Reference` }), false).scrollIntoView());
        return true;
      });
    }
    notes.dirty = true;
    setNoteDialog(null);
    setDirty(true);
    setTick((t) => t + 1);
  };
  const stepNote = (kind: NoteKind) => {
    const v = view.current;
    if (!v) return;
    const here = v.state.selection.to;
    let target = -1;
    let first = -1;
    v.state.doc.descendants((n, pos) => {
      if (n.type === schema.nodes.opaque_inline && n.attrs.kind === `${kind}Reference`) {
        if (first < 0) first = pos;
        if (target < 0 && pos >= here) target = pos;
      }
      return true;
    });
    const at = target >= 0 ? target : first;
    if (at >= 0) {
      v.dispatch(v.state.tr.setSelection(TextSelection.create(v.state.doc, at + 1)).scrollIntoView());
      v.focus();
    }
  };
  const footList = (kind: NoteKind) => {
    const refs = noteRefs(kind);
    return refs.map((id, i) => ({ n: i + 1, note: notes[kind].find((x) => x.id === id) })).filter((x) => x.note);
  };
  const navHeadings = navPane && state ? headings(state.doc, current.docx.styles) : [];
  const exportPdf = () => {
    if (phone) {
      setInfo("Printing and PDF export work in the Windows app.");
      return;
    }
    setInfo("In the print window, choose “Microsoft Print to PDF” or “Save as PDF” as the printer.");
    setTimeout(() => window.print(), 50);
  };

  actionsRef.current = {
    insertFootnote: () => insertNote("footnote"),
    exportPdf,
    insertEndnote: () => insertNote("endnote"),
    toggleTracking,
    newComment,
    subscript: K.sub.run,
    superscript: K.sup.run,
    growFont: () => run(growFont(1, defaultHp)),
    shrinkFont: () => run(growFont(-1, defaultHp)),
    growFont1: () => run(setMark(m.fontSize, { hp: (size ?? defaultHp) + 2 })),
    shrinkFont1: () => run(setMark(m.fontSize, { hp: Math.max(2, (size ?? defaultHp) - 2) })),
    cycleCase: () => {
      const modes: CaseMode[] = ["upper", "lower", "sentence"];
      run(changeCase(modes[caseCycle.current++ % 3]));
    },
    upperCase: () => run(changeCase("upper")),
    clearChar: K.clear.run,
    copyFormat: () => {
      const st = view.current?.state;
      if (st) painterClip.current = formatMarks(st);
    },
    pasteFormat: () => painterClip.current && run(applyFormat(painterClip.current, null)),
    doubleUnderline: () => run(setMark(m.underline, has(m.underline) && state && activeMark(state, m.underline)?.attrs.val === "double" ? null : { val: "double", xml: null })),
    single: () => run(setLineSpacing(1)),
    double: () => run(setLineSpacing(2)),
    onePointFive: () => run(setLineSpacing(1.5)),
    spaceBefore: () => run(toggleSpace("before")),
    indent: () => run(indentAny(1)),
    outdent: () => run(indentAny(-1)),
    hanging: () => run(hanging(true)),
    unhanging: () => run(hanging(false)),
    clearPara: () => run(clearPara),
    normalStyle: () => run(setStyle(null)),
    bullets: K.bullets.run,
    showMarks: () => setShowMarks((v) => !v),
    columnBreak: () => run(insertColumnBreak),
    insertDate: () => run(insertText(dateFormats()[0])),
    insertTime: () => run(insertText(dateFormats()[5])),
    copyright: () => run(insertText("©")),
    registered: () => run(insertText("®")),
    trademark: () => run(insertText("™")),
    ellipsis: () => run(insertText("…")),
    emDash: () => run(insertText("—")),
    moveUp: () => run(moveParagraph(-1)),
    moveDown: () => run(moveParagraph(1)),
    spelling: K.spell.run,
    printLayout: () => setReadMode(false),
    goTo: K.find.run,
    help: () => setHelpOpen(true),
    focusFont: () => focusSelect("Font"),
    focusSize: () => focusSelect("Font size"),
  };

  const selectAll: Command = (st, d) => {
    if (d) d(st.tr.setSelection(new AllSelection(st.doc)));
    return true;
  };
  const selectParagraph: Command = (st, d) => {
    const { $from, $to } = st.selection;
    if (d) d(st.tr.setSelection(TextSelection.create(st.doc, $from.start(), $to.end())));
    return true;
  };
  const fitWidth = () => {
    const canvas = document.querySelector(".canvas") as HTMLElement | null;
    if (!canvas) return;
    const z = (canvas.clientWidth - 48) / (pg.widthTw / 15);
    setZoom(Math.max(0.5, Math.min(3, Math.round(z * 100) / 100)));
  };
  const painterBtn = (
    <RibbonButton
      label="Format Painter"
      icon="formatPainter"
      pressed={!!painter}
      title="Format Painter: click, then select text to copy the formatting to it. Double-click to keep it on."
      onClick={(e) => {
        const st = view.current?.state;
        if (!st) return;
        if (painter) setPainter(null);
        else setPainter({ marks: formatMarks(st), sticky: e.detail >= 2 });
      }}
    />
  );
  const marginMenu: MenuEntry[] = MARGINS.map((mp) => ({
    label: mp.name,
    description: `Top ${mp.top / 1440}" · Left ${mp.left / 1440}"`,
    checked: pg.marginTw.top === mp.top && pg.marginTw.left === mp.left && pg.marginTw.right === mp.right,
    onClick: () => updateSection((sp) => setMargins(sp, mp)),
  }));
  const sizeMenu: MenuEntry[] = PAPER_SIZES.map((ps) => ({
    label: ps.name,
    description: ps.detail,
    checked: Math.min(pg.widthTw, pg.heightTw) === ps.w && Math.max(pg.widthTw, pg.heightTw) === ps.h,
    onClick: () => updateSection((sp) => setPageSize(sp, ps.w, ps.h)),
  }));
  const orientMenu: MenuEntry[] = [
    { label: "Portrait", checked: !landscape, onClick: () => updateSection((sp) => setOrientation(sp, false)) },
    { label: "Landscape", checked: landscape, onClick: () => updateSection((sp) => setOrientation(sp, true)) },
  ];
  const colMenu: MenuEntry[] = ([["one", "One"], ["two", "Two"], ["three", "Three"], ["left", "Left"], ["right", "Right"]] as [ColumnPreset, string][]).map(([k, label]) => ({
    label,
    checked: cols.preset === k,
    onClick: () => updateSection((sp) => setColumns(sp, k, textWidthTw)),
  }));
  const breaksMenu: MenuEntry[] = [
    { heading: "Page Breaks" },
    { label: "Page", shortcut: "Ctrl+Enter", onClick: K.pageBreak.run },
    { label: "Column", shortcut: "Ctrl+Shift+Enter", onClick: () => run(insertColumnBreak) },
    { label: "Text Wrapping", shortcut: "Shift+Enter", onClick: K.lineBreak.run },
    { heading: "Section Breaks" },
    { label: "Next Page", onClick: () => run(insertSectionBreak("nextPage", () => current.docx.sectPr)) },
    { label: "Continuous", onClick: () => run(insertSectionBreak("continuous", () => current.docx.sectPr)) },
    { label: "Even Page", onClick: () => run(insertSectionBreak("evenPage", () => current.docx.sectPr)) },
    { label: "Odd Page", onClick: () => run(insertSectionBreak("oddPage", () => current.docx.sectPr)) },
  ];
  const lineMenu: MenuEntry[] = [
    ...LINE_SPACINGS.map((l) => ({ label: l.toFixed(l % 1 ? (l * 100) % 10 ? 2 : 1 : 1), checked: spacing.line !== null && Math.abs(spacing.line - l) < 0.01, onClick: () => run(setLineSpacing(l)) })),
    "separator" as const,
    { label: (spacing.before ?? 0) > 0 ? "Remove Space Before Paragraph" : "Add Space Before Paragraph", onClick: () => run(toggleSpace("before")) },
    { label: (spacing.after ?? 0) > 0 ? "Remove Space After Paragraph" : "Add Space After Paragraph", onClick: () => run(toggleSpace("after")) },
  ];
  const borderMenu: MenuEntry[] = [
    { label: "Bottom Border", onClick: () => run(setBorders("bottom")) },
    { label: "Top Border", onClick: () => run(setBorders("top")) },
    { label: "Left Border", onClick: () => run(setBorders("left")) },
    { label: "Right Border", onClick: () => run(setBorders("right")) },
    { label: "No Border", onClick: () => run(setBorders("none")) },
    { label: "All Borders", onClick: () => run(setBorders("all")) },
    { label: "Outside Borders", onClick: () => run(setBorders("outside")) },
  ];
  const listMenu: MenuEntry[] = [
    { heading: "List Library" },
    { label: "1.  a.  i.", description: "Numbered, Tab for the next level", onClick: K.numbering.run },
    { label: "•  o  ▪", description: "Bulleted, Tab for the next level", onClick: K.bullets.run },
    "separator" as const,
    { label: "Change List Level: deeper", shortcut: "Tab", onClick: () => run(indentAny(1)) },
    { label: "Change List Level: higher", shortcut: "Shift+Tab", onClick: () => run(indentAny(-1)) },
  ];
  const symbolMenu = (close: () => void) => (
    <div className="docs-symbols">
      <div className="os-menu-heading">Symbols</div>
      <div className="docs-symbol-grid">
        {SYMBOLS.map((c) => (
          <button key={c} onClick={() => { close(); run(insertText(c)); }}>{c}</button>
        ))}
      </div>
      <div className="os-menu-heading">Emoji</div>
      <div className="docs-symbol-grid">
        {EMOJI.map((c) => (
          <button key={c} onClick={() => { close(); run(insertText(c)); }}>{c}</button>
        ))}
      </div>
    </div>
  );
  const tablePicker = (close: () => void) => <TablePicker onPick={(r, c) => { close(); run(insertTable(r, c)); }} />;
  const numInput = (label: string, value: number | null, onSet: (v: number) => void, unit = "pt") => (
    <label className="docs-num">
      <span>{label}</span>
      <input
        type="number"
        step={unit === "pt" ? 6 : 0.1}
        value={value === null ? "" : unit === "in" ? Math.round((value / 72) * 100) / 100 : value}
        placeholder="0"
        onChange={(e) => {
          const v = Number(e.target.value);
          if (!Number.isFinite(v)) return;
          onSet(unit === "in" ? v * 72 : v);
        }}
      />
      <span className="docs-num-unit">{unit === "in" ? '"' : "pt"}</span>
    </label>
  );

  const fontColorBtn = (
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
  );
  const highlightBtn = (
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
  );
  const ribbon = (
    <Ribbon
      onFile={() => setMenuOpen(true)}
      tabRowEnd={
        <RibbonButton
          label={readMode ? "Viewing" : "Editing"}
          icon={readMode ? "readingView" : "edit"}
          title="Editing mode"
          menu={[
            { label: "Editing", description: "Edit the document", checked: !readMode, onClick: () => setReadMode(false) },
            { label: "Viewing", description: "Read without changing anything", checked: readMode, onClick: () => setReadMode(true) },
          ]}
        />
      }
      tabs={[
        {
          id: "home",
          label: "Home",
          content: (
            <>
              <RibbonGroup label="Clipboard">
                <RibbonButton
                  large
                  split
                  icon="paste"
                  label="Paste"
                  onClick={() => void pasteFromClipboard()}
                  menu={[
                    { label: "Keep Text Only", onClick: () => void pasteFromClipboard() },
                    { label: "Paste Formatting", shortcut: "Ctrl+Shift+V", onClick: () => actionsRef.current.pasteFormat() },
                  ]}
                />
                <RibbonStack rows={3}>
                  <RibbonButton icon="cut" label="Cut" onClick={() => clipboardCommand("cut")} />
                  <RibbonButton icon="copy" label="Copy" onClick={() => clipboardCommand("copy")} />
                  {painterBtn}
                </RibbonStack>
              </RibbonGroup>
              <RibbonGroup label="Font">
                <RibbonStack rows={2}>
                  <RibbonRow>
                    {fontSelect("os-select docs-font")}
                    {sizeSelect("os-select docs-size")}
                    <RibbonButton label="Grow Font" icon="grow" iconOnly title="Increase Font Size (Ctrl+Shift+>)" onClick={() => run(growFont(1, defaultHp))} />
                    <RibbonButton label="Shrink Font" icon="shrink" iconOnly title="Decrease Font Size (Ctrl+Shift+<)" onClick={() => run(growFont(-1, defaultHp))} />
                    <RibbonButton label="Change Case" icon="changeCase" iconOnly title="Change Case (Shift+F3)" menu={CASES.map((c) => ({ label: c.label, onClick: () => run(changeCase(c.mode)) }))} />
                    {rb(K.clear, { iconOnly: true })}
                  </RibbonRow>
                  <RibbonRow>
                    {[K.bold, K.italic, K.underline, K.strike, K.sub, K.sup].map((k) => rb(k, { iconOnly: true }))}
                    {highlightBtn}
                    {fontColorBtn}
                  </RibbonRow>
                </RibbonStack>
              </RibbonGroup>
              <RibbonGroup label="Paragraph">
                <RibbonStack rows={2}>
                  <RibbonRow>
                    {[K.bullets, K.numbering].map((k) => rb(k, { iconOnly: true }))}
                    <RibbonButton label="Multilevel List" icon="numbering" iconOnly title="Multilevel List" menu={listMenu} />
                    <RibbonButton label="Decrease Indent" icon="outdent" iconOnly title="Decrease Indent (Ctrl+Shift+M)" onClick={() => run(indentAny(-1))} />
                    <RibbonButton label="Increase Indent" icon="indent" iconOnly title="Increase Indent (Ctrl+M)" onClick={() => run(indentAny(1))} />
                    <RibbonButton label="Sort" icon="sort" iconOnly title="Sort the selected paragraphs" menu={[
                      { label: "Sort A to Z", onClick: () => { const v = view.current; if (v && !sortParagraphs(false)(v.state)) setInfo("Select two or more paragraphs to sort."); else run(sortParagraphs(false)); } },
                      { label: "Sort Z to A", onClick: () => run(sortParagraphs(true)) },
                    ]} />
                    <RibbonButton label="Show/Hide ¶" icon={<span className="docs-pilcrow">¶</span>} iconOnly pressed={showMarks} title="Show/Hide ¶ (Ctrl+Shift+8)" onClick={() => setShowMarks((v) => !v)} />
                  </RibbonRow>
                  <RibbonRow>
                    {[K.left, K.center, K.right, K.justify].map((k) => rb(k, { iconOnly: true }))}
                    <RibbonButton label="Line and Paragraph Spacing" icon="lineSpacing" iconOnly menu={lineMenu} />
                    <RibbonButton
                      label="Shading"
                      icon="fill"
                      iconOnly
                      swatch={spacing.shading && spacing.shading !== "auto" ? `#${spacing.shading}` : undefined}
                      menuContent={(close) => <ColorGrid noneLabel="No Color" onPick={(hex) => { close(); run(setShading(hex)); }} />}
                    />
                    <RibbonButton label="Borders" icon="borders" iconOnly menu={borderMenu} />
                  </RibbonRow>
                </RibbonStack>
              </RibbonGroup>
              <RibbonGroup label="Styles">{styleGallery}</RibbonGroup>
              <RibbonGroup label="Editing">
                <RibbonStack rows={3}>
                  {rb(K.find)}
                  {rb(K.replace)}
                  <RibbonButton label="Select" icon="selectAll" menu={[
                    { label: "Select All", shortcut: "Ctrl+A", onClick: () => run(selectAll) },
                    { label: "Select Paragraph", onClick: () => run(selectParagraph) },
                  ]} />
                </RibbonStack>
              </RibbonGroup>
            </>
          ),
        },
        {
          id: "insert",
          label: "Insert",
          content: (
            <>
              <RibbonGroup label="Pages">
                {rb(K.pageBreak, { large: true })}
              </RibbonGroup>
              <RibbonGroup label="Tables">
                <RibbonButton large label="Table" icon="table" menuContent={tablePicker} />
                <RibbonStack rows={2}>
                  <RibbonButton label="Rows" icon="insertRow" menu={[
                    { label: "Insert Row Below", onClick: K.rowAdd.run },
                    { label: "Insert Row Above", onClick: () => run(tableCommands.addRowBefore) },
                    { label: "Delete Row", onClick: K.rowDel.run },
                  ]} />
                  <RibbonButton label="Columns" icon="insertColumn" menu={[
                    { label: "Insert Column Right", onClick: K.colAdd.run },
                    { label: "Insert Column Left", onClick: () => run(tableCommands.addColumnBefore) },
                    { label: "Delete Column", onClick: K.colDel.run },
                  ]} />
                </RibbonStack>
              </RibbonGroup>
              <RibbonGroup label="Illustrations">{rb(K.picture, { large: true })}</RibbonGroup>
              <RibbonGroup label="Links">{rb(K.link, { large: true })}</RibbonGroup>
              <RibbonGroup label="Header & Footer">
                <RibbonButton large label="Header" icon="headerFooter" menu={[
                  { label: "Edit Header", onClick: () => setHfActive("header") },
                  { label: "Remove Header", onClick: () => setHf("header", null) },
                ]} />
                <RibbonButton large label="Footer" icon="headerFooter" menu={[
                  { label: "Edit Footer", onClick: () => setHfActive("footer") },
                  { label: "Remove Footer", onClick: () => setHf("footer", null) },
                ]} />
                <RibbonButton large label="Page Number" icon="numbering" menu={pageNumberMenu} />
              </RibbonGroup>
              <RibbonGroup label="Text">
                <RibbonButton large label="Date & Time" icon="calendar" menu={dateFormats().map((f) => ({ label: f, onClick: () => run(insertText(f)) }))} />
                {rb(K.lineBreak, { large: true })}
              </RibbonGroup>
              <RibbonGroup label="Symbols">
                <RibbonButton large label="Symbol" icon="symbol" menuContent={symbolMenu} />
              </RibbonGroup>
            </>
          ),
        },
        {
          id: "design",
          label: "Design",
          content: (
            <RibbonGroup label="Page Background">
              <RibbonButton
                large
                label="Page Color"
                icon="fill"
                swatch={pageColor ? `#${pageColor}` : undefined}
                menuContent={(close) => <ColorGrid noneLabel="No Color" onPick={(hex) => { close(); setPageColor(hex); }} />}
              />
            </RibbonGroup>
          ),
        },
        {
          id: "layout",
          label: "Layout",
          content: (
            <>
              <RibbonGroup label="Page Setup">
                <RibbonButton large label="Margins" icon="margins" menu={marginMenu} />
                <RibbonButton large label="Orientation" icon="orientation" menu={orientMenu} />
                <RibbonButton large label="Size" icon="pageSize" menu={sizeMenu} />
                <RibbonButton large label="Columns" icon="columns" menu={colMenu} />
                <RibbonButton large label="Breaks" icon="pageBreak" menu={breaksMenu} />
              </RibbonGroup>
              <RibbonGroup label="Paragraph">
                <RibbonStack rows={3}>
                  <span className="docs-num-head">Indent</span>
                  {numInput("Left", spacing.left, (v) => run(setIndentPt("left", v)), "in")}
                  {numInput("Right", spacing.right, (v) => run(setIndentPt("right", v)), "in")}
                </RibbonStack>
                <RibbonStack rows={3}>
                  <span className="docs-num-head">Spacing</span>
                  {numInput("Before", spacing.before, (v) => run(setSpacingPt("before", v)))}
                  {numInput("After", spacing.after, (v) => run(setSpacingPt("after", v)))}
                </RibbonStack>
              </RibbonGroup>
            </>
          ),
        },
        {
          id: "references",
          label: "References",
          content: (
            <>
              <RibbonGroup label="Table of Contents">
                <RibbonButton large label="Table of Contents" icon="numbering" menu={tocMenu} />
                <RibbonButton label="Update Table" icon="check" disabled={!state || !findToc(state.doc)} onClick={() => run(updateToc(buildToc))} />
              </RibbonGroup>
              <RibbonGroup label="Footnotes">
                <RibbonButton large label="Insert Footnote" icon="superscript" title="Insert Footnote (Ctrl+Alt+F)" onClick={() => insertNote("footnote")} />
                <RibbonStack rows={2}>
                  <RibbonButton label="Insert Endnote" icon="superscript" title="Insert Endnote (Ctrl+Alt+D)" onClick={() => insertNote("endnote")} />
                  <RibbonButton label="Next Footnote" icon="chevronDown" menu={[
                    { label: "Next Footnote", onClick: () => stepNote("footnote") },
                    { label: "Next Endnote", onClick: () => stepNote("endnote") },
                  ]} />
                </RibbonStack>
              </RibbonGroup>
            </>
          ),
        },
        {
          id: "review",
          label: "Review",
          content: (
            <>
              <RibbonGroup label="Proofing">
                {rb(K.spell, { large: true })}
                {rb(K.wordCount, { large: true })}
              </RibbonGroup>
              <RibbonGroup label="Comments">
                <RibbonButton large label="New Comment" icon="comment" title="New Comment (Ctrl+Alt+M)" onClick={newComment} />
                <RibbonStack rows={3}>
                  <RibbonButton label="Delete" icon="delete" disabled={!store.list.length} menu={[
                    { label: "Delete", disabled: !activeComment, onClick: () => activeComment && deleteComment(activeComment) },
                    { label: "Delete All Comments in Document", onClick: deleteAllComments },
                  ]} />
                  <RibbonButton label="Previous" icon="chevronUp" disabled={!commentOrder.length} onClick={() => stepComment(-1)} />
                  <RibbonButton label="Next" icon="chevronDown" disabled={!commentOrder.length} onClick={() => stepComment(1)} />
                </RibbonStack>
                <RibbonButton large label="Show Comments" icon="comment" pressed={showComments} onClick={() => setShowComments((v) => !v)} />
              </RibbonGroup>
              <RibbonGroup label="Tracking">
                <RibbonButton large label="Track Changes" icon="edit" pressed={tracking} title="Track Changes (Ctrl+Shift+E)" onClick={toggleTracking} />
                <RibbonStack rows={2}>
                  <select className="os-select docs-markup" aria-label="Display for review" value={markup} onChange={(e) => setMarkup(e.target.value as typeof markup)}>
                    <option value="all">All Markup</option>
                    <option value="none">No Markup</option>
                    <option value="original">Original</option>
                  </select>
                  <span className="docs-small">{changes ? `${changes} change${changes === 1 ? "" : "s"}` : "No changes"}</span>
                </RibbonStack>
              </RibbonGroup>
              <RibbonGroup label="Changes">
                <RibbonButton large split label="Accept" icon="check" disabled={!changes} onClick={() => { runUntracked((st) => { let t: import("prosemirror-state").Transaction | null = null; acceptHere(st, (x) => (t = x)); return t; }); run(nextChange(1)); }} menu={[
                  { label: "Accept and Move to Next", onClick: () => { runUntracked((st) => { let t: import("prosemirror-state").Transaction | null = null; acceptHere(st, (x) => (t = x)); return t; }); run(nextChange(1)); } },
                  { label: "Accept This Change", onClick: () => run(acceptHere) },
                  { label: "Accept All Changes", onClick: () => run(acceptAll) },
                  { label: "Accept All Changes and Stop Tracking", onClick: () => { run(acceptAll); if (tracking) toggleTracking(); } },
                ]} />
                <RibbonButton large split label="Reject" icon="windowClose" disabled={!changes} onClick={() => { run(rejectHere); run(nextChange(1)); }} menu={[
                  { label: "Reject and Move to Next", onClick: () => { run(rejectHere); run(nextChange(1)); } },
                  { label: "Reject Change", onClick: () => run(rejectHere) },
                  { label: "Reject All Changes", onClick: () => run(rejectAll) },
                  { label: "Reject All Changes and Stop Tracking", onClick: () => { run(rejectAll); if (tracking) toggleTracking(); } },
                ]} />
                <RibbonStack rows={2}>
                  <RibbonButton label="Previous" icon="chevronUp" disabled={!changes} onClick={() => run(nextChange(-1))} />
                  <RibbonButton label="Next" icon="chevronDown" disabled={!changes} onClick={() => run(nextChange(1))} />
                </RibbonStack>
              </RibbonGroup>
            </>
          ),
        },
        {
          id: "view",
          label: "View",
          content: (
            <>
              <RibbonGroup label="Views">
                {rb(K.read, { large: true })}
                <RibbonButton large label="Print Layout" icon="edit" pressed={!readMode} onClick={() => setReadMode(false)} />
                {rb(K.pages, { large: true })}
              </RibbonGroup>
              <RibbonGroup label="Immersive">
                <RibbonButton large label="Focus" icon="fit" pressed={focusMode} title="Focus: hide everything but the document (Esc to leave)" onClick={() => setFocusMode(true)} />
              </RibbonGroup>
              <RibbonGroup label="Show">
                <RibbonStack rows={3}>
                  <label className="docs-check"><input type="checkbox" checked={gridlines} onChange={(e) => setGridlines(e.target.checked)} /> Gridlines</label>
                  <label className="docs-check"><input type="checkbox" checked={showMarks} onChange={(e) => setShowMarks(e.target.checked)} /> Formatting marks</label>
                  <label className="docs-check"><input type="checkbox" checked={navPane} onChange={(e) => setNavPane(e.target.checked)} /> Navigation Pane</label>
                  <label className="docs-check"><input type="checkbox" checked={dark} onChange={(e) => { setDark(e.target.checked); localStorage.setItem("docs.dark", e.target.checked ? "1" : "0"); }} /> Dark Mode</label>
                </RibbonStack>
              </RibbonGroup>
              <RibbonGroup label="Zoom">
                <RibbonButton large label="Zoom" icon="zoom" menu={[50, 75, 100, 125, 150, 200].map((z) => ({ label: `${z}%`, checked: Math.round(zoom * 100) === z, onClick: () => setZoom(z / 100) }))} />
                {rb(K.zoom100, { large: true })}
                <RibbonButton large label="Page Width" icon="fit" onClick={fitWidth} />
              </RibbonGroup>
            </>
          ),
        },
        {
          id: "help",
          label: "Help",
          content: (
            <RibbonGroup label="Help">
              <RibbonButton large label="Keyboard Shortcuts" icon="keyboard" onClick={() => setHelpOpen(true)} />
              <RibbonButton large label="Feature Plan" icon="info" onClick={() => setInfo("Docs is adding Word's desktop features in stages: v4 has the Home, Insert, Design, Layout and View tabs shown here; v5 adds References, comments, track changes, headers and footers, and PDF export.")} />
            </RibbonGroup>
          ),
        },
      ]}
    />
  );
  const statusBar = (
    <>
      <span>Page {pageInfo.page} of {pageInfo.pages}</span>
      <span>{state ? `${countWords(state).toLocaleString()} words` : ""}</span>
      {tracking && <span className="docs-tracking-on" onClick={toggleTracking} title="Click to stop tracking">Track Changes: On</span>}
      {painter && <span>Format Painter: select text to apply (Esc to stop)</span>}
      {current.docx.hasMacros && <span title="Macros are kept when you save">Contains macros (kept, not run)</span>}
    </>
  );
  const statusRight = (
    <>
      <button className={"os-statusbtn" + (focusMode ? " on" : "")} title="Focus" aria-label="Focus" onClick={() => setFocusMode(true)}><UiIcon name="fit" size={14} /> Focus</button>
      <button className={"os-statusbtn" + (readMode ? " on" : "")} title="Read Mode" aria-label="Read mode" onClick={() => setReadMode((r) => !r)}><UiIcon name="readingView" size={14} /></button>
      <button className={"os-statusbtn" + (readMode ? "" : " on")} title="Print Layout (editing)" aria-label="Editing view" onClick={() => setReadMode(false)}><UiIcon name="edit" size={14} /></button>
      <button className="os-statusbtn" title="Page view" aria-label="Page view" onClick={showPages}><UiIcon name="pageView" size={14} /></button>
    </>
  );
  const commands: CommandDef[] = [
    ...Object.values(K).map((k) => ({ label: k.label, icon: typeof k.icon === "string" ? k.icon : undefined, run: k.run, shortcut: k.title?.match(/\(([^)]+)\)$/)?.[1] })),
    { label: "New Comment", icon: "comment", shortcut: "Ctrl+Alt+M", run: () => actionsRef.current.newComment?.() },
    { label: "Track Changes", icon: "edit", shortcut: "Ctrl+Shift+E", keywords: "revisions review", run: () => actionsRef.current.toggleTracking?.() },
    { label: "Accept All Changes", icon: "check", keywords: "track revisions", run: () => run(acceptAll) },
    { label: "Reject All Changes", icon: "windowClose", keywords: "track revisions", run: () => run(rejectAll) },
    { label: "Keyboard Shortcuts", icon: "keyboard", shortcut: "F1", keywords: "help keys", run: () => setHelpOpen(true) },
    { label: "Format Painter", icon: "formatPainter", run: () => { const st = view.current?.state; if (st) setPainter({ marks: formatMarks(st), sticky: false }); } },
    { label: "Focus", icon: "fit", keywords: "distraction full screen", run: () => setFocusMode(true) },
    { label: "Insert Footnote", icon: "superscript", shortcut: "Ctrl+Alt+F", keywords: "reference note", run: () => actionsRef.current.insertFootnote?.() },
    { label: "Insert Endnote", icon: "superscript", shortcut: "Ctrl+Alt+D", keywords: "reference note", run: () => actionsRef.current.insertEndnote?.() },
    { label: "Table of Contents", icon: "numbering", keywords: "toc contents references", run: () => { const st = view.current?.state; if (st) run(insertToc(tocNodes(st.doc, current.docx.styles, (p) => blockPages.current[st.doc.resolve(p).index(0)] ?? 1))); } },
    { label: "Navigation Pane", icon: "menu", keywords: "headings outline", run: () => setNavPane((v) => !v) },
    { label: "Dark Mode", icon: "settings", keywords: "theme night", run: () => setDark((v) => !v) },
    { label: "Edit Header", icon: "headerFooter", run: () => setHfActive("header") },
    { label: "Edit Footer", icon: "headerFooter", run: () => setHfActive("footer") },
    { label: "Print", icon: "print", shortcut: "Ctrl+P", run: () => window.print() },
    { label: "Export as PDF", icon: "pdf", keywords: "save pdf", run: () => actionsRef.current.exportPdf?.() },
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
            <PhoneIconRow>
              <PhoneIconBtn icon="grow" label="Grow Font" onClick={() => run(growFont(1, defaultHp))} />
              <PhoneIconBtn icon="shrink" label="Shrink Font" onClick={() => run(growFont(-1, defaultHp))} />
              <PhoneIconBtn icon="formatPainter" label="Format Painter" active={!!painter} onClick={() => { const st = view.current?.state; if (painter) setPainter(null); else if (st) setPainter({ marks: formatMarks(st), sticky: false }); }} />
            </PhoneIconRow>
            {pc(K.clear)}
            {CASES.map((c) => <PhoneCmd key={c.mode} icon="changeCase" label={c.label} onClick={() => run(changeCase(c.mode))} />)}
          </PhoneGroup>
          <PhoneGroup title="Paragraph">
            <PhoneIconRow>
              {[K.bullets, K.numbering].map(pi)}
              <PhoneIconBtn icon="outdent" label="Decrease Indent" onClick={() => run(indentAny(-1))} />
              <PhoneIconBtn icon="indent" label="Increase Indent" onClick={() => run(indentAny(1))} />
              <PhoneIconBtn icon={<span className="docs-pilcrow">¶</span>} label="Show/Hide ¶" active={showMarks} onClick={() => setShowMarks((v) => !v)} />
            </PhoneIconRow>
            <PhoneIconRow>{[K.left, K.center, K.right, K.justify].map(pi)}</PhoneIconRow>
            <PhoneGroup title="Line spacing">
              <PhoneIconRow>
                {LINE_SPACINGS.map((l) => (
                  <PhoneIconBtn key={l} icon={<span className="docs-ls">{l}</span>} label={`Line spacing ${l}`} active={spacing.line !== null && Math.abs(spacing.line - l) < 0.01} onClick={() => run(setLineSpacing(l))} />
                ))}
              </PhoneIconRow>
            </PhoneGroup>
            <PhoneCmd icon="borders" label="Bottom border" onClick={() => run(setBorders("bottom"))} />
            <PhoneCmd icon="borders" label="Outside borders" onClick={() => run(setBorders("outside"))} />
            <PhoneCmd icon="borders" label="No border" onClick={() => run(setBorders("none"))} />
            <PhoneCmd icon="sort" label="Sort A to Z" onClick={() => run(sortParagraphs(false))} />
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
          <PhoneGroup title="Symbols">
            <div className="docs-symbol-grid">
              {[...SYMBOLS.slice(0, 16), ...EMOJI.slice(0, 8)].map((c) => (
                <button key={c} onPointerDown={(e) => e.preventDefault()} onClick={() => run(insertText(c))}>{c}</button>
              ))}
            </div>
            <PhoneCmd icon="calendar" label="Date" detail={dateFormats()[0]} onClick={() => run(insertText(dateFormats()[0]))} />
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
      id: "design",
      label: "Design",
      content: (
        <PhoneGroup title="Page Color">
          <ColorGrid noneLabel="No Color" onPick={(hex) => setPageColor(hex)} />
        </PhoneGroup>
      ),
    },
    {
      id: "layout",
      label: "Layout",
      content: (
        <>
          <PhoneGroup title="Margins">
            {MARGINS.map((mp) => (
              <PhoneCmd key={mp.name} icon="margins" label={mp.name} active={pg.marginTw.left === mp.left && pg.marginTw.top === mp.top} detail={pg.marginTw.left === mp.left && pg.marginTw.top === mp.top ? "✓" : undefined} onClick={() => updateSection((sp) => setMargins(sp, mp))} />
            ))}
          </PhoneGroup>
          <PhoneGroup title="Orientation">
            <PhoneCmd icon="orientation" label="Portrait" detail={!landscape ? "✓" : undefined} onClick={() => updateSection((sp) => setOrientation(sp, false))} />
            <PhoneCmd icon="orientation" label="Landscape" detail={landscape ? "✓" : undefined} onClick={() => updateSection((sp) => setOrientation(sp, true))} />
          </PhoneGroup>
          <PhoneGroup title="Size">
            {PAPER_SIZES.map((ps) => (
              <PhoneCmd key={ps.name} icon="pageSize" label={ps.name} detail={Math.min(pg.widthTw, pg.heightTw) === ps.w && Math.max(pg.widthTw, pg.heightTw) === ps.h ? "✓" : ps.detail} onClick={() => updateSection((sp) => setPageSize(sp, ps.w, ps.h))} />
            ))}
          </PhoneGroup>
          <PhoneGroup title="Columns">
            <PhoneIconRow>
              {([["one", "1"], ["two", "2"], ["three", "3"]] as [ColumnPreset, string][]).map(([k, l]) => (
                <PhoneIconBtn key={k} icon={<span className="docs-ls">{l}</span>} label={`${l} column${l === "1" ? "" : "s"}`} active={cols.preset === k} onClick={() => updateSection((sp) => setColumns(sp, k, textWidthTw))} />
              ))}
            </PhoneIconRow>
          </PhoneGroup>
          <PhoneGroup title="Breaks">
            {pc(K.pageBreak)}
            <PhoneCmd icon="pageBreak" label="Column break" onClick={() => run(insertColumnBreak)} />
            <PhoneCmd icon="pageBreak" label="Section break (next page)" onClick={() => run(insertSectionBreak("nextPage", () => current.docx.sectPr))} />
            <PhoneCmd icon="pageBreak" label="Section break (continuous)" onClick={() => run(insertSectionBreak("continuous", () => current.docx.sectPr))} />
          </PhoneGroup>
        </>
      ),
    },
    {
      id: "review",
      label: "Review",
      content: (
        <>
          <PhoneGroup>
            {pc(K.spell, spell ? "On" : "Off")}
            {pc(K.wordCount, state ? countWords(state).toLocaleString() : "")}
          </PhoneGroup>
          <PhoneGroup title="Comments">
            <PhoneCmd icon="comment" label="New comment" onClick={newComment} />
            <PhoneCmd icon="comment" label="Show comments" detail={store.list.length ? String(store.list.length) : undefined} onClick={() => setShowComments(true)} />
          </PhoneGroup>
          <PhoneGroup title="Tracking">
            <PhoneCmd icon="edit" label="Track changes" active={tracking} detail={tracking ? "On" : "Off"} onClick={toggleTracking} />
            <PhoneCmd icon="check" label="Accept all changes" detail={changes ? String(changes) : undefined} disabled={!changes} onClick={() => run(acceptAll)} />
            <PhoneCmd icon="windowClose" label="Reject all changes" disabled={!changes} onClick={() => run(rejectAll)} />
            <PhoneCmd icon="chevronDown" label="Next change" disabled={!changes} onClick={() => run(nextChange(1))} />
          </PhoneGroup>
        </>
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
      <div className="docs-workspace">
      {navPane && (
        <nav className="docs-nav" aria-label="Navigation">
          <header>
            <strong>Navigation</strong>
            <button className="docs-x" aria-label="Close navigation" onClick={() => setNavPane(false)}>×</button>
          </header>
          {navHeadings.length === 0 && <p className="docs-empty">Use heading styles to list them here.</p>}
          {navHeadings.map((h) => (
            <button key={h.pos} className={`docs-nav-item l${Math.min(h.level, 4)}`} onClick={() => { const v = view.current; if (!v) return; v.dispatch(v.state.tr.setSelection(TextSelection.create(v.state.doc, h.pos + 1)).scrollIntoView()); v.focus(); }}>
              {h.text}
            </button>
          ))}
        </nav>
      )}
      <main className="canvas" onTouchStart={onTouchStart} onTouchMove={onTouchMove} onTouchEnd={onTouchEnd}>
        <div
          className={`page markup-${markup}${showMarks ? " show-marks" : ""}${gridlines ? " gridlines" : ""}`}
          style={{ ...pageStyle, zoom, background: pageColor ? `#${pageColor}` : undefined, ...(cols.num > 1 ? ({ "--cols": cols.num } as React.CSSProperties) : {}) }}
          data-cols={cols.num > 1 ? cols.num : undefined}
        >
          {!phone && <HeaderFooterEditor part={current.docx.header} version={hfVersion} active={hfActive === "header"} onFocus={() => setHfActive("header")} onChange={hfChanged} />}
          <div ref={mount} onFocus={() => setHfActive(null)} />
          {(["footnote", "endnote"] as const).map((kind) => {
            const list = footList(kind);
            if (!list.length) return null;
            return (
              <div key={kind} className={`docs-notes docs-${kind}s`}>
                {list.map(({ n, note }) => (
                  <div key={note!.id} className="docs-note" onClick={() => setNoteDialog({ kind, id: note!.id, text: note!.text })} title="Click to edit">
                    <sup>{kind === "endnote" ? toRoman(n) : n}</sup> {note!.text}
                  </div>
                ))}
              </div>
            );
          })}
          {!phone && <HeaderFooterEditor part={current.docx.footer} version={hfVersion} active={hfActive === "footer"} onFocus={() => setHfActive("footer")} onChange={hfChanged} />}
        </div>
      </main>
      {commentsPane}
      </div>
      {!phone && bars}
    </div>
  );

  return (
    <div className={`app docs-app ${phone ? "phone" : ""} ${focusMode ? "docs-focus" : ""} ${dark ? "docs-dark" : ""}`} style={{ "--accent": ACCENT } as React.CSSProperties}>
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
            {
              icon: (
                <span className={"docs-autosave" + (autoSave ? " on" : "")}>
                  AutoSave <span className="docs-switch"><span /></span> {autoSave ? "On" : "Off"}
                </span>
              ),
              label: autoSave ? "AutoSave is on: changes are saved to this device as you type" : "AutoSave is off",
              onClick: toggleAutoSave,
            },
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
      {focusMode && (
        <button className="docs-focus-exit" onClick={() => setFocusMode(false)}>
          Exit Focus (Esc)
        </button>
      )}
      {helpOpen && (
        <ShortcutsDialog
          app="Docs"
          sections={WORD_SHORTCUTS.map((g) => ({ title: g.group, items: g.rows.map((r) => [r.keys.replace(/ \/ /g, " or "), r.what] as [string, string]) }))}
          onClose={() => setHelpOpen(false)}
        />
      )}
      {noteDialog && (
        <Dialog
          title={`${noteDialog.id ? "Edit" : "Insert"} ${noteDialog.kind === "footnote" ? "Footnote" : "Endnote"}`}
          onClose={() => setNoteDialog(null)}
          actions={[
            { label: "Cancel", onClick: () => setNoteDialog(null) },
            { label: noteDialog.id ? "Save" : "Insert", primary: true, onClick: saveNote },
          ]}
        >
          <textarea className="docs-note-input" autoFocus value={noteDialog.text} placeholder="Note text" onChange={(e) => setNoteDialog({ ...noteDialog, text: e.target.value })} />
        </Dialog>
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
          extra={phone ? [] : [
            { label: "Print", icon: <UiIcon name="print" size={20} />, onClick: () => setTimeout(() => window.print(), 50) },
            { label: "Export as PDF", icon: <UiIcon name="pdf" size={20} />, onClick: exportPdf },
          ]}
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

/** Insert > Table: hover a grid to pick the size, like Word. */
function TablePicker({ onPick }: { onPick: (rows: number, cols: number) => void }) {
  const [hover, setHover] = useState({ r: 0, c: 0 });
  return (
    <div className="docs-table-picker">
      <div className="os-menu-heading">{hover.r ? `${hover.c}x${hover.r} Table` : "Insert Table"}</div>
      <div className="docs-table-grid" onMouseLeave={() => setHover({ r: 0, c: 0 })}>
        {Array.from({ length: 8 }, (_, r) =>
          Array.from({ length: 10 }, (_, c) => (
            <button
              key={`${r}-${c}`}
              aria-label={`${c + 1} by ${r + 1} table`}
              className={r < hover.r && c < hover.c ? "on" : ""}
              onMouseEnter={() => setHover({ r: r + 1, c: c + 1 })}
              onFocus={() => setHover({ r: r + 1, c: c + 1 })}
              onClick={() => onPick(r + 1, c + 1)}
            />
          )),
        )}
      </div>
    </div>
  );
}

function toRoman(n: number): string {
  const r: [number, string][] = [[10, "x"], [9, "ix"], [5, "v"], [4, "iv"], [1, "i"]];
  let out = "";
  for (const [v, s] of r) while (n >= v) {
    out += s;
    n -= v;
  }
  return out;
}
