import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { AppShell, Ribbon, RibbonGroup, RibbonButton, Dialog, openFile, saveFile, readPath, isTauri, baseName, useIsPhone, PhoneShell, PhoneButton, PhoneCmd, PhoneGroup, PhoneIconRow, PhoneIconBtn, PhoneGrid } from "@office/ui";
import { PptxDocument, relsOf } from "./model/presentation";
import { buildScene, type Scene } from "./model/scene";
import * as edit from "./model/edit";
import { blankPresentation } from "./model/template";
import { History } from "./editor/history";
import { Canvas } from "./editor/Canvas";
import { TextEditor, applySizeToSelection, type TextEditorHandle } from "./editor/TextEditor";
import { Slideshow } from "./present/Slideshow";
import { SlideView } from "./render/SlideView";
import { ImageStore } from "./render/images";
import { attr } from "./model/xml";

const PPTX_FILTERS = [{ name: "PowerPoint Presentation", extensions: ["pptx", "pptm"] }];
const IMAGE_FILTERS = [{ name: "Pictures", extensions: ["png", "jpg", "jpeg", "gif", "bmp", "svg", "webp"] }];
const FONT_SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 66, 72, 80, 88, 96];
const FONTS = ["Aptos", "Arial", "Arial Black", "Calibri", "Calibri Light", "Cambria", "Candara", "Century Gothic", "Consolas", "Constantia", "Corbel", "Courier New", "Franklin Gothic Medium", "Garamond", "Georgia", "Impact", "Lucida Console", "Palatino Linotype", "Segoe UI", "Segoe UI Semibold", "Tahoma", "Times New Roman", "Trebuchet MS", "Verdana"];
const SHAPES: [string, string, string][] = [
  ["rect", "Rectangle", "▭"], ["roundRect", "Rounded rectangle", "▢"], ["ellipse", "Oval", "◯"], ["triangle", "Triangle", "△"],
  ["rightArrow", "Arrow", "➔"], ["diamond", "Diamond", "◇"], ["star5", "Star", "☆"], ["line", "Line", "╲"],
];
const EMU_IN = 914400;

interface FileState {
  path?: string;
  name: string;
}

type Menu =
  | { kind: "file" }
  | { kind: "layout"; x: number; y: number }
  | { kind: "thumb"; x: number; y: number; index: number }
  | { kind: "shapes"; x: number; y: number }
  | { kind: "palette"; x: number; y: number; target: "font" | "fill" | "outline" };

const PALETTE = ["#000000", "#FFFFFF", "#7F7F7F", "#C00000", "#FF0000", "#FFC000", "#FFFF00", "#92D050", "#00B050", "#00B0F0", "#0070C0", "#002060", "#7030A0", "#B7472A"];

export function App() {
  const [doc, setDoc] = useState<PptxDocument | null>(null);
  const [file, setFile] = useState<FileState>({ name: "" });
  const [rev, setRev] = useState(0);
  const [current, setCurrent] = useState(0);
  const [selected, setSelected] = useState<string | null>(null);
  const [editingKey, setEditingKey] = useState<string | null>(null);
  const [dirty, setDirty] = useState(false);
  const [showFrom, setShowFrom] = useState<number | null>(null);
  const [menu, setMenu] = useState<Menu | null>(null);
  const [confirm, setConfirm] = useState<{ then: () => void } | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [zoom, setZoom] = useState<number | "fit">("fit");
  const [, setTick] = useState(0);
  const images = useRef(new ImageStore());
  const history = useRef<History | null>(null);
  const editorHandle = useRef<TextEditorHandle | null>(null);
  const clipboard = useRef<edit.ShapeClip | null>(null);
  const sceneCache = useRef(new Map<string, Scene>());
  const editScale = useRef(1);
  const bump = useCallback(() => setRev((r) => r + 1), []);
  const isPhone = useIsPhone();

  // ---- loading / saving ---------------------------------------------------

  const loadBytes = useCallback(async (data: Uint8Array, f: FileState) => {
    try {
      const d = await PptxDocument.load(data);
      images.current.dispose();
      images.current = new ImageStore();
      await images.current.loadAll(d);
      history.current = new History(d);
      sceneCache.current.clear();
      setDoc(d);
      setFile(f);
      setCurrent(0);
      setSelected(null);
      setEditingKey(null);
      setDirty(false);
      setError(null);
      bump();
    } catch (e) {
      setError(`Couldn't open ${f.name}: ${(e as Error).message}`);
    }
  }, [bump]);

  const guardUnsaved = (then: () => void) => (dirty ? setConfirm({ then }) : then());

  const newPresentation = () => guardUnsaved(() => void loadBytes(blankPresentation(), { name: "Presentation1.pptx" }));

  const open = () =>
    guardUnsaved(async () => {
      const f = await openFile(PPTX_FILTERS);
      if (f) await loadBytes(f.data, { path: isTauri() ? f.path : undefined, name: f.name });
    });

  const commitEditing = useRef<() => void>(() => {});

  const save = async (as = false) => {
    if (!doc) return;
    commitEditing.current();
    try {
      const ext = doc.isMacroEnabled ? "pptm" : "pptx";
      const data = await doc.pkg.save();
      const written = await saveFile(data, {
        path: as ? undefined : file.path,
        defaultName: file.name || `Presentation.${ext}`,
        filters: doc.isMacroEnabled ? [{ name: "PowerPoint Macro-Enabled Presentation", extensions: ["pptm"] }] : [{ name: "PowerPoint Presentation", extensions: ["pptx"] }],
      });
      if (written) {
        setFile({ path: isTauri() ? written : undefined, name: baseName(written) });
        setDirty(false);
      }
    } catch (e) {
      setError(`Couldn't save: ${(e as Error).message}`);
    }
  };

  // Open a file passed on the command line (double-click in Explorer).
  useEffect(() => {
    if (!isTauri()) return;
    void (async () => {
      const { invoke } = await import("@tauri-apps/api/core");
      const path = await invoke<string | null>("initial_file");
      if (path) {
        const f = await readPath(path);
        await loadBytes(f.data, { path: f.path, name: f.name });
      }
    })();
  }, [loadBytes]);

  // Development helper: ?open=/test/fixtures/sample.pptx&slide=3
  useEffect(() => {
    if (!import.meta.env.DEV) return;
    const q = new URLSearchParams(location.search);
    const url = q.get("open");
    if (!url) return;
    void fetch(url).then(async (r) => {
      await loadBytes(new Uint8Array(await r.arrayBuffer()), { name: url.split("/").pop()! });
      if (q.get("slide")) setCurrent(Number(q.get("slide")) - 1);
      if (q.get("sel")) setSelected(q.get("sel"));
      if (q.get("show")) setShowFrom(Number(q.get("show")) - 1);
    });
  }, [loadBytes]);

  if (import.meta.env.DEV) (window as any).__slidesDoc = doc;

  // Warn before closing with unsaved changes.
  const dirtyRef = useRef(dirty);
  dirtyRef.current = dirty;
  useEffect(() => {
    const onBefore = (e: BeforeUnloadEvent) => {
      if (dirtyRef.current) e.preventDefault();
    };
    window.addEventListener("beforeunload", onBefore);
    let unlisten: (() => void) | undefined;
    if (isTauri()) {
      void (async () => {
        const { getCurrentWindow } = await import("@tauri-apps/api/window");
        const { ask } = await import("@tauri-apps/plugin-dialog");
        unlisten = await getCurrentWindow().onCloseRequested(async (ev) => {
          if (!dirtyRef.current) return;
          const ok = await ask("You have unsaved changes. Close without saving?", { title: "Slides", kind: "warning" });
          if (!ok) ev.preventDefault();
        });
      })();
    }
    return () => {
      window.removeEventListener("beforeunload", onBefore);
      unlisten?.();
    };
  }, []);

  // ---- scenes -------------------------------------------------------------

  const slides = useMemo(() => (doc ? doc.slides : []), [doc, rev]);
  const sceneFor = useCallback(
    (part: string, prompts = false) => {
      const key = part + (prompts ? "#p" : "");
      let s = sceneCache.current.get(key);
      if (!s && doc) {
        s = buildScene(doc, part, { showPrompts: prompts });
        sceneCache.current.set(key, s);
      }
      return s!;
    },
    [doc],
  );
  const curIndex = Math.min(current, Math.max(0, slides.length - 1));
  const curPart = slides[curIndex]?.part;
  const scene = useMemo(() => (curPart ? sceneFor(curPart, true) : null), [curPart, sceneFor, rev]);
  const shapeByKey = (k: string | null) => (k && scene ? scene.shapes.find((s) => s.key === k && s.owner === "slide") : undefined);
  const sel = shapeByKey(selected);

  // ---- mutations ----------------------------------------------------------

  const invalidate = (parts: string[] | "all") => {
    if (parts === "all") sceneCache.current.clear();
    else for (const p of parts) {
      sceneCache.current.delete(p);
      sceneCache.current.delete(p + "#p");
    }
  };

  const mutate = <T,>(label: string, parts: string[], fn: () => T, opts: { structural?: boolean } = {}): T | undefined => {
    if (!doc || !history.current) return;
    try {
      const r = history.current.run(label, opts.structural ? [...doc.structuralParts(), ...parts] : parts, curIndex, fn);
      invalidate(opts.structural ? "all" : parts);
      setDirty(true);
      bump();
      return r;
    } catch (e) {
      setError(`${label} failed: ${(e as Error).message}`);
    }
  };

  const slideParts = (part = curPart!) => [part, relsOf(part)];

  commitEditing.current = () => {
    if (!editingKey || !doc) return;
    const shape = shapeByKey(editingKey);
    const handle = editorHandle.current;
    setEditingKey(null);
    if (!shape || !handle) return;
    const edits = handle.read();
    const before = shape.text?.paragraphs.map((p) => p.runs.map((r) => r.text).join("")).join("\n") ?? "";
    const after = edits.map((p) => p.runs.map((r) => r.text).join("")).join("\n");
    const formatted = edits.some((p) => p.runs.some((r) => r.format));
    if (before === after && !formatted && edits.length === (shape.text?.paragraphs.length ?? 0)) return;
    mutate("Typing", slideParts(shape.part), () => {
      const tx = edit.ensureTxBody(shape.el);
      edit.setParagraphs(doc, tx, edits);
    });
  };

  const stopEditing = () => commitEditing.current();

  const startEditing = (key: string) => {
    setSelected(key);
    setEditingKey(key);
  };

  const undo = () => {
    commitEditing.current();
    const s = history.current?.undo();
    if (s == null) return;
    invalidate("all");
    setSelected(null);
    setCurrent(s);
    setDirty(true);
    bump();
  };
  const redo = () => {
    const s = history.current?.redo();
    if (s == null) return;
    invalidate("all");
    setSelected(null);
    setCurrent(s);
    setDirty(true);
    bump();
  };

  const goto = (i: number) => {
    commitEditing.current();
    setSelected(null);
    setCurrent(Math.max(0, Math.min(slides.length - 1, i)));
  };

  // Slides
  const newSlide = (layoutPart?: string) => {
    if (!doc) return;
    commitEditing.current();
    const cur = curPart ? doc.layoutOf(curPart) : null;
    const master = doc.masters()[0];
    const layouts = master ? doc.layoutsOfMaster(master) : [];
    // Default like PowerPoint: after a title slide use "Title and Content", else reuse the current layout.
    const layout = layoutPart ?? (cur && attr(doc.slideXml(cur), "type") === "title" ? layouts.find((l) => attr(doc.slideXml(l), "type") === "obj") ?? cur : cur ?? layouts[0]);
    if (!layout) return;
    const planned = edit.plannedSlidePart(doc);
    mutate("New Slide", [planned, relsOf(planned)], () => edit.addSlide(doc, layout, curIndex), { structural: true });
    setCurrent(curIndex + 1);
    setSelected(null);
  };
  const duplicateSlide = (i = curIndex) => {
    if (!doc) return;
    const planned = edit.plannedSlidePart(doc);
    mutate("Duplicate Slide", [planned, relsOf(planned)], () => edit.duplicateSlide(doc, i), { structural: true });
    setCurrent(i + 1);
  };
  const deleteSlide = (i = curIndex) => {
    if (!doc || slides.length <= 1) return;
    mutate("Delete Slide", edit.slideParts(doc, i), () => edit.deleteSlide(doc, i), { structural: true });
    setCurrent(Math.min(i, slides.length - 2));
    setSelected(null);
  };
  const moveSlide = (from: number, to: number) => {
    if (!doc || from === to) return;
    mutate("Move Slide", [], () => edit.moveSlide(doc, from, to), { structural: true });
    setCurrent(to);
  };
  const toggleHidden = (i: number) => {
    if (!doc) return;
    const part = slides[i].part;
    const hidden = attr(doc.slideXml(part), "show") === "0";
    mutate(hidden ? "Unhide Slide" : "Hide Slide", [part], () => edit.setSlideHidden(doc, part, !hidden));
  };

  // Shapes
  const centerBox = (w: number, h: number) => ({ x: ((scene?.width ?? 0) - w) / 2, y: ((scene?.height ?? 0) - h) / 2, w, h });
  const selectNewest = () => setSelected(`slide:${(scene?.shapes.filter((s) => s.owner === "slide").length ?? 0)}`);

  const insertTextBox = () => {
    if (!doc || !curPart) return;
    commitEditing.current();
    mutate("Insert Text Box", slideParts(), () => edit.insertTextBox(doc, curPart, centerBox(4 * EMU_IN, 0.6 * EMU_IN)));
    const key = `slide:${(scene?.shapes.filter((s) => s.owner === "slide").length ?? 0)}`;
    setSelected(key);
    setEditingKey(key);
  };
  const insertShape = (prst: string) => {
    if (!doc || !curPart) return;
    commitEditing.current();
    setMenu(null);
    const box = prst === "line" ? centerBox(3 * EMU_IN, 0) : ["ellipse", "star5", "diamond"].includes(prst) ? centerBox(2 * EMU_IN, 2 * EMU_IN) : centerBox(3 * EMU_IN, 1.75 * EMU_IN);
    mutate("Insert Shape", slideParts(), () => edit.insertShape(doc, curPart, prst, box));
    selectNewest();
  };
  const insertPicture = async () => {
    if (!doc || !curPart) return;
    commitEditing.current();
    const f = await openFile(IMAGE_FILTERS);
    if (!f) return;
    const ext = f.name.split(".").pop() ?? "png";
    const { w, h } = await imageSize(f.data, ext);
    const maxW = (scene?.width ?? 0) * 0.6, maxH = (scene?.height ?? 0) * 0.6;
    const k = Math.min(1, maxW / (w * 9525), maxH / (h * 9525));
    const box = centerBox(w * 9525 * k, h * 9525 * k);
    const el = mutate("Insert Picture", [...slideParts(), "/[Content_Types].xml"], () => edit.insertPicture(doc, curPart, f.data, ext, box, f.name.replace(/\.[^.]+$/, "")));
    if (el) {
      const rel = doc.pkg.rels(curPart);
      await images.current.add(doc, rel[rel.length - 1].target);
      invalidate([curPart]);
      bump();
      selectNewest();
    }
  };
  const deleteSelected = () => {
    if (!doc || !sel) return;
    mutate("Delete", slideParts(sel.part), () => edit.deleteShape(doc, sel));
    setSelected(null);
  };
  const copySelected = () => {
    if (sel) clipboard.current = edit.copyShape(sel);
  };
  const paste = () => {
    if (!doc || !curPart || !clipboard.current) return;
    const clip = clipboard.current;
    mutate("Paste", [...slideParts(), ...slideParts(clip.part)], () => edit.pasteShape(doc, curPart, clip, clip.part === curPart ? 0.2 * EMU_IN : 0));
    selectNewest();
  };
  const arrange = (where: "front" | "back" | "forward" | "backward") => {
    if (!doc || !sel) return;
    mutate("Arrange", slideParts(sel.part), () => edit.reorderShape(doc, sel, where));
    setSelected(null);
  };

  // Text formatting: selection-level while editing, whole shape otherwise.
  const firstRun = sel?.text?.paragraphs.flatMap((p) => p.runs).find((r) => r.kind !== "br");
  const fmtState = {
    bold: editingKey ? document.queryCommandState("bold") : !!firstRun?.bold,
    italic: editingKey ? document.queryCommandState("italic") : !!firstRun?.italic,
    underline: editingKey ? document.queryCommandState("underline") : !!firstRun?.underline,
    size: firstRun ? +(firstRun.size / (sel?.text?.fontScale || 1)).toFixed(1) : sel?.text?.paragraphs[0]?.endSize,
    font: firstRun?.font ?? sel?.text?.paragraphs[0]?.endFont ?? "",
  };
  useEffect(() => {
    const onSel = () => setTick((t) => t + 1);
    document.addEventListener("selectionchange", onSel);
    return () => document.removeEventListener("selectionchange", onSel);
  }, []);

  const formatText = (f: edit.RunFormat, cmd?: () => void) => {
    if (!doc || !sel) return;
    if (editingKey && cmd) return cmd();
    const tx = sel.text ? sel.text.el : null;
    mutate("Format Text", slideParts(sel.part), () => edit.formatAllRuns(doc, tx ?? edit.ensureTxBody(sel.el), f));
  };
  const editorRoot = () => document.querySelector(".sl-canvas [contenteditable=true]") as HTMLElement | null;
  const toggle = (k: "bold" | "italic" | "underline") => formatText({ [k]: !fmtState[k] }, () => document.execCommand(k));
  const setSize = (pt: number) => formatText({ size: pt }, () => editorRoot() && applySizeToSelection(editorRoot()!, pt, editScale.current));
  const setFont = (font: string) => formatText({ font }, () => document.execCommand("fontName", false, font));
  const setColor = (hex: string) => formatText({ color: hex.replace("#", "") }, () => {
    document.execCommand("styleWithCSS", false, "true");
    document.execCommand("foreColor", false, hex);
  });
  const grow = (dir: 1 | -1) => {
    const cur = fmtState.size ?? 18;
    const next = dir > 0 ? FONT_SIZES.find((s) => s > cur) ?? cur + 8 : [...FONT_SIZES].reverse().find((s) => s < cur) ?? Math.max(1, cur - 1);
    setSize(next);
  };
  const paragraphCmd = (fn: (tx: ReturnType<typeof edit.ensureTxBody>) => void, label: string) => {
    if (!doc || !sel) return;
    commitEditing.current();
    mutate(label, slideParts(sel.part), () => fn(edit.ensureTxBody(sel.el)));
  };
  const align = (a: "l" | "ctr" | "r" | "just") => paragraphCmd((tx) => edit.setAlignment(doc!, tx, a), "Align");
  const bullets = (k: "none" | "bullet" | "number") => paragraphCmd((tx) => edit.setBullets(doc!, tx, k), "Bullets");
  const fill = (hex: string | null) => sel && doc && mutate("Shape Fill", slideParts(sel.part), () => edit.setShapeFill(doc, sel, hex));
  const outline = (hex: string | null) => sel && doc && mutate("Shape Outline", slideParts(sel.part), () => edit.setShapeLine(doc, sel, hex, hex ? 1 : undefined));

  // ---- keyboard -------------------------------------------------------------

  const keyRef = useRef<(e: KeyboardEvent) => void>(() => {});
  keyRef.current = (e: KeyboardEvent) => {
    if (showFrom != null || confirm) return;
    const ctrl = e.ctrlKey || e.metaKey;
    const k = e.key.toLowerCase();
    if (ctrl && k === "s") { e.preventDefault(); void save(e.shiftKey); return; }
    if (ctrl && k === "o") { e.preventDefault(); open(); return; }
    if (ctrl && k === "n") { e.preventDefault(); newPresentation(); return; }
    if (e.key === "F5") { e.preventDefault(); commitEditing.current(); setShowFrom(e.shiftKey ? curIndex : 0); return; }
    if (e.key === "F12") { e.preventDefault(); void save(true); return; }
    if (!doc || editingKey) return;
    if ((e.target as HTMLElement).closest?.("input, select, textarea")) return;
    if (ctrl && k === "z") { e.preventDefault(); undo(); return; }
    if (ctrl && k === "y") { e.preventDefault(); redo(); return; }
    if (ctrl && k === "m") { e.preventDefault(); newSlide(); return; }
    if (ctrl && k === "c") { copySelected(); return; }
    if (ctrl && k === "x") { copySelected(); deleteSelected(); return; }
    if (ctrl && k === "v") { e.preventDefault(); paste(); return; }
    if (ctrl && k === "d" && sel) { e.preventDefault(); copySelected(); paste(); return; }
    if (sel) {
      if (e.key === "Delete" || e.key === "Backspace") { e.preventDefault(); deleteSelected(); return; }
      if (e.key === "Escape") { setSelected(null); return; }
      if ((e.key === "Enter" || e.key === "F2") && sel.kind === "shape") { e.preventDefault(); startEditing(sel.key); return; }
      const step = e.ctrlKey ? 12700 : 76200;
      const d = { ArrowLeft: [-step, 0], ArrowRight: [step, 0], ArrowUp: [0, -step], ArrowDown: [0, step] }[e.key];
      if (d) {
        e.preventDefault();
        mutate("Nudge", slideParts(sel.part), () => edit.setBox(doc, sel, { x: sel.x + d[0], y: sel.y + d[1], w: sel.w, h: sel.h }));
        return;
      }
    } else {
      if (["ArrowDown", "ArrowRight", "PageDown"].includes(e.key)) { e.preventDefault(); goto(curIndex + 1); return; }
      if (["ArrowUp", "ArrowLeft", "PageUp"].includes(e.key)) { e.preventDefault(); goto(curIndex - 1); return; }
      if (e.key === "Delete") { deleteSlide(); return; }
    }
  };
  useEffect(() => {
    const h = (e: KeyboardEvent) => keyRef.current(e);
    window.addEventListener("keydown", h);
    return () => window.removeEventListener("keydown", h);
  }, []);

  // ---- UI -------------------------------------------------------------------

  const noSel = !sel;
  const textSel = !sel || sel.kind !== "shape";
  const layouts = doc ? doc.masters().flatMap((m) => doc.layoutsOfMaster(m)) : [];

  const ribbon = (
    <Ribbon
      onFile={() => setMenu({ kind: "file" })}
      tabs={[
        {
          id: "home",
          label: "Home",
          content: (
            <>
              <RibbonGroup label="Clipboard">
                <RibbonButton label="Paste" icon="📋" large disabled={!doc} onClick={paste} />
                <RibbonButton label="Cut" icon="✂" disabled={noSel} onClick={() => { copySelected(); deleteSelected(); }} />
                <RibbonButton label="Copy" icon="⧉" disabled={noSel} onClick={copySelected} />
              </RibbonGroup>
              <RibbonGroup label="Slides">
                <RibbonButton label="New Slide" icon="＋" large disabled={!doc} onClick={() => newSlide()} />
                <RibbonButton label="Layout ▾" disabled={!doc} onClick={(e) => setMenu({ kind: "layout", ...below(e) })} title="New slide with a chosen layout" />
                <RibbonButton label="Duplicate" icon="⧉" disabled={!doc} onClick={() => duplicateSlide()} />
                <RibbonButton label="Delete" icon="🗑" disabled={!doc || slides.length <= 1} onClick={() => deleteSlide()} />
              </RibbonGroup>
              <RibbonGroup label="Font">
                <select className="os-select" style={{ width: 140 }} disabled={textSel} value={fmtState.font} onMouseDown={(e) => editingKey && e.stopPropagation()} onChange={(e) => setFont(e.target.value)}>
                  {[...new Set([fmtState.font, ...FONTS].filter(Boolean))].map((f) => (
                    <option key={f} value={f}>{f}</option>
                  ))}
                </select>
                <select className="os-select" style={{ width: 56 }} disabled={textSel} value={fmtState.size ?? ""} onChange={(e) => setSize(Number(e.target.value))}>
                  {[...new Set([fmtState.size, ...FONT_SIZES].filter((x): x is number => x != null))].sort((a, b) => a - b).map((s) => (
                    <option key={s} value={s}>{s}</option>
                  ))}
                </select>
                <RibbonButton label="Grow" icon="A⁺" iconOnly disabled={textSel} onClick={() => grow(1)} title="Increase font size" />
                <RibbonButton label="Shrink" icon="A⁻" iconOnly disabled={textSel} onClick={() => grow(-1)} title="Decrease font size" />
                <div style={{ flexBasis: "100%", height: 0 }} />
                <RibbonButton label="Bold" icon={<b>B</b>} iconOnly pressed={fmtState.bold} disabled={textSel} onClick={() => toggle("bold")} title="Bold (Ctrl+B)" />
                <RibbonButton label="Italic" icon={<i>I</i>} iconOnly pressed={fmtState.italic} disabled={textSel} onClick={() => toggle("italic")} title="Italic (Ctrl+I)" />
                <RibbonButton label="Underline" icon={<u>U</u>} iconOnly pressed={fmtState.underline} disabled={textSel} onClick={() => toggle("underline")} title="Underline (Ctrl+U)" />
                <ColorButton label="Font Color" icon="A" disabled={textSel} onPick={setColor} />
              </RibbonGroup>
              <RibbonGroup label="Paragraph">
                <RibbonButton label="Bullets" icon="•≡" iconOnly disabled={textSel} onClick={() => bullets("bullet")} />
                <RibbonButton label="Numbering" icon="1≡" iconOnly disabled={textSel} onClick={() => bullets("number")} />
                <RibbonButton label="No bullets" icon="≡" iconOnly disabled={textSel} onClick={() => bullets("none")} />
                <div style={{ flexBasis: "100%", height: 0 }} />
                <RibbonButton label="Align Left" icon="⯇" iconOnly disabled={textSel} onClick={() => align("l")} />
                <RibbonButton label="Center" icon="≡" iconOnly disabled={textSel} onClick={() => align("ctr")} />
                <RibbonButton label="Align Right" icon="⯈" iconOnly disabled={textSel} onClick={() => align("r")} />
                <RibbonButton label="Justify" icon="☰" iconOnly disabled={textSel} onClick={() => align("just")} />
              </RibbonGroup>
              <RibbonGroup label="Drawing">
                <RibbonButton label="Shapes ▾" icon="◇" large disabled={!doc} onClick={(e) => setMenu({ kind: "shapes", ...below(e) })} />
                <ColorButton label="Fill" icon="🪣" disabled={noSel || sel?.kind === "table"} onPick={fill} />
                <ColorButton label="Outline" icon="▢" disabled={noSel || sel?.kind === "table"} onPick={outline} />
                <RibbonButton label="No Fill" disabled={noSel} onClick={() => fill(null)} />
                <RibbonButton label="No Outline" disabled={noSel} onClick={() => outline(null)} />
              </RibbonGroup>
              <RibbonGroup label="Arrange">
                <RibbonButton label="Bring to Front" disabled={noSel} onClick={() => arrange("front")} />
                <RibbonButton label="Send to Back" disabled={noSel} onClick={() => arrange("back")} />
                <RibbonButton label="Forward" disabled={noSel} onClick={() => arrange("forward")} />
                <RibbonButton label="Backward" disabled={noSel} onClick={() => arrange("backward")} />
              </RibbonGroup>
            </>
          ),
        },
        {
          id: "insert",
          label: "Insert",
          content: (
            <>
              <RibbonGroup label="Slides">
                <RibbonButton label="New Slide" icon="＋" large disabled={!doc} onClick={() => newSlide()} />
              </RibbonGroup>
              <RibbonGroup label="Images">
                <RibbonButton label="Pictures" icon="🖼" large disabled={!doc} onClick={() => void insertPicture()} />
              </RibbonGroup>
              <RibbonGroup label="Illustrations">
                {SHAPES.map(([prst, label, icon]) => (
                  <RibbonButton key={prst} label={label} icon={icon} iconOnly disabled={!doc} onClick={() => insertShape(prst)} />
                ))}
              </RibbonGroup>
              <RibbonGroup label="Text">
                <RibbonButton label="Text Box" icon="🅰" large disabled={!doc} onClick={insertTextBox} />
              </RibbonGroup>
            </>
          ),
        },
        {
          id: "show",
          label: "Slide Show",
          content: (
            <RibbonGroup label="Start Slide Show">
              <RibbonButton label="From Beginning" icon="▶" large disabled={!doc} onClick={() => { commitEditing.current(); setShowFrom(0); }} title="F5" />
              <RibbonButton label="From Current Slide" icon="⏵" large disabled={!doc} onClick={() => { commitEditing.current(); setShowFrom(curIndex); }} title="Shift+F5" />
              <RibbonButton label={doc && curPart && attr(doc.slideXml(curPart), "show") === "0" ? "Unhide Slide" : "Hide Slide"} icon="◌" large disabled={!doc} onClick={() => toggleHidden(curIndex)} />
            </RibbonGroup>
          ),
        },
        {
          id: "view",
          label: "View",
          content: (
            <RibbonGroup label="Zoom">
              <RibbonButton label="Fit to Window" icon="⤢" large pressed={zoom === "fit"} disabled={!doc} onClick={() => setZoom("fit")} />
              {[50, 75, 100, 150].map((z) => (
                <RibbonButton key={z} label={`${z}%`} pressed={zoom === z / 100} disabled={!doc} onClick={() => setZoom(z / 100)} />
              ))}
            </RibbonGroup>
          ),
        },
      ]}
    />
  );

  const notes = doc && curPart ? edit.notesText(doc, curPart) : "";

  const mainArea = (
    <>
      {error && <div className="sl-error" onClick={() => setError(null)}>{error} (tap to dismiss)</div>}
      {!doc ? (
        <div className="sl-welcome">
          <div style={{ fontSize: 22, color: "var(--text)" }}>Slides</div>
          <div className="sl-welcome-buttons">
            <button className="os-btn" onClick={newPresentation}>New blank presentation</button>
            <button className="os-btn" onClick={open}>Open a presentation…</button>
          </div>
          <div style={{ textAlign: "center", padding: "0 16px" }}>Opens and saves PowerPoint .pptx and .pptm files. Everything stays on this device.</div>
        </div>
      ) : null}
    </>
  );

  const canvas = scene && (
    <Canvas
      scene={scene}
      images={images.current}
      zoom={isPhone ? "fit" : zoom}
      margin={isPhone ? 12 : 48}
      selected={selected}
      editingKey={editingKey}
      onScale={(s) => (editScale.current = s)}
      renderText={(s, scale) =>
        s.key === editingKey && s.text ? (
          <TextEditor key={s.key + rev} text={s.text} scale={scale} handleRef={editorHandle} onDone={stopEditing} />
        ) : s.key === editingKey && !s.text ? null : undefined
      }
      onSelect={setSelected}
      onStartEdit={startEditing}
      onStopEdit={stopEditing}
      onBoxChange={(key, box) => {
        const s = shapeByKey(key);
        if (s && doc) mutate("Move", slideParts(s.part), () => edit.setBox(doc, s, box));
      }}
    />
  );

  const thumbnails = doc && (
    <Thumbnails
      strip={isPhone}
      slides={slides.map((s) => ({ part: s.part, hidden: attr(doc.slideXml(s.part), "show") === "0" }))}
      current={curIndex}
      sceneFor={(p) => sceneFor(p)}
      images={images.current}
      onSelect={goto}
      onMove={moveSlide}
      onContext={(index, x, y) => setMenu({ kind: "thumb", index, x: Math.min(x, window.innerWidth - 200), y: Math.min(y, window.innerHeight - 320) })}
    />
  );

  const bottomMenu = (target?: "font" | "fill" | "outline"): Menu =>
    target ? { kind: "palette", target, x: 8, y: window.innerHeight - 260 } : { kind: "shapes", x: 8, y: window.innerHeight - 360 };

  const overlays = (
    <>
      {menu?.kind === "file" && (
        <Popup x={0} y={32} onClose={() => setMenu(null)}>
          <button onClick={() => { setMenu(null); newPresentation(); }}>New (Ctrl+N)</button>
          <button onClick={() => { setMenu(null); open(); }}>Open… (Ctrl+O)</button>
          <hr />
          <button disabled={!doc} onClick={() => { setMenu(null); void save(); }}>Save (Ctrl+S)</button>
          <button disabled={!doc} onClick={() => { setMenu(null); void save(true); }}>Save As… (F12)</button>
        </Popup>
      )}
      {menu?.kind === "layout" && doc && (
        <Popup x={menu.x} y={menu.y} onClose={() => setMenu(null)}>
          {layouts.map((l) => (
            <button key={l} onClick={() => { setMenu(null); newSlide(l); }}>{doc.layoutName(l)}</button>
          ))}
        </Popup>
      )}
      {menu?.kind === "shapes" && (
        <Popup x={menu.x} y={menu.y} onClose={() => setMenu(null)}>
          {SHAPES.map(([prst, label, icon]) => (
            <button key={prst} onClick={() => insertShape(prst)}>{icon}  {label}</button>
          ))}
        </Popup>
      )}
      {menu?.kind === "palette" && (
        <Popup x={menu.x} y={menu.y} onClose={() => setMenu(null)}>
          <div className="sl-palette">
            {menu.target !== "font" && <button className="sl-palette-none" onClick={() => { setMenu(null); (menu.target === "fill" ? fill : outline)(null); }}>None</button>}
            {PALETTE.map((c) => (
              <button
                key={c}
                className="sl-palette-swatch"
                style={{ background: c }}
                aria-label={c}
                onPointerDown={(e) => e.preventDefault()}
                onClick={() => {
                  setMenu(null);
                  if (menu.target === "font") setColor(c);
                  else if (menu.target === "fill") fill(c);
                  else outline(c);
                }}
              />
            ))}
          </div>
        </Popup>
      )}
      {menu?.kind === "thumb" && doc && (
        <Popup x={menu.x} y={menu.y} onClose={() => setMenu(null)}>
          <button onClick={() => { setMenu(null); setCurrent(menu.index); newSlide(); }}>New Slide</button>
          <button onClick={() => { setMenu(null); duplicateSlide(menu.index); }}>Duplicate Slide</button>
          <button disabled={slides.length <= 1} onClick={() => { setMenu(null); deleteSlide(menu.index); }}>Delete Slide</button>
          <hr />
          <button onClick={() => { setMenu(null); toggleHidden(menu.index); }}>{attr(doc.slideXml(slides[menu.index].part), "show") === "0" ? "Unhide Slide" : "Hide Slide"}</button>
          <hr />
          {layouts.map((l) => (
            <button key={l} onClick={() => { setMenu(null); setCurrent(menu.index); newSlide(l); }}>New: {doc.layoutName(l)}</button>
          ))}
        </Popup>
      )}
      {confirm && (
        <Dialog
          title="Unsaved changes"
          onClose={() => setConfirm(null)}
          actions={[
            { label: "Save", primary: true, onClick: async () => { const c = confirm; setConfirm(null); await save(); c.then(); } },
            { label: "Don't Save", onClick: () => { const c = confirm; setConfirm(null); c.then(); } },
            { label: "Cancel", onClick: () => setConfirm(null) },
          ]}
        >
          Do you want to save your changes to {file.name}?
        </Dialog>
      )}
      {showFrom != null && doc && <Slideshow doc={doc} images={images.current} start={showFrom} onExit={(last) => { setShowFrom(null); setCurrent(last); }} />}
    </>
  );

  if (isPhone) {
    const editing = !!editingKey && !!sel;
    const toolbar = !doc ? null : editing ? (
      <>
        <PhoneButton icon="✓" label="Done" onClick={stopEditing} />
        <PhoneButton icon={<b>B</b>} label="Bold" active={fmtState.bold} onClick={() => toggle("bold")} />
        <PhoneButton icon={<i>I</i>} label="Italic" active={fmtState.italic} onClick={() => toggle("italic")} />
        <PhoneButton icon={<u>U</u>} label="Underline" active={fmtState.underline} onClick={() => toggle("underline")} />
        <PhoneButton icon="A⁻" label="Smaller" onClick={() => grow(-1)} />
        <PhoneButton icon="A⁺" label="Bigger" onClick={() => grow(1)} />
        <PhoneButton icon={<span style={{ color: "#c00000" }}>A</span>} label="Color" onClick={() => setMenu(bottomMenu("font"))} />
      </>
    ) : sel ? (
      <>
        <PhoneButton icon="✕" label="Deselect" onClick={() => setSelected(null)} />
        {sel.kind === "shape" && <PhoneButton icon="✎" label="Edit text" onClick={() => startEditing(sel.key)} />}
        {sel.kind === "shape" && <PhoneButton icon={<b>B</b>} label="Bold" active={fmtState.bold} onClick={() => toggle("bold")} />}
        {sel.kind !== "table" && <PhoneButton icon="🪣" label="Fill" onClick={() => setMenu(bottomMenu("fill"))} />}
        <PhoneButton icon="⧉" label="Duplicate" onClick={() => { copySelected(); paste(); }} />
        <PhoneButton icon="🗑" label="Delete" onClick={deleteSelected} />
      </>
    ) : (
      <>
        <PhoneButton icon="＋" label="New slide" onClick={() => newSlide()} />
        <PhoneButton icon="🅰" label="Text box" onClick={insertTextBox} />
        <PhoneButton icon="◇" label="Shape" onClick={() => setMenu(bottomMenu())} />
        <PhoneButton icon="🖼" label="Picture" onClick={() => void insertPicture()} />

      </>
    );
    const noShape = !sel;
    const noText = !sel || sel.kind !== "shape";
    const tabs = !doc ? undefined : [
      {
        id: "home",
        label: "Home",
        content: (
          <>
            <PhoneGroup title="Font">
              <div className="sl-phone-fontrow">
                <select className="sl-phone-select" disabled={noText} value={fmtState.font} onChange={(e) => setFont(e.target.value)}>
                  {[...new Set([fmtState.font, ...FONTS].filter(Boolean))].map((f) => (
                    <option key={f} value={f}>{f}</option>
                  ))}
                </select>
                <PhoneIconBtn icon="−" label="Smaller" disabled={noText} onClick={() => grow(-1)} />
                <span className="sl-phone-size">{fmtState.size ?? ""}</span>
                <PhoneIconBtn icon="+" label="Bigger" disabled={noText} onClick={() => grow(1)} />
              </div>
              <PhoneIconRow>
                <PhoneIconBtn icon={<b>B</b>} label="Bold" active={fmtState.bold} disabled={noText} onClick={() => toggle("bold")} />
                <PhoneIconBtn icon={<i>I</i>} label="Italic" active={fmtState.italic} disabled={noText} onClick={() => toggle("italic")} />
                <PhoneIconBtn icon={<u>U</u>} label="Underline" active={fmtState.underline} disabled={noText} onClick={() => toggle("underline")} />
                <PhoneIconBtn icon={<span style={{ borderBottom: "3px solid #c00000" }}>A</span>} label="Font color" disabled={noText} onClick={() => setMenu(bottomMenu("font"))} />
              </PhoneIconRow>
            </PhoneGroup>
            <PhoneGroup title="Paragraph">
              <PhoneIconRow>
                <PhoneIconBtn icon="⯇≡" label="Align left" disabled={noText} onClick={() => align("l")} />
                <PhoneIconBtn icon="≡" label="Center" disabled={noText} onClick={() => align("ctr")} />
                <PhoneIconBtn icon="≡⯈" label="Align right" disabled={noText} onClick={() => align("r")} />
                <PhoneIconBtn icon="☰" label="Justify" disabled={noText} onClick={() => align("just")} />
              </PhoneIconRow>
              <PhoneIconRow>
                <PhoneIconBtn icon="•≡" label="Bullets" disabled={noText} onClick={() => bullets("bullet")} />
                <PhoneIconBtn icon="1≡" label="Numbering" disabled={noText} onClick={() => bullets("number")} />
                <PhoneIconBtn icon="✕≡" label="No bullets" disabled={noText} onClick={() => bullets("none")} />
              </PhoneIconRow>
            </PhoneGroup>
            <PhoneGroup title="Shape">
              <PhoneCmd icon="🪣" label="Shape fill" disabled={noShape || sel?.kind === "table"} onClick={() => setMenu(bottomMenu("fill"))} />
              <PhoneCmd icon="▢" label="Shape outline" disabled={noShape || sel?.kind === "table"} onClick={() => setMenu(bottomMenu("outline"))} />
              <PhoneCmd icon="⤒" label="Bring to front" disabled={noShape} onClick={() => arrange("front")} />
              <PhoneCmd icon="⤓" label="Send to back" disabled={noShape} onClick={() => arrange("back")} />
              <PhoneCmd icon="⧉" label="Duplicate" disabled={noShape} onClick={() => { copySelected(); paste(); }} />
              <PhoneCmd icon="🗑" label="Delete" disabled={noShape} onClick={deleteSelected} />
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
              <PhoneCmd icon="＋" label="New slide" onClick={() => newSlide()} />
              <PhoneCmd icon="🅰" label="Text box" onClick={insertTextBox} />
              <PhoneCmd icon="🖼" label="Picture" onClick={() => void insertPicture()} />
            </PhoneGroup>
            <PhoneGroup title="Shapes">
              <PhoneGrid>
                {SHAPES.map(([prst, label, icon]) => (
                  <PhoneButton key={prst} icon={icon} label={label} onClick={() => insertShape(prst)} />
                ))}
              </PhoneGrid>
            </PhoneGroup>
            <PhoneGroup title="New slide with layout">
              {layouts.map((l) => (
                <PhoneCmd key={l} icon="▭" label={doc.layoutName(l)} onClick={() => newSlide(l)} />
              ))}
            </PhoneGroup>
          </>
        ),
      },
      {
        id: "slides",
        label: "Slides",
        content: (
          <PhoneGroup>
            <PhoneCmd icon="⧉" label="Duplicate slide" onClick={() => duplicateSlide()} />
            <PhoneCmd icon="↑" label="Move slide earlier" disabled={curIndex === 0} onClick={() => moveSlide(curIndex, curIndex - 1)} />
            <PhoneCmd icon="↓" label="Move slide later" disabled={curIndex >= slides.length - 1} onClick={() => moveSlide(curIndex, curIndex + 1)} />
            <PhoneCmd icon="◌" label={curPart && attr(doc.slideXml(curPart), "show") === "0" ? "Unhide slide" : "Hide slide"} onClick={() => toggleHidden(curIndex)} />
            <PhoneCmd icon="🗑" label="Delete slide" disabled={slides.length <= 1} onClick={() => deleteSlide()} />
          </PhoneGroup>
        ),
      },
      {
        id: "show",
        label: "Slide Show",
        content: (
          <PhoneGroup>
            <PhoneCmd icon="▶" label="From beginning" onClick={() => { commitEditing.current(); setShowFrom(0); }} />
            <PhoneCmd icon="⏵" label="From current slide" onClick={() => { commitEditing.current(); setShowFrom(curIndex); }} />
          </PhoneGroup>
        ),
      },
    ];
    return (
      <>
        <PhoneShell
          appName="Slides"
          docName={doc ? file.name : undefined}
          dirty={dirty}
          menu={[
            { icon: "📄", label: "New", onClick: newPresentation },
            { icon: "📂", label: "Open", onClick: open },
            { icon: "💾", label: "Save", onClick: () => void save(), disabled: !doc },
            { icon: "📑", label: "Save As", onClick: () => void save(true), disabled: !doc },
            { icon: "▶", label: "Present", onClick: () => { commitEditing.current(); setShowFrom(0); }, disabled: !doc },
          ]}
          actions={doc && (
            <>
              <button className="os-phone-iconbtn" aria-label="Undo" disabled={!history.current?.canUndo} onClick={undo}>↶</button>
              <button className="os-phone-iconbtn" aria-label="Redo" disabled={!history.current?.canRedo} onClick={redo}>↷</button>
              <button className="os-phone-iconbtn" aria-label="Present" onClick={() => { commitEditing.current(); setShowFrom(curIndex); }}>▶</button>
            </>
          )}
          tabs={tabs}
          toolbar={toolbar}
          bottomStrip={doc && (
            <div className="sl-phone-strip">
              <div className="sl-phone-slidebar">Slide {curIndex + 1} of {slides.length}{notes ? " · has notes" : ""}</div>
              {thumbnails}
            </div>
          )}
        >
          {mainArea}
          {doc && <div className="sl-phone-main">{canvas}</div>}
        </PhoneShell>
        {overlays}
      </>
    );
  }

  return (
    <>
      <AppShell
        appName="Slides"
        docName={doc ? file.name : undefined}
        dirty={dirty}
        ribbon={ribbon}
        status={doc ? <>
          <span>Slide {curIndex + 1} of {slides.length}</span>
          {doc.hasVbaProject && <span title="Macros are kept when you save; running them comes in a later version">Contains macros (kept, not run yet)</span>}
          {history.current?.undoLabel && <span>Undo: {history.current.undoLabel} (Ctrl+Z)</span>}
        </> : <span>Ready</span>}
      >
        <div className="sl-center" style={{ flexDirection: "column" }}>
          {mainArea}
          {doc && (
            <div className="sl-main">
              {thumbnails}
              <div className="sl-center">
                {canvas}
                <div className={"sl-notes" + (notes ? "" : " empty")}>{notes || "No speaker notes on this slide."}</div>
              </div>
            </div>
          )}
        </div>
      </AppShell>
      {overlays}
    </>
  );
}

function below(e: React.MouseEvent): { x: number; y: number } {
  const r = (e.currentTarget as HTMLElement).getBoundingClientRect();
  return { x: r.left, y: r.bottom };
}

function Popup({ x, y, onClose, children }: { x: number; y: number; onClose: () => void; children: React.ReactNode }) {
  useEffect(() => {
    const close = (e: MouseEvent) => !(e.target as HTMLElement).closest(".sl-menu") && onClose();
    const esc = (e: KeyboardEvent) => e.key === "Escape" && onClose();
    setTimeout(() => window.addEventListener("mousedown", close));
    window.addEventListener("keydown", esc);
    return () => {
      window.removeEventListener("mousedown", close);
      window.removeEventListener("keydown", esc);
    };
  }, [onClose]);
  return <div className="sl-menu" style={{ left: x, top: y }}>{children}</div>;
}

function ColorButton({ label, icon, disabled, onPick }: { label: string; icon: React.ReactNode; disabled?: boolean; onPick: (hex: string) => void }) {
  const [color, setColor] = useState(label === "Font Color" ? "#c00000" : label === "Fill" ? "#2f6db5" : "#000000");
  return (
    <span style={{ display: "inline-flex" }}>
      <button className="os-btn" disabled={disabled} title={label} onMouseDown={(e) => e.preventDefault()} onClick={() => onPick(color)}>
        <span>
          <span className="os-icon">{icon}</span>
          <span className="sl-swatch" style={{ background: color }} />
        </span>
      </button>
      <label className="os-btn sl-colorbtn" title={`${label}: pick colour`} style={{ padding: "3px 2px", opacity: disabled ? 0.4 : 1 }}>
        ▾
        <input type="color" disabled={disabled} value={color} onChange={(e) => { setColor(e.target.value); onPick(e.target.value); }} />
      </label>
    </span>
  );
}

function Thumbnails(props: {
  strip?: boolean;
  slides: { part: string; hidden: boolean }[];
  current: number;
  sceneFor: (part: string) => Scene;
  images: ImageStore;
  onSelect: (i: number) => void;
  onMove: (from: number, to: number) => void;
  onContext: (i: number, x: number, y: number) => void;
}) {
  const [drag, setDrag] = useState<{ from: number; over: number } | null>(null);
  const ref = useRef<HTMLDivElement>(null);
  useEffect(() => {
    ref.current?.querySelector(".sl-thumb.active")?.scrollIntoView({ block: "nearest", inline: "nearest" });
  }, [props.current]);
  return (
    <div className={props.strip ? "sl-thumbs sl-thumbs-strip" : "sl-thumbs"} ref={ref}>
      {props.slides.map((s, i) => {
        const scene = props.sceneFor(s.part);
        const scale = (props.strip ? 96 : 160) / scene.width;
        return (
          <div
            key={s.part}
            className={"sl-thumb" + (i === props.current ? " active" : "") + (drag && drag.over === i && drag.from !== i ? " drop-before" : "") + (s.hidden ? " hidden-slide" : "")}
            draggable
            onDragStart={() => setDrag({ from: i, over: i })}
            onDragOver={(e) => {
              e.preventDefault();
              if (drag && drag.over !== i) setDrag({ ...drag, over: i });
            }}
            onDrop={(e) => {
              e.preventDefault();
              if (drag) props.onMove(drag.from, i);
              setDrag(null);
            }}
            onDragEnd={() => setDrag(null)}
            onClick={() => props.onSelect(i)}
            onContextMenu={(e) => {
              e.preventDefault();
              props.onSelect(i);
              props.onContext(i, e.clientX, e.clientY);
            }}
          >
            <div className="sl-thumb-num">{i + 1}</div>
            <div className="sl-thumb-frame">
              <SlideView scene={scene} scale={scale} images={props.images} style={{ pointerEvents: "none" }} />
            </div>
          </div>
        );
      })}
    </div>
  );
}

async function imageSize(data: Uint8Array, ext: string): Promise<{ w: number; h: number }> {
  const url = URL.createObjectURL(new Blob([data as BlobPart], { type: ext === "svg" ? "image/svg+xml" : `image/${ext === "jpg" ? "jpeg" : ext}` }));
  try {
    const img = new Image();
    img.src = url;
    await img.decode();
    return { w: img.naturalWidth || 400, h: img.naturalHeight || 300 };
  } catch {
    return { w: 400, h: 300 };
  } finally {
    URL.revokeObjectURL(url);
  }
}
