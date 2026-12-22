import { useCallback, useEffect, useMemo, useReducer, useRef, useState } from "react";
import {
  AppShell, Ribbon, RibbonGroup, RibbonButton, RibbonStack, RibbonRow, DropMenu, ColorGrid, Icon, Dialog, type MenuEntry, type CommandDef, openFile, saveFile, readPath, isTauri, baseName,
  useIsPhone, PhoneShell, PhoneButton, PhoneCmd, PhoneGroup, PhoneIconRow, PhoneIconBtn, PhoneGrid,
} from "@office/ui";
import { PptxEditor, type PptxAsyncEditorApi, type PptxCommandArgs, type PptxCommandId, type PptxCommandState, type PptxCommandStore } from "@betteroffice/pptx-react";
import type { DeckSnapshot } from "@betteroffice/pptx";
import { PptxDocument } from "./model/presentation";
import * as edit from "./model/edit";
import { blankPresentation } from "./model/template";
import { createBridge, transformBytes, toBase64, type EngineView } from "./engine/bridge";

const PPTX_FILTERS = [{ name: "PowerPoint Presentation", extensions: ["pptx", "pptm"] }];
const IMAGE_FILTERS = [{ name: "Pictures", extensions: ["png", "jpg", "jpeg", "gif", "bmp", "svg", "webp"] }];
const IMAGE_TYPES: Record<string, string> = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", bmp: "image/bmp", svg: "image/svg+xml", webp: "image/webp" };
const SHAPES: [string, string, string][] = [
  ["rect", "Rectangle", "▭"], ["roundRect", "Rounded rectangle", "▢"], ["ellipse", "Oval", "◯"], ["triangle", "Triangle", "△"],
  ["rightArrow", "Right arrow", "➔"], ["leftArrow", "Left arrow", "⬅"], ["diamond", "Diamond", "◇"], ["star5", "Star", "☆"],
  ["pentagon", "Pentagon", "⬠"], ["hexagon", "Hexagon", "⬡"], ["chevron", "Chevron", "❯"], ["parallelogram", "Parallelogram", "▱"],
];
const PALETTE = ["#000000", "#FFFFFF", "#7F7F7F", "#C00000", "#FF0000", "#FFC000", "#FFFF00", "#92D050", "#00B050", "#00B0F0", "#0070C0", "#002060", "#7030A0", "#C2541D"];
const EMU_IN = 914400;
const ALIGN = { l: ["⯇≡", "Align Left"], ctr: ["≡", "Center"], r: ["≡⯈", "Align Right"], just: ["☰", "Justify"] } as const;
const ALIGN_ICON = { l: "alignLeft", ctr: "alignCenter", r: "alignRight", just: "justify" } as const;

interface FileState {
  path?: string;
  name: string;
  macro: boolean;
  hasVba: boolean;
}

interface Opened {
  bytes: Uint8Array;
  key: number;
  slide: number;
}

type Menu =
  | { kind: "file" }
  | { kind: "layout"; x: number; y: number; change?: boolean }
  | { kind: "shapes"; x: number; y: number }
  | { kind: "table"; x: number; y: number }
  | { kind: "palette"; x: number; y: number; target: "font" | "fill" | "outline" };

const DISABLED = { enabled: false, disabledReason: { code: "editor-unavailable", message: "" } } as unknown as PptxCommandState;

/** Re-renders when any editor command changes state (selection, undo stack, formatting). */
function useCommandStore(store: PptxCommandStore | null) {
  const [, force] = useReducer((x: number) => x + 1, 0);
  useEffect(() => store?.subscribe(force), [store]);
  return useMemo(() => ({
    state<K extends PptxCommandId>(id: K, args?: PptxCommandArgs[K]): PptxCommandState<K> {
      if (!store) return DISABLED as PptxCommandState<K>;
      try {
        return store.getState(id, args);
      } catch {
        return DISABLED as PptxCommandState<K>;
      }
    },
    on(id: PptxCommandId) {
      return !!store && this.state(id).enabled;
    },
    active(id: PptxCommandId) {
      return !!store && this.state(id).active === true;
    },
    run<K extends PptxCommandId>(id: K, args: PptxCommandArgs[K]) {
      if (store) void store.execute(id, args);
    },
  }), [store]);
}

export function App() {
  const [opened, setOpened] = useState<Opened | null>(null);
  const [file, setFile] = useState<FileState>({ name: "", macro: false, hasVba: false });
  const [api, setApi] = useState<PptxAsyncEditorApi | null>(null);
  const [view, setView] = useState<EngineView | null>(null);
  const [deck, setDeck] = useState<DeckSnapshot | null>(null);
  const [dirty, setDirty] = useState(false);
  const [menu, setMenu] = useState<Menu | null>(null);
  const [confirm, setConfirm] = useState<{ then: () => void } | null>(null);
  const [notesOpen, setNotesOpen] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const [showNotes, setShowNotes] = useState(true);
  // The engine doesn't report hidden slides, so we read them from the file ourselves.
  const [hiddenParts, setHiddenParts] = useState<Set<string>>(new Set());
  const isPhone = useIsPhone();
  const cmd = useCommandStore(api?.commands ?? null);
  const bridge = useMemo(() => createBridge(setView), []);

  // ---- loading / saving ---------------------------------------------------

  const openBytes = useCallback(async (data: Uint8Array, f: { path?: string; name: string }, slide = 1) => {
    try {
      const meta = await PptxDocument.load(data);
      setHiddenParts(hiddenOf(meta));
      setApi(null);
      setView(null);
      setDeck(null);
      setOpened((o) => ({ bytes: data, key: (o?.key ?? 0) + 1, slide }));
      setFile({ ...f, macro: meta.isMacroEnabled, hasVba: meta.hasVbaProject });
      setDirty(false);
      setError(null);
    } catch (e) {
      setError(`Couldn't open ${f.name}: ${(e as Error).message}`);
    }
  }, []);

  const guardUnsaved = (then: () => void) => (dirty ? setConfirm({ then }) : then());
  const newPresentation = () => guardUnsaved(() => void openBytes(blankPresentation(), { name: "Presentation1.pptx" }));
  const open = () =>
    guardUnsaved(async () => {
      const f = await openFile(PPTX_FILTERS);
      if (f) await openBytes(f.data, { path: isTauri() ? f.path : undefined, name: f.name });
    });

  const save = async (as = false) => {
    if (!api) return;
    try {
      const data = await api.save();
      const ext = file.macro ? "pptm" : "pptx";
      const written = await saveFile(data, {
        path: as ? undefined : file.path,
        defaultName: file.name || `Presentation.${ext}`,
        filters: file.macro ? [{ name: "PowerPoint Macro-Enabled Presentation", extensions: ["pptm"] }] : [{ name: "PowerPoint Presentation", extensions: ["pptx"] }],
      });
      if (written) {
        setFile((f) => ({ ...f, path: isTauri() ? written : undefined, name: baseName(written) }));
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
        await openBytes(f.data, { path: f.path, name: f.name });
      }
    })();
  }, [openBytes]);

  // Development helper: ?open=/test/fixtures/sample.pptx&slide=3
  useEffect(() => {
    if (!import.meta.env.DEV) return;
    const q = new URLSearchParams(location.search);
    const url = q.get("open");
    if (!url) return;
    void fetch(url).then(async (r) => openBytes(new Uint8Array(await r.arrayBuffer()), { name: url.split("/").pop()! }, Number(q.get("slide") || 1)));
  }, [openBytes]);
  if (import.meta.env.DEV) (window as any).__slides = { api, view, deck };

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

  // Keep a snapshot of the deck (slide count, hidden slides, notes) in step with the editor.
  useEffect(() => {
    if (!api) return;
    let live = true;
    const t = setTimeout(async () => {
      try {
        const h = await api.handleAsync();
        const s = await h.snapshot();
        if (live) setDeck(s);
      } catch {
        /* the editor is reopening */
      }
    }, 120);
    return () => {
      live = false;
      clearTimeout(t);
    };
  }, [api, view?.version]);

  // ---- engine helpers -------------------------------------------------------

  const slideNo = view?.slide ?? 1;
  const slideCount = deck?.slides.length ?? 0;
  const curSlide = deck?.slides[slideNo - 1];
  const curHidden = !!curSlide && (curSlide.hidden ?? (!!curSlide.sourcePartPath && hiddenParts.has(curSlide.sourcePartPath.replace(/^\//, ""))));
  const target = view?.selection?.target;
  const hasShape = target?.kind === "shape" || target?.kind === "text";

  /** Runs a change through our own OOXML model and reopens the editor on the same slide. */
  const viaModel = async (label: string, fn: (doc: PptxDocument, index: number) => void, goTo = slideNo) => {
    if (!api || !opened) return;
    setBusy(true);
    try {
      const bytes = await api.save();
      const out = await transformBytes(bytes, (d) => {
        fn(d, slideNo - 1);
        setHiddenParts(hiddenOf(d));
      });
      setApi(null);
      setOpened({ bytes: out, key: opened.key + 1, slide: goTo });
      setDirty(true);
    } catch (e) {
      setError(`${label} failed: ${(e as Error).message}`);
    } finally {
      setBusy(false);
    }
  };

  const withHandle = async (label: string, fn: (h: Awaited<ReturnType<PptxAsyncEditorApi["handleAsync"]>>, slideId: string) => Promise<unknown>) => {
    if (!api || !curSlide) return;
    try {
      const h = await api.handleAsync();
      await fn(h, curSlide.id);
      api.refresh?.();
      setDirty(true);
    } catch (e) {
      setError(`${label} failed: ${(e as Error).message}`);
    }
  };

  const centerRect = (w: number, h: number) => ({ x: Math.round(((deck?.widthEmu ?? 12192000) - w) / 2), y: Math.round(((deck?.heightEmu ?? 6858000) - h) / 2), width: Math.round(w), height: Math.round(h) });

  const selectNew = async (shapeId: string | undefined, selectTextLength = 0) => {
    const ctx = bridge.context();
    if (!ctx || !shapeId || !curSlide) return;
    const v = await ctx.read.version();
    if (!v.ok) return;
    if (selectTextLength) {
      const r = await ctx.navigation.selectText({ slideId: curSlide.id, shapeId, storyId: `story:${shapeId}:0`, anchor: 0, focus: selectTextLength }, { expectVersion: v.version, focus: true });
      if (r.ok) return;
    }
    await ctx.navigation.selectShape({ slideId: curSlide.id, shapeId }, { expectVersion: v.version, focus: true });
  };

  const insertShape = (prst: string) => {
    setMenu(null);
    const w = ["ellipse", "star5", "diamond", "pentagon", "hexagon"].includes(prst) ? 2 * EMU_IN : 3 * EMU_IN;
    const h = ["ellipse", "star5", "diamond", "pentagon", "hexagon"].includes(prst) ? 2 * EMU_IN : 1.75 * EMU_IN;
    void withHandle("Insert shape", async (hd, slideId) => {
      const r = await hd.addShape(slideId, { name: "Shape", geometry: prst, rect: centerRect(w, h), fill: "#4472c4" });
      await selectNew(r.shapeId);
    });
  };

  const insertTextBox = () =>
    withHandle("Insert text box", async (hd, slideId) => {
      const r = await hd.addTextBox(slideId, { name: "TextBox", rect: centerRect(4 * EMU_IN, 0.6 * EMU_IN), text: "Text", style: { fontSizePt: 18 } });
      await selectNew(r.shapeId, 4);
    });

  const insertPicture = async () => {
    const f = await openFile(IMAGE_FILTERS);
    if (!f) return;
    const ext = (f.name.split(".").pop() ?? "png").toLowerCase();
    const type = IMAGE_TYPES[ext];
    if (!type) return setError(`Pictures of type .${ext} aren't supported yet.`);
    const { w, h } = await imageSize(f.data, type);
    const maxW = (deck?.widthEmu ?? 12192000) * 0.6, maxH = (deck?.heightEmu ?? 6858000) * 0.6;
    const k = Math.min(1, maxW / (w * 9525), maxH / (h * 9525));
    await withHandle("Insert picture", async (hd, slideId) => {
      const r = await hd.addPicture(slideId, { name: f.name.replace(/\.[^.]+$/, ""), rect: centerRect(w * 9525 * k, h * 9525 * k), contentType: type, mediaBase64: toBase64(f.data) });
      await selectNew(r.shapeId);
    });
  };

  const insertTable = (rows: number, cols: number) => {
    setMenu(null);
    const W = (deck?.widthEmu ?? 12192000) * 0.8;
    void viaModel("Insert table", (doc, i) => {
      const part = doc.slides[i].part;
      edit.insertTable(doc, part, rows, cols, { ...rectToBox(centerRect(W, rows * 0.45 * EMU_IN)) });
    });
  };

  const toggleHidden = () => {
    const hidden = curHidden;
    void viaModel(hidden ? "Unhide slide" : "Hide slide", (doc, i) => edit.setSlideHidden(doc, doc.slides[i].part, !hidden));
  };

  const moveSlide = (dir: -1 | 1) => {
    if (!curSlide) return;
    const to = slideNo - 1 + dir;
    if (to < 0 || to >= slideCount) return;
    void withHandle("Move slide", async (hd, slideId) => {
      await hd.moveSlide(slideId, to);
      await api?.goToSlide(to + 1);
    });
  };

  const changeLayout = (layoutPartPath: string) => {
    setMenu(null);
    void withHandle("Change layout", async (hd, slideId) => {
      const layouts = await hd.layouts();
      const match = layouts.find((l) => layoutPartPath.endsWith(l.id) || l.id.endsWith(layoutPartPath.replace(/^\//, ""))) ?? layouts.find((l) => l.id === layoutPartPath);
      if (!match) throw new Error("that layout isn't available");
      await hd.setSlideLayout(slideId, match.id);
    });
  };

  const present = async (fromStart: boolean) => {
    if (!api) return;
    if (fromStart) await api.goToSlide(1);
    cmd.run("slideshow", null);
  };

  // ---- keyboard: app-level shortcuts, ahead of the editor --------------------

  const keyRef = useRef<(e: KeyboardEvent) => void>(() => {});
  keyRef.current = (e: KeyboardEvent) => {
    if (confirm) return;
    const ctrl = e.ctrlKey || e.metaKey;
    const k = e.key.toLowerCase();
    const stop = () => {
      e.preventDefault();
      e.stopPropagation();
    };
    if (ctrl && k === "s") { stop(); void save(e.shiftKey); return; }
    if (ctrl && k === "o") { stop(); open(); return; }
    if (ctrl && k === "n") { stop(); newPresentation(); return; }
    if (e.key === "F12") { stop(); void save(true); return; }
    if (e.key === "F5" && api) { stop(); void present(!e.shiftKey); return; }
    if (ctrl && k === "m" && api) { stop(); cmd.run("insertSlide", {}); return; }
  };
  useEffect(() => {
    const h = (e: KeyboardEvent) => keyRef.current(e);
    window.addEventListener("keydown", h, true);
    return () => window.removeEventListener("keydown", h, true);
  }, []);

  // ---- shared pieces ----------------------------------------------------------

  const fontState = cmd.state("fontFamily");
  const sizeState = cmd.state("fontSize");
  const layoutOptions = cmd.state("insertSlide").options ?? [];
  const zoomState = cmd.state("zoom");
  const textOn = cmd.on("bold");
  const shapeOn = cmd.on("shapeFill");

  const fontSelect = (className: string, style?: React.CSSProperties) => (
    <select className={className} style={style} disabled={!cmd.on("fontFamily")} value={fontState.value ?? ""} onChange={(e) => cmd.run("fontFamily", { family: e.target.value })}>
      {fontState.value == null && <option value="">(mixed)</option>}
      {(fontState.options ?? []).map((o) => (
        <option key={o.label} value={o.args.family}>{o.label}</option>
      ))}
      {fontState.value && !(fontState.options ?? []).some((o) => o.args.family === fontState.value) && <option value={fontState.value}>{fontState.value}</option>}
    </select>
  );
  const sizeSelect = (className: string, style?: React.CSSProperties) => (
    <select className={className} style={style} disabled={!cmd.on("fontSize")} value={sizeState.value ?? ""} onChange={(e) => cmd.run("fontSize", { points: Number(e.target.value) })}>
      {sizeState.value == null && <option value="">–</option>}
      {[...new Set([...(sizeState.options ?? []).map((o) => o.args.points), ...(sizeState.value != null ? [sizeState.value] : [])])].sort((a, b) => a - b).map((s) => (
        <option key={s} value={s}>{s}</option>
      ))}
    </select>
  );

  // Shape actions work from the ribbon whether the shape itself or the text inside it is selected.
  const shapeId = target && "shapeId" in target ? target.shapeId : null;
  const canShape = !!shapeId;
  const pickColor = (which: "font" | "fill" | "outline", hex: string | null) => {
    setMenu(null);
    const color = hex && hex.toLowerCase();
    if (which === "font") {
      if (color) cmd.run("textColor", { color });
    } else if (which === "fill") {
      if (cmd.on("shapeFill") || !shapeId) cmd.run("shapeFill", { color });
      else void withHandle("Shape fill", (h, slide) => h.setShapeFill(slide, shapeId, color));
    } else {
      if (cmd.on("shapeStrokeColor") || !shapeId) cmd.run("shapeStrokeColor", { color });
      else void withHandle("Shape outline", (h, slide) => h.setShapeStroke(slide, shapeId, color ? { color, widthPt: 1 } : { widthPt: 0 }));
    }
  };
  const arrange = (value: "front" | "back" | "forward" | "backward") => {
    if (cmd.on("zOrder") || !shapeId) return cmd.run("zOrder", { value });
    void withHandle("Arrange", (h, slide) =>
      value === "front" ? h.bringShapeToFront(slide, shapeId) : value === "back" ? h.sendShapeToBack(slide, shapeId) : value === "forward" ? h.bringShapeForward(slide, shapeId) : h.sendShapeBackward(slide, shapeId));
  };
  const deleteShape = () => {
    if (cmd.on("deleteObject") || !shapeId) return cmd.run("deleteObject", null);
    void withHandle("Delete", (h, slide) => h.removeShape(slide, shapeId));
  };

  const bottomMenu = (kind: "shapes" | "table" | "layout" | "palette", extra: object = {}): Menu =>
    ({ kind, x: 8, y: Math.max(60, window.innerHeight - 380), ...extra }) as Menu;

  // ---- desktop ribbon -----------------------------------------------------------

  const layoutItems = (change: boolean): MenuEntry[] =>
    layoutOptions.filter((o) => o.args.layoutPartPath).map((o) => ({
      label: o.label,
      icon: "layout",
      checked: change ? o.args.layoutPartPath === curSlide?.layoutPartPath || o.args.layoutPartPath === "/" + curSlide?.layoutPartPath : undefined,
      onClick: () => (change ? changeLayout(o.args.layoutPartPath!) : cmd.run("insertSlide", o.args)),
    }));
  const shapeGallery = (close: () => void) => (
    <div className="sl-shape-grid">
      {SHAPES.map(([prst, label, icon]) => (
        <button key={prst} title={label} aria-label={label} onClick={() => { close(); insertShape(prst); }}>{icon}</button>
      ))}
    </div>
  );
  const colorMenu = (which: "font" | "fill" | "outline") => (close: () => void) => (
    <ColorGrid
      automaticLabel={which === "font" ? "Automatic" : undefined}
      noneLabel={which === "fill" ? "No Fill" : which === "outline" ? "No Outline" : undefined}
      onPick={(c) => { close(); if (which === "font" && !c) pickColor("font", "#000000"); else pickColor(which, c); }}
    />
  );
  const fontColor = cmd.state("textColor").value ?? "#c00000";
  const zoomValue = typeof zoomState.value === "number" ? zoomState.value : view?.zoom ?? 1;

  const commands: CommandDef[] = !api ? [
    { label: "New presentation", icon: "new", run: newPresentation },
    { label: "Open", icon: "open", keywords: "file", run: open },
  ] : [
    { label: "New Slide", icon: "newSlide", keywords: "add insert", run: () => cmd.run("insertSlide", {}) },
    { label: "Duplicate Slide", icon: "duplicate", keywords: "copy", run: () => cmd.run("duplicateSlide", null) },
    { label: "Delete Slide", icon: "delete", keywords: "remove", run: () => cmd.run("deleteSlide", null) },
    { label: curHidden ? "Unhide Slide" : "Hide Slide", icon: "hideSlide", run: toggleHidden },
    { label: "Insert Picture", icon: "picture", keywords: "image photo", run: () => void insertPicture() },
    { label: "Insert Table", icon: "table", keywords: "grid", run: () => insertTable(3, 3) },
    { label: "Insert Text Box", icon: "textBox", keywords: "text", run: () => void insertTextBox() },
    ...SHAPES.map(([prst, label]) => ({ label: `Insert ${label}`, icon: "shapes", keywords: "shape", run: () => insertShape(prst) })),
    { label: "Start Slide Show From Beginning", icon: "present", keywords: "present play", run: () => void present(true) },
    { label: "Start Slide Show From Current Slide", icon: "presentCurrent", keywords: "present play", run: () => void present(false) },
    { label: "Speaker Notes", icon: "notes", keywords: "show hide", run: () => setShowNotes((n) => !n) },
    { label: "Fit to Window", icon: "fit", keywords: "zoom", run: () => cmd.run("zoom", { scale: "fit" }) },
    { label: "Save", icon: "save", run: () => void save() },
    { label: "Save As", icon: "saveAs", run: () => void save(true) },
    { label: "Open", icon: "open", run: open },
    { label: "New presentation", icon: "new", run: newPresentation },
    { label: "Undo", icon: "undo", run: () => cmd.run("undo", null) },
    { label: "Redo", icon: "redo", run: () => cmd.run("redo", null) },
    ...layoutOptions.filter((o) => o.args.layoutPartPath).map((o) => ({ label: `Layout: ${o.label}`, icon: "layout", keywords: "change slide layout", run: () => changeLayout(o.args.layoutPartPath!) })),
  ];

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
                <RibbonButton label="Paste" icon="paste" large disabled={!cmd.on("paste")} onClick={() => cmd.run("paste", null)} split
                  menu={[{ label: "Paste", icon: "paste", shortcut: "Ctrl+V", disabled: !cmd.on("paste"), onClick: () => cmd.run("paste", null) }, { label: "Paste as plain text", icon: "textBox", shortcut: "Ctrl+Shift+V", disabled: !cmd.on("pasteAsPlainText"), onClick: () => cmd.run("pasteAsPlainText", null) }]} />
                <RibbonStack>
                  <RibbonButton label="Cut" icon="cut" disabled={!cmd.on("cut")} onClick={() => cmd.run("cut", null)} title="Cut (Ctrl+X)" />
                  <RibbonButton label="Copy" icon="copy" disabled={!cmd.on("copy")} onClick={() => cmd.run("copy", null)} title="Copy (Ctrl+C)" />
                  <RibbonButton label="Duplicate" icon="duplicate" disabled={!cmd.on("duplicateSlide")} onClick={() => cmd.run("duplicateSlide", null)} title="Duplicate slide" />
                </RibbonStack>
              </RibbonGroup>
              <RibbonGroup label="Slides">
                <RibbonButton label="New Slide" icon="newSlide" large split disabled={!cmd.on("insertSlide")} onClick={() => cmd.run("insertSlide", {})} title="New Slide (Ctrl+M)" menu={() => [{ heading: "New slide with layout" }, ...layoutItems(false)]} />
                <RibbonStack>
                  <RibbonButton label="Layout" icon="layout" disabled={!api} menu={() => layoutItems(true)} />
                  <RibbonButton label={curHidden ? "Unhide" : "Hide"} icon="hideSlide" disabled={!api || busy} onClick={toggleHidden} title={curHidden ? "Unhide slide" : "Hide slide"} />
                  <RibbonButton label="Delete" icon="delete" disabled={!cmd.on("deleteSlide")} onClick={() => cmd.run("deleteSlide", null)} title="Delete slide" />
                </RibbonStack>
              </RibbonGroup>
              <RibbonGroup label="Font">
                <RibbonStack rows={2}>
                  <RibbonRow>
                    {fontSelect("os-select", { width: 150 })}
                    {sizeSelect("os-select", { width: 56 })}
                    <RibbonButton label="Increase Font Size" icon="grow" iconOnly disabled={!cmd.on("fontSizeStep")} onClick={() => cmd.run("fontSizeStep", { direction: "increase" })} title="Increase Font Size (Ctrl+])" />
                    <RibbonButton label="Decrease Font Size" icon="shrink" iconOnly disabled={!cmd.on("fontSizeStep")} onClick={() => cmd.run("fontSizeStep", { direction: "decrease" })} title="Decrease Font Size (Ctrl+[)" />
                  </RibbonRow>
                  <RibbonRow>
                    <RibbonButton label="Bold" icon="bold" iconOnly pressed={cmd.active("bold")} disabled={!textOn} onClick={() => cmd.run("bold", null)} title="Bold (Ctrl+B)" />
                    <RibbonButton label="Italic" icon="italic" iconOnly pressed={cmd.active("italic")} disabled={!textOn} onClick={() => cmd.run("italic", null)} title="Italic (Ctrl+I)" />
                    <RibbonButton label="Underline" icon="underline" iconOnly pressed={cmd.active("underline")} disabled={!textOn} onClick={() => cmd.run("underline", null)} title="Underline (Ctrl+U)" />
                    <RibbonButton label="Strikethrough" icon="strike" iconOnly pressed={cmd.active("strikethrough")} disabled={!textOn} onClick={() => cmd.run("strikethrough", null)} />
                    <RibbonButton label="Font Color" icon="fontColor" swatch={fontColor} iconOnly split disabled={!cmd.on("textColor")} onClick={() => pickColor("font", fontColor)} menuContent={colorMenu("font")} />
                  </RibbonRow>
                </RibbonStack>
              </RibbonGroup>
              <RibbonGroup label="Paragraph">
                <RibbonStack rows={2}>
                  <RibbonRow>
                    {(["l", "ctr", "r", "just"] as const).map((a) => (
                      <RibbonButton key={a} label={ALIGN[a][1]} icon={ALIGN_ICON[a]} iconOnly pressed={cmd.state("alignment").value === a} disabled={!cmd.on("alignment")} onClick={() => cmd.run("alignment", { value: a })} />
                    ))}
                  </RibbonRow>
                </RibbonStack>
              </RibbonGroup>
              <RibbonGroup label="Drawing">
                <RibbonButton label="Shapes" icon="shapes" large disabled={!api} menuContent={shapeGallery} />
                <RibbonButton label="Arrange" icon="bringFront" large disabled={!canShape && !cmd.on("zOrder")} menu={[
                  { label: "Bring to Front", icon: "bringFront", onClick: () => arrange("front") },
                  { label: "Send to Back", icon: "sendBack", onClick: () => arrange("back") },
                  { label: "Bring Forward", icon: "arrowUp", onClick: () => arrange("forward") },
                  { label: "Send Backward", icon: "arrowDown", onClick: () => arrange("backward") },
                  "separator",
                  { label: "Delete", icon: "delete", shortcut: "Del", onClick: deleteShape },
                ]} />
                <RibbonStack>
                  <RibbonButton label="Shape Fill" icon="fill" swatch="#4472c4" disabled={!canShape && !shapeOn} menuContent={colorMenu("fill")} />
                  <RibbonButton label="Shape Outline" icon="outline" disabled={!canShape && !cmd.on("shapeStrokeColor")} menuContent={colorMenu("outline")} />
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
              <RibbonGroup label="Slides">
                <RibbonButton label="New Slide" icon="newSlide" large split disabled={!cmd.on("insertSlide")} onClick={() => cmd.run("insertSlide", {})} menu={() => [{ heading: "New slide with layout" }, ...layoutItems(false)]} />
              </RibbonGroup>
              <RibbonGroup label="Tables">
                <RibbonButton label="Table" icon="table" large disabled={!api} menuContent={(close) => <TablePicker onPick={(r, c) => { close(); insertTable(r, c); }} />} />
                <RibbonStack>
                  <RibbonButton label="Rows" icon="insertRow" disabled={!cmd.on("tableInsert")} menu={[
                    { label: "Insert Above", icon: "insertRow", onClick: () => cmd.run("tableInsert", { kind: "row", position: "before" }) },
                    { label: "Insert Below", icon: "insertRow", onClick: () => cmd.run("tableInsert", { kind: "row", position: "after" }) },
                    { label: "Delete Row", icon: "deleteRow", disabled: !cmd.on("tableDelete"), onClick: () => cmd.run("tableDelete", { kind: "row" }) },
                  ]} />
                  <RibbonButton label="Columns" icon="insertColumn" disabled={!cmd.on("tableInsert")} menu={[
                    { label: "Insert Left", icon: "insertColumn", onClick: () => cmd.run("tableInsert", { kind: "column", position: "before" }) },
                    { label: "Insert Right", icon: "insertColumn", onClick: () => cmd.run("tableInsert", { kind: "column", position: "after" }) },
                    { label: "Delete Column", icon: "deleteRow", disabled: !cmd.on("tableDelete"), onClick: () => cmd.run("tableDelete", { kind: "column" }) },
                  ]} />
                  <RibbonButton label="Delete Table" icon="delete" disabled={!cmd.on("tableDelete")} onClick={() => cmd.run("tableDelete", { kind: "table" })} />
                </RibbonStack>
              </RibbonGroup>
              <RibbonGroup label="Images">
                <RibbonButton label="Pictures" icon="picture" large disabled={!api} onClick={() => void insertPicture()} title="Insert a picture from this device" />
              </RibbonGroup>
              <RibbonGroup label="Illustrations">
                <RibbonButton label="Shapes" icon="shapes" large disabled={!api} menuContent={shapeGallery} />
              </RibbonGroup>
              <RibbonGroup label="Text">
                <RibbonButton label="Text Box" icon="textBox" large split disabled={!api} onClick={() => void insertTextBox()} menu={[
                  { label: "Insert text box", icon: "textBox", onClick: () => void insertTextBox() },
                  { label: "Draw text box", icon: "edit", description: "Drag on the slide to place it", onClick: () => cmd.run("tool", { value: "textBox" }) },
                ]} />
              </RibbonGroup>
            </>
          ),
        },
        {
          id: "design",
          label: "Design",
          content: (
            <RibbonGroup label="Customize">
              <RibbonButton label="Slide Layout" icon="layout" large disabled={!api} menu={() => layoutItems(true)} />
            </RibbonGroup>
          ),
        },
        {
          id: "show",
          label: "Slide Show",
          content: (
            <>
              <RibbonGroup label="Start Slide Show">
                <RibbonButton label="From Beginning" icon="present" large disabled={!cmd.on("slideshow")} onClick={() => void present(true)} title="From Beginning (F5)" />
                <RibbonButton label="From Current Slide" icon="presentCurrent" large disabled={!cmd.on("slideshow")} onClick={() => void present(false)} title="From Current Slide (Shift+F5)" />
              </RibbonGroup>
              <RibbonGroup label="Set Up">
                <RibbonButton label={curHidden ? "Unhide Slide" : "Hide Slide"} icon="hideSlide" large pressed={curHidden} disabled={!api || busy} onClick={toggleHidden} />
              </RibbonGroup>
            </>
          ),
        },
        {
          id: "view",
          label: "View",
          content: (
            <>
              <RibbonGroup label="Show">
                <RibbonButton label="Notes" icon="notes" large pressed={showNotes} onClick={() => setShowNotes((n) => !n)} />
              </RibbonGroup>
              <RibbonGroup label="Zoom">
                <RibbonButton label="Zoom" icon="zoom" large disabled={!cmd.on("zoom")} menu={[50, 75, 100, 150, 200].map((z) => ({ label: `${z}%`, checked: zoomState.value === z / 100, onClick: () => cmd.run("zoom", { scale: z / 100 }) }))} />
                <RibbonButton label="Fit to Window" icon="fit" large pressed={zoomState.value === "fit"} disabled={!cmd.on("zoom")} onClick={() => cmd.run("zoom", { scale: "fit" })} />
              </RibbonGroup>
            </>
          ),
        },
      ]}
    />
  );

  // ---- the editor ---------------------------------------------------------------

  const editor = opened && (
    <div className={"sl-engine" + (isPhone ? " sl-engine-phone" : "") + (!isPhone && !showNotes ? " sl-engine-nonotes" : "")}>
      <PptxEditor
        key={opened.key}
        file={opened.bytes}
        fileName={file.name}
        initialSlide={opened.slide}
        showToolbar={false}
        plugins={[bridge.plugin]}
        onReady={(a) => setApi(a)}
        onDocumentChange={() => setDirty(true)}
        onSave={() => {}}
        onSaveRequest={() => {
          void save();
          return false;
        }}
        onError={(e) => setError(e.message)}
        style={{ height: "100%" }}
      />
    </div>
  );

  const welcome = !opened && (
    <div className="sl-welcome">
      <div style={{ fontSize: 22, color: "var(--text)" }}>Slides</div>
      <div className="sl-welcome-buttons">
        <button className="os-btn" onClick={newPresentation}>New blank presentation</button>
        <button className="os-btn" onClick={open}>Open a presentation…</button>
      </div>
      <div style={{ textAlign: "center", padding: "0 16px" }}>Opens and saves PowerPoint .pptx and .pptm files. Everything stays on this device.</div>
    </div>
  );

  const errorBar = error && <div className="sl-error" onClick={() => setError(null)}>{error} (tap to dismiss)</div>;

  const overlays = (
    <>
      {menu?.kind === "file" && (
        <DropMenu
          anchor={{ x: 8, y: 70 }}
          onClose={() => setMenu(null)}
          minWidth={240}
          items={[
            { label: "New", icon: "new", shortcut: "Ctrl+N", onClick: newPresentation },
            { label: "Open…", icon: "open", shortcut: "Ctrl+O", onClick: open },
            "separator",
            { label: "Save", icon: "save", shortcut: "Ctrl+S", disabled: !api, onClick: () => void save() },
            { label: "Save As…", icon: "saveAs", shortcut: "F12", disabled: !api, onClick: () => void save(true) },
          ]}
        />
      )}
      {menu?.kind === "layout" && (
        <Popup x={menu.x} y={menu.y} onClose={() => setMenu(null)}>
          <div className="sl-menu-title">{menu.change ? "Change this slide's layout" : "New slide with layout"}</div>
          {layoutOptions.filter((o) => o.args.layoutPartPath).map((o) => (
            <button key={o.args.layoutPartPath!} onClick={() => { setMenu(null); menu.change ? changeLayout(o.args.layoutPartPath!) : cmd.run("insertSlide", o.args); }}>{o.label}</button>
          ))}
        </Popup>
      )}
      {menu?.kind === "shapes" && (
        <Popup x={menu.x} y={menu.y} onClose={() => setMenu(null)}>
          <div className="sl-shape-grid">
            {SHAPES.map(([prst, label, icon]) => (
              <button key={prst} title={label} aria-label={label} onClick={() => insertShape(prst)}>{icon}</button>
            ))}
          </div>
        </Popup>
      )}
      {menu?.kind === "table" && (
        <Popup x={menu.x} y={menu.y} onClose={() => setMenu(null)}>
          <TablePicker onPick={insertTable} />
        </Popup>
      )}
      {menu?.kind === "palette" && (
        <Popup x={menu.x} y={menu.y} onClose={() => setMenu(null)}>
          <div className="sl-palette">
            {menu.target !== "font" && <button className="sl-palette-none" onClick={() => pickColor(menu.target, null)}>None</button>}
            {PALETTE.map((c) => (
              <button key={c} className="sl-palette-swatch" style={{ background: c }} aria-label={c} onPointerDown={(e) => e.preventDefault()} onClick={() => pickColor(menu.target, c)} />
            ))}
          </div>
        </Popup>
      )}
      {notesOpen && curSlide && (
        <NotesDialog
          slide={slideNo}
          initial={curSlide.notes ?? ""}
          onClose={() => setNotesOpen(false)}
          onSave={(text) => {
            setNotesOpen(false);
            void withHandle("Speaker notes", (h, id) => h.setSlideNotes(id, text));
          }}
        />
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
    </>
  );

  // ---- phone ----------------------------------------------------------------------

  if (isPhone) {
    const isText = target?.kind === "text";
    const toolbar = !api ? null : isText ? (
      <>
        <PhoneButton icon="bold" label="Bold" active={cmd.active("bold")} onClick={() => cmd.run("bold", null)} />
        <PhoneButton icon="italic" label="Italic" active={cmd.active("italic")} onClick={() => cmd.run("italic", null)} />
        <PhoneButton icon="underline" label="Underline" active={cmd.active("underline")} onClick={() => cmd.run("underline", null)} />
        <PhoneButton icon="shrink" label="Smaller" onClick={() => cmd.run("fontSizeStep", { direction: "decrease" })} />
        <PhoneButton icon="grow" label="Bigger" onClick={() => cmd.run("fontSizeStep", { direction: "increase" })} />
        <PhoneButton icon={<Icon name="fontColor" size={22} swatch={cmd.state("textColor").value ?? "#c00000"} />} label="Color" onClick={() => setMenu(bottomMenu("palette", { target: "font" }))} />
      </>
    ) : hasShape ? (
      <>
        <PhoneButton icon="close" label="Deselect" onClick={() => api.clearSelection()} />
        <PhoneButton icon="fill" label="Fill" disabled={!canShape && !shapeOn} onClick={() => setMenu(bottomMenu("palette", { target: "fill" }))} />
        <PhoneButton icon="outline" label="Outline" disabled={!canShape && !cmd.on("shapeStrokeColor")} onClick={() => setMenu(bottomMenu("palette", { target: "outline" }))} />
        <PhoneButton icon="duplicate" label="Copy" disabled={!cmd.on("copy")} onClick={() => cmd.run("copy", null)} />
        <PhoneButton icon="delete" label="Delete" disabled={!canShape && !cmd.on("deleteObject")} onClick={deleteShape} />
      </>
    ) : (
      <>
        <PhoneButton icon="newSlide" label="New slide" disabled={!cmd.on("insertSlide")} onClick={() => cmd.run("insertSlide", {})} />
        <PhoneButton icon="textBox" label="Text box" onClick={() => void insertTextBox()} />
        <PhoneButton icon="shapes" label="Shape" onClick={() => setMenu(bottomMenu("shapes"))} />
        <PhoneButton icon="picture" label="Picture" onClick={() => void insertPicture()} />
        <PhoneButton icon="table" label="Table" onClick={() => setMenu(bottomMenu("table"))} />
        <PhoneButton icon="paste" label="Paste" disabled={!cmd.on("paste")} onClick={() => cmd.run("paste", null)} />
      </>
    );
    const tabs = !api ? undefined : [
      {
        id: "home",
        label: "Home",
        content: (
          <>
            <PhoneGroup title="Font">
              <div className="sl-phone-fontrow">
                {fontSelect("sl-phone-select")}
                <PhoneIconBtn icon="minus" label="Smaller" disabled={!cmd.on("fontSizeStep")} onClick={() => cmd.run("fontSizeStep", { direction: "decrease" })} />
                <span className="sl-phone-size">{sizeState.value ?? ""}</span>
                <PhoneIconBtn icon="plus" label="Bigger" disabled={!cmd.on("fontSizeStep")} onClick={() => cmd.run("fontSizeStep", { direction: "increase" })} />
              </div>
              <PhoneIconRow>
                <PhoneIconBtn icon="bold" label="Bold" active={cmd.active("bold")} disabled={!textOn} onClick={() => cmd.run("bold", null)} />
                <PhoneIconBtn icon="italic" label="Italic" active={cmd.active("italic")} disabled={!textOn} onClick={() => cmd.run("italic", null)} />
                <PhoneIconBtn icon="underline" label="Underline" active={cmd.active("underline")} disabled={!textOn} onClick={() => cmd.run("underline", null)} />
                <PhoneIconBtn icon="strike" label="Strikethrough" active={cmd.active("strikethrough")} disabled={!textOn} onClick={() => cmd.run("strikethrough", null)} />
                <PhoneIconBtn icon={<Icon name="fontColor" size={22} swatch={cmd.state("textColor").value ?? "#c00000"} />} label="Font color" disabled={!cmd.on("textColor")} onClick={() => setMenu(bottomMenu("palette", { target: "font" }))} />
              </PhoneIconRow>
            </PhoneGroup>
            <PhoneGroup title="Paragraph">
              <PhoneIconRow>
                {(["l", "ctr", "r", "just"] as const).map((a) => (
                  <PhoneIconBtn key={a} icon={ALIGN_ICON[a]} label={ALIGN[a][1]} active={cmd.state("alignment").value === a} disabled={!cmd.on("alignment")} onClick={() => cmd.run("alignment", { value: a })} />
                ))}
              </PhoneIconRow>
            </PhoneGroup>
            <PhoneGroup title="Shape">
              <PhoneCmd icon="fill" label="Shape fill" disabled={!canShape && !shapeOn} onClick={() => setMenu(bottomMenu("palette", { target: "fill" }))} />
              <PhoneCmd icon="outline" label="Shape outline" disabled={!canShape && !cmd.on("shapeStrokeColor")} onClick={() => setMenu(bottomMenu("palette", { target: "outline" }))} />
              <PhoneCmd icon="bringFront" label="Bring to front" disabled={!canShape && !cmd.on("zOrder")} onClick={() => arrange("front")} />
              <PhoneCmd icon="sendBack" label="Send to back" disabled={!canShape && !cmd.on("zOrder")} onClick={() => arrange("back")} />
              <PhoneCmd icon="cut" label="Cut" disabled={!cmd.on("cut")} onClick={() => cmd.run("cut", null)} />
              <PhoneCmd icon="duplicate" label="Copy" disabled={!cmd.on("copy")} onClick={() => cmd.run("copy", null)} />
              <PhoneCmd icon="paste" label="Paste" disabled={!cmd.on("paste")} onClick={() => cmd.run("paste", null)} />
              <PhoneCmd icon="delete" label="Delete" disabled={!canShape && !cmd.on("deleteObject")} onClick={deleteShape} />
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
              <PhoneCmd icon="newSlide" label="New slide" disabled={!cmd.on("insertSlide")} onClick={() => cmd.run("insertSlide", {})} />
              <PhoneCmd icon="textBox" label="Text box" onClick={() => void insertTextBox()} />
              <PhoneCmd icon="picture" label="Picture" onClick={() => void insertPicture()} />
              <PhoneCmd icon="table" label="Table" onClick={() => setMenu(bottomMenu("table"))} />
            </PhoneGroup>
            <PhoneGroup title="Shapes">
              <PhoneGrid>
                {SHAPES.map(([prst, label, icon]) => (
                  <PhoneButton key={prst} icon={icon} label={label} onClick={() => insertShape(prst)} />
                ))}
              </PhoneGrid>
            </PhoneGroup>
            <PhoneGroup title="Table">
              <PhoneCmd icon="bringFront" label="Insert row above" disabled={!cmd.on("tableInsert")} onClick={() => cmd.run("tableInsert", { kind: "row", position: "before" })} />
              <PhoneCmd icon="sendBack" label="Insert row below" disabled={!cmd.on("tableInsert")} onClick={() => cmd.run("tableInsert", { kind: "row", position: "after" })} />
              <PhoneCmd icon="insertColumn" label="Insert column left" disabled={!cmd.on("tableInsert")} onClick={() => cmd.run("tableInsert", { kind: "column", position: "before" })} />
              <PhoneCmd icon="insertColumn" label="Insert column right" disabled={!cmd.on("tableInsert")} onClick={() => cmd.run("tableInsert", { kind: "column", position: "after" })} />
              <PhoneCmd icon="close" label="Delete row" disabled={!cmd.on("tableDelete")} onClick={() => cmd.run("tableDelete", { kind: "row" })} />
              <PhoneCmd icon="close" label="Delete column" disabled={!cmd.on("tableDelete")} onClick={() => cmd.run("tableDelete", { kind: "column" })} />
            </PhoneGroup>
            <PhoneGroup title="New slide with layout">
              {layoutOptions.filter((o) => o.args.layoutPartPath).map((o) => (
                <PhoneCmd key={o.args.layoutPartPath!} icon="layout" label={o.label} onClick={() => cmd.run("insertSlide", o.args)} />
              ))}
            </PhoneGroup>
          </>
        ),
      },
      {
        id: "slides",
        label: "Slides",
        content: (
          <>
            <PhoneGroup>
              <PhoneCmd icon="notes" label="Speaker notes" detail={curSlide?.notes ? "Has notes" : "None"} onClick={() => setNotesOpen(true)} />
              <PhoneCmd icon="duplicate" label="Duplicate slide" disabled={!cmd.on("duplicateSlide")} onClick={() => cmd.run("duplicateSlide", null)} />
              <PhoneCmd icon="arrowUp" label="Move slide earlier" disabled={slideNo <= 1} onClick={() => moveSlide(-1)} />
              <PhoneCmd icon="arrowDown" label="Move slide later" disabled={slideNo >= slideCount} onClick={() => moveSlide(1)} />
              <PhoneCmd icon="hideSlide" label={curHidden ? "Unhide slide" : "Hide slide"} disabled={busy} onClick={toggleHidden} />
              <PhoneCmd icon="delete" label="Delete slide" disabled={!cmd.on("deleteSlide")} onClick={() => cmd.run("deleteSlide", null)} />
            </PhoneGroup>
            <PhoneGroup title="Change layout">
              {layoutOptions.filter((o) => o.args.layoutPartPath).map((o) => (
                <PhoneCmd key={o.args.layoutPartPath!} icon="layout" label={o.label} onClick={() => changeLayout(o.args.layoutPartPath!)} />
              ))}
            </PhoneGroup>
          </>
        ),
      },
      {
        id: "show",
        label: "Slide Show",
        content: (
          <PhoneGroup>
            <PhoneCmd icon="present" label="From beginning" onClick={() => void present(true)} />
            <PhoneCmd icon="presentCurrent" label="From current slide" onClick={() => void present(false)} />
          </PhoneGroup>
        ),
      },
    ];
    return (
      <>
        <PhoneShell
          appName="Slides"
          appIcon="S"
          docName={opened ? file.name : undefined}
          dirty={dirty}
          menu={[
            { icon: "new", label: "New", onClick: newPresentation },
            { icon: "open", label: "Open", onClick: open },
            { icon: "save", label: "Save", onClick: () => void save(), disabled: !api },
            { icon: "saveAs", label: "Save As", onClick: () => void save(true), disabled: !api },
            { icon: "present", label: "Present", onClick: () => void present(true), disabled: !api },
          ]}
          actions={api && (
            <>
              <button className="os-phone-iconbtn" aria-label="Undo" disabled={!cmd.on("undo")} onClick={() => cmd.run("undo", null)}><Icon name="undo" size={22} /></button>
              <button className="os-phone-iconbtn" aria-label="Redo" disabled={!cmd.on("redo")} onClick={() => cmd.run("redo", null)}><Icon name="redo" size={22} /></button>
              <button className="os-phone-iconbtn" aria-label="Present" onClick={() => void present(false)}><Icon name="present" size={22} /></button>
            </>
          )}
          tabs={tabs}
          toolbar={toolbar}
          bottomStrip={api && (
            <div className="sl-phone-slidebar">
              <button className="os-phone-iconbtn" aria-label="Previous slide" disabled={slideNo <= 1} onClick={() => void api.goToSlide(slideNo - 1)}><Icon name="chevronLeft" size={20} /></button>
              <span>Slide {slideNo} of {slideCount}{curHidden ? " (hidden)" : ""}</span>
              <button className="os-phone-iconbtn" aria-label="Next slide" disabled={slideNo >= slideCount} onClick={() => void api.goToSlide(slideNo + 1)}><Icon name="chevronRight" size={20} /></button>
            </div>
          )}
        >
          {errorBar}
          {welcome}
          {editor}
        </PhoneShell>
        {overlays}
      </>
    );
  }

  return (
    <>
      <AppShell
        appName="Slides"
        appIcon="S"
        docName={opened ? file.name : undefined}
        dirty={dirty}
        saveState={file.path ? "Saved to this PC" : opened ? "Not saved yet" : undefined}
        quickAccess={[
          { icon: "save", label: "Save (Ctrl+S)", onClick: () => void save(), disabled: !api },
          { icon: "undo", label: "Undo (Ctrl+Z)", onClick: () => cmd.run("undo", null), disabled: !cmd.on("undo") },
          { icon: "redo", label: "Redo (Ctrl+Y)", onClick: () => cmd.run("redo", null), disabled: !cmd.on("redo") },
          { icon: "present", label: "Start From Beginning (F5)", onClick: () => void present(true), disabled: !cmd.on("slideshow") },
        ]}
        commands={commands}
        statusRight={api && (
          <>
            <button className={"os-statusbtn" + (showNotes ? " on" : "")} title="Show or hide speaker notes" onClick={() => setShowNotes((n) => !n)}><Icon name="notes" size={14} /> Notes</button>
            <button className="os-statusbtn on" title="Normal view" aria-label="Normal view"><Icon name="normalView" size={14} /></button>
            <button className="os-statusbtn" title="Slide Show (Shift+F5)" aria-label="Slide show" onClick={() => void present(false)}><Icon name="present" size={14} /></button>
          </>
        )}
        zoom={api ? { value: zoomValue, min: 0.1, max: 5, onChange: (z) => cmd.run("zoom", { scale: Math.max(0.1, Math.min(5, z)) }), onFit: () => cmd.run("zoom", { scale: "fit" }) } : undefined}
        ribbon={ribbon}
        status={api ? <>
          <span>Slide {slideNo} of {slideCount}{curHidden ? " (hidden)" : ""}</span>
          {file.hasVba && <span title="Macros are kept when you save; running them comes in a later version">Contains macros (kept, not run yet)</span>}
          {busy && <span>Working…</span>}
        </> : <span>{opened ? "Opening…" : "Ready"}</span>}
      >
        <div className="sl-center" style={{ flexDirection: "column" }}>
          {errorBar}
          {welcome}
          {editor}
        </div>
      </AppShell>
      {overlays}
    </>
  );
}

function hiddenOf(doc: PptxDocument): Set<string> {
  return new Set(doc.slides.filter((s) => doc.slideXml(s.part).getAttribute("show") === "0").map((s) => s.part.replace(/^\//, "")));
}

function rectToBox(r: { x: number; y: number; width: number; height: number }) {
  return { x: r.x, y: r.y, w: r.width, h: r.height };
}

function Popup({ x, y, onClose, children }: { x: number; y: number; onClose: () => void; children: React.ReactNode }) {
  useEffect(() => {
    const close = (e: PointerEvent) => !(e.target as HTMLElement).closest(".sl-menu") && onClose();
    const esc = (e: KeyboardEvent) => e.key === "Escape" && onClose();
    const t = setTimeout(() => window.addEventListener("pointerdown", close));
    window.addEventListener("keydown", esc);
    return () => {
      clearTimeout(t);
      window.removeEventListener("pointerdown", close);
      window.removeEventListener("keydown", esc);
    };
  }, [onClose]);
  return <div className="sl-menu" style={{ left: x, top: y }}>{children}</div>;
}

function TablePicker({ onPick }: { onPick: (rows: number, cols: number) => void }) {
  const [hover, setHover] = useState({ r: 3, c: 3 });
  return (
    <div className="sl-tablepick">
      <div className="sl-menu-title">Insert table: {hover.r} × {hover.c}</div>
      <div className="sl-tablepick-grid">
        {Array.from({ length: 8 }, (_, r) =>
          Array.from({ length: 8 }, (_, c) => (
            <button
              key={`${r}-${c}`}
              aria-label={`${r + 1} by ${c + 1} table`}
              className={r < hover.r && c < hover.c ? "on" : ""}
              onPointerEnter={() => setHover({ r: r + 1, c: c + 1 })}
              onClick={() => onPick(r + 1, c + 1)}
            />
          )),
        )}
      </div>
    </div>
  );
}

function NotesDialog({ slide, initial, onClose, onSave }: { slide: number; initial: string; onClose: () => void; onSave: (text: string) => void }) {
  const [text, setText] = useState(initial);
  return (
    <Dialog
      title={`Speaker notes, slide ${slide}`}
      onClose={onClose}
      actions={[
        { label: "Save", primary: true, onClick: () => onSave(text) },
        { label: "Cancel", onClick: onClose },
      ]}
    >
      <textarea className="sl-notes-edit" value={text} autoFocus onChange={(e) => setText(e.target.value)} placeholder="Add notes for this slide" />
    </Dialog>
  );
}

async function imageSize(data: Uint8Array, type: string): Promise<{ w: number; h: number }> {
  const url = URL.createObjectURL(new Blob([data as BlobPart], { type }));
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
