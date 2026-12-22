import { useCallback, useEffect, useMemo, useReducer, useRef, useState } from "react";
import {
  AppShell, Ribbon, RibbonGroup, RibbonButton, Dialog, openFile, saveFile, readPath, isTauri, baseName,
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
const ALIGN = { l: ["⯇≡", "Align left"], ctr: ["≡", "Center"], r: ["≡⯈", "Align right"], just: ["☰", "Justify"] } as const;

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

  const below = (e: React.MouseEvent) => {
    const r = (e.currentTarget as HTMLElement).getBoundingClientRect();
    return { x: Math.min(r.left, window.innerWidth - 240), y: r.bottom };
  };
  const bottomMenu = (kind: "shapes" | "table" | "layout" | "palette", extra: object = {}): Menu =>
    ({ kind, x: 8, y: Math.max(60, window.innerHeight - 380), ...extra }) as Menu;

  // ---- desktop ribbon -----------------------------------------------------------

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
                <RibbonButton label="Paste" icon="📋" large disabled={!cmd.on("paste")} onClick={() => cmd.run("paste", null)} />
                <RibbonButton label="Cut" icon="✂" disabled={!cmd.on("cut")} onClick={() => cmd.run("cut", null)} />
                <RibbonButton label="Copy" icon="⧉" disabled={!cmd.on("copy")} onClick={() => cmd.run("copy", null)} />
              </RibbonGroup>
              <RibbonGroup label="Slides">
                <RibbonButton label="New Slide" icon="＋" large disabled={!cmd.on("insertSlide")} onClick={() => cmd.run("insertSlide", {})} title="Ctrl+M" />
                <RibbonButton label="New with Layout ▾" disabled={!cmd.on("insertSlide")} onClick={(e) => setMenu({ kind: "layout", ...below(e) })} />
                <RibbonButton label="Change Layout ▾" disabled={!api} onClick={(e) => setMenu({ kind: "layout", change: true, ...below(e) })} />
                <RibbonButton label="Duplicate" icon="⧉" disabled={!cmd.on("duplicateSlide")} onClick={() => cmd.run("duplicateSlide", null)} />
                <RibbonButton label="Delete" icon="🗑" disabled={!cmd.on("deleteSlide")} onClick={() => cmd.run("deleteSlide", null)} />
              </RibbonGroup>
              <RibbonGroup label="Font">
                {fontSelect("os-select", { width: 150 })}
                {sizeSelect("os-select", { width: 60 })}
                <RibbonButton label="Grow" icon="A⁺" iconOnly disabled={!cmd.on("fontSizeStep")} onClick={() => cmd.run("fontSizeStep", { direction: "increase" })} title="Increase font size" />
                <RibbonButton label="Shrink" icon="A⁻" iconOnly disabled={!cmd.on("fontSizeStep")} onClick={() => cmd.run("fontSizeStep", { direction: "decrease" })} title="Decrease font size" />
                <div style={{ flexBasis: "100%", height: 0 }} />
                <RibbonButton label="Bold" icon={<b>B</b>} iconOnly pressed={cmd.active("bold")} disabled={!textOn} onClick={() => cmd.run("bold", null)} title="Bold (Ctrl+B)" />
                <RibbonButton label="Italic" icon={<i>I</i>} iconOnly pressed={cmd.active("italic")} disabled={!textOn} onClick={() => cmd.run("italic", null)} title="Italic (Ctrl+I)" />
                <RibbonButton label="Underline" icon={<u>U</u>} iconOnly pressed={cmd.active("underline")} disabled={!textOn} onClick={() => cmd.run("underline", null)} title="Underline (Ctrl+U)" />
                <RibbonButton label="Strikethrough" icon={<s>S</s>} iconOnly pressed={cmd.active("strikethrough")} disabled={!textOn} onClick={() => cmd.run("strikethrough", null)} />
                <RibbonButton label="Font Color" icon={<span style={{ borderBottom: `3px solid ${cmd.state("textColor").value ?? "#c00000"}` }}>A</span>} iconOnly disabled={!cmd.on("textColor")} onClick={(e) => setMenu({ kind: "palette", target: "font", ...below(e) })} />
              </RibbonGroup>
              <RibbonGroup label="Paragraph">
                {(["l", "ctr", "r", "just"] as const).map((a) => (
                  <RibbonButton key={a} label={ALIGN[a][1]} icon={ALIGN[a][0]} iconOnly pressed={cmd.state("alignment").value === a} disabled={!cmd.on("alignment")} onClick={() => cmd.run("alignment", { value: a })} />
                ))}
              </RibbonGroup>
              <RibbonGroup label="Drawing">
                <RibbonButton label="Shapes ▾" icon="◇" large disabled={!api} onClick={(e) => setMenu({ kind: "shapes", ...below(e) })} />
                <RibbonButton label="Fill ▾" icon="🪣" disabled={!canShape && !shapeOn} onClick={(e) => setMenu({ kind: "palette", target: "fill", ...below(e) })} />
                <RibbonButton label="Outline ▾" icon="▢" disabled={!canShape && !cmd.on("shapeStrokeColor")} onClick={(e) => setMenu({ kind: "palette", target: "outline", ...below(e) })} />
              </RibbonGroup>
              <RibbonGroup label="Arrange">
                <RibbonButton label="Bring to Front" disabled={!canShape && !cmd.on("zOrder")} onClick={() => arrange("front")} />
                <RibbonButton label="Send to Back" disabled={!canShape && !cmd.on("zOrder")} onClick={() => arrange("back")} />
                <RibbonButton label="Forward" disabled={!canShape && !cmd.on("zOrder")} onClick={() => arrange("forward")} />
                <RibbonButton label="Backward" disabled={!canShape && !cmd.on("zOrder")} onClick={() => arrange("backward")} />
                <RibbonButton label="Delete" icon="🗑" disabled={!canShape && !cmd.on("deleteObject")} onClick={deleteShape} />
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
                <RibbonButton label="New Slide" icon="＋" large disabled={!cmd.on("insertSlide")} onClick={() => cmd.run("insertSlide", {})} />
              </RibbonGroup>
              <RibbonGroup label="Tables">
                <RibbonButton label="Table ▾" icon="▦" large disabled={!api} onClick={(e) => setMenu({ kind: "table", ...below(e) })} />
                <RibbonButton label="Row Above" disabled={!cmd.on("tableInsert")} onClick={() => cmd.run("tableInsert", { kind: "row", position: "before" })} />
                <RibbonButton label="Row Below" disabled={!cmd.on("tableInsert")} onClick={() => cmd.run("tableInsert", { kind: "row", position: "after" })} />
                <RibbonButton label="Column Left" disabled={!cmd.on("tableInsert")} onClick={() => cmd.run("tableInsert", { kind: "column", position: "before" })} />
                <RibbonButton label="Column Right" disabled={!cmd.on("tableInsert")} onClick={() => cmd.run("tableInsert", { kind: "column", position: "after" })} />
                <RibbonButton label="Delete Row" disabled={!cmd.on("tableDelete")} onClick={() => cmd.run("tableDelete", { kind: "row" })} />
                <RibbonButton label="Delete Column" disabled={!cmd.on("tableDelete")} onClick={() => cmd.run("tableDelete", { kind: "column" })} />
              </RibbonGroup>
              <RibbonGroup label="Images">
                <RibbonButton label="Pictures" icon="🖼" large disabled={!api} onClick={() => void insertPicture()} />
              </RibbonGroup>
              <RibbonGroup label="Illustrations">
                {SHAPES.slice(0, 8).map(([prst, label, icon]) => (
                  <RibbonButton key={prst} label={label} icon={icon} iconOnly disabled={!api} onClick={() => insertShape(prst)} />
                ))}
              </RibbonGroup>
              <RibbonGroup label="Text">
                <RibbonButton label="Text Box" icon="🅰" large disabled={!api} onClick={() => void insertTextBox()} />
                <RibbonButton label="Draw Text Box" icon="⬚" pressed={cmd.state("tool").value === "textBox"} disabled={!cmd.on("tool")} onClick={() => cmd.run("tool", { value: "textBox" })} title="Drag on the slide to draw a text box" />
              </RibbonGroup>
            </>
          ),
        },
        {
          id: "show",
          label: "Slide Show",
          content: (
            <RibbonGroup label="Start Slide Show">
              <RibbonButton label="From Beginning" icon="▶" large disabled={!cmd.on("slideshow")} onClick={() => void present(true)} title="F5" />
              <RibbonButton label="From Current Slide" icon="⏵" large disabled={!cmd.on("slideshow")} onClick={() => void present(false)} title="Shift+F5" />
              <RibbonButton label={curHidden ? "Unhide Slide" : "Hide Slide"} icon="◌" large disabled={!api || busy} onClick={toggleHidden} />
            </RibbonGroup>
          ),
        },
        {
          id: "view",
          label: "View",
          content: (
            <RibbonGroup label="Zoom">
              <RibbonButton label="Fit to Window" icon="⤢" large pressed={zoomState.value === "fit"} disabled={!cmd.on("zoom")} onClick={() => cmd.run("zoom", { scale: "fit" })} />
              {[50, 75, 100, 150].map((z) => (
                <RibbonButton key={z} label={`${z}%`} pressed={zoomState.value === z / 100} disabled={!cmd.on("zoom")} onClick={() => cmd.run("zoom", { scale: z / 100 })} />
              ))}
            </RibbonGroup>
          ),
        },
      ]}
    />
  );

  // ---- the editor ---------------------------------------------------------------

  const editor = opened && (
    <div className={"sl-engine" + (isPhone ? " sl-engine-phone" : "")}>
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
        <Popup x={0} y={32} onClose={() => setMenu(null)}>
          <button onClick={() => { setMenu(null); newPresentation(); }}>New (Ctrl+N)</button>
          <button onClick={() => { setMenu(null); open(); }}>Open… (Ctrl+O)</button>
          <hr />
          <button disabled={!api} onClick={() => { setMenu(null); void save(); }}>Save (Ctrl+S)</button>
          <button disabled={!api} onClick={() => { setMenu(null); void save(true); }}>Save As… (F12)</button>
        </Popup>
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
        <PhoneButton icon={<b>B</b>} label="Bold" active={cmd.active("bold")} onClick={() => cmd.run("bold", null)} />
        <PhoneButton icon={<i>I</i>} label="Italic" active={cmd.active("italic")} onClick={() => cmd.run("italic", null)} />
        <PhoneButton icon={<u>U</u>} label="Underline" active={cmd.active("underline")} onClick={() => cmd.run("underline", null)} />
        <PhoneButton icon="A⁻" label="Smaller" onClick={() => cmd.run("fontSizeStep", { direction: "decrease" })} />
        <PhoneButton icon="A⁺" label="Bigger" onClick={() => cmd.run("fontSizeStep", { direction: "increase" })} />
        <PhoneButton icon={<span style={{ color: cmd.state("textColor").value ?? "#c00000" }}>A</span>} label="Color" onClick={() => setMenu(bottomMenu("palette", { target: "font" }))} />
      </>
    ) : hasShape ? (
      <>
        <PhoneButton icon="✕" label="Deselect" onClick={() => api.clearSelection()} />
        <PhoneButton icon="🪣" label="Fill" disabled={!canShape && !shapeOn} onClick={() => setMenu(bottomMenu("palette", { target: "fill" }))} />
        <PhoneButton icon="▢" label="Outline" disabled={!canShape && !cmd.on("shapeStrokeColor")} onClick={() => setMenu(bottomMenu("palette", { target: "outline" }))} />
        <PhoneButton icon="⧉" label="Copy" disabled={!cmd.on("copy")} onClick={() => cmd.run("copy", null)} />
        <PhoneButton icon="🗑" label="Delete" disabled={!canShape && !cmd.on("deleteObject")} onClick={deleteShape} />
      </>
    ) : (
      <>
        <PhoneButton icon="＋" label="New slide" disabled={!cmd.on("insertSlide")} onClick={() => cmd.run("insertSlide", {})} />
        <PhoneButton icon="🅰" label="Text box" onClick={() => void insertTextBox()} />
        <PhoneButton icon="◇" label="Shape" onClick={() => setMenu(bottomMenu("shapes"))} />
        <PhoneButton icon="🖼" label="Picture" onClick={() => void insertPicture()} />
        <PhoneButton icon="▦" label="Table" onClick={() => setMenu(bottomMenu("table"))} />
        <PhoneButton icon="📋" label="Paste" disabled={!cmd.on("paste")} onClick={() => cmd.run("paste", null)} />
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
                <PhoneIconBtn icon="−" label="Smaller" disabled={!cmd.on("fontSizeStep")} onClick={() => cmd.run("fontSizeStep", { direction: "decrease" })} />
                <span className="sl-phone-size">{sizeState.value ?? ""}</span>
                <PhoneIconBtn icon="+" label="Bigger" disabled={!cmd.on("fontSizeStep")} onClick={() => cmd.run("fontSizeStep", { direction: "increase" })} />
              </div>
              <PhoneIconRow>
                <PhoneIconBtn icon={<b>B</b>} label="Bold" active={cmd.active("bold")} disabled={!textOn} onClick={() => cmd.run("bold", null)} />
                <PhoneIconBtn icon={<i>I</i>} label="Italic" active={cmd.active("italic")} disabled={!textOn} onClick={() => cmd.run("italic", null)} />
                <PhoneIconBtn icon={<u>U</u>} label="Underline" active={cmd.active("underline")} disabled={!textOn} onClick={() => cmd.run("underline", null)} />
                <PhoneIconBtn icon={<s>S</s>} label="Strikethrough" active={cmd.active("strikethrough")} disabled={!textOn} onClick={() => cmd.run("strikethrough", null)} />
                <PhoneIconBtn icon={<span style={{ borderBottom: `3px solid ${cmd.state("textColor").value ?? "#c00000"}` }}>A</span>} label="Font color" disabled={!cmd.on("textColor")} onClick={() => setMenu(bottomMenu("palette", { target: "font" }))} />
              </PhoneIconRow>
            </PhoneGroup>
            <PhoneGroup title="Paragraph">
              <PhoneIconRow>
                {(["l", "ctr", "r", "just"] as const).map((a) => (
                  <PhoneIconBtn key={a} icon={ALIGN[a][0]} label={ALIGN[a][1]} active={cmd.state("alignment").value === a} disabled={!cmd.on("alignment")} onClick={() => cmd.run("alignment", { value: a })} />
                ))}
              </PhoneIconRow>
            </PhoneGroup>
            <PhoneGroup title="Shape">
              <PhoneCmd icon="🪣" label="Shape fill" disabled={!canShape && !shapeOn} onClick={() => setMenu(bottomMenu("palette", { target: "fill" }))} />
              <PhoneCmd icon="▢" label="Shape outline" disabled={!canShape && !cmd.on("shapeStrokeColor")} onClick={() => setMenu(bottomMenu("palette", { target: "outline" }))} />
              <PhoneCmd icon="⤒" label="Bring to front" disabled={!canShape && !cmd.on("zOrder")} onClick={() => arrange("front")} />
              <PhoneCmd icon="⤓" label="Send to back" disabled={!canShape && !cmd.on("zOrder")} onClick={() => arrange("back")} />
              <PhoneCmd icon="✂" label="Cut" disabled={!cmd.on("cut")} onClick={() => cmd.run("cut", null)} />
              <PhoneCmd icon="⧉" label="Copy" disabled={!cmd.on("copy")} onClick={() => cmd.run("copy", null)} />
              <PhoneCmd icon="📋" label="Paste" disabled={!cmd.on("paste")} onClick={() => cmd.run("paste", null)} />
              <PhoneCmd icon="🗑" label="Delete" disabled={!canShape && !cmd.on("deleteObject")} onClick={deleteShape} />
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
              <PhoneCmd icon="＋" label="New slide" disabled={!cmd.on("insertSlide")} onClick={() => cmd.run("insertSlide", {})} />
              <PhoneCmd icon="🅰" label="Text box" onClick={() => void insertTextBox()} />
              <PhoneCmd icon="🖼" label="Picture" onClick={() => void insertPicture()} />
              <PhoneCmd icon="▦" label="Table" onClick={() => setMenu(bottomMenu("table"))} />
            </PhoneGroup>
            <PhoneGroup title="Shapes">
              <PhoneGrid>
                {SHAPES.map(([prst, label, icon]) => (
                  <PhoneButton key={prst} icon={icon} label={label} onClick={() => insertShape(prst)} />
                ))}
              </PhoneGrid>
            </PhoneGroup>
            <PhoneGroup title="Table">
              <PhoneCmd icon="⤒" label="Insert row above" disabled={!cmd.on("tableInsert")} onClick={() => cmd.run("tableInsert", { kind: "row", position: "before" })} />
              <PhoneCmd icon="⤓" label="Insert row below" disabled={!cmd.on("tableInsert")} onClick={() => cmd.run("tableInsert", { kind: "row", position: "after" })} />
              <PhoneCmd icon="⇤" label="Insert column left" disabled={!cmd.on("tableInsert")} onClick={() => cmd.run("tableInsert", { kind: "column", position: "before" })} />
              <PhoneCmd icon="⇥" label="Insert column right" disabled={!cmd.on("tableInsert")} onClick={() => cmd.run("tableInsert", { kind: "column", position: "after" })} />
              <PhoneCmd icon="✕" label="Delete row" disabled={!cmd.on("tableDelete")} onClick={() => cmd.run("tableDelete", { kind: "row" })} />
              <PhoneCmd icon="✕" label="Delete column" disabled={!cmd.on("tableDelete")} onClick={() => cmd.run("tableDelete", { kind: "column" })} />
            </PhoneGroup>
            <PhoneGroup title="New slide with layout">
              {layoutOptions.filter((o) => o.args.layoutPartPath).map((o) => (
                <PhoneCmd key={o.args.layoutPartPath!} icon="▭" label={o.label} onClick={() => cmd.run("insertSlide", o.args)} />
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
              <PhoneCmd icon="🗒" label="Speaker notes" detail={curSlide?.notes ? "Has notes" : "None"} onClick={() => setNotesOpen(true)} />
              <PhoneCmd icon="⧉" label="Duplicate slide" disabled={!cmd.on("duplicateSlide")} onClick={() => cmd.run("duplicateSlide", null)} />
              <PhoneCmd icon="↑" label="Move slide earlier" disabled={slideNo <= 1} onClick={() => moveSlide(-1)} />
              <PhoneCmd icon="↓" label="Move slide later" disabled={slideNo >= slideCount} onClick={() => moveSlide(1)} />
              <PhoneCmd icon="◌" label={curHidden ? "Unhide slide" : "Hide slide"} disabled={busy} onClick={toggleHidden} />
              <PhoneCmd icon="🗑" label="Delete slide" disabled={!cmd.on("deleteSlide")} onClick={() => cmd.run("deleteSlide", null)} />
            </PhoneGroup>
            <PhoneGroup title="Change layout">
              {layoutOptions.filter((o) => o.args.layoutPartPath).map((o) => (
                <PhoneCmd key={o.args.layoutPartPath!} icon="▭" label={o.label} onClick={() => changeLayout(o.args.layoutPartPath!)} />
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
            <PhoneCmd icon="▶" label="From beginning" onClick={() => void present(true)} />
            <PhoneCmd icon="⏵" label="From current slide" onClick={() => void present(false)} />
          </PhoneGroup>
        ),
      },
    ];
    return (
      <>
        <PhoneShell
          appName="Slides"
          docName={opened ? file.name : undefined}
          dirty={dirty}
          menu={[
            { icon: "📄", label: "New", onClick: newPresentation },
            { icon: "📂", label: "Open", onClick: open },
            { icon: "💾", label: "Save", onClick: () => void save(), disabled: !api },
            { icon: "📑", label: "Save As", onClick: () => void save(true), disabled: !api },
            { icon: "▶", label: "Present", onClick: () => void present(true), disabled: !api },
          ]}
          actions={api && (
            <>
              <button className="os-phone-iconbtn" aria-label="Undo" disabled={!cmd.on("undo")} onClick={() => cmd.run("undo", null)}>↶</button>
              <button className="os-phone-iconbtn" aria-label="Redo" disabled={!cmd.on("redo")} onClick={() => cmd.run("redo", null)}>↷</button>
              <button className="os-phone-iconbtn" aria-label="Present" onClick={() => void present(false)}>▶</button>
            </>
          )}
          tabs={tabs}
          toolbar={toolbar}
          bottomStrip={api && (
            <div className="sl-phone-slidebar">
              <button className="os-phone-iconbtn" aria-label="Previous slide" disabled={slideNo <= 1} onClick={() => void api.goToSlide(slideNo - 1)}>‹</button>
              <span>Slide {slideNo} of {slideCount}{curHidden ? " (hidden)" : ""}</span>
              <button className="os-phone-iconbtn" aria-label="Next slide" disabled={slideNo >= slideCount} onClick={() => void api.goToSlide(slideNo + 1)}>›</button>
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
        docName={opened ? file.name : undefined}
        dirty={dirty}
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
