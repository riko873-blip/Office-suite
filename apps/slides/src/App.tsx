import { useCallback, useEffect, useMemo, useReducer, useRef, useState } from "react";
import { createPortal } from "react-dom";
import {
  AppShell, Ribbon, RibbonGroup, RibbonButton, RibbonStack, RibbonRow, DropMenu, ColorGrid, Icon, Dialog, type MenuEntry, type CommandDef, openFile, saveFile, readPath, isTauri, baseName,
  ShortcutsDialog, useIsPhone, PhoneShell, PhoneButton, PhoneCmd, PhoneGroup, PhoneIconRow, PhoneIconBtn, PhoneGrid,
} from "@office/ui";
import { PptxEditor, type PptxAsyncEditorApi, type PptxCommandArgs, type PptxCommandId, type PptxCommandState, type PptxCommandStore } from "@betteroffice/pptx-react";
import type { DeckSnapshot, PptxEditStep } from "@betteroffice/pptx";
import { PptxDocument } from "./model/presentation";
import * as edit from "./model/edit";
import { blankPresentation } from "./model/template";
import { createBridge, transformBytes, toBase64, type EngineView } from "./engine/bridge";
import { SLIDES_SHORTCUTS, slideShowDialog, slideShowKey, nextCase } from "./shortcuts";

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
const ALIGN_KEY = { l: "L", ctr: "E", r: "R", just: "J" } as const;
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
  if (import.meta.env.DEV) (window as any).__slides = { api, view, deck, bridge };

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

  // ---- PowerPoint shortcuts the engine doesn't have ----------------------------

  type Handle = Awaited<ReturnType<PptxAsyncEditorApi["handleAsync"]>>;
  const storyOf = (sid: string) => `story:${sid}:0`;

  const select = async (slideId: string, shape: string, text?: { storyId: string; anchor: number; focus: number }) => {
    const ctx = bridge.context();
    if (!ctx) return false;
    const v = await ctx.read.version();
    if (!v.ok) return false;
    const r = text
      ? await ctx.navigation.selectText({ slideId, shapeId: shape, ...text }, { expectVersion: v.version, focus: true })
      : await ctx.navigation.selectShape({ slideId, shapeId: shape }, { expectVersion: v.version, focus: true });
    return r.ok;
  };

  /** Plain text of a story with one "\n" per paragraph break, matching the engine's offsets. */
  const storyText = (story: { paragraphs: { runs: { text: string }[] }[] }) => story.paragraphs.map((p) => p.runs.map((r) => r.text).join("")).join("\n");

  /** The text range the shortcut acts on: the selected text, or all of a selected object's text. */
  const textRange = async (h: Handle) => {
    if (!target || !("shapeId" in target) || !view?.slideId) return null;
    const storyId = target.kind === "text" ? target.storyId : storyOf(target.shapeId);
    let story;
    try {
      story = await h.story(storyId);
    } catch {
      return null;
    }
    let start = 0, end = storyText(story).length;
    if (target.kind === "text") {
      start = Math.min(target.anchor, target.focus);
      end = Math.max(target.anchor, target.focus);
      if (start === end) {
        // A caret alone acts on the word around it, as PowerPoint does.
        const t = storyText(story);
        while (start > 0 && /[\p{L}\p{N}']/u.test(t[start - 1])) start--;
        while (end < t.length && /[\p{L}\p{N}']/u.test(t[end])) end++;
        if (start === end) return null;
      }
    }
    return { slideId: view.slideId, shapeId: target.shapeId, storyId, start, end, story, editing: target.kind === "text" };
  };

  const baselineToggle = (pct: number) =>
    void withHandle(pct > 0 ? "Superscript" : "Subscript", async (h) => {
      const r = await textRange(h);
      if (!r) return;
      // Off when the text already has this baseline, else on.
      let pos = 0, current = 0;
      for (const p of r.story.paragraphs) {
        for (const run of p.runs) {
          if (pos <= r.start && r.start < pos + Math.max(1, run.text.length)) current = run.style.baselinePct ?? 0;
          pos += run.text.length;
        }
        pos += 1;
      }
      const v = await h.version();
      const res = await h.applyEdits({ expectVersion: v, steps: [{ op: "formatText", target: { kind: "range", slideId: r.slideId, shapeId: r.shapeId, storyId: r.storyId, start: r.start, end: r.end }, patch: { baselinePct: current === pct ? 0 : pct } }] });
      if (!res.ok) throw new Error(res.failure?.message ?? "the text changed");
    });

  const changeCase = () =>
    void withHandle("Change case", async (h) => {
      const r = await textRange(h);
      if (!r) return;
      const text = storyText(r.story);
      const next = nextCase(text.slice(r.start, r.end));
      const v = await h.version();
      // One replace per paragraph, since a replacement stays inside one paragraph.
      const steps: PptxEditStep[] = [];
      let off = 0;
      for (const para of text.split("\n")) {
        const s = Math.max(off, r.start), e = Math.min(off + para.length, r.end);
        if (e > s) steps.push({ op: "replaceText", target: { kind: "range", slideId: r.slideId, shapeId: r.shapeId, storyId: r.storyId, start: s, end: e }, text: next.slice(s - r.start, e - r.start) });
        off += para.length + 1;
      }
      const res = await h.applyEdits({ expectVersion: v, steps: steps.reverse() });
      if (!res.ok) throw new Error(res.failure?.message ?? "the text changed");
      if (r.editing) await select(r.slideId, r.shapeId, { storyId: r.storyId, anchor: r.start, focus: r.end });
    });

  /** Arrow keys nudge the selected object; Ctrl+arrow by a small step. */
  const nudge = (dx: number, dy: number) =>
    void withHandle("Move", async (h, slideId) => {
      if (target?.kind !== "shape") return;
      const snap = await h.snapshot();
      const sh = snap.slides.find((s) => s.id === slideId)?.shapes.find((x) => x.id === target.shapeId);
      if (!sh) return;
      const g = geometryOf(sh);
      const v = await h.version();
      const rect = { x: Math.max(-g.width, g.x + dx), y: Math.max(-g.height, g.y + dy), width: g.width, height: g.height };
      await h.applyEdits({ expectVersion: v, steps: [{ op: "setShapeRect", target: { slideId, shapeId: sh.id }, rect }] });
      await select(slideId, sh.id); // keep the object (not its text) selected for the next nudge
    });

  /** Tab and Shift+Tab walk through the objects on the slide. */
  const cycleShapes = async (dir: 1 | -1) => {
    if (!api || !view?.slideId) return;
    const h = await api.handleAsync();
    const snap = await h.snapshot();
    const shapes = (snap.slides.find((s) => s.id === view.slideId)?.shapes ?? []).filter((x) => !x.hidden);
    if (!shapes.length) return;
    const i = shapes.findIndex((x) => target && "shapeId" in target && x.id === target.shapeId);
    const next = i < 0 ? (dir > 0 ? 0 : shapes.length - 1) : (i + dir + shapes.length) % shapes.length;
    await select(view.slideId, shapes[next].id);
  };

  /** Enter selects all of an object's text, F2 puts the caret at its end. */
  const editText = async (all: boolean) => {
    if (!api || target?.kind !== "shape" || !view?.slideId) return;
    const h = await api.handleAsync();
    try {
      const len = storyText(await h.story(storyOf(target.shapeId))).length;
      await select(view.slideId, target.shapeId, { storyId: storyOf(target.shapeId), anchor: all ? 0 : len, focus: len });
    } catch {
      /* pictures and lines have no text */
    }
  };

  /** Ctrl+D: duplicate the selected object, or the slide when nothing is selected. */
  const duplicate = async () => {
    if (!api) return;
    if (!shapeId || !view?.slideId) return cmd.run("duplicateSlide", null);
    const slideId = view.slideId;
    await withHandle("Duplicate", async (h) => {
      const snap = await h.snapshot();
      const sh = snap.slides.find((s) => s.id === slideId)?.shapes.find((x) => x.id === shapeId);
      if (!sh) return;
      const off = 0.25 * EMU_IN;
      const g = geometryOf(sh);
      const rect = { x: g.x + off, y: g.y + off, width: g.width, height: g.height };
      let id: string | undefined;
      if (sh.kind === "picture" && sh.mediaPartPath) {
        const bytes: Uint8Array = await h.mediaBytes(sh.mediaPartPath);
        const ext = sh.mediaPartPath.split(".").pop()!.toLowerCase();
        id = (await h.addPicture(slideId, { name: sh.name, rect, contentType: IMAGE_TYPES[ext] ?? "image/png", mediaBase64: toBase64(bytes) })).shapeId;
      } else if (sh.kind === "shape") {
        let paragraphs: { runs: { text: string; style: object }[]; alignment: string | null }[] = [];
        try {
          paragraphs = (await h.story(storyOf(sh.id))).paragraphs;
        } catch {
          /* no text */
        }
        const text = storyText({ paragraphs });
        id = sh.textBox || sh.placeholder
          ? (await h.addTextBox(slideId, { name: sh.name, rect, text: text || " ", style: {} })).shapeId
          : (await h.addShape(slideId, { name: sh.name, geometry: sh.geometry, rect, fill: sh.resolvedFillColor ?? undefined, ...(text ? { text } : {}) })).shapeId;
        if (id && text) {
          try {
            const draft = paragraphs.map((p) => ({ alignment: p.alignment, runs: p.runs.map((r) => ({ text: r.text, style: clean(r.style) })) }));
            await h.setStoryParagraphs(storyOf(id), draft as never);
          } catch {
            /* keep the plain text */
          }
        }
        if (id && sh.resolvedOutlineColor) await h.setShapeStroke(slideId, id, { color: sh.resolvedOutlineColor, widthPt: (sh.outline as { widthPt?: number } | null)?.widthPt ?? 1 }).catch(() => {});
      } else {
        throw new Error("only shapes, text boxes and pictures can be duplicated so far");
      }
      if (id) await selectNew(id);
    });
  };

  // ---- find and replace -------------------------------------------------------

  const [finder, setFinder] = useState<FinderState | null>(null);
  const lastFind = useRef({ text: "", matchCase: false });

  const findNext = async (text: string, matchCase: boolean): Promise<boolean> => {
    if (!api || !text) return false;
    lastFind.current = { text, matchCase };
    const h = await api.handleAsync();
    const hits = await h.searchText(text, { caseSensitive: matchCase });
    if (!hits.length) {
      setFinder((f) => f && { ...f, note: `Slides couldn't find "${text}".` });
      return false;
    }
    const slideIdx = slideNo - 1;
    const at = target?.kind === "text" ? { story: target.storyId, pos: Math.min(target.anchor, target.focus) } : null;
    let i = at ? hits.findIndex((m) => m.storyId === at.story && m.start === at.pos) : -1;
    i = i >= 0 ? (i + 1) % hits.length : Math.max(0, hits.findIndex((m) => m.slideIndex >= slideIdx));
    const m = hits[i];
    if (m.slideIndex !== slideIdx) {
      await api.goToSlide(m.slideIndex + 1);
      await new Promise((r) => setTimeout(r, 150));
    }
    await select(m.slideId, m.shapeId, { storyId: m.storyId, anchor: m.start, focus: m.end });
    setFinder((f) => f && { ...f, note: hits.length === 1 ? "1 match" : `Match ${i + 1} of ${hits.length}` });
    return true;
  };

  const replaceOne = async (text: string, by: string, matchCase: boolean) => {
    if (!api) return;
    const h = await api.handleAsync();
    if (target?.kind === "text" && view?.slideId) {
      const start = Math.min(target.anchor, target.focus), end = Math.max(target.anchor, target.focus);
      const hits = await h.searchText(text, { caseSensitive: matchCase });
      if (hits.some((m) => m.storyId === target.storyId && m.start === start && m.end === end)) {
        const v = await h.version();
        const res = await h.applyEdits({ expectVersion: v, steps: [{ op: "replaceText", target: { kind: "range", slideId: view.slideId, shapeId: target.shapeId, storyId: target.storyId, start, end }, text: by }] });
        if (res.ok) {
          setDirty(true);
          await select(view.slideId, target.shapeId, { storyId: target.storyId, anchor: start + by.length, focus: start + by.length });
        }
      }
    }
    await findNext(text, matchCase);
  };

  const replaceAll = async (text: string, by: string, matchCase: boolean) => {
    if (!api || !text) return;
    const h = await api.handleAsync();
    const hits = await h.searchText(text, { caseSensitive: matchCase });
    if (!hits.length) return setFinder((f) => f && { ...f, note: `Slides couldn't find "${text}".` });
    const v = await h.version();
    const steps: PptxEditStep[] = [...hits]
      .sort((a, b) => (a.storyId === b.storyId ? b.start - a.start : a.storyId < b.storyId ? -1 : 1))
      .map((m) => ({ op: "replaceText", target: { kind: "range", slideId: m.slideId, shapeId: m.shapeId, storyId: m.storyId, start: m.start, end: m.end }, text: by }));
    const res = await h.applyEdits({ expectVersion: v, steps });
    if (!res.ok) return setFinder((f) => f && { ...f, note: "Couldn't replace: the slides changed. Try again." });
    api.refresh?.();
    setDirty(true);
    setFinder((f) => f && { ...f, note: `Replaced ${hits.length} ${hits.length === 1 ? "match" : "matches"}.` });
  };

  // ---- print (Ctrl+P): every slide as a page; "Microsoft Print to PDF" makes a PDF ----

  const [printPages, setPrintPages] = useState<string[] | null>(null);
  const print = async () => {
    if (!api || !deck) return;
    setBusy(true);
    try {
      const urls: string[] = [];
      for (const s of deck.slides) {
        if (s.hidden ?? (!!s.sourcePartPath && hiddenParts.has(s.sourcePartPath.replace(/^\//, "")))) continue;
        const png = await (await api.handleAsync()).renderPng({ slide: s.id }, { scale: 2 });
        urls.push(URL.createObjectURL(new Blob([png as BlobPart], { type: "image/png" })));
      }
      setPrintPages(urls);
      await new Promise((r) => setTimeout(r, 300));
      window.print();
    } catch (e) {
      setError(`Couldn't print: ${(e as Error).message}`);
    } finally {
      setBusy(false);
      setTimeout(() => setPrintPages((p) => (p?.forEach((u) => URL.revokeObjectURL(u)), null)), 1000);
    }
  };

  const closeWindow = () => {
    if (!isTauri()) return;
    void import("@tauri-apps/api/window").then(({ getCurrentWindow }) => getCurrentWindow().close());
  };

  const [helpOpen, setHelpOpen] = useState(false);

  // ---- keyboard: app-level shortcuts, ahead of the editor --------------------

  const keyRef = useRef<(e: KeyboardEvent) => void>(() => {});
  keyRef.current = (e: KeyboardEvent) => {
    if (slideShowKey(e)) return;
    if (slideShowDialog()) return; // the engine handles the rest of the slide show keys
    if (confirm) return;
    const ctrl = e.ctrlKey || e.metaKey;
    const shift = e.shiftKey;
    const k = e.key.toLowerCase();
    const code = e.code;
    const stop = () => {
      e.preventDefault();
      e.stopPropagation();
    };
    // The webview's own Ctrl+R (reload), Ctrl+J (downloads) and Ctrl+G must never fire inside the app.
    if (ctrl && !e.altKey && (k === "r" || k === "j" || k === "g")) e.preventDefault();
    // Files and windows: always available.
    if (ctrl && !e.altKey && k === "s") { stop(); void save(shift); return; }
    if (ctrl && k === "o") { stop(); open(); return; }
    if (ctrl && k === "n") { stop(); newPresentation(); return; }
    if (e.key === "F12") { stop(); void save(true); return; }
    if (ctrl && !shift && k === "p") { stop(); void print(); return; }
    if ((ctrl && k === "w") || (ctrl && e.key === "F4")) { stop(); closeWindow(); return; }
    if (e.key === "F1" && !ctrl) { stop(); setHelpOpen(true); return; }
    if (ctrl && !shift && (k === "f" || k === "h")) {
      stop();
      if (api) setFinder((f) => ({ replace: k === "h" || !!f?.replace && k !== "f", text: f?.text ?? lastFind.current.text, with: f?.with ?? "", matchCase: f?.matchCase ?? lastFind.current.matchCase }));
      setTimeout(() => document.querySelector<HTMLInputElement>(".sl-find input")?.select(), 30);
      return;
    }
    if ((e.key === "F3" && !shift) || (e.key === "F4" && shift && !ctrl)) { stop(); if (lastFind.current.text) void findNext(lastFind.current.text, lastFind.current.matchCase); return; }
    if (!api) return;
    if (e.key === "F5" && !ctrl) { stop(); void present(!shift); return; }
    if (ctrl && k === "m") { stop(); cmd.run("insertSlide", {}); return; }

    // Editing keys: only while the slide (not a box of ours, a menu or a dialog) has the keyboard.
    const t = e.target as HTMLElement;
    const inEngine = !!t.closest?.(".sl-engine");
    const typingElsewhere = !inEngine && (t.tagName === "INPUT" || t.tagName === "TEXTAREA" || t.tagName === "SELECT" || t.isContentEditable);
    if (typingElsewhere || menu || notesOpen || helpOpen || document.querySelector(".os-menu, .os-dialog-backdrop")) return;
    const onSlide = inEngine || t === document.body;
    const editing = target?.kind === "text";

    if (ctrl && !e.altKey) {
      const align = ({ l: "l", e: "ctr", r: "r", j: "just" } as const)[k as "l" | "e" | "r" | "j"];
      if (align && !shift) { stop(); if (cmd.on("alignment")) cmd.run("alignment", { value: align }); return; }
      if (code === "BracketRight" || (shift && code === "Period")) { stop(); if (cmd.on("fontSizeStep")) cmd.run("fontSizeStep", { direction: "increase" }); return; }
      if (code === "BracketLeft" || (shift && code === "Comma")) { stop(); if (cmd.on("fontSizeStep")) cmd.run("fontSizeStep", { direction: "decrease" }); return; }
      if (code === "Equal" || code === "NumpadAdd") { stop(); baselineToggle(shift ? 30 : -25); return; }
      if (shift && k === "f") { stop(); document.querySelector<HTMLSelectElement>("[data-box=font]")?.focus(); return; }
      if (shift && k === "p") { stop(); document.querySelector<HTMLSelectElement>("[data-box=size]")?.focus(); return; }
      if (k === "d" && !shift) { stop(); void duplicate(); return; }
      if (shift && (e.key === "ArrowUp" || e.key === "ArrowDown") && !editing) { stop(); moveSlide(e.key === "ArrowUp" ? -1 : 1); return; }
    }
    if (e.key === "F3" && shift) { stop(); changeCase(); return; }
    if (!onSlide || ctrl && !e.key.startsWith("Arrow")) return;

    if (e.key === "Escape") {
      if (editing && view?.slideId) { stop(); void select(view.slideId, target.shapeId); }
      else if (target?.kind === "shape") { stop(); api.clearSelection(); }
      return;
    }
    if (editing) return; // the rest are typing keys inside a text box
    if (e.key === "Tab") { stop(); void cycleShapes(shift ? -1 : 1); return; }
    if (target?.kind === "shape") {
      if (e.key === "Enter" || e.key === "F2") { stop(); void editText(e.key === "Enter"); return; }
      const step = ctrl ? 12700 : 76200; // 1 point, or PowerPoint's 1/12 inch grid step
      const d = ({ ArrowLeft: [-step, 0], ArrowRight: [step, 0], ArrowUp: [0, -step], ArrowDown: [0, step] } as Record<string, [number, number]>)[e.key];
      if (d) { stop(); nudge(d[0], d[1]); return; }
    }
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
    <select className={className} style={style} data-box="font" title="Font (Ctrl+Shift+F)" disabled={!cmd.on("fontFamily")} value={fontState.value ?? ""} onChange={(e) => cmd.run("fontFamily", { family: e.target.value })}>
      {fontState.value == null && <option value="">(mixed)</option>}
      {(fontState.options ?? []).map((o) => (
        <option key={o.label} value={o.args.family}>{o.label}</option>
      ))}
      {fontState.value && !(fontState.options ?? []).some((o) => o.args.family === fontState.value) && <option value={fontState.value}>{fontState.value}</option>}
    </select>
  );
  const sizeSelect = (className: string, style?: React.CSSProperties) => (
    <select className={className} style={style} data-box="size" title="Font Size (Ctrl+Shift+P)" disabled={!cmd.on("fontSize")} value={sizeState.value ?? ""} onChange={(e) => cmd.run("fontSize", { points: Number(e.target.value) })}>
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
    { label: "New Slide", shortcut: "Ctrl+M", icon: "newSlide", keywords: "add insert", run: () => cmd.run("insertSlide", {}) },
    { label: "Duplicate Slide", shortcut: "Ctrl+D", icon: "duplicate", keywords: "copy", run: () => cmd.run("duplicateSlide", null) },
    { label: "Delete Slide", icon: "delete", keywords: "remove", run: () => cmd.run("deleteSlide", null) },
    { label: curHidden ? "Unhide Slide" : "Hide Slide", icon: "hideSlide", run: toggleHidden },
    { label: "Insert Picture", icon: "picture", keywords: "image photo", run: () => void insertPicture() },
    { label: "Insert Table", icon: "table", keywords: "grid", run: () => insertTable(3, 3) },
    { label: "Insert Text Box", icon: "textBox", keywords: "text", run: () => void insertTextBox() },
    ...SHAPES.map(([prst, label]) => ({ label: `Insert ${label}`, icon: "shapes", keywords: "shape", run: () => insertShape(prst) })),
    { label: "Start Slide Show From Beginning", shortcut: "F5", icon: "present", keywords: "present play", run: () => void present(true) },
    { label: "Start Slide Show From Current Slide", shortcut: "Shift+F5", icon: "presentCurrent", keywords: "present play", run: () => void present(false) },
    { label: "Speaker Notes", icon: "notes", keywords: "show hide", run: () => setShowNotes((n) => !n) },
    { label: "Fit to Window", icon: "fit", keywords: "zoom", run: () => cmd.run("zoom", { scale: "fit" }) },
    { label: "Save", shortcut: "Ctrl+S", icon: "save", run: () => void save() },
    { label: "Save As", shortcut: "F12", icon: "saveAs", run: () => void save(true) },
    { label: "Open", shortcut: "Ctrl+O", icon: "open", run: open },
    { label: "Find", shortcut: "Ctrl+F", icon: "find", run: () => setFinder({ replace: false, text: lastFind.current.text, with: "", matchCase: lastFind.current.matchCase }) },
    { label: "Replace", shortcut: "Ctrl+H", icon: "replace", run: () => setFinder({ replace: true, text: lastFind.current.text, with: "", matchCase: lastFind.current.matchCase }) },
    { label: "Print", shortcut: "Ctrl+P", icon: "print", keywords: "pdf", run: () => void print() },
    { label: "Change Case", shortcut: "Shift+F3", icon: "changeCase", keywords: "upper lower capitalize", run: changeCase },
    { label: "Subscript", shortcut: "Ctrl+=", icon: "subscript", run: () => baselineToggle(-25) },
    { label: "Superscript", shortcut: "Ctrl+Shift+=", icon: "superscript", run: () => baselineToggle(30) },
    { label: "Keyboard Shortcuts", shortcut: "F1", icon: "keyboard", keywords: "help keys", run: () => setHelpOpen(true) },
    { label: "New presentation", shortcut: "Ctrl+N", icon: "new", run: newPresentation },
    { label: "Undo", shortcut: "Ctrl+Z", icon: "undo", run: () => cmd.run("undo", null) },
    { label: "Redo", shortcut: "Ctrl+Y", icon: "redo", run: () => cmd.run("redo", null) },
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
                  <RibbonButton label="Duplicate" icon="duplicate" disabled={!cmd.on("duplicateSlide")} onClick={() => void duplicate()} title="Duplicate (Ctrl+D)" />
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
                    <RibbonButton label="Change Case" icon="changeCase" iconOnly disabled={!canShape} onClick={changeCase} title="Change Case (Shift+F3)" />
                  </RibbonRow>
                  <RibbonRow>
                    <RibbonButton label="Bold" icon="bold" iconOnly pressed={cmd.active("bold")} disabled={!textOn} onClick={() => cmd.run("bold", null)} title="Bold (Ctrl+B)" />
                    <RibbonButton label="Italic" icon="italic" iconOnly pressed={cmd.active("italic")} disabled={!textOn} onClick={() => cmd.run("italic", null)} title="Italic (Ctrl+I)" />
                    <RibbonButton label="Underline" icon="underline" iconOnly pressed={cmd.active("underline")} disabled={!textOn} onClick={() => cmd.run("underline", null)} title="Underline (Ctrl+U)" />
                    <RibbonButton label="Strikethrough" icon="strike" iconOnly pressed={cmd.active("strikethrough")} disabled={!textOn} onClick={() => cmd.run("strikethrough", null)} title="Strikethrough" />
                    <RibbonButton label="Subscript" icon="subscript" iconOnly disabled={!canShape} onClick={() => baselineToggle(-25)} title="Subscript (Ctrl+=)" />
                    <RibbonButton label="Superscript" icon="superscript" iconOnly disabled={!canShape} onClick={() => baselineToggle(30)} title="Superscript (Ctrl+Shift+=)" />
                    <RibbonButton label="Font Color" icon="fontColor" swatch={fontColor} iconOnly split disabled={!cmd.on("textColor")} onClick={() => pickColor("font", fontColor)} menuContent={colorMenu("font")} />
                  </RibbonRow>
                </RibbonStack>
              </RibbonGroup>
              <RibbonGroup label="Paragraph">
                <RibbonStack rows={2}>
                  <RibbonRow>
                    {(["l", "ctr", "r", "just"] as const).map((a) => (
                      <RibbonButton key={a} label={ALIGN[a][1]} icon={ALIGN_ICON[a]} iconOnly title={`${ALIGN[a][1]} (Ctrl+${ALIGN_KEY[a]})`} pressed={cmd.state("alignment").value === a} disabled={!cmd.on("alignment")} onClick={() => cmd.run("alignment", { value: a })} />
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
              <RibbonGroup label="Editing">
                <RibbonStack>
                  <RibbonButton label="Find" icon="find" disabled={!api} onClick={() => setFinder({ replace: false, text: lastFind.current.text, with: "", matchCase: lastFind.current.matchCase })} title="Find (Ctrl+F)" />
                  <RibbonButton label="Replace" icon="replace" disabled={!api} onClick={() => setFinder({ replace: true, text: lastFind.current.text, with: "", matchCase: lastFind.current.matchCase })} title="Replace (Ctrl+H)" />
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
        {
          id: "help",
          label: "Help",
          content: (
            <RibbonGroup label="Help">
              <RibbonButton label="Keyboard Shortcuts" icon="keyboard" large onClick={() => setHelpOpen(true)} title="Keyboard Shortcuts (F1)" />
            </RibbonGroup>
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
            { label: "Print…", icon: "print", shortcut: "Ctrl+P", disabled: !api, onClick: () => void print() },
            "separator",
            { label: "Keyboard Shortcuts", icon: "keyboard", shortcut: "F1", onClick: () => setHelpOpen(true) },
            ...(isTauri() ? ["separator" as const, { label: "Close", icon: "close", shortcut: "Ctrl+W", onClick: closeWindow }] : []),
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
      {finder && (
        <FindPanel
          state={finder}
          onChange={(f) => setFinder(f)}
          onClose={() => setFinder(null)}
          onFind={() => void findNext(finder.text, finder.matchCase)}
          onReplace={() => void replaceOne(finder.text, finder.with, finder.matchCase)}
          onReplaceAll={() => void replaceAll(finder.text, finder.with, finder.matchCase)}
        />
      )}
      {helpOpen && <ShortcutsDialog app="Slides" sections={SLIDES_SHORTCUTS} onClose={() => setHelpOpen(false)} />}
      {printPages && createPortal(
        <div className="sl-print">
          {printPages.map((u) => <img key={u} src={u} alt="" />)}
        </div>,
        document.body,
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

/** Where a shape draws: its own position, or the layout placeholder's it inherits. */
function geometryOf(sh: { x: number; y: number; width: number; height: number; inherited?: { x: number; y: number; width: number; height: number } | null }) {
  return sh.width > 0 || !sh.inherited ? sh : sh.inherited;
}

/** A run's style without empty fields, ready to write back. */
function clean(style: object): object {
  return Object.fromEntries(Object.entries(style).filter(([, v]) => v != null));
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

type FinderState = { replace: boolean; text: string; with: string; matchCase: boolean; note?: string };

/** PowerPoint's Find and Replace box: it floats over the slide and leaves it editable. */
function FindPanel({ state, onChange, onClose, onFind, onReplace, onReplaceAll }: {
  state: FinderState;
  onChange: (s: FinderState) => void;
  onClose: () => void;
  onFind: () => void;
  onReplace: () => void;
  onReplaceAll: () => void;
}) {
  const set = (patch: Partial<FinderState>) => onChange({ ...state, note: undefined, ...patch });
  const keys = (e: React.KeyboardEvent) => {
    if (e.key === "Escape") { e.preventDefault(); onClose(); }
    if (e.key === "Enter") { e.preventDefault(); onFind(); }
  };
  return (
    <div className="sl-find" role="dialog" aria-label={state.replace ? "Replace" : "Find"} onKeyDown={keys}>
      <div className="sl-find-head">
        <button className={!state.replace ? "on" : ""} onClick={() => set({ replace: false })}>Find</button>
        <button className={state.replace ? "on" : ""} onClick={() => set({ replace: true })}>Replace</button>
        <span style={{ flex: 1 }} />
        <button className="sl-find-x" aria-label="Close" title="Close (Esc)" onClick={onClose}><Icon name="windowClose" size={14} /></button>
      </div>
      <label>Find what<input className="os-input" autoFocus value={state.text} onChange={(e) => set({ text: e.target.value })} /></label>
      {state.replace && <label>Replace with<input className="os-input" value={state.with} onChange={(e) => set({ with: e.target.value })} /></label>}
      <label className="sl-find-check"><input type="checkbox" checked={state.matchCase} onChange={(e) => set({ matchCase: e.target.checked })} /> Match case</label>
      <div className="sl-find-actions">
        <button className="os-btn primary" disabled={!state.text} onClick={onFind}>Find Next</button>
        {state.replace && <button className="os-btn" disabled={!state.text} onClick={onReplace}>Replace</button>}
        {state.replace && <button className="os-btn" disabled={!state.text} onClick={onReplaceAll}>Replace All</button>}
      </div>
      {state.note && <div className="sl-find-note" aria-live="polite">{state.note}</div>}
    </div>
  );
}
