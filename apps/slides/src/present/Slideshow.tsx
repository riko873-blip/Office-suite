import { useCallback, useEffect, useLayoutEffect, useMemo, useState } from "react";
import type { PptxDocument } from "../model/presentation";
import { buildScene } from "../model/scene";
import { SlideView } from "../render/SlideView";
import type { ImageStore } from "../render/images";
import { attr } from "../model/xml";

interface Props {
  doc: PptxDocument;
  images: ImageStore;
  start: number;
  onExit: (lastSlide: number) => void;
}

async function setFullscreen(on: boolean) {
  try {
    if ("__TAURI_INTERNALS__" in window) {
      const { getCurrentWindow } = await import("@tauri-apps/api/window");
      await getCurrentWindow().setFullscreen(on);
    } else if (on) await document.documentElement.requestFullscreen?.();
    else if (document.fullscreenElement) await document.exitFullscreen();
  } catch {
    /* fullscreen is best-effort */
  }
}

/** Full-screen slide show. Keys follow PowerPoint: arrows/space/enter, Esc, B/W, number+Enter. */
export function Slideshow({ doc, images, start, onExit }: Props) {
  const slides = useMemo(() => doc.slides.filter((s) => attr(doc.slideXml(s.part), "show") !== "0"), [doc]);
  const startIdx = Math.max(0, slides.findIndex((s) => s.part === doc.slides[start]?.part));
  const [index, setIndex] = useState(startIdx);
  const [blank, setBlank] = useState<null | "black" | "white">(null);
  const [typed, setTyped] = useState("");
  const [size, setSize] = useState({ w: window.innerWidth, h: window.innerHeight });
  const [ended, setEnded] = useState(false);

  const exit = useCallback(() => {
    void setFullscreen(false);
    const part = slides[index]?.part;
    onExit(Math.max(0, doc.slides.findIndex((s) => s.part === part)));
  }, [slides, index, doc, onExit]);

  useLayoutEffect(() => {
    void setFullscreen(true);
    const onResize = () => setSize({ w: window.innerWidth, h: window.innerHeight });
    window.addEventListener("resize", onResize);
    return () => window.removeEventListener("resize", onResize);
  }, []);

  const go = useCallback(
    (delta: number) => {
      setBlank(null);
      if (ended && delta < 0) return setEnded(false);
      const next = index + delta;
      if (next >= slides.length) setEnded(true);
      else setIndex(Math.max(0, next));
    },
    [index, slides.length, ended],
  );

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      e.preventDefault();
      if (ended && ["ArrowRight", "ArrowDown", " ", "Enter", "PageDown", "n", "N"].includes(e.key)) return exit();
      if (/^\d$/.test(e.key)) return setTyped((t) => t + e.key);
      switch (e.key) {
        case "Escape":
        case "-":
          return exit();
        case "Enter":
          if (typed) {
            const n = Number(typed) - 1;
            setTyped("");
            setEnded(false);
            return setIndex(Math.min(slides.length - 1, Math.max(0, n)));
          }
          return go(1);
        case "ArrowRight":
        case "ArrowDown":
        case " ":
        case "PageDown":
        case "n":
        case "N":
          return go(1);
        case "ArrowLeft":
        case "ArrowUp":
        case "PageUp":
        case "Backspace":
        case "p":
        case "P":
          return go(-1);
        case "Home":
          setEnded(false);
          return setIndex(0);
        case "End":
          setEnded(false);
          return setIndex(slides.length - 1);
        case "b":
        case "B":
        case ".":
          return setBlank((b) => (b === "black" ? null : "black"));
        case "w":
        case "W":
        case ",":
          return setBlank((b) => (b === "white" ? null : "white"));
      }
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [go, exit, typed, slides.length, ended]);

  const slide = slides[index];
  const scene = useMemo(() => (slide ? buildScene(doc, slide.part) : null), [doc, slide]);
  const scale = scene ? Math.min(size.w / scene.width, size.h / scene.height) : 1;

  return (
    <div
      className="sl-show"
      onClick={(e) => (e.button === 0 ? go(1) : undefined)}
      onContextMenu={(e) => {
        e.preventDefault();
        go(-1);
      }}
      style={{ background: blank === "white" ? "#fff" : "#000", cursor: "none" }}
    >
      {ended ? (
        <div className="sl-show-end">End of slide show, click to exit.</div>
      ) : (
        !blank && scene && <SlideView scene={scene} scale={scale} images={images} />
      )}
    </div>
  );
}
