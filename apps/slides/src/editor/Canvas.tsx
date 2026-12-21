import { useEffect, useLayoutEffect, useRef, useState, type ReactNode } from "react";
import type { Scene, SceneShape } from "../model/scene";
import type { Box } from "../model/edit";
import { SlideView } from "../render/SlideView";
import type { ImageStore } from "../render/images";

export interface CanvasProps {
  scene: Scene;
  images: ImageStore;
  zoom: number | "fit";
  /** Space around the slide when fitting, in px. */
  margin?: number;
  selected: string | null;
  editingKey: string | null;
  renderText: (shape: SceneShape, scale: number) => ReactNode | undefined;
  onSelect: (key: string | null) => void;
  onStartEdit: (key: string) => void;
  onStopEdit: () => void;
  onBoxChange: (key: string, box: Box) => void;
  onScale?: (scale: number) => void;
}

type Handle = "nw" | "n" | "ne" | "e" | "se" | "s" | "sw" | "w";
const HANDLES: Handle[] = ["nw", "n", "ne", "e", "se", "s", "sw", "w"];

export function Canvas({ scene, images, zoom, margin = 48, selected, editingKey, renderText, onSelect, onStartEdit, onStopEdit, onBoxChange, onScale }: CanvasProps) {
  const wrap = useRef<HTMLDivElement>(null);
  const [size, setSize] = useState({ w: 800, h: 600 });
  const [override, setOverride] = useState<Record<string, Box> | undefined>();

  useLayoutEffect(() => {
    const el = wrap.current!;
    const ro = new ResizeObserver(() => setSize({ w: el.clientWidth, h: el.clientHeight }));
    ro.observe(el);
    setSize({ w: el.clientWidth, h: el.clientHeight });
    return () => ro.disconnect();
  }, []);

  const fit = Math.max(0.00001, Math.min((size.w - margin) / scene.width, (size.h - margin) / scene.height));
  const scale = zoom === "fit" ? fit : (zoom * 96) / 914400;
  useEffect(() => {
    onScale?.(scale);
  }, [scale, onScale]);

  const shapes = new Map(scene.shapes.filter((s) => s.owner === "slide").map((s) => [s.key, s]));
  const sel = selected ? shapes.get(selected) : undefined;
  const selBox = sel ? override?.[sel.key] ?? sel : undefined;

  const startDrag = (e: React.PointerEvent, shape: SceneShape, handle?: Handle) => {
    const start = { x: e.clientX, y: e.clientY };
    const orig = { x: shape.x, y: shape.y, w: shape.w, h: shape.h };
    const aspect = orig.h ? orig.w / orig.h : 1;
    let moved = false;
    let last: Box = orig;
    const move = (ev: PointerEvent) => {
      const dx = (ev.clientX - start.x) / scale, dy = (ev.clientY - start.y) / scale;
      if (!moved && Math.abs(ev.clientX - start.x) + Math.abs(ev.clientY - start.y) < 3) return;
      moved = true;
      let b: Box;
      if (!handle) b = { ...orig, x: orig.x + dx, y: orig.y + dy };
      else {
        let { x, y, w, h } = orig;
        if (handle.includes("w")) { x = orig.x + Math.min(dx, orig.w); w = orig.w - Math.min(dx, orig.w); }
        if (handle.includes("e")) w = Math.max(0, orig.w + dx);
        if (handle.includes("n")) { y = orig.y + Math.min(dy, orig.h); h = orig.h - Math.min(dy, orig.h); }
        if (handle.includes("s")) h = Math.max(0, orig.h + dy);
        const corner = handle.length === 2;
        if (corner && (ev.shiftKey || shape.kind === "picture")) {
          // Keep aspect ratio, driven by the larger change.
          if (w / aspect > h) h = w / aspect;
          else w = h * aspect;
          if (handle.includes("w")) x = orig.x + orig.w - w;
          if (handle.includes("n")) y = orig.y + orig.h - h;
        }
        b = { x, y, w, h };
      }
      last = b;
      setOverride({ [shape.key]: b });
    };
    const up = () => {
      window.removeEventListener("pointermove", move);
      window.removeEventListener("pointerup", up);
      window.removeEventListener("pointercancel", up);
      setOverride(undefined);
      if (moved) onBoxChange(shape.key, last);
    };
    window.addEventListener("pointermove", move);
    window.addEventListener("pointerup", up);
    window.addEventListener("pointercancel", up);
  };

  const onPointerDown = (e: React.PointerEvent) => {
    if (e.button !== 0) return;
    const target = (e.target as HTMLElement).closest("[data-shape-key]") as HTMLElement | null;
    const key = target?.dataset.shapeKey ?? null;
    if (editingKey && key === editingKey) return; // clicks inside the editor
    if (editingKey) onStopEdit();
    onSelect(key);
    const shape = key ? shapes.get(key) : undefined;
    if (shape) {
      e.preventDefault();
      startDrag(e, shape);
    }
  };

  const onDoubleClick = (e: React.MouseEvent) => {
    const target = (e.target as HTMLElement).closest("[data-shape-key]") as HTMLElement | null;
    const shape = target ? shapes.get(target.dataset.shapeKey!) : undefined;
    if (shape && shape.kind === "shape") onStartEdit(shape.key);
  };

  return (
    <div ref={wrap} className="sl-canvas" onPointerDown={onPointerDown} onDoubleClick={onDoubleClick}>
      <div className="sl-canvas-inner" style={{ minWidth: scene.width * scale + margin, minHeight: scene.height * scale + margin }}>
        <SlideView
          scene={scene}
          scale={scale}
          images={images}
          boxOverride={override}
          className="sl-slide"
          style={{ overflow: "visible" }}
          renderText={(s) => renderText(s, scale)}
        >
          {selBox && sel && (
            <div
              className={"sl-selection" + (editingKey === sel.key ? " editing" : "")}
              style={{ left: selBox.x * scale, top: selBox.y * scale, width: selBox.w * scale, height: selBox.h * scale, transform: sel.rot ? `rotate(${sel.rot}deg)` : undefined }}
            >
              {editingKey !== sel.key &&
                HANDLES.map((h) => (
                  <div
                    key={h}
                    className={`sl-handle sl-handle-${h}`}
                    onPointerDown={(e) => {
                      e.stopPropagation();
                      e.preventDefault();
                      startDrag(e, sel, h);
                    }}
                  />
                ))}
            </div>
          )}
        </SlideView>
      </div>
    </div>
  );
}
