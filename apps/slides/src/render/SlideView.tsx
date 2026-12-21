import { useId, type CSSProperties, type ReactNode } from "react";
import type { Fill, Line, Scene, SceneShape, TableModel } from "../model/scene";
import { geometryPath, isLineGeometry } from "./geometry";
import { TextView, paragraphStyle, BulletView, renderRuns } from "./TextView";
import type { ImageStore } from "./images";

export interface SlideViewProps {
  scene: Scene;
  /** Pixels per EMU. */
  scale: number;
  images: ImageStore;
  /** Replace a shape's text rendering (used by the editor for in-place editing). */
  renderText?: (shape: SceneShape) => ReactNode | undefined;
  /** Temporarily override shape boxes (live drag/resize preview). */
  boxOverride?: Record<string, { x: number; y: number; w: number; h: number }>;
  style?: CSSProperties;
  className?: string;
  children?: ReactNode;
}

export function SlideView({ scene, scale, images, renderText, boxOverride, style, className, children }: SlideViewProps) {
  const uid = useId().replace(/:/g, "");
  return (
    <div
      className={className}
      style={{
        position: "relative",
        width: scene.width * scale,
        height: scene.height * scale,
        overflow: "hidden",
        ...backgroundCss(scene.background, images),
        ...style,
      }}
    >
      {scene.shapes.map((s) => (
        <ShapeView key={s.key} shape={boxOverride?.[s.key] ? { ...s, ...boxOverride[s.key] } : s} scale={scale} images={images} uid={uid} renderText={renderText} topLevel />
      ))}
      {children}
    </div>
  );
}

export function backgroundCss(fill: Fill, images: ImageStore): CSSProperties {
  switch (fill.type) {
    case "solid":
      return { background: fill.color };
    case "gradient":
      return {
        background: fill.path
          ? `radial-gradient(circle, ${fill.stops.map((s) => `${s.color} ${s.pos}%`).join(", ")})`
          : `linear-gradient(${fill.angle + 90}deg, ${fill.stops.map((s) => `${s.color} ${s.pos}%`).join(", ")})`,
      };
    case "image": {
      const url = images.url(fill.part);
      return url ? { backgroundImage: `url(${url})`, backgroundSize: fill.tile ? "auto" : "100% 100%", backgroundRepeat: fill.tile ? "repeat" : "no-repeat" } : { background: "#fff" };
    }
    default:
      return { background: "#fff" };
  }
}

function dashArray(dash: string, w: number): string | undefined {
  const d: Record<string, number[]> = {
    dash: [4, 3], sysDash: [3, 1], dot: [1, 3], sysDot: [1, 1], dashDot: [4, 3, 1, 3], lgDash: [8, 3], lgDashDot: [8, 3, 1, 3],
    lgDashDotDot: [8, 3, 1, 3, 1, 3], sysDashDot: [3, 1, 1, 1], sysDashDotDot: [3, 1, 1, 1, 1, 1],
  };
  const p = d[dash];
  return p ? p.map((v) => v * Math.max(w, 1)).join(",") : undefined;
}

interface ShapeViewProps {
  shape: SceneShape;
  scale: number;
  images: ImageStore;
  uid: string;
  renderText?: (shape: SceneShape) => ReactNode | undefined;
  topLevel?: boolean;
}

function ShapeView({ shape: s, scale, images, uid, renderText, topLevel }: ShapeViewProps) {
  if (s.hidden) return null;
  const w = s.w * scale, h = s.h * scale;
  const id = `${uid}-${s.key.replace(/[^a-zA-Z0-9]/g, "_")}`;
  const box: CSSProperties = {
    position: "absolute",
    left: s.x * scale,
    top: s.y * scale,
    width: w,
    height: h,
    transform: s.rot ? `rotate(${s.rot}deg)` : undefined,
    pointerEvents: s.owner === "slide" ? undefined : "none",
  };
  const dataAttrs = topLevel && s.owner === "slide" ? { "data-shape-key": s.key } : {};

  if (s.kind === "group" && s.children && s.childOffset) {
    const off = s.childOffset;
    const sx = off.w ? s.w / off.w : 1, sy = off.h ? s.h / off.h : 1;
    const flip = [s.flipH && "scaleX(-1)", s.flipV && "scaleY(-1)"].filter(Boolean).join(" ");
    return (
      <div style={{ ...box, transform: [box.transform, flip].filter(Boolean).join(" ") || undefined }} {...dataAttrs}>
        {s.children.map((c) => (
          <ShapeView
            key={c.key}
            shape={{ ...c, x: (c.x - off.x) * sx, y: (c.y - off.y) * sy, w: c.w * sx, h: c.h * sy }}
            scale={scale}
            images={images}
            uid={uid}
            renderText={renderText}
          />
        ))}
      </div>
    );
  }

  if (s.kind === "table" && s.table) {
    return (
      <div style={box} {...dataAttrs}>
        <TableView table={s.table} scale={scale} />
      </div>
    );
  }

  if (s.kind === "chart" || s.kind === "unsupported") {
    return (
      <div style={{ ...box, border: "1px dashed #999", background: "rgba(240,240,240,0.6)", display: "flex", alignItems: "center", justifyContent: "center", color: "#777", fontSize: Math.max(10, 14 * scale * 12700) }} {...dataAttrs}>
        {s.label} (not yet supported)
      </div>
    );
  }

  const line = s.line;
  const strokeW = line ? Math.max(line.width * scale, 0.5) : 0;
  const d = geometryPath(s.geometry, w, h);
  const isLine = isLineGeometry(s.geometry);
  const flipT = [s.flipH && `translate(${w},0) scale(-1,1)`, s.flipV && `translate(0,${h}) scale(1,-1)`].filter(Boolean).join(" ");
  const fillRef = svgFill(s.fill, id, images);
  const imgUrl = s.image ? images.url(s.image.part) : undefined;
  const needsSvg = s.kind !== "picture" ? (s.fill.type !== "none" || !!line) : !!line;
  const text = renderText?.(s) ?? (s.text ? <TextView text={s.text} scale={scale} /> : null);

  return (
    <div style={{ ...box, filter: s.shadow ? `drop-shadow(${scaleShadow(s.shadow, scale)})` : undefined }} {...dataAttrs}>
      {s.kind === "picture" && (
        <PictureView shape={s} url={imgUrl} w={w} h={h} clip={s.geometry.preset !== "rect" ? d : undefined} />
      )}
      {needsSvg && (
        <svg width={Math.max(w, 1)} height={Math.max(h, 1)} style={{ position: "absolute", left: 0, top: 0, overflow: "visible" }}>
          <defs>
            {fillRef.defs}
            {line && <Markers id={id} line={line} />}
          </defs>
          <path
            d={d}
            transform={flipT || undefined}
            fill={isLine || s.kind === "picture" ? "none" : fillRef.fill}
            fillRule="evenodd"
            stroke={line ? line.color : "none"}
            strokeWidth={strokeW}
            strokeDasharray={line ? dashArray(line.dash, strokeW) : undefined}
            strokeLinejoin="round"
            markerStart={line?.headEnd && line.headEnd !== "none" ? `url(#${id}-head)` : undefined}
            markerEnd={line?.tailEnd && line.tailEnd !== "none" ? `url(#${id}-tail)` : undefined}
          />
        </svg>
      )}
      {text}
    </div>
  );
}

function scaleShadow(sh: string, scale: number) {
  // Shadow distances are in pt; convert to px at this scale.
  return sh.replace(/(-?[\d.]+)pt/g, (_, n) => `${(Number(n) * 12700 * scale).toFixed(2)}px`);
}

function Markers({ id, line }: { id: string; line: Line }) {
  return (
    <>
      <marker id={`${id}-head`} viewBox="0 0 10 10" refX="1" refY="5" markerWidth="5" markerHeight="5" orient="auto-start-reverse">
        <path d="M0,0 L10,5 L0,10 Z" fill={line.color} />
      </marker>
      <marker id={`${id}-tail`} viewBox="0 0 10 10" refX="9" refY="5" markerWidth="5" markerHeight="5" orient="auto">
        <path d="M0,0 L10,5 L0,10 Z" fill={line.color} />
      </marker>
    </>
  );
}

function svgFill(fill: Fill, id: string, images: ImageStore): { fill: string; defs?: ReactNode } {
  switch (fill.type) {
    case "solid":
      return { fill: fill.color };
    case "gradient": {
      const stops = fill.stops.map((s, i) => <stop key={i} offset={`${s.pos}%`} stopColor={s.color} />);
      if (fill.path) return { fill: `url(#${id}-g)`, defs: <radialGradient id={`${id}-g`}>{stops}</radialGradient> };
      return { fill: `url(#${id}-g)`, defs: <linearGradient id={`${id}-g`} gradientTransform={`rotate(${fill.angle}, 0.5, 0.5)`}>{stops}</linearGradient> };
    }
    case "image": {
      const url = images.url(fill.part);
      if (!url) return { fill: "#ddd" };
      return {
        fill: `url(#${id}-p)`,
        defs: (
          <pattern id={`${id}-p`} patternContentUnits="objectBoundingBox" width="1" height="1">
            <image href={url} width="1" height="1" preserveAspectRatio="none" opacity={fill.alpha} />
          </pattern>
        ),
      };
    }
    default:
      return { fill: "none" };
  }
}

function PictureView({ shape, url, w, h, clip }: { shape: SceneShape; url?: string; w: number; h: number; clip?: string }) {
  const img = shape.image;
  if (!url || img?.unsupported) {
    const ext = img?.part.split(".").pop()?.toUpperCase() ?? "";
    return <div style={{ position: "absolute", inset: 0, background: "#eee", border: "1px solid #ccc", display: "flex", alignItems: "center", justifyContent: "center", color: "#888", fontSize: 11, overflow: "hidden" }}>Picture {ext && `(${ext})`}</div>;
  }
  const c = img?.crop ?? { l: 0, t: 0, r: 0, b: 0 };
  const iw = w / Math.max(0.01, 1 - c.l - c.r), ih = h / Math.max(0.01, 1 - c.t - c.b);
  const flip = [shape.flipH && "scaleX(-1)", shape.flipV && "scaleY(-1)"].filter(Boolean).join(" ");
  return (
    <div style={{ position: "absolute", inset: 0, overflow: "hidden", clipPath: clip ? `path('${clip}')` : undefined, transform: flip || undefined }}>
      <img src={url} draggable={false} style={{ position: "absolute", left: -c.l * iw, top: -c.t * ih, width: iw, height: ih, opacity: img?.alpha, maxWidth: "none" }} />
    </div>
  );
}

function TableView({ table, scale }: { table: TableModel; scale: number }) {
  const border = (l?: Line) => (l ? `${Math.max(l.width * scale, 0.5)}px solid ${l.color}` : undefined);
  return (
    <table style={{ borderCollapse: "collapse", tableLayout: "fixed", width: table.cols.reduce((a, b) => a + b, 0) * scale, position: "absolute", left: 0, top: 0 }}>
      <colgroup>
        {table.cols.map((c, i) => (
          <col key={i} style={{ width: c * scale }} />
        ))}
      </colgroup>
      <tbody>
        {table.rows.map((r, ri) => (
          <tr key={ri} style={{ height: r.h * scale }}>
            {r.cells.map((c, ci) =>
              c.hMerge || c.vMerge ? null : (
                <td
                  key={ci}
                  colSpan={c.gridSpan}
                  rowSpan={c.rowSpan}
                  style={{
                    background: c.fill?.type === "solid" ? c.fill.color : undefined,
                    borderLeft: border(c.borders.l),
                    borderRight: border(c.borders.r),
                    borderTop: border(c.borders.t),
                    borderBottom: border(c.borders.b),
                    padding: `${c.text.insets.t * scale}px ${c.text.insets.r * scale}px ${c.text.insets.b * scale}px ${c.text.insets.l * scale}px`,
                    verticalAlign: c.text.anchor === "ctr" ? "middle" : c.text.anchor === "b" ? "bottom" : "top",
                    overflow: "hidden",
                  }}
                >
                  {c.text.paragraphs.map((p, pi) => (
                    <div key={pi} style={paragraphStyle(p, scale)}>
                      <BulletView p={p} scale={scale} />
                      {renderRuns(p, scale)}
                    </div>
                  ))}
                </td>
              ),
            )}
          </tr>
        ))}
      </tbody>
    </table>
  );
}
