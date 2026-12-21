import type { CSSProperties, ReactNode } from "react";
import type { Paragraph, Run, TextBody } from "../model/scene";
import { EMU_PER_PT } from "../model/presentation";

export function fontStack(font: string) {
  return `"${font}", "Calibri", "Segoe UI", Arial, sans-serif`;
}

/** Shared style computation so the static view and the editor look identical. */
export function runStyle(r: Pick<Run, "size" | "bold" | "italic" | "underline" | "strike" | "color" | "font" | "baseline" | "caps" | "highlight" | "spacing">, scale: number): CSSProperties {
  const px = r.size * EMU_PER_PT * scale;
  const deco = [r.underline && "underline", r.strike && "line-through"].filter(Boolean).join(" ");
  return {
    fontFamily: fontStack(r.font),
    fontSize: r.baseline ? px * 0.67 : px,
    fontWeight: r.bold ? 700 : 400,
    fontStyle: r.italic ? "italic" : "normal",
    textDecoration: deco || undefined,
    color: r.color,
    verticalAlign: r.baseline > 0 ? "super" : r.baseline < 0 ? "sub" : undefined,
    textTransform: r.caps === "all" ? "uppercase" : undefined,
    fontVariant: r.caps === "small" ? "small-caps" : undefined,
    background: r.highlight,
    letterSpacing: r.spacing ? r.spacing * EMU_PER_PT * scale : undefined,
  };
}

function spacingPx(sp: { pct?: number; pts?: number }, fontPx: number, scale: number): number {
  if (sp.pts != null) return sp.pts * EMU_PER_PT * scale;
  if (sp.pct != null) return sp.pct * fontPx * 1.2;
  return 0;
}

export function paragraphStyle(p: Paragraph, scale: number): CSSProperties {
  const sizes = p.runs.filter((r) => r.kind !== "br").map((r) => r.size);
  const fontPt = sizes.length ? Math.max(...sizes) : p.endSize;
  const fontPx = fontPt * EMU_PER_PT * scale;
  const lineHeight = p.lineSpacing.pts != null ? `${p.lineSpacing.pts * EMU_PER_PT * scale}px` : `${(p.lineSpacing.pct ?? 1) * 1.2}`;
  return {
    margin: 0,
    marginLeft: p.marL * scale,
    textIndent: p.indent * scale,
    paddingTop: spacingPx(p.spaceBefore, fontPx, scale),
    paddingBottom: spacingPx(p.spaceAfter, fontPx, scale),
    textAlign: p.align === "ctr" ? "center" : p.align === "r" ? "right" : p.align === "just" || p.align === "dist" ? "justify" : "left",
    lineHeight,
    fontSize: fontPx,
    fontFamily: fontStack(p.runs[0]?.font ?? p.endFont),
    whiteSpace: "pre-wrap",
    overflowWrap: "break-word",
  };
}

export function BulletView({ p, scale }: { p: Paragraph; scale: number }) {
  if (!p.bullet) return null;
  const first = p.runs.find((r) => r.kind !== "br");
  const size = (first?.size ?? p.endSize) * p.bullet.sizePct * EMU_PER_PT * scale;
  const width = p.indent < 0 ? -p.indent * scale : undefined;
  return (
    <span
      contentEditable={false}
      style={{
        display: "inline-block",
        textIndent: 0,
        minWidth: width,
        fontFamily: fontStack(p.bullet.font ?? first?.font ?? p.endFont),
        fontSize: size,
        color: p.bullet.color ?? first?.color,
        userSelect: "none",
      }}
    >
      {p.bullet.kind === "char" ? p.bullet.char : p.bullet.text}
      {width ? "" : "\u00a0"}
    </span>
  );
}

export function bodyBoxStyle(t: TextBody, scale: number): CSSProperties {
  return {
    position: "absolute",
    inset: 0,
    paddingLeft: t.insets.l * scale,
    paddingRight: t.insets.r * scale,
    paddingTop: t.insets.t * scale,
    paddingBottom: t.insets.b * scale,
    display: "flex",
    flexDirection: "column",
    justifyContent: t.anchor === "ctr" ? "center" : t.anchor === "b" ? "flex-end" : "flex-start",
    writingMode: t.vert === "vert" || t.vert === "eaVert" ? "vertical-rl" : undefined,
    whiteSpace: t.wrap ? undefined : "nowrap",
    overflow: "visible",
  };
}

export function TextView({ text, scale }: { text: TextBody; scale: number }) {
  const prompt = text.prompt && text.paragraphs.every((p) => p.runs.every((r) => !r.text));
  return (
    <div style={bodyBoxStyle(text, scale)}>
      <div style={{ columnCount: text.columns > 1 ? text.columns : undefined }}>
        {text.paragraphs.map((p, i) => (
          <div key={i} style={{ ...paragraphStyle(p, scale), ...(prompt ? { color: "#888" } : {}) }}>
            {prompt && i === 0 ? (
              <span style={{ ...runStyle({ ...defaultRunLike(p), color: "#8a8a8a" }, scale) }}>{text.prompt}</span>
            ) : (
              <>
                <BulletView p={p} scale={scale} />
                {renderRuns(p, scale)}
              </>
            )}
          </div>
        ))}
      </div>
    </div>
  );
}

function defaultRunLike(p: Paragraph) {
  return { size: p.endSize, bold: false, italic: false, underline: false, strike: false, color: "#000", font: p.endFont, baseline: 0, caps: "none" as const };
}

export function renderRuns(p: Paragraph, scale: number): ReactNode {
  if (p.runs.length === 0 || p.runs.every((r) => !r.text)) {
    return <span style={{ fontSize: p.endSize * EMU_PER_PT * scale }}>{"\u200b"}</span>;
  }
  return p.runs.map((r, i) => (r.kind === "br" ? <br key={i} /> : <span key={i} style={runStyle(r, scale)}>{r.text}</span>));
}
