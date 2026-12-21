import { useEffect, useLayoutEffect, useRef } from "react";
import type { Paragraph, TextBody } from "../model/scene";
import type { ParagraphEdit, RunFormat } from "../model/edit";
import { bodyBoxStyle, paragraphStyle, runStyle, BulletView } from "../render/TextView";
import { EMU_PER_PT } from "../model/presentation";

export interface TextEditorHandle {
  /** Read the edited content back as paragraph edits. */
  read(): ParagraphEdit[];
}

interface Props {
  text: TextBody;
  scale: number;
  handleRef: React.MutableRefObject<TextEditorHandle | null>;
  onDone: () => void;
  /** Place the caret at the end initially (new shapes) or select all. */
  selectAll?: boolean;
}

/**
 * In-place text editing with contentEditable. Each run renders as a span tagged
 * with its paragraph/run index; on commit we walk the DOM and map text back to
 * the source runs so their formatting (and any properties we don't understand)
 * is preserved. Bold/italic/underline applied to a selection with the browser's
 * editing commands are detected from computed styles.
 */
export function TextEditor({ text, scale, handleRef, onDone, selectAll }: Props) {
  const ref = useRef<HTMLDivElement>(null);

  useLayoutEffect(() => {
    const el = ref.current!;
    el.focus();
    const range = document.createRange();
    range.selectNodeContents(el);
    if (!selectAll) range.collapse(false);
    const sel = window.getSelection()!;
    sel.removeAllRanges();
    sel.addRange(range);
  }, [selectAll]);

  useEffect(() => {
    handleRef.current = { read: () => readEdits(ref.current!, text.paragraphs, scale, text.fontScale) };
    return () => {
      handleRef.current = null;
    };
  }, [handleRef, text, scale]);

  return (
    <div style={{ ...bodyBoxStyle(text, scale), cursor: "text" }} onPointerDown={(e) => e.stopPropagation()}>
      <div
        ref={ref}
        contentEditable
        suppressContentEditableWarning
        spellCheck
        style={{ outline: "none", minHeight: "1em" }}
        onKeyDown={(e) => {
          e.stopPropagation();
          if (e.key === "Escape") {
            e.preventDefault();
            onDone();
          }
          if ((e.ctrlKey || e.metaKey) && ["b", "i", "u"].includes(e.key.toLowerCase())) {
            e.preventDefault();
            document.execCommand(e.key.toLowerCase() === "b" ? "bold" : e.key.toLowerCase() === "i" ? "italic" : "underline");
          }
        }}
        onPaste={(e) => {
          // Paste as plain text so foreign HTML doesn't leak into the slide.
          e.preventDefault();
          document.execCommand("insertText", false, e.clipboardData.getData("text/plain"));
        }}
      >
        {text.paragraphs.map((p, pi) => (
          <div key={pi} data-p={pi} style={paragraphStyle(p, scale)}>
            <BulletView p={p} scale={scale} />
            {p.runs.length === 0 || p.runs.every((r) => !r.text) ? (
              <span data-r={p.runs.findIndex((r) => r.kind === "r")} style={{ fontSize: p.endSize * EMU_PER_PT * scale }}>
                <br />
              </span>
            ) : (
              p.runs.map((r, ri) =>
                r.kind === "br" ? (
                  <br key={ri} data-br="1" />
                ) : (
                  <span key={ri} data-r={ri} data-fld={r.kind === "fld" ? "1" : undefined} contentEditable={r.kind === "fld" ? false : undefined} style={runStyle(r, scale)}>
                    {r.text}
                  </span>
                ),
              )
            )}
          </div>
        ))}
      </div>
    </div>
  );
}

interface Seg {
  text: string;
  kind: "r" | "br" | "fld";
  srcP?: number;
  srcR?: number;
  fmt: RunFormat;
}

function readEdits(root: HTMLElement, paragraphs: Paragraph[], scale: number, fontScale: number): ParagraphEdit[] {
  const blocks: { srcP?: number; segs: Seg[] }[] = [];
  let current: { srcP?: number; segs: Seg[] } | null = null;

  const isBlock = (n: Node) => n.nodeType === 1 && ["DIV", "P"].includes((n as HTMLElement).tagName);

  const walk = (node: Node, block: { srcP?: number; segs: Seg[] }) => {
    for (let n = node.firstChild; n; n = n.nextSibling) {
      if (n.nodeType === 3) {
        const t = (n.textContent ?? "").replace(/\u200b/g, "");
        if (t) block.segs.push(segFor(n as Text, t, block.srcP, paragraphs, root, scale, fontScale));
      } else if (n.nodeType === 1) {
        const el = n as HTMLElement;
        if (el.isContentEditable === false && el.dataset.fld == null) continue; // bullets
        if (el.dataset.fld) {
          const rIdx = Number(el.dataset.r);
          block.segs.push({ text: el.textContent ?? "", kind: "fld", srcP: block.srcP, srcR: rIdx, fmt: {} });
        } else if (el.tagName === "BR") {
          block.segs.push({ text: "\n", kind: "br", fmt: {} });
        } else if (isBlock(el)) {
          // Nested block (browser split a paragraph): start a new one.
          const nb = { srcP: el.dataset.p != null ? Number(el.dataset.p) : block.srcP, segs: [] as Seg[] };
          blocks.push(nb);
          walk(el, nb);
        } else walk(el, block);
      }
    }
  };

  for (let n = root.firstChild; n; n = n.nextSibling) {
    if (isBlock(n)) {
      const el = n as HTMLElement;
      current = { srcP: el.dataset.p != null ? Number(el.dataset.p) : current?.srcP, segs: [] };
      blocks.push(current);
      walk(el, current);
      current = null;
    } else {
      // Stray inline content directly under the root.
      if (!current) {
        current = { srcP: blocks[blocks.length - 1]?.srcP ?? 0, segs: [] };
        blocks.push(current);
      }
      const holder = document.createElement("div");
      holder.appendChild(n.cloneNode(true));
      walk(holder, current);
    }
  }

  return blocks.map((b) => {
    // A trailing <br> is the browser's placeholder for an empty line, not a real break.
    while (b.segs.length && b.segs[b.segs.length - 1].kind === "br") b.segs.pop();
    const srcPara = b.srcP != null ? paragraphs[b.srcP] : undefined;
    const runs: ParagraphEdit["runs"] = [];
    for (const s of b.segs) {
      const p = s.srcP != null ? paragraphs[s.srcP] : srcPara;
      const source = s.srcR != null && s.srcR >= 0 ? p?.runs[s.srcR]?.el : undefined;
      const prev = runs[runs.length - 1];
      if (prev && s.kind === "r" && prev.kind === "r" && prev.source === source && sameFmt(prev.format, s.fmt)) prev.text += s.text;
      else runs.push({ kind: s.kind, text: s.text, source, format: Object.keys(s.fmt).length ? s.fmt : undefined });
    }
    return { source: srcPara?.el, runs };
  });
}

function sameFmt(a: RunFormat | undefined, b: RunFormat) {
  return JSON.stringify(a ?? {}) === JSON.stringify(b);
}

function segFor(node: Text, text: string, blockP: number | undefined, paragraphs: Paragraph[], root: HTMLElement, scale: number, fontScale: number): Seg {
  let el: HTMLElement | null = node.parentElement;
  let srcR: number | undefined;
  let srcP = blockP;
  let underline = false;
  let strike = false;
  while (el && el !== root) {
    if (srcR === undefined && el.dataset.r != null) srcR = Number(el.dataset.r);
    if (el.dataset.p != null) {
      srcP = Number(el.dataset.p);
      break;
    }
    const deco = el.style.textDecorationLine || el.style.textDecoration;
    if (el.tagName === "U" || /underline/.test(deco)) underline = true;
    if (el.tagName === "S" || el.tagName === "STRIKE" || /line-through/.test(deco)) strike = true;
    el = el.parentElement;
  }
  const cs = getComputedStyle(node.parentElement!);
  const bold = Number(cs.fontWeight) >= 600 || cs.fontWeight === "bold";
  const italic = cs.fontStyle === "italic";
  const src = srcP != null && srcR != null ? paragraphs[srcP]?.runs[srcR] : undefined;
  const fmt: RunFormat = {};
  if (bold !== (src?.bold ?? false)) fmt.bold = bold;
  if (italic !== (src?.italic ?? false)) fmt.italic = italic;
  if (underline !== (src?.underline ?? false)) fmt.underline = underline;
  if (strike !== (src?.strike ?? false)) fmt.strike = strike;
  // Size / colour / font changed via the ribbon while editing.
  const pt = parseFloat(cs.fontSize) / (EMU_PER_PT * scale);
  const srcPx = src ? src.size * EMU_PER_PT * scale * (src.baseline ? 0.67 : 1) : NaN;
  if (src && Math.abs(parseFloat(cs.fontSize) - srcPx) > 0.75) fmt.size = Math.round((pt / (fontScale || 1)) * 2) / 2;
  const color = normColor(cs.color);
  if (src && color && color !== normColor(src.color)) fmt.color = color;
  const family = cs.fontFamily.split(",")[0].trim().replace(/^["']|["']$/g, "");
  if (src && family && family !== src.font) fmt.font = family;
  return { text, kind: "r", srcP, srcR, fmt };
}

const colorProbe = typeof document !== "undefined" ? document.createElement("canvas").getContext("2d") : null;

/** Normalise any CSS colour to RRGGBB (alpha ignored). */
function normColor(c: string): string | null {
  const m = /rgba?\((\d+),\s*(\d+),\s*(\d+)/.exec(c);
  if (m) return [m[1], m[2], m[3]].map((v) => Number(v).toString(16).padStart(2, "0")).join("").toUpperCase();
  if (colorProbe) {
    colorProbe.fillStyle = c;
    const v = colorProbe.fillStyle;
    if (v.startsWith("#")) return v.slice(1).toUpperCase();
  }
  return null;
}

/** Apply size (pt) to the current selection inside a contentEditable. */
export function applySizeToSelection(root: HTMLElement, pt: number, scale: number) {
  document.execCommand("styleWithCSS", false, "false");
  document.execCommand("fontSize", false, "7");
  for (const f of Array.from(root.querySelectorAll('font[size="7"]'))) {
    const span = document.createElement("span");
    span.style.fontSize = `${pt * EMU_PER_PT * scale}px`;
    while (f.firstChild) span.appendChild(f.firstChild);
    f.replaceWith(span);
  }
}
