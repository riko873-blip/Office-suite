/** Excel-style dialogs: prompts, Find & Replace, Format Cells, Zoom, lists. */
import { useMemo, useState, type ReactNode } from "react";
import { Dialog } from "@office/ui";
import { formatValue } from "@office/numfmt";
import type { Style } from "@office/sheets";

export function InputDialog({ title, label, initial, onOk, onClose, validate, type = "text" }: {
  title: string; label: string; initial: string; onOk(v: string): void; onClose(): void; validate?(v: string): string | null; type?: "text" | "number";
}) {
  const [v, setV] = useState(initial);
  const err = validate?.(v) ?? null;
  const ok = () => { if (!err) { onClose(); onOk(v); } };
  return (
    <Dialog title={title} onClose={onClose} actions={[{ label: "OK", primary: true, onClick: ok }, { label: "Cancel", onClick: onClose }]}>
      <label className="dlg-field">
        <span>{label}</span>
        <input className="os-input" type={type} autoFocus value={v} onChange={(e) => setV(e.target.value)} onFocus={(e) => e.currentTarget.select()} onKeyDown={(e) => { if (e.key === "Enter") ok(); }} />
      </label>
      {err && v !== initial && <div className="dlg-err">{err}</div>}
    </Dialog>
  );
}

export function ListDialog({ title, items, onPick, onClose, empty }: { title: string; items: string[]; onPick(i: number): void; onClose(): void; empty: string }) {
  const [pick, setPick] = useState(0);
  return (
    <Dialog title={title} onClose={onClose} actions={[{ label: "OK", primary: true, onClick: () => { onClose(); if (items[pick] !== undefined) onPick(pick); } }, { label: "Cancel", onClick: onClose }]}>
      <div className="macro-list">
        {items.map((n, i) => <div key={n + i} className={"macro-item" + (i === pick ? " on" : "")} onClick={() => setPick(i)} onDoubleClick={() => { onClose(); onPick(i); }}>{n}</div>)}
        {!items.length && <div className="muted pad">{empty}</div>}
      </div>
    </Dialog>
  );
}

export function InfoDialog({ title, onClose, children }: { title: string; onClose(): void; children: ReactNode }) {
  return <Dialog title={title} onClose={onClose} actions={[{ label: "OK", primary: true, onClick: onClose }]}>{children}</Dialog>;
}

export function ZoomDialog({ value, onOk, onClose }: { value: number; onOk(p: number): void; onClose(): void }) {
  const [v, setV] = useState(value);
  const opts = [200, 100, 75, 50, 25];
  return (
    <Dialog title="Zoom" onClose={onClose} actions={[{ label: "OK", primary: true, onClick: () => { onClose(); onOk(v); } }, { label: "Cancel", onClick: onClose }]}>
      <div className="dlg-radios">
        {opts.map((o) => <label key={o}><input type="radio" checked={v === o} onChange={() => setV(o)} /> {o}%</label>)}
        <label><input type="radio" checked={!opts.includes(v)} onChange={() => setV(v)} /> Custom: <input className="os-input" style={{ width: 64 }} type="number" min={10} max={400} value={v} onChange={(e) => setV(Number(e.target.value) || 100)} /> %</label>
      </div>
    </Dialog>
  );
}

export interface FindApi {
  /** Select the next match after the active cell; returns false when nothing matches. */
  next(q: string, opts: { matchCase: boolean; whole: boolean }): boolean;
  /** Replace in the active cell if it matches, then find the next one. */
  replace(q: string, w: string, opts: { matchCase: boolean; whole: boolean }): boolean;
  replaceAll(q: string, w: string, opts: { matchCase: boolean; whole: boolean }): number;
}

export function FindDialog({ api, replace: startReplace, onClose }: { api: FindApi; replace: boolean; onClose(): void }) {
  const [mode, setMode] = useState(startReplace);
  const [q, setQ] = useState("");
  const [w, setW] = useState("");
  const [matchCase, setMatchCase] = useState(false);
  const [whole, setWhole] = useState(false);
  const [msg, setMsg] = useState("");
  const o = { matchCase, whole };
  const find = () => setMsg(q && !api.next(q, o) ? `We couldn't find what you were looking for.` : "");
  return (
    <div className="find-pop" role="dialog" aria-label="Find and Replace">
      <div className="find-head">
        <button className={!mode ? "on" : ""} onClick={() => setMode(false)}>Find</button>
        <button className={mode ? "on" : ""} onClick={() => setMode(true)}>Replace</button>
        <span className="find-fill" />
        <button className="find-x" aria-label="Close" onClick={onClose}>×</button>
      </div>
      <label className="dlg-field"><span>Find what:</span><input className="os-input" autoFocus value={q} onChange={(e) => { setQ(e.target.value); setMsg(""); }} onKeyDown={(e) => { if (e.key === "Enter") find(); if (e.key === "Escape") onClose(); }} /></label>
      {mode && <label className="dlg-field"><span>Replace with:</span><input className="os-input" value={w} onChange={(e) => setW(e.target.value)} onKeyDown={(e) => { if (e.key === "Escape") onClose(); }} /></label>}
      <div className="find-opts">
        <label><input type="checkbox" checked={matchCase} onChange={(e) => setMatchCase(e.target.checked)} /> Match case</label>
        <label><input type="checkbox" checked={whole} onChange={(e) => setWhole(e.target.checked)} /> Match entire cell contents</label>
      </div>
      {msg && <div className="dlg-err">{msg}</div>}
      <div className="find-btns">
        {mode && <button className="os-btn" disabled={!q} onClick={() => { const n = api.replaceAll(q, w, o); setMsg(n ? `All done. We made ${n} replacement${n === 1 ? "" : "s"}.` : "We couldn't find anything to replace."); }}>Replace All</button>}
        {mode && <button className="os-btn" disabled={!q} onClick={() => { if (!api.replace(q, w, o)) setMsg("We couldn't find what you were looking for."); }}>Replace</button>}
        <button className="os-btn primary" disabled={!q} onClick={find}>Find Next</button>
        <button className="os-btn" onClick={onClose}>Close</button>
      </div>
    </div>
  );
}

// ---- Format Cells --------------------------------------------------------------------------

const CATEGORIES: { name: string; formats: string[] }[] = [
  { name: "General", formats: ["General"] },
  { name: "Number", formats: ["0", "0.00", "#,##0", "#,##0.00", "#,##0.00;[Red]-#,##0.00", "#,##0.00_);(#,##0.00)"] },
  { name: "Currency", formats: ['"$"#,##0.00', '"$"#,##0', '"$"#,##0.00;[Red]-"$"#,##0.00', '"$"#,##0.00_);("$"#,##0.00)'] },
  { name: "Accounting", formats: ['_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)', '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)'] },
  { name: "Date", formats: ["m/d/yyyy", "dddd, mmmm d, yyyy", "d-mmm-yy", "d-mmm", "mmm-yy", "yyyy-mm-dd", "m/d/yy h:mm"] },
  { name: "Time", formats: ["h:mm:ss AM/PM", "h:mm AM/PM", "h:mm", "h:mm:ss", "[h]:mm:ss", "mm:ss.0"] },
  { name: "Percentage", formats: ["0%", "0.00%", "0.0%"] },
  { name: "Fraction", formats: ["# ?/?", "# ??/??", "# ?/4", "# ?/8"] },
  { name: "Scientific", formats: ["0.00E+00", "0.0E+00"] },
  { name: "Text", formats: ["@"] },
  { name: "Custom", formats: [] },
];
const FONTS = ["Aptos", "Aptos Narrow", "Arial", "Calibri", "Cambria", "Consolas", "Courier New", "Georgia", "Segoe UI", "Tahoma", "Times New Roman", "Verdana"];
const LINE = ["thin", "medium", "thick", "dashed", "dotted", "double"] as const;

export type FormatTab = "number" | "alignment" | "font" | "border" | "fill";

export function FormatCellsDialog({ style, sample, tab: startTab, colors, onOk, onClose }: {
  style: Style; sample: unknown; tab?: string; colors: string[]; onOk(fn: (s: Style) => Style, borders?: { kind: string; line: string; color: string }): void; onClose(): void;
}) {
  const [tab, setTab] = useState<FormatTab>((startTab as FormatTab) || "number");
  const [fmt, setFmt] = useState(style.numFmt || "General");
  const [al, setAl] = useState({ ...style.alignment });
  const [font, setFont] = useState({ ...style.font });
  const [fill, setFill] = useState<string | null>(style.fill.pattern === "solid" ? style.fill.fg?.rgb?.slice(-6) ?? null : null);
  const [border, setBorder] = useState<{ kind: string; line: string; color: string } | null>(null);
  const [line, setLine] = useState<string>("thin");
  const [bcolor, setBcolor] = useState("000000");
  const cat = useMemo(() => CATEGORIES.find((c) => c.formats.includes(fmt))?.name ?? (fmt === "General" ? "General" : "Custom"), [fmt]);
  const [catSel, setCatSel] = useState(cat);
  const preview = (() => {
    const v = typeof sample === "number" || typeof sample === "string" || typeof sample === "boolean" ? sample : 1234.5678;
    try { return formatValue(v as number, fmt, { mode: "excel" }).text; } catch { return "—"; }
  })();
  const ok = () => {
    onClose();
    onOk((s) => ({
      ...s,
      numFmt: fmt,
      alignment: { ...al, horizontal: al.horizontal === "general" ? undefined : al.horizontal, vertical: al.vertical === "bottom" ? undefined : al.vertical, indent: al.indent || undefined, wrapText: al.wrapText || undefined, shrinkToFit: al.shrinkToFit || undefined, textRotation: al.textRotation || undefined },
      font: { ...font, bold: font.bold || undefined, italic: font.italic || undefined, strike: font.strike || undefined },
      fill: fill ? { pattern: "solid", fg: { rgb: "FF" + fill }, bg: { indexed: 64 } } : tab === "fill" || s.fill.pattern === "solid" ? { pattern: "none" } : s.fill,
    }), border ?? undefined);
  };
  const tabs: [FormatTab, string][] = [["number", "Number"], ["alignment", "Alignment"], ["font", "Font"], ["border", "Border"], ["fill", "Fill"]];
  const fstyle = font.bold && font.italic ? "Bold Italic" : font.bold ? "Bold" : font.italic ? "Italic" : "Regular";
  return (
    <Dialog title="Format Cells" onClose={onClose} actions={[{ label: "OK", primary: true, onClick: ok }, { label: "Cancel", onClick: onClose }]}>
      <div className="fc">
        <div className="fc-tabs" role="tablist">
          {tabs.map(([id, label]) => <button key={id} role="tab" className={tab === id ? "on" : ""} onClick={() => setTab(id)}>{label}</button>)}
        </div>
        <div className="fc-body">
          {tab === "number" && (
            <div className="fc-number">
              <div className="fc-col">
                <span className="fc-lbl">Category:</span>
                <div className="fc-list">{CATEGORIES.map((c) => <div key={c.name} className={"fc-item" + (catSel === c.name ? " on" : "")} onClick={() => { setCatSel(c.name); if (c.formats[0] && c.name !== cat) setFmt(c.formats[0]); }}>{c.name}</div>)}</div>
              </div>
              <div className="fc-col grow">
                <fieldset className="fc-sample"><legend>Sample</legend>{preview || "\u00a0"}</fieldset>
                {(CATEGORIES.find((c) => c.name === catSel)?.formats.length ?? 0) > 1 && (
                  <>
                    <span className="fc-lbl">Type:</span>
                    <div className="fc-list short">{CATEGORIES.find((c) => c.name === catSel)!.formats.map((f) => (
                      <div key={f} className={"fc-item" + (fmt === f ? " on" : "")} onClick={() => setFmt(f)}>{safeFmt(sample, f)}</div>
                    ))}</div>
                  </>
                )}
                <label className="dlg-field"><span>Format code:</span><input className="os-input" value={fmt} onChange={(e) => { setFmt(e.target.value); setCatSel("Custom"); }} /></label>
              </div>
            </div>
          )}
          {tab === "alignment" && (
            <div className="fc-grid2">
              <label className="dlg-field"><span>Horizontal:</span>
                <select className="os-select" value={al.horizontal ?? "general"} onChange={(e) => setAl({ ...al, horizontal: e.target.value as Style["alignment"]["horizontal"] })}>
                  {["general", "left", "center", "right", "fill", "justify", "centerContinuous", "distributed"].map((h) => <option key={h} value={h}>{h === "centerContinuous" ? "Center Across Selection" : cap(h)}</option>)}
                </select>
              </label>
              <label className="dlg-field"><span>Indent:</span><input className="os-input" type="number" min={0} max={15} value={al.indent ?? 0} onChange={(e) => setAl({ ...al, indent: Number(e.target.value) })} /></label>
              <label className="dlg-field"><span>Vertical:</span>
                <select className="os-select" value={al.vertical ?? "bottom"} onChange={(e) => setAl({ ...al, vertical: e.target.value as Style["alignment"]["vertical"] })}>
                  {["top", "center", "bottom", "justify", "distributed"].map((h) => <option key={h} value={h}>{cap(h)}</option>)}
                </select>
              </label>
              <label className="dlg-field"><span>Orientation (degrees):</span><input className="os-input" type="number" min={-90} max={90} value={al.textRotation ?? 0} onChange={(e) => setAl({ ...al, textRotation: Number(e.target.value) })} /></label>
              <fieldset className="fc-set"><legend>Text control</legend>
                <label><input type="checkbox" checked={!!al.wrapText} onChange={(e) => setAl({ ...al, wrapText: e.target.checked })} /> Wrap text</label>
                <label><input type="checkbox" checked={!!al.shrinkToFit} onChange={(e) => setAl({ ...al, shrinkToFit: e.target.checked })} /> Shrink to fit</label>
              </fieldset>
            </div>
          )}
          {tab === "font" && (
            <div className="fc-grid3">
              <label className="dlg-field"><span>Font:</span>
                <select className="os-select" size={7} value={font.name} onChange={(e) => setFont({ ...font, name: e.target.value })}>
                  {[...new Set([font.name, ...FONTS])].sort().map((f) => <option key={f} value={f} style={{ fontFamily: f }}>{f}</option>)}
                </select>
              </label>
              <label className="dlg-field"><span>Font style:</span>
                <select className="os-select" size={7} value={fstyle} onChange={(e) => { const v = e.target.value; setFont({ ...font, bold: v.includes("Bold"), italic: v.includes("Italic") }); }}>
                  {["Regular", "Italic", "Bold", "Bold Italic"].map((v) => <option key={v}>{v}</option>)}
                </select>
              </label>
              <label className="dlg-field"><span>Size:</span>
                <select className="os-select" size={7} value={font.size} onChange={(e) => setFont({ ...font, size: Number(e.target.value) })}>
                  {[...new Set([font.size, 8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72])].sort((a, b) => a - b).map((v) => <option key={v} value={v}>{v}</option>)}
                </select>
              </label>
              <label className="dlg-field"><span>Underline:</span>
                <select className="os-select" value={font.underline ?? "none"} onChange={(e) => setFont({ ...font, underline: e.target.value === "none" ? undefined : (e.target.value as "single") })}>
                  <option value="none">None</option><option value="single">Single</option><option value="double">Double</option>
                  <option value="singleAccounting">Single Accounting</option><option value="doubleAccounting">Double Accounting</option>
                </select>
              </label>
              <label className="dlg-field"><span>Color:</span><Swatches colors={colors} value={font.color?.rgb?.slice(-6) ?? null} onPick={(c) => setFont({ ...font, color: c ? { rgb: "FF" + c } : undefined })} none="Automatic" /></label>
              <fieldset className="fc-set"><legend>Effects</legend>
                <label><input type="checkbox" checked={!!font.strike} onChange={(e) => setFont({ ...font, strike: e.target.checked })} /> Strikethrough</label>
                <label><input type="checkbox" checked={font.vertAlign === "superscript"} onChange={(e) => setFont({ ...font, vertAlign: e.target.checked ? "superscript" : undefined })} /> Superscript</label>
                <label><input type="checkbox" checked={font.vertAlign === "subscript"} onChange={(e) => setFont({ ...font, vertAlign: e.target.checked ? "subscript" : undefined })} /> Subscript</label>
              </fieldset>
              <fieldset className="fc-sample wide"><legend>Preview</legend>
                <span style={{ fontFamily: font.name, fontSize: Math.min(28, font.size * 1.33), fontWeight: font.bold ? 700 : 400, fontStyle: font.italic ? "italic" : undefined, textDecoration: [font.underline ? "underline" : "", font.strike ? "line-through" : ""].join(" "), color: font.color?.rgb ? `#${font.color.rgb.slice(-6)}` : undefined }}>AaBbCcYyZz</span>
              </fieldset>
            </div>
          )}
          {tab === "border" && (
            <div className="fc-border">
              <div className="fc-col">
                <span className="fc-lbl">Line style:</span>
                <div className="fc-list short">{LINE.map((l) => <div key={l} className={"fc-item" + (line === l ? " on" : "")} onClick={() => setLine(l)}><span className={"fc-line " + l} /></div>)}</div>
                <span className="fc-lbl">Color:</span>
                <Swatches colors={colors} value={bcolor} onPick={(c) => setBcolor(c ?? "000000")} none="Automatic" />
              </div>
              <div className="fc-col grow">
                <span className="fc-lbl">Presets:</span>
                <div className="fc-presets">
                  {[["none", "None"], ["outline", "Outline"], ["inside", "Inside"], ["all", "All"]].map(([k, l]) => (
                    <button key={k} className={"os-btn" + (border?.kind === k ? " pressed" : "")} onClick={() => setBorder({ kind: k, line, color: bcolor })}>{l}</button>
                  ))}
                </div>
                <span className="fc-lbl">Border:</span>
                <div className="fc-presets">
                  {[["top", "Top"], ["bottom", "Bottom"], ["left", "Left"], ["right", "Right"]].map(([k, l]) => (
                    <button key={k} className={"os-btn" + (border?.kind === k ? " pressed" : "")} onClick={() => setBorder({ kind: k, line, color: bcolor })}>{l}</button>
                  ))}
                </div>
                <div className="muted" style={{ marginTop: 8 }}>Pick a line style and colour, then a preset or edge.</div>
              </div>
            </div>
          )}
          {tab === "fill" && (
            <div>
              <span className="fc-lbl">Background Color:</span>
              <Swatches colors={colors} value={fill} onPick={setFill} none="No Color" />
              <fieldset className="fc-sample wide"><legend>Sample</legend><div style={{ height: 40, background: fill ? `#${fill}` : "#fff", border: "1px solid #ddd" }} /></fieldset>
            </div>
          )}
        </div>
      </div>
    </Dialog>
  );
}

function Swatches({ colors, value, onPick, none }: { colors: string[]; value: string | null; onPick(c: string | null): void; none: string }) {
  return (
    <div className="fc-swatches">
      <button className={"os-btn fc-none" + (value === null ? " pressed" : "")} onClick={() => onPick(null)}>{none}</button>
      <div className="swatches">{colors.map((c) => <button key={c} type="button" className={"swatch" + (value === c ? " on" : "")} style={{ background: `#${c}` }} onClick={() => onPick(c)} aria-label={c} />)}</div>
    </div>
  );
}

const cap = (s: string) => s.charAt(0).toUpperCase() + s.slice(1);
function safeFmt(sample: unknown, f: string): string {
  const v = typeof sample === "number" ? sample : /m|d|y|h|s/.test(f.replace(/"[^"]*"/g, "")) && !/0/.test(f) ? 45657.5 : 1234.5;
  try { return formatValue(v, f, { mode: "excel" }).text || f; } catch { return f; }
}

export function NoteDialog({ cell, initial, onOk, onDelete, onClose }: { cell: string; initial: string; onOk(text: string): void; onDelete?(): void; onClose(): void }) {
  const [v, setV] = useState(initial);
  const acts = [{ label: "OK", primary: true, onClick: () => { onClose(); onOk(v); } }, ...(onDelete ? [{ label: "Delete Note", onClick: () => { onClose(); onDelete(); } }] : []), { label: "Cancel", onClick: onClose }];
  return (
    <Dialog title={`Note in ${cell}`} onClose={onClose} actions={acts}>
      <textarea className="os-input note-text" autoFocus rows={6} value={v} onChange={(e) => setV(e.target.value)} onKeyDown={(e) => { if (e.key === "Escape") onClose(); }} />
    </Dialog>
  );
}

export interface SpellDialogIssue { row: number; col: number; word: string; text: string }
export function SpellDialog({ issues, suggest, onGo, onChange, onAdd, onClose }: {
  issues: SpellDialogIssue[]; suggest(w: string): string[]; onGo(row: number, col: number): void;
  onChange(row: number, col: number, from: string, to: string, all: boolean): void; onAdd(w: string): void; onClose(): void;
}) {
  const [i, setI] = useState(0);
  const [skip, setSkip] = useState<Set<string>>(new Set());
  const cur = issues[i];
  const sugg = useMemo(() => (cur ? suggest(cur.word).slice(0, 8) : []), [cur, suggest]);
  const [to, setTo] = useState("");
  const go = (n: number, skipNow = skip) => {
    let j = n;
    while (j < issues.length && skipNow.has(issues[j].word)) j++;
    if (j >= issues.length) { onClose(); return; }
    setI(j);
    setTo("");
    onGo(issues[j].row, issues[j].col);
  };
  useMemo(() => { if (cur) onGo(cur.row, cur.col); }, []); // eslint-disable-line react-hooks/exhaustive-deps
  if (!cur) return null;
  const choice = to || sugg[0] || cur.word;
  const skipAll = (w: string) => { const s = new Set(skip).add(w); setSkip(s); go(i + 1, s); };
  return (
    <Dialog title="Spelling: English (United States)" onClose={onClose} actions={[{ label: "Close", onClick: onClose }]}>
      <div className="spell">
        <div className="spell-main">
          <div className="muted">Not in Dictionary:</div>
          <div className="spell-ctx">{cur.text.split(new RegExp(`(\\b${cur.word}\\b)`)).map((p, n) => (p === cur.word ? <b key={n}>{p}</b> : <span key={n}>{p}</span>))}</div>
          <div className="muted">Suggestions:</div>
          <div className="macro-list spell-sugg">
            {sugg.map((s) => <div key={s} className={"macro-item" + (s === choice ? " on" : "")} onClick={() => setTo(s)} onDoubleClick={() => { onChange(cur.row, cur.col, cur.word, s, false); go(i + 1); }}>{s}</div>)}
            {!sugg.length && <div className="muted pad">(No Suggestions)</div>}
          </div>
        </div>
        <div className="spell-btns">
          <button className="os-btn" onClick={() => go(i + 1)}>Ignore Once</button>
          <button className="os-btn" onClick={() => skipAll(cur.word)}>Ignore All</button>
          <button className="os-btn" onClick={() => { onAdd(cur.word); skipAll(cur.word); }}>Add to Dictionary</button>
          <button className="os-btn primary" disabled={!sugg.length && !to} onClick={() => { onChange(cur.row, cur.col, cur.word, choice, false); go(i + 1); }}>Change</button>
          <button className="os-btn" disabled={!sugg.length && !to} onClick={() => { onChange(cur.row, cur.col, cur.word, choice, true); skipAll(cur.word); }}>Change All</button>
        </div>
      </div>
    </Dialog>
  );
}
