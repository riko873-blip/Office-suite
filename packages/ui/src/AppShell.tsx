import { useEffect, useMemo, useRef, useState, type ReactNode, type CSSProperties } from "react";
import { Icon } from "./icons";
import { isTauri } from "./fileio";

export interface QuickAccessItem {
  icon: string | ReactNode;
  label: string;
  onClick: () => void;
  disabled?: boolean;
}

export interface CommandDef {
  label: string;
  /** Extra words the search box matches (e.g. "insert picture image photo"). */
  keywords?: string;
  icon?: string;
  /** The keyboard shortcut, shown beside the result (e.g. "Ctrl+M"). */
  shortcut?: string;
  run: () => void;
  disabled?: boolean;
}

export interface ZoomControl {
  /** 1 = 100%. */
  value: number;
  onChange: (value: number) => void;
  min?: number;
  max?: number;
  /** Shows a "fit" button next to the slider. */
  onFit?: () => void;
}

export interface AppShellProps {
  appName: string;
  docName?: string;
  dirty?: boolean;
  ribbon: ReactNode;
  status?: ReactNode;
  children: ReactNode;
  /** The app's chip at the left of the title bar (a letter, or any node). */
  appIcon?: ReactNode;
  /** Small buttons beside the app chip: Save, Undo, Redo… */
  quickAccess?: QuickAccessItem[];
  /** Commands the title-bar search box can find and run. */
  commands?: CommandDef[];
  /** Shown after the document name, e.g. "Saved to this PC". */
  saveState?: string;
  /** Right end of the status bar, before the zoom slider (view buttons…). */
  statusRight?: ReactNode;
  zoom?: ZoomControl;
  /** Overrides the app accent colour. */
  accentColor?: string;
}

/**
 * The desktop window: an Office-style title bar (app chip, quick access,
 * document name, command search, window controls), the ribbon, the document
 * and a status bar with an optional zoom slider.
 */
export function AppShell({ appName, docName, dirty, ribbon, status, children, appIcon, quickAccess, commands, saveState, statusRight, zoom, accentColor }: AppShellProps) {
  useEffect(() => {
    document.title = docName ? `${docName}${dirty ? " •" : ""} - ${appName}` : appName;
  }, [appName, docName, dirty]);
  return (
    <div className="os-shell" style={accentColor ? ({ "--accent": accentColor } as CSSProperties) : undefined}>
      <div className="os-titlebar" data-tauri-drag-region>
        <span className="os-appchip" title={appName}>{appIcon ?? appName.slice(0, 1)}</span>
        {quickAccess && quickAccess.length > 0 && (
          <span className="os-qat">
            {quickAccess.map((q) => (
              <button key={q.label} className="os-qat-btn" title={q.label} aria-label={q.label} disabled={q.disabled} onMouseDown={(e) => e.preventDefault()} onClick={q.onClick}>
                {typeof q.icon === "string" ? <Icon name={q.icon} size={16} /> : q.icon}
              </button>
            ))}
          </span>
        )}
        <span className="os-title-doc" data-tauri-drag-region>
          {docName ? (
            <>
              <span className="os-doc-name">{docName}</span>
              <span className="os-save-state">{dirty ? " • Not saved" : saveState ? ` • ${saveState}` : ""}</span>
            </>
          ) : (
            <span className="os-doc-name">{appName}</span>
          )}
        </span>
        {commands && commands.length > 0 && <CommandSearch commands={commands} />}
        <span className="os-title-spacer" data-tauri-drag-region />
        <WindowControls />
      </div>
      {ribbon}
      <div className="os-body">{children}</div>
      <div className="os-statusbar">
        <span className="os-status-left">{status}</span>
        <span className="os-status-right">
          {statusRight}
          {zoom && <ZoomSlider {...zoom} />}
        </span>
      </div>
    </div>
  );
}

function CommandSearch({ commands }: { commands: CommandDef[] }) {
  const [q, setQ] = useState("");
  const [open, setOpen] = useState(false);
  const [sel, setSel] = useState(0);
  const input = useRef<HTMLInputElement>(null);
  const hits = useMemo(() => {
    const words = q.toLowerCase().split(/\s+/).filter(Boolean);
    if (!words.length) return [];
    return commands
      .filter((c) => {
        const hay = (c.label + " " + (c.keywords ?? "")).toLowerCase();
        return words.every((w) => hay.includes(w));
      })
      .slice(0, 8);
  }, [q, commands]);
  useEffect(() => {
    const key = (e: KeyboardEvent) => {
      // Alt+Q jumps to the search box, as in Office.
      if (e.altKey && e.key.toLowerCase() === "q") {
        e.preventDefault();
        input.current?.focus();
      }
    };
    window.addEventListener("keydown", key);
    return () => window.removeEventListener("keydown", key);
  }, []);
  const run = (c: CommandDef) => {
    setQ("");
    setOpen(false);
    input.current?.blur();
    if (!c.disabled) c.run();
  };
  return (
    <span className="os-search">
      <Icon name="search" size={14} />
      <input
        ref={input}
        placeholder="Search (Alt+Q)"
        aria-label="Search commands"
        value={q}
        onChange={(e) => { setQ(e.target.value); setSel(0); setOpen(true); }}
        onFocus={() => setOpen(true)}
        onBlur={() => setTimeout(() => setOpen(false), 150)}
        onKeyDown={(e) => {
          if (e.key === "ArrowDown") { e.preventDefault(); setSel((s) => Math.min(hits.length - 1, s + 1)); }
          else if (e.key === "ArrowUp") { e.preventDefault(); setSel((s) => Math.max(0, s - 1)); }
          else if (e.key === "Enter" && hits[sel]) run(hits[sel]);
          else if (e.key === "Escape") { setQ(""); input.current?.blur(); }
        }}
      />
      {open && q && (
        <div className="os-search-results" role="listbox">
          {hits.length === 0 && <div className="os-menu-heading">No matching commands</div>}
          {hits.map((c, i) => (
            <button key={c.label} role="option" aria-selected={i === sel} className={"os-menu-item" + (i === sel ? " active" : "")} disabled={c.disabled} onMouseDown={(e) => e.preventDefault()} onClick={() => run(c)}>
              <span className="os-menu-check" />
              <span className="os-menu-icon">{c.icon ? <Icon name={c.icon} size={18} /> : null}</span>
              <span className="os-menu-label">{c.label}</span>
              {c.shortcut && <span className="os-menu-shortcut">{c.shortcut}</span>}
            </button>
          ))}
        </div>
      )}
    </span>
  );
}

/** Minimise / maximise / close, drawn by us when the app runs as a desktop window without the system frame. */
function WindowControls() {
  const [desktop, setDesktop] = useState(false);
  const [maxed, setMaxed] = useState(false);
  useEffect(() => {
    if (!isTauri()) return;
    let un: (() => void) | undefined;
    void (async () => {
      const { getCurrentWindow } = await import("@tauri-apps/api/window");
      if (/Android|iPhone|iPad/i.test(navigator.userAgent)) return;
      const w = getCurrentWindow();
      // Only draw our own controls when the system frame is off.
      if (await w.isDecorated()) return;
      setDesktop(true);
      setMaxed(await w.isMaximized());
      un = await w.onResized(async () => setMaxed(await w.isMaximized()));
    })();
    return () => un?.();
  }, []);
  if (!desktop) return null;
  const act = async (what: "min" | "max" | "close") => {
    const { getCurrentWindow } = await import("@tauri-apps/api/window");
    const w = getCurrentWindow();
    if (what === "min") await w.minimize();
    else if (what === "max") await w.toggleMaximize();
    else await w.close();
  };
  return (
    <span className="os-winctl">
      <button aria-label="Minimise" title="Minimise" onClick={() => void act("min")}><Icon name="minimize" size={16} /></button>
      <button aria-label={maxed ? "Restore" : "Maximise"} title={maxed ? "Restore Down" : "Maximise"} onClick={() => void act("max")}><Icon name={maxed ? "restore" : "maximize"} size={16} /></button>
      <button className="close" aria-label="Close" title="Close" onClick={() => void act("close")}><Icon name="windowClose" size={16} /></button>
    </span>
  );
}

function ZoomSlider({ value, onChange, min = 0.1, max = 4, onFit }: ZoomControl) {
  // The slider is logarithmic around 100%, like Office's.
  const toPos = (z: number) => (z <= 1 ? ((z - min) / (1 - min)) * 50 : 50 + ((z - 1) / (max - 1)) * 50);
  const fromPos = (p: number) => (p <= 50 ? min + (p / 50) * (1 - min) : 1 + ((p - 50) / 50) * (max - 1));
  const step = (dir: 1 | -1) => onChange(Math.min(max, Math.max(min, Math.round((value + dir * 0.1) * 10) / 10)));
  return (
    <span className="os-zoom">
      {onFit && <button className="os-zoom-btn" title="Fit to window" aria-label="Fit to window" onClick={onFit}><Icon name="fit" size={14} /></button>}
      <button className="os-zoom-btn" aria-label="Zoom out" onClick={() => step(-1)}><Icon name="zoomOut" size={12} /></button>
      <input type="range" min={0} max={100} step={0.5} value={toPos(value)} aria-label="Zoom" onChange={(e) => onChange(Math.round(fromPos(Number(e.target.value)) * 100) / 100)} />
      <button className="os-zoom-btn" aria-label="Zoom in" onClick={() => step(1)}><Icon name="zoomIn" size={12} /></button>
      <span className="os-zoom-pct">{Math.round(value * 100)}%</span>
    </span>
  );
}
