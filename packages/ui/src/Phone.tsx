import { useEffect, useState, type ReactNode, type CSSProperties } from "react";
import { Icon } from "./icons";

const PHONE_QUERY = "(max-width: 760px), (pointer: coarse) and (max-width: 1024px)";

/** True on phones and other small touch screens. */
export function useIsPhone(): boolean {
  const [phone, setPhone] = useState(() => typeof window !== "undefined" && window.matchMedia(PHONE_QUERY).matches);
  useEffect(() => {
    const mq = window.matchMedia(PHONE_QUERY);
    const on = () => setPhone(mq.matches);
    mq.addEventListener("change", on);
    return () => mq.removeEventListener("change", on);
  }, []);
  return phone;
}

export interface PhoneMenuItem {
  label: string;
  icon?: ReactNode;
  onClick: () => void;
  disabled?: boolean;
}

export interface PhoneTab {
  id: string;
  label: string;
  content: ReactNode;
}

export interface PhoneShellProps {
  appName: string;
  docName?: string;
  dirty?: boolean;
  /** File page entries (New, Open, Save...). */
  menu: PhoneMenuItem[];
  /** Top bar buttons between the title and the ribbon toggle (e.g. Undo, Redo, Present). */
  actions?: ReactNode;
  /** Ribbon tabs shown in the bottom sheet (Home, Insert, ...). */
  tabs?: PhoneTab[];
  /** Compact context bar shown when the ribbon sheet is closed. */
  toolbar?: ReactNode;
  /** Optional strip under the top bar (e.g. a formula bar). */
  topStrip?: ReactNode;
  /** Optional strip above the bottom toolbar/ribbon (e.g. sheet tabs, slide thumbnails). */
  bottomStrip?: ReactNode;
  /** Overrides the app accent colour (app chip, active states). */
  accentColor?: string;
  /** The app's chip in the top bar (defaults to the first letter of appName). */
  appIcon?: ReactNode;
  children: ReactNode;
}

/**
 * Office-style phone layout: a coloured top bar (File, document name, undo/redo,
 * ribbon toggle), the document in the middle, and a ribbon that opens as a
 * bottom sheet with a tab picker and command rows. When the sheet is closed a
 * small context toolbar sits at the bottom.
 */
export function PhoneShell({ appName, docName, dirty, menu, actions, tabs, toolbar, topStrip, bottomStrip, accentColor, appIcon, children }: PhoneShellProps) {
  const [fileOpen, setFileOpen] = useState(false);
  const [ribbonOpen, setRibbonOpen] = useState(false);
  const [tabId, setTabId] = useState<string | undefined>(tabs?.[0]?.id);
  const [pickTab, setPickTab] = useState(false);
  const tab = tabs?.find((t) => t.id === tabId) ?? tabs?.[0];

  return (
    <div className="os-phone" style={accentColor ? ({ "--accent": accentColor } as CSSProperties) : undefined}>
      <div className="os-phone-bar">
        <button className="os-phone-iconbtn" aria-label="File" title="File" onClick={() => setFileOpen(true)}><Icon name="menu" size={22} /></button>
        <span className="os-appchip">{appIcon ?? appName.slice(0, 1)}</span>
        <div className="os-phone-title">
          <span className="os-phone-app">{appName}</span>
          {docName && <span className={"os-phone-doc" + (dirty ? " os-dirty" : "")}>{docName}</span>}
        </div>
        {actions}
        {tabs && tabs.length > 0 && (
          <button className={"os-phone-iconbtn" + (ribbonOpen ? " on" : "")} aria-label="Show ribbon" title="Ribbon" onClick={() => setRibbonOpen((o) => !o)}>
            <Icon name="edit" size={22} />
          </button>
        )}
      </div>

      {topStrip}
      <div className="os-phone-body">{children}</div>
      {bottomStrip}

      {ribbonOpen && tab ? (
        <div className="os-phone-ribbon">
          <div className="os-phone-ribbon-head">
            <button className="os-phone-tabpick" onClick={() => setPickTab((p) => !p)}>
              {tab.label} <span className="os-phone-caret"><Icon name={pickTab ? "chevronUp" : "chevronDown"} size={14} /></span>
            </button>
            <button className="os-phone-iconbtn small" aria-label="Hide ribbon" onClick={() => { setRibbonOpen(false); setPickTab(false); }}><Icon name="chevronDown" size={22} /></button>
          </div>
          <div className="os-phone-ribbon-body">
            {pickTab ? (
              tabs!.map((t) => (
                <button key={t.id} className={"os-phone-cmd" + (t.id === tab.id ? " active" : "")} onClick={() => { setTabId(t.id); setPickTab(false); }}>
                  <span className="os-phone-cmd-label">{t.label}</span>
                  {t.id === tab.id && <span>✓</span>}
                </button>
              ))
            ) : (
              tab.content
            )}
          </div>
        </div>
      ) : (
        toolbar && (
          <div className="os-phone-toolbar">
            {toolbar}
            {tabs && tabs.length > 0 && <PhoneButton icon={<Icon name="chevronUp" size={22} />} label="More" onClick={() => setRibbonOpen(true)} />}
          </div>
        )
      )}

      {fileOpen && (
        <div className="os-phone-file">
          <div className="os-phone-file-bar">
            <button className="os-phone-iconbtn" aria-label="Back" onClick={() => setFileOpen(false)}><Icon name="back" size={22} /></button>
            <span className="os-phone-file-title">File</span>
          </div>
          <div className="os-phone-file-list">
            {menu.map((m) => (
              <button
                key={m.label}
                className="os-phone-cmd"
                disabled={m.disabled}
                onClick={() => {
                  setFileOpen(false);
                  m.onClick();
                }}
              >
                <span className="os-phone-cmd-icon">{typeof m.icon === "string" && /^[a-z][A-Za-z]+$/.test(m.icon) ? <Icon name={m.icon} size={22} /> : m.icon}</span>
                <span className="os-phone-cmd-label">{m.label}</span>
              </button>
            ))}
          </div>
        </div>
      )}
    </div>
  );
}

/** Icon-over-label button for the compact bottom toolbar. */
export function PhoneButton({ icon, label, onClick, disabled, active }: { icon: ReactNode; label: string; onClick: () => void; disabled?: boolean; active?: boolean }) {
  return (
    <button
      className={"os-phone-btn" + (active ? " active" : "")}
      disabled={disabled}
      onPointerDown={(e) => e.preventDefault() /* keep the text editor focused */}
      onClick={onClick}
    >
      <span className="os-phone-btn-icon">{iconOf(icon, 22)}</span>
      <span className="os-phone-btn-label">{label}</span>
    </button>
  );
}

/** A full-width ribbon command row: icon, label, optional detail/chevron. */
export function PhoneCmd({ icon, label, detail, onClick, disabled, active }: { icon?: ReactNode; label: string; detail?: ReactNode; onClick: () => void; disabled?: boolean; active?: boolean }) {
  return (
    <button className={"os-phone-cmd" + (active ? " active" : "")} disabled={disabled} onPointerDown={(e) => e.preventDefault()} onClick={onClick}>
      <span className="os-phone-cmd-icon">{iconOf(icon, 22)}</span>
      <span className="os-phone-cmd-label">{label}</span>
      {detail != null && <span className="os-phone-cmd-detail">{detail}</span>}
    </button>
  );
}

/** A row of square toggle buttons (e.g. B I U S, alignment). */
export function PhoneIconRow({ children }: { children: ReactNode }) {
  return <div className="os-phone-iconrow">{children}</div>;
}

export function PhoneIconBtn({ icon, label, onClick, disabled, active }: { icon: ReactNode; label: string; onClick: () => void; disabled?: boolean; active?: boolean }) {
  return (
    <button className={"os-phone-sq" + (active ? " active" : "")} aria-label={label} title={label} disabled={disabled} onPointerDown={(e) => e.preventDefault()} onClick={onClick}>
      {iconOf(icon, 20)}
    </button>
  );
}

/** A wrapping grid of PhoneButtons (icon over label) inside a ribbon tab. */
export function PhoneGrid({ children }: { children: ReactNode }) {
  return <div className="os-phone-grid">{children}</div>;
}

/** Section heading inside a ribbon tab. */
export function PhoneGroup({ title, children }: { title?: string; children: ReactNode }) {
  return (
    <div className="os-phone-group">
      {title && <div className="os-phone-group-title">{title}</div>}
      {children}
    </div>
  );
}

/** Strings that look like icon names ("bold", "newSlide") become our SVG icons; anything else renders as given. */
function iconOf(icon: ReactNode, size: number): ReactNode {
  return typeof icon === "string" && /^[a-z][A-Za-z]+$/.test(icon) ? <Icon name={icon} size={size} /> : icon;
}
