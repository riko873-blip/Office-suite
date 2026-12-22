import { useEffect, useRef, useState, type ReactNode, type MouseEvent } from "react";
import { Icon } from "./icons";
import { DropMenu, type MenuEntry } from "./Menu";

export interface RibbonTabDef {
  id: string;
  label: string;
  content: ReactNode;
  /** Contextual tabs (e.g. Table Design) are drawn in the accent colour. */
  contextual?: boolean;
}

export interface RibbonProps {
  tabs: RibbonTabDef[];
  /** Called when the File tab is clicked (backstage / file menu). */
  onFile?: () => void;
  initialTab?: string;
  /** Controlled active tab (optional). */
  activeTab?: string;
  onTabChange?: (id: string) => void;
  /** Extra controls at the right end of the tab row (Comments, Share…). */
  tabRowEnd?: ReactNode;
}

/**
 * Office-style ribbon: a light tab row with an accent underline on the active
 * tab, and the commands on a white rounded card. Double-click a tab (or use the
 * chevron) to collapse the ribbon to its tabs.
 */
export function Ribbon({ tabs, onFile, initialTab, activeTab, onTabChange, tabRowEnd }: RibbonProps) {
  const [own, setOwn] = useState(initialTab ?? tabs[0]?.id);
  const [collapsed, setCollapsed] = useState(false);
  const [peek, setPeek] = useState(false);
  const active = activeTab ?? own;
  const current = tabs.find((t) => t.id === active) ?? tabs[0];
  const select = (id: string) => {
    setOwn(id);
    onTabChange?.(id);
    if (collapsed) setPeek(id !== current?.id || !peek);
  };
  const showBody = !collapsed || peek;
  // Ctrl+F1 collapses or pins the ribbon, as in Office.
  useEffect(() => {
    const key = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key === "F1") {
        e.preventDefault();
        setCollapsed((c) => !c);
        setPeek(false);
      }
    };
    window.addEventListener("keydown", key);
    return () => window.removeEventListener("keydown", key);
  }, []);
  return (
    <div className={"os-ribbon" + (collapsed ? " collapsed" : "")}>
      <div className="os-ribbon-tabs" role="tablist">
        {onFile && (
          <button className="os-ribbon-tab file" onClick={onFile}>
            File
          </button>
        )}
        {tabs.map((t) => (
          <button
            key={t.id}
            role="tab"
            aria-selected={t.id === current?.id}
            className={"os-ribbon-tab" + (t.id === current?.id && showBody ? " active" : "") + (t.contextual ? " contextual" : "")}
            onClick={() => select(t.id)}
            onDoubleClick={() => { setCollapsed((c) => !c); setPeek(false); }}
          >
            {t.label}
          </button>
        ))}
        <span className="os-ribbon-tabs-end">{tabRowEnd}</span>
      </div>
      {showBody && (
        <div className={"os-ribbon-card" + (peek ? " peek" : "")} role="tabpanel" onClick={() => peek && setTimeout(() => setPeek(false), 0)}>
          <div className="os-ribbon-body">{current?.content}</div>
          <button
            className="os-ribbon-collapse"
            title={collapsed ? "Always show the ribbon" : "Collapse the ribbon (Ctrl+F1)"}
            aria-label={collapsed ? "Pin the ribbon" : "Collapse the ribbon"}
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => { setCollapsed((c) => !c); setPeek(false); }}
          >
            <Icon name={collapsed ? "chevronDown" : "chevronUp"} size={14} />
          </button>
        </div>
      )}
    </div>
  );
}

export interface RibbonGroupProps {
  label: string;
  children: ReactNode;
  /** Shows the small corner arrow that opens the group's full dialog. */
  onLauncher?: () => void;
  launcherTitle?: string;
}

export function RibbonGroup({ label, children, onLauncher, launcherTitle }: RibbonGroupProps) {
  return (
    <div className="os-ribbon-group" role="group" aria-label={label}>
      <div className="os-ribbon-group-items">{children}</div>
      <div className="os-ribbon-group-label">
        <span>{label}</span>
        {onLauncher && (
          <button className="os-ribbon-launcher" title={launcherTitle ?? `More ${label} options`} aria-label={launcherTitle ?? `More ${label} options`} onMouseDown={(e) => e.preventDefault()} onClick={onLauncher}>
            <Icon name="launcher" size={11} />
          </button>
        )}
      </div>
    </div>
  );
}

/** Stacks small buttons in rows inside a group (Office puts 2–3 rows of small buttons next to large ones). */
export function RibbonStack({ children, rows = 3 }: { children: ReactNode; rows?: 2 | 3 }) {
  return <div className={"os-ribbon-stack rows-" + rows}>{children}</div>;
}

/** A row of small buttons that belong together (B I U, alignment). */
export function RibbonRow({ children }: { children: ReactNode }) {
  return <div className="os-ribbon-row">{children}</div>;
}

export interface RibbonButtonProps {
  label: string;
  /** An icon name from our set, or any node. */
  icon?: string | ReactNode;
  large?: boolean;
  pressed?: boolean;
  disabled?: boolean;
  title?: string;
  /** Hide the text label (icon-only small button). */
  iconOnly?: boolean;
  /** Colour bar for icons such as font colour, fill and highlight. */
  swatch?: string;
  onClick?: (e: MouseEvent<HTMLButtonElement>) => void;
  /** Adds a caret; clicking opens this menu (or, with `split`, only the caret does). */
  menu?: MenuEntry[] | (() => MenuEntry[]);
  /** Free content for the menu (colour grid, gallery). Receives a close function. */
  menuContent?: (close: () => void) => ReactNode;
  /** The main part runs onClick and a separate caret opens the menu. */
  split?: boolean;
}

export function RibbonButton({ label, icon, large, pressed, disabled, title, iconOnly, swatch, onClick, menu, menuContent, split }: RibbonButtonProps) {
  const ref = useRef<HTMLSpanElement>(null);
  const [open, setOpen] = useState(false);
  const hasMenu = !!menu || !!menuContent;
  const iconEl = icon == null ? null : typeof icon === "string" ? <Icon name={icon} size={large ? 32 : 18} swatch={swatch} /> : icon;
  const openMenu = () => setOpen((o) => !o);
  const tip = title ?? label;
  const main = (
    <button
      className={"os-btn" + (large ? " large" : "") + (pressed ? " pressed" : "") + (hasMenu && !split ? " has-menu" : "") + (iconOnly ? " icon-only" : "")}
      disabled={disabled}
      title={tip}
      aria-label={iconOnly ? label : undefined}
      aria-pressed={pressed}
      aria-haspopup={hasMenu && !split ? "menu" : undefined}
      aria-expanded={hasMenu && !split ? open : undefined}
      onMouseDown={(e) => e.preventDefault() /* keep text selection / focus in editor */}
      onClick={(e) => (hasMenu && !split ? openMenu() : onClick?.(e))}
    >
      {iconEl != null && <span className="os-icon">{iconEl}</span>}
      {!iconOnly && !(split && large && hasMenu) && <span className="os-btn-label">{label}{hasMenu && !split && large && <Icon name="chevronDown" size={10} />}</span>}
      {hasMenu && !split && !large && <span className="os-caret"><Icon name="chevronDown" size={10} /></span>}
    </button>
  );
  return (
    <span ref={ref} className={"os-btnwrap" + (split ? " split" : "") + (large ? " large" : "")}>
      {main}
      {split && hasMenu && (
        <button className={"os-btn os-split-caret" + (large ? " large" : "")} disabled={disabled} title={`${tip} options`} aria-label={`${label} options`} aria-haspopup="menu" aria-expanded={open} onMouseDown={(e) => e.preventDefault()} onClick={openMenu}>
          {large && <span className="os-btn-label">{label}</span>}
          <Icon name="chevronDown" size={10} />
        </button>
      )}
      {open && ref.current && (
        <DropMenu
          anchor={ref.current.getBoundingClientRect()}
          items={typeof menu === "function" ? menu() : menu}
          content={menuContent?.(() => setOpen(false))}
          onClose={() => setOpen(false)}
        />
      )}
    </span>
  );
}

/** A labelled drop-down box (font name, font size, number format) sized like Office's. */
export function RibbonSelect({ value, options, onChange, width = 120, disabled, title, placeholder }: {
  value: string;
  options: { value: string; label?: string }[];
  onChange: (v: string) => void;
  width?: number;
  disabled?: boolean;
  title?: string;
  placeholder?: string;
}) {
  return (
    <select className="os-select" style={{ width }} disabled={disabled} title={title} value={value} onChange={(e) => onChange(e.target.value)}>
      {value === "" && <option value="">{placeholder ?? ""}</option>}
      {options.map((o) => (
        <option key={o.value} value={o.value}>{o.label ?? o.value}</option>
      ))}
    </select>
  );
}
