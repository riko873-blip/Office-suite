import { useState, type ReactNode } from "react";
import { Icon } from "./icons";

/**
 * Office-mobile-style command surface: a collapsed bar with the current tab's
 * most-used commands, expanding to the full tab, with a tab picker.
 * Shaped to match packages/ui's PhoneShell ribbon so the apps can share it.
 */
export interface RibbonButton {
  id: string;
  label: string;
  icon: ReactNode;
  active?: boolean;
  disabled?: boolean;
  onTap: () => void;
}
export interface RibbonCustom {
  id: string;
  custom: ReactNode;
  wide?: boolean;
}
export type RibbonItem = RibbonButton | RibbonCustom;
export interface RibbonGroup {
  label: string;
  items: RibbonItem[];
}
export interface RibbonTab {
  id: string;
  label: string;
  /** Shown in the collapsed bar. */
  quick: RibbonItem[];
  groups: RibbonGroup[];
}

const isCustom = (i: RibbonItem): i is RibbonCustom => "custom" in i;

function Item({ item, labelled }: { item: RibbonItem; labelled: boolean }) {
  if (isCustom(item)) return <div className={`rb-custom ${item.wide ? "wide" : ""}`}>{item.custom}</div>;
  return (
    <button
      className={`rb-btn ${item.active ? "on" : ""} ${labelled ? "labelled" : ""}`}
      disabled={item.disabled}
      aria-label={item.label}
      aria-pressed={item.active}
      title={item.label}
      // Keep the editor's selection and keyboard while tapping commands.
      onMouseDown={(e) => e.preventDefault()}
      onClick={item.onTap}
    >
      <span className="rb-icon">{item.icon}</span>
      {labelled && <span className="rb-label">{item.label}</span>}
    </button>
  );
}

export function PhoneRibbon({ tabs, hidden }: { tabs: RibbonTab[]; hidden?: boolean }) {
  const [tabId, setTabId] = useState(tabs[0].id);
  const [expanded, setExpanded] = useState(false);
  const [picking, setPicking] = useState(false);
  const tab = tabs.find((t) => t.id === tabId) ?? tabs[0];
  if (hidden) return null;

  return (
    <div className={`rb ${expanded ? "expanded" : ""}`}>
      {picking && (
        <div className="rb-picker" role="menu">
          {tabs.map((t) => (
            <button
              key={t.id}
              role="menuitemradio"
              aria-checked={t.id === tab.id}
              className={`rb-pick ${t.id === tab.id ? "on" : ""}`}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => {
                setTabId(t.id);
                setPicking(false);
                setExpanded(true);
              }}
            >
              {t.label}
            </button>
          ))}
        </div>
      )}
      <div className="rb-bar">
        <button className="rb-tab" onMouseDown={(e) => e.preventDefault()} onClick={() => setPicking((p) => !p)} aria-haspopup="menu">
          {tab.label} <span className="rb-caret">▾</span>
        </button>
        {!expanded && (
          <div className="rb-quick">
            {tab.quick.map((i) => (
              <Item key={i.id} item={i} labelled={false} />
            ))}
          </div>
        )}
        {expanded && <div className="rb-spacer" />}
        <button className="rb-toggle" aria-label={expanded ? "Collapse" : "Expand"} onMouseDown={(e) => e.preventDefault()} onClick={() => { setExpanded((x) => !x); setPicking(false); }}>
          {expanded ? Icon.chevronDown : Icon.chevronUp}
        </button>
      </div>
      {expanded && (
        <div className="rb-body">
          {tab.groups.map((g) => (
            <section key={g.label} className="rb-group">
              <h3>{g.label}</h3>
              <div className="rb-grid">
                {g.items.map((i) => (
                  <Item key={i.id} item={i} labelled />
                ))}
              </div>
            </section>
          ))}
        </div>
      )}
    </div>
  );
}
