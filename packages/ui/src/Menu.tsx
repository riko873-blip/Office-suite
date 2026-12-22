import { useEffect, useLayoutEffect, useRef, useState, type ReactNode } from "react";
import { createPortal } from "react-dom";
import { Icon } from "./icons";

export interface MenuItemDef {
  label: string;
  /** An icon name from our set, or any node. */
  icon?: string | ReactNode;
  shortcut?: string;
  onClick?: () => void;
  disabled?: boolean;
  checked?: boolean;
  /** Smaller grey text under the label. */
  description?: string;
  submenu?: MenuEntry[];
}

export type MenuEntry = MenuItemDef | "separator" | { heading: string } | { content: ReactNode };

export type MenuAnchor = DOMRect | { x: number; y: number };

export interface DropMenuProps {
  anchor: MenuAnchor;
  items?: MenuEntry[];
  /** Free content (colour grids, galleries) shown above the items. */
  content?: ReactNode;
  onClose: () => void;
  /** Align the menu's right edge with the anchor's right edge. */
  alignRight?: boolean;
  minWidth?: number;
}

function iconNode(icon: MenuItemDef["icon"]) {
  if (icon == null) return null;
  return typeof icon === "string" ? <Icon name={icon} size={18} /> : icon;
}

/**
 * Office-style drop-down menu: icons, shortcuts, separators, check marks and
 * submenus. Rendered in a portal and kept on screen. Closes on outside
 * pointer-down, Escape, or after an item runs.
 */
export function DropMenu({ anchor, items = [], content, onClose, alignRight, minWidth = 200 }: DropMenuProps) {
  const ref = useRef<HTMLDivElement>(null);
  const [pos, setPos] = useState<{ left: number; top: number } | null>(null);
  const [open, setOpen] = useState<number | null>(null);
  const [active, setActive] = useState<number>(-1);

  useLayoutEffect(() => {
    const el = ref.current;
    if (!el) return;
    const r = el.getBoundingClientRect();
    const a = "width" in anchor ? anchor : { left: anchor.x, right: anchor.x, top: anchor.y, bottom: anchor.y, width: 0, height: 0 };
    let left = alignRight ? a.right - r.width : a.left;
    let top = a.bottom;
    if (left + r.width > window.innerWidth - 4) left = window.innerWidth - r.width - 4;
    if (left < 4) left = 4;
    if (top + r.height > window.innerHeight - 4) top = Math.max(4, ("top" in a ? a.top : top) - r.height);
    setPos({ left, top });
  }, [anchor, alignRight]);

  useEffect(() => {
    const down = (e: PointerEvent) => {
      if (!(e.target as HTMLElement).closest?.(".os-menu")) onClose();
    };
    const key = (e: KeyboardEvent) => {
      const selectable = items.map((it, i) => (typeof it === "object" && "label" in it && !it.disabled ? i : -1)).filter((i) => i >= 0);
      if (e.key === "Escape") { e.preventDefault(); onClose(); }
      else if (e.key === "ArrowDown" || e.key === "ArrowUp") {
        e.preventDefault();
        const at = selectable.indexOf(active);
        const next = e.key === "ArrowDown" ? selectable[(at + 1) % selectable.length] : selectable[(at - 1 + selectable.length) % selectable.length];
        setActive(next ?? -1);
      } else if (e.key === "Enter" && active >= 0) {
        e.preventDefault();
        const it = items[active] as MenuItemDef;
        if (it.submenu) setOpen(active);
        else { onClose(); it.onClick?.(); }
      }
    };
    const t = setTimeout(() => window.addEventListener("pointerdown", down, true));
    window.addEventListener("keydown", key, true);
    return () => {
      clearTimeout(t);
      window.removeEventListener("pointerdown", down, true);
      window.removeEventListener("keydown", key, true);
    };
  }, [items, active, onClose]);

  const itemRefs = useRef<(HTMLButtonElement | null)[]>([]);

  return createPortal(
    <div
      ref={ref}
      className="os-menu"
      role="menu"
      style={{ left: pos?.left ?? -9999, top: pos?.top ?? -9999, minWidth }}
      onPointerDown={(e) => e.preventDefault() /* keep focus in the document */}
    >
      {content}
      {items.map((it, i) => {
        if (it === "separator") return <div key={i} className="os-menu-sep" role="separator" />;
        if ("heading" in it) return <div key={i} className="os-menu-heading">{it.heading}</div>;
        if ("content" in it) return <div key={i}>{it.content}</div>;
        return (
          <span key={i} style={{ display: "contents" }}>
          <button
            ref={(el) => { itemRefs.current[i] = el; }}
            role={it.checked != null ? "menuitemcheckbox" : "menuitem"}
            aria-checked={it.checked}
            className={"os-menu-item" + (active === i ? " active" : "") + (open === i ? " open" : "")}
            disabled={it.disabled}
            onPointerEnter={() => { setActive(i); setOpen(it.submenu ? i : null); }}
            onClick={() => {
              if (it.submenu) return setOpen(open === i ? null : i);
              onClose();
              it.onClick?.();
            }}
          >
            <span className="os-menu-check">{it.checked ? <Icon name="check" size={14} /> : null}</span>
            <span className="os-menu-icon">{iconNode(it.icon)}</span>
            <span className="os-menu-label">
              {it.label}
              {it.description && <span className="os-menu-desc">{it.description}</span>}
            </span>
            {it.shortcut && <span className="os-menu-shortcut">{it.shortcut}</span>}
            {it.submenu && <span className="os-menu-sub"><Icon name="chevronRight" size={12} /></span>}
          </button>
          {it.submenu && open === i && itemRefs.current[i] && (
            <SubMenu anchor={itemRefs.current[i]!.getBoundingClientRect()} items={it.submenu} onDone={onClose} />
          )}
          </span>
        );
      })}
    </div>,
    document.body,
  );
}

function SubMenu({ anchor, items, onDone }: { anchor: DOMRect; items: MenuEntry[]; onDone: () => void }) {
  // A submenu opens to the right of its item (or the left when there is no room).
  const right = anchor.right + 220 < window.innerWidth;
  const r = { x: right ? anchor.right - 2 : anchor.left - 220, y: anchor.top - 4 };
  return <DropMenu anchor={r} items={items} onClose={onDone} />;
}

/** A DropMenu opened at the pointer, for right-click menus. */
export function ContextMenu(props: Omit<DropMenuProps, "anchor"> & { x: number; y: number }) {
  const { x, y, ...rest } = props;
  return <DropMenu anchor={{ x, y }} {...rest} />;
}

/** Office-style colour picker content for a DropMenu: theme row, standard colours, automatic/none. */
export function ColorGrid({ onPick, noneLabel, automaticLabel }: { onPick: (hex: string | null) => void; noneLabel?: string; automaticLabel?: string }) {
  const theme = ["#ffffff", "#000000", "#e7e6e6", "#44546a", "#4472c4", "#ed7d31", "#a5a5a5", "#ffc000", "#5b9bd5", "#70ad47"];
  const tint = (hex: string, k: number) => {
    const n = parseInt(hex.slice(1), 16);
    const ch = [(n >> 16) & 255, (n >> 8) & 255, n & 255].map((c) => Math.round(k > 0 ? c + (255 - c) * k : c * (1 + k)));
    return "#" + ch.map((c) => c.toString(16).padStart(2, "0")).join("");
  };
  const shades = [0.8, 0.6, 0.4, -0.25, -0.5];
  const standard = ["#c00000", "#ff0000", "#ffc000", "#ffff00", "#92d050", "#00b050", "#00b0f0", "#0070c0", "#002060", "#7030a0"];
  const sw = (c: string) => (
    <button key={c} className="os-swatch" style={{ background: c }} title={c} aria-label={c} onClick={() => onPick(c)} />
  );
  return (
    <div className="os-colorgrid">
      {automaticLabel && <button className="os-menu-item" onClick={() => onPick(null)}><span className="os-menu-check" /><span className="os-swatch auto" /> <span className="os-menu-label">{automaticLabel}</span></button>}
      <div className="os-menu-heading">Theme Colours</div>
      <div className="os-colorrow">{theme.map(sw)}</div>
      <div className="os-colorcols">
        {theme.map((c) => (
          <div key={c} className="os-colorcol">{shades.map((k) => sw(tint(c, k)))}</div>
        ))}
      </div>
      <div className="os-menu-heading">Standard Colours</div>
      <div className="os-colorrow">{standard.map(sw)}</div>
      {noneLabel && <button className="os-menu-item" onClick={() => onPick(null)}><span className="os-menu-check" /><span className="os-menu-label">{noneLabel}</span></button>}
    </div>
  );
}
