import { useState, type ReactNode, type MouseEvent } from "react";

export interface RibbonTabDef {
  id: string;
  label: string;
  content: ReactNode;
}

export interface RibbonProps {
  tabs: RibbonTabDef[];
  /** Called when the File tab is clicked (backstage / file menu). */
  onFile?: () => void;
  initialTab?: string;
}

export function Ribbon({ tabs, onFile, initialTab }: RibbonProps) {
  const [active, setActive] = useState(initialTab ?? tabs[0]?.id);
  const current = tabs.find((t) => t.id === active) ?? tabs[0];
  return (
    <div className="os-ribbon">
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
            className={"os-ribbon-tab" + (t.id === current?.id ? " active" : "")}
            onClick={() => setActive(t.id)}
          >
            {t.label}
          </button>
        ))}
      </div>
      <div className="os-ribbon-body" role="tabpanel">
        {current?.content}
      </div>
    </div>
  );
}

export function RibbonGroup({ label, children }: { label: string; children: ReactNode }) {
  return (
    <div className="os-ribbon-group">
      <div className="os-ribbon-group-items">{children}</div>
      <div className="os-ribbon-group-label">{label}</div>
    </div>
  );
}

export interface RibbonButtonProps {
  label: string;
  icon?: ReactNode;
  large?: boolean;
  pressed?: boolean;
  disabled?: boolean;
  title?: string;
  /** Hide the text label (icon-only small button). */
  iconOnly?: boolean;
  onClick?: (e: MouseEvent<HTMLButtonElement>) => void;
}

export function RibbonButton({ label, icon, large, pressed, disabled, title, iconOnly, onClick }: RibbonButtonProps) {
  return (
    <button
      className={"os-btn" + (large ? " large" : "") + (pressed ? " pressed" : "")}
      disabled={disabled}
      title={title ?? label}
      aria-pressed={pressed}
      onMouseDown={(e) => e.preventDefault() /* keep text selection / focus in editor */}
      onClick={onClick}
    >
      {icon != null && <span className="os-icon">{icon}</span>}
      {!iconOnly && <span>{label}</span>}
    </button>
  );
}
