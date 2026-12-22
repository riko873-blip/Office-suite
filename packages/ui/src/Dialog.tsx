import { useEffect, type ReactNode } from "react";

export interface DialogAction {
  label: string;
  primary?: boolean;
  onClick: () => void;
}

export function Dialog({ title, children, actions, onClose }: { title: string; children: ReactNode; actions: DialogAction[]; onClose: () => void }) {
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => e.key === "Escape" && onClose();
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [onClose]);
  return (
    <div className="os-dialog-backdrop" onMouseDown={(e) => e.target === e.currentTarget && onClose()}>
      <div className="os-dialog" role="dialog" aria-label={title}>
        <div className="os-dialog-title">{title}</div>
        <div className="os-dialog-content">{children}</div>
        <div className="os-dialog-actions">
          {actions.map((a) => (
            <button key={a.label} className={"os-btn" + (a.primary ? " primary" : "")} onClick={a.onClick}>
              {a.label}
            </button>
          ))}
        </div>
      </div>
    </div>
  );
}
