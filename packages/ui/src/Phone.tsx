import { useEffect, useState, type ReactNode } from "react";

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
  onClick: () => void;
  disabled?: boolean;
}

export interface PhoneShellProps {
  appName: string;
  docName?: string;
  dirty?: boolean;
  menu: PhoneMenuItem[];
  /** Buttons in the top bar to the right of the title (e.g. Undo, Present). */
  actions?: ReactNode;
  /** Bottom toolbar (scrolls sideways). */
  toolbar?: ReactNode;
  children: ReactNode;
}

/** Phone layout: top bar with a menu sheet, full-width content, bottom toolbar with big touch targets. */
export function PhoneShell({ appName, docName, dirty, menu, actions, toolbar, children }: PhoneShellProps) {
  const [open, setOpen] = useState(false);
  return (
    <div className="os-phone">
      <div className="os-phone-bar">
        <button className="os-phone-iconbtn" aria-label="Menu" onClick={() => setOpen(true)}>☰</button>
        <div className="os-phone-title">
          <span className="os-phone-app">{appName}</span>
          {docName && <span className={"os-phone-doc" + (dirty ? " os-dirty" : "")}>{docName}</span>}
        </div>
        {actions}
      </div>
      <div className="os-phone-body">{children}</div>
      {toolbar && <div className="os-phone-toolbar">{toolbar}</div>}
      {open && (
        <div className="os-phone-sheet-backdrop" onClick={() => setOpen(false)}>
          <div className="os-phone-sheet" onClick={(e) => e.stopPropagation()}>
            <div className="os-phone-sheet-title">{appName}</div>
            {menu.map((m) => (
              <button
                key={m.label}
                disabled={m.disabled}
                onClick={() => {
                  setOpen(false);
                  m.onClick();
                }}
              >
                {m.label}
              </button>
            ))}
          </div>
        </div>
      )}
    </div>
  );
}

export function PhoneButton({ icon, label, onClick, disabled, active }: { icon: ReactNode; label: string; onClick: () => void; disabled?: boolean; active?: boolean }) {
  return (
    <button
      className={"os-phone-btn" + (active ? " active" : "")}
      disabled={disabled}
      onPointerDown={(e) => e.preventDefault() /* keep the text editor focused */}
      onClick={onClick}
    >
      <span className="os-phone-btn-icon">{icon}</span>
      <span className="os-phone-btn-label">{label}</span>
    </button>
  );
}
