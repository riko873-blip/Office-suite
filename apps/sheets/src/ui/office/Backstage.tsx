/** Excel-style File page (backstage). Sheets-only for now. */
import { useEffect, useState, type ReactNode } from "react";
import { Icon } from "@office/ui";

// ---- backstage (File) -------------------------------------------------------------------

export interface BackstagePage { id: string; label: string; icon: ReactNode; content?: ReactNode; onClick?: () => void; separatorBefore?: boolean }

export function Backstage({ appName, pages, initial, onClose }: { appName: string; pages: BackstagePage[]; initial?: string; onClose(): void }) {
  const [cur, setCur] = useState(initial ?? pages.find((p) => p.content)?.id);
  const page = pages.find((p) => p.id === cur);
  useEffect(() => {
    const k = (e: KeyboardEvent) => { if (e.key === "Escape") onClose(); };
    window.addEventListener("keydown", k);
    return () => window.removeEventListener("keydown", k);
  }, [onClose]);
  return (
    <div className="ox-backstage">
      <nav className="ox-bs-nav">
        <button className="ox-bs-back" onClick={onClose} aria-label="Back"><Icon name="chevronLeft" size={20} /></button>
        <div className="ox-bs-app">{appName}</div>
        {pages.map((p) => (
          <div key={p.id}>
            {p.separatorBefore && <div className="ox-bs-sep" />}
            <button className={"ox-bs-item" + (p.id === cur ? " on" : "")} onClick={() => (p.content ? setCur(p.id) : (onClose(), p.onClick?.()))}>
              <span className="ox-bs-icon">{p.icon}</span>
              {p.label}
            </button>
          </div>
        ))}
      </nav>
      <main className="ox-bs-main">
        {page && <h1>{page.label}</h1>}
        {page?.content}
      </main>
    </div>
  );
}
