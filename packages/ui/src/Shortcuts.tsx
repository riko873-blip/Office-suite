import { useMemo, useState } from "react";
import { Dialog } from "./Dialog";

export interface ShortcutSection {
  title: string;
  /** [keys, what they do] */
  items: [string, string][];
}

/** A searchable list of an app's keyboard shortcuts (Help > Keyboard shortcuts). */
export function ShortcutsDialog({ app, sections, onClose }: { app: string; sections: ShortcutSection[]; onClose: () => void }) {
  const [q, setQ] = useState("");
  const shown = useMemo(() => {
    const w = q.toLowerCase().trim();
    if (!w) return sections;
    return sections
      .map((s) => ({ ...s, items: s.items.filter(([k, d]) => (k + " " + d).toLowerCase().includes(w)) }))
      .filter((s) => s.items.length);
  }, [q, sections]);
  return (
    <Dialog title={`${app} keyboard shortcuts`} actions={[{ label: "Close", primary: true, onClick: onClose }]} onClose={onClose}>
      <input className="os-input os-shortcuts-search" autoFocus placeholder="Search shortcuts" aria-label="Search shortcuts" value={q} onChange={(e) => setQ(e.target.value)} />
      <div className="os-shortcuts">
        {shown.map((s) => (
          <section key={s.title}>
            <h3>{s.title}</h3>
            <table>
              <tbody>
                {s.items.map(([k, d]) => (
                  <tr key={k + d}>
                    <td>{d}</td>
                    <td>
                      {k.split(" or ").map((alt, i) => (
                        <span key={alt}>
                          {i > 0 && <span className="os-kbd-or"> or </span>}
                          {alt.split("+").map((part, j) => (
                            <span key={j}>
                              {j > 0 && "+"}
                              <kbd>{part}</kbd>
                            </span>
                          ))}
                        </span>
                      ))}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </section>
        ))}
        {!shown.length && <p className="os-muted">No shortcut matches "{q}".</p>}
      </div>
    </Dialog>
  );
}
