import { Icon } from "./icons";

export interface RecentFile {
  name: string;
  path: string;
  at: number;
}

const KEY = "docs.recent";

export function loadRecent(): RecentFile[] {
  try {
    return JSON.parse(localStorage.getItem(KEY) ?? "[]") as RecentFile[];
  } catch {
    return [];
  }
}

export function rememberRecent(name: string, path: string | null): void {
  if (!path) return;
  const list = [{ name, path, at: Date.now() }, ...loadRecent().filter((r) => r.path !== path)].slice(0, 15);
  localStorage.setItem(KEY, JSON.stringify(list));
}

function when(t: number): string {
  const d = new Date(t);
  const today = new Date();
  return d.toDateString() === today.toDateString() ? d.toLocaleTimeString([], { hour: "numeric", minute: "2-digit" }) : d.toLocaleDateString();
}

/** Full-screen file page ("backstage"): new, open, save, recent. */
export function FilePage(props: {
  onClose: () => void;
  onNew: () => void;
  onOpen: () => void;
  onOpenRecent: (r: RecentFile) => void;
  onSave: () => void;
  onSaveAs: () => void;
  /** Extra rows (Print, Export as PDF...). */
  extra?: { label: string; icon: React.ReactNode; onClick: () => void }[];
  status: string;
}) {
  const recent = loadRecent();
  const act = (fn: () => void) => () => {
    props.onClose();
    fn();
  };
  return (
    <div className="fp" role="dialog" aria-label="File">
      <header className="fp-top">
        <button className="pb" aria-label="Back" onClick={props.onClose}>{Icon.back}</button>
        <div className="fp-title">Docs</div>
      </header>
      <div className="fp-body">
        <button className="fp-new" onClick={act(props.onNew)}>
          <span className="fp-blank" />
          <span>Blank document</span>
        </button>
        <div className="fp-actions">
          <button className="fp-row" onClick={act(props.onOpen)}><span className="rb-icon">{Icon.open}</span>Open</button>
          <button className="fp-row" onClick={act(props.onSave)}><span className="rb-icon">{Icon.save}</span>Save</button>
          <button className="fp-row" onClick={act(props.onSaveAs)}><span className="rb-icon">{Icon.saveAs}</span>Save a copy</button>
          {props.extra?.map((x) => (
            <button key={x.label} className="fp-row" onClick={act(x.onClick)}><span className="rb-icon">{x.icon}</span>{x.label}</button>
          ))}
        </div>
        <h3 className="fp-h">Recent</h3>
        {recent.length === 0 && <div className="fp-empty">Documents you open or save will appear here.</div>}
        {recent.map((r) => (
          <button key={r.path} className="fp-recent" onClick={act(() => props.onOpenRecent(r))}>
            <span className="fp-doc">{Icon.newDoc}</span>
            <span className="fp-recent-text">
              <span className="fp-name">{r.name}</span>
              <span className="fp-when">{when(r.at)}</span>
            </span>
          </button>
        ))}
        <div className="fp-status">{props.status}</div>
      </div>
    </div>
  );
}
