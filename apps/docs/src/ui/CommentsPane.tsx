import { useEffect, useRef, useState } from "react";
import type { DocComment } from "../docx/comments";

export interface Anchor {
  from: number;
  to: number;
  text: string;
}

interface Props {
  comments: DocComment[];
  anchors: Map<string, Anchor>;
  activeId: string | null;
  /** A comment just created that still needs its text. */
  draftId: string | null;
  author: string;
  onAuthor: (name: string) => void;
  onSelect: (id: string) => void;
  onSaveDraft: (id: string, text: string) => void;
  onCancelDraft: (id: string) => void;
  onReply: (id: string, text: string) => void;
  onResolve: (id: string, done: boolean) => void;
  onDelete: (id: string) => void;
  onClose: () => void;
}

const when = (d: string | null) => (d ? new Date(d).toLocaleString(undefined, { month: "short", day: "numeric", hour: "numeric", minute: "2-digit" }) : "");

/** Word's Comments pane: threads in document order, with reply, resolve and delete. */
export function CommentsPane(p: Props) {
  const threads = p.comments
    .filter((c) => !c.parentParaId && p.anchors.has(c.id))
    .sort((a, b) => (p.anchors.get(a.id)!.from - p.anchors.get(b.id)!.from) || Number(a.id) - Number(b.id));
  const replies = (c: DocComment) => p.comments.filter((r) => r.parentParaId && r.parentParaId === c.paraId);
  return (
    <aside className="docs-comments" aria-label="Comments">
      <header>
        <strong>Comments</strong>
        <button className="docs-x" aria-label="Close comments" onClick={p.onClose}>×</button>
      </header>
      <label className="docs-author">
        Your name
        <input value={p.author} onChange={(e) => p.onAuthor(e.target.value)} placeholder="Name shown on comments and changes" />
      </label>
      {threads.length === 0 && <p className="docs-empty">No comments yet. Select some text and choose New Comment.</p>}
      {threads.map((c) => (
        <Thread key={c.id} c={c} replies={replies(c)} {...p} />
      ))}
    </aside>
  );
}

function Thread({ c, replies, ...p }: Props & { c: DocComment; replies: DocComment[] }) {
  const [reply, setReply] = useState("");
  const anchor = p.anchors.get(c.id);
  const active = p.activeId === c.id;
  return (
    <div className={"docs-thread" + (active ? " active" : "") + (c.done ? " done" : "")} onClick={() => p.onSelect(c.id)}>
      {anchor?.text && <div className="docs-anchor">“{anchor.text.length > 60 ? anchor.text.slice(0, 60) + "…" : anchor.text}”</div>}
      {p.draftId === c.id ? (
        <Draft onSave={(t) => p.onSaveDraft(c.id, t)} onCancel={() => p.onCancelDraft(c.id)} />
      ) : (
        <Item c={c} />
      )}
      {replies.map((r) => (
        <Item key={r.id} c={r} reply />
      ))}
      {active && p.draftId !== c.id && (
        <div className="docs-thread-actions" onClick={(e) => e.stopPropagation()}>
          <input
            value={reply}
            placeholder="Reply"
            onChange={(e) => setReply(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === "Enter" && reply.trim()) {
                p.onReply(c.id, reply.trim());
                setReply("");
              }
            }}
          />
          <button disabled={!reply.trim()} onClick={() => { p.onReply(c.id, reply.trim()); setReply(""); }}>Reply</button>
          <button onClick={() => p.onResolve(c.id, !c.done)}>{c.done ? "Reopen" : "Resolve"}</button>
          <button onClick={() => p.onDelete(c.id)}>Delete</button>
        </div>
      )}
    </div>
  );
}

function Item({ c, reply }: { c: DocComment; reply?: boolean }) {
  return (
    <div className={"docs-comment" + (reply ? " reply" : "")}>
      <div className="docs-comment-head">
        <span className="docs-avatar">{c.initials || c.author.slice(0, 1) || "?"}</span>
        <span className="docs-comment-author">{c.author || "Unknown"}</span>
        <span className="docs-comment-date">{when(c.date)}</span>
      </div>
      <div className="docs-comment-text">{c.text}</div>
    </div>
  );
}

function Draft({ onSave, onCancel }: { onSave: (t: string) => void; onCancel: () => void }) {
  const [text, setText] = useState("");
  const ref = useRef<HTMLTextAreaElement>(null);
  useEffect(() => ref.current?.focus(), []);
  return (
    <div className="docs-draft" onClick={(e) => e.stopPropagation()}>
      <textarea
        ref={ref}
        value={text}
        placeholder="Start a conversation"
        onChange={(e) => setText(e.target.value)}
        onKeyDown={(e) => {
          if (e.key === "Enter" && (e.ctrlKey || e.metaKey) && text.trim()) onSave(text.trim());
          if (e.key === "Escape") onCancel();
        }}
      />
      <div>
        <button className="primary" disabled={!text.trim()} onClick={() => onSave(text.trim())}>Post</button>
        <button onClick={onCancel}>Cancel</button>
      </div>
    </div>
  );
}
