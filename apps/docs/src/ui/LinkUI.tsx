import { useEffect, useRef, useState } from "react";
import { Icon } from "./phone/icons";

export function LinkDialog({ initialHref, initialText, onCancel, onSave }: { initialHref: string; initialText: string; onCancel: () => void; onSave: (href: string, text: string) => void }) {
  const [href, setHref] = useState(initialHref);
  const [text, setText] = useState(initialText);
  const ref = useRef<HTMLInputElement>(null);
  useEffect(() => ref.current?.focus(), []);
  return (
    <div className="modal-backdrop" onClick={onCancel}>
      <form
        className="modal"
        noValidate
        onClick={(e) => e.stopPropagation()}
        onSubmit={(e) => {
          e.preventDefault();
          if (href.trim()) onSave(href, text);
        }}
      >
        <h2>{initialHref ? "Edit link" : "Insert link"}</h2>
        <label>
          Address
          <input ref={ref} type="text" inputMode="url" autoCapitalize="off" autoCorrect="off" placeholder="https://example.com" value={href} onChange={(e) => setHref(e.target.value)} />
        </label>
        <label>
          Text to display
          <input value={text} placeholder="(optional)" onChange={(e) => setText(e.target.value)} />
        </label>
        <div className="modal-actions">
          <button type="button" className="fb-text" onClick={onCancel}>Cancel</button>
          <button type="submit" className="fb-text primary" disabled={!href.trim()}>Done</button>
        </div>
      </form>
    </div>
  );
}

export function LinkBar({ href, onOpen, onEdit, onRemove }: { href: string; onOpen: () => void; onEdit: () => void; onRemove: () => void }) {
  return (
    <div className="linkbar" onMouseDown={(e) => e.preventDefault()}>
      <span className="rb-icon">{Icon.link}</span>
      <span className="linkbar-url" title={href}>{href}</span>
      <button className="fb-text" onClick={onOpen}>Open</button>
      <button className="fb-text" onClick={onEdit}>Edit</button>
      <button className="fb-text" onClick={onRemove}>Remove</button>
    </div>
  );
}
