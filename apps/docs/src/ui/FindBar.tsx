import type { EditorView } from "prosemirror-view";
import { useEffect, useRef, useState } from "react";
import { findKey, goTo, replaceAll, replaceCurrent, setFind } from "./find";
import { Icon } from "./phone/icons";

export function FindBar({ view, withReplace, onClose, tick }: { view: EditorView; withReplace: boolean; onClose: () => void; tick: number }) {
  const [query, setQuery] = useState(() => {
    const { from, to, empty } = view.state.selection;
    return empty ? "" : view.state.doc.textBetween(from, to).slice(0, 100);
  });
  const [replacement, setReplacement] = useState("");
  const [showReplace, setShowReplace] = useState(withReplace);
  const [matchCase, setMatchCase] = useState(false);
  const [wholeWord, setWholeWord] = useState(false);
  const [note, setNote] = useState("");
  const input = useRef<HTMLInputElement>(null);

  useEffect(() => {
    input.current?.focus();
    input.current?.select();
  }, []);
  useEffect(() => setShowReplace(withReplace || showReplace), [withReplace]); // eslint-disable-line react-hooks/exhaustive-deps

  useEffect(() => {
    view.dispatch(setFind(view.state.tr, { query, matchCase, wholeWord }));
    setNote("");
  }, [query, matchCase, wholeWord, view]);

  // Clear highlights when closed.
  useEffect(() => () => view.dispatch(setFind(view.state.tr, { query: "" })), [view]);

  void tick; // re-render on editor changes so the count stays current
  const fs = findKey.getState(view.state);
  const count = fs?.matches.length ?? 0;
  const label = !query ? "" : count === 0 ? "No results" : `${(fs?.current ?? 0) + 1} of ${count}`;

  const move = (d: number) => {
    const tr = goTo(view.state, (fs?.current ?? -1) + d);
    if (tr) view.dispatch(tr);
  };
  const doReplace = () => {
    const tr = replaceCurrent(view.state, replacement);
    if (tr) view.dispatch(tr);
    const next = goTo(view.state, findKey.getState(view.state)?.current ?? 0);
    if (next) view.dispatch(next);
  };
  const doReplaceAll = () => {
    const r = replaceAll(view.state, replacement);
    if (r) {
      view.dispatch(r.tr);
      setNote(`Replaced ${r.count}`);
    }
  };

  return (
    <div className="findbar" role="search">
      <div className="find-row">
        <span className="find-icon">{Icon.search}</span>
        <input
          ref={input}
          className="find-input"
          placeholder="Find in document"
          value={query}
          enterKeyHint="search"
          onChange={(e) => setQuery(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === "Enter") {
              e.preventDefault();
              move(e.shiftKey ? -1 : 1);
            } else if (e.key === "Escape") onClose();
          }}
        />
        <span className="find-count">{note || label}</span>
        <button className="fb-btn" aria-label="Previous match" disabled={!count} onClick={() => move(-1)}>{Icon.up}</button>
        <button className="fb-btn" aria-label="Next match" disabled={!count} onClick={() => move(1)}>{Icon.down}</button>
        <button className="fb-btn" aria-label="Close find" onClick={onClose}>{Icon.close}</button>
      </div>
      <div className="find-row find-opts">
        <label><input type="checkbox" checked={matchCase} onChange={(e) => setMatchCase(e.target.checked)} /> Match case</label>
        <label><input type="checkbox" checked={wholeWord} onChange={(e) => setWholeWord(e.target.checked)} /> Whole words</label>
        <button className="fb-link" onClick={() => setShowReplace((s) => !s)}>{showReplace ? "Hide replace" : "Replace…"}</button>
      </div>
      {showReplace && (
        <div className="find-row">
          <input
            className="find-input"
            placeholder="Replace with"
            value={replacement}
            onChange={(e) => setReplacement(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === "Enter") {
                e.preventDefault();
                doReplace();
              }
            }}
          />
          <button className="fb-text" disabled={!count} onClick={doReplace}>Replace</button>
          <button className="fb-text" disabled={!count} onClick={doReplaceAll}>All</button>
        </div>
      )}
    </div>
  );
}
