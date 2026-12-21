import type { PptxDocument } from "../model/presentation";

interface Entry {
  label: string;
  before: Map<string, string | null>;
  after: Map<string, string | null>;
  slide: number;
}

/** Undo/redo via before/after snapshots of the XML parts an edit touches. */
export class History {
  private undoStack: Entry[] = [];
  private redoStack: Entry[] = [];

  constructor(private doc: PptxDocument) {}

  /** Run a mutation, recording the listed parts before and after. */
  run<T>(label: string, parts: string[], slide: number, fn: () => T): T {
    const unique = [...new Set(parts)];
    const before = this.doc.pkg.snapshot(unique);
    const result = fn();
    // Parts created by fn (e.g. a new slide) must also be captured.
    const after = this.doc.pkg.snapshot(unique);
    this.undoStack.push({ label, before, after, slide });
    if (this.undoStack.length > 200) this.undoStack.shift();
    this.redoStack = [];
    return result;
  }

  get canUndo() {
    return this.undoStack.length > 0;
  }
  get canRedo() {
    return this.redoStack.length > 0;
  }
  get undoLabel() {
    return this.undoStack[this.undoStack.length - 1]?.label;
  }

  /** Returns the slide index the change happened on, or null if nothing to undo. */
  undo(): number | null {
    const e = this.undoStack.pop();
    if (!e) return null;
    this.doc.pkg.restore(e.before);
    this.redoStack.push(e);
    return e.slide;
  }

  redo(): number | null {
    const e = this.redoStack.pop();
    if (!e) return null;
    this.doc.pkg.restore(e.after);
    this.undoStack.push(e);
    return e.slide;
  }
}
