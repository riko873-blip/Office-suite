import type { ShortcutSection } from "@office/ui";

/** PowerPoint's keyboard shortcuts that Slides supports, as listed under Help > Keyboard Shortcuts. */
export const SLIDES_SHORTCUTS: ShortcutSection[] = [
  {
    title: "Files",
    items: [
      ["Ctrl+N", "New presentation"],
      ["Ctrl+O", "Open a presentation"],
      ["Ctrl+S", "Save"],
      ["F12 or Ctrl+Shift+S", "Save As"],
      ["Ctrl+P", "Print (choose Microsoft Print to PDF to make a PDF)"],
      ["Ctrl+W or Ctrl+F4", "Close the window"],
    ],
  },
  {
    title: "Everyday editing",
    items: [
      ["Ctrl+Z", "Undo"],
      ["Ctrl+Y", "Redo"],
      ["Ctrl+X", "Cut"],
      ["Ctrl+C", "Copy"],
      ["Ctrl+V", "Paste"],
      ["Ctrl+Shift+V", "Paste as plain text"],
      ["Ctrl+A", "Select all (text in a box, or everything on the slide)"],
      ["Ctrl+F", "Find"],
      ["Ctrl+H", "Replace"],
      ["F3 or Shift+F4", "Find the next match"],
      ["Alt+Q", "Search for a command"],
      ["Ctrl+F1", "Collapse or pin the ribbon"],
      ["F1", "Keyboard shortcuts (this list)"],
    ],
  },
  {
    title: "Slides",
    items: [
      ["Ctrl+M", "New slide"],
      ["Ctrl+D", "Duplicate the slide (or the selected object)"],
      ["Page Down or Down", "Next slide (when nothing is selected)"],
      ["Page Up or Up", "Previous slide (when nothing is selected)"],
      ["Home", "First slide"],
      ["End", "Last slide"],
      ["Ctrl+Shift+Up", "Move the slide earlier"],
      ["Ctrl+Shift+Down", "Move the slide later"],
      ["Delete", "Delete the selected object"],
    ],
  },
  {
    title: "Objects",
    items: [
      ["Tab", "Select the next object"],
      ["Shift+Tab", "Select the previous object"],
      ["Enter or F2", "Edit the text in the selected object"],
      ["Esc", "Stop editing text and select the object; press again to clear the selection"],
      ["Arrow keys", "Nudge the selected object"],
      ["Ctrl+Arrow keys", "Nudge the selected object by a small step"],
      ["Ctrl+D", "Duplicate the selected object"],
    ],
  },
  {
    title: "Text formatting",
    items: [
      ["Ctrl+B", "Bold"],
      ["Ctrl+I", "Italic"],
      ["Ctrl+U", "Underline"],
      ["Ctrl+] or Ctrl+Shift+>", "Increase font size"],
      ["Ctrl+[ or Ctrl+Shift+<", "Decrease font size"],
      ["Ctrl+=", "Subscript"],
      ["Ctrl+Shift+=", "Superscript"],
      ["Shift+F3", "Change case (lowercase, UPPERCASE, Capitalize Each Word)"],
      ["Ctrl+Shift+F", "Go to the font box"],
      ["Ctrl+Shift+P", "Go to the font size box"],
      ["Ctrl+L", "Align left"],
      ["Ctrl+E", "Center"],
      ["Ctrl+R", "Align right"],
      ["Ctrl+J", "Justify"],
    ],
  },
  {
    title: "Slide show",
    items: [
      ["F5", "Start from the beginning"],
      ["Shift+F5", "Start from the current slide"],
      ["N or Space or Enter or Right or Down or Page Down", "Next slide"],
      ["P or Backspace or Left or Up or Page Up", "Previous slide"],
      ["Home", "First slide"],
      ["End", "Last slide"],
      ["Number+Enter", "Go to that slide"],
      ["B or .", "Black screen, or back from it"],
      ["W or ,", "White screen, or back from it"],
      ["Esc or -", "End the slide show"],
    ],
  },
];

// ---- slide show ------------------------------------------------------------------

/** The engine's slide show, a modal dialog with Previous/Next buttons and a "3 / 12" counter. */
export function slideShowDialog(): HTMLDialogElement | null {
  return document.querySelector<HTMLDialogElement>('dialog[aria-label="Slide presentation"]');
}

function position(d: HTMLElement): [number, number] | null {
  const m = /(\d+)\s*\/\s*(\d+)/.exec(d.querySelector("[aria-live]")?.textContent ?? "");
  return m ? [Number(m[1]), Number(m[2])] : null;
}

const tick = () => new Promise((r) => setTimeout(r, 16));

async function step(d: HTMLElement, dir: 1 | -1) {
  const b = d.querySelector<HTMLButtonElement>(`button[aria-label="${dir > 0 ? "Next" : "Previous"} slide"]`);
  if (b && !b.disabled) b.click();
  await tick();
}

async function goTo(d: HTMLElement, n: number) {
  for (let guard = 0; guard < 2000; guard++) {
    const p = position(d);
    if (!p) return;
    const want = Math.max(1, Math.min(p[1], n));
    if (p[0] === want) return;
    const before = p[0];
    await step(d, want > p[0] ? 1 : -1);
    if (position(d)?.[0] === before) await tick();
    if (position(d)?.[0] === before) return; // the engine refused to move
  }
}

let typed = "";
let blank: HTMLElement | null = null;

function setBlank(d: HTMLElement, color: "black" | "white" | null) {
  const was = blank?.dataset.color;
  blank?.remove();
  blank = null;
  if (!color || was === color) return;
  blank = document.createElement("div");
  blank.className = "sl-show-blank";
  blank.dataset.color = color;
  blank.style.cssText = `position:fixed;inset:0;z-index:2147483647;background:${color};cursor:none`;
  blank.addEventListener("pointerdown", (e) => {
    e.stopPropagation();
    setBlank(d, null);
  });
  d.appendChild(blank);
}

/**
 * Handles PowerPoint's slide show keys the engine doesn't (P, Backspace, Enter, a number
 * then Enter, B/W screens, Home/End, the minus key). Returns true when it took the key.
 */
export function slideShowKey(e: KeyboardEvent): boolean {
  const d = slideShowDialog();
  if (!d) {
    typed = "";
    blank = null;
    return false;
  }
  if (e.ctrlKey || e.altKey || e.metaKey) return false;
  const k = e.key;
  const take = () => {
    e.preventDefault();
    e.stopPropagation();
    return true;
  };
  // While the screen is black or white, any key brings the slide back (Esc still ends the show).
  if (blank?.isConnected) {
    const c = blank.dataset.color;
    setBlank(d, null);
    if (k === "Escape") return false;
    if ((c === "black" && (k === "b" || k === "B" || k === ".")) || (c === "white" && (k === "w" || k === "W" || k === ","))) return take();
    if (k === "b" || k === "B" || k === ".") { setBlank(d, "black"); return take(); }
    if (k === "w" || k === "W" || k === ",") { setBlank(d, "white"); return take(); }
    return take();
  }
  if (/^[0-9]$/.test(k)) {
    typed = (typed + k).slice(-4);
    return take();
  }
  if (k === "Enter") {
    const n = Number(typed);
    typed = "";
    take();
    void (n > 0 ? goTo(d, n) : step(d, 1));
    return true;
  }
  typed = "";
  switch (k) {
    case "n": case "N":
      take(); void step(d, 1); return true;
    case "p": case "P": case "Backspace":
      take(); void step(d, -1); return true;
    case "Home":
      take(); void goTo(d, 1); return true;
    case "End":
      take(); void goTo(d, Number.MAX_SAFE_INTEGER); return true;
    case "b": case "B": case ".":
      setBlank(d, "black"); return take();
    case "w": case "W": case ",":
      setBlank(d, "white"); return take();
    case "-": {
      take();
      d.querySelector<HTMLButtonElement>('button[aria-label^="Exit presentation"]')?.click();
      return true;
    }
  }
  return false;
}

// ---- text helpers -------------------------------------------------------------------

/** PowerPoint's Shift+F3 cycle: lowercase, then UPPERCASE, then Capitalize Each Word. */
export function nextCase(text: string): string {
  const lower = text.toLowerCase();
  const upper = text.toUpperCase();
  const title = lower.replace(/(^|[^\p{L}\p{N}'])(\p{L})/gu, (_, a: string, b: string) => a + b.toUpperCase());
  if (text === upper && text !== lower) return title === upper ? lower : title;
  if (text === lower) return upper;
  if (text === title) return lower;
  return upper; // mixed case goes to UPPERCASE first
}
