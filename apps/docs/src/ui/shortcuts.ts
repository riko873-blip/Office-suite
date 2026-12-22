/**
 * Word's keyboard shortcuts. WORD_KEYMAP maps ProseMirror key names to App
 * actions (App.tsx fills actionsRef with them). WORD_SHORTCUTS is the list the
 * Help tab shows, including keys the editor or the shell handle themselves.
 */

export const WORD_KEYMAP: Record<string, string> = {
  // Character formatting
  "Mod-=": "subscript",
  "Mod-+": "superscript",
  "Mod-Shift-=": "superscript",
  "Mod->": "growFont",
  "Mod-Shift-.": "growFont",
  "Mod-<": "shrinkFont",
  "Mod-Shift-,": "shrinkFont",
  "Mod-]": "growFont1",
  "Mod-[": "shrinkFont1",
  "Shift-F3": "cycleCase",
  "Mod-Shift-a": "upperCase",
  "Mod-Space": "clearChar",
  "Mod-Shift-c": "copyFormat",
  "Mod-Shift-v": "pasteFormat",
  "Mod-Shift-d": "doubleUnderline",
  // Paragraph formatting
  "Mod-1": "single",
  "Mod-2": "double",
  "Mod-5": "onePointFive",
  "Mod-0": "spaceBefore",
  "Mod-m": "indent",
  "Mod-Shift-m": "outdent",
  "Mod-t": "hanging",
  "Mod-Shift-t": "unhanging",
  "Mod-q": "clearPara",
  "Mod-Shift-n": "normalStyle",
  "Mod-Shift-l": "bullets",
  "Mod-Shift-8": "showMarks",
  "Mod-*": "showMarks",
  // Insert
  "Mod-Shift-Enter": "columnBreak",
  "Alt-Shift-d": "insertDate",
  "Alt-Shift-t": "insertTime",
  "Mod-Alt-c": "copyright",
  "Mod-Alt-r": "registered",
  "Mod-Alt-t": "trademark",
  "Mod-Alt-.": "ellipsis",
  "Mod-Alt--": "emDash",
  // Paragraph moves
  "Alt-Shift-ArrowUp": "moveUp",
  "Alt-Shift-ArrowDown": "moveDown",
  // Review
  "Mod-Shift-e": "toggleTracking",
  "Mod-Alt-m": "newComment",
  "Mod-Alt-f": "insertFootnote",
  "Mod-Alt-d": "insertEndnote",
  // Views and tools
  F7: "spelling",
  "Mod-Alt-p": "printLayout",
  "Mod-g": "goTo",
  "Mod-Shift-f": "focusFont",
  "Mod-Shift-p": "focusSize",
  "Mod-d": "focusFont",
};

export interface ShortcutRow {
  keys: string;
  what: string;
}

export const WORD_SHORTCUTS: { group: string; rows: ShortcutRow[] }[] = [
  {
    group: "Files",
    rows: [
      { keys: "Ctrl+N", what: "New document" },
      { keys: "Ctrl+O", what: "Open" },
      { keys: "Ctrl+S", what: "Save" },
      { keys: "F12 / Ctrl+Shift+S", what: "Save a copy (Save As)" },
      { keys: "Ctrl+P", what: "Print" },
      { keys: "Ctrl+W", what: "Close (start a new document)" },
    ],
  },
  {
    group: "Editing",
    rows: [
      { keys: "Ctrl+Z / Ctrl+Y", what: "Undo / Redo" },
      { keys: "Ctrl+X / Ctrl+C / Ctrl+V", what: "Cut / Copy / Paste" },
      { keys: "Ctrl+A", what: "Select all" },
      { keys: "Ctrl+F", what: "Find" },
      { keys: "Ctrl+H", what: "Replace" },
      { keys: "Ctrl+G", what: "Go to (find)" },
      { keys: "Ctrl+K", what: "Insert or edit a link" },
      { keys: "Ctrl+Backspace / Ctrl+Delete", what: "Delete a word" },
      { keys: "Ctrl+← / Ctrl+→", what: "Move by word" },
      { keys: "Ctrl+Home / Ctrl+End", what: "Start / end of document" },
      { keys: "Alt+Shift+↑ / ↓", what: "Move paragraph up / down" },
      { keys: "Alt+Q", what: "Search for a command" },
    ],
  },
  {
    group: "Character formatting",
    rows: [
      { keys: "Ctrl+B / Ctrl+I / Ctrl+U", what: "Bold / Italic / Underline" },
      { keys: "Ctrl+Shift+D", what: "Double underline" },
      { keys: "Ctrl+= / Ctrl+Shift+=", what: "Subscript / Superscript" },
      { keys: "Ctrl+Shift+> / Ctrl+Shift+<", what: "Grow / Shrink font" },
      { keys: "Ctrl+] / Ctrl+[", what: "Font size up / down 1 point" },
      { keys: "Shift+F3", what: "Change case" },
      { keys: "Ctrl+Shift+A", what: "All caps" },
      { keys: "Ctrl+Space", what: "Clear character formatting" },
      { keys: "Ctrl+Shift+C / Ctrl+Shift+V", what: "Copy / Paste formatting" },
      { keys: "Ctrl+Shift+F / Ctrl+D", what: "Go to the font box" },
      { keys: "Ctrl+Shift+P", what: "Go to the font size box" },
    ],
  },
  {
    group: "Paragraph formatting",
    rows: [
      { keys: "Ctrl+L / Ctrl+E / Ctrl+R / Ctrl+J", what: "Align left / Center / Right / Justify" },
      { keys: "Ctrl+1 / Ctrl+5 / Ctrl+2", what: "Line spacing 1 / 1.5 / 2" },
      { keys: "Ctrl+0", what: "Add or remove space before" },
      { keys: "Ctrl+M / Ctrl+Shift+M", what: "Indent / Outdent" },
      { keys: "Ctrl+T / Ctrl+Shift+T", what: "Hanging indent / Remove it" },
      { keys: "Ctrl+Q", what: "Clear paragraph formatting" },
      { keys: "Ctrl+Alt+1 / 2 / 3", what: "Heading 1 / 2 / 3" },
      { keys: "Ctrl+Shift+N", what: "Normal style" },
      { keys: "Ctrl+Shift+L", what: "Bulleted list" },
      { keys: "Tab / Shift+Tab", what: "List level down / up (or next cell)" },
      { keys: "Ctrl+Shift+8", what: "Show or hide ¶ marks" },
    ],
  },
  {
    group: "Insert",
    rows: [
      { keys: "Enter", what: "New paragraph" },
      { keys: "Shift+Enter", what: "Line break" },
      { keys: "Ctrl+Enter", what: "Page break" },
      { keys: "Ctrl+Shift+Enter", what: "Column break" },
      { keys: "Alt+Shift+D / Alt+Shift+T", what: "Date / Time" },
      { keys: "Ctrl+Alt+C / R / T", what: "© / ® / ™" },
      { keys: "Ctrl+Alt+.", what: "Ellipsis …" },
      { keys: "Ctrl+Alt+-", what: "Em dash —" },
    ],
  },
  {
    group: "View and tools",
    rows: [
      { keys: "F7", what: "Spelling on or off" },
      { keys: "Ctrl+Shift+E", what: "Track Changes on or off" },
      { keys: "Ctrl+Alt+M", what: "New comment" },
      { keys: "Ctrl+Alt+F", what: "Insert footnote" },
      { keys: "Ctrl+Alt+D", what: "Insert endnote" },
      { keys: "Ctrl+Alt+P", what: "Print Layout (editing view)" },
      { keys: "Ctrl+mouse wheel", what: "Zoom" },
      { keys: "F1", what: "Help: this list" },
    ],
  },
];
