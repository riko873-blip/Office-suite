# Docs

A local, private word processor that opens and saves real Word files (.docx, .docm).

## What works (milestone 1)

- Open, edit and save .docx/.docm; New, Save As; unsaved-changes warning
- Paragraph styles from the document (Normal, headings, title, quote, ...), shown with the document's own fonts, sizes, colours and spacing
- Bold, italic, underline, strikethrough, superscript/subscript, font, size, colour, highlight
- Alignment, bulleted and numbered lists (multi-level with Tab / Shift+Tab)
- Tables (insert, add/delete rows and columns, merged cells kept), images displayed, page breaks
- Everything the editor doesn't understand yet (fields, footnotes, comments, tracked changes, content controls, headers/footers, charts, macros) is kept exactly as it was when you save

## How saving stays safe

The file is opened as a package of parts. Saving rewrites only `word/document.xml` (plus `numbering.xml` if you started a new list); every other part is written back byte-for-byte. Unknown XML inside paragraphs, runs and tables is kept verbatim. Saves go to a temporary file first and then replace the original.

## Development

```
pnpm install
pnpm --filter @office/docs dev        # browser preview at http://localhost:1421
pnpm --filter @office/docs tauri dev  # desktop window (needs Rust)
pnpm --filter @office/docs test
```

To test against a folder of real documents: `DOCX_CORPUS=/path/to/docs pnpm --filter @office/docs test`.

The Windows installer is built by the `Docs (Windows installer)` GitHub Actions workflow; download `Docs-Setup` from the run's artifacts.

## Keyboard

Ctrl+N/O/S, Ctrl+Shift+S, Ctrl+Z/Y, Ctrl+B/I/U, Ctrl+L/E/R/J, Ctrl+Alt+1/2/3 (headings), Ctrl+Enter (page break), Shift+Enter (line break), Tab/Shift+Tab (list level or next cell), Ctrl+P (print).
