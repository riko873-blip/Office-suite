# Docs

A local, private word processor that opens and saves real Word files (.docx, .docm).

## What works (milestone 1)

- Open, edit and save .docx/.docm; New, Save As; unsaved-changes warning
- Paragraph styles from the document (Normal, headings, title, quote, ...), shown with the document's own fonts, sizes, colours and spacing
- Bold, italic, underline, strikethrough, superscript/subscript, font, size, colour, highlight
- Alignment, bulleted and numbered lists (multi-level with Tab / Shift+Tab)
- Tables (insert, add/delete rows and columns, merged cells kept), images displayed, page breaks
- Everything the editor doesn't understand yet (fields, footnotes, comments, tracked changes, content controls, headers/footers, charts, macros) is kept exactly as it was when you save

## Version 2

- Page view: the document laid out as real pages, with headers, footers, footnotes, comments and tracked changes
- Find and replace (Ctrl+F / Ctrl+H; match case, whole words, replace all)
- Insert pictures from files, the phone's gallery or camera; resize (smaller, larger, fit width)
- Links: insert (Ctrl+K), edit, remove, open in the browser
- Spell check from the OS / phone keyboard; zoom and pinch-to-zoom
- Phone layout: Office-style top bar, File page with recent documents, collapsible ribbon (Home, Insert, View)

## Third-party code

- Page view uses [`@betteroffice/docx-react`](https://github.com/openooxml/betteroffice) (Apache-2.0) as a read-only renderer. Editing and saving stay in this app's own code, so saves remain lossless.
- Feature behaviour (find panel, pictures, links) was modelled on [GenOffice](https://github.com/genspark-ai/genoffice) (Apache-2.0); no GenOffice code is copied.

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
