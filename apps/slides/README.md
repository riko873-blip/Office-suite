# Slides

Erik's local PowerPoint replacement (Tauri 2 + React + TypeScript).

- `src/model`: .pptx/.pptm reading and editing (PresentationML on top of `@office/ooxml`). Parts we don't touch are saved back byte for byte; edited parts are re-serialised from the DOM.
- `src/render`: slide rendering (SVG geometry + HTML text) shared by the editor, thumbnails and slide show.
- `src/editor`: canvas selection/move/resize, in-place text editing, undo/redo.
- `src/present`: full-screen slide show.
- `src-tauri`: desktop shell (file dialogs, local file access, fullscreen). No network access.

Develop: `pnpm install`, then `pnpm --filter @office/slides dev` (browser) or `pnpm --filter @office/slides tauri dev` (desktop).
Test: `pnpm --filter @office/slides test`. Windows installer: `.github/workflows/slides-windows.yml`.

In dev mode, `http://localhost:1422/?open=/test/fixtures/sample.pptx&slide=3` opens a sample deck directly.
