# Slides

Erik's local PowerPoint replacement (Tauri 2 + React + TypeScript).

Version 2 layout:

- `src/App.tsx`: our own shell. Desktop uses the shared ribbon (`@office/ui` AppShell); phones use the shared Office-mobile-style PhoneShell. Every ribbon button drives the slide engine's command store.
- Slide engine: BetterOffice's `PptxEditor` (Apache-2.0, Rust/WASM in a Web Worker) draws and edits slides, with its own toolbar hidden. Untouched file parts are saved back unchanged, so macros (.pptm) and anything we don't understand survive.
- `src/engine/bridge.ts`: a small read-only plugin that tells the shell the current slide, selection and document version.
- `src/model`: our own .pptx/.pptm model (PresentationML on top of `@office/ooxml`). Used for the blank template and for changes the engine has no command for yet (insert table, hide slide): the shell saves the engine's bytes, applies the change with the model and reopens on the same slide.
- `src-tauri`: desktop and Android shell (file dialogs, local file access). No network access; fonts are bundled.

Reference repos: BetterOffice for rendering, GenOffice for feature and layout ideas (see THIRD-PARTY-NOTICES.md).

Develop: `pnpm install`, then `pnpm --filter @office/slides dev` (browser) or `pnpm --filter @office/slides tauri dev` (desktop).
Test: `pnpm --filter @office/slides test`. Windows installer: `.github/workflows/slides-windows.yml`; Android APK: `.github/workflows/slides-android.yml`.

In dev mode, `http://localhost:1422/?open=/test/fixtures/sample.pptx&slide=3` opens a sample deck directly.
