# Office Suite

Erik's private, local-only replacements for Excel, Word and PowerPoint.

- `apps/sheets`, `apps/docs`, `apps/slides`: the three desktop apps (Tauri 2 + React + TypeScript)
- `packages/ooxml`: shared Office Open XML packaging (zip, content types, relationships; lossless round-trip)
- `packages/vba`: shared VBA engine
- `packages/ui`: shared app shell and toolbar

Uses pnpm workspaces: `pnpm install`, then `pnpm test`.
