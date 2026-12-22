# @office/formula

Excel formulas for Sheets. The calculation engine is BetterOffice's
`xlsx-calc` (Apache-2.0), compiled to WebAssembly from `engine/` into `pkg/`.
`src/index.ts` mirrors a workbook's values and formulas into the engine,
recalculates incrementally after edits, and writes results back into cells.

Rebuild the WebAssembly after changing `engine/` (needs Rust with the
`wasm32-unknown-unknown` target and `wasm-bindgen-cli` matching the
`wasm-bindgen` version in `engine/Cargo.lock`):

    pnpm --filter @office/formula build:wasm

Known gaps in the engine: calling a LAMBDA immediately (`=LAMBDA(x,x*2)(3)`);
references aren't adjusted yet when rows/columns are inserted or deleted.
