/* tslint:disable */
/* eslint-disable */

export class Calc {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Engine version information for the About box.
     */
    static about(): string;
    /**
     * Add a defined name. `local_sheet` is the sheet index for sheet-scoped names, or -1.
     */
    add_name(name: string, formula: string, local_sheet: number): void;
    clear(sheet: number, row: number, col: number): void;
    /**
     * Evaluate a formula (without "=") in the context of a sheet, like
     * Application.Evaluate. Returns the value as JSON, or {"e":"#NAME?"} when it
     * doesn't parse.
     */
    evaluate(sheet: number, formula: string): string;
    constructor();
    /**
     * True when the text parses as a formula.
     */
    parses(formula: string): boolean;
    /**
     * Recalculate. `full` rebuilds the dependency graph and recalculates every
     * formula; otherwise only what the edits since the last call affect.
     * `now` is the local date-time as an Excel serial (for NOW/TODAY).
     * Returns JSON: {"changed":[[sheet,row,col,value],...],"spills":[[sheet,row,col,row2,col2],...]}.
     */
    recalc(full: boolean, now: number): string;
    /**
     * Start over with these sheets (tab-separated names).
     */
    reset(sheet_names: string, date1904: boolean): void;
    /**
     * A dynamic-array (or legacy array) formula anchored here whose result
     * may spill; (row2, col2) is the last known corner of its result.
     */
    set_array_formula(sheet: number, row: number, col: number, formula: string, row2: number, col2: number): void;
    set_bool(sheet: number, row: number, col: number, value: boolean): void;
    set_error(sheet: number, row: number, col: number, code: string): void;
    /**
     * A formula without the leading "=".
     */
    set_formula(sheet: number, row: number, col: number, formula: string): void;
    set_number(sheet: number, row: number, col: number, value: number): void;
    set_text(sheet: number, row: number, col: number, value: string): void;
    /**
     * Value of one cell as JSON (null for empty).
     */
    value(sheet: number, row: number, col: number): string;
}

export type InitInput = RequestInfo | URL | Response | BufferSource | WebAssembly.Module;

export interface InitOutput {
    readonly memory: WebAssembly.Memory;
    readonly __wbg_calc_free: (a: number, b: number) => void;
    readonly calc_about: () => [number, number];
    readonly calc_add_name: (a: number, b: number, c: number, d: number, e: number, f: number) => void;
    readonly calc_clear: (a: number, b: number, c: number, d: number) => void;
    readonly calc_evaluate: (a: number, b: number, c: number, d: number) => [number, number];
    readonly calc_new: () => number;
    readonly calc_parses: (a: number, b: number, c: number) => number;
    readonly calc_recalc: (a: number, b: number, c: number) => [number, number];
    readonly calc_reset: (a: number, b: number, c: number, d: number) => void;
    readonly calc_set_array_formula: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number) => void;
    readonly calc_set_bool: (a: number, b: number, c: number, d: number, e: number) => void;
    readonly calc_set_error: (a: number, b: number, c: number, d: number, e: number, f: number) => void;
    readonly calc_set_formula: (a: number, b: number, c: number, d: number, e: number, f: number) => void;
    readonly calc_set_number: (a: number, b: number, c: number, d: number, e: number) => void;
    readonly calc_set_text: (a: number, b: number, c: number, d: number, e: number, f: number) => void;
    readonly calc_value: (a: number, b: number, c: number, d: number) => [number, number];
    readonly __wbindgen_externrefs: WebAssembly.Table;
    readonly __wbindgen_free: (a: number, b: number, c: number) => void;
    readonly __wbindgen_malloc: (a: number, b: number) => number;
    readonly __wbindgen_realloc: (a: number, b: number, c: number, d: number) => number;
    readonly __wbindgen_start: () => void;
}

export type SyncInitInput = BufferSource | WebAssembly.Module;

/**
 * Instantiates the given `module`, which can either be bytes or
 * a precompiled `WebAssembly.Module`.
 *
 * @param {{ module: SyncInitInput }} module - Passing `SyncInitInput` directly is deprecated.
 *
 * @returns {InitOutput}
 */
export function initSync(module: { module: SyncInitInput } | SyncInitInput): InitOutput;

/**
 * If `module_or_path` is {RequestInfo} or {URL}, makes a request and
 * for everything else, calls `WebAssembly.instantiate` directly.
 *
 * @param {{ module_or_path: InitInput | Promise<InitInput> }} module_or_path - Passing `InitInput` directly is deprecated.
 *
 * @returns {Promise<InitOutput>}
 */
export default function __wbg_init (module_or_path?: { module_or_path: InitInput | Promise<InitInput> } | InitInput | Promise<InitInput>): Promise<InitOutput>;
