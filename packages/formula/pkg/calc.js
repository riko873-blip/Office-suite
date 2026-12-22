/* @ts-self-types="./calc.d.ts" */

export class Calc {
    __destroy_into_raw() {
        const ptr = this.__wbg_ptr;
        this.__wbg_ptr = 0;
        CalcFinalization.unregister(this);
        return ptr;
    }
    free() {
        const ptr = this.__destroy_into_raw();
        wasm.__wbg_calc_free(ptr, 0);
    }
    /**
     * Engine version information for the About box.
     * @returns {string}
     */
    static about() {
        let deferred1_0;
        let deferred1_1;
        try {
            const ret = wasm.calc_about();
            deferred1_0 = ret[0];
            deferred1_1 = ret[1];
            return getStringFromWasm0(ret[0], ret[1]);
        } finally {
            wasm.__wbindgen_free(deferred1_0, deferred1_1, 1);
        }
    }
    /**
     * Add a defined name. `local_sheet` is the sheet index for sheet-scoped names, or -1.
     * @param {string} name
     * @param {string} formula
     * @param {number} local_sheet
     */
    add_name(name, formula, local_sheet) {
        const val3 = +local_sheet;
        let ptr0, len0, ptr1, len1;
        try {
            ptr0 = passStringToWasm0(name, wasm.__wbindgen_malloc, wasm.__wbindgen_realloc);
            len0 = WASM_VECTOR_LEN;
            ptr1 = passStringToWasm0(formula, wasm.__wbindgen_malloc, wasm.__wbindgen_realloc);
            len1 = WASM_VECTOR_LEN;
        } catch (e) {
            if (ptr1) { wasm.__wbindgen_free(ptr1, len1 * 1, 1); }
            if (ptr0) { wasm.__wbindgen_free(ptr0, len0 * 1, 1); }
            throw e;
        }
        wasm.calc_add_name(this.__wbg_ptr, ptr0, len0, ptr1, len1, val3);
    }
    /**
     * @param {number} sheet
     * @param {number} row
     * @param {number} col
     */
    clear(sheet, row, col) {
        wasm.calc_clear(this.__wbg_ptr, sheet, row, col);
    }
    /**
     * Evaluate a formula (without "=") in the context of a sheet, like
     * Application.Evaluate. Returns the value as JSON, or {"e":"#NAME?"} when it
     * doesn't parse.
     * @param {number} sheet
     * @param {string} formula
     * @returns {string}
     */
    evaluate(sheet, formula) {
        let deferred3_0;
        let deferred3_1;
        try {
            const val2 = +sheet;
            const ptr0 = passStringToWasm0(formula, wasm.__wbindgen_malloc, wasm.__wbindgen_realloc);
            const len0 = WASM_VECTOR_LEN;
            const ret = wasm.calc_evaluate(this.__wbg_ptr, val2, ptr0, len0);
            deferred3_0 = ret[0];
            deferred3_1 = ret[1];
            return getStringFromWasm0(ret[0], ret[1]);
        } finally {
            wasm.__wbindgen_free(deferred3_0, deferred3_1, 1);
        }
    }
    constructor() {
        const ret = wasm.calc_new();
        this.__wbg_ptr = ret;
        CalcFinalization.register(this, this.__wbg_ptr, this);
        return this;
    }
    /**
     * True when the text parses as a formula.
     * @param {string} formula
     * @returns {boolean}
     */
    parses(formula) {
        const ptr0 = passStringToWasm0(formula, wasm.__wbindgen_malloc, wasm.__wbindgen_realloc);
        const len0 = WASM_VECTOR_LEN;
        const ret = wasm.calc_parses(this.__wbg_ptr, ptr0, len0);
        return ret !== 0;
    }
    /**
     * Recalculate. `full` rebuilds the dependency graph and recalculates every
     * formula; otherwise only what the edits since the last call affect.
     * `now` is the local date-time as an Excel serial (for NOW/TODAY).
     * Returns JSON: {"changed":[[sheet,row,col,value],...],"spills":[[sheet,row,col,row2,col2],...]}.
     * @param {boolean} full
     * @param {number} now
     * @returns {string}
     */
    recalc(full, now) {
        let deferred1_0;
        let deferred1_1;
        try {
            const ret = wasm.calc_recalc(this.__wbg_ptr, full, now);
            deferred1_0 = ret[0];
            deferred1_1 = ret[1];
            return getStringFromWasm0(ret[0], ret[1]);
        } finally {
            wasm.__wbindgen_free(deferred1_0, deferred1_1, 1);
        }
    }
    /**
     * Start over with these sheets (tab-separated names).
     * @param {string} sheet_names
     * @param {boolean} date1904
     */
    reset(sheet_names, date1904) {
        const val2 = +date1904;
        const ptr0 = passStringToWasm0(sheet_names, wasm.__wbindgen_malloc, wasm.__wbindgen_realloc);
        const len0 = WASM_VECTOR_LEN;
        wasm.calc_reset(this.__wbg_ptr, ptr0, len0, val2);
    }
    /**
     * A dynamic-array (or legacy array) formula anchored here whose result
     * may spill; (row2, col2) is the last known corner of its result.
     * @param {number} sheet
     * @param {number} row
     * @param {number} col
     * @param {string} formula
     * @param {number} row2
     * @param {number} col2
     */
    set_array_formula(sheet, row, col, formula, row2, col2) {
        const val2 = +sheet;
        const val3 = +row;
        const val4 = +col;
        const val5 = +row2;
        const val6 = +col2;
        const ptr0 = passStringToWasm0(formula, wasm.__wbindgen_malloc, wasm.__wbindgen_realloc);
        const len0 = WASM_VECTOR_LEN;
        wasm.calc_set_array_formula(this.__wbg_ptr, val2, val3, val4, ptr0, len0, val5, val6);
    }
    /**
     * @param {number} sheet
     * @param {number} row
     * @param {number} col
     * @param {boolean} value
     */
    set_bool(sheet, row, col, value) {
        wasm.calc_set_bool(this.__wbg_ptr, sheet, row, col, value);
    }
    /**
     * @param {number} sheet
     * @param {number} row
     * @param {number} col
     * @param {string} code
     */
    set_error(sheet, row, col, code) {
        const val2 = +sheet;
        const val3 = +row;
        const val4 = +col;
        const ptr0 = passStringToWasm0(code, wasm.__wbindgen_malloc, wasm.__wbindgen_realloc);
        const len0 = WASM_VECTOR_LEN;
        wasm.calc_set_error(this.__wbg_ptr, val2, val3, val4, ptr0, len0);
    }
    /**
     * A formula without the leading "=".
     * @param {number} sheet
     * @param {number} row
     * @param {number} col
     * @param {string} formula
     */
    set_formula(sheet, row, col, formula) {
        const val2 = +sheet;
        const val3 = +row;
        const val4 = +col;
        const ptr0 = passStringToWasm0(formula, wasm.__wbindgen_malloc, wasm.__wbindgen_realloc);
        const len0 = WASM_VECTOR_LEN;
        wasm.calc_set_formula(this.__wbg_ptr, val2, val3, val4, ptr0, len0);
    }
    /**
     * @param {number} sheet
     * @param {number} row
     * @param {number} col
     * @param {number} value
     */
    set_number(sheet, row, col, value) {
        wasm.calc_set_number(this.__wbg_ptr, sheet, row, col, value);
    }
    /**
     * @param {number} sheet
     * @param {number} row
     * @param {number} col
     * @param {string} value
     */
    set_text(sheet, row, col, value) {
        const val2 = +sheet;
        const val3 = +row;
        const val4 = +col;
        const ptr0 = passStringToWasm0(value, wasm.__wbindgen_malloc, wasm.__wbindgen_realloc);
        const len0 = WASM_VECTOR_LEN;
        wasm.calc_set_text(this.__wbg_ptr, val2, val3, val4, ptr0, len0);
    }
    /**
     * Value of one cell as JSON (null for empty).
     * @param {number} sheet
     * @param {number} row
     * @param {number} col
     * @returns {string}
     */
    value(sheet, row, col) {
        let deferred1_0;
        let deferred1_1;
        try {
            const ret = wasm.calc_value(this.__wbg_ptr, sheet, row, col);
            deferred1_0 = ret[0];
            deferred1_1 = ret[1];
            return getStringFromWasm0(ret[0], ret[1]);
        } finally {
            wasm.__wbindgen_free(deferred1_0, deferred1_1, 1);
        }
    }
}
if (Symbol.dispose) Calc.prototype[Symbol.dispose] = Calc.prototype.free;
function __wbg_get_imports() {
    const import0 = {
        __proto__: null,
        __wbg___wbindgen_throw_4c88d8bf264fd984: function(arg0, arg1) {
            throw new Error(getStringFromWasm0(arg0, arg1));
        },
        __wbindgen_init_externref_table: function() {
            const table = wasm.__wbindgen_externrefs;
            table.set(0, undefined);
            table.set(1024, undefined);
            table.set(1025, null);
            table.set(1026, true);
            table.set(1027, false);
        },
    };
    return {
        __proto__: null,
        "./calc_bg.js": import0,
    };
}

const CalcFinalization = (typeof FinalizationRegistry === 'undefined')
    ? { register: () => {}, unregister: () => {} }
    : new FinalizationRegistry(ptr => wasm.__wbg_calc_free(ptr, 1));

function getStringFromWasm0(ptr, len) {
    ptr = ptr >>> 0;
    return decodeText(getUint8ArrayMemory0().subarray(ptr, ptr + len));
}

let cachedUint8ArrayMemory0 = null;
function getUint8ArrayMemory0() {
    if (cachedUint8ArrayMemory0 === null || cachedUint8ArrayMemory0.byteLength === 0) {
        cachedUint8ArrayMemory0 = new Uint8Array(wasm.memory.buffer);
    }
    return cachedUint8ArrayMemory0;
}

function passStringToWasm0(arg, malloc, realloc) {
    if (realloc === undefined) {
        const buf = cachedTextEncoder.encode(arg);
        const ptr = malloc(buf.length, 1) >>> 0;
        getUint8ArrayMemory0().subarray(ptr, ptr + buf.length).set(buf);
        WASM_VECTOR_LEN = buf.length;
        return ptr;
    }

    let len = arg.length;
    let ptr = malloc(len, 1) >>> 0;

    const mem = getUint8ArrayMemory0();

    let offset = 0;

    for (; offset < len; offset++) {
        const code = arg.charCodeAt(offset);
        if (code > 0x7F) break;
        mem[ptr + offset] = code;
    }
    if (offset !== len) {
        if (offset !== 0) {
            arg = arg.slice(offset);
        }
        ptr = realloc(ptr, len, len = offset + arg.length * 3, 1) >>> 0;
        const view = getUint8ArrayMemory0().subarray(ptr + offset, ptr + len);
        const ret = cachedTextEncoder.encodeInto(arg, view);

        offset += ret.written;
        ptr = realloc(ptr, len, offset, 1) >>> 0;
    }

    WASM_VECTOR_LEN = offset;
    return ptr;
}

let cachedTextDecoder = new TextDecoder('utf-8', { ignoreBOM: true });
cachedTextDecoder.decode();
const MAX_SAFARI_DECODE_BYTES = 2146435072;
let numBytesDecoded = 0;
function decodeText(bytes) {
    numBytesDecoded += bytes.length;
    if (numBytesDecoded >= MAX_SAFARI_DECODE_BYTES) {
        cachedTextDecoder = new TextDecoder('utf-8', { ignoreBOM: true });
        cachedTextDecoder.decode();
        numBytesDecoded = bytes.length;
    }
    return cachedTextDecoder.decode(bytes);
}

const cachedTextEncoder = new TextEncoder();

if (!('encodeInto' in cachedTextEncoder)) {
    cachedTextEncoder.encodeInto = function (arg, view) {
        const buf = cachedTextEncoder.encode(arg);
        view.set(buf);
        return {
            read: arg.length,
            written: buf.length
        };
    };
}

let WASM_VECTOR_LEN = 0;

let wasmModule, wasmInstance, wasm;
function __wbg_finalize_init(instance, module) {
    wasmInstance = instance;
    wasm = instance.exports;
    wasmModule = module;
    cachedUint8ArrayMemory0 = null;
    wasm.__wbindgen_start();
    return wasm;
}

async function __wbg_load(module, imports) {
    if (typeof Response === 'function' && module instanceof Response) {
        if (!module.ok) {
            throw new Error(`failed to fetch Wasm: ${module.status} ${module.statusText} fetching '${module.url}'`);
        }

        if (typeof WebAssembly.instantiateStreaming === 'function') {
            try {
                return await WebAssembly.instantiateStreaming(module, imports);
            } catch (e) {
                const validResponse = expectedResponseType(module.type);

                if (validResponse && module.headers.get('Content-Type') !== 'application/wasm') {
                    console.warn("`WebAssembly.instantiateStreaming` failed because your server does not serve Wasm with `application/wasm` MIME type. Falling back to `WebAssembly.instantiate` which is slower. Original error:\n", e);

                } else { throw e; }
            }
        }

        const bytes = await module.arrayBuffer();
        return await WebAssembly.instantiate(bytes, imports);
    } else {
        const instance = await WebAssembly.instantiate(module, imports);

        if (instance instanceof WebAssembly.Instance) {
            return { instance, module };
        } else {
            return instance;
        }
    }

    function expectedResponseType(type) {
        switch (type) {
            case 'basic': case 'cors': case 'default': return true;
        }
        return false;
    }
}

function initSync(module) {
    if (wasm !== undefined) return wasm;


    if (module !== undefined) {
        if (Object.getPrototypeOf(module) === Object.prototype) {
            ({module} = module)
        } else {
            console.warn('using deprecated parameters for `initSync()`; pass a single object instead')
        }
    }

    const imports = __wbg_get_imports();
    if (!(module instanceof WebAssembly.Module)) {
        module = new WebAssembly.Module(module);
    }
    const instance = new WebAssembly.Instance(module, imports);
    return __wbg_finalize_init(instance, module);
}

let __wbg_init_promise;
async function __wbg_init(module_or_path) {
    if (wasm !== undefined) return wasm;
    if (__wbg_init_promise === undefined) {
        __wbg_init_promise = __wbg_init_once(module_or_path);
        __wbg_init_promise.catch(() => { __wbg_init_promise = undefined; });
    }
    return __wbg_init_promise;
}

async function __wbg_init_once(module_or_path) {

    if (module_or_path !== undefined) {
        if (Object.getPrototypeOf(module_or_path) === Object.prototype) {
            ({module_or_path} = module_or_path)
        } else {
            console.warn('using deprecated parameters for the initialization function; pass a single object instead')
        }
    }

    if (module_or_path === undefined) {
        module_or_path = new URL('calc_bg.wasm', import.meta.url);
    }
    const imports = __wbg_get_imports();

    if (typeof module_or_path === 'string' || (typeof Request === 'function' && module_or_path instanceof Request) || (typeof URL === 'function' && module_or_path instanceof URL)) {
        module_or_path = fetch(module_or_path);
    }

    const { instance, module } = await __wbg_load(await module_or_path, imports);

    return __wbg_finalize_init(instance, module);
}

export { initSync, __wbg_init as default };
