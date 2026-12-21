/** VBA runtime values and coercion rules. */

/** VBA run-time error (Err.Number / Err.Description). */
export class VbaError extends Error {
  constructor(readonly number: number, description?: string, readonly source = "VBAProject") {
    super(description ?? ERROR_TEXT[number] ?? `Application-defined or object-defined error`);
  }
  get description(): string { return this.message; }
}

export const ERROR_TEXT: Record<number, string> = {
  3: "Return without GoSub",
  5: "Invalid procedure call or argument",
  6: "Overflow",
  7: "Out of memory",
  9: "Subscript out of range",
  10: "This array is fixed or temporarily locked",
  11: "Division by zero",
  13: "Type mismatch",
  20: "Resume without error",
  35: "Sub or Function not defined",
  53: "File not found",
  91: "Object variable or With block variable not set",
  92: "For loop not initialized",
  94: "Invalid use of Null",
  424: "Object required",
  438: "Object doesn't support this property or method",
  449: "Argument not optional",
  450: "Wrong number of arguments or invalid property assignment",
  457: "This key is already associated with an element of this collection",
  1004: "Application-defined or object-defined error",
};

/** The VBA Null value (a singleton). */
export class VbNullT { private readonly _null = true; }
export const VbNull = new VbNullT();
/** Marker for a missing Optional Variant argument (a singleton). */
export class MissingT { private readonly _missing = true; }
export const Missing = new MissingT();

export class VbDate {
  /** OLE Automation date: days since 1899-12-30, fraction = time of day. */
  constructor(readonly serial: number) {}
  static fromParts(y: number, m: number, d: number, h = 0, mi = 0, s = 0): VbDate {
    return new VbDate(Date.UTC(y, m - 1, d) / 86400000 + 25569 + (h * 3600 + mi * 60 + s) / 86400);
  }
  static now(): VbDate {
    const n = new Date();
    return VbDate.fromParts(n.getFullYear(), n.getMonth() + 1, n.getDate(), n.getHours(), n.getMinutes(), n.getSeconds() + n.getMilliseconds() / 1000);
  }
  /** Calendar parts in "local wall clock" terms (dates carry no time zone in VBA). */
  parts(): { y: number; m: number; d: number; h: number; mi: number; s: number; dow: number } {
    const days = Math.floor(this.serial);
    let frac = Math.abs(this.serial - days);
    // Negative serials: time part is still the positive fraction (VBA semantics).
    if (this.serial < 0 && frac !== 0) frac = Math.abs(this.serial) - Math.floor(Math.abs(this.serial));
    const dt = new Date((days - 25569) * 86400000);
    let secs = Math.round(frac * 86400);
    if (secs >= 86400) secs = 86399;
    return {
      y: dt.getUTCFullYear(), m: dt.getUTCMonth() + 1, d: dt.getUTCDate(),
      h: Math.floor(secs / 3600), mi: Math.floor((secs % 3600) / 60), s: secs % 60,
      dow: dt.getUTCDay() + 1, // vbSunday = 1
    };
  }
}

/** Anything a VBA object reference can point to. */
export interface VbObject {
  /** Type name returned by TypeName(). */
  readonly typeName: string;
  /**
   * Get a property or call a method. name "" = default member.
   * Throw VbaError(438) if unsupported.
   */
  get(name: string, args: Value[], named?: Record<string, Value>): Value;
  /** Let/Set a property. */
  set(name: string, args: Value[], value: Value, named?: Record<string, Value>): void;
  /** Optional For Each support. */
  enumerate?(): Iterable<Value>;
}

export function isVbObject(v: unknown): v is VbObject {
  return typeof v === "object" && v !== null && typeof (v as VbObject).get === "function" && typeof (v as VbObject).set === "function";
}

export class VbArray {
  /** Lower bounds and lengths for each dimension. */
  constructor(public lb: number[], public len: number[], public data: Value[], public elemType = "Variant", public fixed = false) {}

  static create(bounds: [number, number][], elemType: string, init: () => Value): VbArray {
    const lb = bounds.map((b) => b[0]);
    const len = bounds.map((b) => Math.max(0, b[1] - b[0] + 1));
    const total = len.reduce((a, b) => a * b, 1);
    const data = new Array<Value>(total);
    for (let i = 0; i < total; i++) data[i] = init();
    return new VbArray(lb, len, data, elemType);
  }
  get dims(): number { return this.lb.length; }
  ubound(d: number): number { return this.lb[d] + this.len[d] - 1; }
  index(idx: number[]): number {
    if (idx.length !== this.lb.length) throw new VbaError(9);
    // Column-major like VBA: the first index varies fastest, so ReDim Preserve
    // of the last dimension is a simple append.
    let off = 0;
    for (let d = 0, mul = 1; d < this.lb.length; d++) {
      const i = idx[d] - this.lb[d];
      if (!(i >= 0 && i < this.len[d])) throw new VbaError(9);
      off += i * mul;
      mul *= this.len[d];
    }
    return off;
  }
  get(idx: number[]): Value { return this.data[this.index(idx)]; }
  put(idx: number[], v: Value): void { this.data[this.index(idx)] = v; }
  clone(): VbArray { return new VbArray([...this.lb], [...this.len], this.data.map(copyValue), this.elemType, this.fixed); }
}

/** User-defined Type instance (value semantics). */
export class VbRecord {
  constructor(readonly typeName: string, readonly fields: Map<string, Value>) {}
  clone(): VbRecord {
    const m = new Map<string, Value>();
    for (const [k, v] of this.fields) m.set(k, copyValue(v));
    return new VbRecord(this.typeName, m);
  }
}

/** Value of an Excel cell error (#N/A etc.) carried in a Variant: CVErr. */
export class VbErrorValue {
  constructor(readonly code: number) {}
}

export type Value =
  | undefined // Empty
  | VbNullT
  | MissingT
  | boolean
  | number
  | string
  | VbDate
  | VbArray
  | VbRecord
  | VbErrorValue
  | VbObject
  | null; // Nothing

/** Arrays and records have value semantics when assigned. */
export function copyValue(v: Value): Value {
  if (v instanceof VbArray || v instanceof VbRecord) return v.clone();
  return v;
}

// ---- coercion ---------------------------------------------------------------

export function isNumericString(s: string): boolean {
  const t = s.trim();
  if (t === "") return false;
  if (/^&H[0-9A-F]+$/i.test(t) || /^&O[0-7]+$/i.test(t)) return true;
  return /^[+-]?(\d[\d,]*\.?\d*|\.\d+)([eEdD][+-]?\d+)?$/.test(t.replace(/^\$/, "")) || /^\(\d[\d,]*\.?\d*\)$/.test(t);
}

export function parseNumberString(s: string): number | undefined {
  const t = s.trim();
  if (/^&H[0-9A-F]+$/i.test(t)) return parseInt(t.slice(2), 16);
  if (/^&O[0-7]+$/i.test(t)) return parseInt(t.slice(2), 8);
  if (!isNumericString(t)) return undefined;
  const neg = /^\(.*\)$/.test(t);
  const n = parseFloat(t.replace(/[(),$]/g, "").replace(/[dD]/, "e"));
  return neg ? -n : n;
}

const MONTHS = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"];

/** Parse a date string the way CDate does (US-style month/day order for ambiguous dates). */
export function parseDateString(s: string): VbDate | undefined {
  const t = s.trim();
  if (!t) return undefined;
  let rest = t;
  let h = 0, mi = 0, se = 0, hasTime = false;
  const tm = /(\d{1,2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?\s*([AaPp][Mm])?\s*$/.exec(rest);
  if (tm) {
    hasTime = true;
    h = +tm[1]; mi = +tm[2]; se = tm[3] ? Math.round(+tm[3]) : 0;
    if (tm[4]) {
      const pm = tm[4].toLowerCase() === "pm";
      if (h === 12) h = pm ? 12 : 0; else if (pm) h += 12;
    }
    if (h > 23 || mi > 59 || se > 59) return undefined;
    rest = rest.slice(0, tm.index).trim().replace(/[T,]$/, "").trim();
  }
  if (!rest) return hasTime ? new VbDate((h * 3600 + mi * 60 + se) / 86400) : undefined;
  let y: number, m: number, d: number;
  let mm: RegExpExecArray | null;
  if ((mm = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})T?$/.exec(rest))) { y = +mm[1]; m = +mm[2]; d = +mm[3]; }
  else if ((mm = /^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})$/.exec(rest))) {
    let a = +mm[1], b = +mm[2];
    y = +mm[3];
    if (a > 12 && b <= 12) [a, b] = [b, a]; // day-first when unambiguous
    m = a; d = b;
  } else if ((mm = /^(\d{1,2})[-/ ]([A-Za-z]{3,})\.?[-/ ,]*(\d{2,4})$/.exec(rest))) {
    d = +mm[1]; m = MONTHS.indexOf(mm[2].slice(0, 3).toLowerCase()) + 1; y = +mm[3];
  } else if ((mm = /^([A-Za-z]{3,})\.?[-/ ](\d{1,2}),?[-/ ]*(\d{2,4})$/.exec(rest))) {
    m = MONTHS.indexOf(mm[1].slice(0, 3).toLowerCase()) + 1; d = +mm[2]; y = +mm[3];
  } else if ((mm = /^(\d{1,2})[-/](\d{1,2})$/.exec(rest))) {
    m = +mm[1]; d = +mm[2]; y = new Date().getFullYear();
  } else return undefined;
  if (y < 100) y += y < 30 ? 2000 : 1900;
  if (!(m >= 1 && m <= 12 && d >= 1 && d <= 31)) return undefined;
  const dt = new Date(Date.UTC(y, m - 1, d));
  if (dt.getUTCMonth() !== m - 1) return undefined;
  return VbDate.fromParts(y, m, d, h, mi, se);
}

/** Resolve an object's default member until a non-object remains. */
export function deref(v: Value): Value {
  let guard = 0;
  while (isVbObject(v)) {
    if (guard++ > 10) break;
    v = v.get("", []);
  }
  return v;
}

export function toNumber(v: Value): number {
  v = deref(v);
  if (v === undefined) return 0;
  if (typeof v === "number") return v;
  if (typeof v === "boolean") return v ? -1 : 0;
  if (v instanceof VbDate) return v.serial;
  if (typeof v === "string") {
    const n = parseNumberString(v);
    if (n !== undefined) return n;
    const d = parseDateString(v);
    if (d) return d.serial;
    throw new VbaError(13);
  }
  if (v === VbNull) throw new VbaError(94);
  if (v === null) throw new VbaError(91);
  throw new VbaError(13);
}

/** Banker's rounding as used by CInt/CLng. */
export function bankersRound(x: number): number {
  const f = Math.floor(x);
  const diff = x - f;
  if (diff > 0.5) return f + 1;
  if (diff < 0.5) return f;
  return f % 2 === 0 ? f : f + 1;
}

export function toLong(v: Value): number {
  const n = bankersRound(toNumber(v));
  if (n > 2147483647 || n < -2147483648) throw new VbaError(6);
  return n;
}
export function toInteger(v: Value): number {
  const n = bankersRound(toNumber(v));
  if (n > 32767 || n < -32768) throw new VbaError(6);
  return n;
}

export function toBool(v: Value): boolean {
  v = deref(v);
  if (typeof v === "boolean") return v;
  if (v === undefined) return false;
  if (typeof v === "number") return v !== 0;
  if (v instanceof VbDate) return v.serial !== 0;
  if (typeof v === "string") {
    const t = v.trim().toLowerCase();
    if (t === "true") return true;
    if (t === "false") return false;
    const n = parseNumberString(v);
    if (n !== undefined) return n !== 0;
    throw new VbaError(13);
  }
  if (v === VbNull) throw new VbaError(94);
  throw new VbaError(13);
}

/** Format a Double the way VBA's CStr does (up to 15 significant digits). */
export function numToString(n: number): string {
  if (Number.isInteger(n) && Math.abs(n) < 1e15) return String(n);
  if (!isFinite(n)) return n > 0 ? "1.#INF" : n < 0 ? "-1.#INF" : "-1.#IND";
  let s = n.toPrecision(15);
  if (/e/.test(s)) {
    const [mant, exp] = s.split("e");
    let m = mant.includes(".") ? mant.replace(/0+$/, "").replace(/\.$/, "") : mant;
    const e = parseInt(exp, 10);
    if (e >= -5 && e < 15 && Math.abs(e) < 15) return String(Number(s));
    return `${m}E${e < 0 ? "-" : "+"}${String(Math.abs(e)).padStart(2, "0")}`;
  }
  if (s.includes(".")) s = s.replace(/0+$/, "").replace(/\.$/, "");
  if (Math.abs(n) < 1e-4 && n !== 0) {
    const e = Math.floor(Math.log10(Math.abs(n)));
    const m = Number((n / 10 ** e).toPrecision(15));
    return `${m}E-${String(-e).padStart(2, "0")}`;
  }
  return s;
}

export function dateToString(d: VbDate): string {
  const p = d.parts();
  const hasDate = Math.floor(d.serial) !== 0;
  const hasTime = d.serial !== Math.floor(d.serial);
  const datePart = `${p.m}/${p.d}/${p.y}`;
  const h12 = p.h % 12 === 0 ? 12 : p.h % 12;
  const timePart = `${h12}:${String(p.mi).padStart(2, "0")}:${String(p.s).padStart(2, "0")} ${p.h < 12 ? "AM" : "PM"}`;
  if (hasDate && hasTime) return `${datePart} ${timePart}`;
  if (hasTime) return timePart;
  return datePart;
}

export function toStr(v: Value): string {
  v = deref(v);
  if (typeof v === "string") return v;
  if (v === undefined) return "";
  if (typeof v === "number") return numToString(v);
  if (typeof v === "boolean") return v ? "True" : "False";
  if (v instanceof VbDate) return dateToString(v);
  if (v instanceof VbErrorValue) return `Error ${v.code}`;
  if (v === VbNull) throw new VbaError(94);
  if (v === null) throw new VbaError(91);
  throw new VbaError(13);
}

export function toDate(v: Value): VbDate {
  v = deref(v);
  if (v instanceof VbDate) return v;
  if (typeof v === "string") {
    const d = parseDateString(v);
    if (d) return d;
    const n = parseNumberString(v);
    if (n !== undefined) return new VbDate(n);
    throw new VbaError(13);
  }
  return new VbDate(toNumber(v));
}

export function typeName(v: Value): string {
  if (v === undefined) return "Empty";
  if (v === VbNull) return "Null";
  if (v === null) return "Nothing";
  if (v === Missing) return "Error";
  if (typeof v === "boolean") return "Boolean";
  if (typeof v === "string") return "String";
  if (typeof v === "number") return Number.isInteger(v) && Math.abs(v) <= 2147483647 ? (Math.abs(v) <= 32767 ? "Integer" : "Long") : "Double";
  if (v instanceof VbDate) return "Date";
  if (v instanceof VbErrorValue) return "Error";
  if (v instanceof VbArray) return v.elemType + "()";
  if (v instanceof VbRecord) return v.typeName;
  return (v as VbObject).typeName;
}

export function varType(v: Value): number {
  if (v === undefined) return 0;
  if (v === VbNull) return 1;
  if (v === null) return 9;
  if (v === Missing) return 10;
  if (typeof v === "boolean") return 11;
  if (typeof v === "string") return 8;
  if (typeof v === "number") return Number.isInteger(v) && Math.abs(v) <= 2147483647 ? (Math.abs(v) <= 32767 ? 2 : 3) : 5;
  if (v instanceof VbDate) return 7;
  if (v instanceof VbErrorValue) return 10;
  if (v instanceof VbArray) {
    const base: Record<string, number> = { integer: 2, long: 3, single: 4, double: 5, currency: 6, date: 7, string: 8, object: 9, boolean: 11, variant: 12, byte: 17 };
    return 8192 + (base[v.elemType.toLowerCase()] ?? 12);
  }
  if (v instanceof VbRecord) return 36;
  return 9;
}

/** Default value for a declared type. */
export function defaultFor(type: string | undefined): Value {
  switch ((type ?? "variant").toLowerCase()) {
    case "integer": case "long": case "longlong": case "longptr": case "single": case "double": case "currency": case "byte": case "decimal":
      return 0;
    case "string": return "";
    case "boolean": return false;
    case "date": return new VbDate(0);
    case "variant": return undefined;
    default: return null; // Object / class types
  }
}

/** Coerce a value for storage in a variable of the given declared type. */
export function coerceTo(type: string | undefined, v: Value): Value {
  if (v === Missing) return v;
  switch ((type ?? "variant").toLowerCase()) {
    case "variant": return isVbObject(v) || v === null ? v : copyValue(v);
    case "long": case "longlong": case "longptr": return toLong(v);
    case "integer": return toInteger(v);
    case "byte": { const n = bankersRound(toNumber(v)); if (n < 0 || n > 255) throw new VbaError(6); return n; }
    case "double": case "decimal": return toNumber(v);
    case "single": return Math.fround(toNumber(v));
    case "currency": return Math.round(toNumber(v) * 10000) / 10000;
    case "string": return toStr(v);
    case "boolean": return toBool(v);
    case "date": return toDate(v);
    case "object": if (v !== null && !isVbObject(v)) throw new VbaError(13); return v;
    default: return v;
  }
}
