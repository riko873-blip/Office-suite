import { formatValue } from "@office/numfmt";
import type { Runtime, VbaHost } from "./interpreter";
import { strCompare } from "./operators";
import {
  Missing, VbArray, VbDate, VbErrorValue, VbNull, VbRecord, VbaError, bankersRound, deref, isNumericString, isVbObject,
  numToString, parseDateString, parseNumberString, toBool, toDate, toInteger, toLong, toNumber, toStr, typeName, varType,
  type Value,
} from "./values";

export interface BuiltinCtx {
  rt: Runtime;
  host: VbaHost;
  textCompare: boolean;
}

type Fn = (a: Value[], ctx: BuiltinCtx, named?: Record<string, Value>) => Value;

const given = (v: Value) => v !== undefined && v !== Missing;
const arg = (a: Value[], i: number, named: Record<string, Value> | undefined, name: string): Value => {
  const v = a[i];
  if (v !== undefined && v !== Missing) return deref(v);
  const n = named?.[name.toLowerCase()];
  return n === undefined ? undefined : deref(n);
};
const nullable = (v: Value, f: (v: Value) => Value): Value => (v === VbNull ? VbNull : f(v));
const s = (v: Value) => toStr(v);
const n = (v: Value) => toNumber(v);
const l = (v: Value) => toLong(v);

const DAY_NAMES = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
const MONTH_NAMES = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];

function dateSerial(y: number, m: number, d: number): VbDate {
  if (y >= 0 && y < 30) y += 2000;
  else if (y >= 30 && y < 100) y += 1900;
  // JS Date.UTC handles month/day overflow like VBA does.
  return new VbDate(Date.UTC(y, m - 1, d) / 86400000 + 25569);
}

function timeSerial(h: number, m: number, sec: number): number {
  return (h * 3600 + m * 60 + sec) / 86400;
}

function addMonths(d: VbDate, months: number): VbDate {
  const p = d.parts();
  const target = new Date(Date.UTC(p.y, p.m - 1 + months, 1));
  const lastDay = new Date(Date.UTC(target.getUTCFullYear(), target.getUTCMonth() + 1, 0)).getUTCDate();
  const day = Math.min(p.d, lastDay);
  const frac = d.serial - Math.floor(d.serial);
  return new VbDate(Date.UTC(target.getUTCFullYear(), target.getUTCMonth(), day) / 86400000 + 25569 + frac);
}

function intervalOf(v: Value): string {
  return s(v).toLowerCase();
}

function weekdayOf(d: VbDate, firstDay: number): number {
  const dow = d.parts().dow; // 1 = Sunday
  const fd = firstDay === 0 ? 1 : firstDay;
  return ((dow - fd + 7) % 7) + 1;
}

function dateAdd(interval: string, num: number, d: VbDate): VbDate {
  const k = Math.trunc(num);
  switch (interval) {
    case "yyyy": return addMonths(d, k * 12);
    case "q": return addMonths(d, k * 3);
    case "m": return addMonths(d, k);
    case "y": case "d": case "w": return new VbDate(d.serial + k);
    case "ww": return new VbDate(d.serial + k * 7);
    case "h": return new VbDate(d.serial + num / 24);
    case "n": return new VbDate(d.serial + num / 1440);
    case "s": return new VbDate(d.serial + num / 86400);
  }
  throw new VbaError(5);
}

function dateDiff(interval: string, a: VbDate, b: VbDate, firstDay: number): number {
  const pa = a.parts(), pb = b.parts();
  switch (interval) {
    case "yyyy": return pb.y - pa.y;
    case "q": return (pb.y * 4 + Math.floor((pb.m - 1) / 3)) - (pa.y * 4 + Math.floor((pa.m - 1) / 3));
    case "m": return (pb.y * 12 + pb.m) - (pa.y * 12 + pa.m);
    case "y": case "d": return Math.floor(b.serial) - Math.floor(a.serial);
    case "w": return Math.trunc((Math.floor(b.serial) - Math.floor(a.serial)) / 7);
    case "ww": {
      const fd = firstDay || 1;
      const startOfWeek = (x: VbDate) => Math.floor(x.serial) - (weekdayOf(x, fd) - 1);
      return Math.round((startOfWeek(b) - startOfWeek(a)) / 7);
    }
    case "h": return Math.floor(b.serial * 24 + 1e-9) - Math.floor(a.serial * 24 + 1e-9);
    case "n": return Math.floor(b.serial * 1440 + 1e-9) - Math.floor(a.serial * 1440 + 1e-9);
    case "s": return Math.round(b.serial * 86400) - Math.round(a.serial * 86400);
  }
  throw new VbaError(5);
}

function datePart(interval: string, d: VbDate, firstDay: number): number {
  const p = d.parts();
  switch (interval) {
    case "yyyy": return p.y;
    case "q": return Math.floor((p.m - 1) / 3) + 1;
    case "m": return p.m;
    case "y": return Math.floor(d.serial) - Math.floor(dateSerial(p.y, 1, 1).serial) + 1;
    case "d": return p.d;
    case "w": return weekdayOf(d, firstDay || 1);
    case "ww": {
      const jan1 = dateSerial(p.y, 1, 1);
      return Math.floor((Math.floor(d.serial) - Math.floor(jan1.serial) + weekdayOf(jan1, firstDay || 1) - 1) / 7) + 1;
    }
    case "h": return p.h;
    case "n": return p.mi;
    case "s": return p.s;
  }
  throw new VbaError(5);
}

/** VBA Format() */
export function vbaFormat(v: Value, fmt: string): string {
  v = deref(v);
  if (v === undefined) return "";
  if (v === VbNull) return "";
  if (typeof v === "string") {
    if (fmt === "") return v;
    const num = parseNumberString(v);
    if (num !== undefined && !/[@&<>!]/.test(fmt)) return formatValue(num, fmt, { mode: "vba", generalText: numToString }).text;
    const dt = parseDateString(v);
    if (dt && /[dmyhns]/i.test(fmt) && !/[@&]/.test(fmt)) return formatValue(dt.serial, fmt, { mode: "vba", isDate: true }).text;
    return formatString(v, fmt);
  }
  if (v instanceof VbDate) {
    if (fmt === "" || /^general date$/i.test(fmt)) return toStr(v);
    return formatValue(v.serial, fmt, { mode: "vba", isDate: true }).text;
  }
  if (typeof v === "boolean") {
    if (fmt === "") return v ? "True" : "False";
    return formatValue(v, fmt, { mode: "vba", generalText: numToString }).text;
  }
  if (typeof v === "number") return formatValue(v, fmt, { mode: "vba", generalText: numToString }).text;
  throw new VbaError(13);
}

/** String formats: @ & < > ! */
function formatString(str: string, fmt: string): string {
  let lower = false, upper = false, ltr = false;
  let f = "";
  for (const c of fmt) {
    if (c === "<") lower = true;
    else if (c === ">") upper = true;
    else if (c === "!") ltr = true;
    else f += c;
  }
  if (lower) str = str.toLowerCase();
  if (upper) str = str.toUpperCase();
  const slots = [...f].filter((c) => c === "@" || c === "&").length;
  if (!slots) return str;
  const chars = [...str];
  const out: string[] = [];
  const fchars = [...f];
  if (ltr) {
    let k = 0;
    for (const c of fchars) {
      if (c === "@") out.push(k < chars.length ? chars[k++] : " ");
      else if (c === "&") out.push(k < chars.length ? chars[k++] : "");
      else out.push(c);
    }
    return out.join("") + chars.slice(k).join("");
  }
  let k = chars.length - 1;
  for (let i = fchars.length - 1; i >= 0; i--) {
    const c = fchars[i];
    if (c === "@") out.push(k >= 0 ? chars[k--] : " ");
    else if (c === "&") out.push(k >= 0 ? chars[k--] : "");
    else out.push(c);
  }
  return chars.slice(0, k + 1).join("") + out.reverse().join("");
}

function vbRound(x: number, digits: number): number {
  const f = 10 ** digits;
  const v = Number((x * f).toPrecision(15));
  return bankersRound(v) / f;
}

function splitFn(str: string, delim: string, limit: number, text: boolean): VbArray {
  let parts: string[];
  if (str === "") parts = [];
  else if (delim === "") parts = [str];
  else if (text) {
    parts = [];
    const ls = str.toLowerCase(), ld = delim.toLowerCase();
    let pos = 0;
    for (;;) {
      if (limit > 0 && parts.length === limit - 1) { parts.push(str.slice(pos)); break; }
      const i = ls.indexOf(ld, pos);
      if (i < 0) { parts.push(str.slice(pos)); break; }
      parts.push(str.slice(pos, i));
      pos = i + delim.length;
    }
  } else {
    parts = str.split(delim);
    if (limit > 0 && parts.length > limit) parts = [...parts.slice(0, limit - 1), parts.slice(limit - 1).join(delim)];
  }
  return new VbArray([0], [parts.length], parts, "String");
}

function inStr(start: number, s1: string, s2: string, text: boolean): number {
  if (start < 1) throw new VbaError(5);
  if (s2 === "") return start <= s1.length ? start : 0;
  const a = text ? s1.toLowerCase() : s1;
  const b = text ? s2.toLowerCase() : s2;
  return a.indexOf(b, start - 1) + 1;
}

function replaceFn(str: string, find: string, rep: string, start: number, count: number, text: boolean): string {
  let src = str.slice(start - 1);
  if (find === "") return src;
  let out = "";
  let pos = 0;
  let done = 0;
  const hay = text ? src.toLowerCase() : src;
  const needle = text ? find.toLowerCase() : find;
  for (;;) {
    if (count >= 0 && done >= count) break;
    const i = hay.indexOf(needle, pos);
    if (i < 0) break;
    out += src.slice(pos, i) + rep;
    pos = i + find.length;
    done++;
  }
  return out + src.slice(pos);
}

function compareMode(v: Value, ctx: BuiltinCtx): boolean {
  if (!given(v)) return ctx.textCompare;
  return toLong(v) === 1;
}

function arrayOf(v: Value): VbArray {
  v = deref(v);
  if (v instanceof VbArray) return v;
  throw new VbaError(13);
}

function nowSerial(): number { return VbDate.now().serial; }

const F: Record<string, Fn> = {
  // ---- strings
  len: (a) => { const v = a[0]; if (v === VbNull) return VbNull; if (v instanceof VbRecord) return 0; return s(v).length; },
  left: (a) => nullable(a[0], (v) => s(v).slice(0, Math.max(0, l(a[1])))),
  right: (a) => nullable(a[0], (v) => { const t = s(v); const k = l(a[1]); if (k < 0) throw new VbaError(5); return k === 0 ? "" : t.slice(-k); }),
  mid: (a, _c, nm) => nullable(arg(a, 0, nm, "string"), (v) => {
    const t = s(v); const st = l(arg(a, 1, nm, "start")); if (st < 1) throw new VbaError(5);
    const len = arg(a, 2, nm, "length");
    return given(len) ? t.substr(st - 1, Math.max(0, l(len))) : t.slice(st - 1);
  }),
  ucase: (a) => nullable(a[0], (v) => s(v).toUpperCase()),
  lcase: (a) => nullable(a[0], (v) => s(v).toLowerCase()),
  trim: (a) => nullable(a[0], (v) => s(v).replace(/^ +| +$/g, "")),
  ltrim: (a) => nullable(a[0], (v) => s(v).replace(/^ +/, "")),
  rtrim: (a) => nullable(a[0], (v) => s(v).replace(/ +$/, "")),
  space: (a) => " ".repeat(Math.max(0, l(a[0]))),
  string: (a) => { const ch = a[1]; const c = typeof ch === "number" ? String.fromCharCode(ch) : s(ch)[0] ?? ""; return c.repeat(Math.max(0, l(a[0]))); },
  strreverse: (a) => [...s(a[0])].reverse().join(""),
  instr: (a, c) => {
    // InStr([start, ]string1, string2[, compare]): start is required when compare is given.
    const withStart = a.length >= 3;
    const start = withStart ? l(a[0]) : 1;
    const s1 = withStart ? a[1] : a[0];
    const s2 = withStart ? a[2] : a[1];
    if (s1 === VbNull || s2 === VbNull) return VbNull;
    return inStr(start, s(s1), s(s2), compareMode(withStart ? a[3] : undefined, c));
  },
  instrrev: (a, c) => {
    const s1 = s(a[0]), s2 = s(a[1]);
    let start = given(a[2]) ? l(a[2]) : -1;
    if (start === -1) start = s1.length;
    if (s2 === "") return start;
    const text = compareMode(a[3], c);
    const h = text ? s1.toLowerCase() : s1, nd = text ? s2.toLowerCase() : s2;
    const from = start - nd.length;
    return from < 0 ? 0 : h.lastIndexOf(nd, from) + 1;
  },
  replace: (a, c, nm) => {
    const str = arg(a, 0, nm, "expression");
    if (str === VbNull) return VbNull;
    const start = given(arg(a, 3, nm, "start")) ? l(arg(a, 3, nm, "start")) : 1;
    const count = given(arg(a, 4, nm, "count")) ? l(arg(a, 4, nm, "count")) : -1;
    return replaceFn(s(str), s(arg(a, 1, nm, "find")), s(arg(a, 2, nm, "replace")), start, count, compareMode(arg(a, 5, nm, "compare"), c));
  },
  split: (a, c, nm) => splitFn(s(arg(a, 0, nm, "expression")), given(arg(a, 1, nm, "delimiter")) ? s(arg(a, 1, nm, "delimiter")) : " ", given(arg(a, 2, nm, "limit")) ? l(arg(a, 2, nm, "limit")) : -1, compareMode(arg(a, 3, nm, "compare"), c)),
  join: (a) => { const arr = arrayOf(a[0]); return arr.data.map((x) => s(x)).join(given(a[1]) ? s(a[1]) : " "); },
  strcomp: (a, c) => { if (a[0] === VbNull || a[1] === VbNull) return VbNull; return strCompare(s(a[0]), s(a[1]), compareMode(a[2], c)); },
  strconv: (a) => {
    const t = s(a[0]); const mode = l(a[1]);
    if (mode & 1) return t.toUpperCase();
    if (mode & 2) return t.toLowerCase();
    if (mode & 3) return t.replace(/\b\w/g, (m) => m.toUpperCase());
    return t;
  },
  chr: (a) => { const c = l(a[0]); if (c < 0 || c > 255) throw new VbaError(5); return c < 128 ? String.fromCharCode(c) : new TextDecoder("windows-1252").decode(Uint8Array.of(c)); },
  chrw: (a) => String.fromCharCode(l(a[0]) & 0xffff),
  asc: (a) => { const t = s(a[0]); if (!t) throw new VbaError(5); const c = t.charCodeAt(0); if (c < 128) return c; const idx = WIN1252.indexOf(t[0]); return idx >= 0 ? idx + 128 : 63; },
  ascw: (a) => { const t = s(a[0]); if (!t) throw new VbaError(5); return t.charCodeAt(0); },
  format: (a, _c, nm) => vbaFormat(arg(a, 0, nm, "expression"), given(arg(a, 1, nm, "format")) ? s(arg(a, 1, nm, "format")) : ""),
  formatnumber: (a) => vbaFormat(n(a[0]), "#,##0" + (l(given(a[1]) ? a[1] : 2) > 0 ? "." + "0".repeat(l(given(a[1]) ? a[1] : 2)) : "")),
  formatpercent: (a) => vbaFormat(n(a[0]), "0" + (l(given(a[1]) ? a[1] : 2) > 0 ? "." + "0".repeat(l(given(a[1]) ? a[1] : 2)) : "") + "%"),
  formatcurrency: (a) => vbaFormat(n(a[0]), '"$"#,##0.00;("$"#,##0.00)'),
  formatdatetime: (a) => {
    const d = toDate(a[0]); const k = given(a[1]) ? l(a[1]) : 0;
    return vbaFormat(d, ["", "Long Date", "Short Date", "Long Time", "Short Time"][k] ?? "");
  },
  hex: (a) => nullable(a[0], (v) => { const x = l(v); return (x < 0 ? x >>> 0 : x).toString(16).toUpperCase(); }),
  oct: (a) => nullable(a[0], (v) => { const x = l(v); return (x < 0 ? x >>> 0 : x).toString(8); }),
  // ---- conversion
  cstr: (a) => s(a[0]),
  clng: (a) => toLong(a[0]),
  clnglng: (a) => bankersRound(n(a[0])),
  clngptr: (a) => toLong(a[0]),
  cint: (a) => toInteger(a[0]),
  cbyte: (a) => { const x = bankersRound(n(a[0])); if (x < 0 || x > 255) throw new VbaError(6); return x; },
  cdbl: (a) => n(a[0]),
  csng: (a) => Math.fround(n(a[0])),
  ccur: (a) => Math.round(n(a[0]) * 10000) / 10000,
  cdec: (a) => n(a[0]),
  cbool: (a) => toBool(a[0]),
  cdate: (a) => toDate(a[0]),
  cvdate: (a) => toDate(a[0]),
  cvar: (a) => a[0],
  cverr: (a) => new VbErrorValue(l(a[0])),
  val: (a) => {
    const t = s(a[0]).replace(/[ \t\n\r]/g, "");
    const h = /^&H([0-9A-F]+)/i.exec(t); if (h) return parseInt(h[1], 16);
    const o = /^&O([0-7]+)/i.exec(t); if (o) return parseInt(o[1], 8);
    const m = /^[+-]?(\d+\.?\d*|\.\d+)([eEdD][+-]?\d+)?/.exec(t);
    return m ? parseFloat(m[0].replace(/[dD]/, "e")) : 0;
  },
  str: (a) => { const x = n(a[0]); return (x >= 0 ? " " : "") + numToString(x); },
  // ---- type inspection
  isnumeric: (a) => { const v = deref(a[0]); if (typeof v === "number" || typeof v === "boolean" || v === undefined) return true; if (typeof v === "string") return isNumericString(v); return false; },
  isdate: (a) => { const v = deref(a[0]); if (v instanceof VbDate) return true; if (typeof v === "string") return !!parseDateString(v); return false; },
  isempty: (a) => a[0] === undefined,
  isnull: (a) => a[0] === VbNull,
  isobject: (a) => isVbObject(a[0]) || a[0] === null,
  isarray: (a) => a[0] instanceof VbArray,
  iserror: (a) => a[0] instanceof VbErrorValue,
  ismissing: (a) => a[0] === Missing,
  typename: (a) => typeName(a[0]),
  vartype: (a) => varType(a[0]),
  lbound: (a) => { const arr = arrayOf(a[0]); const d = given(a[1]) ? l(a[1]) : 1; if (d < 1 || d > arr.dims) throw new VbaError(9); return arr.lb[d - 1]; },
  ubound: (a) => { const arr = arrayOf(a[0]); const d = given(a[1]) ? l(a[1]) : 1; if (d < 1 || d > arr.dims) throw new VbaError(9); return arr.ubound(d - 1); },
  array: (a) => new VbArray([0], [a.length], a.map((x) => (x === Missing ? undefined : x)), "Variant"),
  iif: (a) => (toBool(a[0]) ? a[1] : a[2]),
  choose: (a) => { const i = l(a[0]); return i >= 1 && i < a.length ? a[i] : VbNull; },
  switch: (a) => { for (let i = 0; i + 1 < a.length; i += 2) if (toBool(a[i])) return a[i + 1]; return VbNull; },
  nz: (a) => (a[0] === VbNull || a[0] === undefined ? (given(a[1]) ? a[1] : "") : a[0]),
  // ---- math
  abs: (a) => nullable(a[0], (v) => Math.abs(n(v))),
  int: (a) => nullable(a[0], (v) => Math.floor(n(v))),
  fix: (a) => nullable(a[0], (v) => Math.trunc(n(v))),
  sgn: (a) => Math.sign(n(a[0])),
  sqr: (a) => { const x = n(a[0]); if (x < 0) throw new VbaError(5); return Math.sqrt(x); },
  exp: (a) => Math.exp(n(a[0])),
  log: (a) => { const x = n(a[0]); if (x <= 0) throw new VbaError(5); return Math.log(x); },
  sin: (a) => Math.sin(n(a[0])),
  cos: (a) => Math.cos(n(a[0])),
  tan: (a) => Math.tan(n(a[0])),
  atn: (a) => Math.atan(n(a[0])),
  round: (a) => vbRound(n(a[0]), given(a[1]) ? l(a[1]) : 0),
  rnd: () => Math.random(),
  randomize: () => undefined,
  // ---- dates
  now: () => VbDate.now(),
  date: () => new VbDate(Math.floor(nowSerial())),
  time: () => { const x = nowSerial(); return new VbDate(x - Math.floor(x)); },
  timer: () => { const d = new Date(); return d.getHours() * 3600 + d.getMinutes() * 60 + d.getSeconds() + d.getMilliseconds() / 1000; },
  dateserial: (a) => dateSerial(l(a[0]), l(a[1]), l(a[2])),
  timeserial: (a) => new VbDate(timeSerial(l(a[0]), l(a[1]), l(a[2]))),
  datevalue: (a) => { const d = toDate(a[0]); return new VbDate(Math.floor(d.serial)); },
  timevalue: (a) => { const d = toDate(a[0]); return new VbDate(d.serial - Math.floor(d.serial)); },
  year: (a) => nullable(a[0], (v) => toDate(v).parts().y),
  month: (a) => nullable(a[0], (v) => toDate(v).parts().m),
  day: (a) => nullable(a[0], (v) => toDate(v).parts().d),
  hour: (a) => nullable(a[0], (v) => toDate(v).parts().h),
  minute: (a) => nullable(a[0], (v) => toDate(v).parts().mi),
  second: (a) => nullable(a[0], (v) => toDate(v).parts().s),
  weekday: (a) => nullable(a[0], (v) => weekdayOf(toDate(v), given(a[1]) ? l(a[1]) : 1)),
  weekdayname: (a) => {
    const w = l(a[0]); const abbr = given(a[1]) && toBool(a[1]); const fd = given(a[2]) ? l(a[2]) || 1 : 1;
    const name = DAY_NAMES[(w - 1 + fd - 1) % 7];
    return abbr ? name.slice(0, 3) : name;
  },
  monthname: (a) => { const m = l(a[0]); if (m < 1 || m > 12) throw new VbaError(5); const nm = MONTH_NAMES[m - 1]; return given(a[1]) && toBool(a[1]) ? nm.slice(0, 3) : nm; },
  dateadd: (a) => dateAdd(intervalOf(a[0]), n(a[1]), toDate(a[2])),
  datediff: (a) => dateDiff(intervalOf(a[0]), toDate(a[1]), toDate(a[2]), given(a[3]) ? l(a[3]) : 1),
  datepart: (a) => datePart(intervalOf(a[0]), toDate(a[1]), given(a[2]) ? l(a[2]) : 1),
  // ---- interaction / environment
  msgbox: (a, c, nm) => {
    const prompt = s(arg(a, 0, nm, "prompt") ?? "");
    const buttons = given(arg(a, 1, nm, "buttons")) ? l(arg(a, 1, nm, "buttons")) : 0;
    const title = given(arg(a, 2, nm, "title")) ? s(arg(a, 2, nm, "title")) : "Microsoft Excel";
    return c.host.msgBox ? c.host.msgBox(prompt, buttons, title) : 1;
  },
  inputbox: (a, c, nm) => {
    const prompt = s(arg(a, 0, nm, "prompt") ?? "");
    const title = given(arg(a, 1, nm, "title")) ? s(arg(a, 1, nm, "title")) : "";
    const def = given(arg(a, 2, nm, "default")) ? s(arg(a, 2, nm, "default")) : "";
    return c.host.inputBox ? c.host.inputBox(prompt, title, def) : def;
  },
  doevents: (_a, c) => { c.host.yield?.(); return 0; },
  environ: (a, c) => {
    const k = given(a[0]) ? a[0] : "";
    if (typeof k === "number") return "";
    const name = s(k);
    if (c.host.hasGlobal("\u0000environ")) return c.host.getGlobal("\u0000environ", [name]);
    const env = (globalThis as { process?: { env?: Record<string, string | undefined> } }).process?.env;
    return env?.[name] ?? env?.[name.toUpperCase()] ?? "";
  },
  createobject: (a, c) => c.rt.newObject(s(a[0])),
  getobject: () => { throw new VbaError(429); },
  callbyname: (a, c) => {
    const obj = a[0]; const proc = s(a[1]); const kind = l(a[2]);
    if (!isVbObject(obj)) throw new VbaError(424);
    if (kind === 4 || kind === 8) { obj.set(proc, a.slice(3, -1), a[a.length - 1]); return undefined; }
    return obj.get(proc, a.slice(3));
  },
  rgb: (a) => (l(a[0]) & 255) + (l(a[1]) & 255) * 256 + (l(a[2]) & 255) * 65536,
  qbcolor: (a) => [0, 0x800000, 0x8000, 0x808000, 0x80, 0x800080, 0x8080, 0xc0c0c0, 0x808080, 0xff0000, 0xff00, 0xffff00, 0xff, 0xff00ff, 0xffff, 0xffffff][l(a[0])] ?? 0,
  beep: () => undefined,
  // ---- files (minimal; host may provide real implementations later)
  dir: (a, c) => (c.host.hasGlobal("\u0000dir") ? c.host.getGlobal("\u0000dir", a) : ""),
  freefile: () => 1,
  curdir: () => "",
  // ---- financial basics
  pmt: (a) => { const r = n(a[0]), np = n(a[1]), pv = n(a[2]), fv = given(a[3]) ? n(a[3]) : 0, t = given(a[4]) ? n(a[4]) : 0; if (r === 0) return -(pv + fv) / np; const f = (1 + r) ** np; return -(r * (pv * f + fv)) / ((1 + r * t) * (f - 1)); },
};

const WIN1252 = new TextDecoder("windows-1252").decode(Uint8Array.from({ length: 128 }, (_, i) => i + 128));

// `$` variants (Left$, Mid$, Format$ ...) behave the same but return String.
for (const k of ["left", "right", "mid", "ucase", "lcase", "trim", "ltrim", "rtrim", "space", "string", "chr", "chrw", "format", "hex", "oct", "str", "environ", "dir", "curdir", "input", "date", "time", "error", "command"]) {
  if (F[k]) F[k + "$"] = F[k];
}
F["error"] = (a, c) => (given(a[0]) ? `Application-defined or object-defined error` : c.rt.err.description);
F["error$"] = F["error"];

export function hasBuiltin(k: string): boolean {
  return k in F;
}

export function callBuiltin(k: string, args: Value[], ctx: BuiltinCtx, named?: Record<string, Value>): Value {
  const a = args.map((v) => (isVbObject(v) && !["isobject", "typename", "vartype", "callbyname", "iif", "array", "isempty", "isnull", "ismissing", "choose", "switch"].includes(k) ? deref(v) : v));
  return F[k](a, ctx, named);
}

export const BUILTIN_CONSTANTS: Record<string, Value> = {
  vbcrlf: "\r\n", vbnewline: "\r\n", vbcr: "\r", vblf: "\n", vbtab: "\t", vbnullstring: "", vbnullchar: "\0", vbback: "\b", vbformfeed: "\f", vbverticaltab: "\v",
  vbbinarycompare: 0, vbtextcompare: 1, vbdatabasecompare: 2,
  vbokonly: 0, vbokcancel: 1, vbabortretryignore: 2, vbyesnocancel: 3, vbyesno: 4, vbretrycancel: 5,
  vbcritical: 16, vbquestion: 32, vbexclamation: 48, vbinformation: 64,
  vbdefaultbutton1: 0, vbdefaultbutton2: 256, vbdefaultbutton3: 512, vbdefaultbutton4: 768, vbapplicationmodal: 0, vbsystemmodal: 4096, vbmsgboxsetforeground: 65536,
  vbok: 1, vbcancel: 2, vbabort: 3, vbretry: 4, vbignore: 5, vbyes: 6, vbno: 7,
  vbsunday: 1, vbmonday: 2, vbtuesday: 3, vbwednesday: 4, vbthursday: 5, vbfriday: 6, vbsaturday: 7, vbusesystemdayofweek: 0,
  vbfirstjan1: 1, vbfirstfourdays: 2, vbfirstfullweek: 3, vbusesystem: 0,
  vbempty: 0, vbnull: 1, vbinteger: 2, vblong: 3, vbsingle: 4, vbdouble: 5, vbcurrency: 6, vbdate: 7, vbstring: 8, vbobject: 9, vberror: 10, vbboolean: 11, vbvariant: 12, vbdataobject: 13, vbdecimal: 14, vbbyte: 17, vblonglong: 20, vbuserdefinedtype: 36, vbarray: 8192,
  vbblack: 0, vbred: 0xff, vbgreen: 0xff00, vbyellow: 0xffff, vbblue: 0xff0000, vbmagenta: 0xff00ff, vbcyan: 0xffff00, vbwhite: 0xffffff,
  vbuppercase: 1, vblowercase: 2, vbpropercase: 3,
  vbgeneraldate: 0, vblongdate: 1, vbshortdate: 2, vblongtime: 3, vbshorttime: 4,
  vbtrue: -1, vbfalse: 0, vbusedefault: -2,
  vbget: 2, vblet: 4, vbmethod: 1, vbset: 8,
  vbobjecterror: -2147221504,
};
