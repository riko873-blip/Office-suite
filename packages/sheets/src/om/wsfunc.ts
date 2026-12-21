import { formatValue } from "@office/numfmt";
import { Missing, VbArray, VbDate, VbErrorValue, VbaError, compareValues, deref, isVbObject, toBool, toLong, toNumber, toStr, type Value } from "@office/vba";
import { keyCol, keyRow } from "../address";
import { Args, NOPE, Obj, type Got } from "./base";
import type { ExcelApp } from "./app";
import { RangeObj, cellToVba } from "./range";

/** Flatten arguments (ranges, arrays, scalars) into values. Ranges only yield non-empty cells. */
function* flat(args: Value[]): Generator<{ v: Value; fromRef: boolean }> {
  for (const a of args) {
    if (a === undefined || a === Missing) continue;
    if (a instanceof RangeObj) {
      for (const [r, c] of a.cellsIn(true)) yield { v: cellToVba(a.ws, r, c), fromRef: true };
      continue;
    }
    if (a instanceof VbArray) { for (const v of a.data) yield { v, fromRef: true }; continue; }
    yield { v: isVbObject(a) ? deref(a) : a, fromRef: false };
  }
}

function nums(args: Value[]): number[] {
  const out: number[] = [];
  for (const { v, fromRef } of flat(args)) {
    if (v instanceof VbErrorValue) throw new VbaError(1004, "Unable to get the property of the WorksheetFunction class");
    if (typeof v === "number") out.push(v);
    else if (v instanceof VbDate) out.push(v.serial);
    else if (!fromRef && v !== undefined) out.push(toNumber(v));
  }
  return out;
}

/** 2-D grid of values for lookup functions. */
function grid(a: Value): Value[][] {
  if (a instanceof RangeObj) {
    const f = a.first;
    const out: Value[][] = [];
    for (let r = f.r1; r <= f.r2; r++) {
      const row: Value[] = [];
      for (let c = f.c1; c <= f.c2; c++) row.push(cellToVba(a.ws, r, c));
      out.push(row);
      if (r - f.r1 > 1_000_000) break;
    }
    return out;
  }
  if (a instanceof VbArray) {
    if (a.dims === 1) return [a.data];
    const out: Value[][] = [];
    for (let i = a.lb[0]; i <= a.ubound(0); i++) { const row: Value[] = []; for (let j = a.lb[1]; j <= a.ubound(1); j++) row.push(a.get([i, j])); out.push(row); }
    return out;
  }
  return [[a]];
}

function usedRows(a: Value): Value[][] {
  if (a instanceof RangeObj) {
    // Trim to the used area so whole-column lookups stay fast.
    const u = a.ws.usedRange();
    const f = a.first;
    const r2 = Math.min(f.r2, u?.r2 ?? f.r1);
    return grid(new RangeObj(a.app, a.ws, [{ ...f, r2: Math.max(f.r1, r2) }]));
  }
  return grid(a);
}

/** Excel criteria: ">5", "<>x", "abc*", 5 */
function criteria(c: Value): (v: Value) => boolean {
  c = deref(c);
  if (typeof c !== "string") return (v) => v !== undefined && compareValues(v, c, true) === 0;
  const m = /^(<=|>=|<>|<|>|=)?(.*)$/s.exec(c)!;
  const op = m[1] ?? "=", rhs = m[2];
  const num = rhs !== "" && !isNaN(Number(rhs)) ? Number(rhs) : undefined;
  const wild = /[*?]/.test(rhs) && (op === "=" || op === "<>");
  const re = wild ? new RegExp("^" + rhs.replace(/[.+^${}()|[\]\\]/g, "\\$&").replace(/~\*/g, "\u0001").replace(/\*/g, ".*").replace(/\?/g, ".").replace(/\u0001/g, "\\*") + "$", "is") : undefined;
  return (v) => {
    if (re) { const t = re.test(v === undefined ? "" : toStr(v)); return op === "=" ? t : !t; }
    if (op === "=" && rhs === "") return v === undefined || v === "";
    if (op === "<>" && rhs === "") return v !== undefined && v !== "";
    const x = v instanceof VbDate ? v.serial : v;
    let cmp: number;
    if (num !== undefined && typeof x === "number") cmp = x - num;
    else if (num !== undefined) return op === "<>";
    else if (typeof x === "string") cmp = x.toLowerCase() < rhs.toLowerCase() ? -1 : x.toLowerCase() > rhs.toLowerCase() ? 1 : 0;
    else return op === "<>";
    switch (op) { case "=": return cmp === 0; case "<>": return cmp !== 0; case "<": return cmp < 0; case ">": return cmp > 0; case "<=": return cmp <= 0; default: return cmp >= 0; }
  };
}

function cellsOf(a: Value): Value[] { return usedRows(a).flat(); }

function nf(): never { throw new VbaError(1004, "Unable to get the property of the WorksheetFunction class"); }

const FNS: Record<string, (a: Args) => Value> = {
  sum: (a) => nums(a.list).reduce((s, x) => s + x, 0),
  max: (a) => { const n = nums(a.list); return n.length ? Math.max(...n) : 0; },
  min: (a) => { const n = nums(a.list); return n.length ? Math.min(...n) : 0; },
  average: (a) => { const n = nums(a.list); if (!n.length) nf(); return n.reduce((s, x) => s + x, 0) / n.length; },
  count: (a) => nums(a.list).length,
  counta: (a) => [...flat(a.list)].filter((x) => x.v !== undefined).length,
  countblank: (a) => { const r = a.at(0) as RangeObj; const f = r.first; let n = 0; for (let i = f.r1; i <= f.r2; i++) for (let j = f.c1; j <= f.c2; j++) { const v = cellToVba(r.ws, i, j); if (v === undefined || v === "") n++; } return n; },
  countif: (a) => cellsOf(a.at(0)).filter(criteria(a.at(1))).length,
  countifs: (a) => {
    const sets = [] as [Value[], (v: Value) => boolean][];
    for (let i = 0; i < a.length; i += 2) sets.push([cellsOf(a.at(i)), criteria(a.at(i + 1))]);
    let n = 0;
    for (let k = 0; k < sets[0][0].length; k++) if (sets.every(([vals, f]) => f(vals[k]))) n++;
    return n;
  },
  sumif: (a) => {
    const vals = cellsOf(a.at(0)), sums = a.has(2) ? cellsOf(a.at(2)) : vals, f = criteria(a.at(1));
    let s = 0;
    vals.forEach((v, i) => { const x = sums[i]; if (f(v) && typeof x === "number") s += x; });
    return s;
  },
  sumifs: (a) => {
    const sums = cellsOf(a.at(0));
    const sets = [] as [Value[], (v: Value) => boolean][];
    for (let i = 1; i < a.length; i += 2) sets.push([cellsOf(a.at(i)), criteria(a.at(i + 1))]);
    let s = 0;
    sums.forEach((x, k) => { if (typeof x === "number" && sets.every(([vals, f]) => f(vals[k]))) s += x; });
    return s;
  },
  match: (a) => {
    const look = deref(a.at(0)), arr = cellsOf(a.at(1)), type = a.has(2) ? toLong(a.val(2)) : 1;
    if (type === 0) {
      const f = typeof look === "string" ? criteria(look) : (v: Value) => v !== undefined && compareValues(v, look, true) === 0;
      const i = arr.findIndex((v) => f(v));
      return i >= 0 ? i + 1 : nf();
    }
    let best = -1;
    for (let i = 0; i < arr.length; i++) {
      if (arr[i] === undefined) continue;
      const c = compareValues(arr[i], look, true);
      if (type > 0 ? c <= 0 : c >= 0) best = i; else break;
    }
    return best >= 0 ? best + 1 : nf();
  },
  index: (a) => {
    const g = usedRows(a.at(0)), r = a.has(1) ? toLong(a.val(1)) : 1, c = a.has(2) ? toLong(a.val(2)) : 1;
    if (g.length === 1 && !a.has(2)) return g[0][r - 1] ?? nf();
    return g[r - 1]?.[c - 1] ?? nf();
  },
  vlookup: (a) => {
    const look = deref(a.at(0)), g = usedRows(a.at(1)), col = toLong(a.val(2)), approx = a.has(3) ? toBool(a.val(3)) : true;
    if (!approx) {
      const f = typeof look === "string" ? criteria(look) : (v: Value) => v !== undefined && compareValues(v, look, true) === 0;
      const row = g.find((r) => f(r[0]));
      return row ? row[col - 1] : nf();
    }
    let best: Value[] | undefined;
    for (const r of g) { if (r[0] === undefined) continue; if (compareValues(r[0], look, true) <= 0) best = r; else break; }
    return best ? best[col - 1] : nf();
  },
  hlookup: (a) => {
    const g = usedRows(a.at(1));
    const t = g[0].map((_, i) => g.map((r) => r[i]));
    const arr = VbArray.create([[1, t.length], [1, t[0]?.length ?? 1]], "Variant", () => undefined);
    t.forEach((row, i) => row.forEach((v, j) => arr.put([i + 1, j + 1], v)));
    return FNS.vlookup(new Args([a.at(0), arr, a.at(2), a.at(3)]));
  },
  round: (a) => { const n = toNumber(a.val(0)), d = toLong(a.val(1)), f = 10 ** d; return (Math.sign(n) * Math.round(Math.abs(n) * f + 1e-9)) / f; },
  roundup: (a) => { const n = toNumber(a.val(0)), f = 10 ** toLong(a.val(1)); return (Math.sign(n) * Math.ceil(Math.abs(n) * f - 1e-9)) / f; },
  rounddown: (a) => { const n = toNumber(a.val(0)), f = 10 ** toLong(a.val(1)); return (Math.sign(n) * Math.floor(Math.abs(n) * f + 1e-9)) / f; },
  floor: (a) => { const n = toNumber(a.val(0)), s = a.has(1) ? toNumber(a.val(1)) : 1; return s === 0 ? 0 : Math.floor(n / s) * s; },
  floor_math: (a) => FNS.floor(a),
  ceiling: (a) => { const n = toNumber(a.val(0)), s = a.has(1) ? toNumber(a.val(1)) : 1; return s === 0 ? 0 : Math.ceil(n / s) * s; },
  ceiling_math: (a) => FNS.ceiling(a),
  mod: (a) => { const n = toNumber(a.val(0)), d = toNumber(a.val(1)); if (d === 0) nf(); return n - d * Math.floor(n / d); },
  power: (a) => toNumber(a.val(0)) ** toNumber(a.val(1)),
  trim: (a) => toStr(a.val(0)).trim().replace(/ {2,}/g, " "),
  text: (a) => { const v = a.val(0); return formatValue(v instanceof VbDate ? v.serial : typeof v === "string" || typeof v === "boolean" ? v : toNumber(v), toStr(a.val(1))).text; },
  isnumber: (a) => typeof a.val(0) === "number",
  istext: (a) => typeof a.val(0) === "string",
  iserror: (a) => a.val(0) instanceof VbErrorValue,
  isna: (a) => a.val(0) instanceof VbErrorValue && (a.val(0) as VbErrorValue).code === 2042,
  large: (a) => { const n = nums([a.at(0)]).sort((x, y) => y - x); return n[toLong(a.val(1)) - 1] ?? nf(); },
  small: (a) => { const n = nums([a.at(0)]).sort((x, y) => x - y); return n[toLong(a.val(1)) - 1] ?? nf(); },
  median: (a) => { const n = nums(a.list).sort((x, y) => x - y); if (!n.length) nf(); const m = n.length >> 1; return n.length % 2 ? n[m] : (n[m - 1] + n[m]) / 2; },
  weekday: (a) => { const d = Math.floor(toNumber(a.val(0))); const t = a.has(1) ? toLong(a.val(1)) : 1; const dow = (((d - 1) % 7) + 7) % 7; /* 0 = Sunday */ return t === 2 ? ((dow + 6) % 7) + 1 : t === 3 ? (dow + 6) % 7 : dow + 1; },
  weeknum: (a) => {
    const d = Math.floor(toNumber(a.val(0))), t = a.has(1) ? toLong(a.val(1)) : 1;
    const y = new Date((d - 25569) * 86400000).getUTCFullYear();
    const jan1 = Date.UTC(y, 0, 1) / 86400000 + 25569;
    const startDow = t === 2 || t === 11 ? 1 : 0;
    const jan1dow = (((jan1 - 1) % 7) + 7) % 7;
    const offset = (jan1dow - startDow + 7) % 7;
    return Math.floor((d - jan1 + offset) / 7) + 1;
  },
  eomonth: (a) => { const d = new Date((Math.floor(toNumber(a.val(0))) - 25569) * 86400000); return Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + toLong(a.val(1)) + 1, 0) / 86400000 + 25569; },
  edate: (a) => { const d = new Date((Math.floor(toNumber(a.val(0))) - 25569) * 86400000); const m = d.getUTCMonth() + toLong(a.val(1)); const last = new Date(Date.UTC(d.getUTCFullYear(), m + 1, 0)).getUTCDate(); return Date.UTC(d.getUTCFullYear(), m, Math.min(d.getUTCDate(), last)) / 86400000 + 25569; },
  networkdays: (a) => {
    let s = Math.floor(toNumber(a.val(0))), e = Math.floor(toNumber(a.val(1)));
    const sign = s <= e ? 1 : -1; if (sign < 0) [s, e] = [e, s];
    const hol = new Set(a.has(2) ? nums([a.at(2)]).map(Math.floor) : []);
    let n = 0;
    for (let d = s; d <= e; d++) { const dow = (((d - 1) % 7) + 7) % 7; if (dow !== 0 && dow !== 6 && !hol.has(d)) n++; }
    return n * sign;
  },
  workday: (a) => {
    let d = Math.floor(toNumber(a.val(0))); let k = toLong(a.val(1));
    const hol = new Set(a.has(2) ? nums([a.at(2)]).map(Math.floor) : []);
    const step = k >= 0 ? 1 : -1;
    while (k !== 0) { d += step; const dow = (((d - 1) % 7) + 7) % 7; if (dow !== 0 && dow !== 6 && !hol.has(d)) k -= step; }
    return d;
  },
  transpose: (a) => {
    const g = grid(a.at(0));
    const arr = VbArray.create([[1, g[0]?.length ?? 1], [1, g.length]], "Variant", () => undefined);
    g.forEach((row, i) => row.forEach((v, j) => arr.put([j + 1, i + 1], v)));
    return arr;
  },
  and: (a) => [...flat(a.list)].every((x) => toBool(x.v)),
  or: (a) => [...flat(a.list)].some((x) => toBool(x.v)),
  sumproduct: (a) => {
    const arrs = a.list.map((x) => cellsOf(x));
    let s = 0;
    for (let i = 0; i < arrs[0].length; i++) s += arrs.reduce((p, arr) => p * (typeof arr[i] === "number" ? (arr[i] as number) : 0), 1);
    return s;
  },
  stdev: (a) => { const n = nums(a.list); const m = n.reduce((s, x) => s + x, 0) / n.length; return Math.sqrt(n.reduce((s, x) => s + (x - m) ** 2, 0) / (n.length - 1)); },
  averageif: (a) => {
    const vals = cellsOf(a.at(0)), avg = a.has(2) ? cellsOf(a.at(2)) : vals, f = criteria(a.at(1));
    const pick = vals.map((v, i) => (f(v) && typeof avg[i] === "number" ? (avg[i] as number) : undefined)).filter((x): x is number => x !== undefined);
    if (!pick.length) nf();
    return pick.reduce((s, x) => s + x, 0) / pick.length;
  },
  substitute: (a) => toStr(a.val(0)).split(toStr(a.val(1))).join(toStr(a.val(2))),
  proper: (a) => toStr(a.val(0)).toLowerCase().replace(/(^|[^a-z])([a-z])/g, (_, p, c) => p + c.toUpperCase()),
  rept: (a) => toStr(a.val(0)).repeat(Math.max(0, toLong(a.val(1)))),
  find: (a) => { const i = toStr(a.val(1)).indexOf(toStr(a.val(0)), (a.has(2) ? toLong(a.val(2)) : 1) - 1); return i >= 0 ? i + 1 : nf(); },
  search: (a) => { const i = toStr(a.val(1)).toLowerCase().indexOf(toStr(a.val(0)).toLowerCase(), (a.has(2) ? toLong(a.val(2)) : 1) - 1); return i >= 0 ? i + 1 : nf(); },
};

class WorksheetFunctionObj extends Obj {
  readonly typeName = "WorksheetFunction";
  constructor(readonly app: ExcelApp) { super(); }
  protected member(k: string, a: Args): Got {
    const f = FNS[k.replace(/\./g, "_")];
    return f ? f(a) : NOPE;
  }
}

export function worksheetFunction(app: ExcelApp): WorksheetFunctionObj {
  return new WorksheetFunctionObj(app);
}

void keyRow; void keyCol;
