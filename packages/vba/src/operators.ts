import {
  VbArray, VbDate, VbNull, VbaError, bankersRound, isNumericString, parseDateString, parseNumberString, toLong, toNumber, toStr,
  type Value,
} from "./values";

type Kind = "empty" | "null" | "num" | "str" | "date" | "bool" | "other";

function kindOf(v: Value): Kind {
  if (v === undefined) return "empty";
  if (v === VbNull) return "null";
  if (typeof v === "number") return "num";
  if (typeof v === "string") return "str";
  if (typeof v === "boolean") return "bool";
  if (v instanceof VbDate) return "date";
  return "other";
}

/** Compare two values. Returns <0, 0, >0. Null must be handled by caller. */
export function compareValues(a: Value, b: Value, text: boolean): number {
  const ka = kindOf(a), kb = kindOf(b);
  if (ka === "other" || kb === "other") {
    if (a instanceof VbArray || b instanceof VbArray) throw new VbaError(13);
  }
  if (ka === "null" || kb === "null") return NaN;
  // String vs string
  if (ka === "str" && kb === "str") return strCompare(a as string, b as string, text);
  // Empty vs string -> compare as strings
  if (ka === "empty" && kb === "str") return strCompare("", b as string, text);
  if (ka === "str" && kb === "empty") return strCompare(a as string, "", text);
  // Number vs string: numeric if the string is numeric, else numbers sort before strings
  if (ka === "str" || kb === "str") {
    const s = (ka === "str" ? a : b) as string;
    const other = ka === "str" ? b : a;
    let sn = parseNumberString(s);
    if (sn === undefined && kindOf(other) === "date") sn = parseDateString(s)?.serial;
    if (sn === undefined) return ka === "str" ? 1 : -1;
    const on = toNumber(other);
    return ka === "str" ? Math.sign(sn - on) : Math.sign(on - sn);
  }
  const na = toNumber(a), nb = toNumber(b);
  return na < nb ? -1 : na > nb ? 1 : 0;
}

export function strCompare(a: string, b: string, text: boolean): number {
  if (text) { a = a.toLowerCase(); b = b.toLowerCase(); }
  return a < b ? -1 : a > b ? 1 : 0;
}

export function valuesEqual(a: Value, b: Value, text: boolean): boolean {
  if (a === VbNull || b === VbNull) return false;
  return compareValues(a, b, text) === 0;
}

function bool(v: boolean): boolean { return v; }

function isIntLike(v: Value): boolean {
  return typeof v === "boolean" || (typeof v === "number" && Number.isInteger(v));
}

/** Logical/bitwise operators: Boolean in -> Boolean out, else 32-bit integer. */
function logical(op: string, a: Value, b: Value): Value {
  if (a === VbNull || b === VbNull) {
    // Null propagation rules (simplified): False And Null = False, True Or Null = True
    if (op === "and" && (a === false || b === false || a === 0 || b === 0)) return typeof a === "boolean" || typeof b === "boolean" ? false : 0;
    if (op === "or" && (a === true || b === true)) return true;
    return VbNull;
  }
  if ((typeof a === "boolean" || a === undefined) && (typeof b === "boolean" || b === undefined) && (typeof a === "boolean" || typeof b === "boolean")) {
    const x = !!a, y = !!b;
    switch (op) {
      case "and": return x && y;
      case "or": return x || y;
      case "xor": return x !== y;
      case "eqv": return x === y;
      case "imp": return !x || y;
    }
  }
  const x = toLong(a), y = toLong(b);
  let r: number;
  switch (op) {
    case "and": r = x & y; break;
    case "or": r = x | y; break;
    case "xor": r = x ^ y; break;
    case "eqv": r = ~(x ^ y); break;
    default: r = ~x | y; break;
  }
  // If both were Boolean-ish (-1/0) keep numbers; VBA returns Integer/Long here
  return r;
}

export function vbNot(v: Value): Value {
  if (v === VbNull) return VbNull;
  if (typeof v === "boolean") return !v;
  if (v === undefined) return -1;
  return ~toLong(v);
}

export function vbNeg(v: Value): Value {
  if (v === VbNull) return VbNull;
  if (v === undefined) return 0;
  if (v instanceof VbDate) return new VbDate(-v.serial);
  return -toNumber(v);
}

function numArg(v: Value): number {
  if (typeof v === "string" && !isNumericString(v)) {
    const d = parseDateString(v);
    if (d) return d.serial;
    throw new VbaError(13);
  }
  return toNumber(v);
}

export function vbBinary(op: string, a: Value, b: Value, text: boolean): Value {
  switch (op) {
    case "&":
      if (a === VbNull && b === VbNull) return VbNull;
      return (a === VbNull ? "" : toStr(a)) + (b === VbNull ? "" : toStr(b));
    case "=": case "<>": case "<": case ">": case "<=": case ">=": {
      if (a === VbNull || b === VbNull) return VbNull;
      const c = compareValues(a, b, text);
      switch (op) {
        case "=": return bool(c === 0);
        case "<>": return bool(c !== 0);
        case "<": return bool(c < 0);
        case ">": return bool(c > 0);
        case "<=": return bool(c <= 0);
        default: return bool(c >= 0);
      }
    }
    case "and": case "or": case "xor": case "eqv": case "imp":
      return logical(op, a, b);
  }
  if (a === VbNull || b === VbNull) return VbNull;
  switch (op) {
    case "+": {
      if (typeof a === "string" && typeof b === "string") return a + b;
      if (a === undefined && typeof b === "string") return b;
      if (b === undefined && typeof a === "string") return a;
      if (a instanceof VbDate || b instanceof VbDate) return new VbDate(numArg(a) + numArg(b));
      return numArg(a) + numArg(b);
    }
    case "-": {
      if (a instanceof VbDate && b instanceof VbDate) return a.serial - b.serial;
      if (a instanceof VbDate) return new VbDate(a.serial - numArg(b));
      return numArg(a) - numArg(b);
    }
    case "*": return numArg(a) * numArg(b);
    case "/": {
      const d = numArg(b);
      const n = numArg(a);
      if (d === 0) throw new VbaError(n === 0 ? 6 : 11);
      return n / d;
    }
    case "\\": {
      const d = bankersRound(numArg(b));
      if (d === 0) throw new VbaError(11);
      return Math.trunc(bankersRound(numArg(a)) / d);
    }
    case "mod": {
      const d = bankersRound(numArg(b));
      if (d === 0) throw new VbaError(11);
      const r = bankersRound(numArg(a)) % d;
      return r === 0 ? 0 : r;
    }
    case "^": {
      const r = Math.pow(numArg(a), numArg(b));
      if (Number.isNaN(r)) throw new VbaError(5);
      return r;
    }
  }
  void isIntLike;
  throw new VbaError(5, `Unknown operator ${op}`);
}

/** VBA Like operator. */
export function likeMatch(s: string, pattern: string, text: boolean): boolean {
  let re = "^";
  for (let i = 0; i < pattern.length; i++) {
    const c = pattern[i];
    if (c === "*") re += "[\\s\\S]*";
    else if (c === "?") re += "[\\s\\S]";
    else if (c === "#") re += "[0-9]";
    else if (c === "[") {
      const j = pattern.indexOf("]", i + 1);
      if (j < 0) throw new VbaError(93, "Invalid pattern string");
      let body = pattern.slice(i + 1, j);
      let neg = false;
      if (body.startsWith("!")) { neg = true; body = body.slice(1); }
      body = body.replace(/[\\\]^]/g, "\\$&");
      re += `[${neg ? "^" : ""}${body}]`;
      i = j;
    } else re += c.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  }
  re += "$";
  return new RegExp(re, text ? "i" : "").test(s);
}
