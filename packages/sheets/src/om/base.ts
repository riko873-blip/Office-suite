import { Missing, VbErrorValue, VbaError, deref, type Value, type VbObject } from "@office/vba";

/** Sentinel returned by member handlers that don't know a name. */
export const NOPE = { nope: true } as const;
export type Got = Value | typeof NOPE;

/** Base for Excel object-model classes: dispatch by lower-cased member name. */
export abstract class Obj implements VbObject {
  abstract readonly typeName: string;

  get(name: string, args: Value[], named?: Record<string, Value>): Value {
    const r = this.member(name.toLowerCase(), new Args(args, named));
    if (r === NOPE) throw new VbaError(438, `Object doesn't support this property or method (${this.typeName}.${name || "[default]"})`);
    return r as Value;
  }

  set(name: string, args: Value[], value: Value, named?: Record<string, Value>): void {
    if (!this.assign(name.toLowerCase(), new Args(args, named), value)) {
      throw new VbaError(438, `Object doesn't support this property or method (${this.typeName}.${name || "[default]"} =)`);
    }
  }

  protected abstract member(k: string, a: Args): Got;
  protected assign(_k: string, _a: Args, _v: Value): boolean { return false; }
}

/** Positional + named argument accessor. */
export class Args {
  constructor(readonly list: Value[], readonly named: Record<string, Value> = {}) {}
  get length(): number { return this.list.length; }
  /** Argument by position or name; undefined when omitted. */
  at(i: number, name?: string): Value {
    const v = this.list[i];
    if (v !== undefined && v !== Missing) return v;
    if (name) {
      const n = this.named[name.toLowerCase()];
      if (n !== undefined && n !== Missing) return n;
    }
    return undefined;
  }
  has(i: number, name?: string): boolean { return this.at(i, name) !== undefined; }
  /** Value with objects resolved to their default member. */
  val(i: number, name?: string): Value { return deref(this.at(i, name)); }
}

/** Excel error codes <-> CVErr numbers. */
export const ERR_CODES: Record<string, number> = {
  "#NULL!": 2000, "#DIV/0!": 2007, "#VALUE!": 2015, "#REF!": 2023, "#NAME?": 2029, "#NUM!": 2036, "#N/A": 2042,
  "#GETTING_DATA": 2043, "#SPILL!": 2045, "#CALC!": 2050,
};
export const ERR_BY_NUM: Record<number, string> = Object.fromEntries(Object.entries(ERR_CODES).map(([k, v]) => [v, k]));

export function errValue(code: string): VbErrorValue {
  return new VbErrorValue(ERR_CODES[code] ?? 2042);
}
