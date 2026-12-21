import { VbaError, toNumber, toStr, type Value, type VbObject } from "./values";

/** VBA's built-in Collection class. Keys are case-insensitive. */
export class VbCollection implements VbObject {
  readonly typeName = "Collection";
  private items: { key?: string; value: Value }[] = [];
  private keys = new Map<string, number>();

  private reindex(): void {
    this.keys.clear();
    this.items.forEach((it, i) => { if (it.key !== undefined) this.keys.set(it.key, i); });
  }

  private indexOf(k: Value): number {
    if (typeof k === "string") {
      const i = this.keys.get(k.toLowerCase());
      if (i === undefined) throw new VbaError(5);
      return i;
    }
    const n = Math.round(toNumber(k));
    if (n < 1 || n > this.items.length) throw new VbaError(9);
    return n - 1;
  }

  get count(): number { return this.items.length; }

  add(value: Value, key?: Value, before?: Value, after?: Value): void {
    let k: string | undefined;
    if (key !== undefined) {
      k = toStr(key).toLowerCase();
      if (this.keys.has(k)) throw new VbaError(457);
    }
    const entry = { key: k, value };
    if (before !== undefined) this.items.splice(this.indexOf(before), 0, entry);
    else if (after !== undefined) this.items.splice(this.indexOf(after) + 1, 0, entry);
    else {
      this.items.push(entry);
      if (k !== undefined) this.keys.set(k, this.items.length - 1);
      return;
    }
    this.reindex();
  }

  item(k: Value): Value { return this.items[this.indexOf(k)].value; }

  remove(k: Value): void {
    this.items.splice(this.indexOf(k), 1);
    this.reindex();
  }

  get(name: string, args: Value[], named?: Record<string, Value>): Value {
    const n = name.toLowerCase();
    const a = (i: number, nm: string) => args[i] ?? named?.[nm.toLowerCase()];
    switch (n) {
      case "":
      case "item":
        if (!args.length && !named) throw new VbaError(450);
        return this.item(a(0, "index"));
      case "count":
        return this.items.length;
      case "add":
        this.add(a(0, "item"), a(1, "key"), a(2, "before"), a(3, "after"));
        return undefined;
      case "remove":
        this.remove(a(0, "index"));
        return undefined;
    }
    throw new VbaError(438);
  }

  set(): void {
    throw new VbaError(438);
  }

  *enumerate(): Iterable<Value> {
    for (const it of [...this.items]) yield it.value;
  }
}
