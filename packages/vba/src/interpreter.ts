import type { Arg, DimBound, Expr, ModuleAst, Param, Proc, Stmt, TypeRef, UdtDef, VarDecl } from "./ast";
import { BUILTIN_CONSTANTS, callBuiltin, hasBuiltin } from "./builtins";
import { VbCollection } from "./collection";
import { compareValues, likeMatch, vbBinary, vbNot, vbNeg, valuesEqual } from "./operators";
import { parseModule } from "./parser";
import {
  Missing, VbArray, VbDate, VbErrorValue, VbNull, VbRecord, VbaError, coerceTo, copyValue, defaultFor, deref, isVbObject,
  toBool, toLong, toNumber, toStr, type Value, type VbObject,
} from "./values";

// ---- host interface ---------------------------------------------------------

/**
 * What an application (Excel, Word, ...) plugs into the VBA runtime.
 * Global names such as Range, Cells, ActiveSheet, Application, ThisWorkbook and
 * application constants (xlUp, ...) are resolved through it.
 */
export interface VbaHost {
  /** True if the host knows a global name (case-insensitive). */
  hasGlobal(name: string): boolean;
  /** Get or call a global, e.g. getGlobal("Cells", [1, 2]). */
  getGlobal(name: string, args: Value[], named?: Record<string, Value>): Value;
  /** Assign to a global property, e.g. `ActiveCell = 5`. */
  setGlobal?(name: string, args: Value[], value: Value): void;
  /** The object behind a document module (a worksheet's or ThisWorkbook's code module). */
  documentObject?(moduleName: string): VbObject | undefined;
  /** MsgBox UI; returns the button pressed (vbOK = 1 ...). */
  msgBox?(prompt: string, buttons: number, title: string): number;
  inputBox?(prompt: string, title: string, def: string): string;
  debugPrint?(text: string): void;
  createObject?(progId: string): VbObject;
  /** Called from DoEvents and periodically so the UI can breathe or cancel. */
  yield?(): void;
}

// ---- control-flow signals ----------------------------------------------------

class ExitProc { }
class ExitLoop { constructor(readonly what: "for" | "do") {} }
class GotoSig { constructor(readonly label: string) {} }
class EndSig { }

// ---- runtime structures ------------------------------------------------------

interface Slot {
  value: Value;
  type?: string; // declared scalar type, or element type for arrays
  isArray?: boolean;
  isConst?: boolean;
}

interface Ref {
  get(): Value;
  set(v: Value, isSet: boolean): void;
}

interface ModuleRt {
  ast: ModuleAst;
  name: string;
  kind: "standard" | "class" | "document" | "form";
  vars: Map<string, Slot>;
  procs: Map<string, Proc[]>;
  types: Map<string, UdtDef>;
  initialized: boolean;
}

interface Frame {
  mod: ModuleRt;
  /** Instance variables when running inside a class instance. */
  inst?: ClassInstance;
  me?: VbObject;
  proc: Proc;
  locals: Map<string, Slot>;
  withStack: Value[];
  onError: { mode: "none" | "resumeNext" | "goto"; label?: string };
  inHandler: boolean;
  /** Index in the top-level body of the statement that raised the error (for Resume Next). */
  errIndex?: number;
}

/** A reference to a module, so `modUtil.Foo` works. */
class ModuleRef implements VbObject {
  readonly typeName = "Module";
  constructor(readonly rt: Runtime, readonly mod: ModuleRt) {}
  get(name: string, args: Value[], named?: Record<string, Value>): Value {
    return this.rt.moduleMember(this.mod, name, args, named);
  }
  set(name: string, args: Value[], value: Value): void {
    const s = this.mod.vars.get(name.toLowerCase());
    if (!s || s.isConst) throw new VbaError(438);
    this.rt.storeSlot(s, args, value, isVbObject(value) || value === null);
  }
}

/** Instance of a VBA class module. */
export class ClassInstance implements VbObject {
  readonly vars = new Map<string, Slot>();
  constructor(readonly rt: Runtime, readonly mod: ModuleRt) {}
  get typeName(): string { return this.mod.name; }
  get(name: string, args: Value[], named?: Record<string, Value>): Value {
    const n = name.toLowerCase();
    const s = this.vars.get(n);
    if (s && n !== "") {
      const pubVar = this.mod.ast.vars.find((v) => v.name.toLowerCase() === n && v.isPublic);
      if (pubVar) return args.length ? this.rt.indexValue(s.value, args) : s.value;
    }
    const procs = this.mod.procs.get(n || this.defaultMember());
    const p = procs?.find((x) => x.kind === "get" || x.kind === "function" || x.kind === "sub");
    if (!p) throw new VbaError(438);
    return this.rt.invoke(this.mod, p, args.map((v) => ({ value: v })), named, this);
  }
  set(name: string, args: Value[], value: Value): void {
    const n = name.toLowerCase();
    const isObj = isVbObject(value) || value === null;
    const procs = this.mod.procs.get(n);
    const p = procs?.find((x) => x.kind === (isObj ? "set" : "let")) ?? procs?.find((x) => x.kind === "let" || x.kind === "set");
    if (p) {
      this.rt.invoke(this.mod, p, [...args.map((v) => ({ value: v })), { value }], undefined, this);
      return;
    }
    const s = this.vars.get(n);
    if (s && this.mod.ast.vars.some((v) => v.name.toLowerCase() === n && v.isPublic)) {
      this.rt.storeSlot(s, args, value, isObj);
      return;
    }
    throw new VbaError(438);
  }
  private defaultMember(): string {
    const m = /Attribute\s+(\w+)\.VB_UserMemId\s*=\s*0/i.exec(this.mod.ast.name);
    return m ? m[1].toLowerCase() : "";
  }
}

export interface ModuleSource {
  name: string;
  kind: "standard" | "class" | "document" | "form";
  source: string;
}

export interface RunOptions {
  /** Called every N statements; throw to abort a runaway macro. */
  onTick?: () => void;
}

/** A loaded VBA project, ready to run procedures. */
export class Runtime {
  readonly modules = new Map<string, ModuleRt>();
  private globalErr: ErrObject;
  private ticks = 0;
  private tickHook?: () => void;
  private compareTextModules = new Set<string>();

  constructor(sources: ModuleSource[], readonly host: VbaHost = nullHost) {
    for (const s of sources) {
      const ast = parseModule(s.name, s.source);
      const mod: ModuleRt = { ast, name: s.name, kind: s.kind, vars: new Map(), procs: new Map(), types: new Map(), initialized: false };
      for (const p of ast.procs) {
        const k = p.name.toLowerCase();
        const list = mod.procs.get(k) ?? [];
        list.push(p);
        mod.procs.set(k, list);
      }
      for (const t of ast.types) mod.types.set(t.name.toLowerCase(), t);
      if (ast.compareText) this.compareTextModules.add(s.name.toLowerCase());
      this.modules.set(s.name.toLowerCase(), mod);
    }
    this.globalErr = new ErrObject();
    for (const m of this.modules.values()) if (m.kind !== "class") this.initModule(m);
  }

  setTickHook(fn: (() => void) | undefined): void { this.tickHook = fn; }

  get err(): ErrObject { return this.globalErr; }

  private initModule(m: ModuleRt): void {
    if (m.initialized) return;
    m.initialized = true;
    const fakeFrame = this.moduleFrame(m);
    for (const e of m.ast.enums) {
      let next = 0;
      for (const mem of e.members) {
        const v = mem.e ? toLong(this.eval(mem.e, fakeFrame)) : next;
        m.vars.set(mem.name.toLowerCase(), { value: v, isConst: true });
        next = v + 1;
      }
    }
    for (const c of m.ast.consts) {
      m.vars.set(c.name.toLowerCase(), { value: coerceTo(c.type?.name, this.eval(c.e, fakeFrame)), isConst: true });
    }
    for (const v of m.ast.vars) m.vars.set(v.name.toLowerCase(), this.newSlot(v, fakeFrame));
  }

  private moduleFrame(m: ModuleRt, inst?: ClassInstance): Frame {
    return {
      mod: m, inst, me: inst ?? this.host.documentObject?.(m.name),
      proc: { kind: "sub", name: "(module)", isPrivate: true, isStatic: false, params: [], body: [], line: 0 },
      locals: inst ? inst.vars : new Map(), withStack: [], onError: { mode: "none" }, inHandler: false,
    };
  }

  // ---- public API -------------------------------------------------------------

  /** List public Subs without parameters in standard modules (what Excel's Macros dialog shows). */
  listMacros(): { module: string; name: string }[] {
    const out: { module: string; name: string }[] = [];
    for (const m of this.modules.values()) {
      if (m.kind !== "standard" && m.kind !== "document") continue;
      for (const p of m.ast.procs) {
        if (p.kind === "sub" && !p.isPrivate && p.params.length === 0) out.push({ module: m.name, name: p.name });
      }
    }
    return out;
  }

  /** Find a procedure by "Name", "Module.Name" or "'Book.xlsm'!Module.Name". */
  findProc(fullName: string): { mod: ModuleRt; proc: Proc } | undefined {
    let n = fullName.replace(/^'?[^!']*'?!/, "").trim();
    let modName: string | undefined;
    const dot = n.lastIndexOf(".");
    if (dot > 0) { modName = n.slice(0, dot).toLowerCase(); n = n.slice(dot + 1); }
    const key = n.toLowerCase();
    const mods = modName ? [this.modules.get(modName)].filter(Boolean) as ModuleRt[] : [...this.modules.values()];
    for (const m of mods) {
      const p = m.procs.get(key)?.find((x) => x.kind === "sub" || x.kind === "function");
      if (p && (modName || !p.isPrivate || m.kind === "document")) return { mod: m, proc: p };
    }
    // Private procedures are still runnable by OnAction when named explicitly.
    for (const m of mods) {
      const p = m.procs.get(key)?.find((x) => x.kind === "sub" || x.kind === "function");
      if (p) return { mod: m, proc: p };
    }
    return undefined;
  }

  /** Run a macro by name. Returns the function result (Subs return Empty). */
  run(name: string, args: Value[] = []): Value {
    const found = this.findProc(name);
    if (!found) throw new VbaError(1004, `Cannot run the macro '${name}'. The macro may not be available in this workbook.`);
    return this.topLevel(() => this.invoke(found.mod, found.proc, args.map((v) => ({ value: v })), undefined));
  }

  /** Fire an event procedure (e.g. ThisWorkbook / Workbook_Open) if it exists. */
  fireEvent(moduleName: string, procName: string, args: Value[] = []): boolean {
    const m = this.modules.get(moduleName.toLowerCase());
    const p = m?.procs.get(procName.toLowerCase())?.[0];
    if (!m || !p) return false;
    // Arguments are passed by reference so handlers can set e.g. Cancel = True.
    const refs = args.map((_, i) => ({ ref: { get: () => args[i], set: (v: Value) => { args[i] = v; } } }));
    this.topLevel(() => this.invoke(m, p, refs, undefined));
    return true;
  }

  private topLevel(fn: () => Value): Value {
    try {
      return fn();
    } catch (e) {
      if (e instanceof EndSig) return undefined;
      throw e;
    }
  }

  // ---- slots & declarations --------------------------------------------------

  private newSlot(d: VarDecl, f: Frame): Slot {
    const type = this.typeOf(d.type, d.suffix);
    if (d.isArray) {
      if (!d.bounds || d.bounds.length === 0) return { value: new VbArray([], [], [], type), type, isArray: true };
      const arr = VbArray.create(this.evalBounds(d.bounds, f), type, () => this.defaultValue(type, f));
      arr.fixed = true;
      return { value: arr, type, isArray: true };
    }
    let value = this.defaultValue(type, f);
    if (d.type?.isNew) value = new AutoNew(this, d.type.name);
    return { value, type };
  }

  private typeOf(t: TypeRef | undefined, suffix?: string): string {
    if (t) return t.name;
    switch (suffix) {
      case "$": return "String";
      case "%": return "Integer";
      case "&": return "Long";
      case "!": return "Single";
      case "#": return "Double";
      case "@": return "Currency";
    }
    return "Variant";
  }

  private defaultValue(type: string, f: Frame): Value {
    const udt = this.findType(type, f.mod);
    if (udt) return this.newRecord(udt, f);
    return defaultFor(type);
  }

  private findType(name: string, mod: ModuleRt): UdtDef | undefined {
    const k = name.toLowerCase();
    return mod.types.get(k) ?? [...this.modules.values()].map((m) => m.types.get(k)).find(Boolean);
  }

  private newRecord(t: UdtDef, f: Frame): VbRecord {
    const fields = new Map<string, Value>();
    for (const fd of t.fields) fields.set(fd.name.toLowerCase(), this.newSlot(fd, f).value);
    return new VbRecord(t.name, fields);
  }

  private evalBounds(bounds: DimBound[], f: Frame): [number, number][] {
    return bounds.map((b) => [b.lo ? toLong(this.eval(b.lo, f)) : f.mod.ast.optionBase, toLong(this.eval(b.hi, f))]);
  }

  /** Store into a slot (whole variable, or array element when args given). */
  storeSlot(s: Slot, args: Value[], value: Value, isSet: boolean): void {
    if (s.isConst) throw new VbaError(450, "Assignment to constant not permitted");
    if (args.length) {
      const cur = s.value;
      if (cur instanceof VbArray) { cur.put(args.map(toLong), this.coerceElem(s.type, value, isSet)); return; }
      if (isVbObject(cur)) { cur.set("", args, value); return; }
      throw new VbaError(13);
    }
    if (s.isArray) {
      if (value instanceof VbArray) { s.value = value.clone(); return; }
      throw new VbaError(13);
    }
    s.value = this.coerceVar(s.type, value, isSet);
  }

  private coerceElem(type: string | undefined, v: Value, isSet: boolean): Value {
    return this.coerceVar(type, v, isSet);
  }

  private coerceVar(type: string | undefined, v: Value, isSet: boolean): Value {
    const t = (type ?? "Variant").toLowerCase();
    if (isSet) {
      if (v !== null && !isVbObject(v)) throw new VbaError(424);
      return v;
    }
    if (isVbObject(v) && !isObjectType(t)) v = deref(v);
    if (isObjectType(t)) {
      if (v !== null && !isVbObject(v) && !(v instanceof VbRecord)) throw new VbaError(91);
      return v;
    }
    return coerceTo(type, v);
  }

  // ---- procedure invocation ---------------------------------------------------

  invoke(mod: ModuleRt, proc: Proc, args: { value?: Value; ref?: Ref; omitted?: boolean }[], named: Record<string, Value> | undefined, inst?: ClassInstance, namedRefs?: Record<string, Ref>): Value {
    const locals = new Map<string, Slot>();
    const frame: Frame = {
      mod, inst, me: inst ?? this.host.documentObject?.(mod.name), proc, locals, withStack: [], onError: { mode: "none" }, inHandler: false,
    };
    // Bind parameters
    const byRefs: { ref: Ref; slot: Slot }[] = [];
    proc.params.forEach((p, i) => {
      const type = this.typeOf(p.type, p.suffix);
      if (p.paramArray) {
        const rest = args.slice(i).map((a) => a.ref ? a.ref.get() : a.value);
        locals.set(p.name.toLowerCase(), { value: new VbArray([0], [rest.length], rest), type: "Variant", isArray: true });
        return;
      }
      let a = args[i];
      const nk = p.name.toLowerCase();
      if ((!a || a.omitted) && named && nk in named) a = namedRefs?.[nk] ? { ref: namedRefs[nk] } : { value: named[nk] };
      if (!a || a.omitted) {
        if (!p.optional) throw new VbaError(449);
        const dv = p.defaultValue ? this.eval(p.defaultValue, frame) : type.toLowerCase() === "variant" ? Missing : defaultFor(type);
        locals.set(nk, { value: dv === Missing ? Missing : p.isArray ? dv : coerceTo(type, dv), type, isArray: p.isArray });
        return;
      }
      if (a.ref && !p.byVal) {
        // ByRef: share the caller's storage. We copy in and write back on return,
        // which matches VBA for everything except aliasing within one call.
        const v = a.ref.get();
        const slot: Slot = { value: p.isArray || v instanceof VbArray ? v : this.coerceVar(type, v, isVbObject(v) || v === null), type, isArray: p.isArray || v instanceof VbArray };
        locals.set(nk, slot);
        byRefs.push({ ref: a.ref, slot });
        return;
      }
      const v = a.ref ? a.ref.get() : a.value;
      locals.set(nk, { value: p.isArray || v instanceof VbArray ? copyValue(v) : this.coerceVar(type, v, isVbObject(v) || v === null), type, isArray: p.isArray });
    });
    if (args.length > proc.params.length && !proc.params.some((p) => p.paramArray)) throw new VbaError(450);
    // Return value slot
    let retSlot: Slot | undefined;
    if (proc.kind === "function" || proc.kind === "get") {
      const rt = this.typeOf(proc.returnType, proc.suffix);
      retSlot = { value: this.defaultValue(rt, frame), type: rt };
      locals.set(proc.name.toLowerCase(), retSlot);
    }
    try {
      this.runBody(proc.body, frame);
    } catch (e) {
      if (!(e instanceof ExitProc)) throw e;
    } finally {
      for (const b of byRefs) {
        try { b.ref.set(b.slot.value, isVbObject(b.slot.value) || b.slot.value === null); } catch { /* target no longer assignable */ }
      }
    }
    return retSlot?.value;
  }

  private runBody(body: Stmt[], f: Frame): void {
    let start = 0;
    for (;;) {
      try {
        this.execList(body, f, start, true);
        return;
      } catch (e) {
        if (e instanceof GotoSig) {
          const idx = body.findIndex((s) => s.k === "label" && s.name === e.label);
          if (idx < 0) throw new VbaError(35, `Label not defined: ${e.label}`);
          start = idx + 1;
          continue;
        }
        if (e instanceof ResumeSig) {
          if (e.mode === "next") {
            if (f.errIndex === undefined) throw new VbaError(20);
            start = f.errIndex + 1;
          } else if (e.mode === "here") {
            if (f.errIndex === undefined) throw new VbaError(20);
            start = f.errIndex;
          } else {
            const idx = body.findIndex((s) => s.k === "label" && s.name === e.label);
            if (idx < 0) throw new VbaError(35, `Label not defined: ${e.label}`);
            start = idx + 1;
          }
          f.inHandler = false;
          continue;
        }
        throw e;
      }
    }
  }

  private execList(list: Stmt[], f: Frame, start = 0, top = false): void {
    for (let i = start; i < list.length; i++) {
      const s = list[i];
      try {
        this.exec(s, f);
      } catch (e) {
        if (e instanceof ExitProc || e instanceof ExitLoop || e instanceof GotoSig || e instanceof EndSig || e instanceof ResumeSig) throw e;
        const err = toVbaError(e, s);
        if (f.onError.mode === "resumeNext" && !f.inHandler) {
          this.globalErr.setFrom(err);
          continue;
        }
        if (f.onError.mode === "goto" && !f.inHandler) {
          this.globalErr.setFrom(err);
          f.inHandler = true;
          if (top) f.errIndex = i;
          throw new GotoSig(f.onError.label!);
        }
        throw err;
      }
    }
  }

  private tick(): void {
    if (++this.ticks % 50000 === 0) {
      this.tickHook?.();
      this.host.yield?.();
    }
  }

  // ---- statements ------------------------------------------------------------

  private exec(s: Stmt, f: Frame): void {
    this.tick();
    switch (s.k) {
      case "nop": case "label": case "raiseevent": return;
      case "dim":
        for (const d of s.decls) {
          const k = d.name.toLowerCase();
          if (s.isStatic) {
            const key = `${f.proc.name}\u0000${k}`.toLowerCase();
            let st = f.mod.vars.get(key);
            if (!st) { st = this.newSlot(d, f); f.mod.vars.set(key, st); }
            f.locals.set(k, st);
          } else {
            f.locals.set(k, this.newSlot(d, f));
          }
        }
        return;
      case "const":
        for (const c of s.items) f.locals.set(c.name.toLowerCase(), { value: coerceTo(c.type?.name, this.eval(c.e, f)), isConst: true });
        return;
      case "redim":
        for (const it of s.items) this.redim(it.target, it.bounds, s.preserve, it.type, f);
        return;
      case "assign":
        this.assign(s.target, s.isSet ? this.eval(s.e, f) : this.evalValue(s.e, f), s.isSet, f);
        return;
      case "call":
        this.callStmt(s.e, s.args, f);
        return;
      case "if":
        for (const b of s.branches) {
          if (this.cond(b.cond, f)) { this.execList(b.body, f); return; }
        }
        if (s.elseBody) this.execList(s.elseBody, f);
        return;
      case "select": {
        const v = this.evalValue(s.e, f);
        const text = this.textCompare(f);
        for (const c of s.cases) {
          if (!c.tests) { this.execList(c.body, f); return; }
          for (const t of c.tests) {
            let hit = false;
            if (t.k === "val") hit = valuesEqual(v, this.evalValue(t.e, f), text);
            else if (t.k === "range") hit = compareValues(v, this.evalValue(t.lo, f), text) >= 0 && compareValues(v, this.evalValue(t.hi, f), text) <= 0;
            else {
              const c2 = compareValues(v, this.evalValue(t.e, f), text);
              hit = { "=": c2 === 0, "<>": c2 !== 0, "<": c2 < 0, ">": c2 > 0, "<=": c2 <= 0, ">=": c2 >= 0 }[t.op] ?? false;
            }
            if (hit) { this.execList(c.body, f); return; }
          }
        }
        return;
      }
      case "for": {
        const from = this.evalValue(s.from, f);
        const to = toNumber(this.evalValue(s.to, f));
        const step = s.step ? toNumber(this.evalValue(s.step, f)) : 1;
        this.assign(s.v, from, false, f);
        for (;;) {
          const cur = toNumber(this.evalValue(s.v, f));
          if (step >= 0 ? cur > to : cur < to) break;
          try {
            this.execList(s.body, f);
          } catch (e) {
            if (e instanceof ExitLoop && e.what === "for") return;
            throw e;
          }
          this.assign(s.v, toNumber(this.evalValue(s.v, f)) + step, false, f);
        }
        return;
      }
      case "foreach": {
        const coll = this.eval(s.coll, f);
        let items: Iterable<Value>;
        if (coll instanceof VbArray) items = [...coll.data];
        else if (isVbObject(coll) && coll.enumerate) items = coll.enumerate();
        else if (coll === null) throw new VbaError(91);
        else throw new VbaError(13, "For Each may only iterate over a collection object or an array");
        for (const it of items) {
          this.assign(s.v, it, isVbObject(it) || it === null, f);
          try {
            this.execList(s.body, f);
          } catch (e) {
            if (e instanceof ExitLoop && e.what === "for") return;
            throw e;
          }
        }
        return;
      }
      case "do": {
        for (;;) {
          if (s.pre && s.cond) { const c = this.cond(s.cond, f); if (s.until ? c : !c) return; }
          try {
            this.execList(s.body, f);
          } catch (e) {
            if (e instanceof ExitLoop && e.what === "do") return;
            throw e;
          }
          if (!s.pre && s.cond) { const c = this.cond(s.cond, f); if (s.until ? c : !c) return; }
          this.tick();
        }
      }
      case "with": {
        const obj = this.eval(s.e, f);
        f.withStack.push(obj);
        try { this.execList(s.body, f); } finally { f.withStack.pop(); }
        return;
      }
      case "exit":
        if (s.what === "for" || s.what === "do") throw new ExitLoop(s.what);
        throw new ExitProc();
      case "goto": throw new GotoSig(s.label);
      case "onerror":
        if (s.mode === "resumeNext") f.onError = { mode: "resumeNext" };
        else if (s.mode === "goto") f.onError = { mode: "goto", label: s.label };
        else f.onError = { mode: "none" };
        if (s.mode === "gotoMinus1" || s.mode === "goto0") { f.inHandler = false; }
        this.globalErr.clear();
        return;
      case "resume":
        this.globalErr.clear();
        throw new ResumeSig(s.mode, s.label);
      case "erase":
        for (const t of s.targets) {
          const cur = this.eval(t, f);
          if (cur instanceof VbArray) {
            if (cur.fixed) { const d = defaultFor(cur.elemType); cur.data.fill(d); }
            else this.assign(t, new VbArray([], [], [], cur.elemType), false, f, true);
          }
        }
        return;
      case "end": throw new EndSig();
      case "stop": return; // no debugger yet
      case "debugprint": {
        const text = s.args.map((a) => toStr(this.evalValue(a, f))).join(" ");
        this.host.debugPrint?.(text);
        return;
      }
      case "mid": {
        const cur = toStr(this.evalValue(s.target, f));
        const start = toLong(this.evalValue(s.start, f)) - 1;
        const rep = toStr(this.evalValue(s.e, f));
        let n = s.len ? toLong(this.evalValue(s.len, f)) : rep.length;
        n = Math.min(n, rep.length, cur.length - start);
        this.assign(s.target, cur.slice(0, start) + rep.slice(0, n) + cur.slice(start + n), false, f);
        return;
      }
    }
  }

  private textCompare(f: Frame): boolean {
    return this.compareTextModules.has(f.mod.name.toLowerCase());
  }

  private cond(e: Expr, f: Frame): boolean {
    const v = this.evalValue(e, f);
    if (v === VbNull) return false;
    return toBool(v);
  }

  private redim(target: Expr, bounds: DimBound[], preserve: boolean, type: TypeRef | undefined, f: Frame): void {
    const b = this.evalBounds(bounds, f);
    let slot: Slot | undefined;
    if (target.k === "name") {
      slot = this.lookupSlot(target.name, f);
      if (!slot) {
        slot = { value: undefined, type: type?.name ?? "Variant", isArray: true };
        f.locals.set(target.name.toLowerCase(), slot);
      }
    }
    const cur = slot ? slot.value : this.eval(target, f);
    const elemType = type?.name ?? (cur instanceof VbArray ? cur.elemType : slot?.isArray ? slot.type : "Variant") ?? "Variant";
    if (cur instanceof VbArray && cur.fixed) throw new VbaError(10);
    const arr = VbArray.create(b, elemType, () => this.defaultValue(elemType, f));
    if (preserve && cur instanceof VbArray && cur.dims > 0) {
      if (cur.dims !== arr.dims) throw new VbaError(9);
      // Copy overlapping elements
      const idx = new Array(cur.dims).fill(0);
      const total = cur.data.length;
      for (let k = 0; k < total; k++) {
        let rem = k;
        let inside = true;
        for (let d = 0; d < cur.dims; d++) {
          idx[d] = cur.lb[d] + (rem % cur.len[d]);
          rem = Math.floor(rem / cur.len[d]);
          if (idx[d] < arr.lb[d] || idx[d] > arr.ubound(d)) inside = false;
        }
        if (inside) arr.put(idx, cur.data[k]);
      }
    }
    if (slot) {
      slot.value = arr;
      if (slot.type === undefined || slot.type === "Variant") slot.type = elemType;
      slot.isArray = slot.isArray || slot.type === elemType;
      if (!slot.isArray) slot.value = arr; // Variant holding an array
    } else {
      this.assign(target, arr, false, f, true);
    }
  }

  // ---- name lookup -----------------------------------------------------------

  private lookupSlot(name: string, f: Frame): Slot | undefined {
    const k = name.toLowerCase();
    const l = f.locals.get(k);
    if (l) return l;
    if (f.inst) { const iv = f.inst.vars.get(k); if (iv) return iv; }
    const mv = f.mod.vars.get(k);
    if (mv) return mv;
    for (const m of this.modules.values()) {
      if (m === f.mod || m.kind === "class") continue;
      const s = m.vars.get(k);
      if (!s) continue;
      const isPub = m.ast.vars.some((v) => v.isPublic && v.name.toLowerCase() === k) || m.ast.consts.some((c) => c.isPublic && c.name.toLowerCase() === k) || m.ast.enums.some((e) => e.isPublic && e.members.some((x) => x.name.toLowerCase() === k));
      if (isPub) return s;
    }
    return undefined;
  }

  private lookupProc(name: string, f: Frame): { mod: ModuleRt; proc: Proc[] } | undefined {
    const k = name.toLowerCase();
    const own = f.mod.procs.get(k);
    if (own) return { mod: f.mod, proc: own };
    for (const m of this.modules.values()) {
      if (m.kind !== "standard") continue;
      const p = m.procs.get(k);
      if (p && p.some((x) => !x.isPrivate)) return { mod: m, proc: p };
    }
    return undefined;
  }

  // ---- expressions -----------------------------------------------------------

  /** Evaluate and resolve objects to their default value (for operators / Let). */
  evalValue(e: Expr, f: Frame): Value {
    const v = this.eval(e, f);
    return isVbObject(v) ? deref(v) : v;
  }

  eval(e: Expr, f: Frame): Value {
    switch (e.k) {
      case "num": return e.v;
      case "str": return e.v;
      case "date": return new VbDate(e.v);
      case "bool": return e.v;
      case "nothing": return null;
      case "empty": return undefined;
      case "null": return VbNull;
      case "me":
        if (!f.me) throw new VbaError(91);
        return f.me;
      case "paren": return this.eval(e.e, f);
      case "new": return this.newObject(e.cls);
      case "typeof": {
        const v = this.eval(e.e, f);
        if (!isVbObject(v)) return false;
        const want = e.cls.toLowerCase();
        return want === "object" || v.typeName.toLowerCase() === want;
      }
      case "unary": {
        const v = this.evalValue(e.e, f);
        return e.op === "not" ? vbNot(v) : vbNeg(v);
      }
      case "bin": return this.evalBinary(e.op, e.l, e.r, f);
      case "name": return this.evalName(e.name, f, e.line);
      case "member": {
        const obj = this.memberTarget(e, f);
        return this.getMember(obj, e.name, [], undefined);
      }
      case "call": return this.evalCall(e, f);
    }
  }

  private evalBinary(op: string, l: Expr, r: Expr, f: Frame): Value {
    if (op === "is") {
      const a = this.eval(l, f), b = this.eval(r, f);
      return a === b || (a === null && b === null) || (isAutoNew(a) && a.resolved() === b);
    }
    const a = this.evalValue(l, f);
    const b = this.evalValue(r, f);
    if (op === "like") {
      if (a === VbNull || b === VbNull) return VbNull;
      return likeMatch(toStr(a), toStr(b), this.textCompare(f));
    }
    return vbBinary(op, a, b, this.textCompare(f));
  }

  private memberTarget(e: { obj?: Expr }, f: Frame): Value {
    if (e.obj) return this.eval(e.obj, f);
    if (!f.withStack.length) throw new VbaError(91, "Invalid or unqualified reference");
    return f.withStack[f.withStack.length - 1];
  }

  getMember(obj: Value, name: string, args: Value[], named: Record<string, Value> | undefined): Value {
    if (isAutoNew(obj)) obj = obj.resolved();
    if (obj instanceof VbRecord) {
      const k = name.toLowerCase();
      if (!obj.fields.has(k)) throw new VbaError(438);
      const v = obj.fields.get(k);
      return args.length ? this.indexValue(v, args) : v;
    }
    if (obj === this.globalErr) return this.globalErr.get(name, args);
    if (isVbObject(obj)) return obj.get(name, args, named);
    if (obj === null || obj === undefined) throw new VbaError(91);
    throw new VbaError(424);
  }

  indexValue(v: Value, args: Value[]): Value {
    if (isAutoNew(v)) v = v.resolved();
    if (v instanceof VbArray) return v.get(args.map((a) => toLong(a)));
    if (isVbObject(v)) return v.get("", args);
    if (v === null) throw new VbaError(91);
    throw new VbaError(13);
  }

  private evalName(name: string, f: Frame, _line: number): Value {
    const slot = this.lookupSlot(name, f);
    if (slot) {
      const v = slot.value;
      return isAutoNew(v) ? v.resolved() : v;
    }
    return this.callByName(name, [], undefined, f, true);
  }

  /** Resolve a bare name that isn't a variable: procedure, module, host global, builtin. */
  private callByName(name: string, args: { value?: Value; ref?: Ref; omitted?: boolean }[], named: Record<string, Value> | undefined, f: Frame, bareName: boolean, namedRefs?: Record<string, Ref>): Value {
    const k = name.toLowerCase();
    const procs = this.lookupProc(name, f);
    if (procs) {
      const p = procs.proc.find((x) => x.kind === "function" || x.kind === "sub" || x.kind === "get") ?? procs.proc[0];
      const inst = procs.mod === f.mod ? f.inst : undefined;
      return this.invoke(procs.mod, p, args, named, inst, namedRefs);
    }
    const vals = () => args.map((a) => (a.omitted ? Missing : a.ref ? a.ref.get() : a.value));
    const mod = this.modules.get(k);
    if (mod && bareName) {
      if (mod.kind === "document") {
        const obj = this.host.documentObject?.(mod.name);
        if (obj) return obj;
      }
      return new ModuleRef(this, mod);
    }
    if (k === "err") return args.length ? this.globalErr.get("", vals()) : this.globalErr;
    if (this.host.hasGlobal(name)) return this.host.getGlobal(name, vals(), named);
    if (hasBuiltin(k)) return callBuiltin(k, vals(), this.builtinCtx(f), named);
    if (k in BUILTIN_CONSTANTS) return BUILTIN_CONSTANTS[k];
    if (mod) return new ModuleRef(this, mod);
    if (bareName && args.length === 0) {
      if (f.mod.ast.optionExplicit) throw new VbaError(1004, `Variable not defined: ${name}`);
      const s: Slot = { value: undefined, type: "Variant" };
      f.locals.set(k, s);
      return undefined;
    }
    throw new VbaError(35, `Sub or Function not defined: ${name}`);
  }

  private builtinCtx(f: Frame) {
    return { rt: this, host: this.host, textCompare: this.textCompare(f) };
  }

  moduleMember(mod: ModuleRt, name: string, args: Value[], named: Record<string, Value> | undefined): Value {
    const k = name.toLowerCase();
    const s = mod.vars.get(k);
    if (s) return args.length ? this.indexValue(s.value, args) : s.value;
    const p = mod.procs.get(k)?.find((x) => x.kind !== "let" && x.kind !== "set");
    if (p) return this.invoke(mod, p, args.map((v) => ({ value: v })), named);
    if (mod.kind === "document") {
      const obj = this.host.documentObject?.(mod.name);
      if (obj) return obj.get(name, args, named);
    }
    throw new VbaError(438);
  }

  /** Evaluate arguments: as references where possible (for ByRef), plus named args. */
  private evalArgs(args: Arg[], f: Frame, wantRefs: boolean): { list: { value?: Value; ref?: Ref; omitted?: boolean }[]; named?: Record<string, Value>; namedRefs?: Record<string, Ref> } {
    const list: { value?: Value; ref?: Ref; omitted?: boolean }[] = [];
    let named: Record<string, Value> | undefined;
    let namedRefs: Record<string, Ref> | undefined;
    for (const a of args) {
      if (!a.e) { if (!a.name) list.push({ omitted: true }); continue; }
      const ref = wantRefs && !a.byVal ? this.refTo(a.e, f) : undefined;
      if (a.name) {
        named ??= {};
        named[a.name.toLowerCase()] = ref ? ref.get() : this.eval(a.e, f);
        if (ref) { namedRefs ??= {}; namedRefs[a.name.toLowerCase()] = ref; }
      } else {
        list.push(ref ? { ref } : { value: this.eval(a.e, f) });
      }
    }
    return { list, named, namedRefs };
  }

  /** A reference to an assignable location, or undefined for plain expressions. */
  private refTo(e: Expr, f: Frame): Ref | undefined {
    if (e.k === "name") {
      const slot = this.lookupSlot(e.name, f);
      if (!slot || slot.isConst) return undefined;
      return { get: () => slot.value, set: (v, isSet) => this.storeSlot(slot, [], v, isSet) };
    }
    if (e.k === "call" && e.target.k === "name") {
      const slot = this.lookupSlot(e.target.name, f);
      if (slot && slot.value instanceof VbArray) {
        const idx = e.args.map((a) => toLong(this.evalValue(a.e!, f)));
        const arr = slot.value;
        return { get: () => arr.get(idx), set: (v, isSet) => arr.put(idx, this.coerceElem(arr.elemType, v, isSet)) };
      }
    }
    if (e.k === "member") {
      const obj = this.memberTarget(e, f);
      if (obj instanceof VbRecord) {
        const k = e.name.toLowerCase();
        return { get: () => obj.fields.get(k), set: (v) => { obj.fields.set(k, v); } };
      }
    }
    return undefined;
  }

  private evalCall(e: Extract<Expr, { k: "call" }>, f: Frame): Value {
    const t = e.target;
    if (t.k === "name") {
      const slot = this.lookupSlot(t.name, f);
      if (slot) {
        const { list, named } = this.evalArgs(e.args, f, false);
        const v = slot.value;
        // Calling a function from inside itself with args = recursion, not array index
        if (slot.type !== undefined && f.proc.name.toLowerCase() === t.name.toLowerCase() && !(v instanceof VbArray) && f.proc.params.length > 0) {
          return this.callByName(t.name, list, named, f, false);
        }
        return this.indexValue(isAutoNew(v) ? v.resolved() : v, list.map((a) => (a.omitted ? Missing : a.value)));
      }
      const { list, named, namedRefs } = this.evalArgs(e.args, f, true);
      return this.callByName(t.name, list, named, f, false, namedRefs);
    }
    if (t.k === "member") {
      const obj = this.memberTarget(t, f);
      if (obj instanceof ModuleRef) {
        const p = obj.mod.procs.get(t.name.toLowerCase())?.find((x) => x.kind !== "let" && x.kind !== "set");
        if (p) {
          const { list, named, namedRefs } = this.evalArgs(e.args, f, true);
          return this.invoke(obj.mod, p, list, named, undefined, namedRefs);
        }
      }
      if (obj instanceof ClassInstance) {
        const p = obj.mod.procs.get(t.name.toLowerCase())?.find((x) => x.kind !== "let" && x.kind !== "set");
        if (p) {
          const { list, named, namedRefs } = this.evalArgs(e.args, f, true);
          return this.invoke(obj.mod, p, list, named, obj, namedRefs);
        }
      }
      const { list, named } = this.evalArgs(e.args, f, false);
      return this.getMember(obj, t.name, list.map((a) => (a.omitted ? Missing : a.value)), named);
    }
    // (expr)(args): index the result
    const base = this.eval(t, f);
    const { list } = this.evalArgs(e.args, f, false);
    return this.indexValue(base, list.map((a) => (a.omitted ? Missing : a.value)));
  }

  private callStmt(e: Expr, args: Arg[] | undefined, f: Frame): void {
    if (!args) {
      // `Foo` or `obj.Method` or `Foo(a, b)` via Call
      if (e.k === "name") {
        const slot = this.lookupSlot(e.name, f);
        if (slot && isVbObject(slot.value)) return; // bare object reference: no-op
        this.callByName(e.name, [], undefined, f, false);
        return;
      }
      this.eval(e, f);
      return;
    }
    // Paren-less call: wrap into a call expression
    this.eval({ k: "call", target: e, args, line: 0 }, f);
  }

  private assign(target: Expr, value: Value, isSet: boolean, f: Frame, raw = false): void {
    if (!isSet && !raw && isVbObject(value)) value = deref(value);
    switch (target.k) {
      case "name": {
        const k = target.name.toLowerCase();
        let slot = this.lookupSlot(target.name, f);
        if (!slot) {
          const pr = this.lookupProc(target.name, f);
          const setter = pr?.proc.find((x) => x.kind === (isSet ? "set" : "let"));
          if (pr && setter) { this.invoke(pr.mod, setter, [{ value }], undefined, pr.mod === f.mod ? f.inst : undefined); return; }
          if (this.host.hasGlobal(target.name) && this.host.setGlobal) { this.host.setGlobal(target.name, [], value); return; }
          if (f.mod.ast.optionExplicit) throw new VbaError(1004, `Variable not defined: ${target.name}`);
          slot = { value: undefined, type: "Variant" };
          f.locals.set(k, slot);
        }
        if (raw) { slot.value = value; return; }
        this.storeSlot(slot, [], value, isSet);
        return;
      }
      case "member": {
        const obj = this.memberTarget(target, f);
        if (obj instanceof VbRecord) {
          const k = target.name.toLowerCase();
          if (!obj.fields.has(k)) throw new VbaError(438);
          obj.fields.set(k, copyValue(value));
          return;
        }
        if (isAutoNew(obj)) { obj.resolved().set(target.name, [], value); return; }
        if (isVbObject(obj)) { obj.set(target.name, [], value); return; }
        throw new VbaError(obj === null ? 91 : 424);
      }
      case "call": {
        const t = target.target;
        const idx = target.args.map((a) => (a.e ? this.evalValue(a.e, f) : Missing));
        if (t.k === "name") {
          const slot = this.lookupSlot(t.name, f);
          if (slot) { this.storeSlot(slot, idx, value, isSet); return; }
          if (this.host.hasGlobal(t.name)) {
            const o = this.host.getGlobal(t.name, idx);
            if (isVbObject(o)) { o.set("", [], value); return; }
            this.host.setGlobal?.(t.name, idx, value);
            return;
          }
          const pr = this.lookupProc(t.name, f);
          const setter = pr?.proc.find((x) => x.kind === (isSet ? "set" : "let"));
          if (pr && setter) { this.invoke(pr.mod, setter, [...idx.map((v) => ({ value: v })), { value }], undefined); return; }
          throw new VbaError(35, `Sub or Function not defined: ${t.name}`);
        }
        if (t.k === "member") {
          const obj = this.memberTarget(t, f);
          if (obj instanceof VbRecord) {
            const arr = obj.fields.get(t.name.toLowerCase());
            if (arr instanceof VbArray) { arr.put(idx.map(toLong), value); return; }
          }
          if (isVbObject(obj)) {
            // ws.Cells(1, 1) = x  -> get the Range, then assign its default property
            const sub = obj instanceof ClassInstance ? undefined : safeGet(obj, t.name, idx);
            if (isVbObject(sub)) { sub.set("", [], value); return; }
            obj.set(t.name, idx, value);
            return;
          }
          throw new VbaError(91);
        }
        throw new VbaError(424);
      }
      default:
        throw new VbaError(424);
    }
  }

  newObject(cls: string): VbObject {
    const k = cls.toLowerCase().replace(/^vba\./, "");
    if (k === "collection") return new VbCollection();
    const mod = this.modules.get(k);
    if (mod && mod.kind === "class") {
      const inst = new ClassInstance(this, mod);
      const fr = this.moduleFrame(mod, inst);
      for (const c of mod.ast.consts) inst.vars.set(c.name.toLowerCase(), { value: this.eval(c.e, fr), isConst: true });
      for (const v of mod.ast.vars) inst.vars.set(v.name.toLowerCase(), this.newSlot(v, fr));
      const init = mod.procs.get("class_initialize")?.[0];
      if (init) this.invoke(mod, init, [], undefined, inst);
      return inst;
    }
    if (this.host.createObject) return this.host.createObject(cls);
    throw new VbaError(429, `ActiveX component can't create object: ${cls}`);
  }
}

class ResumeSig {
  constructor(readonly mode: "here" | "next" | "label", readonly label?: string) {}
}

function safeGet(obj: VbObject, name: string, args: Value[]): Value {
  try { return obj.get(name, args); } catch { return undefined; }
}

function isObjectType(t: string): boolean {
  return !["variant", "string", "long", "integer", "double", "single", "boolean", "date", "currency", "byte", "longlong", "longptr", "decimal"].includes(t);
}

/** `Dim x As New Foo` creates the object on first use. */
class AutoNew implements VbObject {
  private obj?: VbObject;
  constructor(readonly rt: Runtime, readonly cls: string) {}
  get typeName(): string { return this.resolved().typeName; }
  resolved(): VbObject { return (this.obj ??= this.rt.newObject(this.cls)); }
  get(name: string, args: Value[], named?: Record<string, Value>): Value { return this.resolved().get(name, args, named); }
  set(name: string, args: Value[], value: Value): void { this.resolved().set(name, args, value); }
  enumerate(): Iterable<Value> { const o = this.resolved(); if (!o.enumerate) throw new VbaError(438); return o.enumerate(); }
}
function isAutoNew(v: Value): v is AutoNew & VbObject { return v instanceof AutoNew; }

/** The Err object. */
export class ErrObject implements VbObject {
  readonly typeName = "ErrObject";
  number = 0;
  description = "";
  source = "";
  setFrom(e: VbaError): void {
    this.number = e.number;
    this.description = e.description;
    this.source = e.source;
  }
  clear(): void { this.number = 0; this.description = ""; this.source = ""; }
  get(name: string, args: Value[]): Value {
    switch (name.toLowerCase()) {
      case "": case "number": return this.number;
      case "description": return this.description;
      case "source": return this.source;
      case "clear": this.clear(); return undefined;
      case "raise": {
        const n = toLong(args[0]);
        const desc = args[2] !== undefined && args[2] !== Missing ? toStr(args[2]) : undefined;
        throw new VbaError(n, desc, args[1] !== undefined && args[1] !== Missing ? toStr(args[1]) : "VBAProject");
      }
      case "helpcontext": return 0;
      case "helpfile": return "";
      case "lastdllerror": return 0;
    }
    throw new VbaError(438);
  }
  set(name: string, _args: Value[], value: Value): void {
    switch (name.toLowerCase()) {
      case "": case "number": this.number = toLong(value); return;
      case "description": this.description = toStr(value); return;
      case "source": this.source = toStr(value); return;
    }
    throw new VbaError(438);
  }
}

function toVbaError(e: unknown, s: Stmt): VbaError {
  if (e instanceof VbaError) return e;
  if (e instanceof RangeError && /call stack/i.test(e.message)) return new VbaError(28, "Out of stack space");
  const msg = e instanceof Error ? e.message : String(e);
  return new VbaError(51, `Internal error at line ${"line" in s ? s.line : "?"}: ${msg}`);
}

const nullHost: VbaHost = {
  hasGlobal: () => false,
  getGlobal: () => { throw new VbaError(438); },
};

export { VbErrorValue };
export type { Param };
