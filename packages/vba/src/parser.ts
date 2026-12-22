import type { Arg, CaseClause, CaseTest, DimBound, Expr, ModuleAst, Param, Proc, ProcKind, Stmt, TypeRef, VarDecl } from "./ast";
import { tokenize, VbaSyntaxError, type Token } from "./lexer";

/** Words that can never be used as a bare identifier in expressions. */
const RESERVED = new Set(
  ("and or not xor eqv imp mod is like new then else elseif end if to step next loop wend " +
    "case select do while until for each in with dim redim const call set let goto on error resume exit " +
    "sub function property private public static as byval byref optional paramarray").split(" "),
);

const BLOCK_END = new Set(["else", "elseif", "end", "next", "loop", "wend", "case"]);

export class Parser {
  private t: Token[];
  private p = 0;

  constructor(src: string) {
    this.t = tokenize(src);
  }

  // ---- token helpers ------------------------------------------------------

  private get cur(): Token { return this.t[this.p]; }
  private peekTok(o = 1): Token { return this.t[Math.min(this.p + o, this.t.length - 1)]; }
  private isKw(w: string, tok = this.cur): boolean {
    return tok.kind === "ident" && !tok.bracketed && !tok.suffix && tok.text.toLowerCase() === w;
  }
  private isOp(o: string, tok = this.cur): boolean { return tok.kind === "op" && tok.text === o; }
  private eatKw(w: string): boolean { if (this.isKw(w)) { this.p++; return true; } return false; }
  private eatOp(o: string): boolean { if (this.isOp(o)) { this.p++; return true; } return false; }
  private err(msg: string): never {
    throw new VbaSyntaxError(`${msg}, found '${this.cur.text || this.cur.kind}'`, this.cur.line);
  }
  private expectKw(w: string): void { if (!this.eatKw(w)) this.err(`Expected '${w}'`); }
  private expectOp(o: string): void { if (!this.eatOp(o)) this.err(`Expected '${o}'`); }
  private ident(): Token {
    const tok = this.cur;
    if (tok.kind !== "ident") this.err("Expected identifier");
    this.p++;
    return tok;
  }
  private atEos(): boolean {
    const c = this.cur;
    return c.kind === "nl" || c.kind === "eof" || this.isOp(":") || this.isKw("else");
  }
  private skipSeps(): void {
    while (this.cur.kind === "nl" || this.isOp(":")) this.p++;
  }
  private endStmt(): void {
    if (this.cur.kind === "eof") return;
    if (this.cur.kind === "nl" || this.isOp(":")) { this.p++; return; }
    this.err("Expected end of statement");
  }

  // ---- module -------------------------------------------------------------

  parseModule(name: string): ModuleAst {
    const m: ModuleAst = { name, optionExplicit: false, optionBase: 0, compareText: false, vars: [], consts: [], procs: [], types: [], enums: [], declares: [] };
    for (;;) {
      this.skipSeps();
      if (this.cur.kind === "eof") break;
      const line = this.cur.line;
      if (this.isKw("attribute")) { this.skipLine(); continue; }
      if (this.eatKw("option")) {
        if (this.eatKw("explicit")) m.optionExplicit = true;
        else if (this.eatKw("base")) m.optionBase = this.cur.value ?? 0, this.p++;
        else if (this.eatKw("compare")) m.compareText = this.ident().text.toLowerCase() === "text";
        else if (this.eatKw("private")) this.eatKw("module");
        this.endStmt();
        continue;
      }
      if (this.cur.kind === "op" && this.cur.text === "#") { this.skipLine(); continue; } // #If etc. (not yet supported)
      let isPublic = true, isPrivate = false, isStatic = false;
      for (;;) {
        if (this.eatKw("public") || this.eatKw("global")) { isPublic = true; continue; }
        if (this.eatKw("private")) { isPrivate = true; isPublic = false; continue; }
        if (this.eatKw("friend")) continue;
        if (this.eatKw("static")) { isStatic = true; continue; }
        break;
      }
      if (this.isKw("sub") || this.isKw("function") || this.isKw("property")) {
        m.procs.push(this.parseProc(isPrivate, isStatic));
        continue;
      }
      if (this.eatKw("const")) {
        for (const it of this.constItems()) m.consts.push({ ...it, isPublic: isPublic && !isPrivate && !this.implicitPrivate(isPrivate) });
        this.endStmt();
        continue;
      }
      if (this.eatKw("declare")) { m.declares.push(this.skipLine()); continue; }
      if (this.eatKw("type")) { m.types.push(this.parseType()); continue; }
      if (this.eatKw("enum")) { m.enums.push(this.parseEnum(isPublic && !isPrivate)); continue; }
      if (this.eatKw("event") || this.eatKw("implements")) { this.skipLine(); continue; }
      const sawDim = this.eatKw("dim");
      if (sawDim || isPrivate || isPublic) {
        // `Dim x` at module level is private.
        const pub = !sawDim && !isPrivate;
        for (const d of this.varDecls()) m.vars.push({ ...d, isPublic: pub, line });
        this.endStmt();
        continue;
      }
      this.err("Unexpected token at module level");
    }
    return m;
  }

  private implicitPrivate(_p: boolean): boolean { return false; }

  private skipLine(): string {
    const start = this.p;
    while (this.cur.kind !== "nl" && this.cur.kind !== "eof") this.p++;
    const s = this.t.slice(start, this.p).map((t) => t.text).join(" ");
    this.endStmt();
    return s;
  }

  private parseType() {
    const name = this.ident().text;
    this.endStmt();
    const fields: VarDecl[] = [];
    for (;;) {
      this.skipSeps();
      if (this.isKw("end")) { this.p++; this.expectKw("type"); this.endStmt(); break; }
      fields.push(...this.varDecls());
      this.endStmt();
    }
    return { name, fields };
  }

  private parseEnum(isPublic: boolean) {
    const name = this.ident().text;
    this.endStmt();
    const members: { name: string; e?: Expr }[] = [];
    for (;;) {
      this.skipSeps();
      if (this.isKw("end")) { this.p++; this.expectKw("enum"); this.endStmt(); break; }
      const n = this.ident().text;
      let e: Expr | undefined;
      if (this.eatOp("=")) e = this.expr();
      members.push({ name: n, e });
      this.endStmt();
    }
    return { name, isPublic, members };
  }

  private typeRef(): TypeRef {
    const isNew = this.eatKw("new");
    let name = this.ident().text;
    while (this.eatOp(".")) name += "." + this.ident().text;
    const tr: TypeRef = { name, isNew };
    if (this.eatOp("*")) { tr.fixedLen = this.cur.value; this.p++; }
    return tr;
  }

  private bounds(): DimBound[] {
    const out: DimBound[] = [];
    this.expectOp("(");
    if (this.eatOp(")")) return out;
    do {
      const a = this.expr();
      if (this.eatKw("to")) out.push({ lo: a, hi: this.expr() });
      else out.push({ hi: a });
    } while (this.eatOp(","));
    this.expectOp(")");
    return out;
  }

  private varDecls(): VarDecl[] {
    const out: VarDecl[] = [];
    do {
      this.eatKw("withevents");
      const tok = this.ident();
      const d: VarDecl = { name: tok.text, suffix: tok.suffix };
      if (this.isOp("(")) { d.bounds = this.bounds(); d.isArray = true; }
      if (this.eatKw("as")) d.type = this.typeRef();
      out.push(d);
    } while (this.eatOp(","));
    return out;
  }

  private constItems() {
    const items: { name: string; type?: TypeRef; e: Expr }[] = [];
    do {
      const name = this.ident().text;
      let type: TypeRef | undefined;
      if (this.eatKw("as")) type = this.typeRef();
      this.expectOp("=");
      items.push({ name, type, e: this.expr() });
    } while (this.eatOp(","));
    return items;
  }

  private parseProc(isPrivate: boolean, isStatic: boolean): Proc {
    const line = this.cur.line;
    let kind: ProcKind;
    if (this.eatKw("sub")) kind = "sub";
    else if (this.eatKw("function")) kind = "function";
    else {
      this.expectKw("property");
      if (this.eatKw("get")) kind = "get";
      else if (this.eatKw("let")) kind = "let";
      else { this.expectKw("set"); kind = "set"; }
    }
    const nameTok = this.ident();
    const params: Param[] = [];
    if (this.eatOp("(")) {
      if (!this.eatOp(")")) {
        do params.push(this.param()); while (this.eatOp(","));
        this.expectOp(")");
      }
    }
    let returnType: TypeRef | undefined;
    if (this.eatKw("as")) { returnType = this.typeRef(); if (this.eatOp("(")) this.expectOp(")"); }
    this.endStmt();
    const endWord = kind === "sub" ? "sub" : kind === "function" ? "function" : "property";
    const body = this.block(() => this.isKw("end") && this.isKw(endWord, this.peekTok()));
    this.expectKw("end");
    this.expectKw(endWord);
    this.endStmt();
    return { kind, name: nameTok.text, suffix: nameTok.suffix, isPrivate, isStatic, params, returnType, body, line };
  }

  private param(): Param {
    const p: Param = { name: "", byVal: false, optional: false, paramArray: false, isArray: false };
    for (;;) {
      if (this.eatKw("optional")) { p.optional = true; continue; }
      if (this.eatKw("byval")) { p.byVal = true; continue; }
      if (this.eatKw("byref")) { p.byVal = false; continue; }
      if (this.eatKw("paramarray")) { p.paramArray = true; continue; }
      break;
    }
    const tok = this.ident();
    p.name = tok.text;
    p.suffix = tok.suffix;
    if (this.eatOp("(")) { this.expectOp(")"); p.isArray = true; }
    if (this.eatKw("as")) p.type = this.typeRef();
    if (this.eatOp("=")) p.defaultValue = this.expr();
    return p;
  }

  // ---- statements ---------------------------------------------------------

  /** Parse statements until `stop()` is true at a statement start. */
  private block(stop: () => boolean): Stmt[] {
    const out: Stmt[] = [];
    for (;;) {
      this.skipSeps();
      if (this.cur.kind === "eof") this.err("Unexpected end of module");
      if (stop()) return out;
      this.statement(out);
    }
  }

  private statement(out: Stmt[]): void {
    const line = this.cur.line;
    const tok = this.cur;
    // Labels: `name:` or a line number at the start of a line.
    const prev = this.t[this.p - 1];
    const lineStart = !prev || prev.kind === "nl";
    if (lineStart && tok.kind === "ident" && !RESERVED.has(tok.text.toLowerCase()) && this.isOp(":", this.peekTok())) {
      this.p += 2;
      out.push({ k: "label", name: tok.text.toLowerCase(), line });
      return;
    }
    if (lineStart && tok.kind === "number") {
      this.p++;
      out.push({ k: "label", name: tok.text, line });
      return;
    }
    out.push(this.simpleOrBlock());
  }

  private simpleOrBlock(): Stmt {
    const line = this.cur.line;
    const w = this.cur.kind === "ident" && !this.cur.bracketed ? this.cur.text.toLowerCase() : "";
    switch (w) {
      case "dim": case "static": {
        this.p++;
        const s: Stmt = { k: "dim", decls: this.varDecls(), isStatic: w === "static", line };
        return s;
      }
      case "const": this.p++; return { k: "const", items: this.constItems(), line };
      case "redim": {
        this.p++;
        const preserve = this.eatKw("preserve");
        const items: { target: Expr; bounds: DimBound[]; type?: TypeRef }[] = [];
        do {
          const target = this.postfix(true, true);
          const b = this.bounds();
          let type: TypeRef | undefined;
          if (this.eatKw("as")) type = this.typeRef();
          items.push({ target, bounds: b, type });
        } while (this.eatOp(","));
        return { k: "redim", preserve, items, line };
      }
      case "set": case "let": {
        this.p++;
        const target = this.postfix(true);
        this.expectOp("=");
        return { k: "assign", target, e: this.expr(), isSet: w === "set", line };
      }
      case "call": {
        this.p++;
        const e = this.postfix(false);
        return { k: "call", e, line };
      }
      case "if": return this.ifStmt();
      case "select": return this.selectStmt();
      case "for": return this.forStmt();
      case "do": return this.doStmt();
      case "while": {
        this.p++;
        const cond = this.expr();
        const body = this.block(() => this.isKw("wend"));
        this.p++;
        return { k: "do", cond, until: false, pre: true, body, line };
      }
      case "with": {
        this.p++;
        const e = this.expr();
        const body = this.block(() => this.isKw("end") && this.isKw("with", this.peekTok()));
        this.p += 2;
        return { k: "with", e, body, line };
      }
      case "exit": {
        this.p++;
        const what = this.ident().text.toLowerCase() as "sub";
        return { k: "exit", what, line };
      }
      case "goto": this.p++; return { k: "goto", label: this.labelName(), line };
      case "on": {
        if (!this.isKw("error", this.peekTok())) break;
        this.p += 2;
        if (this.eatKw("resume")) { this.expectKw("next"); return { k: "onerror", mode: "resumeNext", line }; }
        this.expectKw("goto");
        if (this.isOp("-")) { this.p += 2; return { k: "onerror", mode: "gotoMinus1", line }; }
        if (this.cur.kind === "number" && this.cur.value === 0) { this.p++; return { k: "onerror", mode: "goto0", line }; }
        return { k: "onerror", mode: "goto", label: this.labelName(), line };
      }
      case "resume": {
        this.p++;
        if (this.eatKw("next")) return { k: "resume", mode: "next", line };
        if (this.atEos()) return { k: "resume", mode: "here", line };
        if (this.cur.kind === "number" && this.cur.value === 0) { this.p++; return { k: "resume", mode: "here", line }; }
        return { k: "resume", mode: "label", label: this.labelName(), line };
      }
      case "erase": {
        this.p++;
        const targets: Expr[] = [];
        do targets.push(this.postfix(true)); while (this.eatOp(","));
        return { k: "erase", targets, line };
      }
      case "end":
        if (this.atEosAt(1)) { this.p++; return { k: "end", line }; }
        break;
      case "stop": this.p++; return { k: "stop", line };
      case "debug": {
        if (this.isOp(".", this.peekTok())) {
          this.p += 2;
          const m = this.ident().text.toLowerCase();
          const args: Expr[] = [];
          while (!this.atEos()) {
            if (this.eatOp(";") || this.eatOp(",")) continue;
            args.push(this.expr());
          }
          return m === "print" ? { k: "debugprint", args, line } : { k: "nop", line };
        }
        break;
      }
      case "mid": case "mid$": {
        // Mid(s, start[, len]) = value  (statement form)
        const save = this.p;
        this.p++;
        if (this.eatOp("(")) {
          const target = this.postfix(true);
          this.expectOp(",");
          const start = this.expr();
          let len: Expr | undefined;
          if (this.eatOp(",")) len = this.expr();
          if (this.eatOp(")") && this.eatOp("=")) return { k: "mid", target, start, len, e: this.expr(), line };
        }
        this.p = save;
        break;
      }
      case "raiseevent": this.skipToEos(); return { k: "raiseevent", line };
      case "open": case "close": case "print": case "input": case "line": case "write": case "get": case "put":
        // File I/O statements: not supported yet; parse leniently so modules still load.
        if (w !== "print" || !this.isOp("#", this.peekTok())) {
          if (!["open", "close"].includes(w)) break;
        }
        this.skipToEos();
        return { k: "nop", line };
    }
    // Assignment or call statement.
    const head = this.postfix(true);
    if (this.eatOp("=")) return { k: "assign", target: head, e: this.expr(), isSet: false, line };
    if (this.atEos()) return { k: "call", e: head, line };
    // Paren-less argument list.
    return { k: "call", e: head, args: this.argList(true), line };
  }

  private atEosAt(o: number): boolean {
    const t = this.peekTok(o);
    return t.kind === "nl" || t.kind === "eof" || (t.kind === "op" && t.text === ":");
  }
  private skipToEos(): void { while (!this.atEos()) this.p++; }
  private labelName(): string {
    const t = this.cur;
    this.p++;
    return t.text.toLowerCase();
  }

  private ifStmt(): Stmt {
    const line = this.cur.line;
    this.expectKw("if");
    const cond = this.expr();
    this.expectKw("then");
    if (this.cur.kind !== "nl" && !this.isOp(":") ) {
      // Single-line If.
      const body = this.inlineStmts();
      let elseBody: Stmt[] | undefined;
      if (this.eatKw("else")) elseBody = this.inlineStmts();
      if (this.isKw("end") && this.isKw("if", this.peekTok())) this.p += 2; // tolerate trailing End If
      return { k: "if", branches: [{ cond, body }], elseBody, line };
    }
    const branches = [{ cond, body: this.block(() => this.isKw("elseif") || this.isKw("else") || (this.isKw("end") && this.isKw("if", this.peekTok()))) }];
    let elseBody: Stmt[] | undefined;
    for (;;) {
      if (this.eatKw("elseif")) {
        const c = this.expr();
        this.expectKw("then");
        branches.push({ cond: c, body: this.block(() => this.isKw("elseif") || this.isKw("else") || (this.isKw("end") && this.isKw("if", this.peekTok()))) });
        continue;
      }
      if (this.eatKw("else")) {
        elseBody = this.block(() => this.isKw("end") && this.isKw("if", this.peekTok()));
        continue;
      }
      break;
    }
    this.expectKw("end");
    this.expectKw("if");
    return { k: "if", branches, elseBody, line };
  }

  /** Statements on the rest of a single-line If, separated by ':', up to Else or end of line. */
  private inlineStmts(): Stmt[] {
    const out: Stmt[] = [];
    for (;;) {
      while (this.eatOp(":")) { /* skip */ }
      if (this.cur.kind === "nl" || this.cur.kind === "eof" || this.isKw("else")) break;
      if (this.isKw("end") && this.isKw("if", this.peekTok())) break;
      out.push(this.simpleOrBlock());
    }
    return out;
  }

  private selectStmt(): Stmt {
    const line = this.cur.line;
    this.expectKw("select");
    this.expectKw("case");
    const e = this.expr();
    this.endStmt();
    const cases: CaseClause[] = [];
    this.skipSeps();
    while (this.eatKw("case")) {
      let tests: CaseTest[] | undefined;
      if (!this.eatKw("else")) {
        tests = [];
        do {
          if (this.eatKw("is")) {
            const op = this.cur.text;
            this.p++;
            tests.push({ k: "is", op, e: this.expr() });
          } else {
            const a = this.expr();
            if (this.eatKw("to")) tests.push({ k: "range", lo: a, hi: this.expr() });
            else tests.push({ k: "val", e: a });
          }
        } while (this.eatOp(","));
      }
      const body = this.block(() => this.isKw("case") || (this.isKw("end") && this.isKw("select", this.peekTok())));
      cases.push({ tests, body });
    }
    this.expectKw("end");
    this.expectKw("select");
    return { k: "select", e, cases, line };
  }

  private forStmt(): Stmt {
    const line = this.cur.line;
    this.expectKw("for");
    if (this.eatKw("each")) {
      const v = this.postfix(true);
      this.expectKw("in");
      const coll = this.expr();
      const body = this.block(() => this.isKw("next"));
      this.nextClause();
      return { k: "foreach", v, coll, body, line };
    }
    const v = this.postfix(true);
    this.expectOp("=");
    const from = this.expr();
    this.expectKw("to");
    const to = this.expr();
    let step: Expr | undefined;
    if (this.eatKw("step")) step = this.expr();
    const body = this.block(() => this.isKw("next"));
    this.nextClause();
    return { k: "for", v, from, to, step, body, line };
  }

  /** `Next` / `Next i` / `Next j, i` (the latter closes two loops; we accept and ignore). */
  private nextClause(): void {
    this.expectKw("next");
    if (!this.atEos()) {
      this.ident();
      while (this.eatOp(",")) this.ident();
    }
  }

  private doStmt(): Stmt {
    const line = this.cur.line;
    this.expectKw("do");
    let cond: Expr | undefined, until = false, pre = false;
    if (this.isKw("while") || this.isKw("until")) {
      until = this.isKw("until");
      this.p++;
      cond = this.expr();
      pre = true;
    }
    const body = this.block(() => this.isKw("loop"));
    this.expectKw("loop");
    if (!pre && (this.isKw("while") || this.isKw("until"))) {
      until = this.isKw("until");
      this.p++;
      cond = this.expr();
    }
    return { k: "do", cond, until, pre, body, line };
  }

  // ---- expressions --------------------------------------------------------

  /** Argument list. `stmt` = paren-less call statement form. */
  private argList(stmt: boolean): Arg[] {
    const args: Arg[] = [];
    const end = () => (stmt ? this.atEos() : this.isOp(")"));
    if (end()) return args;
    for (;;) {
      if (this.isOp(",")) { args.push({}); this.p++; if (end()) { args.push({}); break; } continue; }
      let name: string | undefined;
      if (this.cur.kind === "ident" && this.isOp(":=", this.peekTok())) { name = this.cur.text; this.p += 2; }
      let byVal = false;
      if (this.isKw("byval")) { this.p++; byVal = true; }
      const e = this.expr();
      args.push({ name, e, byVal });
      if (!this.eatOp(",")) break;
      if (end()) { args.push({}); break; }
    }
    return args;
  }

  expr(): Expr { return this.imp(); }

  private binLevel(next: () => Expr, ops: string[]): Expr {
    let l = next();
    for (;;) {
      const c = this.cur;
      const op = c.kind === "op" ? c.text : c.kind === "ident" && !c.bracketed && !c.suffix ? c.text.toLowerCase() : "";
      if (!ops.includes(op)) return l;
      this.p++;
      l = { k: "bin", op, l, r: next() };
    }
  }
  private imp = (): Expr => this.binLevel(this.eqv, ["imp"]);
  private eqv = (): Expr => this.binLevel(this.xor, ["eqv"]);
  private xor = (): Expr => this.binLevel(this.or, ["xor"]);
  private or = (): Expr => this.binLevel(this.and, ["or"]);
  private and = (): Expr => this.binLevel(this.not, ["and"]);
  private not = (): Expr => {
    if (this.eatKw("not")) return { k: "unary", op: "not", e: this.not() };
    return this.cmp();
  };
  private cmp = (): Expr => this.binLevel(this.concat, ["=", "<>", "<", ">", "<=", ">=", "like", "is"]);
  private concat = (): Expr => this.binLevel(this.add, ["&"]);
  private add = (): Expr => this.binLevel(this.mod, ["+", "-"]);
  private mod = (): Expr => this.binLevel(this.idiv, ["mod"]);
  private idiv = (): Expr => this.binLevel(this.mul, ["\\"]);
  private mul = (): Expr => this.binLevel(this.neg, ["*", "/"]);
  private neg = (): Expr => {
    if (this.eatOp("-")) return { k: "unary", op: "-", e: this.neg() };
    if (this.eatOp("+")) return this.neg();
    return this.pow();
  };
  private pow = (): Expr => {
    let l = this.primaryWithPostfix();
    while (this.eatOp("^")) {
      // ^ binds tighter than unary minus on its left but allows -x on the right
      const r = this.isOp("-") ? (this.p++, { k: "unary", op: "-", e: this.primaryWithPostfix() } as Expr) : this.primaryWithPostfix();
      l = { k: "bin", op: "^", l, r };
    }
    return l;
  };

  private primaryWithPostfix(): Expr {
    return this.postfix(false);
  }

  /**
   * Primary expression followed by member access / call chains.
   * `stmtHead`: parsing the head of a statement — `Foo (x)` with a space is then not a call.
   * `noTrailingCall`: for ReDim targets, stop before the final (bounds).
   */
  private postfix(stmtHead: boolean, noTrailingCall = false): Expr {
    let e: Expr;
    const tok = this.cur;
    const line = tok.line;
    if (this.isOp(".") || this.isOp("!")) {
      // Leading dot inside With
      const bang = this.cur.text === "!";
      this.p++;
      e = { k: "member", name: this.memberName(), bang, line };
    } else {
      e = this.primary();
    }
    for (;;) {
      if (this.isOp(".") || (this.isOp("!") && this.peekTok().kind === "ident")) {
        const bang = this.cur.text === "!";
        this.p++;
        e = { k: "member", obj: e, name: this.memberName(), bang, line: this.cur.line };
        continue;
      }
      if (this.isOp("(")) {
        if (stmtHead && this.cur.spaceBefore && (e.k === "name" || e.k === "member")) break;
        if (noTrailingCall && this.closesAtEnd()) break;
        this.p++;
        const args = this.argList(false);
        this.expectOp(")");
        e = { k: "call", target: e, args, line };
        continue;
      }
      break;
    }
    return e;
  }

  /** True if the '(' at the cursor closes with ')' followed by end of the ReDim item. */
  private closesAtEnd(): boolean {
    let depth = 0;
    for (let i = this.p; i < this.t.length; i++) {
      const t = this.t[i];
      if (t.kind === "op" && t.text === "(") depth++;
      else if (t.kind === "op" && t.text === ")") {
        depth--;
        if (depth === 0) {
          const n = this.t[i + 1];
          return n.kind === "nl" || n.kind === "eof" || (n.kind === "op" && (n.text === "," || n.text === ":")) || (n.kind === "ident" && n.text.toLowerCase() === "as");
        }
      } else if (t.kind === "nl" || t.kind === "eof") return false;
    }
    return false;
  }

  private memberName(): string {
    const t = this.cur;
    if (t.kind !== "ident") this.err("Expected member name");
    this.p++;
    return t.text;
  }

  private primary(): Expr {
    const t = this.cur;
    const line = t.line;
    switch (t.kind) {
      case "number": this.p++; return { k: "num", v: t.value!, suffix: t.suffix };
      case "string": this.p++; return { k: "str", v: t.text };
      case "date": this.p++; return { k: "date", v: t.value! };
      case "op":
        if (t.text === "(") {
          this.p++;
          const e = this.expr();
          this.expectOp(")");
          return { k: "paren", e };
        }
        this.err("Expected expression");
      // falls through (err throws)
      case "ident": {
        if (!t.bracketed && !t.suffix) {
          const w = t.text.toLowerCase();
          switch (w) {
            case "true": this.p++; return { k: "bool", v: true };
            case "false": this.p++; return { k: "bool", v: false };
            case "nothing": this.p++; return { k: "nothing" };
            case "empty": this.p++; return { k: "empty" };
            case "null": this.p++; return { k: "null" };
            case "me": this.p++; return { k: "me" };
            case "new": { this.p++; return { k: "new", cls: this.typeRef().name }; }
            case "typeof": {
              this.p++;
              const e = this.postfix(false);
              this.expectKw("is");
              return { k: "typeof", e, cls: this.typeRef().name };
            }
          }
          if (RESERVED.has(w) || BLOCK_END.has(w)) this.err("Expected expression");
        }
        this.p++;
        // Excel shorthand: [A1], [Sheet1!A1:B2], [Total] evaluate on the host
        // (a bracketed name that is a plain identifier stays a name when declared).
        if (t.bracketed && (!/^[A-Za-z_][A-Za-z0-9_]*$/.test(t.text) || /^\$?[A-Za-z]{1,3}\$?\d+$/.test(t.text))) {
          return { k: "call", target: { k: "name", name: "Evaluate", line }, args: [{ e: { k: "str", v: t.text } }], line };
        }
        return { k: "name", name: t.text, line };
      }
      default:
        this.err("Expected expression");
    }
  }
}

export function parseModule(name: string, source: string): ModuleAst {
  return new Parser(source).parseModule(name);
}
