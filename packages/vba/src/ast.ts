/** VBA syntax tree. */

export type Expr =
  | { k: "num"; v: number; suffix?: string }
  | { k: "str"; v: string }
  | { k: "date"; v: number }
  | { k: "bool"; v: boolean }
  | { k: "nothing" }
  | { k: "empty" }
  | { k: "null" }
  | { k: "me" }
  | { k: "name"; name: string; line: number }
  /** obj.name ; obj is undefined for a leading dot inside With */
  | { k: "member"; obj?: Expr; name: string; bang?: boolean; line: number }
  /** target(args) : call or index */
  | { k: "call"; target: Expr; args: Arg[]; line: number }
  | { k: "unary"; op: string; e: Expr }
  | { k: "bin"; op: string; l: Expr; r: Expr }
  | { k: "new"; cls: string }
  | { k: "typeof"; e: Expr; cls: string }
  /** (expr) : parenthesised, forces ByVal when passed as argument */
  | { k: "paren"; e: Expr };

export interface Arg {
  name?: string;
  /** undefined = omitted positional argument (e.g. `f(a, , c)`) */
  e?: Expr;
  byVal?: boolean;
}

export interface TypeRef {
  name: string; // "Variant", "Long", "String", ... or a class name
  isNew?: boolean;
  fixedLen?: number;
}

export interface DimBound {
  lo?: Expr;
  hi: Expr;
}

export interface VarDecl {
  name: string;
  type?: TypeRef;
  suffix?: string;
  /** undefined: scalar; []: dynamic array `x()`; else fixed bounds */
  bounds?: DimBound[];
  isArray?: boolean;
}

export interface Param {
  name: string;
  byVal: boolean;
  optional: boolean;
  paramArray: boolean;
  isArray: boolean;
  type?: TypeRef;
  suffix?: string;
  defaultValue?: Expr;
}

export type ProcKind = "sub" | "function" | "get" | "let" | "set";

export interface Proc {
  kind: ProcKind;
  name: string;
  isPrivate: boolean;
  isStatic: boolean;
  params: Param[];
  returnType?: TypeRef;
  suffix?: string;
  body: Stmt[];
  line: number;
}

export interface CaseClause {
  /** undefined = Case Else */
  tests?: CaseTest[];
  body: Stmt[];
}
export type CaseTest =
  | { k: "val"; e: Expr }
  | { k: "range"; lo: Expr; hi: Expr }
  | { k: "is"; op: string; e: Expr };

export type Stmt =
  | { k: "dim"; decls: VarDecl[]; isStatic?: boolean; line: number }
  | { k: "const"; items: { name: string; type?: TypeRef; e: Expr }[]; line: number }
  | { k: "redim"; preserve: boolean; items: { target: Expr; bounds: DimBound[]; type?: TypeRef }[]; line: number }
  | { k: "assign"; target: Expr; e: Expr; isSet: boolean; line: number }
  | { k: "call"; e: Expr; args?: Arg[]; line: number }
  | { k: "if"; branches: { cond: Expr; body: Stmt[] }[]; elseBody?: Stmt[]; line: number }
  | { k: "select"; e: Expr; cases: CaseClause[]; line: number }
  | { k: "for"; v: Expr; from: Expr; to: Expr; step?: Expr; body: Stmt[]; line: number }
  | { k: "foreach"; v: Expr; coll: Expr; body: Stmt[]; line: number }
  | { k: "do"; cond?: Expr; until: boolean; pre: boolean; body: Stmt[]; line: number }
  | { k: "with"; e: Expr; body: Stmt[]; line: number }
  | { k: "exit"; what: "sub" | "function" | "property" | "for" | "do"; line: number }
  | { k: "goto"; label: string; line: number }
  | { k: "label"; name: string; line: number }
  | { k: "onerror"; mode: "resumeNext" | "goto0" | "goto" | "gotoMinus1"; label?: string; line: number }
  | { k: "resume"; mode: "here" | "next" | "label"; label?: string; line: number }
  | { k: "erase"; targets: Expr[]; line: number }
  | { k: "end"; line: number }
  | { k: "stop"; line: number }
  | { k: "debugprint"; args: Expr[]; line: number }
  | { k: "mid"; target: Expr; start: Expr; len?: Expr; e: Expr; line: number }
  | { k: "raiseevent"; line: number }
  | { k: "nop"; line: number };

export interface UdtDef {
  name: string;
  fields: VarDecl[];
}

export interface ModuleAst {
  name: string;
  optionExplicit: boolean;
  optionBase: number;
  compareText: boolean;
  vars: (VarDecl & { isPublic: boolean; line: number })[];
  consts: { name: string; isPublic: boolean; e: Expr; type?: TypeRef }[];
  procs: Proc[];
  types: UdtDef[];
  enums: { name: string; isPublic: boolean; members: { name: string; e?: Expr }[] }[];
  declares: string[];
}
