/** VBA tokenizer. Keywords are recognised case-insensitively by the parser, not here. */

export type TokKind = "ident" | "number" | "string" | "date" | "op" | "nl" | "eof";

export interface Token {
  kind: TokKind;
  /** Identifier text (without type suffix), operator text, or raw string contents. */
  text: string;
  /** Numeric value for number tokens; OLE date serial for date tokens. */
  value?: number;
  /** Type-declaration suffix on identifiers / numbers: $ % & ! # @ ^ */
  suffix?: string;
  /** Whitespace directly before this token (matters for `Foo (x)` call statements). */
  spaceBefore: boolean;
  /** Identifier was written as [bracketed] (never a keyword). */
  bracketed?: boolean;
  line: number;
}

const OPS = ["<=", ">=", "<>", ":=", "=", "<", ">", "+", "-", "*", "/", "\\", "^", "&", "(", ")", ",", ".", "!", ":", ";", "#"];

export class VbaSyntaxError extends Error {
  constructor(message: string, readonly line: number) {
    super(`${message} (line ${line})`);
  }
}

function isIdentStart(c: string): boolean {
  return /[A-Za-z_\u00C0-\uFFFF]/.test(c);
}
function isIdentPart(c: string): boolean {
  return /[A-Za-z0-9_\u00C0-\uFFFF]/.test(c);
}

/** Parse the body of a #...# date literal into an OLE serial number. */
export function parseDateLiteral(s: string): number | undefined {
  s = s.trim();
  let y = 1899, mo = 12, d = 30, h = 0, mi = 0, se = 0;
  let datePart = s, timePart = "";
  const tm = /(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?$/i.exec(s);
  if (tm) {
    timePart = tm[0];
    datePart = s.slice(0, tm.index).trim();
    h = +tm[1]; mi = +tm[2]; se = tm[3] ? +tm[3] : 0;
    if (tm[4]) {
      const pm = tm[4].toUpperCase() === "PM";
      if (h === 12) h = pm ? 12 : 0;
      else if (pm) h += 12;
    }
  }
  if (datePart) {
    let m = /^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})$/.exec(datePart);
    if (m) { mo = +m[1]; d = +m[2]; y = +m[3]; if (y < 100) y += y < 30 ? 2000 : 1900; }
    else if ((m = /^(\d{4})[/-](\d{1,2})[/-](\d{1,2})$/.exec(datePart))) { y = +m[1]; mo = +m[2]; d = +m[3]; }
    else return undefined;
  } else if (!timePart) return undefined;
  const days = Date.UTC(y, mo - 1, d) / 86400000 + 25569;
  return (datePart ? days : 0) + (h * 3600 + mi * 60 + se) / 86400;
}

export function tokenize(src: string): Token[] {
  const toks: Token[] = [];
  let i = 0;
  let line = 1;
  let space = false;
  const n = src.length;
  const push = (t: Omit<Token, "spaceBefore" | "line">) => {
    toks.push({ ...t, spaceBefore: space, line });
    space = false;
  };
  const lastKind = () => (toks.length ? toks[toks.length - 1] : undefined);

  while (i < n) {
    const c = src[i];
    if (c === " " || c === "\t") { i++; space = true; continue; }
    // Line continuation: " _" followed by end of line.
    if (c === "_" && space) {
      let j = i + 1;
      while (j < n && (src[j] === " " || src[j] === "\t")) j++;
      if (j >= n || src[j] === "\r" || src[j] === "\n") {
        i = j;
        if (src[i] === "\r") i++;
        if (src[i] === "\n") i++;
        line++;
        space = true;
        continue;
      }
    }
    if (c === "\r" || c === "\n") {
      if (c === "\r" && src[i + 1] === "\n") i++;
      i++;
      const prev = lastKind();
      if (prev && prev.kind !== "nl") push({ kind: "nl", text: "\n" });
      line++;
      space = false;
      continue;
    }
    if (c === "'") { while (i < n && src[i] !== "\r" && src[i] !== "\n") i++; continue; }
    if (c === '"') {
      let s = "";
      i++;
      for (;;) {
        if (i >= n || src[i] === "\r" || src[i] === "\n") throw new VbaSyntaxError("Unterminated string", line);
        if (src[i] === '"') {
          if (src[i + 1] === '"') { s += '"'; i += 2; continue; }
          i++;
          break;
        }
        s += src[i++];
      }
      push({ kind: "string", text: s });
      continue;
    }
    if (c === "[") {
      const j = src.indexOf("]", i);
      if (j < 0) throw new VbaSyntaxError("Unterminated [identifier]", line);
      push({ kind: "ident", text: src.slice(i + 1, j), bracketed: true });
      i = j + 1;
      continue;
    }
    // Date literal #...#  (only where an operand can start)
    if (c === "#") {
      const j = src.indexOf("#", i + 1);
      const prev = lastKind();
      const operandPos = !prev || prev.kind === "nl" || (prev.kind === "op" && prev.text !== ")") ||
        (prev.kind === "ident" && /^(to|step|then|else|case|and|or|not|is|if|while|until)$/i.test(prev.text));
      if (j > 0 && operandPos) {
        const body = src.slice(i + 1, j);
        if (!/[\r\n]/.test(body)) {
          const v = parseDateLiteral(body);
          if (v !== undefined) { push({ kind: "date", text: body, value: v }); i = j + 1; continue; }
        }
      }
    }
    // Numbers
    if (/[0-9]/.test(c) || (c === "." && /[0-9]/.test(src[i + 1] ?? ""))) {
      const m = /^(\d*\.?\d*)(?:[eEdD][+-]?\d+)?/.exec(src.slice(i))!;
      let text = m[0];
      i += text.length;
      let suffix: string | undefined;
      if (/[%&!#@^]/.test(src[i] ?? "") && !isIdentPart(src[i + 1] ?? "")) suffix = src[i++];
      push({ kind: "number", text, value: parseFloat(text.replace(/[dD]/, "e")), suffix });
      continue;
    }
    if (c === "&" && /[hHoO]/.test(src[i + 1] ?? "")) {
      const hex = /[hH]/.test(src[i + 1]);
      const m = (hex ? /^[0-9A-Fa-f]+/ : /^[0-7]+/).exec(src.slice(i + 2));
      if (m) {
        i += 2 + m[0].length;
        let v = parseInt(m[0], hex ? 16 : 8);
        let suffix: string | undefined;
        if (src[i] === "&" || src[i] === "%") suffix = src[i++];
        // &H8000 is an Integer (-32768) unless it has the & suffix.
        if (suffix !== "&" && v <= 0xffff && v >= 0x8000) v -= 0x10000;
        else if (v <= 0xffffffff && v >= 0x80000000) v -= 0x100000000;
        push({ kind: "number", text: m[0], value: v, suffix });
        continue;
      }
    }
    if (isIdentStart(c)) {
      let j = i + 1;
      while (j < n && isIdentPart(src[j])) j++;
      const word = src.slice(i, j);
      if (/^rem$/i.test(word) && (j >= n || !isIdentPart(src[j]))) {
        while (j < n && src[j] !== "\r" && src[j] !== "\n") j++;
        i = j;
        continue;
      }
      let suffix: string | undefined;
      // Type suffix, but not "a!b" bang access or "x&y" concatenation without spaces? VBA treats x&y as x& y; keep it simple:
      if (/[$%@]/.test(src[j] ?? "")) suffix = src[j++];
      else if (/[&!#]/.test(src[j] ?? "") && !isIdentStart(src[j + 1] ?? "") && !/[0-9"(]/.test(src[j + 1] ?? "")) {
        // `x!` / `x#` / `x&` directly followed by space, operator or end.
        if (src[j] !== "&" || /[\s,)=]/.test(src[j + 1] ?? "")) suffix = src[j++];
      }
      push({ kind: "ident", text: word, suffix });
      i = j;
      continue;
    }
    const op = OPS.find((o) => src.startsWith(o, i));
    if (op) {
      push({ kind: "op", text: op });
      i += op.length;
      continue;
    }
    throw new VbaSyntaxError(`Unexpected character '${c}'`, line);
  }
  if (toks.length && toks[toks.length - 1].kind !== "nl") toks.push({ kind: "nl", text: "\n", spaceBefore: false, line });
  toks.push({ kind: "eof", text: "", spaceBefore: false, line });
  return toks;
}
