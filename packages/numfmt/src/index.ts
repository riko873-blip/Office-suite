/**
 * Number-format engine shared by spreadsheet cell display (Excel NumberFormat)
 * and VBA's Format() function. Both use the same pattern language:
 * sections separated by ';', digit placeholders 0 # ?, date/time codes, literals.
 */

export type FmtMode = "excel" | "vba";

export interface FormatResult {
  text: string;
  color?: string;
}

const DAY_NAMES = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
const MONTH_NAMES = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];

/** Excel built-in numFmtId -> format code (en-US). */
export const BUILTIN_FORMATS: Record<number, string> = {
  0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00",
  5: '"$"#,##0_);("$"#,##0)', 6: '"$"#,##0_);[Red]("$"#,##0)', 7: '"$"#,##0.00_);("$"#,##0.00)', 8: '"$"#,##0.00_);[Red]("$"#,##0.00)',
  9: "0%", 10: "0.00%", 11: "0.00E+00", 12: "# ?/?", 13: "# ??/??",
  14: "m/d/yyyy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 18: "h:mm AM/PM", 19: "h:mm:ss AM/PM",
  20: "h:mm", 21: "h:mm:ss", 22: "m/d/yyyy h:mm",
  37: "#,##0_);(#,##0)", 38: "#,##0_);[Red](#,##0)", 39: "#,##0.00_);(#,##0.00)", 40: "#,##0.00_);[Red](#,##0.00)",
  45: "mm:ss", 46: "[h]:mm:ss", 47: "mm:ss.0", 48: "##0.0E+0", 49: "@",
};

/** VBA named formats. */
const VBA_NAMED: Record<string, string> = {
  "general number": "", currency: '"$"#,##0.00;("$"#,##0.00)', fixed: "0.00", standard: "#,##0.00",
  percent: "0.00%", scientific: "0.00E+00",
  "general date": "\u0000GD", "long date": "dddd, mmmm d, yyyy", "medium date": "dd-mmm-yy", "short date": "m/d/yyyy",
  "long time": "h:mm:ss AM/PM", "medium time": "hh:mm AM/PM", "short time": "hh:mm",
};

// ---- date parts -------------------------------------------------------------

export interface DateParts { y: number; m: number; d: number; h: number; mi: number; s: number; ms: number; dow: number }

/** Split an OLE/Excel serial (1900 system, with Excel's fake 1900-02-29 when mode is excel). */
export function serialToParts(serial: number, mode: FmtMode = "vba"): DateParts {
  let days = Math.floor(serial);
  let frac = serial - days;
  // Round to milliseconds to avoid 0.9999999 artefacts.
  let msTotal = Math.round(frac * 86400000);
  if (msTotal >= 86400000) { days += 1; msTotal = 0; }
  if (mode === "excel" && days === 60) {
    return { y: 1900, m: 2, d: 29, h: Math.floor(msTotal / 3600000), mi: Math.floor(msTotal / 60000) % 60, s: Math.floor(msTotal / 1000) % 60, ms: msTotal % 1000, dow: 4 };
  }
  if (mode === "excel" && days < 60) days += 1; // Excel serials before Mar 1900 are off by one
  if (mode === "excel" && days === 1 && serial < 1) days = 1; // serial 0 => 1900-01-00 approximated
  const dt = new Date((days - 25569) * 86400000);
  return {
    y: dt.getUTCFullYear(), m: dt.getUTCMonth() + 1, d: dt.getUTCDate(),
    h: Math.floor(msTotal / 3600000), mi: Math.floor(msTotal / 60000) % 60, s: Math.floor(msTotal / 1000) % 60, ms: msTotal % 1000,
    dow: dt.getUTCDay(),
  };
}

// ---- tokenizing a section ---------------------------------------------------

type Tok =
  | { t: "lit"; s: string }
  | { t: "digit"; c: "0" | "#" | "?" }
  | { t: "dot" }
  | { t: "comma" }
  | { t: "pct" }
  | { t: "exp"; sign: "+" | "-"; lower: boolean }
  | { t: "date"; s: string } // y, m, d, h, s, ampm, etc.
  | { t: "elapsed"; unit: "h" | "m" | "s"; n: number }
  | { t: "text" } // @
  | { t: "frac" }; // '/' in fraction formats

interface Section {
  toks: Tok[];
  color?: string;
  cond?: { op: string; v: number };
  isDate: boolean;
  isText: boolean;
  hasDigits: boolean;
}

const COLORS = ["black", "blue", "cyan", "green", "magenta", "red", "white", "yellow"];

function splitSections(fmt: string): string[] {
  const out: string[] = [];
  let cur = "";
  let q = false;
  for (let i = 0; i < fmt.length; i++) {
    const c = fmt[i];
    if (c === '"') q = !q;
    if (!q && c === "\\" && i + 1 < fmt.length) { cur += c + fmt[++i]; continue; }
    if (!q && c === ";") { out.push(cur); cur = ""; continue; }
    cur += c;
  }
  out.push(cur);
  return out;
}

function tokenizeSection(src: string, mode: FmtMode): Section {
  const toks: Tok[] = [];
  const sec: Section = { toks, isDate: false, isText: false, hasDigits: false };
  let i = 0;
  const lit = (s: string) => {
    const last = toks[toks.length - 1];
    if (last && last.t === "lit") last.s += s; else toks.push({ t: "lit", s });
  };
  while (i < src.length) {
    const c = src[i];
    const lc = c.toLowerCase();
    if (c === '"') {
      const j = src.indexOf('"', i + 1);
      lit(src.slice(i + 1, j < 0 ? src.length : j));
      i = j < 0 ? src.length : j + 1;
      continue;
    }
    if (c === "\\") { lit(src[i + 1] ?? ""); i += 2; continue; }
    if (c === "_") { lit(" "); i += 2; continue; } // pad with width of next char
    if (c === "*") { i += 2; continue; } // fill: not applicable to plain text output
    if (c === "[") {
      const j = src.indexOf("]", i);
      const body = src.slice(i + 1, j < 0 ? src.length : j);
      i = j < 0 ? src.length : j + 1;
      const lb = body.toLowerCase();
      if (COLORS.includes(lb)) { sec.color = lb; continue; }
      if (/^color\s*\d+$/.test(lb)) { sec.color = lb; continue; }
      const cm = /^(<=|>=|<>|<|>|=)\s*(-?[\d.]+)$/.exec(body);
      if (cm) { sec.cond = { op: cm[1], v: parseFloat(cm[2]) }; continue; }
      const em = /^(h+|m+|s+)$/i.exec(body);
      if (em) { toks.push({ t: "elapsed", unit: em[1][0].toLowerCase() as "h", n: em[1].length }); sec.isDate = true; continue; }
      if (body.startsWith("$")) {
        const sym = body.slice(1).split("-")[0];
        if (sym) lit(sym);
        continue;
      }
      continue; // other locale/calendar tags ignored
    }
    if (c === "0" || c === "#" || c === "?") { toks.push({ t: "digit", c }); sec.hasDigits = true; i++; continue; }
    if (c === ".") {
      // ".0" after seconds = fractional seconds
      const prev = toks[toks.length - 1];
      if (prev && (prev.t === "date" && prev.s[0] === "s" || prev.t === "elapsed" && prev.unit === "s") && src[i + 1] === "0") {
        let n = 0;
        while (src[i + 1 + n] === "0") n++;
        toks.push({ t: "date", s: "." + "0".repeat(n) });
        i += 1 + n;
        continue;
      }
      toks.push({ t: "dot" }); i++; continue;
    }
    if (c === ",") { toks.push({ t: "comma" }); i++; continue; }
    if (c === "%") { toks.push({ t: "pct" }); i++; continue; }
    if (c === "@") { toks.push({ t: "text" }); sec.isText = true; i++; continue; }
    if ((c === "E" || c === "e") && (src[i + 1] === "+" || src[i + 1] === "-")) {
      toks.push({ t: "exp", sign: src[i + 1] as "+", lower: c === "e" }); i += 2; continue;
    }
    if (/^(am\/pm)/i.test(src.slice(i, i + 5))) { toks.push({ t: "date", s: src.slice(i, i + 5) }); sec.isDate = true; i += 5; continue; }
    if (/^(a\/p)/i.test(src.slice(i, i + 3))) { toks.push({ t: "date", s: src.slice(i, i + 3) }); sec.isDate = true; i += 3; continue; }
    if (mode === "vba" && /^ampm/i.test(src.slice(i, i + 4))) { toks.push({ t: "date", s: "AM/PM" }); sec.isDate = true; i += 4; continue; }
    if ("ymdhsnwqg".includes(lc) && !(lc === "e" ) && !(mode === "excel" && "nwq".includes(lc))) {
      let j = i;
      while (j < src.length && src[j].toLowerCase() === lc) j++;
      toks.push({ t: "date", s: src.slice(i, j).toLowerCase() });
      sec.isDate = true;
      i = j;
      continue;
    }
    if (c === "/" && sec.hasDigits && !sec.isDate) { toks.push({ t: "frac" }); i++; continue; }
    lit(c);
    i++;
  }
  return sec;
}

// ---- number rendering -------------------------------------------------------

function addThousands(intStr: string): string {
  return intStr.replace(/\B(?=(\d{3})+(?!\d))/g, ",");
}

/** Round half away from zero to `dp` decimals, returning a fixed string. */
function toFixedRound(n: number, dp: number): string {
  // Work around binary representation (1.005 -> 1.01 like Excel).
  const s = Number(Math.abs(n).toPrecision(15));
  const f = 10 ** dp;
  let r = Math.round(s * f + 1e-9) / f;
  if (dp > 15) r = s;
  return r.toFixed(dp);
}

function renderNumber(sec: Section, n: number, mode: FmtMode, forceNoSign: boolean): string {
  const toks = sec.toks;
  let pct = 0;
  for (const t of toks) if (t.t === "pct") pct++;
  let v = Math.abs(n) * 100 ** pct;

  // Locate structure
  const dotIdx = toks.findIndex((t) => t.t === "dot");
  const expIdx = toks.findIndex((t) => t.t === "exp");
  const fracIdx = toks.findIndex((t) => t.t === "frac");
  const lastDigitIdx = (() => { for (let k = (expIdx >= 0 ? expIdx : toks.length) - 1; k >= 0; k--) if (toks[k].t === "digit") return k; return -1; })();
  const firstDigitIdx = toks.findIndex((t) => t.t === "digit");

  // Scaling commas: commas immediately after the last digit placeholder (before dot or at end of number part)
  let thousands = false;
  let scale = 0;
  const intEnd = dotIdx >= 0 ? dotIdx : expIdx >= 0 ? expIdx : lastDigitIdx + 1;
  for (let k = firstDigitIdx; k >= 0 && k < intEnd; k++) {
    if (toks[k].t === "comma") {
      // comma followed by a digit placeholder before intEnd => thousands separator
      let followedByDigit = false;
      for (let q = k + 1; q < intEnd; q++) { if (toks[q].t === "digit") { followedByDigit = true; break; } }
      if (followedByDigit) thousands = true; else scale++;
    }
  }
  // commas right after the decimal digits also scale (e.g. 0.0,,)
  for (let k = lastDigitIdx + 1; k < toks.length && toks[k].t === "comma"; k++) scale++;
  v = v / 1000 ** scale;

  if (fracIdx >= 0) return renderFraction(sec, v, n < 0 && !forceNoSign);

  const intPh = toks.slice(0, intEnd).filter((t) => t.t === "digit") as { t: "digit"; c: string }[];
  const decPh = dotIdx >= 0 ? (toks.slice(dotIdx + 1, expIdx >= 0 ? expIdx : toks.length).filter((t) => t.t === "digit") as { t: "digit"; c: string }[]) : [];

  let expStr = "";
  if (expIdx >= 0) {
    const expTok = toks[expIdx] as { t: "exp"; sign: string; lower: boolean };
    const expPh = toks.slice(expIdx + 1).filter((t) => t.t === "digit").length;
    let e = 0;
    if (v !== 0) {
      e = Math.floor(Math.log10(v));
      // Engineering-style grouping when integer placeholders > 1 and contain '#'
      if (intPh.length > 1 && intPh.some((p) => p.c === "#")) e = Math.floor(e / intPh.length) * intPh.length;
      else e = e - (Math.max(1, intPh.length) - 1);
      v = v / 10 ** e;
      if (Number(toFixedRound(v, decPh.length)) >= 10 ** Math.max(1, intPh.length)) { v /= 10; e += 1; }
    }
    const es = String(Math.abs(e)).padStart(expPh, "0");
    expStr = (expTok.lower ? "e" : "E") + (e < 0 ? "-" : expTok.sign === "+" ? "+" : "") + es;
  }

  const fixed = toFixedRound(v, decPh.length);
  let [intDigits, decDigits = ""] = fixed.split(".");
  if (intDigits === "0") intDigits = "";

  // Decimal part: trim trailing zeros for '#' / '?' placeholders
  let decOut = "";
  {
    const arr = decDigits.split("");
    let end = arr.length;
    while (end > 0 && arr[end - 1] === "0" && decPh[end - 1].c !== "0") end--;
    for (let k = 0; k < decPh.length; k++) {
      if (k < end) decOut += arr[k];
      else if (decPh[k].c === "?") decOut += " ";
    }
  }

  // Integer part: pad with zeros for '0' placeholders
  const minInt = intPh.length - intPh.findIndex((p) => p.c === "0" || p.c === "?");
  let intOut = intDigits;
  if (intPh.length && intPh.findIndex((p) => p.c === "0") >= 0) {
    const zeroFrom = intPh.findIndex((p) => p.c === "0");
    const need = intPh.length - zeroFrom;
    intOut = intOut.padStart(need, "0");
  } else if (intPh.some((p) => p.c === "?") && minInt > 0) {
    intOut = intOut.padStart(minInt, " ");
  }
  if (thousands) intOut = addThousands(intOut);

  // Now assemble by walking tokens: literals keep their positions relative to digits.
  let out = "";
  let intEmitted = false;
  let decEmitted = false;
  let expEmitted = false;
  for (let k = 0; k < toks.length; k++) {
    const t = toks[k];
    if (k < intEnd || (dotIdx < 0 && expIdx < 0 && k <= lastDigitIdx)) {
      if (t.t === "digit") {
        if (!intEmitted) {
          // Emit all integer digits beyond placeholders at the first placeholder... but literals between
          // placeholders (e.g. 000-0000) need positional fill.
          const hasInnerLits = toks.slice(firstDigitIdx, intEnd).some((x) => x.t === "lit");
          if (hasInnerLits && !thousands) { out += positional(toks.slice(firstDigitIdx, intEnd), intDigits); intEmitted = true; k = intEnd - 1; continue; }
          out += intOut;
          intEmitted = true;
        }
        continue;
      }
      if (t.t === "comma") continue;
      if (t.t === "lit") { out += t.s; continue; }
      if (t.t === "pct") { out += "%"; continue; }
      continue;
    }
    if (t.t === "dot") { out += "."; continue; }
    if (t.t === "digit") {
      if (expEmitted) continue;
      if (dotIdx >= 0 && k > dotIdx && (expIdx < 0 || k < expIdx)) {
        if (!decEmitted) { out += decOut; decEmitted = true; }
        continue;
      }
      continue;
    }
    if (t.t === "exp") { out += expStr; expEmitted = true; continue; }
    if (t.t === "lit") { out += t.s; continue; }
    if (t.t === "pct") { out += "%"; continue; }
    if (t.t === "comma") continue;
    if (t.t === "text") continue;
  }
  return out;
}

/** Fill digits right-to-left into placeholders interleaved with literals (e.g. phone numbers). */
function positional(toks: Tok[], digits: string): string {
  const out: string[] = [];
  let di = digits.length - 1;
  const phCount = toks.filter((t) => t.t === "digit").length;
  let phSeen = 0;
  for (let k = toks.length - 1; k >= 0; k--) {
    const t = toks[k];
    if (t.t === "digit") {
      phSeen++;
      if (phSeen === phCount) {
        // leftmost placeholder takes all remaining digits
        out.push(di >= 0 ? digits.slice(0, di + 1) : t.c === "0" ? "0" : t.c === "?" ? " " : "");
        di = -1;
      } else {
        out.push(di >= 0 ? digits[di--] : t.c === "0" ? "0" : t.c === "?" ? " " : "");
      }
    } else if (t.t === "lit") out.push(t.s);
  }
  return out.reverse().join("");
}

function renderFraction(sec: Section, v: number, neg: boolean): string {
  const toks = sec.toks;
  const fracIdx = toks.findIndex((t) => t.t === "frac");
  const before = toks.slice(0, fracIdx);
  const after = toks.slice(fracIdx + 1);
  const denPh = after.filter((t) => t.t === "digit").length;
  const fixedDen = (() => {
    const lits = after.filter((t) => t.t === "lit").map((t) => (t as { s: string }).s).join("");
    const m = /^\d+/.exec(lits);
    return m ? parseInt(m[0], 10) : 0;
  })();
  // Whole-number part exists if there's a literal space separating placeholder groups
  let numStart = before.length;
  for (let k = before.length - 1; k >= 0; k--) { if (before[k].t === "digit") numStart = k; else break; }
  const hasWhole = before.slice(0, numStart).some((t) => t.t === "digit");
  let whole = hasWhole ? Math.floor(v) : 0;
  let rem = v - whole;
  let num = 0, den = 1;
  if (fixedDen) { den = fixedDen; num = Math.round(rem * den); }
  else {
    const maxDen = 10 ** Math.max(1, denPh) - 1;
    let best = { n: 0, d: 1, err: Math.abs(rem) };
    for (let d = 1; d <= maxDen; d++) {
      const n = Math.round(rem * d);
      const err = Math.abs(rem - n / d);
      if (err < best.err - 1e-12) best = { n, d, err };
    }
    num = best.n; den = best.d;
  }
  if (num === den && hasWhole) { whole += 1; num = 0; }
  const numW = before.slice(numStart).filter((t) => t.t === "digit").length;
  let s = (neg ? "-" : "");
  if (hasWhole) s += (whole || num === 0 ? String(whole) : "") + " ";
  if (num === 0 && hasWhole) s += " ".repeat(numW + 1 + Math.max(denPh, String(den).length));
  else s += String(num).padStart(numW, " ") + "/" + (fixedDen ? String(den) : String(den).padEnd(denPh, " "));
  return s.trimEnd() === "" ? "0" : s.replace(/\s+$/, (m) => m);
}

// ---- dates ------------------------------------------------------------------

function renderDate(sec: Section, serial: number, mode: FmtMode): string {
  const p = serialToParts(serial, mode);
  const toks = sec.toks;
  const hasAmPm = toks.some((t) => t.t === "date" && /^(am\/pm|a\/p)$/i.test(t.s));
  // Decide whether each 'm' token means minutes.
  const isMinute: boolean[] = toks.map(() => false);
  for (let k = 0; k < toks.length; k++) {
    const t = toks[k];
    if (t.t !== "date" || t.s[0] !== "m" || t.s.length > 2) continue;
    // previous date token is h, or next date token is s => minutes
    let prev: Tok | undefined, next: Tok | undefined;
    for (let q = k - 1; q >= 0; q--) if (toks[q].t === "date" || toks[q].t === "elapsed") { prev = toks[q]; break; }
    for (let q = k + 1; q < toks.length; q++) if (toks[q].t === "date" || toks[q].t === "elapsed") { next = toks[q]; break; }
    const pd = prev as { t: string; s?: string; unit?: string } | undefined;
    const nd = next as { t: string; s?: string; unit?: string } | undefined;
    if ((pd && (pd.s?.[0] === "h" || pd.unit === "h")) || (nd && (nd.s?.[0] === "s" || nd.unit === "s"))) isMinute[k] = true;
  }
  // Rounding of seconds when no fractional-second token
  const hasFracSec = toks.some((t) => t.t === "date" && t.s.startsWith("."));
  let { h, mi, s } = p;
  if (!hasFracSec && p.ms >= 500) {
    s += 1;
    if (s === 60) { s = 0; mi += 1; if (mi === 60) { mi = 0; h += 1; } }
  }
  const totalSec = serial * 86400;
  let out = "";
  for (let k = 0; k < toks.length; k++) {
    const t = toks[k];
    if (t.t === "lit") { out += t.s; continue; }
    if (t.t === "elapsed") {
      let v = t.unit === "h" ? Math.floor(totalSec / 3600 + 1e-9) : t.unit === "m" ? Math.floor(totalSec / 60 + 1e-9) : Math.round(totalSec);
      out += String(v).padStart(t.n, "0");
      continue;
    }
    if (t.t === "text") continue;
    if (t.t === "digit") { out += t.c === "0" ? "0" : ""; continue; }
    if (t.t === "dot") { out += "."; continue; }
    if (t.t === "comma") { out += ","; continue; }
    if (t.t === "pct") { out += "%"; continue; }
    if (t.t !== "date") continue;
    const c = t.s;
    switch (c[0].toLowerCase()) {
      case "y":
        out += c.length <= 2 ? String(p.y % 100).padStart(2, "0") : String(p.y);
        break;
      case "m":
        if (isMinute[k]) out += c.length === 1 ? String(mi) : String(mi).padStart(2, "0");
        else if (c.length === 1) out += String(p.m);
        else if (c.length === 2) out += String(p.m).padStart(2, "0");
        else if (c.length === 3) out += MONTH_NAMES[p.m - 1].slice(0, 3);
        else if (c.length === 5) out += MONTH_NAMES[p.m - 1][0];
        else out += MONTH_NAMES[p.m - 1];
        break;
      case "n":
        out += c.length === 1 ? String(mi) : String(mi).padStart(2, "0");
        break;
      case "d":
        if (c.length === 1) out += String(p.d);
        else if (c.length === 2) out += String(p.d).padStart(2, "0");
        else if (c.length === 3) out += DAY_NAMES[p.dow].slice(0, 3);
        else if (c.length === 4) out += DAY_NAMES[p.dow];
        else if (c.length === 5) out += `${p.m}/${p.d}/${p.y}`; // VBA ddddd = short date
        else out += `${DAY_NAMES[p.dow]}, ${MONTH_NAMES[p.m - 1]} ${p.d}, ${p.y}`; // dddddd = long date
        break;
      case "h": {
        let hh = h;
        if (hasAmPm) { hh = h % 12; if (hh === 0) hh = 12; }
        out += c.length === 1 ? String(hh) : String(hh).padStart(2, "0");
        break;
      }
      case "s":
        out += c.length === 1 ? String(s) : String(s).padStart(2, "0");
        break;
      case ".": {
        const n = c.length - 1;
        out += "." + String(Math.round(p.ms / 10 ** (3 - n))).padStart(n, "0").slice(0, n);
        break;
      }
      case "w":
        if (c.length === 1) out += String(p.dow + 1);
        else {
          const jan1 = Date.UTC(p.y, 0, 1);
          const doy = Math.floor((Date.UTC(p.y, p.m - 1, p.d) - jan1) / 86400000);
          const jan1dow = new Date(jan1).getUTCDay();
          out += String(Math.floor((doy + jan1dow) / 7) + 1);
        }
        break;
      case "q": out += String(Math.floor((p.m - 1) / 3) + 1); break;
      case "a": {
        const am = h < 12;
        if (/^am\/pm$/i.test(c)) out += am ? "AM" : "PM";
        else if (c === "a/p") out += am ? "a" : "p";
        else out += am ? "A" : "P";
        break;
      }
      case "g": break; // era: not applicable
    }
  }
  return out;
}

// ---- text ------------------------------------------------------------------

function renderText(sec: Section, s: string): string {
  let out = "";
  for (const t of sec.toks) {
    if (t.t === "lit") out += t.s;
    else if (t.t === "text") out += s;
  }
  return out;
}

// ---- general ---------------------------------------------------------------

/** Excel "General" display for numbers (up to ~11 characters). */
export function formatGeneral(n: number): string {
  if (n === 0) return "0";
  const a = Math.abs(n);
  if (a >= 1e11 || a < 1e-9) {
    let s = n.toExponential(5).replace(/\.?0+e/, "e");
    const [m, e] = s.split("e");
    const ev = parseInt(e, 10);
    return `${m}E${ev < 0 ? "-" : "+"}${String(Math.abs(ev)).padStart(2, "0")}`;
  }
  const intLen = Math.max(1, Math.floor(Math.log10(a)) + 1);
  const dp = Math.max(0, 10 - intLen - (n < 0 ? 0 : 0));
  let s = Number(n.toFixed(Math.min(dp, 15))).toString();
  if (/e/.test(s)) s = n.toFixed(Math.min(dp, 15)).replace(/\.?0+$/, "");
  return s;
}

const cache = new Map<string, Section[]>();
function sections(fmt: string, mode: FmtMode): Section[] {
  const key = mode + "\u0000" + fmt;
  let s = cache.get(key);
  if (!s) {
    s = splitSections(fmt).map((x) => tokenizeSection(x, mode));
    if (cache.size > 2000) cache.clear();
    cache.set(key, s);
  }
  return s;
}

function condMatch(c: { op: string; v: number }, n: number): boolean {
  switch (c.op) {
    case "<": return n < c.v;
    case "<=": return n <= c.v;
    case ">": return n > c.v;
    case ">=": return n >= c.v;
    case "=": return n === c.v;
    case "<>": return n !== c.v;
  }
  return false;
}

/** True if a format code displays dates/times (used to decide cell value types on load). */
export function isDateFormat(fmt: string): boolean {
  if (!fmt || /^general$/i.test(fmt)) return false;
  const s = sections(fmt, "excel")[0];
  return s.isDate;
}

export interface FormatOptions {
  mode?: FmtMode;
  /** The value is a date (serial number). Needed for "General" and VBA named date formats. */
  isDate?: boolean;
  /** Render "General" for VBA Format with an empty pattern (CStr-like). */
  generalText?: (n: number) => string;
}

/**
 * Format a value with a number-format code.
 * value: number (or date serial), string, or boolean.
 */
export function formatValue(value: number | string | boolean, fmt: string, opts: FormatOptions = {}): FormatResult {
  const mode = opts.mode ?? "excel";
  let f = fmt ?? "";
  if (mode === "vba") {
    const named = VBA_NAMED[f.toLowerCase()];
    if (named !== undefined) {
      if (named === "\u0000GD") f = "";
      else f = named;
    } else if (/^(yes\/no|true\/false|on\/off)$/i.test(f) && typeof value !== "string") {
      const n = typeof value === "boolean" ? (value ? 1 : 0) : value;
      const [a, b] = f.split("/");
      return { text: n !== 0 ? a : b };
    }
  }
  if (typeof value === "boolean") {
    if (mode === "excel") return { text: value ? "TRUE" : "FALSE" };
    value = value ? -1 : 0;
  }
  if (f === "" || /^general$/i.test(f)) {
    if (typeof value === "string") return { text: value };
    if (opts.generalText) return { text: opts.generalText(value) };
    return { text: formatGeneral(value) };
  }
  const secs = sections(f, mode);
  if (typeof value === "string") {
    const ts = secs.length >= 4 ? secs[3] : secs.find((s) => s.isText);
    if (!ts) return { text: value };
    return { text: renderText(ts, value), color: ts.color };
  }
  const n = value;
  let sec: Section;
  let noSign = false;
  if (secs.some((s) => s.cond)) {
    // Conditional sections: [cond1];[cond2];else
    const s0 = secs[0], s1 = secs[1];
    if (s0.cond && condMatch(s0.cond, n)) sec = s0;
    else if (s1 && s1.cond && condMatch(s1.cond, n)) sec = s1;
    else if (s1 && !s1.cond) sec = s1;
    else sec = secs[2] ?? s1 ?? s0;
    noSign = !!(sec.cond && sec.cond.v <= 0 && n < 0 && (sec.cond.op === "<" || sec.cond.op === "<="));
  } else if (n > 0 || (n === 0 && secs.length < 3)) sec = secs[0];
  else if (n < 0) {
    if (secs.length >= 2 && (secs[1].toks.length || mode === "excel")) { sec = secs[1]; noSign = true; }
    else sec = secs[0];
  } else sec = secs[2];
  if (sec.isText && !sec.hasDigits && !sec.isDate) {
    // Number shown through a text-only section (e.g. "@"): show as General.
    return { text: mode === "vba" && opts.generalText ? opts.generalText(n) : formatGeneral(n), color: sec.color };
  }
  if (sec.isDate) {
    if (n < 0 && mode === "excel") return { text: "#".repeat(10), color: sec.color };
    return { text: renderDate(sec, n, mode), color: sec.color };
  }
  if (!sec.hasDigits) {
    // Literal-only section, e.g. "-" for zero.
    const lit = sec.toks.map((t) => (t.t === "lit" ? t.s : t.t === "pct" ? "%" : "")).join("");
    return { text: (n < 0 && !noSign ? "-" : "") + lit, color: sec.color };
  }
  let text = renderNumber(sec, n, mode, noSign);
  // Minus sign: only if value is negative, not handled by a dedicated section, and doesn't round to zero.
  if (n < 0 && !noSign && /[1-9]/.test(text)) text = "-" + text;
  return { text, color: sec.color };
}
