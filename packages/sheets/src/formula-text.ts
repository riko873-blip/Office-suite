/** Text-level formula helpers: moving relative references (shared formulas, fill, copy/paste). */
import { MAX_COLS, MAX_ROWS, colToLetters, lettersToCol } from "./address";

/**
 * Split a formula into string literals (kept verbatim) and the code between
 * them. Quoted sheet names ('My Sheet'!A1) count as code.
 */
function segments(f: string): { code: boolean; text: string }[] {
  const out: { code: boolean; text: string }[] = [];
  let i = 0, start = 0;
  while (i < f.length) {
    if (f[i] === '"') {
      if (i > start) out.push({ code: true, text: f.slice(start, i) });
      let j = i + 1;
      while (j < f.length) {
        if (f[j] === '"') { if (f[j + 1] === '"') { j += 2; continue; } break; }
        j++;
      }
      out.push({ code: false, text: f.slice(i, j + 1) });
      i = start = j + 1;
    } else if (f[i] === "'") {
      // quoted sheet name: skip to the closing quote
      let j = i + 1;
      while (j < f.length) {
        if (f[j] === "'") { if (f[j + 1] === "'") { j += 2; continue; } break; }
        j++;
      }
      i = j + 1;
    } else i++;
  }
  if (start < f.length) out.push({ code: true, text: f.slice(start) });
  return out;
}

// A1 refs, A:B column ranges and 1:2 row ranges. The lookbehind/lookahead keep
// function names (LOG10(), names (Tax2023) and table refs from matching.
const CELL = /(?<![A-Za-z0-9_.\]])(\$?)([A-Z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_(\[])/g;
const COLS = /(?<![A-Za-z0-9_.$\]])(\$?)([A-Z]{1,3}):(\$?)([A-Z]{1,3})(?![A-Za-z0-9_(])/g;
const ROWS = /(?<![A-Za-z0-9_.$\]])(\$?)(\d{1,7}):(\$?)(\d{1,7})(?![A-Za-z0-9_(])/g;

/**
 * Move the relative parts of every reference by (dr, dc), as Excel does when a
 * formula is copied. References pushed off the sheet become #REF!.
 */
export function shiftFormula(f: string, dr: number, dc: number): string {
  if (!dr && !dc) return f;
  const row = (abs: string, r: string) => {
    const n = abs ? Number(r) : Number(r) + dr;
    return n < 1 || n > MAX_ROWS ? null : `${abs}${n}`;
  };
  const col = (abs: string, c: string) => {
    const n = abs ? lettersToCol(c) : lettersToCol(c) + dc;
    return n < 1 || n > MAX_COLS ? null : `${abs}${colToLetters(n)}`;
  };
  return segments(f)
    .map((s) => {
      if (!s.code) return s.text;
      let t = s.text.replace(COLS, (m, a1: string, c1: string, a2: string, c2: string) => {
        if (lettersToCol(c1) > MAX_COLS || lettersToCol(c2) > MAX_COLS) return m;
        const x = col(a1, c1), y = col(a2, c2);
        return x && y ? `${x}:${y}` : "#REF!";
      });
      t = t.replace(ROWS, (_m, a1: string, r1: string, a2: string, r2: string) => {
        const x = row(a1, r1), y = row(a2, r2);
        return x && y ? `${x}:${y}` : "#REF!";
      });
      return t.replace(CELL, (m, ac: string, c: string, ar: string, r: string) => {
        if (lettersToCol(c) > MAX_COLS) return m;
        const x = col(ac, c), y = row(ar, r);
        return x && y ? `${x}${y}` : "#REF!";
      });
    })
    .join("");
}

// ---- file form vs. display form -----------------------------------------------------

/**
 * Functions newer than Excel 2007 are stored in files with a "_xlfn." prefix
 * (a few also "_xlws."), and spill references (A1#) as _xlfn.ANCHORARRAY(A1).
 */
const XLFN = new Set(
  ("ACOT ACOTH AGGREGATE ARABIC ARRAYTOTEXT BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV BITAND BITLSHIFT BITOR " +
    "BITRSHIFT BITXOR BYCOL BYROW CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST CHOOSECOLS " +
    "CHOOSEROWS COMBINA CONCAT CONFIDENCE.NORM CONFIDENCE.T COT COTH COVARIANCE.P COVARIANCE.S CSC CSCH DAYS DECIMAL DROP ERF.PRECISE " +
    "ERFC.PRECISE EXPAND EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST FIELDVALUE FILTERXML FLOOR.MATH FLOOR.PRECISE FORECAST.ETS " +
    "FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT FORECAST.LINEAR FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE " +
    "GAUSS GROUPBY HSTACK HYPGEOM.DIST IFNA IFS IMAGE IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN ISFORMULA ISOMITTED ISOWEEKNUM " +
    "LAMBDA LET LOGNORM.DIST LOGNORM.INV MAKEARRAY MAP MAXIFS MINIFS MODE.MULT MODE.SNGL MUNIT NEGBINOM.DIST NETWORKDAYS.INTL NORM.DIST " +
    "NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC PERCENTILE.INC PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI " +
    "PIVOTBY POISSON.DIST QUARTILE.EXC QUARTILE.INC RANDARRAY RANK.AVG RANK.EQ REDUCE REGEXEXTRACT REGEXREPLACE REGEXTEST RRI SCAN SEC SECH " +
    "SEQUENCE SHEET SHEETS SINGLE SKEW.P SORTBY STDEV.P STDEV.S SWITCH T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TAKE TEXTAFTER " +
    "TEXTBEFORE TEXTJOIN TEXTSPLIT TOCOL TOROW TRIMRANGE UNICHAR UNICODE UNIQUE VALUETOTEXT VAR.P VAR.S VSTACK WEBSERVICE WEIBULL.DIST " +
    "WORKDAY.INTL WRAPCOLS WRAPROWS XLOOKUP XMATCH XOR Z.TEST ENCODEURL").split(" "),
);
const XLWS = new Set(["FILTER", "SORT"]);

function mapCode(f: string, fn: (code: string) => string): string {
  return segments(f).map((s) => (s.code ? fn(s.text) : s.text)).join("");
}

/** Formula as stored in .xlsx -> as shown and edited. */
export function fromFileFormula(f: string): string {
  if (!/_xl|ANCHORARRAY/i.test(f)) return f;
  return mapCode(f, (t) =>
    t
      .replace(/_xlfn\.ANCHORARRAY\(([^()]+)\)/gi, "$1#")
      .replace(/_xlfn\._xlws\./gi, "")
      .replace(/_xlfn\./gi, "")
      .replace(/_xlpm\./gi, ""),
  );
}

/** Formula as shown -> as stored in .xlsx. */
export function toFileFormula(f: string): string {
  return mapCode(f, (t) =>
    t
      .replace(/((?:'[^']*'|[A-Za-z0-9_.]+)!)?(\$?[A-Z]{1,3}\$?\d{1,7})#/g, "_xlfn.ANCHORARRAY($1$2)")
      .replace(/(?<![A-Za-z0-9_.])([A-Z][A-Z0-9.]*)(?=\()/g, (m, name: string) =>
        XLWS.has(name) ? `_xlfn._xlws.${name}` : XLFN.has(name) ? `_xlfn.${name}` : m,
      ),
  );
}

/** Formula as shown -> what the calculation engine parses (spill refs as ANCHORARRAY). */
export function toEngineFormula(f: string): string {
  if (!f.includes("#")) return f;
  return mapCode(f, (t) => t.replace(/((?:'[^']*'|[A-Za-z0-9_.]+)!)?(\$?[A-Z]{1,3}\$?\d{1,7})#/g, "ANCHORARRAY($1$2)"));
}

/**
 * Rewrite references after rows/columns were inserted (count > 0) or deleted
 * (count < 0) at index `at` on sheet `changed`. `host` is the sheet the
 * formula lives on (unqualified references point there). References into a
 * deleted block become #REF! (single cells) or shrink (range ends).
 */
export function adjustFormulaForShift(f: string, host: string, changed: string, axis: "row" | "col", at: number, count: number): string {
  const same = (name: string | undefined) => (name ?? host).toLowerCase() === changed.toLowerCase();
  const delEnd = count < 0 ? at - count - 1 : 0;
  const move = (n: number, role: "single" | "start" | "end"): number | null => {
    if (count > 0) return n >= at ? n + count : n;
    if (n < at) return n;
    if (n > delEnd) return n + count;
    return role === "single" ? null : role === "start" ? at : at - 1;
  };
  return mapCode(f, (code) => {
    const re = /((?:'((?:[^']|'')+)'|([A-Za-z_][A-Za-z0-9_.]*))!)?(?<![A-Za-z0-9_.\]])(\$?)([A-Z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_(\[])(:(\$?)([A-Z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_(\[]))?/g;
    return code.replace(re, (m, q: string | undefined, qq: string | undefined, qn: string | undefined, ac1: string, c1: string, ar1: string, r1: string, rng: string | undefined, ac2: string, c2: string, ar2: string, r2: string) => {
      const sheet = qq !== undefined ? qq.replace(/''/g, "'") : qn;
      if (!same(sheet)) return m;
      const prefix = q ?? "";
      const fix = (c: string, r: string, role: "single" | "start" | "end") => {
        if (axis === "row") { const n = move(Number(r), role); return n === null ? null : { c, r: String(n) }; }
        const n = move(lettersToCol(c), role);
        return n === null ? null : { c: colToLetters(n), r };
      };
      if (!rng) {
        const a = fix(c1, r1, "single");
        return a ? `${prefix}${ac1}${a.c}${ar1}${a.r}` : "#REF!";
      }
      const a = fix(c1, r1, "start"), b = fix(c2, r2, "end");
      if (!a || !b) return "#REF!";
      const lo = axis === "row" ? Number(a.r) : lettersToCol(a.c), hi = axis === "row" ? Number(b.r) : lettersToCol(b.c);
      if (hi < lo) return "#REF!";
      return `${prefix}${ac1}${a.c}${ar1}${a.r}:${ac2}${b.c}${ar2}${b.r}`;
    });
  });
}
