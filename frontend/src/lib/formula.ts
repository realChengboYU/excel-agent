import { parseRange } from "./a1";

export type CellValue = number | string | boolean | null | undefined;

export interface FormulaContext {
  getCell(a1: string): CellValue;
  getRange(a1: string): CellValue[];
  sheet: string;
  activeSheet: string;
}

/** A formula value, or a range's cells when a range is passed to a function. */
type Val = CellValue | CellValue[];

type Tok =
  | { t: "num"; v: number }
  | { t: "str"; v: string }
  | { t: "id"; v: string }
  | { t: "op"; v: string }
  | { t: "lp" }
  | { t: "rp" }
  | { t: "comma" }
  | { t: "colon" };

function tokenize(src: string): Tok[] {
  const out: Tok[] = [];
  let i = 0;
  const n = src.length;
  while (i < n) {
    const ch = src[i];
    if (ch === " " || ch === "\t") {
      i++;
      continue;
    }
    if (/[0-9.]/.test(ch)) {
      let j = i;
      while (j < n && /[0-9.]/.test(src[j])) j++;
      out.push({ t: "num", v: parseFloat(src.slice(i, j)) });
      i = j;
      continue;
    }
    if (ch === '"') {
      let j = i + 1;
      let s = "";
      while (j < n && src[j] !== '"') {
        s += src[j];
        j++;
      }
      out.push({ t: "str", v: s });
      i = j + 1;
      continue;
    }
    if (/[A-Za-z_]/.test(ch)) {
      let j = i;
      while (j < n && /[A-Za-z0-9_.]/.test(src[j])) j++;
      out.push({ t: "id", v: src.slice(i, j) });
      i = j;
      continue;
    }
    if (ch === "(") { out.push({ t: "lp" }); i++; continue; }
    if (ch === ")") { out.push({ t: "rp" }); i++; continue; }
    if (ch === ",") { out.push({ t: "comma" }); i++; continue; }
    if (ch === ":") { out.push({ t: "colon" }); i++; continue; }
    const two = src.slice(i, i + 2);
    if (["<=", ">=", "<>"].includes(two)) { out.push({ t: "op", v: two }); i += 2; continue; }
    if (["+", "-", "*", "/", "%", "^", "<", ">", "="].includes(ch)) { out.push({ t: "op", v: ch }); i++; continue; }
    return out;
  }
  return out;
}

function isNumber(v: CellValue): v is number {
  return typeof v === "number" && !Number.isNaN(v);
}

function isError(v: CellValue): v is string {
  return typeof v === "string" && v.startsWith("#");
}

function toNumber(v: CellValue): number | null {
  if (isNumber(v)) return v;
  if (typeof v === "string" && v !== "") {
    const n = Number(v);
    if (!Number.isNaN(n)) return n;
  }
  return null;
}

function truthy(v: CellValue): boolean {
  if (v == null) return false;
  if (typeof v === "number") return v !== 0 && !Number.isNaN(v);
  if (typeof v === "boolean") return v;
  return String(v).length > 0;
}

function valueToString(v: CellValue): string {
  if (v == null) return "";
  return String(v);
}

function evaluate(expr: string, ctx: FormulaContext, visited: Set<string>): CellValue {
  const toks = tokenize(expr);
  let pos = 0;

  function peek(): Tok | undefined { return toks[pos]; }
  function next(): Tok | undefined { return toks[pos++]; }
  function expect(t: Tok["t"]): Tok {
    const tok = next();
    if (!tok || tok.t !== t) throw new Error("parse");
    return tok;
  }

  function cmpExpr(): Val {
    const left = arith();
    const tok = peek();
    if (tok && tok.t === "op" && ["<", ">", "<=", ">=", "<>", "="].includes(tok.v)) {
      next();
      const right = arith();
      return compare(cellArg(left), cellArg(right), tok.v);
    }
    return left;
  }

  function cellArg(v: Val): CellValue {
    return Array.isArray(v) ? (v[0] ?? "") : v;
  }

  function compare(l: CellValue, r: CellValue, op: string): boolean {
    const ln = toNumber(l);
    const rn = toNumber(r);
    if (ln != null && rn != null) {
      switch (op) {
        case "<": return ln < rn;
        case ">": return ln > rn;
        case "<=": return ln <= rn;
        case ">=": return ln >= rn;
        case "<>": return ln !== rn;
        default: return ln === rn;
      }
    }
    const ls = valueToString(l);
    const rs = valueToString(r);
    switch (op) {
      case "<": return ls < rs;
      case ">": return ls > rs;
      case "<=": return ls <= rs;
      case ">=": return ls >= rs;
      case "<>": return ls !== rs;
      default: return ls === rs;
    }
  }

  function arith(): Val {
    let left = term();
    for (;;) {
      const tok = peek();
      if (tok && tok.t === "op" && (tok.v === "+" || tok.v === "-")) {
        next();
        const right = term();
        const l = cellArg(left);
        const r = cellArg(right);
        if (isError(l)) return l;
        if (isError(r)) return r;
        const ln = toNumber(l);
        const rn = toNumber(r);
        if (ln == null || rn == null) return "#VALUE!";
        left = tok.v === "+" ? ln + rn : ln - rn;
      } else break;
    }
    return left;
  }

  function term(): Val {
    let left = factor();
    for (;;) {
      const tok = peek();
      if (tok && tok.t === "op" && ["*", "/", "%"].includes(tok.v)) {
        next();
        const right = factor();
        const l = cellArg(left);
        const r = cellArg(right);
        if (isError(l)) return l;
        if (isError(r)) return r;
        const ln = toNumber(l);
        const rn = toNumber(r);
        if (ln == null || rn == null) return "#VALUE!";
        if (tok.v === "*") left = ln * rn;
        else if (tok.v === "/") left = rn === 0 ? "#DIV/0!" : ln / rn;
        else left = ln % rn;
      } else break;
    }
    return left;
  }

  function factor(): Val {
    const tok = peek();
    if (tok && tok.t === "op" && (tok.v === "-" || tok.v === "+")) {
      next();
      const v = cellArg(factor());
      const n = toNumber(v);
      if (n == null) return "#VALUE!";
      return tok.v === "-" ? -n : n;
    }
    return primary();
  }

  function primary(): Val {
    const tok = peek();
    if (!tok) return "#VALUE!";
    if (tok.t === "num") { next(); return tok.v; }
    if (tok.t === "str") { next(); return tok.v; }
    if (tok.t === "lp") {
      next();
      const v = cmpExpr();
      expect("rp");
      return v;
    }
    if (tok.t === "id") {
      next();
      const name = tok.v;
      const nxt = peek();
      if (nxt && nxt.t === "lp") return callFunc(name.toUpperCase(), visited);
      if (nxt && nxt.t === "colon") {
        next();
        const idTok = expect("id");
        const end = (idTok as { v: string }).v;
        return evalRange(name, end, ctx);
      }
      if (/^[A-Za-z]+[0-9]+$/.test(name)) return evalCell(name, ctx, visited);
      throw new Error("parse");
    }
    throw new Error("parse");
  }

  function evalCell(ref: string, c: FormulaContext, vis: Set<string>): CellValue {
    const key = ref.toUpperCase();
    if (vis.has(key)) return "#REF!";
    vis.add(key);
    let val = c.getCell(ref);
    if (typeof val === "string" && val.trim().startsWith("=")) {
      val = evaluate(val.trim().replace(/^=/, ""), c, vis);
    }
    vis.delete(key);
    return val;
  }

  function evalRange(start: string, end: string, c: FormulaContext): CellValue[] {
    const rng = `${start}:${end}`;
    if (!parseRange(rng)) return [];
    return c.getRange(rng);
  }

  function callFunc(fname: string, vis: Set<string>): CellValue {
    expect("lp");
    const args: Val[] = [];
    if (peek()?.t === "rp") {
      next();
    } else {
      for (;;) {
        args.push(cmpExpr());
        const t = peek();
        if (t && t.t === "comma") { next(); continue; }
        break;
      }
      expect("rp");
    }
    return applyFunc(fname, args);
  }

  function applyFunc(fname: string, args: Val[]): CellValue {
    switch (fname) {
      case "SUM": {
        return flattenNumeric(args).reduce((a, b) => a + b, 0);
      }
      case "AVERAGE": {
        const nums = flattenNumeric(args);
        return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : "#DIV/0!";
      }
      case "MIN": {
        const nums = flattenNumeric(args);
        return nums.length ? Math.min(...nums) : 0;
      }
      case "MAX": {
        const nums = flattenNumeric(args);
        return nums.length ? Math.max(...nums) : 0;
      }
      case "COUNT": {
        return flattenNumeric(args).length;
      }
      case "COUNTA": {
        let count = 0;
        for (const a of args) {
          if (Array.isArray(a)) {
            for (const v of a) if (v != null && valueToString(v) !== "") count++;
          } else if (a != null && valueToString(a) !== "") count++;
        }
        return count;
      }
      case "IF": {
        return truthy(cellArg(args[0])) ? cellArg(args[1]) : cellArg(args[2]);
      }
      case "CONCATENATE": {
        return args.map((a) => valueToString(cellArg(a))).join("");
      }
      case "ROUND": {
        const n = toNumber(cellArg(args[0]));
        const d = toNumber(cellArg(args[1])) ?? 0;
        if (n == null) return "#VALUE!";
        const m = Math.pow(10, d);
        return Math.round(n * m) / m;
      }
      case "ABS": {
        const n = toNumber(cellArg(args[0]));
        return n == null ? "#VALUE!" : Math.abs(n);
      }
      case "INT": {
        const n = toNumber(cellArg(args[0]));
        return n == null ? "#VALUE!" : Math.floor(n);
      }
      case "LEN": {
        return valueToString(cellArg(args[0])).length;
      }
      case "TRIM": {
        return valueToString(cellArg(args[0])).trim();
      }
      case "UPPER": {
        return valueToString(cellArg(args[0])).toUpperCase();
      }
      case "LOWER": {
        return valueToString(cellArg(args[0])).toLowerCase();
      }
      case "LEFT": {
        const s = valueToString(cellArg(args[0]));
        const n = toNumber(cellArg(args[1])) ?? 1;
        return s.slice(0, Math.max(0, n));
      }
      case "RIGHT": {
        const s = valueToString(cellArg(args[0]));
        const n = toNumber(cellArg(args[1])) ?? 1;
        return s.slice(Math.max(0, s.length - n));
      }
      default:
        return "#NAME?";
    }
  }

  function flattenNumeric(args: Val[]): number[] {
    const out: number[] = [];
    for (const a of args) {
      if (Array.isArray(a)) {
        for (const v of a) { const n = toNumber(v as CellValue); if (n != null) out.push(n); }
      } else {
        const n = toNumber(a);
        if (n != null) out.push(n);
      }
    }
    return out;
  }

  try {
    const raw = cmpExpr();
    if (Array.isArray(raw)) return raw[0] ?? "#VALUE!";
    if (peek()) return "#VALUE!";
    return raw;
  } catch {
    return "#VALUE!";
  }
}

export function computeFormula(expr: string, ctx: FormulaContext): CellValue {
  if (expr == null) return "";
  const trimmed = String(expr).trim();
  if (trimmed === "") return "";
  if (trimmed[0] === "=") {
    return evaluate(trimmed.slice(1), ctx, new Set());
  }
  return trimmed;
}
