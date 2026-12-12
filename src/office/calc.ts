/**
 * A small Excel formula evaluator for the in-memory workbook. It covers what this add-in writes:
 * the transpiler's output (`+ - * / ^ &`, comparisons, IF, AND, OR, NOT, MOD, SUM, AVERAGE, MIN,
 * MAX, ROUND, ROUNDDOWN, ROUNDUP, ABS, POWER, PMT), the totals row's SUBTOTAL(109 | 101, range), and
 * sheet-qualified references such as `'OpenUI 1'!E4`. Errors come back as Excel shows them,
 * `#DIV/0!` and friends. Anything it does not know returns `undefined`, so the caller keeps the
 * value that was written.
 */

export type CellValue = string | number | boolean | null;

export interface CalcSheet {
  /** The stored value of a cell, or null when it is blank. */
  value(row: number, col: number): CellValue;
}

export interface CalcBook {
  /** A sheet by name, or null when there is none. */
  sheet(name: string): CalcSheet | null;
}

class FormulaError {
  constructor(readonly code: string) {}
}

const DIV0 = new FormulaError("#DIV/0!");
const VALUE = new FormulaError("#VALUE!");
const REF = new FormulaError("#REF!");
const NUM = new FormulaError("#NUM!");
const NA = new FormulaError("#N/A");

class Unsupported extends Error {}

type Token =
  | { t: "num"; v: number }
  | { t: "str"; v: string }
  | { t: "bool"; v: boolean }
  | { t: "ref"; sheet?: string; row: number; col: number; row2?: number; col2?: number }
  | { t: "fn"; name: string }
  | { t: "op"; v: string }
  | { t: "("; }
  | { t: ")"; }
  | { t: ","; };

type Node =
  | { k: "lit"; v: number | string | boolean }
  | { k: "ref"; sheet?: string; row: number; col: number; rows: number; cols: number }
  | { k: "neg"; e: Node }
  | { k: "pct"; e: Node }
  | { k: "bin"; op: string; a: Node; b: Node }
  | { k: "call"; name: string; args: Node[] };

function colIndex(letters: string): number {
  return letters.toUpperCase().split("").reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
}

const CELL = /^\$?([A-Za-z]{1,3})\$?(\d+)/;

function tokenize(source: string): Token[] {
  const tokens: Token[] = [];
  let i = 0;
  while (i < source.length) {
    const ch = source[i];
    if (/\s/.test(ch)) {
      i++;
      continue;
    }
    if (ch === '"') {
      let text = "";
      i++;
      for (;;) {
        if (i >= source.length) throw new Unsupported("unclosed string");
        if (source[i] === '"' && source[i + 1] === '"') {
          text += '"';
          i += 2;
        } else if (source[i] === '"') {
          i++;
          break;
        } else text += source[i++];
      }
      tokens.push({ t: "str", v: text });
      continue;
    }
    const number = /^(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?/.exec(source.slice(i));
    if (number) {
      tokens.push({ t: "num", v: Number(number[0]) });
      i += number[0].length;
      continue;
    }
    // A sheet prefix: 'OpenUI 1'! or Data!
    let sheet: string | undefined;
    let rest = source.slice(i);
    const quoted = /^'((?:[^']|'')+)'!/.exec(rest);
    const plain = /^([A-Za-z_][\w.]*)!/.exec(rest);
    if (quoted) {
      sheet = quoted[1].replaceAll("''", "'");
      rest = rest.slice(quoted[0].length);
    } else if (plain) {
      sheet = plain[1];
      rest = rest.slice(plain[0].length);
    }
    const consumed = source.length - i - rest.length;
    const cell = CELL.exec(rest);
    const word = /^[A-Za-z_][\w.]*/.exec(rest);
    const isCall = word && rest[word[0].length] === "(";
    if (cell && !isCall && !/^[\w]/.test(rest.slice(cell[0].length))) {
      const ref: Token = { t: "ref", sheet, row: Number(cell[2]) - 1, col: colIndex(cell[1]) };
      let length = cell[0].length;
      const second = rest[length] === ":" ? CELL.exec(rest.slice(length + 1)) : null;
      if (second) {
        ref.row2 = Number(second[2]) - 1;
        ref.col2 = colIndex(second[1]);
        length += 1 + second[0].length;
      }
      tokens.push(ref);
      i += consumed + length;
      continue;
    }
    if (sheet) throw new Unsupported("sheet prefix without a cell");
    if (word) {
      const upper = word[0].toUpperCase();
      if (isCall) tokens.push({ t: "fn", name: upper });
      else if (upper === "TRUE" || upper === "FALSE") tokens.push({ t: "bool", v: upper === "TRUE" });
      else throw new Unsupported(`name ${word[0]}`);
      i += word[0].length;
      continue;
    }
    const two = source.slice(i, i + 2);
    if (two === "<>" || two === "<=" || two === ">=") {
      tokens.push({ t: "op", v: two });
      i += 2;
      continue;
    }
    if ("+-*/^&=<>%".includes(ch)) {
      tokens.push({ t: "op", v: ch });
      i++;
      continue;
    }
    if (ch === "(" || ch === ")" || ch === ",") {
      tokens.push({ t: ch } as Token);
      i++;
      continue;
    }
    throw new Unsupported(`character ${ch}`);
  }
  return tokens;
}

const BINARY: Record<string, number> = { "=": 1, "<>": 1, "<": 1, ">": 1, "<=": 1, ">=": 1, "&": 2, "+": 3, "-": 3, "*": 4, "/": 4, "^": 5 };

function parse(tokens: Token[]): Node {
  let at = 0;
  const peek = () => tokens[at];
  const expression = (min: number): Node => {
    let left = unary();
    for (;;) {
      const token = peek();
      if (!token || token.t !== "op" || !(token.v in BINARY) || BINARY[token.v] < min) return left;
      at++;
      const power = BINARY[token.v];
      // ^ is left-associative in Excel too.
      const right = expression(power + 1);
      left = { k: "bin", op: token.v, a: left, b: right };
    }
  };
  const unary = (): Node => {
    const token = peek();
    if (token?.t === "op" && (token.v === "-" || token.v === "+")) {
      at++;
      // Excel: negation binds tighter than ^, so -2^2 is 4.
      const inner = unary();
      return token.v === "-" ? { k: "neg", e: inner } : inner;
    }
    let node = primary();
    while (peek()?.t === "op" && (peek() as { v: string }).v === "%") {
      at++;
      node = { k: "pct", e: node };
    }
    return node;
  };
  const primary = (): Node => {
    const token = tokens[at++];
    if (!token) throw new Unsupported("unexpected end");
    switch (token.t) {
      case "num":
      case "str":
      case "bool":
        return { k: "lit", v: token.v };
      case "ref": {
        const row2 = token.row2 ?? token.row;
        const col2 = token.col2 ?? token.col;
        return {
          k: "ref",
          sheet: token.sheet,
          row: Math.min(token.row, row2),
          col: Math.min(token.col, col2),
          rows: Math.abs(row2 - token.row) + 1,
          cols: Math.abs(col2 - token.col) + 1,
        };
      }
      case "(": {
        const inner = expression(0);
        if (tokens[at++]?.t !== ")") throw new Unsupported("missing )");
        return inner;
      }
      case "fn": {
        if (tokens[at++]?.t !== "(") throw new Unsupported("missing (");
        const args: Node[] = [];
        if (peek()?.t === ")") {
          at++;
          return { k: "call", name: token.name, args };
        }
        for (;;) {
          args.push(expression(0));
          const next = tokens[at++];
          if (next?.t === ")") break;
          if (next?.t !== ",") throw new Unsupported("missing , or )");
        }
        return { k: "call", name: token.name, args };
      }
      default:
        throw new Unsupported("unexpected token");
    }
  };
  const node = expression(0);
  if (at !== tokens.length) throw new Unsupported("trailing tokens");
  return node;
}

type Scalar = number | string | boolean | null | FormulaError;
type Value = Scalar | { range: Scalar[][] };

const cache = new Map<string, Node | null>();

function compiled(formula: string): Node | null {
  if (cache.has(formula)) return cache.get(formula)!;
  let node: Node | null = null;
  try {
    node = parse(tokenize(formula.replace(/^=/, "")));
  } catch (error) {
    if (!(error instanceof Unsupported)) throw error;
  }
  if (cache.size > 2000) cache.clear();
  cache.set(formula, node);
  return node;
}

/** Whether `formula` is one this evaluator understands. */
export function canEvaluate(formula: string): boolean {
  return compiled(formula) !== null;
}

/**
 * The value Excel would show for `formula` on sheet `here`. Error values are strings such as
 * `#DIV/0!`. Returns undefined for a formula this evaluator does not cover.
 */
export function evaluateFormula(formula: string, book: CalcBook, here: string): CellValue | undefined {
  const node = compiled(formula);
  if (!node) return undefined;
  try {
    const result = scalar(evaluate(node, book, here));
    if (result instanceof FormulaError) return result.code;
    if (typeof result === "number" && !Number.isFinite(result)) return NUM.code;
    return result ?? 0;
  } catch (error) {
    if (error instanceof Unsupported) return undefined;
    throw error;
  }
}

function evaluate(node: Node, book: CalcBook, here: string): Value {
  switch (node.k) {
    case "lit":
      return node.v;
    case "ref": {
      const sheet = book.sheet(node.sheet ?? here);
      if (!sheet) return REF;
      const rows: Scalar[][] = [];
      for (let r = 0; r < node.rows; r++) {
        const line: Scalar[] = [];
        for (let c = 0; c < node.cols; c++) line.push(stored(sheet.value(node.row + r, node.col + c)));
        rows.push(line);
      }
      return node.rows === 1 && node.cols === 1 ? rows[0][0] : { range: rows };
    }
    case "neg": {
      const value = number(scalar(evaluate(node.e, book, here)));
      return value instanceof FormulaError ? value : -value;
    }
    case "pct": {
      const value = number(scalar(evaluate(node.e, book, here)));
      return value instanceof FormulaError ? value : value / 100;
    }
    case "bin":
      return binary(node.op, scalar(evaluate(node.a, book, here)), scalar(evaluate(node.b, book, here)));
    case "call":
      return call(node.name, node.args, book, here);
  }
}

/** Error text stored in a cell, such as "#DIV/0!", reads back as that error. */
function stored(value: CellValue): Scalar {
  if (typeof value === "string" && /^#(DIV\/0!|VALUE!|REF!|NUM!|N\/A|NAME\?)$/.test(value)) return new FormulaError(value);
  return value;
}

function scalar(value: Value): Scalar {
  if (value && typeof value === "object" && "range" in value) {
    // A range where one value is expected: Excel takes the single cell, or #VALUE! for more.
    return value.range.length === 1 && value.range[0].length === 1 ? value.range[0][0] : VALUE;
  }
  return value;
}

/** Excel's coercion to a number: blank is 0, TRUE is 1, numeric text is its number. */
function number(value: Scalar): number | FormulaError {
  if (value instanceof FormulaError) return value;
  if (value === null || value === "") return 0;
  if (typeof value === "number") return value;
  if (typeof value === "boolean") return value ? 1 : 0;
  const parsed = Number(value.replaceAll(",", "").trim());
  return value.trim() !== "" && Number.isFinite(parsed) ? parsed : VALUE;
}

function text(value: Scalar): string | FormulaError {
  if (value instanceof FormulaError) return value;
  if (value === null) return "";
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  return String(value);
}

function truthy(value: Scalar): boolean | FormulaError {
  if (value instanceof FormulaError) return value;
  if (typeof value === "string") {
    const upper = value.toUpperCase();
    if (upper === "TRUE") return true;
    if (upper === "FALSE") return false;
    return VALUE;
  }
  const n = number(value);
  return n instanceof FormulaError ? n : n !== 0;
}

/** Excel orders numbers before text before booleans; text compares without case. */
function compare(a: Scalar, b: Scalar): number {
  const rank = (value: Scalar) => (typeof value === "boolean" ? 2 : typeof value === "string" ? 1 : 0);
  const left = a === null ? (typeof b === "string" ? "" : typeof b === "boolean" ? false : 0) : a;
  const right = b === null ? (typeof a === "string" ? "" : typeof a === "boolean" ? false : 0) : b;
  const ra = rank(left as Scalar);
  const rb = rank(right as Scalar);
  if (ra !== rb) return ra - rb;
  if (typeof left === "string" && typeof right === "string") {
    const x = left.toLowerCase();
    const y = right.toLowerCase();
    return x < y ? -1 : x > y ? 1 : 0;
  }
  return Number(left) - Number(right);
}

function binary(op: string, a: Scalar, b: Scalar): Scalar {
  if (a instanceof FormulaError) return a;
  if (b instanceof FormulaError) return b;
  if (op === "&") return `${text(a) as string}${text(b) as string}`;
  if (["=", "<>", "<", ">", "<=", ">="].includes(op)) {
    const order = compare(a, b);
    if (op === "=") return order === 0;
    if (op === "<>") return order !== 0;
    if (op === "<") return order < 0;
    if (op === ">") return order > 0;
    if (op === "<=") return order <= 0;
    return order >= 0;
  }
  const x = number(a);
  const y = number(b);
  if (x instanceof FormulaError) return x;
  if (y instanceof FormulaError) return y;
  switch (op) {
    case "+":
      return x + y;
    case "-":
      return x - y;
    case "*":
      return x * y;
    case "/":
      return y === 0 ? DIV0 : x / y;
    case "^":
      return power(x, y);
    default:
      throw new Unsupported(op);
  }
}

function power(x: number, y: number): Scalar {
  if (x === 0 && y < 0) return DIV0;
  const result = Math.pow(x, y);
  return Number.isFinite(result) ? result : NUM;
}

/** Numbers for SUM and friends: a range skips text, blanks and booleans; a direct argument is coerced. */
function numbers(args: Node[], book: CalcBook, here: string): number[] | FormulaError {
  const out: number[] = [];
  for (const arg of args) {
    const value = evaluate(arg, book, here);
    if (value && typeof value === "object" && "range" in value) {
      for (const line of value.range) {
        for (const item of line) {
          if (item instanceof FormulaError) return item;
          if (typeof item === "number") out.push(item);
        }
      }
      continue;
    }
    if (arg.k === "ref") {
      // A single referenced cell behaves like a range of one.
      if (value instanceof FormulaError) return value;
      if (typeof value === "number") out.push(value);
      continue;
    }
    const n = number(value as Scalar);
    if (n instanceof FormulaError) return n;
    out.push(n);
  }
  return out;
}

/** Excel rounds half away from zero, at a decimal position. */
function roundAt(value: number, digits: number, mode: "half" | "down" | "up"): number {
  const factor = Math.pow(10, Math.trunc(digits));
  const scaled = Math.abs(value) * factor;
  // Correct for binary noise such as 1.005 * 100 = 100.49999999999999.
  const nudged = Number(scaled.toPrecision(15));
  const rounded = mode === "half" ? Math.floor(nudged + 0.5) : mode === "down" ? Math.floor(nudged) : Math.ceil(nudged);
  return (Math.sign(value) * rounded) / factor;
}

function call(name: string, args: Node[], book: CalcBook, here: string): Value {
  const arg = (index: number): Scalar => (index < args.length ? scalar(evaluate(args[index], book, here)) : null);
  const num = (index: number): number | FormulaError => number(arg(index));
  switch (name) {
    case "SUM":
    case "AVERAGE":
    case "MIN":
    case "MAX": {
      const list = numbers(args, book, here);
      if (list instanceof FormulaError) return list;
      return aggregate(name, list);
    }
    case "SUBTOTAL": {
      const kind = num(0);
      if (kind instanceof FormulaError) return kind;
      const list = numbers(args.slice(1), book, here);
      if (list instanceof FormulaError) return list;
      const fn = ({ 1: "AVERAGE", 9: "SUM", 4: "MAX", 5: "MIN", 101: "AVERAGE", 109: "SUM", 104: "MAX", 105: "MIN" } as Record<number, string>)[kind];
      if (!fn) throw new Unsupported(`SUBTOTAL ${kind}`);
      return aggregate(fn, list);
    }
    case "IF": {
      const test = truthy(arg(0));
      if (test instanceof FormulaError) return test;
      if (test) return args.length > 1 ? arg(1) : true;
      return args.length > 2 ? arg(2) : false;
    }
    case "AND":
    case "OR": {
      const values: boolean[] = [];
      for (let index = 0; index < args.length; index++) {
        const value = truthy(arg(index));
        if (value instanceof FormulaError) return value;
        values.push(value);
      }
      if (values.length === 0) return VALUE;
      return name === "AND" ? values.every(Boolean) : values.some(Boolean);
    }
    case "NOT": {
      const value = truthy(arg(0));
      return value instanceof FormulaError ? value : !value;
    }
    case "ABS": {
      const value = num(0);
      return value instanceof FormulaError ? value : Math.abs(value);
    }
    case "MOD": {
      const x = num(0);
      const y = num(1);
      if (x instanceof FormulaError) return x;
      if (y instanceof FormulaError) return y;
      if (y === 0) return DIV0;
      // Excel's MOD takes the sign of the divisor.
      return x - y * Math.floor(x / y);
    }
    case "POWER": {
      const x = num(0);
      const y = num(1);
      if (x instanceof FormulaError) return x;
      if (y instanceof FormulaError) return y;
      return power(x, y);
    }
    case "ROUND":
    case "ROUNDDOWN":
    case "ROUNDUP": {
      const x = num(0);
      const digits = args.length > 1 ? num(1) : 0;
      if (x instanceof FormulaError) return x;
      if (digits instanceof FormulaError) return digits;
      return roundAt(x, digits, name === "ROUND" ? "half" : name === "ROUNDDOWN" ? "down" : "up");
    }
    case "PMT": {
      const rate = num(0);
      const periods = num(1);
      const present = num(2);
      const future = args.length > 3 ? num(3) : 0;
      const type = args.length > 4 ? num(4) : 0;
      for (const value of [rate, periods, present, future, type]) if (value instanceof FormulaError) return value;
      const [r, n, pv, fv, due] = [rate, periods, present, future, type] as number[];
      if (n === 0) return NUM;
      if (r === 0) return -(pv + fv) / n;
      // Same arithmetic as the library's payment(), so the sheet and lang-core agree to the last bit.
      if (fv === 0 && !due) return -(pv * r) / (1 - Math.pow(1 + r, -n));
      const growth = Math.pow(1 + r, n);
      return (-(pv * growth + fv) * r) / ((1 + r * (due ? 1 : 0)) * (growth - 1));
    }
    default:
      throw new Unsupported(`function ${name}`);
  }
}

function aggregate(name: string, list: number[]): Scalar {
  if (name === "SUM") return list.reduce((total, value) => total + value, 0);
  if (name === "AVERAGE") return list.length ? list.reduce((total, value) => total + value, 0) / list.length : DIV0;
  if (name === "MIN") return list.length ? Math.min(...list) : 0;
  if (name === "MAX") return list.length ? Math.max(...list) : 0;
  return NA;
}
