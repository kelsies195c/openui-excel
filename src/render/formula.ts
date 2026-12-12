import { parseExpression, tokenize, type ASTNode } from "@openuidev/lang-core";
import type { Op } from "./ops";

const KINDS = new Set([
  "Comp", "Ref", "StateRef", "RuntimeRef", "BinOp", "UnaryOp", "Ternary", "Member", "Index", "Assign",
  "Str", "Num", "Bool", "Null", "Arr", "Obj", "Ph",
]);

function isASTNode(value: unknown): value is ASTNode {
  return !!value && typeof value === "object" && KINDS.has(String((value as { k?: string }).k));
}

export interface FormulaScope {
  /** `$name` → A1 on the sheet that owns the formula. */
  cells: Map<string, string>;
  /** Statement name → another expression, so `total = $a + $b` can be inlined. */
  resolve?: (name: string) => ASTNode | undefined;
}

const FUNCS: Record<string, string> = {
  Sum: "SUM",
  Avg: "AVERAGE",
  Min: "MIN",
  Max: "MAX",
  Round: "ROUND",
  Abs: "ABS",
  Floor: "ROUNDDOWN",
  Ceil: "ROUNDUP",
  Pow: "POWER",
  Pmt: "PMT",
};

/**
 * Turn a pure OpenUI expression into an Excel formula (no leading `=`).
 * Returns null when the expression does not depend on a cell or a range.
 */
export function transpile(value: unknown, scope: FormulaScope, seen = new Set<string>()): string | null {
  const compiled = compile(value, scope, seen);
  if (!compiled || !compiled.live) return null;
  return compiled.formula;
}

function compile(
  value: unknown,
  scope: FormulaScope,
  seen: Set<string>,
): { formula: string; live: boolean } | null {
  if (!isASTNode(value)) return null;
  const node = value;
  switch (node.k) {
    case "Num":
      return { formula: String(node.v), live: false };
    case "Str":
      return { formula: `"${node.v.replaceAll('"', '""')}"`, live: false };
    case "Bool":
      return { formula: node.v ? "TRUE" : "FALSE", live: false };
    case "Null":
      return { formula: '""', live: false };
    case "StateRef": {
      const cell = scope.cells.get(node.n);
      return cell ? { formula: cell, live: true } : null;
    }
    case "Ref": {
      if (seen.has(node.n)) return null;
      const next = scope.resolve?.(node.n);
      if (!next) return null;
      seen.add(node.n);
      return compile(next, scope, seen);
    }
    case "UnaryOp": {
      const inner = compile(node.operand, scope, seen);
      if (!inner) return null;
      if (node.op === "-") return { formula: `-(${inner.formula})`, live: inner.live };
      if (node.op === "!") return { formula: `NOT(${inner.formula})`, live: inner.live };
      return null;
    }
    case "BinOp":
      return binary(node, scope, seen);
    case "Ternary": {
      const cond = compile(node.cond, scope, seen);
      const yes = compile(node.then, scope, seen);
      const no = compile(node.else, scope, seen);
      if (!cond || !yes || !no) return null;
      return { formula: `IF(${cond.formula},${yes.formula},${no.formula})`, live: cond.live || yes.live || no.live };
    }
    case "Arr":
      return list(node.els, scope, seen);
    case "Comp":
      return call(node, scope, seen);
    default:
      return null;
  }
}

function binary(
  node: Extract<ASTNode, { k: "BinOp" }>,
  scope: FormulaScope,
  seen: Set<string>,
): { formula: string; live: boolean } | null {
  const left = compile(node.left, scope, seen);
  const right = compile(node.right, scope, seen);
  if (!left || !right) return null;
  const live = left.live || right.live;
  const op = node.op;
  if (op === "&&") return { formula: `AND(${left.formula},${right.formula})`, live };
  if (op === "||") return { formula: `OR(${left.formula},${right.formula})`, live };
  if (op === "%") return { formula: `MOD(${left.formula},${right.formula})`, live };
  const excel = op === "==" ? "=" : op === "!=" ? "<>" : op;
  if (!["+", "-", "*", "/", "=", "<>", ">", "<", ">=", "<="].includes(excel)) return null;
  return { formula: `(${left.formula}${excel}${right.formula})`, live };
}

function list(
  items: ASTNode[],
  scope: FormulaScope,
  seen: Set<string>,
): { formula: string; live: boolean } | null {
  const parts = items.map((item) => compile(item, scope, seen));
  if (parts.some((part) => !part)) return null;
  const compiled = parts as { formula: string; live: boolean }[];
  return {
    formula: compiled.map((part) => part.formula).join(","),
    live: compiled.some((part) => part.live),
  };
}

function call(
  node: Extract<ASTNode, { k: "Comp" }>,
  scope: FormulaScope,
  seen: Set<string>,
): { formula: string; live: boolean } | null {
  const excel = FUNCS[node.name];
  if (!excel) return null;
  if ((node.name === "Floor" || node.name === "Ceil") && node.args.length === 1) {
    const inner = compile(node.args[0], scope, seen);
    if (!inner) return null;
    return { formula: `${excel}(${inner.formula},0)`, live: inner.live };
  }
  if (node.name === "Pmt") {
    // @Pmt is a positive payment. Excel's PMT is negative for a positive principal.
    if (node.args.length !== 3) return null;
    const parts = node.args.map((arg) => compile(arg, scope, seen));
    if (parts.some((part) => !part)) return null;
    const [rate, periods, principal] = parts as { formula: string; live: boolean }[];
    return {
      formula: `PMT(${rate.formula},${periods.formula},-(${principal.formula}))`,
      live: rate.live || periods.live || principal.live,
    };
  }
  const args = list(node.args, scope, seen);
  if (!args) return null;
  return { formula: `${excel}(${args.formula})`, live: args.live };
}

/** Prefix A1 refs so a formula on `_openui_data` reads the UI sheet. */
export function qualifyFormula(formula: string, sheet: string): string {
  // Quoted, because a sheet named "OpenUI 6" has a space and Excel would read it as something else.
  return formula.replace(/([A-Z]+)(\d+)/g, `'${sheet.replace(/'/g, "''")}'!$1$2`);
}

interface RawEl {
  type: "element";
  typeName: string;
  statementId?: string;
  props: Record<string, unknown>;
}

function rawEl(value: unknown): value is RawEl {
  return !!value && typeof value === "object" && (value as RawEl).type === "element" && typeof (value as RawEl).typeName === "string";
}

/** `name = expression` on its own line, so a later `Metric` can inline that expression. */
export function statementExprs(source: string): (name: string) => ASTNode | undefined {
  const map = new Map<string, ASTNode>();
  for (const line of source.split("\n")) {
    const match = /^([A-Za-z_][\w]*)\s*=\s*(.+)$/.exec(line.trim());
    if (!match) continue;
    try {
      map.set(match[1], parseExpression(tokenize(match[2])));
    } catch {
      // A statement that is not a single expression stays a value.
    }
  }
  return (name) => map.get(name);
}

/** Write Excel formulas onto metric, text, and chart ops whose expressions read bound cells. */
export function applyFormulas(
  ops: Op[],
  anchors: Record<string, { row: number; col: number }>,
  root: unknown,
  scope: FormulaScope,
): void {
  const visit = (node: unknown): void => {
    if (!rawEl(node)) return;
    const anchor = node.statementId ? anchors[node.statementId] : undefined;
    if (anchor && node.typeName === "Metric") {
      const formula = transpile(node.props.value, scope);
      const cell = ops.find((op) => op.kind === "cell" && op.row === anchor.row + 1 && op.col === anchor.col);
      if (formula && cell?.kind === "cell") cell.formula = formula;
    }
    if (anchor && node.typeName === "Text") {
      const formula = transpile(node.props.text, scope);
      const cell = ops.find((op) => op.kind === "cell" && op.row === anchor.row && op.col === anchor.col);
      if (formula && cell?.kind === "cell") cell.formula = formula;
    }
    if (node.typeName === "Chart" && node.statementId) {
      const chart = ops.find((op) => op.kind === "chart" && op.id === node.statementId);
      const formulas = seriesFormulas(node.props.series, scope);
      if (chart?.kind === "chart" && formulas) {
        // A pie that merged repeated labels no longer lines up with the source list. Keep its numbers.
        chart.series = chart.series.map((series, index) =>
          formulas[index]?.length === series.values.length ? { ...series, formulas: formulas[index] } : series,
        );
      }
    }
    for (const value of Object.values(node.props)) {
      if (Array.isArray(value)) value.forEach(visit);
      else visit(value);
    }
  };
  visit(root);
}

function seriesFormulas(value: unknown, scope: FormulaScope): (string | null)[][] | null {
  const items = asList(value);
  if (!items) return null;
  return items.map((item) => {
    const list = asList(field(item, "values"));
    return list ? list.map((entry) => transpile(entry, scope)) : [];
  });
}

function asList(value: unknown): unknown[] | null {
  if (Array.isArray(value)) return value;
  if (isASTNode(value) && value.k === "Arr") return value.els;
  return null;
}

function field(item: unknown, key: string): unknown {
  if (isASTNode(item) && item.k === "Obj") return item.entries.find(([name]) => name === key)?.[1];
  if (item && typeof item === "object" && key in (item as object)) return (item as Record<string, unknown>)[key];
  return undefined;
}
