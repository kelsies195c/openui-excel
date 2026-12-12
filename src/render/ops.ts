export interface FontStyle {
  name?: string;
  size?: number;
  bold?: boolean;
  italic?: boolean;
  color?: string;
}

export interface CellOp {
  kind: "cell";
  row: number;
  col: number;
  value?: string | number | boolean | null;
  formula?: string;
  numFmt?: string;
  fill?: string;
  font?: FontStyle;
  align?: "left" | "center" | "right";
  wrap?: boolean;
}

export interface MergeOp {
  kind: "merge";
  row: number;
  col: number;
  rows: number;
  cols: number;
}

export interface BorderOp {
  kind: "border";
  row: number;
  col: number;
  rows: number;
  cols: number;
  color: string;
}

export interface FillOp {
  kind: "fill";
  row: number;
  col: number;
  rows: number;
  cols: number;
  color: string;
}

export interface RowHeightOp {
  kind: "rowHeight";
  row: number;
  height: number;
}

export interface TableOp {
  kind: "table";
  name: string;
  row: number;
  col: number;
  headers: string[];
  rows: (string | number | boolean | null)[][];
  totals: boolean;
  /** Number format per column, or null for text. */
  formats: (string | null)[];
  /** Totals row function per column: amounts sum, rates average, labels and ids get none. */
  summary: ("sum" | "average" | null)[];
}

export interface ChartSeries {
  name: string;
  values: number[];
  formulas?: (string | null)[];
  /** Number format for the values and the value axis, when the data says what they are. */
  format?: string;
}

export interface ChartOp {
  kind: "chart";
  id: string;
  chartType: "bar" | "column" | "line" | "area" | "pie" | "donut";
  title: string;
  row: number;
  col: number;
  rows: number;
  cols: number;
  labels: string[];
  series: ChartSeries[];
}

export interface ValidationOp {
  kind: "validation";
  row: number;
  col: number;
  list: string[];
}

export interface ButtonOp {
  kind: "button";
  /** The statement name, or for an inline button its parent statement plus the path to it. */
  statementId: string;
  row: number;
  col: number;
  rows: number;
  cols: number;
  label: string;
  action: unknown;
}

export interface BindingOp {
  kind: "binding";
  /** The statement name, or for an inline control its parent statement plus the path to it. */
  statementId: string;
  row: number;
  col: number;
  target: string;
  field: string;
  form?: string;
  control: "input" | "select";
  options?: { value: string; label: string }[];
}

/** Width of each grid column in points, sized to what the sheet holds there. */
export interface ColumnsOp {
  kind: "columns";
  widths: number[];
}

export interface GridlinesOp {
  kind: "gridlines";
  hide: boolean;
}

export type Op =
  | CellOp
  | MergeOp
  | BorderOp
  | FillOp
  | RowHeightOp
  | TableOp
  | ChartOp
  | ValidationOp
  | ButtonOp
  | BindingOp
  | ColumnsOp
  | GridlinesOp;

export interface Anchor {
  row: number;
  col: number;
  rows: number;
  cols: number;
}

export interface RenderResult {
  ops: Op[];
  region: { rows: number; cols: number };
  unknown: string[];
  anchors: Record<string, Anchor>;
}

export interface OpDiff {
  removed: Op[];
  added: Op[];
  updated: Op[];
  /** Updated charts whose type changed, such as a donut that became a bar, with the type they had. */
  retyped?: Record<string, ChartOp["chartType"]>;
}

export function opKey(op: Op): string {
  switch (op.kind) {
    case "cell":
      return `cell:${op.row}:${op.col}`;
    case "merge":
      return `merge:${op.row}:${op.col}:${op.rows}:${op.cols}`;
    case "border":
      return `border:${op.row}:${op.col}:${op.rows}:${op.cols}`;
    case "fill":
      return `fill:${op.row}:${op.col}:${op.rows}:${op.cols}`;
    case "rowHeight":
      return `row:${op.row}`;
    case "table":
      return `table:${op.name}`;
    case "chart":
      return `chart:${op.id}`;
    case "validation":
      return `validation:${op.row}:${op.col}`;
    case "button":
      return `button:${op.statementId}`;
    case "binding":
      return `binding:${op.statementId}`;
    case "columns":
      return "columns";
    case "gridlines":
      return "gridlines";
  }
}

export function diffOps(prev: Op[], next: Op[]): OpDiff {
  const before = new Map(prev.map((op) => [opKey(op), op]));
  const after = new Map(next.map((op) => [opKey(op), op]));
  const removed: Op[] = [];
  const added: Op[] = [];
  const updated: Op[] = [];
  const retyped: Record<string, ChartOp["chartType"]> = {};
  for (const [key, op] of before) {
    const nextOp = after.get(key);
    if (!nextOp) removed.push(op);
    else if (JSON.stringify(op) !== JSON.stringify(nextOp)) {
      updated.push(nextOp);
      if (op.kind === "chart" && nextOp.kind === "chart" && op.chartType !== nextOp.chartType) retyped[op.id] = op.chartType;
      // The previous rectangle can be taller than the replacement. Drop it so leftover rows go away.
      if (op.kind === "table") removed.push(op);
      // A cell that loses its fill (a placeholder that became a metric) must lose the color too,
      // across the merge it had: writing a cell without a fill leaves the old one.
      if (op.kind === "cell" && nextOp.kind === "cell" && op.fill && !nextOp.fill) {
        const merge = prev.find((item) => item.kind === "merge" && item.row === op.row && item.col === op.col);
        const cols = merge && merge.kind === "merge" ? merge.cols : 1;
        removed.push({ kind: "fill", row: op.row, col: op.col, rows: 1, cols, color: op.fill });
      }
    }
  }
  for (const [key, op] of after) {
    if (!before.has(key)) added.push(op);
  }
  return Object.keys(retyped).length ? { removed, added, updated, retyped } : { removed, added, updated };
}

/** Cells claimed by two different owners. Merges share an owner with their anchor cell. */
export function cellConflicts(ops: Op[]): string[] {
  const owners = new Map<string, string>();
  const conflicts: string[] = [];
  const claim = (row: number, col: number, owner: string) => {
    const key = `${row},${col}`;
    const previous = owners.get(key);
    if (previous && previous !== owner) conflicts.push(`${key} ${previous} & ${owner}`);
    else owners.set(key, owner);
  };
  const rect = (row: number, col: number, rows: number, cols: number, owner: string) => {
    for (let r = row; r < row + rows; r++) {
      for (let c = col; c < col + cols; c++) claim(r, c, owner);
    }
  };

  const merges = ops.filter((op): op is MergeOp => op.kind === "merge");
  const mergeOwner = new Map(merges.map((op) => [`${op.row},${op.col}`, `merge:${op.row},${op.col}`]));
  for (const op of ops) {
    if (op.kind === "cell") {
      claim(op.row, op.col, mergeOwner.get(`${op.row},${op.col}`) ?? `cell:${op.row},${op.col}`);
    } else if (op.kind === "merge") {
      rect(op.row, op.col, op.rows, op.cols, `merge:${op.row},${op.col}`);
    } else if (op.kind === "table") {
      const rows = 1 + op.rows.length + (op.totals ? 1 : 0);
      rect(op.row, op.col, rows, Math.max(op.headers.length, 1), `table:${op.name}`);
    } else if (op.kind === "chart") {
      rect(op.row, op.col, op.rows, op.cols, `chart:${op.id}`);
    }
  }
  return conflicts;
}
