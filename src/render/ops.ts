export interface FontStyle {
  name?: string;
  size?: number;
  bold?: boolean;
  italic?: boolean;
  color?: string;
  /** Struck through, as a previous price. */
  strike?: boolean;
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
  /** One value per label. NaN is a gap: a scatter series has no point at that x. */
  values: number[];
  formulas?: (string | null)[];
  /** Number format for the values and the value axis, when the data says what they are. */
  format?: string;
}

export interface ChartOp {
  kind: "chart";
  id: string;
  chartType: ChartType;
  title: string;
  row: number;
  col: number;
  rows: number;
  cols: number;
  labels: string[];
  series: ChartSeries[];
  /** Line charts drawn as curves (LineChart "natural"). */
  smooth?: boolean;
  /** Axis titles (xLabel, yLabel). */
  xTitle?: string;
  yTitle?: string;
}

/**
 * Excel chart types the renderer draws. A scatter chart's labels are its x values, as numbers in
 * text; every series has a value (or NaN) at each x.
 */
export type ChartType =
  | "bar"
  | "barStacked"
  | "column"
  | "columnStacked"
  | "line"
  | "area"
  | "areaStacked"
  | "pie"
  | "donut"
  | "radar"
  | "scatter";

/** A rule Excel's data validation checks when a person types into the cell. */
export type ValidationRule =
  | { kind: "number"; min?: number; max?: number; integer?: boolean }
  | { kind: "date" }
  | { kind: "length"; min?: number; max?: number }
  /** A formula over the cell itself, written with `{cell}` for its address, such as ISNUMBER(SEARCH("@",{cell})). */
  | { kind: "custom"; formula: string };

export interface ValidationOp {
  kind: "validation";
  row: number;
  col: number;
  /** An in-cell dropdown of these values. */
  list?: string[];
  rule?: ValidationRule;
  /** Shown when Excel rejects what was typed. */
  message?: string;
}

/** A cell that opens a URL: Range.hyperlink. */
export interface LinkOp {
  kind: "link";
  row: number;
  col: number;
  url: string;
  text: string;
}

/** A cell note (ExcelApi 1.18), or a comment where notes are not available. */
export interface NoteOp {
  kind: "note";
  row: number;
  col: number;
  text: string;
}

/** A TRUE/FALSE cell drawn as Excel's in-cell checkbox (ExcelApi 1.18), else TRUE/FALSE with a rule. */
export interface CheckboxOp {
  kind: "checkbox";
  row: number;
  col: number;
}

/** Conditional formatting over a range, so the look follows the value when a person edits it. */
export interface CondOp {
  kind: "cond";
  row: number;
  col: number;
  rows: number;
  cols: number;
  rule:
    | { type: "dataBar"; color: string; min: number; max: number }
    | { type: "equals"; text: string; fill: string; ink: string };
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
  /** The Form the button sits in: its fields go with the action. */
  form?: string;
  /** A click that changes the sheet itself (a tab, a radio item, a chip) rather than running an action. */
  effect?: ClickEffect;
}

/**
 * What a click on a cell does besides actions. `ui` switches local view state such as the open tab;
 * `field` writes a value into a bound `$variable` or a form field, as a radio item or a chip does.
 */
export type ClickEffect =
  | { kind: "ui"; key: string; value: string }
  | {
      kind: "field";
      target: string | null;
      field: string;
      form?: string;
      componentType?: string;
      value: unknown;
      /** Add or remove `value` in a list, for chips and option cards that allow several. */
      toggle?: boolean;
    };

export interface BindingOp {
  kind: "binding";
  /** The statement name, or for an inline control its parent statement plus the path to it. */
  statementId: string;
  row: number;
  col: number;
  /** The bound `$variable`, or null for a plain form field stored under its name. */
  target: string | null;
  field: string;
  form?: string;
  control: "input" | "select" | "checkbox" | "number" | "date" | "table";
  /** The componentType a form field records, as the upstream components do. */
  componentType?: string;
  options?: { value: string; label: string }[];
  /** A value held as a record or a list: the key or index this cell edits. */
  key?: string | number;
  /** For a table: where its body starts and the column keys, so an edit lands in the right row. */
  table?: { row: number; col: number; keys: string[]; ids: string[] };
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
  | GridlinesOp
  | LinkOp
  | NoteOp
  | CheckboxOp
  | CondOp;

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
  /** Grey blocks for references that have not streamed yet, by statement name. */
  placeholders?: Record<string, Anchor>;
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
      return `binding:${op.statementId}:${op.row}:${op.col}`;
    case "columns":
      return "columns";
    case "gridlines":
      return "gridlines";
    case "link":
      return `link:${op.row}:${op.col}`;
    case "note":
      return `note:${op.row}:${op.col}`;
    case "checkbox":
      return `checkbox:${op.row}:${op.col}`;
    case "cond":
      return `cond:${op.row}:${op.col}:${op.rows}:${op.cols}:${op.rule.type}:${op.rule.type === "equals" ? op.rule.text : ""}`;
  }
}

export function diffOps(prev: Op[], next: Op[]): OpDiff {
  const before = new Map(prev.map((op) => [opKey(op), op]));
  const after = new Map(next.map((op) => [opKey(op), op]));
  const removed: Op[] = [];
  const added: Op[] = [];
  const updated: Op[] = [];
  const retyped: Record<string, ChartType> = {};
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
