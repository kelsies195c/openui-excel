export interface CellSnapshot {
  row: number;
  col: number;
  text: string;
  /** The stored value, with its type: a number stays a number. */
  value?: string | number | boolean | null;
  fill: string | null;
  color: string | null;
  bold: boolean;
  italic: boolean;
  size: number | null;
  align: string | null;
  formula: string | null;
  numFmt: string | null;
  /** Data-validation list source, when the cell is a dropdown. */
  validation: string | null;
  borders: Partial<Record<"top" | "bottom" | "left" | "right", string>>;
  /** Edges drawn in a style other than a thin line, such as "Double". */
  borderStyles?: Partial<Record<"top" | "bottom" | "left" | "right", string>>;
  mergeRows: number;
  mergeCols: number;
  hidden: boolean;
  /** Font family, when one was set. */
  font?: string | null;
  wrap?: boolean;
  strike?: boolean;
  /** Range.hyperlink address. */
  link?: string | null;
  /** A note on the cell. */
  note?: string | null;
  /** Range.control type, such as "Checkbox". */
  control?: string | null;
  /** A data-validation rule other than a list, as JSON. */
  rule?: string | null;
  /** Conditional formats that cover the cell. */
  cond?: CondRule[];
}

export type CondRule =
  | { type: "dataBar"; color: string; min: number; max: number }
  | { type: "equals"; text: string; fill: string; ink: string };

export interface ChartSnapshot {
  id: string;
  type: string;
  title: string;
  row: number;
  col: number;
  rows: number;
  cols: number;
  labels: string[];
  /** `format` is the number format of the series' source cells, which the value axis follows. */
  series: { name: string; values: number[]; format?: string }[];
  colors?: string[];
  /** Whether the legend shows, when the renderer said. */
  legend?: boolean;
  /** Value axis minimum, when the renderer set one. */
  minimum?: number;
  /** Axis titles. */
  xTitle?: string;
  yTitle?: string;
  /** Series drawn as curves. */
  smooth?: boolean;
}

export interface SheetSnapshot {
  name: string;
  showGridlines: boolean;
  colWidth: number;
  /** Width of each column in points, where it differs from colWidth. */
  colWidths?: number[];
  rows: number;
  cols: number;
  cells: CellSnapshot[];
  charts: ChartSnapshot[];
  tables: { name: string; row: number; col: number; rows: number; cols: number }[];
  rowHeights: number[];
  /** Rows whose height was set, in points. Other rows have the standard height. */
  heights?: Record<number, number>;
  /** Rows frozen at the top. */
  frozenRows?: number;
}
