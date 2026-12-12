export interface CellSnapshot {
  row: number;
  col: number;
  text: string;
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
  mergeRows: number;
  mergeCols: number;
  hidden: boolean;
}

export interface ChartSnapshot {
  id: string;
  type: string;
  title: string;
  row: number;
  col: number;
  rows: number;
  cols: number;
  labels: string[];
  series: { name: string; values: number[] }[];
  colors?: string[];
  /** Value axis minimum, when the renderer set one. */
  minimum?: number;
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
}
