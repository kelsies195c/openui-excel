/** The Office.js surface the applier uses. The fake and Excel.run both satisfy it. */

export interface ExcelContext {
  sync(): Promise<void>;
  workbook: {
    getSelectedRange(): ExcelSelection;
    /** ExcelApi 1.10. Threaded comments, the fallback for notes. */
    comments?: { add(cellAddress: string, content: string): unknown; getItemByCell(cellAddress: string): { delete(): void } };
    worksheets: {
      getActiveWorksheet(): ExcelSheet;
      getItem(name: string): ExcelSheet;
      getItemOrNullObject(name: string): ExcelSheet;
      add(name: string): ExcelSheet;
      items: ExcelSheet[];
      load(properties: string): void;
    };
  };
}

export interface ExcelSelection {
  address: string;
  rowCount: number;
  columnCount: number;
  rowIndex: number;
  columnIndex: number;
  values: (string | number | boolean | null)[][];
  numberFormat: string[][];
  worksheet: ExcelSheet;
  load(properties: string): void;
}

/** What `onChanged.add` and friends return. Removing it needs the context it was added in. */
export interface EventHandle {
  remove(): void;
}

export interface ExcelSheet {
  /** Stable across renames. `worksheets.getItem` accepts it as well as the name. */
  id: string;
  name: string;
  isNullObject: boolean;
  showGridlines: boolean;
  visibility: string;
  load(properties: string): void;
  activate(): void;
  getRangeByIndexes(row: number, col: number, rowCount: number, colCount: number): ExcelRange;
  tables: {
    add(range: ExcelRange, hasHeaders: boolean): ExcelTable;
    getItem(name: string): ExcelTable;
    load(properties: string): void;
    items: ExcelTable[];
  };
  charts: {
    add(type: string, source: ExcelRange, seriesBy: string): ExcelChart;
    getItem(name: string): ExcelChart;
    load(properties: string): void;
    items: ExcelChart[];
  };
  /** ExcelApi 1.18. */
  notes?: { add(cellAddress: string | ExcelRange, content: string): unknown; getItem(key: string): { delete(): void } };
  onSelectionChanged: { add(handler: (args: { address: string }) => void): EventHandle };
  onChanged: { add(handler: (args: ChangedArgs) => void): EventHandle };
  freezePanes: { freezeRows(rows: number): void };
}

export interface ChangedArgs {
  address: string;
  /** ExcelApi 1.14: "ThisLocalAddin" when this add-in wrote the cell. */
  triggerSource?: string;
  details?: { valueAfter?: unknown };
}

export interface ExcelRange {
  values: (string | number | boolean | null)[][];
  formulas: (string | number)[][];
  numberFormat: string[][];
  format: {
    fill: { color: string; clear(): void };
    font: { bold: boolean; italic: boolean; size: number; color: string; name: string; strikethrough: boolean };
    horizontalAlignment: string;
    wrapText: boolean;
    columnWidth: number;
    rowHeight: number;
    useStandardHeight: boolean;
    borders: {
      getItem(edge: string): { style: string; color: string };
    };
  };
  dataValidation: {
    rule: Record<string, unknown> | null;
    errorAlert: { message: string; showAlert: boolean; style: string; title: string };
    clear(): void;
  };
  /** ExcelApi 1.7. */
  hyperlink: { address?: string; textToDisplay?: string };
  /** ExcelApi 1.18: an in-cell checkbox. */
  control: { type: string };
  /** ExcelApi 1.6. */
  conditionalFormats: {
    add(type: string): ExcelConditionalFormat;
    clearAll(): void;
  };
  /** The address with its sheet, once loaded. */
  address: string;
  load(properties: string): void;
  merge(): void;
  unmerge(): void;
  /** `applyTo` is "All" (the default), "Formats", "Contents" or "Hyperlinks". */
  clear(applyTo?: string): void;
  select(): void;
}

export interface ExcelConditionalFormat {
  dataBar: {
    barDirection: string;
    showDataBarOnly: boolean;
    positiveFormat: { fillColor: string; gradientFill: boolean; borderColor: string };
    lowerBoundRule: { type: string; formula?: string };
    upperBoundRule: { type: string; formula?: string };
  };
  cellValue: {
    format: { fill: { color: string }; font: { color: string; bold: boolean } };
    rule: { formula1: string; formula2?: string; operator: string };
  };
}

export interface ExcelTable {
  name: string;
  style: string;
  showTotals: boolean;
  getTotalRowRange(): ExcelRange;
  getRange(): ExcelRange;
  delete(): void;
}

export interface ExcelChart {
  name: string;
  chartType: string;
  title: { text: string };
  legend: { visible: boolean };
  axes: {
    categoryAxis: { tickLabelPosition: string; title: { text: string } };
    valueAxis: { minimum: number; title: { text: string } };
  };
  series: {
    getItemAt(index: number): {
      /** ExcelApi 1.7. */
      smooth: boolean;
      markerBackgroundColor: string;
      markerForegroundColor: string;
      points: { getItemAt(index: number): { format: { fill: { setSolidColor(color: string): void } } } };
      format: {
        fill: { setSolidColor(color: string): void };
        line: { color: string };
      };
    };
  };
  delete(): void;
  setData(source: ExcelRange, seriesBy: string): void;
  setPosition(start: ExcelRange, end: ExcelRange): void;
}

export interface ExcelHost {
  run<T>(batch: (context: ExcelContext) => Promise<T>): Promise<T>;
  /** Office.context.requirements.isSetSupported */
  supports(requirementSet: string, version: string): boolean;
  /** Remove event handlers, each in the request context it was added in. */
  release(handles: EventHandle[]): Promise<void>;
}
