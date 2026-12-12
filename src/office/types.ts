/** The Office.js surface the applier uses. The fake and Excel.run both satisfy it. */

export interface ExcelContext {
  sync(): Promise<void>;
  workbook: {
    worksheets: {
      getActiveWorksheet(): ExcelSheet;
      getItemOrNullObject(name: string): ExcelSheet;
      add(name: string): ExcelSheet;
    };
  };
}

export interface ExcelSheet {
  name: string;
  isNullObject: boolean;
  showGridlines: boolean;
  visibility: string;
  load(properties: string): void;
  getRangeByIndexes(row: number, col: number, rowCount: number, colCount: number): ExcelRange;
  tables: {
    add(range: ExcelRange, hasHeaders: boolean): ExcelTable;
    getItem(name: string): ExcelTable;
  };
  charts: {
    add(type: string, source: ExcelRange, seriesBy: string): ExcelChart;
    getItem(name: string): ExcelChart;
  };
  onSelectionChanged: { add(handler: (args: { address: string }) => void): void };
  onChanged: { add(handler: (args: { address: string; details?: { value?: unknown } }) => void): void };
}

export interface ExcelRange {
  values: (string | number | boolean | null)[][];
  formulas: string[][];
  numberFormat: string[][];
  format: {
    fill: { color: string };
    font: { bold: boolean; italic: boolean; size: number; color: string; name: string };
    horizontalAlignment: string;
    wrapText: boolean;
    columnWidth: number;
    rowHeight: number;
    borders: {
      getItem(edge: string): { style: string; color: string };
    };
  };
  dataValidation: { rule: { list?: { inCellDropDown: boolean; source: string } } | null };
  load(properties: string): void;
  merge(): void;
  unmerge(): void;
  clear(): void;
  select(): void;
}

export interface ExcelTable {
  name: string;
  style: string;
  showTotals: boolean;
  columns: { getItemAt(index: number): { totalsCalculation: string } };
  delete(): void;
}

export interface ExcelChart {
  name: string;
  title: { text: string };
  delete(): void;
  setPosition(start: ExcelRange, end: ExcelRange): void;
}

export interface ExcelHost {
  run<T>(batch: (context: ExcelContext) => Promise<T>): Promise<T>;
  /** Office.context.requirements.isSetSupported */
  supports(requirementSet: string, version: string): boolean;
}
