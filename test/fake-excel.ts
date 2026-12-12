import type { ExcelChart, ExcelContext, ExcelHost, ExcelRange, ExcelSheet, ExcelTable } from "../src/office/types";
import type { CellSnapshot, ChartSnapshot, SheetSnapshot } from "../src/render/snapshot";
import { toA1 } from "../src/render/address";

export type { CellSnapshot, ChartSnapshot, SheetSnapshot };

interface Cell {
  value: string | number | boolean | null;
  formula: string | null;
  numFmt: string | null;
  fill: string | null;
  color: string | null;
  bold: boolean;
  italic: boolean;
  size: number | null;
  name: string | null;
  align: string | null;
  wrap: boolean;
  validation: string | null;
  borders: CellSnapshot["borders"];
  mergeRows: number;
  mergeCols: number;
  hidden: boolean;
}

type ChartData = ChartSnapshot;

interface TableData {
  name: string;
  row: number;
  col: number;
  rows: number;
  cols: number;
}

interface SheetData {
  name: string;
  cells: Map<string, Cell>;
  colWidth: number;
  rowHeights: Map<number, number>;
  showGridlines: boolean;
  visibility: string;
  tables: TableData[];
  charts: ChartData[];
  selection: Array<(address: string) => void>;
  changed: Array<(address: string, value: unknown) => void>;
  selected: string;
}

export interface FakeExcel extends ExcelHost {
  syncCount: number;
  active: string;
  snapshot(name?: string): SheetSnapshot;
  value(sheet: string, row: number, col: number): string | number | boolean | null | undefined;
  readonly selection: string;
  triggerSelection(address: string): void;
  triggerChanged(address: string, value: unknown): void;
}

const blank = (): Cell => ({
  value: null,
  formula: null,
  numFmt: null,
  fill: null,
  color: null,
  bold: false,
  italic: false,
  size: null,
  name: null,
  align: null,
  wrap: false,
  validation: null,
  borders: {},
  mergeRows: 1,
  mergeCols: 1,
  hidden: false,
});

export function createFakeExcel(options?: { excelApi18?: boolean }): FakeExcel {
  const sheets = new Map<string, SheetData>();
  const excelApi18 = options?.excelApi18 !== false;
  let syncCount = 0;
  let active = "Sheet1";

  const ensure = (name: string): SheetData => {
    let sheet = sheets.get(name);
    if (!sheet) {
      sheet = {
        name,
        cells: new Map(),
        colWidth: 48, // Excel default column, in points
        rowHeights: new Map(),
        showGridlines: true,
        visibility: "visible",
        tables: [],
        charts: [],
        selection: [],
        changed: [],
        selected: "A1",
      };
      sheets.set(name, sheet);
    }
    return sheet;
  };
  ensure("Sheet1");

  function cell(sheet: SheetData, row: number, col: number): Cell {
    const key = `${row},${col}`;
    let found = sheet.cells.get(key);
    if (!found) {
      found = blank();
      sheet.cells.set(key, found);
    }
    return found;
  }

  function createContext(): ExcelContext & { queue(job: () => void): void; flush(): void } {
    const jobs: Array<() => void> = [];
    const ctx = {
      queue(job: () => void) {
        jobs.push(job);
      },
      async sync() {
        for (const job of jobs) job();
        jobs.length = 0;
        syncCount += 1;
      },
      flush() {
        for (const job of jobs) job();
        jobs.length = 0;
      },
      workbook: {
        worksheets: {
          getActiveWorksheet: () => handle(ensure(active), ctx),
          getItemOrNullObject: (name: string) => handle(sheets.get(name) ?? null, ctx),
          add: (name: string) => {
            active = active || name;
            return handle(ensure(name), ctx);
          },
        },
      },
    };
    return ctx;
  }

  function handle(data: SheetData | null, ctx: ReturnType<typeof createContext>): ExcelSheet {
    const sheet: ExcelSheet = {
      name: data?.name ?? "",
      isNullObject: data == null,
      get showGridlines() {
        return data?.showGridlines ?? true;
      },
      set showGridlines(value: boolean) {
        if (data) data.showGridlines = value;
      },
      get visibility() {
        return data?.visibility ?? "visible";
      },
      set visibility(value: string) {
        if (data) data.visibility = value;
      },
      load(properties: string) {
        ctx.queue(() => {
          if (properties.includes("isNullObject")) sheet.isNullObject = data == null;
        });
      },
      getRangeByIndexes: (row, col, rowCount, colCount) => range(data, ctx, row, col, rowCount, colCount),
      tables: {
        add: (source, hasHeaders) => addTable(data, ctx, source, hasHeaders),
        getItem: (name) => tableHandle(data, ctx, name),
      },
      charts: {
        add: (type, source, _seriesBy) => addChart(data, ctx, type, source),
        getItem: (name) => chartHandle(data, ctx, name),
      },
      onSelectionChanged: {
        add(handler: (args: { address: string }) => void) {
          data?.selection.push((address) => handler({ address }));
        },
      },
      onChanged: {
        add(handler: (args: { address: string; details?: { value?: unknown } }) => void) {
          data?.changed.push((address, value) => handler({ address, details: { value } }));
        },
      },
    } as ExcelSheet;
    return sheet;
  }

  const fake: FakeExcel = {
    get syncCount() {
      return syncCount;
    },
    get active() {
      return active;
    },
    supports: (set, version) => excelApi18 && set === "ExcelApi" && Number(version) <= 1.8,
    run: async (batch) => batch(createContext()),
    snapshot: (name = active) => snap(ensure(name)),
    value: (name, row, col) => sheets.get(name)?.cells.get(`${row},${col}`)?.value,
    get selection() {
      return ensure(active).selected;
    },
    triggerSelection(address: string) {
      const sheet = ensure(active);
      sheet.selected = address;
      for (const handler of sheet.selection) handler(address);
    },
    triggerChanged(address: string, value: unknown) {
      const parsed = /^([A-Z]+)(\d+)$/.exec(address.replace(/.*!/, ""));
      if (parsed) {
        const col = parsed[1].split("").reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
        const row = Number(parsed[2]) - 1;
        cell(ensure(active), row, col).value = value as Cell["value"];
      }
      for (const handler of ensure(active).changed) handler(address, value);
    },
  };
  return fake;
}

const rangeSheet = new WeakMap<object, SheetData>();

function range(
  data: SheetData | null,
  ctx: { queue(job: () => void): void },
  row: number,
  col: number,
  rowCount: number,
  colCount: number,
): ExcelRange {
  const write = (fn: (cell: Cell, r: number, c: number) => void) => {
    ctx.queue(() => {
      if (!data) return;
      for (let r = row; r < row + rowCount; r++) {
        for (let c = col; c < col + colCount; c++) fn(take(data, r, c), r, c);
      }
    });
  };
  const api = {
    row,
    col,
    rowCount,
    colCount,
    format: {
      fill: {
        set color(value: string) {
          write((item) => {
            item.fill = value;
          });
        },
      },
      font: {
        set bold(value: boolean) {
          write((item) => {
            item.bold = value;
          });
        },
        set italic(value: boolean) {
          write((item) => {
            item.italic = value;
          });
        },
        set size(value: number) {
          write((item) => {
            item.size = value;
          });
        },
        set color(value: string) {
          write((item) => {
            item.color = value;
          });
        },
        set name(value: string) {
          write((item) => {
            item.name = value;
          });
        },
      },
      set horizontalAlignment(value: string) {
        write((item) => {
          item.align = value;
        });
      },
      set wrapText(value: boolean) {
        write((item) => {
          item.wrap = value;
        });
      },
      set columnWidth(value: number) {
        ctx.queue(() => {
          if (data) data.colWidth = value;
        });
      },
      set rowHeight(value: number) {
        ctx.queue(() => {
          if (!data) return;
          for (let r = row; r < row + rowCount; r++) data.rowHeights.set(r, value);
        });
      },
      borders: {
        getItem(edge: string) {
          const side = edge.replace("Edge", "").toLowerCase() as "top" | "bottom" | "left" | "right";
          return {
            style: "None",
            set color(value: string) {
              ctx.queue(() => {
                if (!data) return;
                paintBorder(data, row, col, rowCount, colCount, side, value);
              });
            },
          };
        },
      },
    },
    dataValidation: {
      set rule(value: { list?: { source: string } } | null) {
        write((item) => {
          item.validation = value?.list?.source ?? null;
        });
      },
    },
    merge() {
      ctx.queue(() => {
        if (!data) return;
        const anchor = take(data, row, col);
        anchor.mergeRows = rowCount;
        anchor.mergeCols = colCount;
        anchor.hidden = false;
        for (let r = row; r < row + rowCount; r++) {
          for (let c = col; c < col + colCount; c++) {
            if (r === row && c === col) continue;
            const covered = take(data, r, c);
            covered.hidden = true;
            covered.mergeRows = 1;
            covered.mergeCols = 1;
          }
        }
      });
    },
    unmerge() {
      write((item) => {
        item.hidden = false;
        item.mergeRows = 1;
        item.mergeCols = 1;
      });
    },
    clear() {
      ctx.queue(() => {
        if (!data) return;
        for (let r = row; r < row + rowCount; r++) {
          for (let c = col; c < col + colCount; c++) data.cells.set(`${r},${c}`, blank());
        }
      });
    },
    load(properties: string) {
      ctx.queue(() => {
        if (!data || !properties.includes("values")) return;
        const matrix: (string | number | boolean | null)[][] = [];
        for (let r = 0; r < rowCount; r++) {
          matrix[r] = [];
          for (let c = 0; c < colCount; c++) matrix[r][c] = take(data, row + r, col + c).value;
        }
        loaded = matrix;
      });
    },
    select() {
      ctx.queue(() => {
        if (!data) return;
        data.selected = toA1(row, col);
        for (const handler of data.selection) handler(data.selected);
      });
    },
  };
  let loaded: (string | number | boolean | null)[][] = [];
  Object.defineProperty(api, "values", {
    get() {
      return loaded;
    },
    set(matrix: (string | number | boolean | null)[][]) {
      ctx.queue(() => {
        if (!data) return;
        matrix.forEach((line, r) => {
          line.forEach((value, c) => {
            take(data, row + r, col + c).value = value;
          });
        });
        loaded = matrix;
      });
    },
  });
  Object.defineProperty(api, "formulas", {
    set(matrix: string[][]) {
      ctx.queue(() => {
        if (!data) return;
        matrix.forEach((line, r) => {
          line.forEach((formula, c) => {
            take(data, row + r, col + c).formula = formula;
          });
        });
      });
    },
  });
  Object.defineProperty(api, "numberFormat", {
    set(matrix: string[][]) {
      ctx.queue(() => {
        if (!data) return;
        matrix.forEach((line, r) => {
          line.forEach((fmt, c) => {
            take(data, row + r, col + c).numFmt = fmt;
          });
        });
      });
    },
  });
  if (data) rangeSheet.set(api, data);
  return api as unknown as ExcelRange;
}

function take(sheet: SheetData, row: number, col: number): Cell {
  const key = `${row},${col}`;
  let found = sheet.cells.get(key);
  if (!found) {
    found = blank();
    sheet.cells.set(key, found);
  }
  return found;
}

function paintBorder(
  sheet: SheetData,
  row: number,
  col: number,
  rowCount: number,
  colCount: number,
  side: "top" | "bottom" | "left" | "right",
  color: string,
): void {
  for (let r = row; r < row + rowCount; r++) {
    for (let c = col; c < col + colCount; c++) {
      const onEdge =
        (side === "top" && r === row) ||
        (side === "bottom" && r === row + rowCount - 1) ||
        (side === "left" && c === col) ||
        (side === "right" && c === col + colCount - 1);
      if (onEdge) take(sheet, r, c).borders[side] = color;
    }
  }
}

function addTable(
  data: SheetData | null,
  ctx: { queue(job: () => void): void },
  source: ExcelRange,
  _hasHeaders: boolean,
): ExcelTable {
  const box = source as unknown as { row: number; col: number; rowCount: number; colCount: number };
  const table: TableData = {
    name: "Table",
    row: box.row,
    col: box.col,
    rows: box.rowCount,
    cols: box.colCount,
  };
  const api = {
    set name(value: string) {
      table.name = value;
    },
    set style(_value: string) {
      ctx.queue(() => {
        if (!data) return;
        for (let c = 0; c < table.cols; c++) {
          const header = take(data, table.row, table.col + c);
          header.bold = true;
          header.fill = header.fill ?? "#E7F0EF";
        }
      });
    },
    set showTotals(value: boolean) {
      ctx.queue(() => {
        if (!data || !value) return;
        const label = take(data, table.row + table.rows, table.col);
        if (label.value == null || label.value === "") label.value = "Total";
        label.bold = true;
      });
    },
    columns: {
      getItemAt(index: number) {
        return {
          set totalsCalculation(calc: string) {
            ctx.queue(() => {
              if (!data || calc !== "Sum") return;
              let sum = 0;
              for (let r = 1; r < table.rows; r++) {
                const value = take(data, table.row + r, table.col + index).value;
                if (typeof value === "number") sum += value;
              }
              const total = take(data, table.row + table.rows, table.col + index);
              total.value = sum;
              total.bold = true;
            });
          },
        };
      },
    },
    delete() {
      ctx.queue(() => {
        if (!data) return;
        data.tables = data.tables.filter((item) => item !== table);
      });
    },
  };
  ctx.queue(() => {
    data?.tables.push(table);
  });
  return api as unknown as ExcelTable;
}

function tableHandle(data: SheetData | null, ctx: { queue(job: () => void): void }, name: string): ExcelTable {
  return {
    name,
    style: "",
    showTotals: false,
    columns: { getItemAt: () => ({ totalsCalculation: "" }) },
    delete() {
      ctx.queue(() => {
        if (!data) return;
        data.tables = data.tables.filter((table) => table.name !== name);
      });
    },
  } as ExcelTable;
}

function addChart(
  data: SheetData | null,
  ctx: { queue(job: () => void): void },
  type: string,
  source: ExcelRange,
): ExcelChart {
  const box = source as unknown as { row: number; col: number; rowCount: number; colCount: number };
  const chart: ChartData = {
    id: "chart",
    type,
    title: "",
    row: 0,
    col: 0,
    rows: 8,
    cols: 6,
    labels: [],
    series: [],
  };
  ctx.queue(() => {
    if (!data) return;
    const labels: string[] = [];
    const series: { name: string; values: number[] }[] = [];
    const width = box.colCount;
    for (let c = 1; c < width; c++) {
      const name = take(sheetOf(source), box.row, box.col + c).value;
      const values: number[] = [];
      for (let r = 1; r < box.rowCount; r++) {
        const value = take(sheetOf(source), box.row + r, box.col + c).value;
        values.push(typeof value === "number" ? value : Number(value) || 0);
        if (c === 1) labels.push(String(take(sheetOf(source), box.row + r, box.col).value ?? ""));
      }
      series.push({ name: String(name ?? `Series ${c}`), values });
    }
    chart.labels = labels;
    chart.series = series;
    data.charts.push(chart);
  });
  return {
    set name(value: string) {
      chart.id = value;
    },
    title: {
      set text(value: string) {
        chart.title = value;
      },
    },
    delete() {
      ctx.queue(() => {
        if (!data) return;
        data.charts = data.charts.filter((item) => item !== chart);
      });
    },
    setPosition(start: ExcelRange, end: ExcelRange) {
      const a = start as unknown as { row: number; col: number };
      const b = end as unknown as { row: number; col: number };
      chart.row = a.row;
      chart.col = a.col;
      chart.rows = b.row - a.row + 1;
      chart.cols = b.col - a.col + 1;
    },
  } as ExcelChart;
}

function sheetOf(source: ExcelRange): SheetData {
  const found = rangeSheet.get(source as object);
  if (!found) throw new Error("chart source range has no sheet");
  return found;
}

function chartHandle(data: SheetData | null, ctx: { queue(job: () => void): void }, name: string): ExcelChart {
  return {
    name,
    title: { text: "" },
    delete() {
      ctx.queue(() => {
        if (!data) return;
        data.charts = data.charts.filter((chart) => chart.id !== name);
      });
    },
    setPosition() {
      /* gone */
    },
  } as ExcelChart;
}

function snap(sheet: SheetData): SheetSnapshot {
  let rows = 0;
  let cols = 0;
  const cells: CellSnapshot[] = [];
  for (const [key, item] of sheet.cells) {
    const [row, col] = key.split(",").map(Number);
    rows = Math.max(rows, row + item.mergeRows);
    cols = Math.max(cols, col + item.mergeCols);
    const marked = item.value != null || item.fill || item.formula || item.hidden || Object.keys(item.borders).length > 0;
    if (!marked) continue;
    cells.push({
      row,
      col,
      text: item.value == null ? "" : String(item.value),
      fill: item.fill,
      color: item.color,
      bold: item.bold,
      italic: item.italic,
      size: item.size,
      align: item.align,
      formula: item.formula,
      numFmt: item.numFmt,
      borders: item.borders,
      mergeRows: item.mergeRows,
      mergeCols: item.mergeCols,
      hidden: item.hidden,
    });
  }
  for (const chart of sheet.charts) {
    rows = Math.max(rows, chart.row + chart.rows);
    cols = Math.max(cols, chart.col + chart.cols);
  }
  const rowHeights = Array.from({ length: rows }, (_, row) => sheet.rowHeights.get(row) ?? 20);
  return {
    name: sheet.name,
    showGridlines: sheet.showGridlines,
    colWidth: sheet.colWidth,
    rows,
    cols: Math.max(cols, 12),
    cells,
    rowHeights,
    charts: sheet.charts.map((chart) => ({ ...chart, series: chart.series.map((series) => ({ ...series })) })),
    tables: sheet.tables.map((table) => ({ ...table, rows: table.rows + 1 })),
  };
}
