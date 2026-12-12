import type { CellOp, ChartOp, Op, OpDiff, RenderResult, TableOp } from "../render/ops";
import { qualifyFormula } from "../render/formula";
import { metricStyle, theme } from "../render/theme";
import type { ExcelContext, ExcelHost, ExcelRange, ExcelSheet } from "./types";

export const DATA_SHEET = "_openui_data";
/** Every table and chart this add-in draws starts with this, so a reset can find them. */
export const PREFIX = "OpenUI_";

/** Chart data blocks on the helper sheet: row 0 holds the drawn region, each chart owns a column band. */
const CHART_BAND = 10;
const CHART_ROWS = 200;

const CHART_TYPE: Record<ChartOp["chartType"], string> = {
  bar: "BarClustered",
  column: "ColumnClustered",
  line: "Line",
  area: "Area",
  pie: "Pie",
  donut: "Doughnut",
};

export function chartName(op: ChartOp): string {
  return `${PREFIX}${op.id.replace(/[^A-Za-z0-9_]/g, "")}`;
}

function rangeOf(sheet: ExcelSheet, row: number, col: number, rows = 1, cols = 1): ExcelRange {
  return sheet.getRangeByIndexes(row, col, Math.max(rows, 1), Math.max(cols, 1));
}

function tableHeight(op: TableOp): number {
  return 1 + op.rows.length + (op.totals ? 1 : 0);
}

/**
 * Clear what an earlier render left on the target sheet: tables and charts named OpenUI_*, and the
 * region recorded on the helper sheet. Makes sure the helper sheet exists. Returns the sheet name so
 * later frames can address it with getItem and no extra sync. Runs once per program (3 syncs).
 */
export async function resetSheet(host: ExcelHost, sheetName?: string): Promise<string> {
  return host.run(async (context) => {
    const sheet = await targetSheet(context, sheetName);
    const data = context.workbook.worksheets.getItemOrNullObject(DATA_SHEET);
    data.load("isNullObject");
    sheet.load("name");
    sheet.tables.load("items/name");
    sheet.charts.load("items/name");
    await context.sync();

    let rows = 0;
    if (!data.isNullObject) {
      const meta = rangeOf(data, 0, 0, 1, 3);
      meta.load("values");
      await context.sync();
      const [tag, owner, count] = meta.values[0] ?? [];
      if (tag === "openui" && owner === sheet.name) rows = Number(count) || 0;
    }

    const hadOwn =
      sheet.tables.items.some((table) => table.name.startsWith(PREFIX)) ||
      sheet.charts.items.some((chart) => chart.name.startsWith(PREFIX));
    for (const table of sheet.tables.items) if (table.name.startsWith(PREFIX)) table.delete();
    for (const chart of sheet.charts.items) if (chart.name.startsWith(PREFIX)) chart.delete();
    // The helper sheet remembers one owner. After a draw on another sheet that memory no longer
    // names this one, but its charts are still here. Clear the grid so the next program is not
    // written on top of the last one.
    const height = rows > 0 ? rows : hadOwn ? 200 : 0;
    if (height > 0) {
      const region = rangeOf(sheet, 0, 0, height, theme.cols);
      region.unmerge();
      region.clear();
      region.dataValidation.clear();
      region.format.useStandardHeight = true;
    }
    if (data.isNullObject) {
      context.workbook.worksheets.add(DATA_SHEET).visibility = "hidden";
    } else {
      rangeOf(data, 0, 0, CHART_ROWS, CHART_BAND * 8).clear();
    }
    await context.sync();
    return sheet.name;
  });
}

function drop(sheet: ExcelSheet, op: Op, sheetName: string): void {
  switch (op.kind) {
    case "cell":
      rangeOf(sheet, op.row, op.col).clear();
      break;
    case "merge":
      rangeOf(sheet, op.row, op.col, op.rows, op.cols).unmerge();
      break;
    case "border":
      for (const edge of EDGES) rangeOf(sheet, op.row, op.col, op.rows, op.cols).format.borders.getItem(edge).style = "None";
      break;
    case "fill":
      rangeOf(sheet, op.row, op.col, op.rows, op.cols).format.fill.color = theme.colors.paper;
      break;
    case "rowHeight":
      rangeOf(sheet, op.row, 0).format.useStandardHeight = true;
      break;
    case "table": {
      sheet.tables.getItem(excelTableName(sheetName, op.name)).delete();
      const body = rangeOf(sheet, op.row, op.col, tableHeight(op), Math.max(op.headers.length, 1));
      body.unmerge();
      body.clear();
      break;
    }
    case "chart":
      sheet.charts.getItem(chartName(op)).delete();
      break;
    case "validation":
      rangeOf(sheet, op.row, op.col).dataValidation.clear();
      break;
    default:
      break;
  }
}

const ALIGN = { left: "Left", center: "Center", right: "Right" } as const;

function writeCell(sheet: ExcelSheet, op: CellOp): void {
  const range = rangeOf(sheet, op.row, op.col);
  // The value is lang-core's answer; the formula replaces it so the saved workbook keeps calculating.
  range.values = [[op.value ?? ""]];
  if (op.formula) range.formulas = [[`=${op.formula.startsWith("=") ? op.formula.slice(1) : op.formula}`]];
  range.numberFormat = [[op.numFmt ?? "General"]];
  if (op.fill) range.format.fill.color = op.fill;
  if (op.font) {
    const font = range.format.font;
    if (op.font.name) font.name = op.font.name;
    if (op.font.size) font.size = op.font.size;
    if (op.font.color) font.color = op.font.color;
    font.bold = op.font.bold ?? false;
    font.italic = op.font.italic ?? false;
  }
  if (op.align) range.format.horizontalAlignment = ALIGN[op.align];
  if (op.wrap) range.format.wrapText = true;
}

/** Escape a header for a structured reference: ' [ ] # need a leading '. */
function columnRef(header: string): string {
  return header.replace(/(['[\]#])/g, "'$1");
}

/** Table names are unique in the workbook, so a second sheet cannot reuse `OpenUI_table`. */
function excelTableName(sheetName: string, opName: string): string {
  const sheet = sheetName.replace(/[^A-Za-z0-9]/g, "");
  if (!sheet || sheet === "Sheet1") return opName;
  return `${opName}_${sheet}`.slice(0, 250);
}

function sameTableShape(a: TableOp, b: TableOp): boolean {
  return (
    a.row === b.row &&
    a.col === b.col &&
    a.totals === b.totals &&
    a.rows.length === b.rows.length &&
    a.headers.length === b.headers.length &&
    a.headers.every((header, index) => header === b.headers[index]) &&
    a.formats.length === b.formats.length &&
    a.formats.every((format, index) => format === b.formats[index])
  );
}

/** Rewrite the body of a table that did not move or change size. Recreating it makes Excel throw on showTotals. */
function updateTable(sheet: ExcelSheet, op: TableOp): void {
  const width = Math.max(op.headers.length, 1);
  if (op.rows.length === 0) return;
  const values = op.rows.map((row) => row.map((value) => value ?? ""));
  rangeOf(sheet, op.row + 1, op.col, values.length, width).values = values;
}

function styleHeader(sheet: ExcelSheet, op: TableOp): void {
  const head = rangeOf(sheet, op.row, op.col, 1, Math.max(op.headers.length, 1));
  head.format.fill.color = theme.colors.accent;
  head.format.font.color = theme.colors.accentInk;
  head.format.font.bold = true;
}

function writeTable(sheet: ExcelSheet, op: TableOp, sheetName: string): void {
  const width = Math.max(op.headers.length, 1);
  const name = excelTableName(sheetName, op.name);
  const body = [op.headers, ...op.rows.map((row) => row.map((value) => value ?? ""))];
  const range = rangeOf(sheet, op.row, op.col, body.length, width);
  range.values = body;
  const table = sheet.tables.add(range, true);
  table.name = name;
  table.style = "TableStyleLight9";
  // Name the header colors ourselves, so the table matches the theme whatever the built-in style does.
  styleHeader(sheet, op);
  if (op.totals) {
    table.showTotals = true;
    // Excel's own totals row puts a SUM in the last column. Say what each column needs instead.
    table.getTotalRowRange().formulas = [
      op.headers.map((header, index) => {
        const kind = op.summary[index];
        if (kind) return `=SUBTOTAL(${kind === "sum" ? 109 : 101},${name}[${columnRef(header)}])`;
        return index === 0 ? "Total" : "";
      }),
    ];
  }
  const height = op.rows.length + (op.totals ? 1 : 0);
  op.formats.forEach((format, index) => {
    if (!format || height === 0) return;
    rangeOf(sheet, op.row + 1, op.col + index, height, 1).numberFormat = Array.from({ length: height }, () => [format]);
  });
}

function chartMatrix(op: ChartOp): (string | number)[][] {
  const header: (string | number)[] = ["", ...op.series.map((series) => series.name)];
  const height = Math.max(op.labels.length, ...op.series.map((series) => series.values.length), 0);
  const rows: (string | number)[][] = [header];
  for (let index = 0; index < height; index++) {
    rows.push([
      op.labels[index] ?? "",
      ...op.series.map((series) => series.values[index] ?? ""),
    ]);
  }
  return rows;
}

/** Write a chart's source block on the helper sheet. Series that map to bound cells become formulas. */
function writeChartData(data: ExcelSheet, op: ChartOp, band: number, book: string): ExcelRange {
  const col = band * CHART_BAND;
  const matrix = chartMatrix(op).slice(0, CHART_ROWS - 1);
  const width = Math.min(matrix[0]?.length ?? 1, CHART_BAND - 1);
  rangeOf(data, 1, col, CHART_ROWS - 1, CHART_BAND).clear();
  const source = rangeOf(data, 1, col, matrix.length, width);
  const formulas: (string | number)[][] = matrix.map((line) => line.slice(0, width));
  op.series.forEach((series, seriesIndex) => {
    series.formulas?.forEach((formula, rowIndex) => {
      if (formula && formulas[rowIndex + 1]) {
        formulas[rowIndex + 1][seriesIndex + 1] = `=${qualifyFormula(formula, book)}`;
      }
    });
  });
  source.formulas = formulas;
  // Axis labels follow the source format: $84,200 rather than 84200.
  op.series.slice(0, width - 1).forEach((series, index) => {
    if (matrix.length < 2) return;
    const largest = Math.max(0, ...series.values.map(Math.abs));
    const format = metricStyle(series.name || op.title, largest).numFmt;
    rangeOf(data, 2, col + 1 + index, matrix.length - 1, 1).numberFormat = matrix.slice(1).map(() => [format]);
  });
  return source;
}

function placeChart(sheet: ExcelSheet, op: ChartOp, chart: ReturnType<ExcelSheet["charts"]["getItem"]>): void {
  chart.title.text = op.title;
  chart.setPosition(rangeOf(sheet, op.row, op.col), rangeOf(sheet, op.row + op.rows - 1, op.col + op.cols - 1));
  const many = op.series.length > 1 || op.chartType === "pie" || op.chartType === "donut";
  chart.legend.visible = many;
  // Keep the category labels at the bottom when a series goes below zero.
  if (op.chartType !== "pie" && op.chartType !== "donut") chart.axes.categoryAxis.tickLabelPosition = "Low";
}

/** Series colors only stick after the chart exists, so this runs in a second sync. */
function colorChart(chart: ReturnType<ExcelSheet["charts"]["getItem"]>, op: ChartOp): void {
  if (op.chartType === "pie" || op.chartType === "donut") {
    // One series, one color per slice.
    const slices = chart.series.getItemAt(0).points;
    op.labels.forEach((_, index) => {
      slices.getItemAt(index).format.fill.setSolidColor(theme.colors.series[index % theme.colors.series.length]);
    });
    return;
  }
  op.series.forEach((_, index) => {
    const color = theme.colors.series[index % theme.colors.series.length];
    const point = chart.series.getItemAt(index);
    // A line series has no fill. setSolidColor throws on Excel on the web.
    if (op.chartType === "line") point.format.line.color = color;
    else point.format.fill.setSolidColor(color);
  });
}

/**
 * Apply one diff in a single Excel.run with a single sync. The sheet is addressed by name, so no
 * load is needed. Unchanged ops are not touched.
 */
export async function applyFrame(
  host: ExcelHost,
  diff: OpDiff,
  frame: RenderResult,
  sheetName: string,
  bind?: (sheet: ExcelSheet) => void,
): Promise<void> {
  await host.run(async (context) => {
    const sheet = context.workbook.worksheets.getItem(sheetName);
    bind?.(sheet);

    const previousTable = new Map<string, TableOp>();
    for (const op of diff.removed) if (op.kind === "table") previousTable.set(op.name, op);
    const inPlace = new Set<string>();
    for (const op of diff.updated) {
      if (op.kind !== "table") continue;
      const previous = previousTable.get(op.name);
      if (previous && sameTableShape(previous, op)) inPlace.add(op.name);
    }

    // Unmerge and delete tables before clearing cells. Excel refuses Range.clear on a merge or a table body.
    for (const op of diff.removed) {
      if (op.kind === "table" && inPlace.has(op.name)) continue;
      if (op.kind === "merge" || op.kind === "table" || op.kind === "chart") drop(sheet, op, sheetName);
    }
    for (const op of diff.removed) {
      if (op.kind !== "merge" && op.kind !== "table" && op.kind !== "chart") drop(sheet, op, sheetName);
    }

    const writing = [...diff.added, ...diff.updated];
    for (const op of writing) {
      if (op.kind === "columns") rangeOf(sheet, 0, 0, 1, op.count).format.columnWidth = op.width;
      else if (op.kind === "fill") rangeOf(sheet, op.row, op.col, op.rows, op.cols).format.fill.color = op.color;
      else if (op.kind === "rowHeight") rangeOf(sheet, op.row, 0).format.rowHeight = op.height;
      else if (op.kind === "gridlines") {
        if (op.hide && host.supports("ExcelApi", "1.8")) sheet.showGridlines = false;
      }
    }
    // A card's fill is redrawn as it grows and would cover a table header written in an earlier frame.
    if (writing.some((op) => op.kind === "fill")) {
      for (const op of frame.ops) if (op.kind === "table") styleHeader(sheet, op);
    }
    for (const op of writing) {
      if (op.kind === "cell") writeCell(sheet, op);
      else if (op.kind === "merge") rangeOf(sheet, op.row, op.col, op.rows, op.cols).merge();
      else if (op.kind === "border") box(rangeOf(sheet, op.row, op.col, op.rows, op.cols), op.color);
      else if (op.kind === "validation") {
        const cell = rangeOf(sheet, op.row, op.col);
        cell.dataValidation.clear();
        cell.dataValidation.rule = { list: { inCellDropDown: true, source: op.list.join(",") } };
      } else if (op.kind === "table") {
        if (inPlace.has(op.name)) updateTable(sheet, op);
        else writeTable(sheet, op, sheetName);
      }
    }

    const data = context.workbook.worksheets.getItem(DATA_SHEET);
    if (writing.some((op) => op.kind === "chart")) {
      // Every chart keeps the band of its position in the frame. Rewrite all bands when one changes,
      // so a chart that moved band still points at its own numbers.
      const fresh = new Set(diff.added.filter((op) => op.kind === "chart").map((op) => opId(op)));
      const changed = new Set(diff.updated.filter((op) => op.kind === "chart").map((op) => opId(op)));
      const charts = frame.ops.filter((op): op is ChartOp => op.kind === "chart");
      charts.forEach((op, band) => {
        const source = writeChartData(data, op, band, sheetName);
        if (fresh.has(op.id)) {
          const chart = sheet.charts.add(CHART_TYPE[op.chartType], source, "Columns");
          chart.name = chartName(op);
          placeChart(sheet, op, chart);
        } else {
          const chart = sheet.charts.getItem(chartName(op));
          chart.setData(source, "Columns");
          if (changed.has(op.id)) {
            chart.chartType = CHART_TYPE[op.chartType];
            placeChart(sheet, op, chart);
          }
        }
      });
    }
    data.getRangeByIndexes(0, 0, 1, 3).values = [["openui", sheetName, frame.region.rows]];
    if (host.supports("ExcelApi", "1.2")) sheet.freezePanes.freezeRows(1);

    await context.sync();
    const charts = [...diff.added, ...diff.updated].filter((op): op is ChartOp => op.kind === "chart");
    if (charts.length > 0) {
      for (const op of charts) colorChart(sheet.charts.getItem(chartName(op)), op);
      try {
        await context.sync();
      } catch {
        // Colors are cosmetic. A chart whose series differ from the program keeps Excel's own colors.
      }
    }
  });
}

function opId(op: Op): string {
  return op.kind === "chart" ? op.id : "";
}

const EDGES = ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight"];

function box(range: ExcelRange, color: string): void {
  for (const edge of EDGES) {
    const border = range.format.borders.getItem(edge);
    border.style = "Continuous";
    border.color = color;
  }
}

async function targetSheet(context: ExcelContext, name?: string): Promise<ExcelSheet> {
  if (!name) return context.workbook.worksheets.getActiveWorksheet();
  const found = context.workbook.worksheets.getItemOrNullObject(name);
  found.load("isNullObject");
  await context.sync();
  return found.isNullObject ? context.workbook.worksheets.add(name) : found;
}

/** Office.js errors carry a code and the failing call. Show both. */
export function describeError(error: unknown): string {
  if (!(error instanceof Error)) return String(error);
  const info = (error as Error & { code?: string; debugInfo?: { errorLocation?: string; message?: string } });
  const where = info.debugInfo?.errorLocation ? ` at ${info.debugInfo.errorLocation}` : "";
  const code = info.code && !error.message.includes(info.code) ? ` (${info.code})` : "";
  return `${error.message}${code}${where}`;
}
