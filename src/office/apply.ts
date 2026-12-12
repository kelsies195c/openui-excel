import type { CellOp, ChartOp, Op, OpDiff, RenderResult, TableOp } from "../render/ops";
import { toA1 } from "../render/address";
import { qualifyFormula } from "../render/formula";
import { metricStyle, theme } from "../render/theme";
import { BLOCK, CHART_BAND, CHART_BANDS, DATA_SHEET, NotOwnedError, blockRow, dataSheet, readRegistry } from "./registry";
import type { ExcelHost, ExcelRange, ExcelSheet } from "./types";

export { DATA_SHEET };

/** Every table and chart this add-in draws starts with this, so a reset can find them. */
export const PREFIX = "OpenUI_";

/** Rows of one chart's source block. Row 0 of the block is the series header. */
const CHART_ROWS = BLOCK - 1;

const CHART_TYPE: Record<ChartOp["chartType"], string> = {
  bar: "BarClustered",
  column: "ColumnClustered",
  line: "Line",
  area: "Area",
  pie: "Pie",
  donut: "Doughnut",
};

/** Where a program is drawn: an owned sheet, addressed by id so a rename does not break it. */
export interface DrawTarget {
  id: string;
  name: string;
  slot: number;
}

export function chartName(op: ChartOp): string {
  return `${PREFIX}${op.id.replace(/[^A-Za-z0-9_]/g, "_")}`;
}

function rangeOf(sheet: ExcelSheet, row: number, col: number, rows = 1, cols = 1): ExcelRange {
  return sheet.getRangeByIndexes(row, col, Math.max(rows, 1), Math.max(cols, 1));
}

function tableHeight(op: TableOp): number {
  return 1 + op.rows.length + (op.totals ? 1 : 0);
}

/**
 * Clear what an earlier render left on an owned sheet: its OpenUI_* tables and charts, the rows it
 * drew, and its own chart block on the helper sheet. Other sheets and other blocks are untouched.
 * Throws NotOwnedError for a sheet the add-in did not create.
 */
export async function resetSheet(host: ExcelHost, id: string): Promise<DrawTarget> {
  return host.run(async (context) => {
    const data = await dataSheet(context);
    const owned = (await readRegistry(context, data)).find((entry) => entry.id === id);
    if (!owned) throw new NotOwnedError(id);
    const sheet = context.workbook.worksheets.getItem(id);
    sheet.tables.load("items/name");
    sheet.charts.load("items/name");
    await context.sync();

    const hadOwn =
      sheet.tables.items.some((table) => table.name.startsWith(PREFIX)) ||
      sheet.charts.items.some((chart) => chart.name.startsWith(PREFIX));
    for (const table of sheet.tables.items) if (table.name.startsWith(PREFIX)) table.delete();
    for (const chart of sheet.charts.items) if (chart.name.startsWith(PREFIX)) chart.delete();
    const height = owned.rows > 0 ? owned.rows + 2 : hadOwn ? 200 : 0;
    if (height > 0) {
      const region = rangeOf(sheet, 0, 0, height, theme.cols + 4);
      region.unmerge();
      region.clear();
      region.dataValidation.clear();
      region.format.useStandardHeight = true;
    }
    rangeOf(data, blockRow(owned.slot), 0, BLOCK, CHART_BAND * CHART_BANDS).clear();
    await context.sync();
    return { id, name: owned.name, slot: owned.slot };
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

/**
 * Text Excel would turn into something else: "+1" becomes 1, "3/4" a date, "=x" a formula.
 * Such cells get the text format first, so the sheet shows what the program said.
 */
export function coercible(value: string): boolean {
  const text = value.trim();
  if (!text) return false;
  if (/^[+\-=@]/.test(text)) return true;
  if (Number.isFinite(Number(text.replace(/[$,%\s]/g, ""))) && /\d/.test(text)) return true;
  const month = "(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\\.?";
  return (
    /^\d{1,4}[/-]\d{1,2}([/-]\d{1,4})?$/.test(text) ||
    /^\d{1,2}:\d{2}/.test(text) ||
    // "Dec 14", "14 Dec", "December 14, 2026": Excel would make these dates.
    new RegExp(`^${month}[\\s-]+\\d{1,4}(,?\\s*\\d{2,4})?$`, "i").test(text) ||
    new RegExp(`^\\d{1,2}[\\s-]+${month}([\\s-]+\\d{2,4})?$`, "i").test(text)
  );
}

function writeCell(sheet: ExcelSheet, op: CellOp): void {
  const range = rangeOf(sheet, op.row, op.col);
  const literal = typeof op.value === "string" && !op.formula && coercible(op.value);
  // The format goes first: a text cell must already be text when the value lands.
  range.numberFormat = [[literal ? "@" : (op.numFmt ?? "General")]];
  // The value is lang-core's answer; the formula replaces it so the saved workbook keeps calculating.
  range.values = [[op.value ?? ""]];
  if (op.formula) range.formulas = [[`=${op.formula.startsWith("=") ? op.formula.slice(1) : op.formula}`]];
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

/** Table names are unique in the workbook, so each sheet gets its own suffix. */
export function excelTableName(sheetName: string, opName: string): string {
  const sheet = sheetName.replace(/[^A-Za-z0-9]/g, "");
  if (!sheet) return opName;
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
    a.formats.every((format, index) => format === b.formats[index]) &&
    a.summary.every((kind, index) => kind === b.summary[index])
  );
}

/** Rewrite the body of a table that did not move or change size. */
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

/**
 * Create the table, with its totals row and number formats.
 *
 * The totals row is plain cells under the table, written before the table exists. Two Excel
 * behaviours force this: Table.showTotals is refused whenever a merged range sits anywhere below
 * the table's columns (a sheet layout nearly always has one), and a value written under a table
 * after it exists is pulled into the table by auto-expansion. SUBTOTAL 109/101 over the body still
 * skips rows a filter hides.
 */
function writeTable(sheet: ExcelSheet, op: TableOp, sheetName: string): void {
  const width = Math.max(op.headers.length, 1);
  const name = excelTableName(sheetName, op.name);
  const body = [op.headers, ...op.rows.map((row) => row.map((value) => value ?? ""))];
  const range = rangeOf(sheet, op.row, op.col, body.length, width);
  const first = op.row + 1;
  const count = op.rows.length;
  op.formats.forEach((format, index) => {
    if (count === 0) return;
    // Text columns stay text: a "+1" or a "3/4" in a label column is not a number.
    const literal = format === null && op.rows.some((row) => typeof row[index] === "string" && coercible(String(row[index])));
    const shown = format ?? (literal ? "@" : null);
    if (!shown) return;
    const height = count + (op.totals ? 1 : 0);
    rangeOf(sheet, first, op.col + index, height, 1).numberFormat = Array.from({ length: height }, () => [shown]);
  });
  range.values = body;
  if (op.totals) {
    const row = rangeOf(sheet, first + count, op.col, 1, width);
    const label = op.summary.some((kind) => kind === "sum") ? "Total" : "Average";
    row.formulas = [
      op.summary.map((kind, index) => {
        if (kind && count > 0) {
          const column = toA1(first, op.col + index).replace(/\d+$/, "");
          return `=SUBTOTAL(${kind === "sum" ? 109 : 101},${column}${first + 1}:${column}${first + count})`;
        }
        return index === 0 ? label : "";
      }),
    ];
    row.format.font.bold = true;
    row.format.font.color = theme.colors.ink;
    row.format.fill.color = theme.colors.totals;
    const top = row.format.borders.getItem("EdgeTop");
    top.style = "Double";
    top.color = theme.colors.accent;
  }
  const table = sheet.tables.add(range, true);
  table.name = name;
  table.style = "TableStyleLight9";
  // Name the header colors ourselves, so the table matches the theme whatever the built-in style does.
  styleHeader(sheet, op);
}

function chartMatrix(op: ChartOp): (string | number)[][] {
  const header: (string | number)[] = ["", ...op.series.map((series) => series.name)];
  const height = Math.max(op.labels.length, ...op.series.map((series) => series.values.length), 0);
  const rows: (string | number)[][] = [];
  for (let index = 0; index < height; index++) {
    rows.push([
      op.labels[index] ?? "",
      ...op.series.map((series) => series.values[index] ?? ""),
    ]);
  }
  return [header, ...rows];
}

/** Excel draws bar categories bottom up. Writing them reversed keeps the table's order top down. */
function rowOrder(op: ChartOp, count: number): number[] {
  const order = Array.from({ length: count }, (_, index) => index);
  return op.chartType === "bar" ? order.reverse() : order;
}

/**
 * Write a chart's source block on the helper sheet, inside the sheet's own slot.
 * Series that map to bound cells become formulas.
 */
function writeChartData(data: ExcelSheet, op: ChartOp, band: number, target: DrawTarget): ExcelRange {
  const top = blockRow(target.slot);
  const col = band * CHART_BAND;
  const matrix = chartMatrix(op).slice(0, CHART_ROWS);
  const width = Math.min(matrix[0]?.length ?? 1, CHART_BAND - 1);
  rangeOf(data, top, col, BLOCK, CHART_BAND).clear();
  const source = rangeOf(data, top, col, matrix.length, width);
  const order = rowOrder(op, matrix.length - 1);
  const body = order.map((index) => matrix[index + 1].slice(0, width));
  order.forEach((index, at) => {
    op.series.forEach((series, seriesIndex) => {
      const formula = series.formulas?.[index];
      if (formula && seriesIndex + 1 < width) body[at][seriesIndex + 1] = `=${qualifyFormula(formula, target.name)}`;
    });
  });
  // Labels are text, so "2024" or "Q1" stays the category it was.
  if (body.length) rangeOf(data, top + 1, col, body.length, 1).numberFormat = body.map(() => ["@"]);
  source.formulas = [matrix[0].slice(0, width), ...body];
  // Axis labels follow the source format: $84,200 rather than 84200.
  op.series.slice(0, width - 1).forEach((series, index) => {
    if (body.length === 0) return;
    const largest = Math.max(0, ...series.values.map(Math.abs));
    const format = series.format ?? metricStyle(series.name || op.title, largest).numFmt;
    rangeOf(data, top + 1, col + 1 + index, body.length, 1).numberFormat = body.map(() => [format]);
  });
  return source;
}

type Chart = ReturnType<ExcelSheet["charts"]["getItem"]>;

/** Pie and doughnut charts have no axes. Excel refuses an axis property on them. */
function hasAxes(type: ChartOp["chartType"]): boolean {
  return type !== "pie" && type !== "donut";
}

function placeChart(sheet: ExcelSheet, op: ChartOp, chart: Chart): void {
  chart.title.text = op.title;
  chart.setPosition(rangeOf(sheet, op.row, op.col), rangeOf(sheet, op.row + op.rows - 1, op.col + op.cols - 1));
  chart.legend.visible = op.series.length > 1 || !hasAxes(op.chartType);
}

function styleAxes(op: ChartOp, chart: Chart): void {
  if (!hasAxes(op.chartType)) return;
  // Keep the category labels at the bottom when a series goes below zero.
  chart.axes.categoryAxis.tickLabelPosition = "Low";
  const values = op.series.flatMap((series) => series.values);
  if (values.length && values.every((value) => value >= 0)) chart.axes.valueAxis.minimum = 0;
}

/** Series colors only stick after the chart exists, so this runs in a second sync. */
function colorChart(chart: Chart, op: ChartOp): void {
  const palette = theme.colors.series;
  if (op.chartType === "pie" || op.chartType === "donut") {
    // One series, one color per slice.
    const slices = chart.series.getItemAt(0).points;
    op.labels.forEach((_, index) => {
      slices.getItemAt(index).format.fill.setSolidColor(palette[index % palette.length]);
    });
    return;
  }
  op.series.forEach((_, index) => {
    const color = palette[index % palette.length];
    const point = chart.series.getItemAt(index);
    // A line series has no fill. setSolidColor throws on Excel on the web.
    if (op.chartType === "line") point.format.line.color = color;
    else point.format.fill.setSolidColor(color);
  });
}

/** Column widths in points, grouped so equal neighbours are one call. */
function writeWidths(sheet: ExcelSheet, widths: number[]): void {
  let start = 0;
  for (let index = 1; index <= widths.length; index++) {
    if (index < widths.length && widths[index] === widths[start]) continue;
    rangeOf(sheet, 0, start, 1, index - start).format.columnWidth = widths[start];
    start = index;
  }
}

/**
 * Apply one diff to an owned sheet. Usually one sync. A frame that deletes a table syncs after the
 * delete, and a frame that creates a table syncs before its totals row, because Excel on the web
 * refuses both in one batch. Unchanged ops are not touched.
 */
export async function applyFrame(
  host: ExcelHost,
  diff: OpDiff,
  frame: RenderResult,
  target: DrawTarget,
  bind?: (sheet: ExcelSheet) => void,
): Promise<void> {
  const sheetName = target.name;
  await host.run(async (context) => {
    const sheet = context.workbook.worksheets.getItem(target.id);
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
    let deletedTable = false;
    for (const op of diff.removed) {
      if (op.kind === "table" && inPlace.has(op.name)) continue;
      if (op.kind === "table") deletedTable = true;
      if (op.kind === "merge" || op.kind === "table" || op.kind === "chart") drop(sheet, op, sheetName);
    }
    for (const op of diff.removed) {
      if (op.kind !== "merge" && op.kind !== "table" && op.kind !== "chart") drop(sheet, op, sheetName);
    }

    const writing = [...diff.added, ...diff.updated];
    const newTables = writing.filter((op): op is TableOp => op.kind === "table" && !inPlace.has(op.name));
    // A table that moved: delete it and sync before it is added again where it now belongs.
    if (deletedTable && newTables.length > 0) await context.sync();

    for (const op of writing) {
      if (op.kind === "columns") writeWidths(sheet, op.widths);
      else if (op.kind === "fill") rangeOf(sheet, op.row, op.col, op.rows, op.cols).format.fill.color = op.color;
      else if (op.kind === "rowHeight") rangeOf(sheet, op.row, 0).format.rowHeight = op.height;
      else if (op.kind === "gridlines") {
        if (op.hide && host.supports("ExcelApi", "1.8")) sheet.showGridlines = false;
      }
    }
    // A card's fill is redrawn as it grows and would cover a table header written in an earlier frame.
    if (writing.some((op) => op.kind === "fill")) {
      for (const op of frame.ops) if (op.kind === "table" && !newTables.includes(op)) styleHeader(sheet, op);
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
    const restyled: { op: ChartOp; hop: boolean }[] = [];
    if (writing.some((op) => op.kind === "chart")) {
      // Every chart keeps the band of its position in the frame, inside this sheet's block.
      // Rewrite all bands when one changes, so a chart that moved band still points at its own numbers.
      const fresh = new Set(diff.added.filter((op) => op.kind === "chart").map((op) => opId(op)));
      const changed = new Set(diff.updated.filter((op) => op.kind === "chart").map((op) => opId(op)));
      const retyped = diff.retyped ?? {};
      const charts = frame.ops.filter((op): op is ChartOp => op.kind === "chart").slice(0, CHART_BANDS);
      charts.forEach((op, band) => {
        const source = writeChartData(data, op, band, target);
        if (fresh.has(op.id)) {
          const chart = sheet.charts.add(CHART_TYPE[op.chartType], source, "Columns");
          chart.name = chartName(op);
          placeChart(sheet, op, chart);
          styleAxes(op, chart);
        } else {
          const chart = sheet.charts.getItem(chartName(op));
          chart.setData(source, "Columns");
          const previous = retyped[op.id];
          if (previous) {
            // A pie or donut turned into a chart with axes goes through a column chart first (below).
            const hop = hasAxes(op.chartType) && !hasAxes(previous);
            chart.chartType = hop ? CHART_TYPE.column : CHART_TYPE[op.chartType];
            placeChart(sheet, op, chart);
            restyled.push({ op, hop });
          } else if (changed.has(op.id)) {
            placeChart(sheet, op, chart);
            styleAxes(op, chart);
          }
        }
      });
    }
    data.getRangeByIndexes(target.slot, 1, 1, 2).values = [[sheetName, frame.region.rows]];
    if (host.supports("ExcelApi", "1.2")) sheet.freezePanes.freezeRows(1);
    await context.sync();

    // A chart that changed type gets its axes only after the change has synced, and only when the
    // new type has axes. Excel on the web refuses ChartAxis.minimum on a bar that was a pie or a
    // donut a moment ago, even after a sync, unless it went through a column chart on the way.
    const hops = restyled.filter((item) => item.hop && item.op.chartType !== "column");
    if (hops.length > 0) {
      for (const { op } of hops) sheet.charts.getItem(chartName(op)).chartType = CHART_TYPE[op.chartType];
      await context.sync();
    }
    const axed = restyled.filter((item) => hasAxes(item.op.chartType));
    if (axed.length > 0) {
      for (const { op } of axed) styleAxes(op, sheet.charts.getItem(chartName(op)));
      try {
        await context.sync();
      } catch {
        // Like colors, axes are cosmetic. A chart Excel will not restyle keeps its own axes.
      }
    }

    const charts = writing.filter((op): op is ChartOp => op.kind === "chart");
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

/** Scroll an owned sheet to the top and select A1, so a finished draw is seen from its title. */
export async function showTop(host: ExcelHost, id: string): Promise<void> {
  await host.run(async (context) => {
    const sheet = context.workbook.worksheets.getItem(id);
    sheet.activate();
    sheet.getRangeByIndexes(0, 0, 1, 1).select();
    await context.sync();
  });
}

/** Office.js errors carry a code and the failing call. Show both. */
export function describeError(error: unknown): string {
  if (!(error instanceof Error)) return String(error);
  const info = (error as Error & { code?: string; debugInfo?: { errorLocation?: string; message?: string } });
  const where = info.debugInfo?.errorLocation ? ` at ${info.debugInfo.errorLocation}` : "";
  const code = info.code && !error.message.includes(info.code) ? ` (${info.code})` : "";
  return `${error.message}${code}${where}`;
}
