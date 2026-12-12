import type { ChartOp, Op, OpDiff, TableOp } from "../render/ops";
import type { RenderResult } from "../render/ops";
import { qualifyFormula } from "../render/formula";
import type { ExcelContext, ExcelHost, ExcelRange, ExcelSheet } from "./types";

const DATA_SHEET = "_openui_data";

const CHART_TYPE: Record<ChartOp["chartType"], string> = {
  bar: "BarClustered",
  column: "ColumnClustered",
  line: "Line",
  area: "Area",
  pie: "Pie",
  donut: "Doughnut",
};

function rangeOf(sheet: ExcelSheet, row: number, col: number, rows = 1, cols = 1): ExcelRange {
  return sheet.getRangeByIndexes(row, col, Math.max(rows, 1), Math.max(cols, 1));
}

function drop(sheet: ExcelSheet, op: Op): void {
  switch (op.kind) {
    case "cell":
      rangeOf(sheet, op.row, op.col).clear();
      break;
    case "merge":
      rangeOf(sheet, op.row, op.col, op.rows, op.cols).unmerge();
      break;
    case "table":
      rangeOf(sheet, op.row, op.col, 1 + op.rows.length + (op.totals ? 1 : 0), Math.max(op.headers.length, 1)).clear();
      sheet.tables.getItem(op.name).delete();
      break;
    case "chart":
      sheet.charts.getItem(op.id).delete();
      break;
    case "validation":
      rangeOf(sheet, op.row, op.col).dataValidation.rule = null;
      break;
    default:
      break;
  }
}

function writeCell(sheet: ExcelSheet, op: Extract<Op, { kind: "cell" }>): void {
  const range = rangeOf(sheet, op.row, op.col);
  range.values = [[op.value ?? ""]];
  if (op.formula) range.formulas = [[`=${op.formula.startsWith("=") ? op.formula.slice(1) : op.formula}`]];
  if (op.numFmt) range.numberFormat = [[op.numFmt]];
  if (op.fill) range.format.fill.color = op.fill;
  if (op.font) {
    if (op.font.name) range.format.font.name = op.font.name;
    if (op.font.size) range.format.font.size = op.font.size;
    if (op.font.color) range.format.font.color = op.font.color;
    range.format.font.bold = op.font.bold ?? false;
    range.format.font.italic = op.font.italic ?? false;
  }
  if (op.align) {
    range.format.horizontalAlignment = op.align === "center" ? "Center" : op.align === "right" ? "Right" : "Left";
  }
  if (op.wrap) range.format.wrapText = true;
}

function writeTable(sheet: ExcelSheet, op: TableOp): void {
  const width = Math.max(op.headers.length, 1);
  const body = [op.headers, ...op.rows.map((row) => row.map((value) => value ?? ""))];
  const range = rangeOf(sheet, op.row, op.col, body.length, width);
  range.values = body;
  const table = sheet.tables.add(range, true);
  table.name = op.name;
  table.style = "TableStyleMedium2";
  if (op.totals) {
    table.showTotals = true;
    op.numeric.forEach((numeric, index) => {
      if (numeric) table.columns.getItemAt(index).totalsCalculation = "Sum";
    });
  }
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

/**
 * Apply one diff in a single Excel.run. A helper sheet is resolved with one extra
 * sync only when the frame has charts, because a chart needs a source range.
 */
export async function applyFrame(
  host: ExcelHost,
  diff: OpDiff,
  frame: RenderResult,
  sheetName?: string,
  bind?: (sheet: ExcelSheet) => void,
): Promise<void> {
  await host.run(async (context) => {
    const sheet = await targetSheet(context, sheetName);
    bind?.(sheet);
    if (host.supports("ExcelApi", "1.8")) {
      const grid = frame.ops.find((op) => op.kind === "gridlines");
      if (grid?.kind === "gridlines" && grid.hide) sheet.showGridlines = false;
    }

    const replacing = diff.updated.filter((op) => op.kind === "table" || op.kind === "chart");
    for (const op of [...diff.removed, ...replacing]) drop(sheet, op);

    for (const op of frame.ops) {
      if (op.kind === "columns") {
        rangeOf(sheet, 0, 0, 1, op.count).format.columnWidth = op.width;
      } else if (op.kind === "rowHeight") {
        rangeOf(sheet, op.row, 0).format.rowHeight = op.height;
      }
    }

    const writing = [...diff.added, ...diff.updated];
    for (const op of writing) {
      if (op.kind === "cell") writeCell(sheet, op);
      else if (op.kind === "merge") rangeOf(sheet, op.row, op.col, op.rows, op.cols).merge();
      else if (op.kind === "border") box(rangeOf(sheet, op.row, op.col, op.rows, op.cols), op.color);
      else if (op.kind === "validation") {
        rangeOf(sheet, op.row, op.col).dataValidation.rule = {
          list: { inCellDropDown: true, source: op.list.join(",") },
        };
      } else if (op.kind === "table") writeTable(sheet, op);
    }

    const charts = writing.filter((op): op is ChartOp => op.kind === "chart");
    if (charts.length) {
      const data = await dataSheet(context);
      rangeOf(data, 0, 0, 48, 32).clear();
      let col = 0;
      for (const chart of charts) {
        const matrix = chartMatrix(chart);
        const source = rangeOf(data, 0, col, matrix.length, matrix[0]?.length ?? 1);
        source.values = matrix;
        chart.series.forEach((series, seriesIndex) => {
          series.formulas?.forEach((formula, rowIndex) => {
            if (!formula) return;
            const book = sheet.name || sheetName || "Sheet1";
            rangeOf(data, rowIndex + 1, col + 1 + seriesIndex).formulas = [[`=${qualifyFormula(formula, book)}`]];
          });
        });
        const drawn = sheet.charts.add(CHART_TYPE[chart.chartType], source, "Columns");
        drawn.name = chart.id;
        drawn.title.text = chart.title;
        drawn.setPosition(
          rangeOf(sheet, chart.row, chart.col),
          rangeOf(sheet, chart.row + chart.rows - 1, chart.col + chart.cols - 1),
        );
        col += (matrix[0]?.length ?? 1) + 1;
      }
    }

    await context.sync();
  });
}

function box(range: ExcelRange, color: string): void {
  for (const edge of ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight"]) {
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

async function dataSheet(context: ExcelContext): Promise<ExcelSheet> {
  const found = context.workbook.worksheets.getItemOrNullObject(DATA_SHEET);
  found.load("isNullObject");
  await context.sync();
  const sheet = found.isNullObject ? context.workbook.worksheets.add(DATA_SHEET) : found;
  sheet.visibility = "hidden";
  return sheet;
}
