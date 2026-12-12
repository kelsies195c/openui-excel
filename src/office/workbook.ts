import { qualify } from "../render/address";
import { orderMatrix } from "../runtime/orders";
import { shapeValues, type ShapedRange } from "../runtime/range-shape";
import type { ExcelHost } from "./types";

export interface SelectionBrief extends ShapedRange {
  address: string;
  /** Data rows in the whole selection, which may be more than the sample in `rows`. */
  dataRows: number;
}

/** Replace the `Data` sheet with the sample orders. Does not activate it. */
export async function writeOrders(host: ExcelHost): Promise<void> {
  const matrix = orderMatrix();
  await host.run(async (context) => {
    const found = context.workbook.worksheets.getItemOrNullObject("Data");
    found.load("isNullObject");
    await context.sync();
    const sheet = found.isNullObject ? context.workbook.worksheets.add("Data") : found;
    const range = sheet.getRangeByIndexes(0, 0, matrix.length, matrix[0].length);
    range.values = matrix;
    await context.sync();
  });
}

/** The next `OpenUI 1`, `OpenUI 2`, … sheet, created and activated. */
export async function nextDashboardSheet(host: ExcelHost): Promise<string> {
  return host.run(async (context) => {
    const sheets = context.workbook.worksheets;
    sheets.load("items/name");
    await context.sync();
    const taken = new Set(sheets.items.map((item) => item.name));
    let n = 1;
    while (taken.has(`OpenUI ${n}`)) n += 1;
    const name = `OpenUI ${n}`;
    const sheet = sheets.add(name);
    sheet.activate();
    await context.sync();
    return name;
  });
}

/**
 * A header-plus-rows selection, or null when the selection is a single cell or a whole column.
 * The sample is the first few rows; `address` is the whole selection.
 */
export async function describeSelection(host: ExcelHost): Promise<SelectionBrief | null> {
  return host.run(async (context) => {
    const range = context.workbook.getSelectedRange();
    range.load("address,rowCount,columnCount,rowIndex,columnIndex");
    range.worksheet.load("name");
    await context.sync();
    if (range.rowCount < 2 || range.columnCount < 1 || range.columnCount > 20 || range.rowCount > 5000) {
      return null;
    }
    const take = Math.min(range.rowCount, 6);
    const preview = range.worksheet.getRangeByIndexes(range.rowIndex, range.columnIndex, take, range.columnCount);
    preview.load("values,numberFormat");
    await context.sync();
    const shaped = shapeValues(preview.values, preview.numberFormat);
    const address = qualify(range.worksheet.name, range.address);
    return { address, ...shaped, dataRows: range.rowCount - 1 };
  });
}
