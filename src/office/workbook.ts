import { parseAddress, qualify } from "../render/address";
import { ORDER_ADDRESS, orderMatrix } from "../runtime/orders";
import { profileColumns, shapeValues, type ColumnProfile, type ShapedRange } from "../runtime/range-shape";
import { createOwnedSheet, dataSheet, readRegistry } from "./registry";
import type { ExcelHost } from "./types";

export interface SelectionBrief extends ShapedRange {
  address: string;
  /** Data rows in the whole selection, which may be more than the sample in `rows`. */
  dataRows: number;
  /** Distinct values of text columns, and min, max and sum of number columns, over every row. */
  profile: ColumnProfile[];
  /** Number format of each column's first data cell, when it is not General. */
  formats: (string | null)[];
}

/**
 * The sample orders for the "Your data" demo. A sheet named `Data` that already holds them is
 * reused. Anything else named `Data` is the user's, so the sample goes on a new sheet instead.
 * Returns the address of the table, header included.
 */
export async function writeOrders(host: ExcelHost): Promise<string> {
  const matrix = orderMatrix();
  const width = matrix[0].length;
  const existing = await host.run(async (context) => {
    const found = context.workbook.worksheets.getItemOrNullObject("Data");
    found.load("isNullObject");
    await context.sync();
    if (found.isNullObject) return "missing" as const;
    const probe = found.getRangeByIndexes(0, 0, matrix.length, 3);
    probe.load("values");
    await context.sync();
    // Region and product, row by row. The date column is skipped: Excel stores the dates it parsed as serials.
    const same = matrix.every((row, r) => [1, 2].every((c) => probe.values[r]?.[c] === row[c]));
    return same ? ("sample" as const) : ("theirs" as const);
  });
  if (existing === "sample") return qualify("Data", `A1:${String.fromCharCode(64 + width)}${matrix.length}`);
  const name =
    existing === "missing"
      ? (await createOwnedSheet(host, { base: "Data", exact: true, kind: "data", activate: false })).name
      : (await createOwnedSheet(host, { base: "Sample orders", kind: "data", activate: false })).name;
  await host.run(async (context) => {
    const sheet = context.workbook.worksheets.getItem(name);
    const range = sheet.getRangeByIndexes(0, 0, matrix.length, width);
    range.values = matrix;
    sheet.getRangeByIndexes(0, 0, 1, width).format.font.bold = true;
    await context.sync();
  });
  return qualify(name, `A1:${String.fromCharCode(64 + width)}${matrix.length}`);
}

/** The recorded orders demo reads Data!A1:E41. Point it at wherever the sample really is. */
export function retarget(chunks: string[], address: string): string[] {
  const quoted = JSON.stringify(address).slice(1, -1);
  return chunks.map((chunk) => chunk.replaceAll(ORDER_ADDRESS, quoted));
}

/**
 * A header-plus-rows selection, or null when the selection is a single cell, a whole column, or a
 * range on a sheet this add-in drew (a click on a dashboard is not a request to chart it).
 * The sample is the first few rows; `address` and `profile` cover the whole selection.
 */
export async function describeSelection(host: ExcelHost): Promise<SelectionBrief | null> {
  return host.run(async (context) => {
    const range = context.workbook.getSelectedRange();
    range.load("address,rowCount,columnCount,rowIndex,columnIndex");
    range.worksheet.load("name,id");
    await context.sync();
    if (range.rowCount < 2 || range.columnCount < 1 || range.columnCount > 20 || range.rowCount > 5000) {
      return null;
    }
    const owned = await readRegistry(context, await dataSheet(context));
    if (owned.some((sheet) => sheet.id === range.worksheet.id && sheet.kind === "ui")) return null;
    const whole = range.worksheet.getRangeByIndexes(range.rowIndex, range.columnIndex, range.rowCount, range.columnCount);
    whole.load("values,numberFormat");
    await context.sync();
    const shaped = shapeValues(whole.values, whole.numberFormat);
    const address = qualify(range.worksheet.name, range.address);
    const formats = shaped.headers.map((_, col) => {
      const format = whole.numberFormat[1]?.[col];
      return format && format !== "General" ? format : null;
    });
    return {
      address,
      headers: shaped.headers,
      types: shaped.types,
      rows: shaped.rows.slice(0, 5),
      dataRows: range.rowCount - 1,
      profile: profileColumns(shaped),
      formats,
    };
  });
}

/** The same brief for a range a program already reads, so a follow-up knows every category. */
export async function describeRange(host: ExcelHost, address: string): Promise<SelectionBrief | null> {
  const parsed = parseAddress(address);
  if (!parsed?.sheet) return null;
  const sheetName = parsed.sheet;
  return host.run(async (context) => {
    const sheet = context.workbook.worksheets.getItemOrNullObject(sheetName);
    sheet.load("isNullObject");
    await context.sync();
    if (sheet.isNullObject) return null;
    const range = sheet.getRangeByIndexes(parsed.row, parsed.col, parsed.rows, parsed.cols);
    range.load("values,numberFormat");
    await context.sync();
    const shaped = shapeValues(range.values, range.numberFormat);
    return {
      address,
      headers: shaped.headers,
      types: shaped.types,
      rows: shaped.rows.slice(0, 5),
      dataRows: Math.max(0, parsed.rows - 1),
      profile: profileColumns(shaped),
      formats: shaped.headers.map((_, col) => {
        const format = range.numberFormat[1]?.[col];
        return format && format !== "General" ? format : null;
      }),
    };
  });
}
