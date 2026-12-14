import { ToolNotFoundError, type ToolProvider } from "@openuidev/lang-core";
import type { ExcelHost } from "../office/types";
import { parseAddress } from "../render/address";
import { shapeValues, type ShapedRange } from "./range-shape";

export interface RangeData extends ShapedRange {
  address: string;
  values: unknown[][];
  /** Number format of each column's first data cell, by header, when it is not General. */
  formats?: Record<string, string>;
}

const SALES = [
  { region: "West", rep: "Ada", amount: 42000 },
  { region: "West", rep: "Ben", amount: 31000 },
  { region: "East", rep: "Cio", amount: 28000 },
  { region: "North", rep: "Dia", amount: 19000 },
];

const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun"];
const MRR = [72000, 75400, 78100, 80300, 82100, 84200];

export const demoTools: Record<string, (args: Record<string, unknown>) => Promise<unknown>> = {
  async sales(args) {
    const region = String(args.region ?? "All");
    const rows = region === "All" ? SALES : SALES.filter((row) => row.region === region);
    return { rows };
  },
  async metrics(args) {
    const period = String(args.period ?? "30d");
    const scale = period === "90d" ? 0.9 : 1;
    return {
      period,
      mrr: Math.round(84200 * scale),
      months: MONTHS.map((month, index) => ({ month, mrr: Math.round(MRR[index] * scale) })),
    };
  },
  async save_budget(args) {
    return { ok: true, headcount: args.headcount ?? null, spend: args.spend ?? null, cash: args.cash ?? null };
  },
};

export function createTools(host: ExcelHost): ToolProvider {
  return {
    async callTool(toolName, args) {
      if (toolName === "read_range") return readRange(host, String(args.address ?? ""));
      const tool = demoTools[toolName];
      if (!tool) throw new ToolNotFoundError(toolName, [...Object.keys(demoTools), "read_range"]);
      return tool(args);
    },
  };
}

const emptyRange = (address: string): RangeData => ({ address, values: [], headers: [], types: [], rows: [] });

export async function readRange(host: ExcelHost, address: string): Promise<RangeData> {
  const parsed = parseAddress(address);
  if (!parsed) return emptyRange(address);
  const loaded = await host.run(async (context) => {
    const sheet = parsed.sheet
      ? context.workbook.worksheets.getItemOrNullObject(parsed.sheet)
      : context.workbook.worksheets.getActiveWorksheet();
    if (parsed.sheet) {
      sheet.load("isNullObject");
      await context.sync();
      if (sheet.isNullObject) return null;
    }
    const range = sheet.getRangeByIndexes(parsed.row, parsed.col, parsed.rows, parsed.cols);
    range.load("values,numberFormat");
    await context.sync();
    return { values: range.values as unknown[][], formats: range.numberFormat };
  });
  if (!loaded) return emptyRange(address);
  const shaped = shapeValues(loaded.values, loaded.formats);
  const formats: Record<string, string> = {};
  shaped.headers.forEach((header, col) => {
    const format = loaded.formats[1]?.[col];
    if (format && format !== "General" && shaped.types[col] === "number") formats[header] = format;
  });
  return { address, values: loaded.values, ...shaped, ...(Object.keys(formats).length ? { formats } : {}) };
}

/** A ToolProvider from plain functions by name. A missing name throws ToolNotFoundError, as lang-core expects. */
export function toolsFrom(record: Record<string, (args: Record<string, unknown>) => Promise<unknown>>): ToolProvider {
  return {
    async callTool(toolName, args) {
      const tool = record[toolName];
      if (!tool) throw new ToolNotFoundError(toolName, Object.keys(record));
      return tool(args ?? {});
    },
  };
}
