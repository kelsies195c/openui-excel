export type ColumnType = "number" | "string" | "date";

export interface ShapedRange {
  headers: string[];
  types: ColumnType[];
  rows: Record<string, unknown>[];
}

function isDateFormat(format: string | undefined): boolean {
  if (!format) return false;
  return /[yd]/i.test(format) && !/[0#]/.test(format);
}

/** Excel's 1900 date system, including the fictional leap day, via the UTC epoch it lines up with. */
function excelDate(serial: number): string {
  const utc = Date.UTC(1899, 11, 30) + Math.round(serial) * 86400000;
  return new Date(utc).toISOString().slice(0, 10);
}

function kindOf(value: unknown, format?: string): ColumnType | "empty" {
  if (value == null || value === "") return "empty";
  if (typeof value === "number" && isDateFormat(format)) return "date";
  if (typeof value === "string" && /^\d{4}-\d{2}-\d{2}/.test(value)) return "date";
  if (typeof value === "number") return "number";
  if (typeof value === "string" && value.trim() !== "" && Number.isFinite(Number(value))) return "number";
  return "string";
}

function coerce(value: unknown, type: ColumnType): unknown {
  if (value == null || value === "") return null;
  if (type === "date") {
    if (typeof value === "number") return excelDate(value);
    return String(value).slice(0, 10);
  }
  if (type === "number") {
    const numeric = typeof value === "number" ? value : Number(value);
    return Number.isFinite(numeric) ? numeric : value;
  }
  return typeof value === "string" ? value : String(value);
}

/** Header row plus the rows under it, keyed by the header text. */
export function shapeValues(values: unknown[][], formats?: string[][]): ShapedRange {
  if (values.length === 0) return { headers: [], types: [], rows: [] };
  const used = new Map<string, number>();
  const headers = values[0].map((cell, index) => {
    const base = String(cell ?? "").trim() || `col${index + 1}`;
    const seen = used.get(base) ?? 0;
    used.set(base, seen + 1);
    return seen === 0 ? base : `${base}_${seen + 1}`;
  });
  const body = values.slice(1);
  const types = headers.map((_, col): ColumnType => {
    const kinds = body
      .map((row, rowIndex) => kindOf(row[col], formats?.[rowIndex + 1]?.[col]))
      .filter((kind) => kind !== "empty");
    if (kinds.length === 0) return "string";
    const first = kinds[0];
    return kinds.every((kind) => kind === first) ? first : "string";
  });
  const rows = body.map((row) => {
    const record: Record<string, unknown> = {};
    headers.forEach((header, col) => {
      record[header] = coerce(row[col], types[col]);
    });
    return record;
  });
  return { headers, types, rows };
}

/** What the model sees about a selection: the address, the shape, and a few rows. */
export function selectionBrief(input: {
  address: string;
  headers: string[];
  types: ColumnType[];
  rows: Record<string, unknown>[];
  dataRows: number;
}): string {
  const sample = input.rows.slice(0, 5);
  const lines = [
    input.headers.join(" | "),
    ...sample.map((row) => input.headers.map((header) => String(row[header] ?? "")).join(" | ")),
  ];
  return [
    `The user selected ${input.address} (a header row plus ${input.dataRows} data rows).`,
    `Headers: ${input.headers.join(", ")}`,
    `Column types: ${input.types.join(", ")}`,
    "Sample:",
    lines.join("\n"),
    `Build the UI with Query("read_range", { address: "${input.address}" }, { rows: [] }).`,
    "Use @Each, @Sum, @Count, @Avg, and @Filter on data.rows. Do not copy these numbers into the program.",
    "The host draws the UI on a new sheet. Do not write to the data sheet.",
  ].join("\n");
}
