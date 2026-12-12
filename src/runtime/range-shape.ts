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

export interface ColumnProfile {
  header: string;
  type: ColumnType;
  /** Every distinct text value, in first-seen order, when there are at most 40. */
  values?: string[];
  distinct: number;
  min?: number;
  max?: number;
  sum?: number;
}

/** Per column: distinct values of text columns, and min, max and sum of number columns. */
export function profileColumns(shaped: ShapedRange): ColumnProfile[] {
  return shaped.headers.map((header, index) => {
    const type = shaped.types[index];
    const cells = shaped.rows.map((row) => row[header]).filter((value) => value != null && value !== "");
    const distinct = [...new Set(cells.map(String))];
    if (type === "number") {
      const numbers = cells.filter((value): value is number => typeof value === "number");
      const sum = numbers.reduce((total, value) => total + value, 0);
      return {
        header,
        type,
        distinct: distinct.length,
        min: numbers.length ? Math.min(...numbers) : undefined,
        max: numbers.length ? Math.max(...numbers) : undefined,
        sum: Math.round(sum * 100) / 100,
      };
    }
    return { header, type, distinct: distinct.length, values: distinct.length <= 40 ? distinct : undefined };
  });
}

function describeColumn(column: ColumnProfile, format: string | null | undefined): string {
  const shown = format ? `, format ${format}` : "";
  if (column.type === "number") {
    return `- ${column.header} (number${shown}): min ${column.min ?? "-"}, max ${column.max ?? "-"}, sum ${column.sum ?? "-"}`;
  }
  if (column.values) {
    const kind = column.type === "date" ? "date" : "text";
    return `- ${column.header} (${kind}${shown}): ${column.distinct} distinct: ${column.values.map((value) => JSON.stringify(value)).join(", ")}`;
  }
  return `- ${column.header} (${column.type}${shown}): ${column.distinct} distinct values`;
}

/** What the model sees about a selection: the address, every column's profile, and a few rows. */
export function selectionBrief(input: {
  address: string;
  headers: string[];
  types: ColumnType[];
  rows: Record<string, unknown>[];
  dataRows: number;
  profile?: ColumnProfile[];
  formats?: (string | null)[];
}): string {
  const sample = input.rows.slice(0, 5);
  const lines = [
    input.headers.join(" | "),
    ...sample.map((row) => input.headers.map((header) => String(row[header] ?? "")).join(" | ")),
  ];
  const profile = input.profile ?? [];
  const groupable = profile.find((column) => column.type === "string" && column.values && column.values.length > 1);
  const measure = profile.find((column) => column.type === "number");
  const example =
    groupable && measure
      ? `For a total per ${groupable.header}: labels = @Distinct(data.rows.${groupable.header}) and values = @Each(labels, "k", @Sum(@Filter(data.rows, "${groupable.header}", "==", k).${measure.header})). @Distinct lists every category, so none is missed.`
      : "For a total per category use labels = @Distinct(data.rows.<column>) and @Each over those labels.";
  return [
    `The user selected ${input.address}: a header row plus ${input.dataRows} data rows.`,
    "Columns (exact field names, case-sensitive):",
    ...profile.map((column, index) => describeColumn(column, input.formats?.[index])),
    "First rows:",
    lines.join("\n"),
    `Read the data with data = Query("read_range", { address: "${input.address}" }, { rows: [] }).`,
    "Derive every number with @Sum, @Count, @Avg, @Min, @Max, @Filter and @Each on data.rows. Do not copy these numbers into the program.",
    example,
    "Use only the field names listed above. The host draws the UI on a new sheet and never writes the data sheet.",
  ].join("\n");
}
