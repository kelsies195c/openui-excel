import type { ExcelContext, ExcelHost, ExcelRange, ExcelSheet } from "./types";

/**
 * The hidden helper sheet. Its top rows are a registry of the sheets this add-in created: only
 * those are ever drawn on. Under the registry, each owned sheet has its own block of rows for
 * chart data, so two sheets never share or clear each other's chart ranges.
 *
 * Row 0: the tag. Rows 1..SLOTS: [sheet id, sheet name, drawn rows, kind, program].
 */
export const DATA_SHEET = "_openui_data";
export const REGISTRY_TAG = "openui-registry-v2";
export const SLOTS = 60;
const REGISTRY_COLS = 5;
/** First row of slot 1's chart block, and the rows each slot owns. */
export const BLOCK0 = 100;
export const BLOCK = 200;
/** Columns per chart inside a block, and how many charts one sheet can hold. */
export const CHART_BAND = 10;
export const CHART_BANDS = 16;

export type SheetKind = "ui" | "data";

export interface OwnedSheet {
  id: string;
  name: string;
  slot: number;
  /** Rows the last render drew, so the next one can clear them. */
  rows: number;
  kind: SheetKind;
  program: string;
}

export class NotOwnedError extends Error {
  constructor(name: string) {
    super(`OpenUI only draws on sheets it created. "${name}" is not one of them.`);
    this.name = "NotOwnedError";
  }
}

/** First row of a slot's chart block. */
export function blockRow(slot: number): number {
  return BLOCK0 + (slot - 1) * BLOCK;
}

function rangeOf(sheet: ExcelSheet, row: number, col: number, rows = 1, cols = 1): ExcelRange {
  return sheet.getRangeByIndexes(row, col, Math.max(rows, 1), Math.max(cols, 1));
}

/** The helper sheet, created hidden and tagged. An older layout is wiped once. */
export async function dataSheet(context: ExcelContext): Promise<ExcelSheet> {
  const found = context.workbook.worksheets.getItemOrNullObject(DATA_SHEET);
  found.load("isNullObject");
  await context.sync();
  if (found.isNullObject) {
    const sheet = context.workbook.worksheets.add(DATA_SHEET);
    sheet.visibility = "hidden";
    rangeOf(sheet, 0, 0).values = [[REGISTRY_TAG]];
    rangeOf(sheet, 1, 4, SLOTS, 1).numberFormat = Array.from({ length: SLOTS }, () => ["@"]);
    await context.sync();
    return sheet;
  }
  const tag = rangeOf(found, 0, 0);
  tag.load("values");
  await context.sync();
  if (tag.values[0]?.[0] !== REGISTRY_TAG) {
    rangeOf(found, 0, 0, BLOCK0 + BLOCK * 4, CHART_BAND * CHART_BANDS).clear();
    rangeOf(found, 0, 0).values = [[REGISTRY_TAG]];
    rangeOf(found, 1, 4, SLOTS, 1).numberFormat = Array.from({ length: SLOTS }, () => ["@"]);
    await context.sync();
  }
  return found;
}

/** Registered sheets that still exist. Rows for deleted sheets are cleared. */
export async function readRegistry(context: ExcelContext, data: ExcelSheet): Promise<OwnedSheet[]> {
  const table = rangeOf(data, 1, 0, SLOTS, REGISTRY_COLS);
  table.load("values");
  const sheets = context.workbook.worksheets;
  sheets.load("items/name,items/id");
  await context.sync();
  const names = new Map(sheets.items.map((sheet) => [sheet.id, sheet.name]));
  const owned: OwnedSheet[] = [];
  let pruned = false;
  table.values.forEach((row, index) => {
    const id = String(row[0] ?? "");
    if (!id) return;
    const slot = index + 1;
    const name = names.get(id);
    if (name === undefined) {
      rangeOf(data, slot, 0, 1, REGISTRY_COLS).clear();
      rangeOf(data, blockRow(slot), 0, BLOCK, CHART_BAND * CHART_BANDS).clear();
      pruned = true;
      return;
    }
    owned.push({
      id,
      name,
      slot,
      rows: Number(row[2]) || 0,
      kind: row[3] === "data" ? "data" : "ui",
      program: String(row[4] ?? ""),
    });
  });
  if (pruned) {
    rangeOf(data, 1, 4, SLOTS, 1).numberFormat = Array.from({ length: SLOTS }, () => ["@"]);
    await context.sync();
  }
  return owned;
}

export async function ownedSheets(host: ExcelHost): Promise<OwnedSheet[]> {
  return host.run(async (context) => readRegistry(context, await dataSheet(context)));
}

/** The registry entry for a sheet id, or null when the add-in did not create that sheet. */
export async function findOwned(host: ExcelHost, id: string): Promise<OwnedSheet | null> {
  return (await ownedSheets(host)).find((sheet) => sheet.id === id) ?? null;
}

/**
 * Add a sheet named `<base> <n>` (the first free n), register it, and activate it.
 * `exact` uses the base name as is when it is free.
 */
export async function createOwnedSheet(
  host: ExcelHost,
  options: { base?: string; kind?: SheetKind; exact?: boolean; activate?: boolean } = {},
): Promise<OwnedSheet> {
  const base = options.base ?? "OpenUI";
  const kind = options.kind ?? "ui";
  return host.run(async (context) => {
    const data = await dataSheet(context);
    const owned = await readRegistry(context, data);
    const taken = new Set(owned.map((sheet) => sheet.slot));
    let slot = 1;
    while (taken.has(slot)) slot += 1;
    if (slot > SLOTS) throw new Error(`OpenUI keeps at most ${SLOTS} sheets. Delete an old OpenUI sheet first.`);
    const sheets = context.workbook.worksheets;
    sheets.load("items/name");
    await context.sync();
    const names = new Set(sheets.items.map((item) => item.name.toLowerCase()));
    let name = base;
    if (!options.exact || names.has(base.toLowerCase())) {
      let n = 1;
      while (names.has(`${base} ${n}`.toLowerCase())) n += 1;
      name = `${base} ${n}`;
    }
    const sheet = sheets.add(name);
    sheet.load("id,name");
    if (options.activate !== false) sheet.activate();
    await context.sync();
    rangeOf(data, slot, 0, 1, 4).values = [[sheet.id, sheet.name, 0, kind]];
    rangeOf(data, blockRow(slot), 0, BLOCK, CHART_BAND * CHART_BANDS).clear();
    await context.sync();
    return { id: sheet.id, name: sheet.name, slot, rows: 0, kind, program: "" };
  });
}

/** Keep the program beside the sheet, so a reloaded pane can still edit it. */
export async function saveProgram(host: ExcelHost, slot: number, program: string): Promise<void> {
  await host.run(async (context) => {
    const data = context.workbook.worksheets.getItem(DATA_SHEET);
    const cell = rangeOf(data, slot, 4);
    cell.numberFormat = [["@"]];
    cell.values = [[program.slice(0, 32000)]];
    await context.sync();
  });
}
