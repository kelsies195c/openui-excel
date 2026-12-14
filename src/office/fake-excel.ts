import type { ChangedArgs, ExcelChart, ExcelConditionalFormat, ExcelContext, ExcelHost, ExcelRange, ExcelSelection, ExcelSheet, ExcelTable } from "./types";
import type { CellSnapshot, ChartSnapshot, CondRule, SheetSnapshot } from "../render/snapshot";
import { qualify, toA1 } from "../render/address";
import { evaluateFormula, type CalcBook } from "./calc";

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
  borderStyles: NonNullable<CellSnapshot["borderStyles"]>;
  mergeRows: number;
  mergeCols: number;
  hidden: boolean;
  strike: boolean;
  link: string | null;
  note: string | null;
  control: string | null;
  rule: string | null;
  cond: CondRule[];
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
  id: string;
  name: string;
  cells: Map<string, Cell>;
  colWidth: number;
  colWidths: Map<number, number>;
  rowHeights: Map<number, number>;
  showGridlines: boolean;
  visibility: string;
  tables: TableData[];
  charts: ChartData[];
  frozenRows: number;
  selection: Array<(address: string) => void>;
  changed: Array<(address: string, value: unknown, source: string) => void>;
  selected: string;
  /** The selected rectangle, as getSelectedRange reads it. */
  pick: { row: number; col: number; rows: number; cols: number };
}

/** Workbook events, as Excel raises them for worksheets.onActivated, onSelectionChanged and onDeleted. */
export type WorkbookEvent =
  | { type: "activated"; sheet: string }
  | { type: "selection"; sheet: string; address: string }
  | { type: "deleted"; id: string; sheet: string };

export interface FakeExcel extends ExcelHost {
  syncCount: number;
  active: string;
  snapshot(name?: string): SheetSnapshot;
  value(sheet: string, row: number, col: number): string | number | boolean | null | undefined;
  readonly selection: string;
  triggerSelection(address: string): void;
  triggerChanged(address: string, value: unknown, sheetName?: string): void;
  /** A rectangular selection, used by describeSelection. */
  selectRange(sheet: string, row: number, col: number, rows: number, cols: number): void;
  /** Event handlers still attached to a sheet: selection plus change. */
  handlerCount(sheet: string): number;
  /** Delete a sheet, as a person would from the tab menu. */
  deleteSheet(name: string): void;
  /** Make another sheet the active one. */
  activate(name: string): void;
  /** Sheet names in order. */
  sheetNames(): string[];
  /** Sheets in tab order with their visibility, for a tab strip. */
  sheetList(): { id: string; name: string; visible: boolean }[];
  /**
   * A person selects a rectangle on a sheet, by click or drag. Like Excel, the sheet's
   * onSelectionChanged handlers get the address and the workbook raises a selection event.
   */
  select(sheet: string, row: number, col: number, rows?: number, cols?: number): void;
  /** The selected rectangle on a sheet. */
  selectionOf(sheet: string): { row: number; col: number; rows: number; cols: number };
  /**
   * A person types into a cell and presses Enter. The text is read as Excel reads typed input
   * (numbers, percentages, TRUE/FALSE, a leading = for a formula), dependent formulas recalculate,
   * and onChanged fires with triggerSource "Unknown".
   */
  edit(sheet: string, row: number, col: number, typed: string): boolean;
  /** The formula of a cell, or null. */
  formula(sheet: string, row: number, col: number): string | null;
  /** Workbook events: activated, selection, deleted. Returns a function that unsubscribes. */
  on(listener: (event: WorkbookEvent) => void): () => void;
  /** Called after every sync and every person's action that changed the workbook. */
  onUpdate(listener: () => void): () => void;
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
  borderStyles: {},
  mergeRows: 1,
  mergeCols: 1,
  hidden: false,
  strike: false,
  link: null,
  note: null,
  control: null,
  rule: null,
  cond: [],
});

/** "1.18" > "1.8": requirement-set versions compare by their minor number. */
function versionAtMost(version: string, max: string): boolean {
  const [a, b] = version.split(".").map(Number);
  const [c, d] = max.split(".").map(Number);
  return a < c || (a === c && (b || 0) <= (d || 0));
}

/**
 * `api` is the highest ExcelApi requirement set this workbook reports (default "1.18", like current
 * Excel on the web). `excelApi18: false` reports none at all, like a host that predates them.
 */
export function createFakeExcel(options?: { excelApi18?: boolean; api?: string }): FakeExcel {
  const sheets = new Map<string, SheetData>();
  const excelApi18 = options?.excelApi18 !== false;
  const api = options?.api ?? "1.18";
  let syncCount = 0;
  let active = "Sheet1";
  let nextId = 1;
  const picked = { sheet: "Sheet1", row: 0, col: 0, rows: 1, cols: 1 };
  const listeners = new Set<(event: WorkbookEvent) => void>();
  const updates = new Set<() => void>();
  const book: CalcBook = {
    sheet(name) {
      const found = sheets.get(name);
      return found ? { value: (row, col) => found.cells.get(`${row},${col}`)?.value ?? null } : null;
    },
  };
  /** Events reach listeners after the current call returns, as Office events do. */
  const emit = (event: WorkbookEvent) => {
    if (listeners.size === 0) return;
    queueMicrotask(() => {
      for (const listener of [...listeners]) listener(event);
    });
  };
  const notify = () => {
    for (const listener of [...updates]) listener();
  };
  const setActive = (name: string) => {
    if (active === name) return;
    active = name;
    const sheet = sheets.get(name);
    if (sheet) Object.assign(picked, { sheet: name }, sheet.pick);
    emit({ type: "activated", sheet: name });
  };
  /** Like Excel's automatic calculation: every formula cell takes its value from its inputs. */
  const recalc = () => {
    for (let pass = 0; pass < 8; pass++) {
      let moved = false;
      for (const sheet of sheets.values()) {
        for (const item of sheet.cells.values()) {
          if (!item.formula) continue;
          const value = evaluateFormula(item.formula, book, sheet.name);
          if (value === undefined || Object.is(value, item.value)) continue;
          item.value = value;
          moved = true;
        }
      }
      if (!moved) break;
    }
  };

  const ensure = (name: string): SheetData => {
    let sheet = sheets.get(name);
    if (!sheet) {
      sheet = {
        id: `{sheet-${nextId++}}`,
        name,
        cells: new Map(),
        colWidth: 48, // Excel default column, in points
        colWidths: new Map(),
        rowHeights: new Map(),
        showGridlines: true,
        visibility: "visible",
        tables: [],
        charts: [],
        frozenRows: 0,
        selection: [],
        changed: [],
        selected: "A1",
        pick: { row: 0, col: 0, rows: 1, cols: 1 },
      };
      sheets.set(name, sheet);
      books.set(sheet, book);
    }
    return sheet;
  };
  ensure("Sheet1");

  /** Like Excel, getItem takes a name or an id. */
  function byKey(key: string): SheetData | null {
    const named = sheets.get(key);
    if (named) return named;
    for (const sheet of sheets.values()) if (sheet.id === key) return sheet;
    return null;
  }

  /** A note or comment by a qualified address such as 'OpenUI 1'!B4. */
  function noteAt(address: string, content: string | null): void {
    const bang = address.lastIndexOf("!");
    const name = address.slice(0, bang).replace(/^'|'$/g, "").replaceAll("''", "'");
    const parsed = /^([A-Z]+)(\d+)$/.exec(address.slice(bang + 1));
    const sheet = byKey(name);
    if (!sheet || !parsed) throw new Error(`InvalidArgument: ${address}`);
    const col = parsed[1].split("").reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
    cell(sheet, Number(parsed[2]) - 1, col).note = content;
  }

  function cell(sheet: SheetData, row: number, col: number): Cell {
    const key = `${row},${col}`;
    let found = sheet.cells.get(key);
    if (!found) {
      found = blank();
      sheet.cells.set(key, found);
    }
    return found;
  }

  function createContext(): ExcelContext & {
    queue(job: () => void): void;
    flush(): void;
    batch: Batch;
    onSelect(data: SheetData, row: number, col: number): void;
  } {
    const jobs: Array<() => void> = [];
    const ctx = {
      batch: { deleted: false, added: new Set<object>() } as Batch,
      queue(job: () => void) {
        jobs.push(job);
      },
      async sync() {
        const ran = jobs.length > 0;
        try {
          for (const job of jobs) job();
        } finally {
          jobs.length = 0;
          ctx.batch = { deleted: false, added: new Set<object>() };
          syncCount += 1;
          if (ran) {
            recalc();
            notify();
          }
        }
      },
      flush() {
        for (const job of jobs) job();
        jobs.length = 0;
      },
      onSelect(data: SheetData, row: number, col: number) {
        data.pick = { row, col, rows: 1, cols: 1 };
        if (data.name === active) Object.assign(picked, { sheet: data.name }, data.pick);
        emit({ type: "selection", sheet: data.name, address: toA1(row, col) });
      },
      workbook: {
        getSelectedRange: () => selectedRange(ctx),
        comments: {
          add(address: string, content: string) {
            ctx.queue(() => noteAt(address, content));
          },
          getItemByCell(address: string) {
            return { delete: () => ctx.queue(() => noteAt(address, null)) };
          },
        },
        worksheets: {
          items: [] as ExcelSheet[],
          load(properties: string) {
            ctx.queue(() => {
              if (!properties.includes("name")) return;
              ctx.workbook.worksheets.items = [...sheets.keys()].map((name) => handle(ensure(name), ctx));
            });
          },
          getActiveWorksheet: () => handle(ensure(active), ctx),
          getItemOrNullObject: (name: string) => handle(byKey(name), ctx),
          getItem: (name: string) => {
            const found = byKey(name);
            if (!found) {
              ctx.queue(() => {
                throw new Error(`ItemNotFound: worksheet ${name}`);
              });
            }
            return handle(found, ctx);
          },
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
      id: data?.id ?? "",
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
      notes: {
        add(where: string | ExcelRange, content: string) {
          ctx.queue(() => {
            if (!data) return;
            if (typeof where === "string") noteAt(where, content);
            else {
              const box = where as unknown as { row: number; col: number };
              cell(data, box.row, box.col).note = content;
            }
          });
        },
        getItem(key: string) {
          return { delete: () => ctx.queue(() => noteAt(key, null)) };
        },
      },
      tables: {
        add: (source, hasHeaders) => addTable(data, ctx, source, hasHeaders),
        getItem: (name) => tableHandle(data, ctx, name),
        items: [],
        load() {
          ctx.queue(() => {
            sheet.tables.items = (data?.tables ?? []).map((table) => tableHandle(data, ctx, table.name));
          });
        },
      },
      charts: {
        add: (type, source, _seriesBy) => addChart(data, ctx, type, source),
        getItem: (name) => chartHandle(data, ctx, name),
        items: [],
        load() {
          ctx.queue(() => {
            sheet.charts.items = (data?.charts ?? []).map((chart) => chartHandle(data, ctx, chart.id));
          });
        },
      },
      onSelectionChanged: {
        add(handler: (args: { address: string }) => void) {
          const listener = (address: string) => handler({ address });
          data?.selection.push(listener);
          return {
            remove() {
              if (data) data.selection = data.selection.filter((item) => item !== listener);
            },
          };
        },
      },
      onChanged: {
        add(handler: (args: ChangedArgs) => void) {
          const listener = (address: string, value: unknown, source: string) =>
            handler({ address, triggerSource: source, details: { valueAfter: value } });
          data?.changed.push(listener);
          return {
            remove() {
              if (data) data.changed = data.changed.filter((item) => item !== listener);
            },
          };
        },
      },
      activate() {
        ctx.queue(() => {
          if (data) setActive(data.name);
        });
      },
      freezePanes: {
        freezeRows(count: number) {
          ctx.queue(() => {
            if (data) data.frozenRows = count;
          });
        },
      },
    } as ExcelSheet;
    return sheet;
  }

  function selectedRange(ctx: ReturnType<typeof createContext>): ExcelSelection {
    const data = ensure(picked.sheet);
    const api = range(data, ctx, picked.row, picked.col, picked.rows, picked.cols);
    const fields = { address: "", rowCount: 0, columnCount: 0, rowIndex: 0, columnIndex: 0 };
    const previous = api.load.bind(api);
    api.load = (properties: string) => {
      previous(properties);
      ctx.queue(() => {
        const end = toA1(picked.row + picked.rows - 1, picked.col + picked.cols - 1);
        // Like Excel, Range.address names the sheet: Data!A1:E41.
        const local = picked.rows === 1 && picked.cols === 1 ? toA1(picked.row, picked.col) : `${toA1(picked.row, picked.col)}:${end}`;
        fields.address = qualify(data.name, local);
        fields.rowCount = picked.rows;
        fields.columnCount = picked.cols;
        fields.rowIndex = picked.row;
        fields.columnIndex = picked.col;
      });
    };
    const selection = api as ExcelRange & ExcelSelection;
    Object.defineProperty(selection, "worksheet", { value: handle(data, ctx) });
    Object.defineProperty(selection, "address", { get: () => fields.address });
    Object.defineProperty(selection, "rowCount", { get: () => fields.rowCount });
    Object.defineProperty(selection, "columnCount", { get: () => fields.columnCount });
    Object.defineProperty(selection, "rowIndex", { get: () => fields.rowIndex });
    Object.defineProperty(selection, "columnIndex", { get: () => fields.columnIndex });
    return selection;
  }

  const fake: FakeExcel = {
    get syncCount() {
      return syncCount;
    },
    get active() {
      return active;
    },
    supports: (set, version) => excelApi18 && set === "ExcelApi" && versionAtMost(version, api),
    run: async (batch) => batch(createContext()),
    async release(handles) {
      for (const item of handles) item.remove();
    },
    handlerCount: (name) => {
      const sheet = sheets.get(name);
      return sheet ? sheet.selection.length + sheet.changed.length : 0;
    },
    deleteSheet(name: string) {
      const gone = sheets.get(name);
      sheets.delete(name);
      if (active === name) setActive([...sheets.keys()].find((key) => sheets.get(key)?.visibility !== "hidden") ?? "Sheet1");
      if (gone) emit({ type: "deleted", id: gone.id, sheet: name });
      recalc();
      notify();
    },
    activate(name: string) {
      ensure(name);
      setActive(name);
      notify();
    },
    sheetNames: () => [...sheets.keys()],
    sheetList: () => [...sheets.values()].map((sheet) => ({ id: sheet.id, name: sheet.name, visible: sheet.visibility === "visible" })),
    select(name: string, row: number, col: number, rows = 1, cols = 1) {
      const sheet = ensure(name);
      if (active !== name) setActive(name);
      sheet.pick = { row, col, rows, cols };
      Object.assign(picked, { sheet: name }, sheet.pick);
      const address = rows === 1 && cols === 1 ? toA1(row, col) : `${toA1(row, col)}:${toA1(row + rows - 1, col + cols - 1)}`;
      sheet.selected = address;
      notify();
      for (const handler of [...sheet.selection]) handler(address);
      emit({ type: "selection", sheet: name, address });
    },
    selectionOf: (name: string) => ({ ...(sheets.get(name)?.pick ?? { row: 0, col: 0, rows: 1, cols: 1 }) }),
    edit(name: string, row: number, col: number, typed: string) {
      const sheet = ensure(name);
      const target = cell(sheet, row, col);
      const entry = readTyped(typed);
      // Like Excel's Stop alert: a value the cell's validation refuses is not entered.
      if (!entry.formula && !accepts(target, entry.value)) return false;
      target.formula = entry.formula;
      target.value = entry.formula ? (evaluateFormula(entry.formula, book, name) ?? null) : entry.value;
      if (entry.numFmt && (!target.numFmt || target.numFmt === "General")) target.numFmt = entry.numFmt;
      recalc();
      notify();
      const address = toA1(row, col);
      for (const handler of [...sheet.changed]) handler(address, target.value, "Unknown");
      return true;
    },
    formula: (name, row, col) => sheets.get(name)?.cells.get(`${row},${col}`)?.formula ?? null,
    on(listener) {
      listeners.add(listener);
      return () => listeners.delete(listener);
    },
    onUpdate(listener) {
      updates.add(listener);
      return () => updates.delete(listener);
    },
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
    triggerChanged(address: string, value: unknown, sheetName?: string) {
      const named = address.includes("!") ? address.split("!")[0].replaceAll("'", "") : sheetName;
      const local = address.includes("!") ? address.split("!").slice(1).join("!") : address;
      const sheet = ensure(named || active);
      const parsed = /^([A-Z]+)(\d+)$/.exec(local);
      if (parsed) {
        const col = parsed[1].split("").reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
        const row = Number(parsed[2]) - 1;
        const target = cell(sheet, row, col);
        target.value = value as Cell["value"];
        target.formula = null;
        recalc();
      }
      for (const handler of sheet.changed) handler(local, value, "Unknown");
    },
    selectRange(sheet: string, row: number, col: number, rows: number, cols: number) {
      picked.sheet = sheet;
      picked.row = row;
      picked.col = col;
      picked.rows = rows;
      picked.cols = cols;
    },
  };
  return fake;
}

const rangeSheet = new WeakMap<object, SheetData>();
/** The workbook a sheet belongs to, for formulas that read other sheets. */
const books = new WeakMap<SheetData, CalcBook>();

/** Whether a cell's data validation lets a typed value in. Custom formulas are not checked here. */
function accepts(target: Cell, value: Cell["value"]): boolean {
  if (value == null || value === "") return true;
  if (target.validation != null && target.validation !== "") {
    const options = target.validation.split(",");
    return options.includes(String(value)) || (typeof value === "boolean" && options.includes(String(value).toUpperCase()));
  }
  if (!target.rule) return true;
  const rule = JSON.parse(target.rule) as Record<string, { formula1?: unknown; formula2?: unknown; operator?: string }>;
  const [kind, spec] = Object.entries(rule)[0] ?? [];
  if (!kind || !spec) return true;
  const within = (n: number) => {
    const a = Number(spec.formula1);
    const b = Number(spec.formula2);
    if (spec.operator === "Between") return n >= a && n <= b;
    if (spec.operator === "GreaterThanOrEqualTo") return n >= a;
    if (spec.operator === "LessThanOrEqualTo") return n <= a;
    return true;
  };
  if (kind === "decimal") return typeof value === "number" && within(value);
  if (kind === "wholeNumber") return typeof value === "number" && Number.isInteger(value) && within(value);
  if (kind === "date") return typeof value === "number";
  if (kind === "textLength") return within(String(value).length);
  return true;
}

/** What Excel makes of text typed into a cell. */
export function readTyped(typed: string): { value: Cell["value"]; formula: string | null; numFmt?: string } {
  const text = typed.trim();
  if (text === "") return { value: null, formula: null };
  if (text.startsWith("=") && text.length > 1) return { value: null, formula: text };
  if (/^(true|false)$/i.test(text)) return { value: /^true$/i.test(text), formula: null };
  const iso = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(text);
  if (iso) {
    const serial = Math.round((Date.UTC(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3])) - Date.UTC(1899, 11, 30)) / 86400000);
    return { value: serial, formula: null, numFmt: "yyyy-mm-dd" };
  }
  const percent = /^([+-]?[\d,]*\.?\d+)\s*%$/.exec(text);
  if (percent && Number.isFinite(Number(percent[1].replaceAll(",", "")))) {
    return { value: Number(percent[1].replaceAll(",", "")) / 100, formula: null, numFmt: "0%" };
  }
  const money = /^([+-]?)\$\s*([\d,]*\.?\d+)$/.exec(text);
  if (money && Number.isFinite(Number(money[2].replaceAll(",", "")))) {
    return { value: Number(`${money[1]}${money[2].replaceAll(",", "")}`), formula: null, numFmt: '"$"#,##0.00' };
  }
  if (/^[+-]?(\d{1,3}(,\d{3})+|\d+)?(\.\d+)?([eE][+-]?\d+)?$/.test(text) && /\d/.test(text)) {
    return { value: Number(text.replaceAll(",", "")), formula: null };
  }
  return { value: typed, formula: null };
}

/** What one sync has done so far, for the refusals Excel on the web makes within a batch. */
interface Batch {
  deleted: boolean;
  added: Set<object>;
  /** Charts whose type this batch changed, with the type they had when the batch started. */
  retyped?: Map<object, string>;
}

/** Excel on the web: a pie or doughnut has no axes, and a type change counts only once it has synced. */
const NO_AXES = new Set(["Pie", "Doughnut"]);
/**
 * Excel on the web refuses ChartAxis.minimum on a bar chart that was a pie or a doughnut, even after
 * a sync, unless it became another chart with axes (a column chart) in between.
 */
const stuckAxes = new WeakSet<object>();

type Queue = { queue(job: () => void): void; batch?: Batch };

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
        clear() {
          write((item) => {
            item.fill = null;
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
        set strikethrough(value: boolean) {
          write((item) => {
            item.strike = value;
          });
        },
      },
      set horizontalAlignment(value: string) {
        write((item) => {
          item.align = value === "General" ? null : value;
        });
      },
      set wrapText(value: boolean) {
        write((item) => {
          item.wrap = value;
        });
      },
      set columnWidth(value: number) {
        ctx.queue(() => {
          if (!data) return;
          data.colWidth = value;
          for (let c = col; c < col + colCount; c++) data.colWidths.set(c, value);
        });
      },
      set rowHeight(value: number) {
        ctx.queue(() => {
          if (!data) return;
          for (let r = row; r < row + rowCount; r++) data.rowHeights.set(r, value);
        });
      },
      set useStandardHeight(value: boolean) {
        ctx.queue(() => {
          if (!data || !value) return;
          for (let r = row; r < row + rowCount; r++) data.rowHeights.delete(r);
        });
      },
      borders: {
        getItem(edge: string) {
          const side = edge.replace("Edge", "").toLowerCase() as "top" | "bottom" | "left" | "right";
          return {
            set style(value: string) {
              ctx.queue(() => {
                if (!data) return;
                if (value === "None") paintBorder(data, row, col, rowCount, colCount, side, null);
                else paintStyle(data, row, col, rowCount, colCount, side, value);
              });
            },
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
      set rule(value: Record<string, unknown> | null) {
        write((item) => {
          const list = (value?.list as { source?: string } | undefined)?.source;
          item.validation = list ?? null;
          item.rule = value && !list ? JSON.stringify(value) : null;
        });
      },
      set errorAlert(_value: unknown) {
        // Excel shows it when a typed value is refused. Nothing to keep here.
      },
      clear() {
        write((item) => {
          item.validation = null;
          item.rule = null;
        });
      },
    },
    set hyperlink(value: { address?: string }) {
      write((item) => {
        item.link = value.address ?? null;
      });
    },
    set control(value: { type: string }) {
      write((item) => {
        item.control = value.type === "Empty" ? null : value.type;
      });
    },
    conditionalFormats: {
      add(type: string): ExcelConditionalFormat {
        const rule: Record<string, unknown> = {};
        const commit = () =>
          write((item) => {
            const built = type === "DataBar"
              ? ({ type: "dataBar", color: String(rule.color ?? ""), min: Number(rule.min ?? 0), max: Number(rule.max ?? 1) } as CondRule)
              : ({ type: "equals", text: String(rule.text ?? ""), fill: String(rule.fill ?? ""), ink: String(rule.ink ?? "") } as CondRule);
            item.cond = [...item.cond.filter((entry) => JSON.stringify(entry) !== JSON.stringify(built)), built];
          });
        // The job runs at sync, after every setting below has landed in `rule`.
        commit();
        return {
          dataBar: {
            barDirection: "",
            showDataBarOnly: false,
            positiveFormat: {
              set fillColor(value: string) {
                rule.color = value;
              },
              gradientFill: false,
              borderColor: "",
            } as unknown as ExcelConditionalFormat["dataBar"]["positiveFormat"],
            set lowerBoundRule(value: { formula?: string }) {
              rule.min = Number(value.formula);
            },
            set upperBoundRule(value: { formula?: string }) {
              rule.max = Number(value.formula);
            },
          } as unknown as ExcelConditionalFormat["dataBar"],
          cellValue: {
            format: {
              fill: {
                set color(value: string) {
                  rule.fill = value;
                },
              },
              font: {
                set color(value: string) {
                  rule.ink = value;
                },
                bold: false,
              },
            },
            set rule(value: { formula1: string }) {
              rule.text = value.formula1.replace(/^="|"$/g, "").replaceAll('""', '"');
            },
          } as unknown as ExcelConditionalFormat["cellValue"],
        };
      },
      clearAll() {
        write((item) => {
          item.cond = [];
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
    clear(applyTo?: string) {
      if (applyTo === "Hyperlinks") {
        write((item) => {
          item.link = null;
        });
        return;
      }
      ctx.queue(() => {
        if (!data) return;
        if (rowCount * colCount > 4000) {
          for (const key of [...data.cells.keys()]) {
            const [r, c] = key.split(",").map(Number);
            if (r >= row && r < row + rowCount && c >= col && c < col + colCount) data.cells.delete(key);
          }
          return;
        }
        for (let r = row; r < row + rowCount; r++) {
          for (let c = col; c < col + colCount; c++) {
            const item = data.cells.get(`${r},${c}`);
            // Excel on the web throws GeneralException if you clear a merged cell before unmerging it.
            if (item && (item.hidden || item.mergeRows > 1 || item.mergeCols > 1)) {
              throw new Error("GeneralException at Range.clear");
            }
            data.cells.set(`${r},${c}`, blank());
          }
        }
      });
    },
    load(properties: string) {
      ctx.queue(() => {
        if (!data) return;
        if (properties.includes("values")) {
          const matrix: (string | number | boolean | null)[][] = [];
          for (let r = 0; r < rowCount; r++) {
            matrix[r] = [];
            for (let c = 0; c < colCount; c++) matrix[r][c] = take(data, row + r, col + c).value;
          }
          loaded = matrix;
        }
        if (properties.includes("numberFormat")) {
          const matrix: string[][] = [];
          for (let r = 0; r < rowCount; r++) {
            matrix[r] = [];
            for (let c = 0; c < colCount; c++) matrix[r][c] = take(data, row + r, col + c).numFmt ?? "General";
          }
          loadedFormats = matrix;
        }
      });
    },
    select() {
      ctx.queue(() => {
        if (!data) return;
        data.selected = toA1(row, col);
        (ctx as Queue & { onSelect?(data: SheetData, row: number, col: number): void }).onSelect?.(data, row, col);
        for (const handler of data.selection) handler(data.selected);
      });
    },
  };
  let loaded: (string | number | boolean | null)[][] = [];
  let loadedFormats: string[][] = [];
  Object.defineProperty(api, "values", {
    get() {
      return loaded;
    },
    set(matrix: (string | number | boolean | null)[][]) {
      ctx.queue(() => {
        if (!data) return;
        matrix.forEach((line, r) => {
          line.forEach((value, c) => {
            const target = take(data, row + r, col + c);
            // Writing a value replaces a formula, as in Excel.
            target.value = value;
            target.formula = null;
            // Like Excel: the add-in's own writes fire onChanged too, marked ThisLocalAddin.
            for (const handler of data.changed) handler(toA1(row + r, col + c), value, "ThisLocalAddin");
          });
        });
        if (matrix.some((line) => line.some((value) => value !== "" && value != null))) {
          autoExpand(data, row, col, matrix.length, matrix[0]?.length ?? 0);
        }
        loaded = matrix;
      });
    },
  });
  Object.defineProperty(api, "formulas", {
    set(matrix: (string | number)[][]) {
      ctx.queue(() => {
        if (!data) return;
        matrix.forEach((line, r) => {
          line.forEach((formula, c) => {
            const target = take(data, row + r, col + c);
            if (typeof formula === "string" && formula.startsWith("=")) {
              target.formula = formula;
              const book = books.get(data);
              const computed = book ? evaluateFormula(formula, book, data.name) : undefined;
              if (computed !== undefined) target.value = computed;
            } else {
              target.formula = null;
              target.value = formula === "" ? null : formula;
            }
          });
        });
        if (matrix.some((line) => line.some((value) => value !== "" && value != null))) {
          autoExpand(data, row, col, matrix.length, matrix[0]?.length ?? 0);
        }
      });
    },
  });
  Object.defineProperty(api, "numberFormat", {
    get() {
      return loadedFormats;
    },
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

/** Like Excel: a value written in the row right under a table pulls that row into the table. */
function autoExpand(data: SheetData, row: number, col: number, rows: number, cols: number): void {
  for (const table of data.tables) {
    const under = table.row + table.rows;
    if (row <= under && row + rows > under && col < table.col + table.cols && col + cols > table.col) table.rows += 1;
  }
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
  color: string | null,
): void {
  for (let r = row; r < row + rowCount; r++) {
    for (let c = col; c < col + colCount; c++) {
      const onEdge =
        (side === "top" && r === row) ||
        (side === "bottom" && r === row + rowCount - 1) ||
        (side === "left" && c === col) ||
        (side === "right" && c === col + colCount - 1);
      if (!onEdge) continue;
      if (color) take(sheet, r, c).borders[side] = color;
      else {
        delete take(sheet, r, c).borders[side];
        delete take(sheet, r, c).borderStyles[side];
      }
    }
  }
}

/** Line style of an edge, such as Double under a totals row. Continuous is the default. */
function paintStyle(
  sheet: SheetData,
  row: number,
  col: number,
  rowCount: number,
  colCount: number,
  side: "top" | "bottom" | "left" | "right",
  style: string,
): void {
  for (let r = row; r < row + rowCount; r++) {
    for (let c = col; c < col + colCount; c++) {
      const onEdge =
        (side === "top" && r === row) ||
        (side === "bottom" && r === row + rowCount - 1) ||
        (side === "left" && c === col) ||
        (side === "right" && c === col + colCount - 1);
      if (!onEdge) continue;
      const cell = take(sheet, r, c);
      if (style === "Continuous") delete cell.borderStyles[side];
      else cell.borderStyles[side] = style;
    }
  }
}

function addTable(
  data: SheetData | null,
  ctx: Queue,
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
  ctx.queue(() => {
    data?.tables.push(table);
    (ctx as Queue & { batch: Batch }).batch?.added.add(table);
  });
  return tableApi(data, ctx, () => table, (name) => {
    table.name = name;
  });
}

function tableHandle(data: SheetData | null, ctx: Queue, name: string): ExcelTable {
  return tableApi(data, ctx, () => data?.tables.find((table) => table.name === name) ?? null, () => {});
}

/** A formula's value on this sheet, or undefined when the evaluator does not cover it. */
function subtotal(data: SheetData, formula: string): string | number | boolean | null | undefined {
  const book = books.get(data);
  return book ? evaluateFormula(formula, book, data.name) : undefined;
}

function tableApi(
  data: SheetData | null,
  ctx: Queue,
  find: () => TableData | null,
  rename: (name: string) => void,
): ExcelTable {
  let name = "";
  return {
    get name() {
      return find()?.name ?? name;
    },
    set name(value: string) {
      name = value;
      rename(value);
    },
    set style(_value: string) {
      ctx.queue(() => {
        const table = find();
        if (!data || !table) return;
        for (let c = 0; c < table.cols; c++) {
          const header = take(data, table.row, table.col + c);
          header.bold = true;
          header.fill = header.fill ?? "#E7F0EF";
        }
      });
    },
    set showTotals(value: boolean) {
      // Like Excel: the totals row says "Total" in the first column and sums the last one.
      ctx.queue(() => {
        const table = find();
        if (!data || !table || !value) return;
        // Excel on the web refuses showTotals when a merged range sits below the table's columns.
        for (const [key, item] of data.cells) {
          const [r, c] = key.split(",").map(Number);
          const merged = item.mergeRows > 1 || item.mergeCols > 1;
          if (merged && r >= table.row + table.rows && c + item.mergeCols > table.col && c < table.col + table.cols) {
            throw new Error("GeneralException at Table.showTotals");
          }
        }
        const label = take(data, table.row + table.rows, table.col);
        label.value = "Total";
        label.bold = true;
        const lastHeader = String(take(data, table.row, table.col + table.cols - 1).value);
        const last = take(data, table.row + table.rows, table.col + table.cols - 1);
        last.formula = `=SUBTOTAL(109,${table.name}[${lastHeader}])`;
        last.value = subtotal(data, last.formula) ?? null;
      });
    },
    getRange() {
      const table = find();
      if (!table) throw new Error("ItemNotFound: table");
      return range(data, ctx, table.row, table.col, table.rows, table.cols);
    },
    getTotalRowRange() {
      const table = find();
      if (!table) throw new Error("table has no totals row yet");
      return range(data, ctx, table.row + table.rows, table.col, 1, table.cols);
    },
    delete() {
      ctx.queue(() => {
        const table = find();
        if (!data || !table) return;
        data.tables = data.tables.filter((item) => item !== table);
        const batch = (ctx as Queue & { batch: Batch }).batch;
        if (batch) batch.deleted = true;
      });
    },
  } as ExcelTable;
}

interface ChartSource {
  sheet: SheetData;
  row: number;
  col: number;
  rowCount: number;
  colCount: number;
}

/** Where each chart reads its numbers. Like Excel, a chart follows its source range as it recalculates. */
const chartSources = new WeakMap<ChartData, ChartSource>();

function readChart(chart: ChartData, source: ExcelRange): void {
  const box = source as unknown as { row: number; col: number; rowCount: number; colCount: number };
  const link: ChartSource = { sheet: sheetOf(source), row: box.row, col: box.col, rowCount: box.rowCount, colCount: box.colCount };
  chartSources.set(chart, link);
  readSource(chart, link);
}

function peek(sheet: SheetData, row: number, col: number): Cell | undefined {
  return sheet.cells.get(`${row},${col}`);
}

function readSource(chart: ChartData, box: ChartSource): void {
  const sheet = box.sheet;
  const labels: string[] = [];
  const series: { name: string; values: number[]; format?: string }[] = [];
  for (let c = 1; c < box.colCount; c++) {
    const name = peek(sheet, box.row, box.col + c)?.value;
    const values: number[] = [];
    for (let r = 1; r < box.rowCount; r++) {
      const value = peek(sheet, box.row + r, box.col + c)?.value ?? null;
      // A blank is a gap, as Excel plots it; the renderer only leaves blanks for missing points.
      values.push(typeof value === "number" ? value : value === null || value === "" ? Number.NaN : Number(value) || 0);
      if (c === 1) labels.push(String(peek(sheet, box.row + r, box.col)?.value ?? ""));
    }
    // The value axis takes the source number format, as Excel's "linked to source" does.
    const format = peek(sheet, box.row + 1, box.col + c)?.numFmt ?? undefined;
    series.push({ name: String(name ?? `Series ${c}`), values, ...(format && format !== "General" ? { format } : {}) });
  }
  chart.labels = labels;
  chart.series = series;
}

function addChart(
  data: SheetData | null,
  ctx: { queue(job: () => void): void },
  type: string,
  source: ExcelRange,
): ExcelChart {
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
    colors: [],
  };
  ctx.queue(() => {
    if (!data) return;
    readChart(chart, source);
    data.charts.push(chart);
    chartSheets.set(chart, data);
  });
  return chartApi(ctx, () => chart);
}

function chartApi(ctx: Queue, find: () => ChartData | null): ExcelChart {
  const later = (job: (chart: ChartData) => void) =>
    ctx.queue(() => {
      const chart = find();
      if (!chart) throw new Error("ItemNotFound: chart");
      job(chart);
    });
  const axis = (property: string, job: (chart: ChartData) => void) =>
    later((chart) => {
      const type = ctx.batch?.retyped?.get(chart) ?? chart.type;
      if (NO_AXES.has(type)) throw new Error(`InvalidOperation: ChartAxis.${property} on a ${type} chart`);
      if (property === "minimum" && stuckAxes.has(chart)) throw new Error("InvalidOperation: ChartAxis.minimum");
      job(chart);
    });
  return {
    get name() {
      return find()?.id ?? "";
    },
    set name(value: string) {
      later((chart) => {
        chart.id = value;
      });
    },
    set chartType(value: string) {
      later((chart) => {
        const batch = ctx.batch;
        if (batch) {
          batch.retyped ??= new Map();
          if (!batch.retyped.has(chart)) batch.retyped.set(chart, chart.type);
        }
        if (NO_AXES.has(chart.type) && value === "BarClustered") stuckAxes.add(chart);
        else if (!NO_AXES.has(value)) stuckAxes.delete(chart);
        // A new type starts with automatic axes, as Excel reads them back.
        if (value !== chart.type) delete chart.minimum;
        chart.type = value;
      });
    },
    title: {
      set text(value: string) {
        later((chart) => {
          chart.title = value;
        });
      },
    },
    legend: {
      set visible(value: boolean) {
        later((chart) => {
          chart.legend = value;
        });
      },
    },
    axes: {
      categoryAxis: {
        set tickLabelPosition(_value: string) {
          axis("tickLabelPosition", () => {});
        },
        title: {
          set text(value: string) {
            axis("title", (chart) => {
              chart.xTitle = value;
            });
          },
        },
      },
      valueAxis: {
        set minimum(value: number) {
          axis("minimum", (chart) => {
            chart.minimum = value;
          });
        },
        title: {
          set text(value: string) {
            axis("title", (chart) => {
              chart.yTitle = value;
            });
          },
        },
      },
    },
    setData(source: ExcelRange) {
      later((chart) => readChart(chart, source));
    },
    delete() {
      later(() => {});
      ctx.queue(() => {
        const chart = find();
        const sheet = chart ? chartSheets.get(chart) : undefined;
        if (sheet) sheet.charts = sheet.charts.filter((item) => item !== chart);
      });
    },
    series: {
      getItemAt(index: number) {
        const markers = (value: string) =>
          later((chart) => {
            chart.colors = chart.colors ?? [];
            chart.colors[index] = value;
          });
        return {
          set smooth(value: boolean) {
            later((chart) => {
              chart.smooth = value;
            });
          },
          set markerBackgroundColor(value: string) {
            markers(value);
          },
          set markerForegroundColor(_value: string) {},
          points: {
            getItemAt(point: number) {
              return {
                format: {
                  fill: {
                    setSolidColor(color: string) {
                      later((chart) => {
                        chart.colors = chart.colors ?? [];
                        chart.colors[point] = color;
                      });
                    },
                  },
                },
              };
            },
          },
          format: {
            fill: {
              setSolidColor(color: string) {
                later((chart) => {
                  chart.colors = chart.colors ?? [];
                  chart.colors[index] = color;
                });
              },
            },
            line: {
              set color(value: string) {
                later((chart) => {
                  chart.colors = chart.colors ?? [];
                  chart.colors[index] = value;
                });
              },
            },
          },
        };
      },
    },
    setPosition(start: ExcelRange, end: ExcelRange) {
      const a = start as unknown as { row: number; col: number };
      const b = end as unknown as { row: number; col: number };
      later((chart) => {
        chart.row = a.row;
        chart.col = a.col;
        chart.rows = b.row - a.row + 1;
        chart.cols = b.col - a.col + 1;
      });
    },
  } as ExcelChart;
}

const chartSheets = new WeakMap<ChartData, SheetData>();

function sheetOf(source: ExcelRange): SheetData {
  const found = rangeSheet.get(source as object);
  if (!found) throw new Error("chart source range has no sheet");
  return found;
}

function chartHandle(data: SheetData | null, ctx: { queue(job: () => void): void }, name: string): ExcelChart {
  return chartApi(ctx, () => data?.charts.find((chart) => chart.id === name) ?? null);
}

function snap(sheet: SheetData): SheetSnapshot {
  let rows = 0;
  let cols = 0;
  const cells: CellSnapshot[] = [];
  for (const [key, item] of sheet.cells) {
    const [row, col] = key.split(",").map(Number);
    const marked = item.value != null || item.fill || item.formula || item.hidden || item.validation || item.rule || item.control || item.note || item.link || item.cond.length > 0 || Object.keys(item.borders).length > 0;
    if (!marked) continue;
    // A cleared cell no longer counts toward the drawn area.
    rows = Math.max(rows, row + item.mergeRows);
    cols = Math.max(cols, col + item.mergeCols);
    cells.push({
      row,
      col,
      text: item.value == null ? "" : String(item.value),
      value: item.value,
      fill: item.fill,
      color: item.color,
      bold: item.bold,
      italic: item.italic,
      size: item.size,
      align: item.align,
      formula: item.formula,
      numFmt: item.numFmt,
      validation: item.validation,
      borders: item.borders,
      ...(Object.keys(item.borderStyles).length ? { borderStyles: item.borderStyles } : {}),
      mergeRows: item.mergeRows,
      mergeCols: item.mergeCols,
      hidden: item.hidden,
      font: item.name,
      wrap: item.wrap,
      ...(item.strike ? { strike: true } : {}),
      ...(item.link ? { link: item.link } : {}),
      ...(item.note ? { note: item.note } : {}),
      ...(item.control ? { control: item.control } : {}),
      ...(item.rule ? { rule: item.rule } : {}),
      ...(item.cond.length ? { cond: item.cond.map((rule) => ({ ...rule })) } : {}),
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
    colWidths: Array.from({ length: Math.max(cols, 12) }, (_, c) => sheet.colWidths.get(c) ?? 48),
    rows,
    cols: Math.max(cols, 12),
    cells,
    rowHeights,
    heights: Object.fromEntries(sheet.rowHeights),
    frozenRows: sheet.frozenRows,
    charts: sheet.charts.map((chart) => {
      const link = chartSources.get(chart);
      if (link) readSource(chart, link);
      // Colors belong to points of a pie and to series otherwise; a series that left takes its color with it.
      const shown = /Pie|Doughnut/.test(chart.type) ? chart.labels.length : chart.series.length;
      return { ...chart, ...(chart.colors ? { colors: chart.colors.slice(0, shown) } : {}), series: chart.series.map((series) => ({ ...series })) };
    }),
    tables: sheet.tables.map((table) => ({ ...table, rows: table.rows + 1 })),
  };
}
