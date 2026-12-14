import { isReactiveAssign } from "@openuidev/lang-core";
import {
  cellConflicts,
  type Anchor,
  type BindingOp,
  type CellOp,
  type ChartOp,
  type ColumnsOp,
  type FontStyle,
  type Op,
  type RenderResult,
  type TableOp,
} from "./ops";
import { deltaColor, humanize, isMoneyLabel, isPercentLabel, metricStyle, theme, type TagColor } from "./theme";
import { OPENUI_PAINTERS } from "./openui-paint";
import { PENDING, pendingHeight } from "./pending";

export interface El {
  type: "element";
  typeName: string;
  statementId?: string;
  props: Record<string, unknown>;
}

const KNOWN = new Set([
  "Stack",
  "Card",
  "Text",
  "Tag",
  "Metric",
  "Button",
  "Form",
  "Input",
  "Select",
  "SelectItem",
  "Table",
  "Col",
  "Chart",
  "Sheet",
]);

/** Which component set the tree uses: the add-in's own, or the 82-component OpenUI default library. */
export type LibraryKind = "excel" | "openui";

export interface RenderOptions {
  /** Current `$` state. Bound inputs show these values. */
  state?: Record<string, unknown>;
  /** Number formats of source columns, by header, from the ranges the program reads. */
  formats?: Record<string, string>;
  /** The component set. Defaults to the add-in's own (the spec fixture components plus Chart and Sheet). */
  library?: LibraryKind;
  /** Local view state: the open tab of each Tabs, the open items of each Accordion. */
  ui?: Record<string, string>;
}

export interface Ctx {
  ops: Op[];
  unknown: string[];
  anchors: Record<string, Anchor>;
  /** Every element's identity: its statement name, or for an inline element, its parent's plus the path to it. */
  ids: WeakMap<object, string>;
  form?: string;
  state: Record<string, unknown>;
  formats: Record<string, string>;
  library: LibraryKind;
  ui: Record<string, string>;
  /** Where placeholders for references that have not streamed yet were drawn, by statement name. */
  placeholders: Record<string, Anchor>;
}

export function isEl(value: unknown): value is El {
  if (!value || typeof value !== "object" || Array.isArray(value)) return false;
  const node = value as El;
  return node.type === "element" && typeof node.typeName === "string" && !!node.props;
}

export function list(value: unknown): unknown[] {
  return Array.isArray(value) ? value : [];
}

export function text(value: unknown): string {
  if (value == null) return "";
  if (typeof value === "string" || typeof value === "number" || typeof value === "boolean") {
    return String(value);
  }
  return "";
}

export function num(value: unknown): number | null {
  if (typeof value === "number" && Number.isFinite(value)) return value;
  if (typeof value === "string" && value.trim() && Number.isFinite(Number(value))) return Number(value);
  return null;
}

export function font(partial: FontStyle): FontStyle {
  return { name: theme.font, ...partial };
}

export function cell(op: CellOp, ctx: Ctx): void {
  ctx.ops.push(op);
}

/**
 * Give every element of the tree an identity. A statement keeps its name. An element written
 * inline, such as a `Select` inside `Stack([...])`, gets its nearest statement's name plus the prop
 * path to it (`filters.children.0`), so a binding, button, table or chart on it keeps the same key
 * across re-renders and follow-up patches that leave its parent's shape alone.
 */
function assignIds(node: unknown, path: string, ids: WeakMap<object, string>): void {
  if (Array.isArray(node)) {
    node.forEach((child, index) => assignIds(child, `${path}.${index}`, ids));
    return;
  }
  if (!isEl(node) || ids.has(node)) return;
  const id = node.statementId || path;
  ids.set(node, id);
  for (const [key, value] of Object.entries(node.props)) {
    if (Array.isArray(value) || isEl(value)) assignIds(value, `${id}.${key}`, ids);
  }
}

export function idOf(node: El, ctx: Ctx): string | undefined {
  return node.statementId || ctx.ids.get(node);
}

function paintAnchor(el: El, row: number, col: number, cols: number, height: number, ctx: Ctx): void {
  if (!el.statementId || ctx.anchors[el.statementId]) return;
  ctx.anchors[el.statementId] = { row, col, rows: height, cols };
}

/** Row pitch taken from the first child and then reused, so later siblings cannot shrink it. */
function slotWidth(first: unknown, cols: number): number {
  const width = intrinsic(first);
  return Math.max(1, Math.min(width, cols));
}

function intrinsic(node: unknown): number {
  if (!isEl(node)) return theme.rowSlot;
  switch (node.typeName) {
    case "Tag":
      return 2;
    case "Metric":
    case "Button":
      return 3;
    case "Text":
    case "Input":
    case "Select":
      return 4;
    case "Card":
    case "Chart":
    case "Form":
    case "Stack":
      return 6;
    case "Table":
    case "Sheet":
      return theme.cols;
    default:
      return theme.rowSlot;
  }
}

export function placeholder(row: number, col: number, cols: number, ctx: Ctx, rows = 1, label = "…"): number {
  cell(
    {
      kind: "cell",
      row,
      col,
      value: label,
      fill: theme.colors.placeholder,
      font: font({ color: theme.colors.placeholderInk, italic: true, size: theme.size.body }),
      align: "left",
    },
    ctx,
  );
  if (cols > 1 || rows > 1) ctx.ops.push({ kind: "merge", row, col, rows, cols });
  return rows;
}

/** A reference that has not streamed yet: a grey block as tall as what it will most likely be. */
function paintPending(node: El, row: number, col: number, cols: number, ctx: Ctx): number {
  const name = text(node.props.name) || node.statementId || "";
  const rows = pendingHeight(name, ctx.library);
  ctx.placeholders[name] ??= { row, col, rows, cols };
  return placeholder(row, col, cols, ctx, rows, "…");
}

/** How wide a lone control may get in a column, so a button or an input is not twelve columns wide. */
function columnWidth(node: unknown, cols: number): number {
  if (!isEl(node)) return cols;
  const cap: Record<string, number> = { Button: 3, Tag: 2, Input: 4, Select: 4, Metric: 4, Chart: 8 };
  return Math.min(cols, cap[node.typeName] ?? cols);
}

function isChart(node: unknown): boolean {
  return isEl(node) && node.typeName === "Chart";
}

export function layoutColumn(children: unknown[], row: number, col: number, cols: number, ctx: Ctx, gap: number = theme.gap): number {
  let y = row;
  for (let i = 0; i < children.length; i++) {
    let height: number;
    if (isChart(children[i]) && isChart(children[i + 1]) && cols >= 10) {
      // Two charts in a row of the page go side by side.
      const half = Math.floor(cols / 2);
      height = Math.max(paint(children[i], y, col, half, ctx), paint(children[i + 1], y, col + half, cols - half, ctx));
      i += 1;
    } else {
      height = paint(children[i], y, col, columnWidth(children[i], cols), ctx);
    }
    y += height;
    if (i < children.length - 1 && height > 0) y += gap;
  }
  return y - row;
}

export function layoutRow(children: unknown[], row: number, col: number, cols: number, ctx: Ctx, width?: number): number {
  const slot = width ?? slotWidth(children[0], cols);
  let x = col;
  let y = row;
  let band = 0;
  let used = 0;
  const wrap = () => {
    y += band;
    used += band;
    x = col;
    band = 0;
  };
  for (const child of children) {
    if (x > col && x + slot > col + cols) wrap();
    const height = paint(child, y, x, slot, ctx);
    band = Math.max(band, height);
    x += slot;
  }
  return used + band;
}

export function paint(node: unknown, row: number, col: number, cols: number, ctx: Ctx): number {
  if (node == null) return placeholder(row, col, cols, ctx);
  if (!isEl(node)) return placeholder(row, col, cols, ctx);
  if (node.typeName === PENDING) return paintPending(node, row, col, cols, ctx);
  const painter = ctx.library === "openui" ? OPENUI_PAINTERS[node.typeName] : KNOWN.has(node.typeName) ? paintKnown : undefined;
  if (!painter) {
    ctx.unknown.push(node.typeName);
    return placeholder(row, col, cols, ctx);
  }
  const height = painter(node, row, col, cols, ctx);
  paintAnchor(node, row, col, cols, height, ctx);
  return height;
}

function paintKnown(node: El, row: number, col: number, cols: number, ctx: Ctx): number {
  switch (node.typeName) {
    case "Sheet":
      return paintSheet(node, row, col, cols, ctx);
    case "Stack":
      return node.props.direction === "row"
        ? layoutRow(list(node.props.children), row, col, cols, ctx)
        : layoutColumn(list(node.props.children), row, col, cols, ctx);
    case "Card":
      return paintCard(node, row, col, cols, ctx);
    case "Form":
      return paintForm(node, row, col, cols, ctx);
    case "Text":
      return paintText(node, row, col, cols, ctx);
    case "Tag":
      return paintTag(node, row, col, cols, ctx);
    case "Metric":
      return paintMetric(node, row, col, cols, ctx);
    case "Button":
      return paintButton(node, row, col, cols, ctx);
    case "Input":
      return paintInput(node, row, col, cols, ctx);
    case "Select":
      return paintSelect(node, row, col, cols, ctx);
    case "SelectItem":
      return paintTag(
        { ...node, props: { text: text(node.props.label || node.props.value), color: "gray" } },
        row,
        col,
        cols,
        ctx,
      );
    case "Table":
      return paintTable(node, row, col, cols, ctx);
    case "Col":
      return paintText(
        { ...node, props: { text: text(node.props.label), variant: "body" } },
        row,
        col,
        cols,
        ctx,
      );
    case "Chart":
      return paintChart(node, row, col, cols, ctx);
    default:
      return placeholder(row, col, cols, ctx);
  }
}

function paintSheet(node: El, row: number, col: number, cols: number, ctx: Ctx): number {
  const title = text(node.props.title);
  cell(
    {
      kind: "cell",
      row,
      col,
      value: title,
      font: font({ bold: true, size: theme.size.title, color: theme.colors.ink }),
      align: "left",
    },
    ctx,
  );
  ctx.ops.push({ kind: "rowHeight", row, height: 28 });
  if (cols > 1) ctx.ops.push({ kind: "merge", row, col, rows: 1, cols });
  ctx.ops.push({ kind: "border", row, col, rows: 1, cols, color: theme.colors.line });
  const body = layoutColumn(list(node.props.children), row + 2, col, cols, ctx);
  return 2 + body;
}

/** The rightmost column the ops use, so a container can be as wide as its content. */
export function extent(ops: Op[], col: number): number {
  let right = col;
  for (const op of ops) {
    if (op.kind === "cell") right = Math.max(right, op.col + 1);
    else if (op.kind === "merge" || op.kind === "chart" || op.kind === "fill") right = Math.max(right, op.col + op.cols);
    else if (op.kind === "table") right = Math.max(right, op.col + Math.max(op.headers.length, 1));
  }
  return right - col;
}

function paintCard(node: El, row: number, col: number, cols: number, ctx: Ctx): number {
  const at = ctx.ops.length;
  const body = layoutColumn(list(node.props.children), row + 1, col, cols, ctx);
  // A card is as wide as what it holds, at least four columns, so it leaves no empty grey band.
  const width = Math.max(Math.min(cols, 4), Math.min(cols, extent(ctx.ops.slice(at), col)));
  const rows = 1 + body;
  const head: Op[] = [
    {
      kind: "cell",
      row,
      col,
      value: text(node.props.title),
      fill: theme.colors.accent,
      font: font({ bold: true, size: theme.size.body, color: theme.colors.accentInk }),
    },
  ];
  if (width > 1) head.push({ kind: "merge", row, col, rows: 1, cols: width });
  // The fill goes under the children, so their own fills (inputs, tags) stay on top. The title band keeps the accent.
  if (body > 0) head.push({ kind: "fill", row: row + 1, col, rows: body, cols: width, color: theme.colors.card });
  ctx.ops.splice(at, 0, ...head);
  ctx.ops.push({ kind: "border", row, col, rows, cols: width, color: theme.colors.line });
  return rows;
}

function paintForm(node: El, row: number, col: number, cols: number, ctx: Ctx): number {
  const form = text(node.props.name);
  cell(
    {
      kind: "cell",
      row,
      col,
      value: form,
      font: font({ bold: true, size: theme.size.label, color: theme.colors.label }),
    },
    ctx,
  );
  const title = ctx.ops.length;
  const previous = ctx.form;
  ctx.form = form || previous;
  const body = layoutColumn(list(node.props.children), row + 1, col, cols, ctx);
  ctx.form = previous;
  const rows = 1 + body;
  // Like a card, a form is as wide as its fields.
  const width = Math.max(Math.min(cols, 4), Math.min(cols, extent(ctx.ops.slice(title), col)));
  if (width > 1) ctx.ops.splice(title, 0, { kind: "merge", row, col, rows: 1, cols: width });
  ctx.ops.push({ kind: "border", row, col, rows, cols: width, color: theme.colors.line });
  return rows;
}

/** A Mutation's status, shown as words a person would use. */
const STATUS_WORDS: Record<string, string> = {
  idle: "Not run yet",
  loading: "Running…",
  success: "Done ✓",
  error: "Failed",
};

function paintText(node: El, row: number, col: number, cols: number, ctx: Ctx): number {
  const heading = node.props.variant === "heading";
  const rows = heading ? 2 : 1;
  const raw = text(node.props.text);
  // Wrap only text longer than its row: Excel grows a wrapped row to fit the first column alone.
  const lines = Math.ceil(textWidth(raw, null, heading) * (heading ? 1.6 : 1) / (cols * theme.colWidth));
  cell(
    {
      kind: "cell",
      row,
      col,
      value: STATUS_WORDS[raw] ?? raw,
      font: font({
        bold: heading,
        size: heading ? theme.size.heading : theme.size.body,
        color: theme.colors.ink,
      }),
      wrap: lines > 1,
    },
    ctx,
  );
  if (heading) ctx.ops.push({ kind: "rowHeight", row, height: 24 });
  else if (lines > 1) ctx.ops.push({ kind: "rowHeight", row, height: 15 * Math.min(lines, 6) });
  if (cols > 1 || rows > 1) ctx.ops.push({ kind: "merge", row, col, rows, cols });
  return rows;
}

function paintTag(node: El, row: number, col: number, cols: number, ctx: Ctx): number {
  const color = (node.props.color as TagColor) || "gray";
  const swatch = theme.colors.tag[color] ?? theme.colors.tag.gray;
  cell(
    {
      kind: "cell",
      row,
      col,
      value: text(node.props.text),
      fill: swatch.fill,
      font: font({ bold: true, size: theme.size.tag, color: swatch.ink }),
      align: "center",
    },
    ctx,
  );
  if (cols > 1) ctx.ops.push({ kind: "merge", row, col, rows: 1, cols });
  return 1;
}

function paintMetric(node: El, row: number, col: number, cols: number, ctx: Ctx): number {
  const label = humanize(text(node.props.label));
  const value = num(node.props.value);
  const style = metricStyle(label, value ?? 0);
  cell(
    {
      kind: "cell",
      row,
      col,
      value: label,
      font: font({ size: theme.size.label, color: theme.colors.label }),
    },
    ctx,
  );
  cell(
    {
      kind: "cell",
      row: row + 1,
      col,
      value: value ?? null,
      numFmt: value == null ? undefined : style.numFmt,
      font: font({ bold: true, size: theme.size.metric, color: style.color }),
      align: "left",
    },
    ctx,
  );
  ctx.ops.push({ kind: "rowHeight", row: row + 1, height: 30 });
  if (cols > 1) {
    ctx.ops.push({ kind: "merge", row, col, rows: 1, cols });
    ctx.ops.push({ kind: "merge", row: row + 1, col, rows: 1, cols });
  }
  const delta = num(node.props.delta);
  if (delta != null) {
    const trend = trendText(delta, label);
    cell(
      {
        kind: "cell",
        row: row + 2,
        col,
        value: trend.text,
        font: font({ bold: true, size: theme.size.label, color: trend.color }),
      },
      ctx,
    );
    if (cols > 1) ctx.ops.push({ kind: "merge", row: row + 2, col, rows: 1, cols });
  }
  return 3;
}

function trendText(delta: number, label: string): { text: string; color: string } {
  const arrow = delta === 0 ? "·" : delta > 0 ? "▲" : "▼";
  const abs = Math.abs(delta);
  const shown = abs <= 2 && !Number.isInteger(abs) ? `${(abs * 100).toFixed(1)}%` : abs.toLocaleString("en-US");
  return { text: `${arrow} ${shown}`, color: deltaColor(label, delta) };
}

function paintButton(node: El, row: number, col: number, cols: number, ctx: Ctx): number {
  const primary = node.props.variant !== "secondary";
  const label = text(node.props.label);
  cell(
    {
      kind: "cell",
      row,
      col,
      value: label,
      fill: primary ? theme.colors.accent : theme.colors.paper,
      font: font({
        bold: true,
        size: theme.size.body,
        color: primary ? theme.colors.accentInk : theme.colors.accent,
      }),
      align: "center",
    },
    ctx,
  );
  if (cols > 1) ctx.ops.push({ kind: "merge", row, col, rows: 1, cols });
  ctx.ops.push({ kind: "border", row, col, rows: 1, cols, color: theme.colors.accent });
  const id = idOf(node, ctx);
  if (id) {
    ctx.ops.push({
      kind: "button",
      statementId: id,
      row,
      col,
      rows: 1,
      cols,
      label,
      action: node.props.action ?? node.props.share ?? null,
      form: ctx.form,
    });
  }
  return 1;
}

/**
 * What a control shows: its `$variable`, else the value a person gave the form field (stored as
 * `{ value, componentType }` under the field name, or under the form's name), else the prop.
 */
export function boundValue(value: unknown, ctx: Ctx, field?: string): unknown {
  if (isReactiveAssign(value)) return ctx.state[value.target];
  if (field) {
    const scope = ctx.form ? ctx.state[ctx.form] : ctx.state;
    const stored = scope && typeof scope === "object" ? (scope as Record<string, unknown>)[field] : undefined;
    if (stored && typeof stored === "object" && !Array.isArray(stored) && "value" in stored) return (stored as { value: unknown }).value;
  }
  return value;
}

function paintInput(node: El, row: number, col: number, cols: number, ctx: Ctx): number {
  const field = text(node.props.name);
  cell(
    {
      kind: "cell",
      row,
      col,
      value: caption(field),
      font: font({ size: theme.size.label, color: theme.colors.label }),
    },
    ctx,
  );
  const raw = boundValue(node.props.value, ctx, field);
  const empty = raw == null || raw === "";
  const shown = empty ? text(node.props.placeholder) : raw;
  const asNumber = num(shown);
  cell(
    {
      kind: "cell",
      row: row + 1,
      col,
      value: asNumber ?? text(shown),
      numFmt: asNumber == null || empty ? undefined : metricStyle(field, asNumber).numFmt,
      align: "left",
      fill: theme.colors.input,
      font: font({
        size: theme.size.body,
        color: empty ? theme.colors.placeholderInk : theme.colors.ink,
        italic: empty,
      }),
    },
    ctx,
  );
  if (cols > 1) {
    ctx.ops.push({ kind: "merge", row, col, rows: 1, cols });
    ctx.ops.push({ kind: "merge", row: row + 1, col, rows: 1, cols });
  }
  ctx.ops.push({ kind: "border", row: row + 1, col, rows: 1, cols, color: theme.colors.line });
  rememberBinding(node, row + 1, col, "input", ctx);
  const message = ruleMessage(node.props.rules, raw);
  if (!message) return 2;
  cell(
    {
      kind: "cell",
      row: row + 2,
      col,
      value: message,
      font: font({ size: theme.size.label, color: theme.colors.bad }),
    },
    ctx,
  );
  if (cols > 1) ctx.ops.push({ kind: "merge", row: row + 2, col, rows: 1, cols });
  return 3;
}

/** The one check the sheet can show under a field. Empty rules leave the input at its normal height. */
function ruleMessage(rules: unknown, value: unknown): string | null {
  if (!rules || typeof rules !== "object" || Array.isArray(rules)) return null;
  const record = rules as { required?: boolean; minLength?: number };
  const current = value == null ? "" : String(value);
  if (record.required === true && current.trim() === "") return "Required";
  if (typeof record.minLength === "number" && current.length < record.minLength) {
    return `At least ${record.minLength} characters`;
  }
  return null;
}

function paintSelect(node: El, row: number, col: number, cols: number, ctx: Ctx): number {
  const field = text(node.props.name);
  const options = list(node.props.items).flatMap((item) => {
    if (!isEl(item) || item.typeName !== "SelectItem") {
      if (isEl(item) && !KNOWN.has(item.typeName)) ctx.unknown.push(item.typeName);
      return [];
    }
    return [{ value: text(item.props.value), label: text(item.props.label || item.props.value) }];
  });
  cell(
    {
      kind: "cell",
      row,
      col,
      value: caption(field),
      font: font({ size: theme.size.label, color: theme.colors.label }),
    },
    ctx,
  );
  const current = text(boundValue(node.props.value, ctx, field));
  const match = options.find((option) => option.value === current);
  cell(
    {
      kind: "cell",
      row: row + 1,
      col,
      value: match?.label || current,
      fill: theme.colors.card,
      font: font({ size: theme.size.body, color: theme.colors.ink }),
    },
    ctx,
  );
  if (cols > 1) {
    ctx.ops.push({ kind: "merge", row, col, rows: 1, cols });
    ctx.ops.push({ kind: "merge", row: row + 1, col, rows: 1, cols });
  }
  ctx.ops.push({
    kind: "validation",
    row: row + 1,
    col,
    list: options.map((option) => option.label),
  });
  rememberBinding(node, row + 1, col, "select", ctx, options);
  return 2;
}

/** "monthly_spend" and "LoanAmount" → "Monthly spend", "Loan amount". The prop stays the form field name. */
function caption(name: string): string {
  return humanize(name);
}

/**
 * Remember which cell edits which value: a bound `$variable`, or else the form field named by the
 * control (the spec's test Input records `componentType: "input"`).
 */
export function rememberBinding(
  node: El,
  row: number,
  col: number,
  control: BindingOp["control"],
  ctx: Ctx,
  options?: { value: string; label: string }[],
  extra: Partial<BindingOp> = {},
): void {
  const id = idOf(node, ctx);
  const field = text(node.props.name);
  if (!id) return;
  const bound = isReactiveAssign(node.props.value) ? node.props.value.target : null;
  if (!bound && !field) return;
  ctx.ops.push({
    kind: "binding",
    statementId: id,
    row,
    col,
    target: bound,
    field,
    form: ctx.form,
    control,
    ...(bound ? {} : { componentType: control === "input" && ctx.library === "excel" ? "input" : undefined }),
    options,
    ...extra,
  });
}

export function scalar(value: unknown): string | number | boolean | null {
  if (value == null) return null;
  if (typeof value === "number" && Number.isFinite(value)) return value;
  if (typeof value === "boolean" || typeof value === "string") return value;
  if (typeof value === "object") return JSON.stringify(value);
  return String(value);
}

export function paintTable(node: El, row: number, col: number, _cols: number, ctx: Ctx): number {
  const columns = list(node.props.columns).flatMap((item) => {
    if (!isEl(item) || item.typeName !== "Col") {
      if (isEl(item) && !KNOWN.has(item.typeName)) ctx.unknown.push(item.typeName);
      return [];
    }
    return [{ label: humanize(text(item.props.label)), data: list(item.props.data).map(scalar) }];
  });
  const height = Math.max(0, ...columns.map((column) => column.data.length));
  const headers = columns.length ? columns.map((column) => column.label) : [" "];
  const rows = Array.from({ length: height }, (_, index) =>
    columns.map((column) => column.data[index] ?? null),
  );
  const kinds = columns.map((column) => columnKind(column.label, column.data, sourceFormat(column.label, ctx)));
  const formats = kinds.map((kind) => kind.format);
  const summary = kinds.map((kind) => kind.summary);
  // A totals row needs something to add up, and more than one row to add.
  const totals = height > 1 && summary.some((kind) => kind === "sum");
  const name = tableName(idOf(node, ctx));
  const table: TableOp = { kind: "table", name, row, col, headers, rows, totals, formats, summary };
  ctx.ops.push(table);
  tableRules(table, columns.map((column) => column.data), ctx);
  return 1 + rows.length + (totals ? 1 : 0);
}

const STATUS_TONES: [RegExp, keyof typeof theme.colors.tone][] = [
  [/^(done|complete|completed|paid|active|approved|shipped|delivered|in stock|ok|yes|pass|passed|won|open|on track|healthy|available|resolved)$/i, "success"],
  [/^(blocked|failed|fail|overdue|late|cancelled|canceled|rejected|lost|no|out of stock|critical|high|urgent|at risk|down|closed lost)$/i, "danger"],
  [/^(pending|in progress|review|in review|waiting|on hold|medium|draft|planned|scheduled|low stock|warning|paused)$/i, "warning"],
  [/^(new|todo|to do|not started|low|backlog|idea|info|queued)$/i, "info"],
];

/**
 * Conditional formats on a table's body, so they follow edits: a data bar on a progress or percent
 * column, and a badge color for each status word in a column of a few repeated words.
 */
function tableRules(table: TableOp, data: (string | number | boolean | null)[][], ctx: Ctx): void {
  const body = table.rows.length;
  if (body === 0) return;
  table.headers.forEach((header, index) => {
    const values = data[index] ?? [];
    const numbers = values.filter((value): value is number => typeof value === "number");
    if (numbers.length === body && /progress|complete|completion|%|percent|done|utili[sz]ation|score/i.test(header)) {
      const max = Math.max(...numbers) <= 1 ? 1 : 100;
      if (Math.min(...numbers) >= 0 && Math.max(...numbers) <= max) {
        ctx.ops.push({ kind: "cond", row: table.row + 1, col: table.col + index, rows: body, cols: 1, rule: { type: "dataBar", color: theme.colors.accent, min: 0, max } });
      }
      return;
    }
    const words = values.filter((value): value is string => typeof value === "string" && value.trim() !== "");
    if (words.length !== body || body < 2) return;
    const distinct = [...new Set(words)];
    const tones = distinct.map((word) => STATUS_TONES.find(([pattern]) => pattern.test(word.trim()))?.[1]);
    if (distinct.length > 6 || tones.filter(Boolean).length < Math.max(1, Math.ceil(distinct.length / 2))) return;
    distinct.forEach((word, at) => {
      const tone = theme.colors.tone[tones[at] ?? "neutral"];
      ctx.ops.push({
        kind: "cond",
        row: table.row + 1,
        col: table.col + index,
        rows: body,
        cols: 1,
        rule: { type: "equals", text: word, fill: tone.fill, ink: tone.ink },
      });
    });
  });
}

/** The source column's own number format, when the label names a column of a range the program reads. */
export function sourceFormat(label: string, ctx: Ctx): string | null {
  const key = label.toLowerCase().replace(/[\s_]+/g, "");
  return ctx.formats[key] ?? null;
}

/**
 * Labels whose numbers do not add up across rows: a unit price, a rate, a balance, a level.
 * Their totals cell stays empty instead of showing a meaningless sum.
 */
function isNonAdditive(label: string): boolean {
  return /unit (cost|price)|\bprice\b|per\b|\bavg\b|average|mean|median|rate\b|ratio|%|percent|level|score|rating|\bage\b|\byear|\bmonth\b|\bmrr\b|\barr\b|balance|\bmin\b|\bmax\b|target|threshold|limit|\brank|index|each|stock price|\bcpu\b|\bram\b|storage|weight|screen|battery|inch|\bghz\b|\bgb\b|\btb\b|resolution|temperature|\bday\b|\bdate\b/i.test(
    label,
  );
}

/**
 * A column's number format and totals function, from its label, its values, and the source format.
 * Money gets $, rates get %, but a fraction below 1 is only a percent when the label says so.
 * Counts and amounts sum; prices, rates, levels and balances do not. Ids and years get neither.
 */
export function columnKind(
  label: string,
  data: (string | number | boolean | null)[],
  source: string | null = null,
): { format: string | null; summary: TableOp["summary"][number] } {
  const numbers = data.filter((value): value is number => typeof value === "number");
  if (numbers.length === 0 || numbers.length !== data.filter((value) => value !== null && value !== "").length) {
    return { format: null, summary: null };
  }
  if (/\b(id|year|zip|rank|no|number|code)\b|#/i.test(label)) return { format: "0", summary: null };
  const largest = Math.max(...numbers.map(Math.abs));
  const fractional = numbers.some((value) => !Number.isInteger(value));
  const summary = isNonAdditive(label) ? null : "sum";
  if (source && source !== "General" && source !== "@") return { format: source, summary: /%/.test(source) ? null : summary };
  if (isPercentLabel(label)) return { format: largest <= 1.5 ? "0.0%" : '0.0"%"', summary: null };
  if (isMoneyLabel(label)) return { format: fractional && largest < 1000 ? '"$"#,##0.00' : '"$"#,##0', summary };
  return { format: fractional ? "#,##0.00" : "#,##0", summary };
}

export function tableName(id: string | undefined): string {
  const raw = (id || "table").replace(/[^A-Za-z0-9_]/g, "_");
  const base = raw || "table";
  return `OpenUI_${base}`;
}

function paintChart(node: El, row: number, col: number, cols: number, ctx: Ctx): number {
  const chartType = node.props.type;
  const type = isChartType(chartType) ? chartType : "column";
  let labels = list(node.props.labels).map((label) => text(label));
  let series = seriesOf(node.props.series, text(node.props.title) || "Series");
  if (type === "pie" || type === "donut") ({ labels, series } = oneSlicePerLabel(labels, series));
  const rows = 12;
  const chart: ChartOp = {
    kind: "chart",
    id: idOf(node, ctx) || `chart_${row}_${col}`,
    chartType: type,
    title: text(node.props.title),
    row,
    col,
    rows,
    cols,
    labels,
    series,
  };
  ctx.ops.push(chart);
  return rows;
}

/** A pie with "West" twice draws two West slices. Sum repeated labels into one slice. */
export function oneSlicePerLabel(labels: string[], series: ChartOp["series"]): { labels: string[]; series: ChartOp["series"] } {
  if (new Set(labels).size === labels.length) return { labels, series };
  const order = [...new Set(labels)];
  return {
    labels: order,
    series: series.map((item) => ({
      name: item.name,
      values: order.map((label) =>
        labels.reduce((sum, other, index) => (other === label ? sum + (item.values[index] ?? 0) : sum), 0),
      ),
    })),
  };
}

function isChartType(value: unknown): value is "bar" | "column" | "line" | "area" | "pie" | "donut" {
  return value === "bar" || value === "column" || value === "line" || value === "area" || value === "pie" || value === "donut";
}

export function seriesOf(value: unknown, fallback: string): ChartOp["series"] {
  if (!Array.isArray(value)) return [];
  if (value.every((item) => typeof item === "number")) {
    return [{ name: fallback, values: value as number[] }];
  }
  return value.map((item, index) => {
    if (!item || typeof item !== "object") return { name: `Series ${index + 1}`, values: [] };
    const record = item as { name?: unknown; values?: unknown; data?: unknown };
    const numbers = Array.isArray(record.values) ? record.values : record.data;
    return {
      name: text(record.name) || `Series ${index + 1}`,
      values: Array.isArray(numbers) ? numbers.map((entry) => num(entry) ?? 0) : [],
    };
  });
}

/** Rough width of a cell's text in points at the theme's body size. */
export function textWidth(value: string | number | boolean | null, format: string | null, bold = false): number {
  let shown: string;
  if (typeof value === "number") {
    const money = format?.includes("$") ? "$" : "";
    const percent = format?.includes("%");
    const decimals = format?.includes("0.00") ? 2 : format?.includes("0.0") ? 1 : 0;
    const scaled = percent && format?.includes("0.0%") ? value * 100 : value;
    shown = `${money}${scaled.toLocaleString("en-US", { maximumFractionDigits: decimals, minimumFractionDigits: decimals })}${percent ? "%" : ""}`;
  } else shown = value == null ? "" : String(value);
  // Points at 11 pt Aptos: about 5.6 a character, 6.1 bold, 2.6 for the narrow ones.
  const narrow = (shown.match(/[ilI.,:;'|!1 ]/g) ?? []).length;
  return (shown.length - narrow) * (bold ? 6.1 : 5.6) + narrow * 2.6;
}

/**
 * Column widths sized to the tables in them: wide enough for the header (plus its filter button)
 * and the widest value, between the grid's own width and a sane maximum.
 */
function columnWidths(ops: Op[]): number[] {
  const widths = Array.from({ length: theme.cols }, (): number => theme.colWidth);
  for (const op of ops) {
    if (op.kind !== "table") continue;
    op.headers.forEach((header, index) => {
      const col = op.col + index;
      if (col >= widths.length) return;
      const format = op.formats[index] ?? null;
      // The header also holds the filter button.
      let need = textWidth(header, null, true) + 22;
      for (const row of op.rows) need = Math.max(need, textWidth(row[index] ?? null, format) + 10);
      if (op.totals) need = Math.max(need, textWidth(index === 0 ? "Average" : (op.rows.reduce((sum, row) => sum + (typeof row[index] === "number" ? Math.abs(row[index] as number) : 0), 0)), format, true) + 10);
      widths[col] = Math.round(Math.min(theme.maxColWidth, Math.max(widths[col], need)));
    });
  }
  return widths;
}

export function renderTree(root: unknown, options: RenderOptions = {}): RenderResult {
  const ids = new WeakMap<object, string>();
  assignIds(root, "root", ids);
  const ctx: Ctx = {
    ops: [],
    unknown: [],
    anchors: {},
    ids,
    state: options.state ?? {},
    formats: normalizeFormats(options.formats),
    library: options.library ?? "excel",
    ui: options.ui ?? {},
    placeholders: {},
  };
  const columns: ColumnsOp = { kind: "columns", widths: Array.from({ length: theme.cols }, (): number => theme.colWidth) };
  ctx.ops.push(columns);
  ctx.ops.push({ kind: "gridlines", hide: true });
  if (root == null) return { ops: ctx.ops, region: { rows: 0, cols: theme.cols }, unknown: [], anchors: {}, placeholders: {} };
  const rows = paint(root, 0, 0, theme.cols, ctx);
  columns.widths = columnWidths(ctx.ops);
  return {
    ops: ctx.ops,
    region: { rows, cols: theme.cols },
    unknown: ctx.unknown,
    anchors: ctx.anchors,
    placeholders: ctx.placeholders,
  };
}

function normalizeFormats(formats: Record<string, string> | undefined): Record<string, string> {
  const out: Record<string, string> = {};
  for (const [key, value] of Object.entries(formats ?? {})) out[key.toLowerCase().replace(/[\s_]+/g, "")] = value;
  return out;
}

export { cellConflicts };
