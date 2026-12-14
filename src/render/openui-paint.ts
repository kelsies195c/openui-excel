/**
 * The OpenUI default component library (82 components, @openuidev/react-ui `openuiLibrary`) drawn as
 * native Excel objects: Excel Tables for tables, Excel charts for charts, data validation for
 * dropdowns, dates and number ranges, in-cell checkboxes, IMAGE() cells, hyperlinks, notes, and
 * conditional formatting for progress and badges. docs/DEFAULT-LIBRARY.md lists each one.
 */
import { isReactiveAssign } from "@openuidev/lang-core";
import {
  boundValue,
  cell,
  font,
  idOf,
  isEl,
  layoutColumn,
  layoutRow,
  list,
  num,
  paint,
  paintTable,
  placeholder,
  rememberBinding,
  text,
  textWidth,
  type Ctx,
  type El,
} from "./layout";
import { glyph } from "./icons";
import type { ChartOp, ChartType, ClickEffect, ValidationRule } from "./ops";
import { deltaColor, humanize, theme, toneOf } from "./theme";

type Painter = (node: El, row: number, col: number, cols: number, ctx: Ctx) => number;

const C = theme.colors;
const S = theme.size;

// ─── Small helpers ───────────────────────────────────────────────────────────

interface LineStyle {
  bold?: boolean;
  italic?: boolean;
  size?: number;
  color?: string;
  fill?: string;
  align?: "left" | "center" | "right";
  numFmt?: string;
  strike?: boolean;
  wrap?: boolean;
  name?: string;
}

/** One line of text across `cols`, merged. */
function line(ctx: Ctx, row: number, col: number, cols: number, value: string | number | null, style: LineStyle = {}): number {
  cell(
    {
      kind: "cell",
      row,
      col,
      value,
      ...(style.numFmt ? { numFmt: style.numFmt } : {}),
      ...(style.fill ? { fill: style.fill } : {}),
      font: font({
        bold: style.bold ?? false,
        italic: style.italic ?? false,
        size: style.size ?? S.body,
        color: style.color ?? C.ink,
        ...(style.strike ? { strike: true } : {}),
        ...(style.name ? { name: style.name } : {}),
      }),
      ...(style.align ? { align: style.align } : {}),
      ...(style.wrap ? { wrap: true } : {}),
    },
    ctx,
  );
  if (cols > 1) ctx.ops.push({ kind: "merge", row, col, rows: 1, cols });
  return 1;
}

/** Text that may run past its row: wrapped, with the row grown to fit (up to six lines). */
function para(ctx: Ctx, row: number, col: number, cols: number, value: string, style: LineStyle = {}): number {
  const size = style.size ?? S.body;
  const lines = Math.ceil((textWidth(value, null, style.bold) * (size / S.body)) / (Math.max(cols, 1) * theme.colWidth));
  line(ctx, row, col, cols, value, { ...style, wrap: lines > 1 });
  if (lines > 1) ctx.ops.push({ kind: "rowHeight", row, height: Math.round(size * 1.35) * Math.min(lines, 6) });
  else if (size > S.body + 2) ctx.ops.push({ kind: "rowHeight", row, height: Math.round(size * 1.6) });
  return 1;
}

/** Strip inline markdown: **bold**, _em_, `code`, [text](url), images. */
export function plain(markdown: string): string {
  return markdown
    .replace(/!\[([^\]]*)\]\([^)]*\)/g, "$1")
    .replace(/\[([^\]]+)\]\(([^)]+)\)/g, "$1")
    .replace(/(\*\*|__)(.+?)\1/g, "$2")
    .replace(/(\*|_)(.+?)\1/g, "$2")
    .replace(/`([^`]+)`/g, "$1")
    .replace(/~~(.+?)~~/g, "$1");
}

function fill(ctx: Ctx, at: number, row: number, col: number, rows: number, cols: number, color: string): void {
  if (rows > 0 && cols > 0) ctx.ops.splice(at, 0, { kind: "fill", row, col, rows, cols, color });
}

function border(ctx: Ctx, row: number, col: number, rows: number, cols: number, color: string = C.line): void {
  if (rows > 0 && cols > 0) ctx.ops.push({ kind: "border", row, col, rows, cols, color });
}

function bottomRule(ctx: Ctx, row: number, col: number, cols: number): void {
  // A one-row box whose only visible edge is the bottom: drawn as a fill-free border on the row.
  ctx.ops.push({ kind: "border", row, col, rows: 1, cols, color: C.line });
}

/** A cell a person clicks: a button, a tab, a radio item, a chip. */
function clickable(ctx: Ctx, id: string, row: number, col: number, rows: number, cols: number, label: string, action: unknown, effect?: ClickEffect): void {
  ctx.ops.push({ kind: "button", statementId: id, row, col, rows, cols, label, action: action ?? null, form: ctx.form, ...(effect ? { effect } : {}) });
}

function children(value: unknown): unknown[] {
  return list(value).flatMap((item) => (Array.isArray(item) ? item : [item]));
}

function bool(value: unknown): boolean {
  return value === true || value === "true" || value === 1;
}

/** The current value of a control: its `$variable`, its form field, or its default. */
function current(node: El, ctx: Ctx, fallback?: unknown): unknown {
  const value = boundValue(node.props.value, ctx, text(node.props.name));
  if (isReactiveAssign(value)) return fallback;
  return value ?? fallback;
}

function target(node: El): string | null {
  return isReactiveAssign(node.props.value) ? node.props.value.target : null;
}

function gapOf(value: unknown): number {
  return value === "none" || value === "xs" ? 0 : 1;
}

/** Card colors by variant. */
function surface(variant: unknown): { fill?: string; border: boolean } {
  if (variant === "sunk") return { fill: C.card, border: false };
  if (variant === "clear") return { border: false };
  return { fill: C.paper, border: true };
}

// ─── Layout ──────────────────────────────────────────────────────────────────

function stackChildren(items: unknown[], row: number, col: number, cols: number, ctx: Ctx, direction: unknown, gap: number): number {
  if (direction === "row") {
    const n = Math.max(1, items.length);
    const width = Math.max(2, Math.floor(cols / Math.min(n, 4)));
    return layoutRow(items, row, col, cols, ctx, width);
  }
  return layoutColumn(items, row, col, cols, ctx, gap);
}

const Stack: Painter = (node, row, col, cols, ctx) =>
  stackChildren(list(node.props.children), row, col, cols, ctx, node.props.direction, gapOf(node.props.gap));

const Card: Painter = (node, row, col, cols, ctx) => {
  const at = ctx.ops.length;
  const body = stackChildren(list(node.props.children), row, col, cols, ctx, node.props.direction, gapOf(node.props.gap));
  const rows = Math.max(body, 1);
  const look = surface(node.props.variant);
  if (look.fill) fill(ctx, at, row, col, rows, cols, look.fill);
  if (look.border) border(ctx, row, col, rows, cols);
  return rows;
};

const CardHeader: Painter = (node, row, col, cols, ctx) => {
  let y = row;
  if (text(node.props.title)) y += para(ctx, y, col, cols, text(node.props.title), { bold: true, size: 14 });
  if (text(node.props.subtitle)) y += para(ctx, y, col, cols, text(node.props.subtitle), { size: S.label, color: C.label });
  return Math.max(y - row, 1);
};

const Separator: Painter = (node, row, col, cols, ctx) => {
  if (node.props.orientation === "vertical") {
    ctx.ops.push({ kind: "border", row, col, rows: 1, cols: 1, color: C.line });
    return 1;
  }
  bottomRule(ctx, row, col, cols);
  return 1;
};

/** Tabs: a strip of tab cells; clicking one shows its content under the strip. */
const Tabs: Painter = (node, row, col, cols, ctx) => {
  const items = list(node.props.items).filter(isEl);
  if (items.length === 0) return placeholder(row, col, cols, ctx);
  const id = idOf(node, ctx) ?? `tabs_${row}_${col}`;
  const active = ctx.ui[id] ?? text(items[0].props.value);
  const width = Math.max(2, Math.min(3, Math.floor(cols / items.length)));
  items.forEach((item, index) => {
    const x = col + index * width;
    if (x + width > col + cols) return;
    const on = text(item.props.value) === active;
    line(ctx, row, x, width, text(item.props.trigger), {
      bold: on,
      align: "center",
      fill: on ? C.accent : C.card,
      color: on ? C.accentInk : C.label,
    });
    clickable(ctx, `${id}.tab.${index}`, row, x, 1, width, text(item.props.trigger), null, { kind: "ui", key: id, value: text(item.props.value) });
  });
  bottomRule(ctx, row, col, cols);
  const open = items.find((item) => text(item.props.value) === active) ?? items[0];
  const body = layoutColumn(children(open.props.content), row + 2, col, cols, ctx);
  return 2 + body;
};

const TabItem: Painter = (node, row, col, cols, ctx) => {
  line(ctx, row, col, cols, text(node.props.trigger), { bold: true });
  return 1 + layoutColumn(children(node.props.content), row + 1, col, cols, ctx);
};

/** Accordion: a header row per item; clicking it opens or closes the item. The first starts open. */
const Accordion: Painter = (node, row, col, cols, ctx) => {
  const items = list(node.props.items).filter(isEl);
  if (items.length === 0) return placeholder(row, col, cols, ctx);
  const id = idOf(node, ctx) ?? `accordion_${row}_${col}`;
  let y = row;
  items.forEach((item, index) => {
    const key = `${id}:${text(item.props.value) || index}`;
    const open = (ctx.ui[key] ?? (index === 0 ? "open" : "closed")) === "open";
    line(ctx, y, col, cols, `${open ? "▾" : "▸"}  ${text(item.props.trigger)}`, { bold: true, fill: C.card });
    border(ctx, y, col, 1, cols);
    clickable(ctx, `${id}.item.${index}`, y, col, 1, cols, text(item.props.trigger), null, { kind: "ui", key, value: open ? "closed" : "open" });
    y += 1;
    if (open) y += layoutColumn(children(item.props.content), y, col, cols, ctx);
  });
  return y - row;
};

const AccordionItem: Painter = (node, row, col, cols, ctx) => TabItem(node, row, col, cols, ctx);

const Steps: Painter = (node, row, col, cols, ctx) => {
  const items = list(node.props.items).filter(isEl);
  let y = row;
  items.forEach((item, index) => {
    y += stepRow(item, index + 1, y, col, cols, ctx);
  });
  return Math.max(y - row, 1);
};

function stepRow(item: El, number: number, row: number, col: number, cols: number, ctx: Ctx): number {
  line(ctx, row, col, 1, number, { bold: true, align: "center", fill: C.accent, color: C.accentInk });
  line(ctx, row, col + 1, cols - 1, text(item.props.title), { bold: true });
  const details = text(item.props.details);
  if (!details) return 1;
  para(ctx, row + 1, col + 1, cols - 1, plain(details), { color: C.label, size: S.label });
  return 2;
}

const StepsItem: Painter = (node, row, col, cols, ctx) => stepRow(node, 1, row, col, cols, ctx);

/** Carousel: the slides side by side, each its own column of content. Excel scrolls sideways. */
const Carousel: Painter = (node, row, col, cols, ctx) => {
  const slides = list(node.props.children).map((slide) => (Array.isArray(slide) ? slide : [slide]));
  if (slides.length === 0) return placeholder(row, col, cols, ctx);
  const width = Math.max(4, Math.floor(cols / Math.min(slides.length, 3)));
  let tallest = 0;
  slides.forEach((slide, index) => {
    const x = col + index * width;
    const at = ctx.ops.length;
    const height = Math.max(1, layoutColumn(slide, row, x, width, ctx));
    const look = surface(node.props.variant ?? "card");
    if (look.fill) fill(ctx, at, row, x, height, width, look.fill);
    border(ctx, row, x, height, width);
    tallest = Math.max(tallest, height);
  });
  return tallest;
};

/** Modal: drawn in place while `open` is true, with a ✕ cell that sets it false. Nothing while closed. */
const Modal: Painter = (node, row, col, cols, ctx) => {
  const open = current({ ...node, props: { ...node.props, value: node.props.open, name: "open" } }, ctx, false);
  if (!bool(open)) return 0;
  const width = node.props.size === "sm" ? Math.min(cols, 6) : node.props.size === "lg" ? cols : Math.min(cols, 9);
  line(ctx, row, col, width - 1, text(node.props.title), { bold: true, fill: C.accent, color: C.accentInk });
  line(ctx, row, col + width - 1, 1, "✕", { bold: true, align: "center", fill: C.accent, color: C.accentInk });
  const id = idOf(node, ctx) ?? `modal_${row}`;
  const bound = isReactiveAssign(node.props.open) ? node.props.open.target : null;
  clickable(ctx, `${id}.close`, row, col + width - 1, 1, 1, "Close", null, { kind: "field", target: bound, field: "open", form: ctx.form, value: false });
  const at = ctx.ops.length;
  const body = layoutColumn(children(node.props.children), row + 1, col, width, ctx);
  fill(ctx, at, row + 1, col, body, width, C.paper);
  border(ctx, row, col, body + 1, width, C.accent);
  return body + 1;
};

// ─── Content ─────────────────────────────────────────────────────────────────

const TEXT_SIZES: Record<string, { size: number; bold: boolean }> = {
  small: { size: S.label, bold: false },
  default: { size: S.body, bold: false },
  large: { size: 15, bold: false },
  "small-heavy": { size: S.label, bold: true },
  "large-heavy": { size: 15, bold: true },
};

const TextContent: Painter = (node, row, col, cols, ctx) => {
  const look = TEXT_SIZES[text(node.props.size)] ?? TEXT_SIZES.default;
  const source = text(node.props.text);
  const bold = look.bold || /^\*\*[^*]+\*\*$/.test(source.trim());
  return para(ctx, row, col, cols, plain(source), { size: look.size, bold });
};

/**
 * Markdown, one block per row: headings, paragraphs, bullet and numbered lists, quotes, fenced code
 * in a monospaced font, a GitHub table as an Excel Table, and a line that is only a link as a hyperlink.
 */
const MarkDownRenderer: Painter = (node, row, col, cols, ctx) => {
  const at = ctx.ops.length;
  const lines = text(node.props.textMarkdown).split("\n");
  let y = row;
  let code = false;
  for (let i = 0; i < lines.length; i++) {
    const raw = lines[i];
    if (/^\s*```/.test(raw)) {
      code = !code;
      continue;
    }
    if (code) {
      y += line(ctx, y, col, cols, raw, { name: "Consolas", fill: C.card, size: S.label });
      continue;
    }
    const trimmed = raw.trim();
    if (!trimmed) continue;
    if (/^\|.*\|$/.test(trimmed) && /^\|?\s*:?-{2,}/.test(lines[i + 1]?.trim() ?? "")) {
      const rows: string[][] = [];
      const cellsOf = (value: string) => value.trim().replace(/^\||\|$/g, "").split("|").map((part) => plain(part.trim()));
      const headers = cellsOf(trimmed);
      i += 2;
      while (i < lines.length && /^\|.*\|$/.test(lines[i].trim())) rows.push(cellsOf(lines[i++]));
      i -= 1;
      const columns = headers.map((label, index) => ({
        type: "element" as const,
        typeName: "Col",
        props: { label, data: rows.map((cells) => (num(cells[index]) ?? cells[index] ?? null)) },
      }));
      const id = `${idOf(node, ctx) ?? "markdown"}.table.${y}`;
      const table: El = { type: "element", typeName: "Table", statementId: undefined, props: { columns } };
      ctx.ids.set(table, id);
      y += paintTable(table, y, col, cols, ctx) + 1;
      continue;
    }
    const heading = /^(#{1,6})\s+(.*)$/.exec(trimmed);
    if (heading) {
      const size = [20, 17, 15, 13, 12, 12][heading[1].length - 1];
      y += para(ctx, y, col, cols, plain(heading[2]), { bold: true, size });
      continue;
    }
    const onlyLink = /^\[([^\]]+)\]\(([^)\s]+)\)$/.exec(trimmed);
    if (onlyLink) {
      line(ctx, y, col, cols, onlyLink[1], { color: "#2B5AA0" });
      ctx.ops.push({ kind: "link", row: y, col, url: onlyLink[2], text: onlyLink[1] });
      y += 1;
      continue;
    }
    const bullet = /^[-*+]\s+(.*)$/.exec(trimmed);
    const numbered = /^(\d+)[.)]\s+(.*)$/.exec(trimmed);
    const quote = /^>\s?(.*)$/.exec(trimmed);
    if (bullet) y += para(ctx, y, col, cols, `•  ${plain(bullet[1])}`);
    else if (numbered) y += para(ctx, y, col, cols, `${numbered[1]}.  ${plain(numbered[2])}`);
    else if (quote) y += para(ctx, y, col, cols, plain(quote[1]), { italic: true, color: C.label });
    else y += para(ctx, y, col, cols, plain(trimmed));
  }
  const rows = Math.max(y - row, 1);
  const look = surface(node.props.variant ?? "clear");
  if (look.fill) fill(ctx, at, row, col, rows, cols, look.fill);
  if (look.border) border(ctx, row, col, rows, cols);
  return rows;
};

function calloutRows(node: El, row: number, col: number, cols: number, ctx: Ctx): number {
  const tone = C.tone[toneOf(node.props.variant)];
  const at = ctx.ops.length;
  let y = row;
  if (text(node.props.title)) y += para(ctx, y, col, cols, plain(text(node.props.title)), { bold: true, color: tone.ink, fill: tone.fill });
  if (text(node.props.description)) y += para(ctx, y, col, cols, plain(text(node.props.description)), { color: C.ink, fill: tone.fill });
  const rows = Math.max(y - row, 1);
  fill(ctx, at, row, col, rows, cols, tone.fill);
  ctx.ops.push({ kind: "border", row, col, rows, cols: 1, color: tone.ink });
  return rows;
}

/** Callout: a tinted band. `visible` bound to false hides it. */
const Callout: Painter = (node, row, col, cols, ctx) => {
  const visible = isReactiveAssign(node.props.visible) ? ctx.state[node.props.visible.target] : node.props.visible;
  if (visible === false) return 0;
  return calloutRows(node, row, col, cols, ctx);
};

const TextCallout: Painter = (node, row, col, cols, ctx) => calloutRows(node, row, col, cols, ctx);

/** A string for a formula: "a""b" for a"b. */
function quote(value: string): string {
  return `"${value.replaceAll('"', '""')}"`;
}

/** An image in the cell itself: Excel's IMAGE() function, scaled to fit the merged block. */
function image(ctx: Ctx, row: number, col: number, rows: number, cols: number, src: string, alt: string): number {
  if (!/^https?:\/\//i.test(src)) {
    cell({ kind: "cell", row, col, value: alt || "Image", fill: C.placeholder, align: "center", font: font({ italic: true, size: S.label, color: C.placeholderInk }) }, ctx);
    if (rows > 1 || cols > 1) ctx.ops.push({ kind: "merge", row, col, rows, cols });
    return rows;
  }
  cell(
    {
      kind: "cell",
      row,
      col,
      value: alt || "Image",
      formula: `IMAGE(${quote(src)},${quote(alt || "")},1)`,
      align: "center",
      font: font({ size: S.label, color: C.label }),
    },
    ctx,
  );
  if (rows > 1 || cols > 1) ctx.ops.push({ kind: "merge", row, col, rows, cols });
  return rows;
}

const Image: Painter = (node, row, col, cols, ctx) => image(ctx, row, col, 6, Math.min(cols, 6), text(node.props.src), text(node.props.alt));

const ImageBlock: Painter = (node, row, col, cols, ctx) => image(ctx, row, col, 8, cols, text(node.props.src), text(node.props.alt));

const ImageGallery: Painter = (node, row, col, cols, ctx) => {
  const images = list(node.props.images).filter((item): item is Record<string, unknown> => !!item && typeof item === "object");
  if (images.length === 0) return placeholder(row, col, cols, ctx);
  const width = Math.max(2, Math.floor(cols / Math.min(images.length, 4)));
  const perRow = Math.max(1, Math.floor(cols / width));
  let y = row;
  for (let start = 0; start < images.length; start += perRow) {
    const band = images.slice(start, start + perRow);
    const details = band.some((item) => text(item.details));
    band.forEach((item, index) => {
      const x = col + index * width;
      image(ctx, y, x, 5, width, text(item.src), text(item.alt));
      if (details) line(ctx, y + 5, x, width, text(item.details), { size: S.label, color: C.label });
    });
    y += 5 + (details ? 1 : 0) + 1;
  }
  return y - row - 1;
};

const CodeBlock: Painter = (node, row, col, cols, ctx) => {
  const lines = text(node.props.codeString).replace(/\n$/, "").split("\n").slice(0, 60);
  const at = ctx.ops.length;
  line(ctx, row, col, cols, text(node.props.language) || "code", { size: S.label, color: C.label, fill: C.card });
  lines.forEach((source, index) => {
    line(ctx, row + 1 + index, col, cols, source.replace(/\t/g, "  "), { name: "Consolas", size: S.label, fill: C.card });
  });
  const rows = 1 + lines.length;
  fill(ctx, at, row, col, rows, cols, C.card);
  border(ctx, row, col, rows, cols);
  return rows;
};

const InlineHeader: Painter = (node, row, col, cols, ctx) => {
  line(ctx, row, col, cols, text(node.props.heading), { bold: true, size: 13 });
  if (!text(node.props.description)) return 1;
  para(ctx, row + 1, col, cols, text(node.props.description), { size: S.label, color: C.label });
  return 2;
};

const Label: Painter = (node, row, col, cols, ctx) => line(ctx, row, col, cols, text(node.props.text), { size: S.label, color: C.label, bold: true });

// ─── Tables ──────────────────────────────────────────────────────────────────

/** Table: an Excel Table (ListObject). An "action" column's cells are buttons. */
const Table: Painter = (node, row, col, cols, ctx) => {
  const columns = list(node.props.columns).filter(isEl);
  const actionIndex = columns.map((column, index) => (column.props.type === "action" ? index : -1)).filter((index) => index >= 0);
  if (actionIndex.length === 0) return paintTable(node, row, col, cols, ctx);
  const shown = columns.map((column) =>
    column.props.type === "action"
      ? { ...column, props: { ...column.props, data: list(column.props.data).map((step) => actionLabel(step)) } }
      : column,
  );
  const copy: El = { ...node, props: { ...node.props, columns: shown } };
  ctx.ids.set(copy, idOf(node, ctx) ?? "table");
  const height = paintTable(copy, row, col, cols, ctx);
  const id = idOf(node, ctx) ?? "table";
  for (const index of actionIndex) {
    list(columns[index].props.data).forEach((action, r) => {
      clickable(ctx, `${id}.action.${index}.${r}`, row + 1 + r, col + index, 1, 1, actionLabel(action), action);
    });
  }
  return height;
};

function actionLabel(action: unknown): string {
  if (typeof action === "string") return action;
  const steps = (action as { steps?: { type?: string; message?: string; url?: string }[] } | null)?.steps;
  const first = steps?.[0];
  if (first?.type === "open_url") return "Open ↗";
  if (first?.message) return first.message;
  return "Run ▸";
}

const Col: Painter = (node, row, col, cols, ctx) => line(ctx, row, col, cols, text(node.props.label), { bold: true });

const ISO = /^(\d{4})-(\d{2})-(\d{2})/;

/** An ISO date as an Excel serial date, so the cell is a real date. */
export function dateSerial(value: unknown): number | null {
  const match = ISO.exec(String(value ?? ""));
  if (!match) return null;
  const at = Date.UTC(Number(match[1]), Number(match[2]) - 1, Number(match[3]));
  return Math.round((at - Date.UTC(1899, 11, 30)) / 86400000);
}

/** An Excel serial date back to ISO text. */
export function isoDate(serial: number): string {
  return new Date(Date.UTC(1899, 11, 30) + serial * 86400000).toISOString().slice(0, 10);
}

/**
 * EditableTable: an Excel Table whose body a person edits in place. Select columns get dropdowns,
 * number and date columns get data validation, url columns get hyperlinks, and every edit is stored
 * back as the table's form field.
 */
const EditableTable: Painter = (node, row, col, cols, ctx) => {
  const specs = list(node.props.columns).filter((item): item is Record<string, unknown> => !!item && typeof item === "object");
  const data = list(node.props.data).filter((item): item is { id?: unknown; values?: unknown } => !!item && typeof item === "object");
  const name = text(node.props.name) || "table";
  const stored = boundValue(undefined, ctx, name);
  const rows = Array.isArray(stored) ? (stored as typeof data) : data;
  const keys = specs.map((spec, index) => text(spec.key) || text(spec.header) || `col${index + 1}`);
  const headers = specs.map((spec, index) => text(spec.header) || humanize(keys[index]));
  const body = rows.map((entry) => list(entry.values).map((value, index) => (specs[index]?.type === "date-single" ? (dateSerial(value) ?? value) : value)));
  const columns = headers.map((label, index) => ({
    type: "element" as const,
    typeName: "Col",
    props: { label, data: body.map((values) => values[index] ?? null) },
  }));
  const table: El = { type: "element", typeName: "Table", props: { columns } };
  const id = idOf(node, ctx) ?? "editable";
  ctx.ids.set(table, id);
  const height = paintTable(table, row, col, cols, ctx);
  specs.forEach((spec, index) => {
    for (let r = 0; r < body.length; r++) {
      const y = row + 1 + r;
      const x = col + index;
      if (spec.type === "select") {
        const options = list(spec.options).map((option) => text((option as { label?: unknown }).label ?? (option as { value?: unknown }).value));
        ctx.ops.push({ kind: "validation", row: y, col: x, list: options });
      } else if (spec.type === "number") ctx.ops.push({ kind: "validation", row: y, col: x, rule: { kind: "number" }, message: "Type a number." });
      else if (spec.type === "date-single") ctx.ops.push({ kind: "validation", row: y, col: x, rule: { kind: "date" }, message: "Type a date." });
      else if (spec.type === "url" && /^https?:\/\//.test(String(body[r][index] ?? ""))) {
        ctx.ops.push({ kind: "link", row: y, col: x, url: String(body[r][index]), text: String(body[r][index]) });
      }
    }
  });
  ctx.ops.push({
    kind: "binding",
    statementId: id,
    row: row + 1,
    col,
    target: null,
    field: name,
    form: ctx.form,
    control: "table",
    componentType: "EditableTable",
    table: { row: row + 1, col, keys: specs.map((spec) => text(spec.type)), ids: rows.map((entry, index) => text(entry.id) || String(index + 1)) },
  });
  return height;
};

// ─── Charts ──────────────────────────────────────────────────────────────────

function chartRows(height: unknown): number {
  const px = num(height);
  return px ? Math.max(8, Math.min(30, Math.round(px / 20))) : 14;
}

function numbers(value: unknown): number[] {
  return list(value).map((entry) => num(entry) ?? Number.NaN);
}

function seriesList(value: unknown): ChartOp["series"] {
  return list(value).flatMap((item, index) => {
    if (isEl(item)) return [{ name: text(item.props.category) || `Series ${index + 1}`, values: numbers(item.props.values) }];
    if (item && typeof item === "object") {
      const record = item as { category?: unknown; name?: unknown; values?: unknown };
      return [{ name: text(record.category ?? record.name) || `Series ${index + 1}`, values: numbers(record.values) }];
    }
    return [];
  });
}

function chart(node: El, row: number, col: number, cols: number, ctx: Ctx, chartType: ChartType, labels: string[], series: ChartOp["series"], extra: Partial<ChartOp> = {}): number {
  const rows = extra.rows ?? chartRows(node.props.height);
  ctx.ops.push({
    kind: "chart",
    id: idOf(node, ctx) || `chart_${row}_${col}`,
    chartType,
    title: "",
    row,
    col,
    rows,
    cols,
    labels,
    series,
    ...(text(node.props.xLabel) ? { xTitle: text(node.props.xLabel) } : {}),
    ...(text(node.props.yLabel) ? { yTitle: text(node.props.yLabel) } : {}),
    ...extra,
  });
  return rows;
}

const labelsOf = (node: El) => list(node.props.labels).map((label) => text(label));

const BarChart: Painter = (node, row, col, cols, ctx) =>
  chart(node, row, col, cols, ctx, node.props.variant === "stacked" ? "columnStacked" : "column", labelsOf(node), seriesList(node.props.series));

const HorizontalBarChart: Painter = (node, row, col, cols, ctx) =>
  chart(node, row, col, cols, ctx, node.props.variant === "stacked" ? "barStacked" : "bar", labelsOf(node), seriesList(node.props.series));

const LineChart: Painter = (node, row, col, cols, ctx) =>
  chart(node, row, col, cols, ctx, "line", labelsOf(node), seriesList(node.props.series), node.props.variant === "natural" ? { smooth: true } : {});

const AreaChart: Painter = (node, row, col, cols, ctx) => chart(node, row, col, cols, ctx, "area", labelsOf(node), seriesList(node.props.series));

const RadarChart: Painter = (node, row, col, cols, ctx) => chart(node, row, col, cols, ctx, "radar", labelsOf(node), seriesList(node.props.series));

/** Pie slices come as two plucked lists (labels, values) or as Slice elements. */
function slices(node: El): { labels: string[]; values: number[] } {
  const raw = list(node.props.values);
  if (raw.some(isEl)) {
    const items = raw.filter(isEl);
    return { labels: items.map((item) => text(item.props.category)), values: items.map((item) => num(item.props.value) ?? 0) };
  }
  return { labels: labelsOf(node), values: raw.map((value) => num(value) ?? 0) };
}

const PieChart: Painter = (node, row, col, cols, ctx) => {
  const { labels, values } = slices(node);
  return chart(node, row, col, cols, ctx, node.props.variant === "donut" ? "donut" : "pie", labels, [{ name: "Value", values }]);
};

/** Excel has no radial bar chart: a doughnut shows the same shares. */
const RadialChart: Painter = (node, row, col, cols, ctx) => {
  const { labels, values } = slices(node);
  return chart(node, row, col, cols, ctx, "donut", labels, [{ name: "Value", values }]);
};

/** One bar split into its parts: a stacked bar chart with one category and a series per label. */
const SingleStackedBarChart: Painter = (node, row, col, cols, ctx) => {
  const { labels, values } = slices(node);
  return chart(node, row, col, cols, ctx, "barStacked", [""], labels.map((label, index) => ({ name: label, values: [values[index] ?? 0] })), { rows: 5 });
};

/** Scatter: the x values of every dataset are the shared category column; a dataset has gaps where it has no point. */
const ScatterChart: Painter = (node, row, col, cols, ctx) => {
  const sets = list(node.props.datasets).filter(isEl);
  const points = sets.map((set) =>
    list(set.props.points).flatMap((point) => {
      const props = isEl(point) ? point.props : (point as Record<string, unknown> | null) ?? {};
      const x = num(props.x);
      const y = num(props.y);
      return x == null || y == null ? [] : [{ x, y }];
    }),
  );
  const xs = [...new Set(points.flat().map((point) => point.x))].sort((a, b) => a - b);
  const series = sets.map((set, index) => ({
    name: text(set.props.name) || `Series ${index + 1}`,
    values: xs.map((x) => points[index].find((point) => point.x === x)?.y ?? Number.NaN),
  }));
  return chart(node, row, col, cols, ctx, "scatter", xs.map(String), series);
};

/** A data element drawn on its own (outside its chart): its numbers as one line. */
const dataLine =
  (fields: string[]): Painter =>
  (node, row, col, cols, ctx) => {
    const parts = fields.map((field) => {
      const value = node.props[field];
      if (Array.isArray(value)) return value.map((item) => (isEl(item) ? `(${text(item.props.x)}, ${text(item.props.y)})` : text(item))).join(", ");
      return text(value);
    });
    return line(ctx, row, col, cols, parts.filter(Boolean).join(": "), { color: C.label });
  };

// ─── Forms ───────────────────────────────────────────────────────────────────

/** Form: fields, then its buttons. Every control inside stores its value under the form's name. */
const Form: Painter = (node, row, col, cols, ctx) => {
  const previous = ctx.form;
  ctx.form = text(node.props.name) || previous;
  const width = Math.min(cols, 8);
  let y = row;
  const fields = children(node.props.fields);
  y += layoutColumn(fields, y, col, width, ctx);
  const buttons = node.props.buttons;
  if (buttons != null) {
    if (y > row) y += 1;
    y += paint(buttons, y, col, width, ctx);
  }
  ctx.form = previous;
  return Math.max(y - row, 1);
};

/** FormControl: the label, the control under it, and the hint under that. */
const FormControl: Painter = (node, row, col, cols, ctx) => {
  let y = row;
  y += line(ctx, y, col, cols, text(node.props.label), { size: S.label, color: C.label, bold: true });
  y += paint(node.props.input, y, col, cols, ctx);
  if (text(node.props.hint)) y += line(ctx, y, col, cols, text(node.props.hint), { size: S.label, color: C.placeholderInk, italic: true });
  return y - row;
};

/** The one data-validation rule a cell can hold, from an input's type and rules. */
function inputRule(type: unknown, rules: unknown): { rule?: ValidationRule; message?: string } {
  const r = (rules && typeof rules === "object" ? rules : {}) as Record<string, unknown>;
  const min = num(r.min) ?? undefined;
  const max = num(r.max) ?? undefined;
  if (type === "number" || r.numeric === true || min !== undefined || max !== undefined) {
    const range = min !== undefined && max !== undefined ? ` between ${min} and ${max}` : min !== undefined ? ` of at least ${min}` : max !== undefined ? ` of at most ${max}` : "";
    return { rule: { kind: "number", min, max }, message: `Type a number${range}.` };
  }
  if (type === "email" || r.email === true) return { rule: { kind: "custom", formula: 'ISNUMBER(SEARCH("?@?*.?*",{cell}))' }, message: "Type an email address." };
  if (type === "url" || r.url === true) return { rule: { kind: "custom", formula: 'OR(LEFT({cell},7)="http://",LEFT({cell},8)="https://")' }, message: "Type a link that starts with http:// or https://." };
  const minLength = num(r.minLength) ?? undefined;
  const maxLength = num(r.maxLength) ?? undefined;
  if (minLength !== undefined || maxLength !== undefined) return { rule: { kind: "length", min: minLength, max: maxLength }, message: "Too short or too long." };
  return {};
}

function inputCell(node: El, row: number, col: number, cols: number, ctx: Ctx, rows = 1): number {
  const raw = current(node, ctx);
  const empty = raw == null || raw === "";
  const type = node.props.type;
  const asNumber = type === "number" ? num(raw) : null;
  const shown = empty ? text(node.props.placeholder) : type === "password" ? "•".repeat(Math.min(String(raw).length, 12)) : (asNumber ?? text(raw));
  cell(
    {
      kind: "cell",
      row,
      col,
      value: shown,
      fill: C.input,
      align: "left",
      ...(rows > 1 ? { wrap: true } : {}),
      font: font({ size: S.body, color: empty ? C.placeholderInk : C.ink, italic: empty }),
    },
    ctx,
  );
  if (cols > 1 || rows > 1) ctx.ops.push({ kind: "merge", row, col, rows, cols });
  border(ctx, row, col, rows, cols);
  const { rule, message } = inputRule(type, node.props.rules);
  if (rule) ctx.ops.push({ kind: "validation", row, col, rule, ...(message ? { message } : {}) });
  rememberBinding(node, row, col, type === "number" ? "number" : "input", ctx);
  return rows;
}

const Input: Painter = (node, row, col, cols, ctx) => inputCell(node, row, col, Math.min(cols, 6), ctx);

const TextArea: Painter = (node, row, col, cols, ctx) => {
  const rows = Math.max(2, Math.min(8, num(node.props.rows) ?? 3));
  return inputCell({ ...node, props: { ...node.props, type: "text" } }, row, col, Math.min(cols, 8), ctx, rows);
};

function optionsOf(items: unknown): { value: string; label: string }[] {
  return list(items).flatMap((item) => (isEl(item) ? [{ value: text(item.props.value), label: text(item.props.label || item.props.value) }] : []));
}

const Select: Painter = (node, row, col, cols, ctx) => {
  const width = Math.min(cols, 4);
  const options = optionsOf(node.props.items);
  const value = text(current(node, ctx));
  const match = options.find((option) => option.value === value);
  const empty = !match && !value;
  line(ctx, row, col, width, match?.label || value || text(node.props.placeholder) || "Choose…", {
    fill: C.card,
    italic: empty,
    color: empty ? C.placeholderInk : C.ink,
  });
  border(ctx, row, col, 1, width);
  ctx.ops.push({ kind: "validation", row, col, list: options.map((option) => option.label) });
  rememberBinding(node, row, col, "select", ctx, options);
  return 1;
};

const SelectItem: Painter = (node, row, col, cols, ctx) => line(ctx, row, col, Math.min(cols, 3), text(node.props.label || node.props.value), { fill: C.card });

/** DatePicker: a real Excel date with date validation; a range is two cells, from and to. */
const DatePicker: Painter = (node, row, col, cols, ctx) => {
  const value = current(node, ctx);
  const range = node.props.mode === "range";
  const parts = range ? (Array.isArray(value) ? value : [value && typeof value === "object" ? (value as { from?: unknown }).from : null, value && typeof value === "object" ? (value as { to?: unknown }).to : null]) : [value];
  const width = Math.min(cols, range ? 6 : 3);
  const each = range ? Math.floor(width / 2) : width;
  parts.slice(0, range ? 2 : 1).forEach((part, index) => {
    const x = col + index * each;
    const serial = dateSerial(part);
    cell(
      {
        kind: "cell",
        row,
        col: x,
        value: serial ?? (range ? (index === 0 ? "From" : "To") : "yyyy-mm-dd"),
        numFmt: serial != null ? "yyyy-mm-dd" : undefined,
        fill: C.input,
        font: font({ size: S.body, color: serial != null ? C.ink : C.placeholderInk, italic: serial == null }),
      },
      ctx,
    );
    if (each > 1) ctx.ops.push({ kind: "merge", row, col: x, rows: 1, cols: each });
    border(ctx, row, x, 1, each);
    ctx.ops.push({ kind: "validation", row, col: x, rule: { kind: "date" }, message: "Type a date, such as 2026-12-14." });
    rememberBinding(node, row, x, "date", ctx, undefined, range ? { key: index } : {});
  });
  return 1;
};

/** Slider: the number, typed, kept between min and max by data validation, with a data bar for its position. */
const Slider: Painter = (node, row, col, cols, ctx) => {
  const min = num(node.props.min) ?? 0;
  const max = num(node.props.max) ?? 100;
  const step = num(node.props.step);
  const fallback = list(node.props.defaultValue)[0] ?? min;
  const raw = current(node, ctx, fallback);
  const value = num(Array.isArray(raw) ? raw[0] : raw) ?? min;
  const width = Math.min(cols, 4);
  let y = row;
  if (text(node.props.label)) y += line(ctx, y, col, width, text(node.props.label), { size: S.label, color: C.label });
  cell({ kind: "cell", row: y, col, value, fill: C.input, align: "left", font: font({ bold: true, size: S.body, color: C.ink }) }, ctx);
  if (width > 1) ctx.ops.push({ kind: "merge", row: y, col, rows: 1, cols: width });
  border(ctx, y, col, 1, width);
  const integer = step == null || Number.isInteger(step);
  ctx.ops.push({ kind: "validation", row: y, col, rule: { kind: "number", min, max, integer }, message: `Type a number from ${min} to ${max}.` });
  ctx.ops.push({ kind: "cond", row: y, col, rows: 1, cols: 1, rule: { type: "dataBar", color: C.accent, min, max } });
  rememberBinding(node, y, col, "number", ctx, undefined, { key: 0 });
  return y - row + 1;
};

/** A checkbox per item: Excel's in-cell checkbox where the API has it, the label beside it. */
function checkGroup(node: El, row: number, col: number, cols: number, ctx: Ctx): number {
  const items = list(node.props.items).filter(isEl);
  const value = current(node, ctx);
  const record = value && typeof value === "object" && !Array.isArray(value) ? (value as Record<string, unknown>) : {};
  const width = Math.min(cols, 8);
  items.forEach((item, index) => {
    const y = row + index;
    const key = text(item.props.name) || text(item.props.label) || String(index);
    const checked = key in record ? bool(record[key]) : bool(item.props.defaultChecked);
    cell({ kind: "cell", row: y, col, value: checked, align: "center", font: font({ size: S.body, color: C.accent }) }, ctx);
    ctx.ops.push({ kind: "checkbox", row: y, col });
    const label = text(item.props.label) || humanize(key);
    const description = text(item.props.description);
    line(ctx, y, col + 1, description ? Math.min(3, width - 1) : width - 1, label);
    if (description && width > 4) line(ctx, y, col + 4, width - 4, description, { size: S.label, color: C.label });
    rememberBinding(node, y, col, "checkbox", ctx, undefined, { key });
  });
  return Math.max(items.length, 1);
}

const CheckBoxGroup: Painter = checkGroup;
const SwitchGroup: Painter = (node, row, col, cols, ctx) => {
  const at = ctx.ops.length;
  const rows = checkGroup(node, row, col, cols, ctx);
  const look = surface(node.props.variant ?? "clear");
  if (look.fill) fill(ctx, at, row, col, rows, Math.min(cols, 8), look.fill);
  if (look.border) border(ctx, row, col, rows, Math.min(cols, 8));
  return rows;
};

const CheckBoxItem: Painter = (node, row, col, cols, ctx) => {
  cell({ kind: "cell", row, col, value: bool(node.props.defaultChecked), align: "center" }, ctx);
  ctx.ops.push({ kind: "checkbox", row, col });
  line(ctx, row, col + 1, Math.max(cols - 1, 1), text(node.props.label));
  return 1;
};
const SwitchItem = CheckBoxItem;

/** RadioGroup: one row per option; clicking a row picks it. */
const RadioGroup: Painter = (node, row, col, cols, ctx) => {
  const items = list(node.props.items).filter(isEl);
  const value = text(current(node, ctx, node.props.defaultValue));
  const id = idOf(node, ctx) ?? `radio_${row}`;
  const width = Math.min(cols, 8);
  items.forEach((item, index) => {
    const y = row + index;
    const on = text(item.props.value) === value;
    line(ctx, y, col, 1, on ? "◉" : "○", { align: "center", color: C.accent, bold: true });
    const description = text(item.props.description);
    line(ctx, y, col + 1, description ? Math.min(3, width - 1) : width - 1, text(item.props.label), { bold: on });
    if (description && width > 4) line(ctx, y, col + 4, width - 4, description, { size: S.label, color: C.label });
    clickable(ctx, `${id}.option.${index}`, y, col, 1, width, text(item.props.label), null, {
      kind: "field",
      target: target(node),
      field: text(node.props.name),
      form: ctx.form,
      value: text(item.props.value),
    });
  });
  return Math.max(items.length, 1);
};

const RadioItem: Painter = (node, row, col, cols, ctx) => {
  line(ctx, row, col, 1, "○", { align: "center", color: C.accent });
  line(ctx, row, col + 1, Math.max(cols - 1, 1), text(node.props.label));
  return 1;
};

function picked(node: El, ctx: Ctx): string[] {
  const value = current(node, ctx, node.props.defaultValue);
  if (Array.isArray(value)) return value.map((item) => text(item));
  return value == null || value === "" ? [] : [text(value)];
}

/** Chips: one cell per chip; a click picks it (single) or toggles it (multiple). */
const Chips: Painter = (node, row, col, cols, ctx) => {
  const items = list(node.props.items).filter(isEl);
  const chosen = picked(node, ctx);
  const id = idOf(node, ctx) ?? `chips_${row}`;
  const multiple = node.props.type === "multiple";
  let x = col;
  let y = row;
  items.forEach((item, index) => {
    const label = `${item.props.icon ? `${glyph(isEl(item.props.icon) ? item.props.icon.props.name : item.props.icon).text} ` : ""}${text(item.props.label || item.props.value)}`;
    const width = Math.max(2, Math.min(4, Math.ceil(textWidth(label, null, true) / theme.colWidth) + 1));
    if (x > col && x + width > col + cols) {
      x = col;
      y += 1;
    }
    const on = chosen.includes(text(item.props.value));
    const disabled = bool(item.props.disabled);
    line(ctx, y, x, width, label, { align: "center", bold: on, fill: on ? C.accent : C.card, color: disabled ? C.placeholderInk : on ? C.accentInk : C.ink });
    if (!disabled) {
      clickable(ctx, `${id}.chip.${index}`, y, x, 1, width, label, null, {
        kind: "field",
        target: null,
        field: text(node.props.name),
        form: ctx.form,
        componentType: "Chips",
        value: text(item.props.value),
        ...(multiple ? { toggle: true } : {}),
      });
    }
    x += width;
  });
  return y - row + 1;
};

const ChipItem: Painter = (node, row, col, cols, ctx) => line(ctx, row, col, Math.min(cols, 3), text(node.props.label || node.props.value), { align: "center", fill: C.card });

/** OptionCards: two-row cards, two or three across; a click picks or toggles one. */
const OptionCards: Painter = (node, row, col, cols, ctx) => {
  const items = list(node.props.items).filter(isEl);
  const chosen = picked(node, ctx);
  const id = idOf(node, ctx) ?? `options_${row}`;
  const multiple = node.props.type === "multiple";
  const perRow = cols >= 12 ? 3 : 2;
  const width = Math.max(3, Math.floor(cols / perRow));
  let tallest = 0;
  items.forEach((item, index) => {
    const x = col + (index % perRow) * width;
    const y = row + Math.floor(index / perRow) * 3;
    const on = chosen.includes(text(item.props.value));
    const top = item.props.topContent;
    const icon = isEl(top) && top.typeName === "Icon" ? `${glyph(top.props.name).text}  ` : "";
    line(ctx, y, x, width, `${icon}${text(item.props.title)}`, { bold: true, fill: on ? C.accent : C.paper, color: on ? C.accentInk : C.ink });
    line(ctx, y + 1, x, width, text(item.props.subtitle), { size: S.label, fill: on ? C.totals : C.paper, color: C.label });
    border(ctx, y, x, 2, width, on ? C.accent : C.line);
    if (!bool(item.props.disabled)) {
      clickable(ctx, `${id}.card.${index}`, y, x, 2, width, text(item.props.title), null, {
        kind: "field",
        target: null,
        field: text(node.props.name),
        form: ctx.form,
        componentType: "OptionCards",
        value: text(item.props.value),
        ...(multiple ? { toggle: true } : {}),
      });
    }
    tallest = Math.max(tallest, y - row + 2);
  });
  return Math.max(tallest, 1);
};

const OptionCard: Painter = (node, row, col, cols, ctx) => {
  line(ctx, row, col, Math.min(cols, 4), text(node.props.title), { bold: true });
  line(ctx, row + 1, col, Math.min(cols, 4), text(node.props.subtitle), { size: S.label, color: C.label });
  border(ctx, row, col, 2, Math.min(cols, 4));
  return 2;
};

// ─── Buttons ─────────────────────────────────────────────────────────────────

const Button: Painter = (node, row, col, cols, ctx) => {
  const width = Math.min(cols, 3);
  const variant = text(node.props.variant) || "primary";
  const danger = node.props.type === "destructive";
  const solid = variant === "primary";
  const ink = danger ? C.bad : C.accent;
  const label = text(node.props.label);
  line(ctx, row, col, width, label, {
    bold: true,
    align: "center",
    fill: solid ? ink : variant === "secondary" ? C.paper : undefined,
    color: solid ? C.accentInk : ink,
  });
  if (variant !== "tertiary") border(ctx, row, col, 1, width, ink);
  const id = idOf(node, ctx);
  if (id) clickable(ctx, id, row, col, 1, width, label, node.props.action);
  return 1;
};

const Buttons: Painter = (node, row, col, cols, ctx) => {
  const items = list(node.props.buttons);
  if (node.props.direction === "column") return layoutColumn(items, row, col, Math.min(cols, 3), ctx, 0);
  return layoutRow(items, row, col, cols, ctx, Math.min(3, Math.max(2, Math.floor(cols / Math.max(items.length, 1)))));
};

const IconButton: Painter = (node, row, col, _cols, ctx) => {
  const icon = isEl(node.props.icon) ? node.props.icon.props.name : node.props.icon;
  const solid = (text(node.props.variant) || "primary") === "primary";
  line(ctx, row, col, 1, glyph(icon).text, { align: "center", bold: true, fill: solid ? C.accent : C.paper, color: solid ? C.accentInk : C.accent });
  border(ctx, row, col, 1, 1, C.accent);
  ctx.ops.push({ kind: "note", row, col, text: text(node.props.name) });
  const id = idOf(node, ctx);
  if (id) clickable(ctx, id, row, col, 1, 1, text(node.props.name), node.props.action);
  return 1;
};

// ─── Data display ────────────────────────────────────────────────────────────

function tagCell(ctx: Ctx, row: number, col: number, width: number, label: string, variant: unknown, icon?: unknown): void {
  const tone = C.tone[toneOf(variant)];
  const prefix = icon ? `${glyph(isEl(icon) ? icon.props.name : icon).text} ` : "";
  line(ctx, row, col, width, `${prefix}${label}`, { bold: true, size: S.tag, align: "center", fill: tone.fill, color: tone.ink });
}

const Tag: Painter = (node, row, col, cols, ctx) => {
  const label = text(node.props.text);
  const width = Math.min(cols, Math.max(1, Math.min(4, Math.ceil(textWidth(label, null, true) / theme.colWidth + 0.4))));
  tagCell(ctx, row, col, width, label, node.props.variant, node.props.icon);
  return 1;
};

const TagBlock: Painter = (node, row, col, cols, ctx) => {
  const tags = list(node.props.tags).map((tag) => (isEl(tag) ? text(tag.props.text) : text(tag)));
  let x = col;
  let y = row;
  for (const tag of tags) {
    const width = Math.max(1, Math.min(4, Math.ceil(textWidth(tag, null, true) / theme.colWidth + 0.4)));
    if (x > col && x + width > col + cols) {
      x = col;
      y += 1;
    }
    tagCell(ctx, y, x, width, tag, "neutral");
    x += width;
  }
  return y - row + 1;
};

const Icon: Painter = (node, row, col, _cols, ctx) => {
  line(ctx, row, col, 1, glyph(node.props.name).text, { align: "center", color: C.accent, size: 14 });
  return 1;
};

/** EntityList: label on the left, value on the right, with header and footer rows. */
const EntityList: Painter = (node, row, col, cols, ctx) => {
  const width = Math.min(cols, 8);
  const valueCols = Math.max(2, Math.floor(width / 3));
  let y = row;
  const entry = (item: unknown, style: { bold?: boolean; fill?: string; top?: boolean }) => {
    if (!item || typeof item !== "object") return;
    const record = item as { left?: unknown; right?: unknown; rightVariant?: unknown };
    line(ctx, y, col, width - valueCols, text(record.left), { bold: style.bold, fill: style.fill, color: style.bold ? C.ink : C.label });
    const asNumber = record.rightVariant === "number" ? num(record.right) : null;
    line(ctx, y, col + width - valueCols, valueCols, asNumber ?? text(record.right), {
      bold: style.bold,
      fill: style.fill,
      align: "right",
      ...(asNumber != null ? { numFmt: Number.isInteger(asNumber) ? "#,##0" : "#,##0.00" } : {}),
    });
    if (style.top) ctx.ops.push({ kind: "border", row: y, col, rows: 1, cols: width, color: C.line });
    y += 1;
  };
  entry(node.props.header, { bold: true, fill: C.card });
  for (const item of list(node.props.rows)) entry(item, {});
  entry(node.props.footer, { bold: true, top: true });
  return Math.max(y - row, 1);
};

/** ListBlock: numbered (or thumbnail) rows with a title, a subtitle and an optional action cell. */
const ListBlock: Painter = (node, row, col, cols, ctx) => {
  const items = list(node.props.items).filter(isEl);
  const small = node.props.size === "small";
  let y = row;
  items.forEach((item, index) => {
    y += listRow(item, node.props.variant === "image" ? null : index + 1, small, y, col, cols, ctx);
  });
  return Math.max(y - row, 1);
};

function listRow(item: El, number: number | null, small: boolean, row: number, col: number, cols: number, ctx: Ctx): number {
  const width = Math.min(cols, 10);
  const imageSrc = item.props.image && typeof item.props.image === "object" ? text((item.props.image as { src?: unknown }).src) : "";
  const subtitle = text(item.props.subtitle);
  const rows = small || !subtitle ? 1 : 2;
  if (number == null && imageSrc) image(ctx, row, col, rows, 1, imageSrc, text((item.props.image as { alt?: unknown }).alt));
  else line(ctx, row, col, 1, number ?? "•", { align: "center", bold: true, color: C.accent });
  const actionCols = item.props.action ? 2 : 0;
  line(ctx, row, col + 1, width - 1 - actionCols, text(item.props.title), { bold: true });
  if (rows > 1) line(ctx, row + 1, col + 1, width - 1 - actionCols, subtitle, { size: S.label, color: C.label });
  else if (subtitle && small) ctx.ops.push({ kind: "note", row, col: col + 1, text: subtitle });
  if (item.props.action) {
    const label = text(item.props.actionLabel) || "Open ▸";
    line(ctx, row, col + width - actionCols, actionCols, label, { bold: true, align: "center", color: C.accent });
    const id = idOf(item, ctx) ?? `list_${row}`;
    clickable(ctx, id, row, col, rows, width, label, item.props.action);
  }
  bottomRule(ctx, row + rows - 1, col, width);
  return rows;
}

const ListItem: Painter = (node, row, col, cols, ctx) => listRow(node, null, false, row, col, cols, ctx);

const TEXT_SIZE: Record<string, number> = { xs: 9, sm: S.label, md: S.body, lg: 15 };

function textLine(node: El, bold: boolean, row: number, col: number, cols: number, ctx: Ctx): number {
  const size = TEXT_SIZE[text(node.props.size)] ?? S.body;
  const value = text(node.props.value);
  const asNumber = node.props.variant === "number" ? num(value.replace(/[$,%]/g, "")) : null;
  if (asNumber != null && /^[-+$\d,.%\s]+$/.test(value)) {
    const percent = value.includes("%");
    line(ctx, row, col, cols, percent ? asNumber / 100 : asNumber, {
      bold,
      size,
      numFmt: value.includes("$") ? (Number.isInteger(asNumber) ? '"$"#,##0' : '"$"#,##0.00') : percent ? "0.0%" : Number.isInteger(asNumber) ? "#,##0" : "#,##0.00",
      align: "left",
    });
  } else para(ctx, row, col, cols, plain(value), { bold, size });
  const subtext = text(node.props.subtext);
  if (!subtext) return 1;
  const metric = node.props.subtextVariant === "metric";
  const color = metric ? (/^\s*-/.test(subtext) ? C.bad : /^\s*\+/.test(subtext) ? C.good : C.label) : C.label;
  line(ctx, row + 1, col, cols, subtext, { size: S.label, color, bold: metric });
  return 2;
}

const Text: Painter = (node, row, col, cols, ctx) => textLine(node, false, row, col, cols, ctx);
const BoldText: Painter = (node, row, col, cols, ctx) => textLine(node, true, row, col, cols, ctx);

const IconText: Painter = (node, row, col, cols, ctx) => {
  const icon = isEl(node.props.icon) ? node.props.icon.props.name : node.props.icon;
  const tone = C.tone[toneOf(node.props.iconVariant)];
  line(ctx, row, col, 1, glyph(icon).text, { align: "center", fill: tone.fill, color: tone.ink, size: 13 });
  const vertical = node.props.layout === "vertical";
  const x = vertical ? col : col + 1;
  const width = vertical ? cols : Math.max(cols - 1, 1);
  const y = vertical ? row + 1 : row;
  line(ctx, y, x, width, text(node.props.title), { bold: bool(node.props.bold) });
  if (!text(node.props.subtitle)) return y - row + 1;
  line(ctx, y + 1, x, width, text(node.props.subtitle), { size: S.label, color: C.label });
  return y - row + 2;
};

const ImageText: Painter = (node, row, col, cols, ctx) => {
  const vertical = node.props.layout === "vertical";
  if (vertical) {
    image(ctx, row, col, 3, Math.min(cols, 2), text(node.props.src), text(node.props.alt));
    line(ctx, row + 3, col, cols, text(node.props.title), { bold: bool(node.props.bold) });
    if (text(node.props.subtitle)) line(ctx, row + 4, col, cols, text(node.props.subtitle), { size: S.label, color: C.label });
    return text(node.props.subtitle) ? 5 : 4;
  }
  image(ctx, row, col, 2, 1, text(node.props.src), text(node.props.alt));
  line(ctx, row, col + 1, Math.max(cols - 1, 1), text(node.props.title), { bold: bool(node.props.bold) });
  line(ctx, row + 1, col + 1, Math.max(cols - 1, 1), text(node.props.subtitle), { size: S.label, color: C.label });
  return 2;
};

const ImageTextLarge: Painter = (node, row, col, cols, ctx) => {
  image(ctx, row, col, 6, cols, text(node.props.src), text(node.props.alt));
  line(ctx, row + 6, col, cols, text(node.props.title), { bold: true, size: 14 });
  if (!text(node.props.subtitle)) return 7;
  line(ctx, row + 7, col, cols, text(node.props.subtitle), { size: S.label, color: C.label });
  return 8;
};

function trendText(trend: unknown): { text: string; color: string } | null {
  if (!trend || typeof trend !== "object") return null;
  const record = trend as { direction?: unknown; value?: unknown };
  const value = num(record.value);
  if (value == null) return null;
  const up = record.direction !== "down";
  return { text: `${up ? "▲" : "▼"} ${Math.abs(value)}%`, color: deltaColor("", up ? 1 : -1) };
}

const MetricIndicatorInline: Painter = (node, row, col, cols, ctx) => {
  const trend = trendText(node.props.trend);
  const width = Math.min(cols, 6);
  // The trend sits beside the value when there is room, else under it.
  const beside = !!trend && width >= 5;
  const trendCols = beside ? 2 : 0;
  line(ctx, row, col, width - trendCols, text(node.props.value), { bold: true, size: S.metric });
  ctx.ops.push({ kind: "rowHeight", row, height: 30 });
  let y = row + 1;
  if (trend) {
    if (beside) line(ctx, row, col + width - trendCols, trendCols, trend.text, { bold: true, size: S.label, color: trend.color });
    else y += line(ctx, y, col, width, trend.text, { bold: true, size: S.label, color: trend.color });
  }
  if (text(node.props.subtext)) y += line(ctx, y, col, width, text(node.props.subtext), { size: S.label, color: C.label });
  return y - row;
};

const MetricIndicatorWithStrikethrough: Painter = (node, row, col, cols, ctx) => {
  const trend = trendText(node.props.trend);
  const width = Math.min(cols, 6);
  const previous = text(node.props.previousValue);
  const side = (previous ? 2 : 0) + (trend ? 2 : 0);
  // On a wide slot everything is one row; on a narrow one the old price and the trend go under the value.
  const beside = side > 0 && width - side >= 2;
  line(ctx, row, col, beside ? width - side : width, text(node.props.value), { bold: true, size: S.metric });
  ctx.ops.push({ kind: "rowHeight", row, height: 30 });
  let y = row + 1;
  if (side > 0) {
    const at = beside ? row : y;
    let x = beside ? col + width - side : col;
    const each = beside ? 2 : previous && trend ? Math.max(1, Math.floor(width / 2)) : width;
    if (previous) {
      line(ctx, at, x, each, previous, { color: C.label, strike: true });
      x += each;
    }
    if (trend) line(ctx, at, x, beside ? 2 : Math.max(1, col + width - x), trend.text, { bold: true, size: S.label, color: trend.color });
    if (!beside) y += 1;
  }
  if (text(node.props.subtext)) y += line(ctx, y, col, width, text(node.props.subtext), { size: S.label, color: C.label });
  return y - row;
};

// ─── Cards ───────────────────────────────────────────────────────────────────

/**
 * A grid of cards, two across (three on a wide sheet), or one row for a carousel. Each card is a
 * bordered block; a block-level action makes every card a clickable cell range.
 */
function cardGrid(node: El, row: number, col: number, cols: number, ctx: Ctx, drawItem: (item: El, row: number, col: number, cols: number) => number, opts: { fill?: (item: El) => string | undefined } = {}): number {
  const items = list(node.props.items).filter(isEl);
  if (items.length === 0) return placeholder(row, col, cols, ctx);
  const carousel = node.props.layout === "carousel";
  const perRow = carousel ? items.length : cols >= 12 ? 2 : 1;
  const width = carousel ? Math.max(4, Math.floor(cols / Math.min(items.length, 3))) : Math.floor(cols / perRow);
  const id = idOf(node, ctx) ?? `cards_${row}`;
  let y = row;
  for (let start = 0; start < items.length; start += perRow) {
    const band = items.slice(start, start + perRow);
    const marks: { at: number; x: number; item: El }[] = [];
    let tallest = 0;
    band.forEach((item, index) => {
      const x = col + index * width;
      const at = ctx.ops.length;
      const height = Math.max(1, drawItem(item, y, x, width));
      marks.push({ at, x, item });
      tallest = Math.max(tallest, height);
    });
    // Fills go under each card's content; walk back so earlier splice points stay valid.
    for (let i = marks.length - 1; i >= 0; i--) {
      const { at, x, item } = marks[i];
      const color = opts.fill?.(item) ?? C.paper;
      fill(ctx, at, y, x, tallest, width, color);
    }
    marks.forEach(({ x, item }, index) => {
      border(ctx, y, x, tallest, width);
      if (node.props.action) clickable(ctx, `${id}.card.${start + index}`, y, x, tallest, width, text(item.props.id) || "card", node.props.action);
    });
    y += tallest + (start + perRow < items.length ? 1 : 0);
  }
  return y - row;
}

function snippetItem(item: El, row: number, col: number, cols: number, ctx: Ctx): number {
  const valueCols = item.props.rhs ? Math.max(2, Math.floor(cols / 3)) : 0;
  const left = paint(item.props.lhs, row, col, cols - valueCols, ctx);
  let right = 0;
  if (isEl(item.props.rhs)) {
    const rhs = item.props.rhs;
    line(ctx, row, col + cols - valueCols, valueCols, text(rhs.props.value), { bold: rhs.typeName === "BoldText", align: "right" });
    right = 1;
  }
  return Math.max(left, right);
}

function overviewItem(item: El, row: number, col: number, cols: number, ctx: Ctx): number {
  let y = row;
  y += paint(item.props.top, y, col, cols, ctx);
  if (item.props.bottom != null) y += paint(item.props.bottom, y, col, cols, ctx);
  return y - row;
}

function contextItem(item: El, row: number, col: number, cols: number, ctx: Ctx): number {
  let y = row;
  if (text(item.props.bgImageSrc)) y += image(ctx, y, col, 4, cols, text(item.props.bgImageSrc), text(item.props.bgImageAlt));
  const title = item.props.title;
  if (isEl(title)) {
    tagCell(ctx, y, col, Math.min(cols, 3), text(title.props.text), title.props.variant, title.props.icon);
    y += 1;
  } else if (text(title)) y += line(ctx, y, col, cols, text(title), { bold: true });
  if (text(item.props.body)) y += para(ctx, y, col, cols, plain(text(item.props.body)), { bold: true });
  return y - row;
}

function compositeItem(item: El, row: number, col: number, cols: number, ctx: Ctx): number {
  let y = row;
  if (item.props.header != null) y += paint(item.props.header, y, col, cols, ctx);
  for (const part of list(item.props.body)) y += paint(part, y, col, cols, ctx);
  const footer = item.props.footer as { price?: unknown; button?: unknown } | null | undefined;
  if (footer && typeof footer === "object") {
    const priceHeight = footer.price != null ? paint(footer.price, y, col, Math.max(cols - 3, 1), ctx) : 0;
    const buttonHeight = footer.button != null ? paint(footer.button, y, col + Math.max(cols - 3, 0), Math.min(3, cols), ctx) : 0;
    y += Math.max(priceHeight, buttonHeight);
  }
  return y - row;
}

function visualItem(item: El, row: number, col: number, cols: number, ctx: Ctx): number {
  let y = row;
  y += image(ctx, y, col, 5, cols, text(item.props.bgImageSrc), text(item.props.bgImageAlt));
  if (isEl(item.props.tag)) {
    tagCell(ctx, y, col, Math.min(cols, 3), text(item.props.tag.props.text), item.props.tag.props.variant, item.props.tag.props.icon);
    y += 1;
  }
  if (item.props.body != null) y += paint(item.props.body, y, col, cols, ctx);
  return y - row;
}

const SnippetCardBlock: Painter = (node, row, col, cols, ctx) => cardGrid(node, row, col, cols, ctx, (item, y, x, w) => snippetItem(item, y, x, w, ctx));
const OverviewCardBlock: Painter = (node, row, col, cols, ctx) => cardGrid(node, row, col, cols, ctx, (item, y, x, w) => overviewItem(item, y, x, w, ctx));
const ContextCardBlock: Painter = (node, row, col, cols, ctx) =>
  cardGrid(node, row, col, cols, ctx, (item, y, x, w) => contextItem(item, y, x, w, ctx), { fill: (item) => (item.props.bgColor === "gray" ? C.card : undefined) });
const CompositeCardBlock: Painter = (node, row, col, cols, ctx) => cardGrid(node, row, col, cols, ctx, (item, y, x, w) => compositeItem(item, y, x, w, ctx));
const VisualCardBlock: Painter = (node, row, col, cols, ctx) => cardGrid(node, row, col, cols, ctx, (item, y, x, w) => visualItem(item, y, x, w, ctx));

/** A card item drawn on its own, outside its block: the same card, alone. */
const single =
  (draw: (item: El, row: number, col: number, cols: number, ctx: Ctx) => number): Painter =>
  (node, row, col, cols, ctx) => {
    const width = Math.min(cols, 6);
    const at = ctx.ops.length;
    const height = Math.max(1, draw(node, row, col, width, ctx));
    fill(ctx, at, row, col, height, width, C.paper);
    border(ctx, row, col, height, width);
    return height;
  };

// ─── The table ───────────────────────────────────────────────────────────────

export const OPENUI_PAINTERS: Record<string, Painter> = {
  Card,
  CardHeader,
  TextContent,
  MarkDownRenderer,
  Callout,
  TextCallout,
  Image,
  ImageBlock,
  ImageGallery,
  CodeBlock,
  InlineHeader,
  Table,
  Col,
  EditableTable,
  BarChart,
  LineChart,
  AreaChart,
  RadarChart,
  HorizontalBarChart,
  Series: dataLine(["category", "values"]),
  PieChart,
  RadialChart,
  SingleStackedBarChart,
  Slice: dataLine(["category", "value"]),
  ScatterChart,
  ScatterSeries: dataLine(["name", "points"]),
  Point: dataLine(["x", "y"]),
  Form,
  FormControl,
  Label,
  Input,
  TextArea,
  Select,
  SelectItem,
  DatePicker,
  Slider,
  CheckBoxGroup,
  CheckBoxItem,
  RadioGroup,
  RadioItem,
  SwitchGroup,
  SwitchItem,
  ChipItem,
  Chips,
  OptionCard,
  OptionCards,
  Button,
  Buttons,
  IconButton,
  Stack,
  Tabs,
  TabItem,
  Accordion,
  AccordionItem,
  Steps,
  StepsItem,
  Carousel,
  Separator,
  TagBlock,
  Tag,
  Icon,
  EntityList,
  ListBlock,
  ListItem,
  Text,
  BoldText,
  IconText,
  ImageText,
  ImageTextLarge,
  MetricIndicatorInline,
  MetricIndicatorWithStrikethrough,
  SnippetCardItem: single(snippetItem),
  SnippetCardBlock,
  OverviewCardItem: single(overviewItem),
  OverviewCardBlock,
  ContextCardItem: single(contextItem),
  ContextCardBlock,
  CompositeCardItem: single(compositeItem),
  CompositeCardBlock,
  VisualCardItem: single(visualItem),
  VisualCardBlock,
  Modal,
};
