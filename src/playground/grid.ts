import type { FakeExcel } from "../office/fake-excel";
import { toA1 } from "../render/address";
import type { CellSnapshot, SheetSnapshot } from "../render/snapshot";
import { chartSvg } from "./charts";
import { editText, formatValue } from "./numfmt";

/**
 * An Excel-like view of the in-memory workbook. It only reads the workbook's state and forwards
 * a person's actions to it as Excel would raise them: a click or a drag is a selection change, a
 * typed value or a dropdown pick is a cell edit. The add-in's session listens to those events.
 */

/** Points to CSS pixels. Office.js widths, heights and font sizes are in points. */
const PX = 96 / 72;
const ROW_HDR = 44;
const COL_HDR = 22;
const DEFAULT_COL_PT = 48;
const DEFAULT_ROW_PT = 15;
/** Office 2023 theme accent 1: the row lines and outline of a TableStyleLight9 table. */
const TABLE_LINE = "#156082";
/** Single quotes, because this goes inside a style="" attribute. */
const FONT_STACK = `'Aptos Narrow', 'Segoe UI', Carlito, Calibri, 'Liberation Sans', Arial, sans-serif`;

interface Rect {
  row: number;
  col: number;
  rows: number;
  cols: number;
}

interface Block {
  root: HTMLDivElement;
  rowhdr: HTMLDivElement;
  content: HTMLDivElement;
  sel: HTMLDivElement;
  charts: HTMLDivElement;
  pop: HTMLDivElement;
  first: number;
  last: number;
}

function div(className: string): HTMLDivElement {
  const node = document.createElement("div");
  node.className = className;
  return node;
}

function esc(text: string): string {
  return text.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;").replaceAll('"', "&quot;");
}

function letters(col: number): string {
  return toA1(0, col).replace(/\d+$/, "");
}

function fontFamily(name: string | null | undefined): string {
  return name ? `'${name.replace(/['"]/g, "")}', ${FONT_STACK}` : FONT_STACK;
}

/** The value as the cell stores it: a number stays a number, so formats apply. */
function stored(cell: CellSnapshot | undefined): string | number | boolean | null {
  if (!cell || cell.text === "") return null;
  if (cell.value !== undefined) return cell.value;
  if (cell.text === "true" || cell.text === "false") return cell.text === "true";
  const n = Number(cell.text);
  return Number.isFinite(n) && /^-?[\d.]+(e[+-]?\d+)?$/i.test(cell.text) ? n : cell.text;
}

export interface GridView {
  /** Redraw now. */
  refresh(): void;
}

export function mountGrid(root: HTMLElement, book: FakeExcel): GridView {
  root.replaceChildren();
  const fx = div("pg-fx");
  const namebox = div("pg-namebox");
  const fxIcon = div("pg-fx-icon");
  fxIcon.innerHTML = `<span class="x">✕</span><span class="v">✓</span><i>fx</i>`;
  const fxText = div("pg-fx-text");
  fx.append(namebox, fxIcon, fxText);

  const scroller = div("pg-grid");
  scroller.tabIndex = 0;
  scroller.setAttribute("role", "grid");
  scroller.setAttribute("aria-label", "Worksheet");
  const head = div("pg-colhdr");
  const corner = div("pg-corner");
  const lettersRow = div("pg-letters");
  head.append(corner, lettersRow);

  const makeBlock = (kind: string): Block => {
    const block: Block = {
      root: div(`pg-block ${kind}`),
      rowhdr: div("pg-rowhdr"),
      content: div("pg-content"),
      sel: div("pg-sel-layer"),
      charts: div("pg-chart-layer"),
      pop: div("pg-pop-layer"),
      first: 0,
      last: 0,
    };
    block.root.append(block.rowhdr, block.content, block.sel, block.charts, block.pop);
    return block;
  };
  const frozen = makeBlock("frozen");
  const body = makeBlock("body");
  const empty = div("pg-empty");
  empty.innerHTML =
    "<strong>This is an empty sheet.</strong> Pick a demo or describe a sheet in the pane, and the renderer draws it here as cells, tables and charts.";
  scroller.append(head, frozen.root, body.root, empty);

  const tabs = div("pg-tabs");
  const status = div("pg-statusbar");
  root.append(fx, scroller, tabs, status);

  // A person's in-cell editor and dropdown, kept across redraws so typing is not interrupted.
  const editor = document.createElement("input");
  editor.className = "pg-editor";
  editor.spellcheck = false;
  editor.setAttribute("aria-label", "Cell editor");
  const arrow = document.createElement("button");
  arrow.type = "button";
  arrow.className = "pg-dd-arrow";
  arrow.tabIndex = -1;
  arrow.setAttribute("aria-label", "Open the list");
  arrow.innerHTML = `<svg viewBox="0 0 10 6" width="10" height="6"><path d="M0 0 L5 6 L10 0 Z" fill="currentColor"/></svg>`;
  const list = div("pg-dd-list");
  list.setAttribute("role", "listbox");

  let sheet = book.active;
  let snap: SheetSnapshot = book.snapshot(sheet);
  let cells = new Map<string, CellSnapshot>();
  let colX: number[] = [0];
  let rowY: number[] = [0];
  let frozenRows = 0;
  /** A drag in progress: the rectangle shown before Excel hears about it. */
  let drag: { anchor: { row: number; col: number }; rect: Rect; fired: Rect } | null = null;
  let editing: { row: number; col: number; original: string } | null = null;
  let listFor: { row: number; col: number; items: string[]; index: number } | null = null;
  let hover: { row: number; col: number } | null = null;
  let queued = false;

  const key = (row: number, col: number) => `${row},${col}`;

  /** What is selected. Excel shows a selection that cuts a merge as the whole merge. */
  function selection(): Rect {
    return drag?.rect ?? expand(book.selectionOf(sheet));
  }

  /** The anchor of a merge that covers (row, col), or the cell itself. */
  function anchorOf(row: number, col: number): Rect {
    for (const cell of cells.values()) {
      if (cell.mergeRows === 1 && cell.mergeCols === 1) continue;
      if (row >= cell.row && row < cell.row + cell.mergeRows && col >= cell.col && col < cell.col + cell.mergeCols) {
        return { row: cell.row, col: cell.col, rows: cell.mergeRows, cols: cell.mergeCols };
      }
    }
    return { row, col, rows: 1, cols: 1 };
  }

  /** Grow a rectangle until no merge is cut by its edge, as Excel's selection does. */
  function expand(rect: Rect): Rect {
    let { row, col } = rect;
    let bottom = rect.row + rect.rows;
    let right = rect.col + rect.cols;
    for (let pass = 0; pass < 6; pass++) {
      let grown = false;
      for (const cell of cells.values()) {
        if (cell.mergeRows === 1 && cell.mergeCols === 1) continue;
        const r2 = cell.row + cell.mergeRows;
        const c2 = cell.col + cell.mergeCols;
        const touches = cell.row < bottom && r2 > row && cell.col < right && c2 > col;
        if (!touches) continue;
        if (cell.row < row || r2 > bottom || cell.col < col || c2 > right) {
          row = Math.min(row, cell.row);
          col = Math.min(col, cell.col);
          bottom = Math.max(bottom, r2);
          right = Math.max(right, c2);
          grown = true;
        }
      }
      if (!grown) break;
    }
    return { row, col, rows: bottom - row, cols: right - col };
  }

  function same(a: Rect, b: Rect): boolean {
    return a.row === b.row && a.col === b.col && a.rows === b.rows && a.cols === b.cols;
  }

  /** Tell the workbook a person selected this rectangle. A button cell runs its action from here. */
  function choose(rect: Rect): void {
    book.select(sheet, rect.row, rect.col, rect.rows, rect.cols);
  }

  function blockFor(row: number): Block {
    return row < frozenRows ? frozen : body;
  }

  function cellBox(rect: Rect): { x: number; y: number; w: number; h: number; block: Block } {
    const block = blockFor(rect.row);
    const top = block === frozen ? 0 : rowY[frozenRows] ?? 0;
    const lastCol = Math.min(rect.col + rect.cols, colX.length - 1);
    const lastRow = Math.min(rect.row + rect.rows, rowY.length - 1, block === frozen ? frozenRows : rowY.length - 1);
    return {
      x: ROW_HDR + colX[rect.col],
      y: rowY[rect.row] - top,
      w: colX[lastCol] - colX[rect.col],
      h: rowY[lastRow] - rowY[rect.row],
      block,
    };
  }

  function measure(): void {
    const width = scroller.clientWidth || 1200;
    const height = scroller.clientHeight || 700;
    const widths = (snap.colWidths ?? []).map((pt) => pt * PX);
    let cols = Math.max(snap.cols + 2, 12);
    let used = widths.slice(0, cols).reduce((sum, w) => sum + w, 0) + Math.max(0, cols - widths.length) * DEFAULT_COL_PT * PX;
    while (used < width - ROW_HDR + DEFAULT_COL_PT * PX) {
      cols += 1;
      used += DEFAULT_COL_PT * PX;
    }
    colX = [0];
    for (let c = 0; c < cols; c++) colX.push(colX[c] + (widths[c] ?? DEFAULT_COL_PT * PX));
    let rows = Math.max(snap.rows + 12, 30);
    // A row without a set height grows to fit its largest font, as Excel's standard height does.
    const tallest = new Map<number, number>();
    for (const cell of snap.cells) {
      if (cell.hidden || cell.mergeRows > 1 || !cell.text) continue;
      tallest.set(cell.row, Math.max(tallest.get(cell.row) ?? 0, cell.size ?? 11));
    }
    const heightOf = (r: number) =>
      (snap.heights?.[r] ?? Math.max(DEFAULT_ROW_PT, Math.ceil((tallest.get(r) ?? 0) * 1.32 * 4) / 4)) * PX;
    rowY = [0];
    for (let r = 0; r < rows; r++) rowY.push(rowY[r] + heightOf(r));
    while (rowY[rows] < height) {
      rowY.push(rowY[rows] + heightOf(rows));
      rows += 1;
    }
  }

  function render(): void {
    queued = false;
    if (sheet !== book.active) {
      sheet = book.active;
      closeList();
      cancelEdit();
      scroller.scrollTo({ top: 0, left: 0 });
    }
    snap = book.snapshot(sheet);
    cells = new Map(snap.cells.map((cell) => [key(cell.row, cell.col), cell]));
    frozenRows = Math.min(snap.frozenRows ?? 0, 3);
    measure();
    const totalW = colX[colX.length - 1];
    const sel = selection();
    const active = anchorOf(sel.row, sel.col);

    // Column letters, with the selected columns marked.
    head.style.width = `${ROW_HDR + totalW}px`;
    lettersRow.innerHTML = colX
      .slice(0, -1)
      .map((x, c) => {
        const on = c >= sel.col && c < sel.col + sel.cols;
        return `<div class="pg-letter${on ? " on" : ""}" style="left:${x}px;width:${colX[c + 1] - x}px">${letters(c)}</div>`;
      })
      .join("");

    frozen.first = 0;
    frozen.last = frozenRows;
    body.first = frozenRows;
    body.last = rowY.length - 1;
    for (const block of [frozen, body]) drawBlock(block, totalW, sel);
    frozen.root.hidden = frozenRows === 0;

    drawSelection(sel, active);
    drawPopups(active);
    drawFormulaBar(active, sel);
    drawTabs();
    drawStatus(sel);
    const blank = snap.cells.length === 0 && snap.charts.length === 0;
    empty.hidden = !(blank && sheet === "Sheet1");
  }

  function drawBlock(block: Block, totalW: number, sel: Rect): void {
    const top = rowY[block.first];
    const height = rowY[block.last] - top;
    block.root.style.width = `${ROW_HDR + totalW}px`;
    block.root.style.height = `${height}px`;
    block.rowhdr.style.height = `${height}px`;
    const rows: string[] = [];
    for (let r = block.first; r < block.last; r++) {
      const on = r >= sel.row && r < sel.row + sel.rows;
      rows.push(`<div class="pg-rownum${on ? " on" : ""}" style="top:${rowY[r] - top}px;height:${rowY[r + 1] - rowY[r]}px">${r + 1}</div>`);
    }
    block.rowhdr.innerHTML = rows.join("");

    const html: string[] = [];
    if (snap.showGridlines) {
      for (let c = 1; c < colX.length; c++) html.push(`<div class="pg-vline" style="left:${ROW_HDR + colX[c] - 1}px;height:${height}px"></div>`);
      for (let r = block.first + 1; r <= block.last; r++) html.push(`<div class="pg-hline" style="top:${rowY[r] - top - 1}px;width:${totalW}px;left:${ROW_HDR}px"></div>`);
    }
    for (const cell of snap.cells) {
      if (cell.hidden || cell.row < block.first || cell.row >= block.last) continue;
      html.push(cellHtml(cell, top));
    }
    for (const table of snap.tables) {
      if (table.row < block.first || table.row >= block.last) continue;
      html.push(tableHtml(table, top));
    }
    block.content.innerHTML = html.join("");

    const charts: string[] = [];
    for (const chart of snap.charts) {
      if (chart.row < block.first || chart.row >= block.last) continue;
      const x = ROW_HDR + colX[Math.min(chart.col, colX.length - 1)];
      const y = rowY[Math.min(chart.row, rowY.length - 1)] - top;
      const w = colX[Math.min(chart.col + chart.cols, colX.length - 1)] - colX[Math.min(chart.col, colX.length - 1)];
      const h = rowY[Math.min(chart.row + chart.rows, rowY.length - 1)] - rowY[Math.min(chart.row, rowY.length - 1)];
      charts.push(
        `<div class="pg-chart" data-chart="${esc(chart.id)}" style="left:${x}px;top:${y}px;width:${w}px;height:${h}px">${chartSvg(chart, Math.round(w), Math.round(h))}</div>`,
      );
    }
    block.charts.innerHTML = charts.join("");
  }

  /** How far left-aligned text may run into empty cells on its right, as Excel lets it. */
  function overflowRight(cell: CellSnapshot): number {
    let col = cell.col + cell.mergeCols;
    while (col < colX.length - 1) {
      const next = cells.get(key(cell.row, col));
      if (next && (next.text !== "" || next.hidden)) break;
      if (snap.charts.length === 0 && col > cell.col + 12) break;
      col += 1;
    }
    return colX[col] - colX[cell.col];
  }

  function cellHtml(cell: CellSnapshot, top: number): string {
    const x = ROW_HDR + colX[cell.col];
    const y = rowY[cell.row] - top;
    const w = colX[Math.min(cell.col + cell.mergeCols, colX.length - 1)] - colX[cell.col];
    const h = rowY[Math.min(cell.row + cell.mergeRows, rowY.length - 1)] - rowY[cell.row];
    const box: string[] = [`left:${x}px`, `top:${y}px`, `width:${w}px`, `height:${h}px`];
    if (cell.fill) box.push(`background:${cell.fill}`);
    for (const edge of ["top", "bottom", "left", "right"] as const) {
      const color = cell.borders[edge];
      if (!color) continue;
      const style = cell.borderStyles?.[edge];
      box.push(style === "Double" ? `border-${edge}:3px double ${color}` : `border-${edge}:1px solid ${color}`);
    }
    const value = stored(cell);
    const size = (cell.size ?? 11) * PX;
    const chars = Math.max(1, Math.floor((w - 6) / (size * 0.55)));
    const shown = formatValue(value, cell.numFmt === "@" ? null : cell.numFmt, chars);
    const text = cell.numFmt === "@" && typeof value === "number" ? cell.text : shown.text;
    if (!text && box.length <= 4) return "";
    const numeric = typeof value === "number" && cell.numFmt !== "@";
    const align = cell.align ? cell.align.toLowerCase() : numeric ? "right" : typeof value === "boolean" ? "center" : "left";
    const spill = !cell.wrap && align === "left" && cell.mergeCols === 1 && cell.mergeRows === 1 && !numeric ? overflowRight(cell) : w;
    const style: string[] = [
      `font-family:${fontFamily(cell.font)}`,
      `font-size:${size.toFixed(2)}px`,
      `justify-content:${align === "center" ? "center" : align === "right" ? "flex-end" : "flex-start"}`,
      `text-align:${align}`,
    ];
    if (cell.bold) style.push("font-weight:700");
    if (cell.italic) style.push("font-style:italic");
    const color = shown.color ?? cell.color;
    if (color) style.push(`color:${color}`);
    if (spill > w) style.push(`width:${spill}px`);
    if (spill > w && snap.showGridlines && !cell.fill) style.push("background:#fff");
    const wrapClass = cell.wrap ? " wrap" : "";
    const dataAttr = cell.validation && cell.control !== "Checkbox" ? ` data-list="1"` : "";
    // Conditional formats: a status word takes its badge colors, a number its data bar.
    let bar = "";
    for (const rule of cell.cond ?? []) {
      if (rule.type === "equals" && String(value ?? "").toUpperCase() === rule.text.toUpperCase()) {
        box.push(`background:${rule.fill}`);
        style.push(`color:${rule.ink}`, "font-weight:600");
      } else if (rule.type === "dataBar" && typeof value === "number" && rule.max > rule.min) {
        const share = Math.max(0, Math.min(1, (value - rule.min) / (rule.max - rule.min)));
        bar = `<div class="pg-databar" style="width:${(share * 100).toFixed(1)}%;background:${rule.color}"></div>`;
      }
    }
    if (cell.strike) style.push("text-decoration:line-through");
    const note = cell.note ? `<div class="pg-note" title="${esc(cell.note)}"></div>` : "";
    if (cell.control === "Checkbox" || (cell.validation === "TRUE,FALSE" && typeof value === "boolean")) {
      const on = value === true;
      return `<div class="pg-cell" style="${box.join(";")}"><div class="pg-check${on ? " on" : ""}" data-row="${cell.row}" data-col="${cell.col}" role="checkbox" aria-checked="${on}">${on ? "✓" : ""}</div>${note}</div>`;
    }
    const image = /^=IMAGE\("([^"]+)"/i.exec(cell.formula ?? "");
    if (image) {
      return `<div class="pg-cell" style="${box.join(";")}"><img class="pg-image" src="${esc(image[1])}" alt="${esc(text)}" loading="lazy" referrerpolicy="no-referrer">${note}</div>`;
    }
    if (cell.link) {
      style.push("color:#2B5AA0", "text-decoration:underline");
      return `<div class="pg-cell" style="${box.join(";")}"${dataAttr}><a class="pg-text pg-link${wrapClass}" href="${esc(cell.link)}" target="_blank" rel="noopener" style="${style.join(";")}">${esc(text)}</a>${note}</div>`;
    }
    return `<div class="pg-cell" style="${box.join(";")}"${dataAttr}>${bar}<div class="pg-text${wrapClass}" style="${style.join(";")}">${esc(text)}</div>${note}</div>`;
  }

  function tableHtml(table: SheetSnapshot["tables"][number], top: number): string {
    // The snapshot counts a row under the table for its totals; the table itself is header plus body.
    const height = Math.max(1, table.rows - 1);
    const x = ROW_HDR + colX[table.col];
    const y = rowY[table.row] - top;
    const w = colX[Math.min(table.col + table.cols, colX.length - 1)] - colX[table.col];
    const parts: string[] = [];
    for (let r = table.row + 1; r < table.row + height; r++) {
      parts.push(`<div class="pg-tline" style="left:${x}px;top:${rowY[r + 1] - top - 1}px;width:${w}px;background:${TABLE_LINE}"></div>`);
    }
    const bottom = rowY[Math.min(table.row + height, rowY.length - 1)] - top;
    parts.push(`<div class="pg-tbox" style="left:${x}px;top:${y}px;width:${w}px;height:${bottom - y}px;border-color:${TABLE_LINE}"></div>`);
    for (let c = table.col; c < table.col + table.cols; c++) {
      const right = ROW_HDR + colX[Math.min(c + 1, colX.length - 1)];
      const h = rowY[table.row + 1] - rowY[table.row];
      parts.push(
        `<div class="pg-filter" style="left:${right - 19}px;top:${y + (h - 16) / 2}px"><svg viewBox="0 0 10 6" width="8" height="5"><path d="M0 0 L5 6 L10 0 Z" fill="#444"/></svg></div>`,
      );
    }
    return parts.join("");
  }

  function drawSelection(sel: Rect, active: Rect): void {
    frozen.sel.innerHTML = "";
    body.sel.innerHTML = "";
    const box = cellBox(sel);
    const inner = cellBox(active);
    // Excel tints a range but leaves the active cell white. Four bands around it do that.
    const bands = same(sel, active)
      ? []
      : [
          [box.x, box.y, box.w, inner.y - box.y],
          [box.x, inner.y + inner.h, box.w, box.y + box.h - inner.y - inner.h],
          [box.x, inner.y, inner.x - box.x, inner.h],
          [inner.x + inner.w, inner.y, box.x + box.w - inner.x - inner.w, inner.h],
        ].filter(([, , w, h]) => w > 0 && h > 0);
    const fill = bands
      .map(([x, y, w, h]) => `<div class="pg-sel-fill" style="left:${x}px;top:${y}px;width:${w}px;height:${h}px"></div>`)
      .join("");
    box.block.sel.innerHTML = `${fill}<div class="pg-sel" style="left:${box.x - 1}px;top:${box.y - 1}px;width:${box.w + 1}px;height:${box.h + 1}px"><span class="pg-handle"></span></div>`;
  }

  function validationAt(rect: Rect): string[] | null {
    const cell = cells.get(key(rect.row, rect.col));
    if (!cell?.validation) return null;
    return cell.validation.split(",").map((item) => item.trim()).filter(Boolean);
  }

  function drawPopups(active: Rect): void {
    const target = hover && validationAt(anchorOf(hover.row, hover.col)) ? anchorOf(hover.row, hover.col) : active;
    const items = editing ? null : validationAt(active) ? validationAt(active) : validationAt(target);
    const at = validationAt(active) ? active : target;
    if (items && !drag) {
      const box = cellBox(at);
      arrow.style.left = `${box.x + box.w + 1}px`;
      arrow.style.top = `${box.y + Math.max(0, box.h - 18)}px`;
      arrow.style.height = `${Math.min(18, box.h)}px`;
      arrow.dataset.row = String(at.row);
      arrow.dataset.col = String(at.col);
      if (arrow.parentElement !== box.block.pop) box.block.pop.append(arrow);
      arrow.hidden = false;
    } else arrow.hidden = true;
    if (listFor) {
      const rect = anchorOf(listFor.row, listFor.col);
      const box = cellBox(rect);
      list.style.left = `${box.x}px`;
      list.style.top = `${box.y + box.h + 2}px`;
      list.style.minWidth = `${Math.max(box.w, 140)}px`;
      if (list.parentElement !== box.block.pop) box.block.pop.append(list);
      list.hidden = false;
    } else list.hidden = true;
  }

  function drawFormulaBar(active: Rect, sel: Rect): void {
    namebox.textContent = drag && (sel.rows > 1 || sel.cols > 1) ? `${sel.rows}R x ${sel.cols}C` : toA1(active.row, active.col);
    if (editing) return;
    const cell = cells.get(key(active.row, active.col));
    const formula = cell?.formula ?? null;
    fxText.textContent = formula ?? editText(stored(cell), cell?.numFmt ?? null);
    fxText.classList.toggle("formula", !!formula);
  }

  function drawTabs(): void {
    const items = book.sheetList().filter((item) => item.visible);
    tabs.replaceChildren();
    const nav = div("pg-tabnav");
    nav.innerHTML = `<span>‹</span><span>›</span><span class="menu">☰</span>`;
    tabs.append(nav);
    for (const item of items) {
      const tab = document.createElement("button");
      tab.type = "button";
      tab.className = `pg-tab${item.name === sheet ? " on" : ""}`;
      tab.textContent = item.name;
      tab.setAttribute("role", "tab");
      tab.setAttribute("aria-selected", String(item.name === sheet));
      tab.addEventListener("click", () => {
        commitEdit("none");
        book.activate(item.name);
      });
      tabs.append(tab);
    }
  }

  function drawStatus(sel: Rect): void {
    const numbers: number[] = [];
    let count = 0;
    let format: string | null = null;
    if (!same(sel, anchorOf(sel.row, sel.col))) {
      for (const cell of snap.cells) {
        if (cell.hidden || cell.row < sel.row || cell.row >= sel.row + sel.rows || cell.col < sel.col || cell.col >= sel.col + sel.cols) continue;
        const value = stored(cell);
        if (value === null) continue;
        count += 1;
        if (typeof value === "number") {
          numbers.push(value);
          format ??= cell.numFmt;
        }
      }
    }
    const parts: string[] = [];
    if (numbers.length) {
      const sum = numbers.reduce((total, value) => total + value, 0);
      const show = (value: number) => formatValue(Number(value.toFixed(10)), format && format !== "@" ? format : null, 14).text;
      parts.push(`Average: ${show(sum / numbers.length)}`, `Count: ${count}`, `Sum: ${show(sum)}`);
    } else if (count > 1) parts.push(`Count: ${count}`);
    status.innerHTML = `<span class="ready">Ready</span><span class="stats">${parts.map((part) => `<span>${esc(part)}</span>`).join("")}</span>`;
  }

  function schedule(): void {
    if (queued) return;
    queued = true;
    requestAnimationFrame(render);
  }

  // ---- A person's input -------------------------------------------------------------------

  function hitTest(event: MouseEvent): { row: number; col: number } | null {
    const target = event.target as HTMLElement;
    if (!target.closest(".pg-block")) return null;
    return cellAt(event.clientX, event.clientY);
  }

  /** The cell under a point on screen. Points past the edge land on the nearest visible cell. */
  function cellAt(clientX: number, clientY: number): { row: number; col: number } | null {
    const view = scroller.getBoundingClientRect();
    const frozenBottom = frozenRows > 0 ? frozen.root.getBoundingClientRect().bottom : view.top + COL_HDR;
    const block = frozenRows > 0 && clientY < frozenBottom ? frozen : body;
    const bounds = block.root.getBoundingClientRect();
    const px = Math.min(Math.max(clientX, view.left + ROW_HDR + 1), view.right - 16);
    const py = Math.min(Math.max(clientY, block === body ? Math.max(frozenBottom, view.top + COL_HDR) + 1 : bounds.top), view.bottom - 16);
    const x = px - bounds.left - ROW_HDR;
    const y = py - bounds.top + rowY[block.first];
    const find = (edges: number[], at: number) => {
      for (let index = 1; index < edges.length; index++) if (at < edges[index]) return index - 1;
      return edges.length - 2;
    };
    const col = find(colX, Math.max(0, x));
    const row = Math.min(find(rowY, Math.max(rowY[block.first], y)), block.last - 1);
    return col >= 0 && row >= 0 ? { row, col } : null;
  }

  /** While a drag is held near an edge, scroll, as Excel does. */
  let pointer = { x: 0, y: 0 };
  function autoScroll(): void {
    if (!drag) return;
    const view = scroller.getBoundingClientRect();
    let dx = 0;
    let dy = 0;
    if (pointer.y > view.bottom - 18) dy = Math.min(40, pointer.y - (view.bottom - 18));
    else if (pointer.y < view.top + COL_HDR + 4) dy = -Math.min(40, view.top + COL_HDR + 4 - pointer.y);
    if (pointer.x > view.right - 18) dx = Math.min(40, pointer.x - (view.right - 18));
    else if (pointer.x < view.left + ROW_HDR) dx = -Math.min(40, view.left + ROW_HDR - pointer.x);
    if (dx || dy) {
      scroller.scrollBy(dx, dy);
      extendTo(pointer.x, pointer.y);
    }
    requestAnimationFrame(autoScroll);
  }

  function extendTo(clientX: number, clientY: number): void {
    if (!drag) return;
    const at = cellAt(clientX, clientY);
    if (!at) return;
    const rect = expand(union({ ...drag.anchor, rows: 1, cols: 1 }, { ...at, rows: 1, cols: 1 }));
    if (!same(rect, drag.rect)) {
      drag.rect = rect;
      schedule();
    }
  }

  scroller.addEventListener("mousedown", (event) => {
    const element = event.target as HTMLElement;
    if (event.button !== 0 || element.closest(".pg-dd-list, .pg-dd-arrow, .pg-editor")) return;
    const box = element.closest<HTMLElement>(".pg-check");
    if (box) {
      // Like Excel's in-cell checkbox: a click flips the cell between TRUE and FALSE.
      event.preventDefault();
      book.edit(snap.name, Number(box.dataset.row), Number(box.dataset.col), box.classList.contains("on") ? "FALSE" : "TRUE");
      return;
    }
    if (element.closest(".pg-link")) return;
    if (element.closest(".pg-chart")) {
      // Like Excel, a click on a chart selects the chart, not the cells under it.
      event.preventDefault();
      return;
    }
    const at = hitTest(event);
    if (!at) return;
    event.preventDefault();
    scroller.focus({ preventScroll: true });
    commitEdit("none");
    closeList();
    const rect = event.shiftKey
      ? expand(union(anchorOf(selection().row, selection().col), { ...at, rows: 1, cols: 1 }))
      : expand({ ...at, rows: 1, cols: 1 });
    drag = { anchor: event.shiftKey ? { row: selection().row, col: selection().col } : at, rect, fired: rect };
    pointer = { x: event.clientX, y: event.clientY };
    choose(rect);
    requestAnimationFrame(autoScroll);
    schedule();
  });

  window.addEventListener("mousemove", (event) => {
    if (!drag || (event.buttons & 1) === 0) return;
    pointer = { x: event.clientX, y: event.clientY };
    extendTo(event.clientX, event.clientY);
  });

  window.addEventListener("mouseup", () => {
    if (!drag) return;
    const { rect, fired } = drag;
    drag = null;
    if (!same(rect, fired)) choose(rect);
    schedule();
  });

  scroller.addEventListener("mousemove", (event) => {
    if (drag) return;
    const at = (event.target as HTMLElement).closest(".pg-cell[data-list], .pg-dd-arrow") ? hitTest(event) : null;
    const next = at && validationAt(anchorOf(at.row, at.col)) ? at : null;
    if ((next?.row ?? -1) !== (hover?.row ?? -1) || (next?.col ?? -1) !== (hover?.col ?? -1)) {
      if ((event.target as HTMLElement).closest(".pg-dd-arrow")) return;
      hover = next;
      schedule();
    }
  });

  scroller.addEventListener("dblclick", (event) => {
    if ((event.target as HTMLElement).closest(".pg-chart, .pg-dd-list, .pg-dd-arrow")) return;
    const at = hitTest(event);
    if (!at) return;
    startEdit();
  });

  arrow.addEventListener("mousedown", (event) => {
    event.preventDefault();
    event.stopPropagation();
    const row = Number(arrow.dataset.row);
    const col = Number(arrow.dataset.col);
    const sel = selection();
    if (sel.row !== row || sel.col !== col) choose(anchorOf(row, col));
    if (listFor) closeList();
    else openList(row, col);
  });

  list.addEventListener("mousedown", (event) => {
    event.preventDefault();
    event.stopPropagation();
    const option = (event.target as HTMLElement).closest<HTMLElement>("[data-index]");
    if (!option || !listFor) return;
    pick(Number(option.dataset.index));
  });

  function union(a: Rect, b: Rect): Rect {
    const row = Math.min(a.row, b.row);
    const col = Math.min(a.col, b.col);
    return {
      row,
      col,
      rows: Math.max(a.row + a.rows, b.row + b.rows) - row,
      cols: Math.max(a.col + a.cols, b.col + b.cols) - col,
    };
  }

  function openList(row: number, col: number): void {
    const items = validationAt({ row, col, rows: 1, cols: 1 });
    if (!items) return;
    const current = cells.get(key(row, col))?.text ?? "";
    listFor = { row, col, items, index: Math.max(0, items.indexOf(current)) };
    paintList();
    schedule();
  }

  function paintList(): void {
    if (!listFor) return;
    const current = cells.get(key(listFor.row, listFor.col))?.text ?? "";
    list.innerHTML = listFor.items
      .map(
        (item, index) =>
          `<div class="pg-dd-item${index === listFor!.index ? " hot" : ""}${item === current ? " on" : ""}" role="option" data-index="${index}">${esc(item)}</div>`,
      )
      .join("");
  }

  function closeList(): void {
    if (!listFor) return;
    listFor = null;
    list.hidden = true;
  }

  function pick(index: number): void {
    if (!listFor) return;
    const { row, col, items } = listFor;
    closeList();
    scroller.focus({ preventScroll: true });
    book.edit(sheet, row, col, items[index]);
  }

  function startEdit(initial?: string): void {
    const sel = selection();
    const active = anchorOf(sel.row, sel.col);
    const cell = cells.get(key(active.row, active.col));
    const original = cell?.formula ?? editText(stored(cell), cell?.numFmt ?? null);
    editing = { row: active.row, col: active.col, original };
    closeList();
    const box = cellBox(active);
    editor.style.left = `${box.x}px`;
    editor.style.top = `${box.y}px`;
    editor.style.minWidth = `${box.w}px`;
    editor.style.height = `${box.h}px`;
    editor.style.fontFamily = fontFamily(cell?.font);
    editor.style.fontSize = `${((cell?.size ?? 11) * PX).toFixed(2)}px`;
    editor.style.fontWeight = cell?.bold ? "700" : "400";
    editor.style.background = cell?.fill ?? "#fff";
    editor.value = initial ?? original;
    box.block.pop.append(editor);
    arrow.hidden = true;
    fxText.textContent = editor.value;
    editor.focus();
    const end = editor.value.length;
    editor.setSelectionRange(end, end);
  }

  function cancelEdit(): void {
    if (!editing) return;
    editing = null;
    editor.remove();
    scroller.focus({ preventScroll: true });
    schedule();
  }

  /** Enter moves down, Tab moves right, a click elsewhere stays where it lands. */
  function commitEdit(move: "down" | "right" | "up" | "left" | "none"): void {
    if (!editing) return;
    const { row, col, original } = editing;
    const value = editor.value;
    editing = null;
    editor.remove();
    scroller.focus({ preventScroll: true });
    if (value !== original) book.edit(sheet, row, col, value);
    if (move !== "none") step(move, { row, col, rows: 1, cols: 1 });
    schedule();
  }

  function step(direction: "down" | "right" | "up" | "left", from?: Rect): void {
    const sel = from ?? anchorOf(selection().row, selection().col);
    const here = anchorOf(sel.row, sel.col);
    let row = here.row;
    let col = here.col;
    if (direction === "down") row = here.row + here.rows;
    if (direction === "up") row = Math.max(0, here.row - 1);
    if (direction === "right") col = here.col + here.cols;
    if (direction === "left") col = Math.max(0, here.col - 1);
    const next = anchorOf(row, col);
    choose(next);
    reveal(next);
  }

  function reveal(rect: Rect): void {
    const x = ROW_HDR + (colX[rect.col] ?? 0);
    const y = COL_HDR + (rowY[rect.row] ?? 0);
    const view = { left: scroller.scrollLeft, top: scroller.scrollTop, w: scroller.clientWidth, h: scroller.clientHeight };
    const frozenH = rowY[frozenRows] ?? 0;
    if (y - frozenH < view.top + COL_HDR && rect.row >= frozenRows) scroller.scrollTop = Math.max(0, y - COL_HDR - frozenH - 4);
    else if (y + 24 > view.top + view.h) scroller.scrollTop = y + 40 - view.h;
    if (x < view.left + ROW_HDR) scroller.scrollLeft = Math.max(0, x - ROW_HDR);
    else if (x + 80 > view.left + view.w) scroller.scrollLeft = x + 120 - view.w;
  }

  editor.addEventListener("keydown", (event) => {
    if (event.key === "Enter") {
      event.preventDefault();
      commitEdit(event.shiftKey ? "up" : "down");
    } else if (event.key === "Tab") {
      event.preventDefault();
      commitEdit(event.shiftKey ? "left" : "right");
    } else if (event.key === "Escape") {
      event.preventDefault();
      cancelEdit();
    }
    event.stopPropagation();
  });
  editor.addEventListener("input", () => {
    fxText.textContent = editor.value;
  });
  editor.addEventListener("blur", () => {
    // A click on the pane or elsewhere ends the edit, as in Excel.
    setTimeout(() => {
      if (editing && document.activeElement !== editor) commitEdit("none");
    }, 0);
  });

  scroller.addEventListener("keydown", (event) => {
    if (editing) return;
    const sel = selection();
    const active = anchorOf(sel.row, sel.col);
    if (listFor) {
      if (event.key === "ArrowDown" || event.key === "ArrowUp") {
        event.preventDefault();
        listFor.index = (listFor.index + (event.key === "ArrowDown" ? 1 : listFor.items.length - 1)) % listFor.items.length;
        paintList();
        return;
      }
      if (event.key === "Enter") {
        event.preventDefault();
        pick(listFor.index);
        return;
      }
      if (event.key === "Escape") {
        event.preventDefault();
        closeList();
        schedule();
        return;
      }
    }
    if (event.altKey && event.key === "ArrowDown" && validationAt(active)) {
      event.preventDefault();
      openList(active.row, active.col);
      return;
    }
    const moves: Record<string, "down" | "right" | "up" | "left"> = {
      ArrowDown: "down",
      ArrowUp: "up",
      ArrowLeft: "left",
      ArrowRight: "right",
      Enter: "down",
      Tab: "right",
    };
    if (moves[event.key]) {
      event.preventDefault();
      const direction = event.shiftKey && (event.key === "Enter" || event.key === "Tab") ? (event.key === "Enter" ? "up" : "left") : moves[event.key];
      step(direction);
      return;
    }
    if (event.key === "F2") {
      event.preventDefault();
      startEdit();
      return;
    }
    if (event.key === "Delete" || event.key === "Backspace") {
      event.preventDefault();
      if (event.key === "Backspace") startEdit("");
      else book.edit(sheet, active.row, active.col, "");
      return;
    }
    if (event.key.length === 1 && !event.ctrlKey && !event.metaKey && !event.altKey) {
      event.preventDefault();
      startEdit(event.key);
    }
  });

  document.addEventListener("mousedown", (event) => {
    if (listFor && !(event.target as HTMLElement).closest(".pg-dd-list, .pg-dd-arrow")) {
      closeList();
      schedule();
    }
  });

  window.addEventListener("resize", schedule);
  book.onUpdate(schedule);
  book.on(schedule);
  render();
  return { refresh: render };
}
