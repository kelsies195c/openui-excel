/**
 * A workbook as an .xlsx file, from the in-memory workbook's snapshots. No dependencies: the parts
 * are written as SpreadsheetML text and packed into a stored (uncompressed) zip.
 *
 * Written natively: values, formulas with their cached results, number formats, fonts, fills,
 * borders, alignment, merges, column widths, row heights, Excel tables, dropdown and rule
 * validations, hyperlinks, data bars and status-word rules, and charts (with their values cached
 * in the chart, so the file needs no helper sheet). The workbook asks Excel to recalculate on open.
 *
 * Not written: notes (they need legacy VML drawings) and the native checkbox control (a newer
 * cell feature): a checkbox cell is saved as TRUE/FALSE with a TRUE/FALSE dropdown.
 */
import type { CellSnapshot, ChartSnapshot, SheetSnapshot } from "../render/snapshot";

export interface ExportSheet {
  snapshot: SheetSnapshot;
  hidden?: boolean;
}

// ---------------------------------------------------------------- zip

const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    table[n] = c >>> 0;
  }
  return table;
})();

export function crc32(data: Uint8Array): number {
  let crc = 0xffffffff;
  for (const byte of data) crc = CRC_TABLE[(crc ^ byte) & 0xff] ^ (crc >>> 8);
  return (crc ^ 0xffffffff) >>> 0;
}

/** A zip with every entry stored, which every spreadsheet program reads. */
export function zip(files: { name: string; text: string }[]): Uint8Array {
  const encoder = new TextEncoder();
  const chunks: Uint8Array[] = [];
  const central: Uint8Array[] = [];
  let offset = 0;
  for (const file of files) {
    const name = encoder.encode(file.name);
    const data = encoder.encode(file.text);
    const crc = crc32(data);
    const local = new Uint8Array(30 + name.length);
    const view = new DataView(local.buffer);
    view.setUint32(0, 0x04034b50, true);
    view.setUint16(4, 20, true);
    view.setUint16(6, 0x0800, true); // UTF-8 names
    view.setUint16(8, 0, true); // stored
    view.setUint16(10, 0, true);
    view.setUint16(12, 0x21, true); // 1980-01-01
    view.setUint32(14, crc, true);
    view.setUint32(18, data.length, true);
    view.setUint32(22, data.length, true);
    view.setUint16(26, name.length, true);
    local.set(name, 30);
    const header = new Uint8Array(46 + name.length);
    const cv = new DataView(header.buffer);
    cv.setUint32(0, 0x02014b50, true);
    cv.setUint16(4, 20, true);
    cv.setUint16(6, 20, true);
    cv.setUint16(8, 0x0800, true);
    cv.setUint16(10, 0, true);
    cv.setUint16(14, 0x21, true);
    cv.setUint32(16, crc, true);
    cv.setUint32(20, data.length, true);
    cv.setUint32(24, data.length, true);
    cv.setUint16(28, name.length, true);
    cv.setUint32(42, offset, true);
    header.set(name, 46);
    chunks.push(local, data);
    central.push(header);
    offset += local.length + data.length;
  }
  const size = central.reduce((sum, part) => sum + part.length, 0);
  const end = new Uint8Array(22);
  const ev = new DataView(end.buffer);
  ev.setUint32(0, 0x06054b50, true);
  ev.setUint16(8, files.length, true);
  ev.setUint16(10, files.length, true);
  ev.setUint32(12, size, true);
  ev.setUint32(16, offset, true);
  const all = [...chunks, ...central, end];
  const out = new Uint8Array(all.reduce((sum, part) => sum + part.length, 0));
  let at = 0;
  for (const part of all) {
    out.set(part, at);
    at += part.length;
  }
  return out;
}

// ---------------------------------------------------------------- helpers

const esc = (text: string) =>
  text
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    // XML 1.0 has no place for most control characters.
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, "");

export function colName(col: number): string {
  let name = "";
  for (let n = col + 1; n > 0; n = Math.floor((n - 1) / 26)) name = String.fromCharCode(65 + ((n - 1) % 26)) + name;
  return name;
}

const ref = (row: number, col: number) => `${colName(col)}${row + 1}`;
const argb = (hex: string) => `FF${hex.replace("#", "").toUpperCase().padStart(6, "0").slice(-6)}`;

/** Functions newer than Excel 2007 are stored with the _xlfn. prefix. */
const NEW_FUNCTIONS = ["IMAGE", "XLOOKUP", "FILTER", "SORT", "UNIQUE", "SEQUENCE", "LET", "TEXTJOIN", "CONCAT", "IFS", "SWITCH", "MAXIFS", "MINIFS"];
export function fileFormula(formula: string): string {
  let out = formula.replace(/^=/, "");
  for (const name of NEW_FUNCTIONS) out = out.replace(new RegExp(`(?<![\\w.])${name}\\(`, "g"), `_xlfn.${name}(`);
  return out;
}

// ---------------------------------------------------------------- styles

interface Styles {
  xf(cell: CellSnapshot): number;
  dxf(fill: string, ink: string): number;
  xml(): string;
}

function createStyles(): Styles {
  const fonts = ['<font><sz val="11"/><name val="Aptos"/></font>'];
  const fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'];
  const borders = ["<border><left/><right/><top/><bottom/><diagonal/></border>"];
  const numFmts: string[] = [];
  const xfs = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
  const dxfs: string[] = [];
  const index = (list: string[], item: string) => {
    const at = list.indexOf(item);
    if (at >= 0) return at;
    list.push(item);
    return list.length - 1;
  };
  const BUILTIN: Record<string, number> = { General: 0, "0": 1, "0.00": 2, "#,##0": 3, "#,##0.00": 4, "0%": 9, "0.00%": 10, "@": 49 };
  return {
    xf(cell) {
      const font =
        `<font>${cell.bold ? "<b/>" : ""}${cell.italic ? "<i/>" : ""}${cell.strike ? "<strike/>" : ""}` +
        `<sz val="${cell.size ?? 11}"/>${cell.color ? `<color rgb="${argb(cell.color)}"/>` : ""}<name val="${esc(cell.font ?? "Aptos")}"/></font>`;
      const fill = cell.fill ? `<fill><patternFill patternType="solid"><fgColor rgb="${argb(cell.fill)}"/><bgColor indexed="64"/></patternFill></fill>` : fills[0];
      const edge = (side: "left" | "right" | "top" | "bottom") => {
        const color = cell.borders[side];
        if (!color) return `<${side}/>`;
        const style = cell.borderStyles?.[side] === "Double" ? "double" : "thin";
        return `<${side} style="${style}"><color rgb="${argb(color)}"/></${side}>`;
      };
      const border = `<border>${edge("left")}${edge("right")}${edge("top")}${edge("bottom")}<diagonal/></border>`;
      const format = cell.numFmt && cell.numFmt !== "General" ? cell.numFmt : "General";
      let numFmtId = BUILTIN[format];
      if (numFmtId === undefined) numFmtId = 164 + index(numFmts, format);
      const align = cell.align ? cell.align.toLowerCase() : "";
      const alignment = align || cell.wrap ? `<alignment${align ? ` horizontal="${align}"` : ""}${cell.wrap ? ' wrapText="1"' : ""}/>` : "";
      const xf =
        `<xf numFmtId="${numFmtId}" fontId="${index(fonts, font)}" fillId="${index(fills, fill)}" borderId="${index(borders, border)}" xfId="0"` +
        ` applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"${alignment ? ` applyAlignment="1">${alignment}</xf>` : "/>"}`;
      return index(xfs, xf);
    },
    dxf(fill, ink) {
      return index(dxfs, `<dxf><font><color rgb="${argb(ink)}"/></font><fill><patternFill><bgColor rgb="${argb(fill)}"/></patternFill></fill></dxf>`);
    },
    xml() {
      const custom = numFmts.map((code, i) => `<numFmt numFmtId="${164 + i}" formatCode="${esc(code)}"/>`).join("");
      return (
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
        (numFmts.length ? `<numFmts count="${numFmts.length}">${custom}</numFmts>` : "") +
        `<fonts count="${fonts.length}">${fonts.join("")}</fonts><fills count="${fills.length}">${fills.join("")}</fills>` +
        `<borders count="${borders.length}">${borders.join("")}</borders>` +
        `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
        `<cellXfs count="${xfs.length}">${xfs.join("")}</cellXfs>` +
        `<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>` +
        `<dxfs count="${dxfs.length}">${dxfs.join("")}</dxfs></styleSheet>`
      );
    },
  };
}

// ---------------------------------------------------------------- charts

const CHART_NS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

function strCache(values: string[]): string {
  return `<c:strLit><c:ptCount val="${values.length}"/>${values.map((value, i) => `<c:pt idx="${i}"><c:v>${esc(value)}</c:v></c:pt>`).join("")}</c:strLit>`;
}

function numCache(values: number[], format = "General"): string {
  const points = values.map((value, i) => (Number.isFinite(value) ? `<c:pt idx="${i}"><c:v>${value}</c:v></c:pt>` : "")).join("");
  return `<c:numLit><c:formatCode>${esc(format)}</c:formatCode><c:ptCount val="${values.length}"/>${points}</c:numLit>`;
}

const solid = (color: string) => `<a:solidFill><a:srgbClr val="${color.replace("#", "").toUpperCase()}"/></a:solidFill>`;

/** One chart part: the Excel chart type, its series with literal values, axes and legend. */
export function chartXml(chart: ChartSnapshot): string {
  const type = chart.type;
  const colors = chart.colors ?? [];
  const pie = type === "Pie" || type === "Doughnut";
  const scatter = type === "XYScatter";
  const line = type === "Line" || type === "Radar";
  const series = chart.series
    .map((item, i) => {
      const color = colors[i];
      const look = pie
        ? `<c:spPr><a:ln><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr>` +
          chart.labels.map((_, p) => (colors[p] ? `<c:dPt><c:idx val="${p}"/><c:bubble3D val="0"/><c:spPr>${solid(colors[p])}</c:spPr></c:dPt>` : "")).join("")
        : color
          ? line || scatter
            ? `<c:spPr><a:ln w="28575">${scatter ? "<a:noFill/>" : solid(color)}</a:ln></c:spPr>${scatter ? `<c:marker><c:symbol val="circle"/><c:size val="7"/><c:spPr>${solid(color)}</c:spPr></c:marker>` : '<c:marker><c:symbol val="none"/></c:marker>'}`
            : `<c:spPr>${solid(color)}</c:spPr>`
          : "";
      const name = `<c:tx><c:v>${esc(item.name)}</c:v></c:tx>`;
      const values = numCache(item.values, item.format);
      if (scatter) {
        const xs = chart.labels.map(Number);
        return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${name}${look}<c:xVal>${numCache(xs)}</c:xVal><c:yVal>${values}</c:yVal><c:smooth val="0"/></c:ser>`;
      }
      return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${name}${look}<c:cat>${strCache(chart.labels)}</c:cat><c:val>${values}</c:val>${type === "Line" ? `<c:smooth val="${chart.smooth ? 1 : 0}"/>` : ""}</c:ser>`;
    })
    .join("");
  const axes = '<c:axId val="1"/><c:axId val="2"/>';
  let plot: string;
  if (pie) {
    plot = type === "Doughnut"
      ? `<c:doughnutChart><c:varyColors val="1"/>${series}<c:firstSliceAng val="0"/><c:holeSize val="50"/></c:doughnutChart>`
      : `<c:pieChart><c:varyColors val="1"/>${series}<c:firstSliceAng val="0"/></c:pieChart>`;
  } else if (scatter) {
    plot = `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${series}${axes}</c:scatterChart>`;
  } else if (type === "Line") {
    plot = `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${series}<c:marker val="1"/>${axes}</c:lineChart>`;
  } else if (type === "Radar") {
    plot = `<c:radarChart><c:radarStyle val="marker"/><c:varyColors val="0"/>${series}${axes}</c:radarChart>`;
  } else if (type === "Area" || type === "AreaStacked") {
    plot = `<c:areaChart><c:grouping val="${type === "AreaStacked" ? "stacked" : "standard"}"/><c:varyColors val="0"/>${series}${axes}</c:areaChart>`;
  } else {
    const bar = /^Bar/.test(type);
    const stacked = /Stacked/.test(type);
    plot =
      `<c:barChart><c:barDir val="${bar ? "bar" : "col"}"/><c:grouping val="${stacked ? "stacked" : "clustered"}"/><c:varyColors val="0"/>${series}` +
      `<c:gapWidth val="${stacked ? 60 : 182}"/>${stacked ? '<c:overlap val="100"/>' : ""}${axes}</c:barChart>`;
  }
  const title = (text: string | undefined) =>
    text ? `<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>${esc(text)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>` : "";
  const bar = /^Bar/.test(type);
  const catAxis = scatter
    ? `<c:valAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>${title(chart.xTitle)}<c:numFmt formatCode="General" sourceLinked="0"/><c:crossAx val="2"/></c:valAx>`
    : `<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${bar ? "l" : "b"}"/>${title(chart.xTitle)}<c:crossAx val="2"/></c:catAx>`;
  const valAxis =
    `<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/>${chart.minimum !== undefined ? `<c:min val="${chart.minimum}"/>` : ""}</c:scaling>` +
    `<c:delete val="0"/><c:axPos val="${bar ? "b" : "l"}"/><c:majorGridlines/>${title(chart.yTitle)}` +
    `<c:numFmt formatCode="${esc(chart.series[0]?.format ?? "General")}" sourceLinked="0"/><c:crossAx val="1"/></c:valAx>`;
  const legend = chart.legend ?? (chart.series.length > 1 || pie);
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace ${CHART_NS}><c:roundedCorners val="0"/><c:chart>` +
    (chart.title ? title(chart.title) + "" : "") +
    `<c:autoTitleDeleted val="${chart.title ? 0 : 1}"/><c:plotArea><c:layout/>${plot}${pie ? "" : catAxis + valAxis}</c:plotArea>` +
    (legend ? '<c:legend><c:legendPos val="r"/><c:overlay val="0"/></c:legend>' : "") +
    `<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`
  );
}

function drawingXml(charts: ChartSnapshot[]): string {
  const anchors = charts
    .map(
      (chart, i) =>
        `<xdr:twoCellAnchor><xdr:from><xdr:col>${chart.col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${chart.row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>` +
        `<xdr:to><xdr:col>${chart.col + chart.cols}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${chart.row + chart.rows}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>` +
        `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${i + 2}" name="${esc(chart.id)}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>` +
        `<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">` +
        `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId${i + 1}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`,
    )
    .join("");
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ` +
    `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${anchors}</xdr:wsDr>`
  );
}

const rels = (items: { id: string; type: string; target: string; external?: boolean }[]) =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
  items
    .map((item) => `<Relationship Id="${item.id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${item.type}" Target="${esc(item.target)}"${item.external ? ' TargetMode="External"' : ""}/>`)
    .join("") +
  "</Relationships>";

// ---------------------------------------------------------------- sheets

function validationXml(cell: CellSnapshot): string {
  const at = ref(cell.row, cell.col);
  if (cell.validation) {
    const list = cell.validation.replaceAll('"', '""');
    return `<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="${at}"><formula1>"${esc(list)}"</formula1></dataValidation>`;
  }
  if (!cell.rule) return "";
  let parsed: Record<string, Record<string, unknown>>;
  try {
    parsed = JSON.parse(cell.rule);
  } catch {
    return "";
  }
  const [kind, body] = Object.entries(parsed).find(([key]) => key !== "errorAlert") ?? [];
  if (!kind || !body) return "";
  const type = { wholeNumber: "whole", decimal: "decimal", date: "date", textLength: "textLength", custom: "custom" }[kind];
  if (!type) return "";
  const op = String(body.operator ?? "Between");
  // Office.js says GreaterThanOrEqualTo; the file says greaterThanOrEqual.
  const operator = (op.charAt(0).toLowerCase() + op.slice(1)).replace(/To$/, "");
  const f = (value: unknown) => esc(String(value).replace(/^=/, ""));
  const formulas = type === "custom" ? `<formula1>${f(body.formula)}</formula1>` : `<formula1>${f(body.formula1)}</formula1>${body.formula2 !== undefined ? `<formula2>${f(body.formula2)}</formula2>` : ""}`;
  return `<dataValidation type="${type}"${type === "custom" ? "" : ` operator="${operator}"`} allowBlank="1" showErrorMessage="1" sqref="${at}">${formulas}</dataValidation>`;
}

interface SheetParts {
  xml: string;
  rels: { id: string; type: string; target: string; external?: boolean }[];
  tables: { file: string; xml: string }[];
  drawing: { file: string; xml: string; charts: { file: string; xml: string }[] } | null;
}

function sheetXml(snap: SheetSnapshot, styles: Styles, counters: { table: number; drawing: number; chart: number }, cached: boolean): SheetParts {
  const relsOut: SheetParts["rels"] = [];
  const byRow = new Map<number, CellSnapshot[]>();
  for (const cell of snap.cells) {
    if (!byRow.has(cell.row)) byRow.set(cell.row, []);
    byRow.get(cell.row)!.push(cell);
  }
  const heights = snap.heights ?? {};
  const rowNumbers = [...new Set([...byRow.keys(), ...Object.keys(heights).map(Number)])].sort((a, b) => a - b);
  const rowsXml = rowNumbers
    .map((row) => {
      const cells = (byRow.get(row) ?? []).sort((a, b) => a.col - b.col);
      const height = heights[row];
      const body = cells
        .map((cell) => {
          const s = styles.xf(cell);
          const at = ref(row, cell.col);
          const value = cell.control === "Checkbox" ? cell.value === true : cell.value;
          if (cell.formula) {
            const f = `<f>${esc(fileFormula(cell.formula))}</f>`;
            if (!cached) return `<c r="${at}" s="${s}">${f}</c>`;
            if (typeof value === "number") return `<c r="${at}" s="${s}">${f}<v>${value}</v></c>`;
            if (typeof value === "boolean") return `<c r="${at}" s="${s}" t="b">${f}<v>${value ? 1 : 0}</v></c>`;
            if (value == null || value === "") return `<c r="${at}" s="${s}">${f}</c>`;
            return `<c r="${at}" s="${s}" t="str">${f}<v>${esc(String(value))}</v></c>`;
          }
          if (typeof value === "number" && Number.isFinite(value)) return `<c r="${at}" s="${s}"><v>${value}</v></c>`;
          if (typeof value === "boolean") return `<c r="${at}" s="${s}" t="b"><v>${value ? 1 : 0}</v></c>`;
          if (value == null || value === "") return `<c r="${at}" s="${s}"/>`;
          return `<c r="${at}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${esc(String(value))}</t></is></c>`;
        })
        .join("");
      return `<row r="${row + 1}"${height ? ` ht="${height}" customHeight="1"` : ""}>${body}</row>`;
    })
    .join("");

  const widths = snap.colWidths ?? [];
  // Office.js widths are points; the file counts characters of the default font (about 7 px each).
  const cols = widths.length ? `<cols>${widths.map((pt, i) => `<col min="${i + 1}" max="${i + 1}" width="${Math.max(1, (pt * 4) / 3 / 7).toFixed(2)}" customWidth="1"/>`).join("")}</cols>` : "";
  const merges = snap.cells.filter((cell) => cell.mergeRows > 1 || cell.mergeCols > 1);
  const mergeXml = merges.length ? `<mergeCells count="${merges.length}">${merges.map((cell) => `<mergeCell ref="${ref(cell.row, cell.col)}:${ref(cell.row + cell.mergeRows - 1, cell.col + cell.mergeCols - 1)}"/>`).join("")}</mergeCells>` : "";

  // Rules: one block per distinct rule, over every cell it covers.
  const rules = new Map<string, string[]>();
  for (const cell of snap.cells) for (const rule of cell.cond ?? []) {
    const key = JSON.stringify(rule);
    if (!rules.has(key)) rules.set(key, []);
    rules.get(key)!.push(ref(cell.row, cell.col));
  }
  // A checkbox saved without the control: a TRUE/FALSE dropdown that turns green when TRUE.
  const checks = snap.cells.filter((cell) => cell.control === "Checkbox");
  let priority = 1;
  const condXml = [...rules].map(([key, refs]) => {
    const rule = JSON.parse(key) as NonNullable<CellSnapshot["cond"]>[number];
    if (rule.type === "dataBar") {
      return `<conditionalFormatting sqref="${refs.join(" ")}"><cfRule type="dataBar" priority="${priority++}"><dataBar><cfvo type="num" val="${rule.min}"/><cfvo type="num" val="${rule.max}"/><color rgb="${argb(rule.color)}"/></dataBar></cfRule></conditionalFormatting>`;
    }
    return `<conditionalFormatting sqref="${refs.join(" ")}"><cfRule type="cellIs" dxfId="${styles.dxf(rule.fill, rule.ink)}" priority="${priority++}" operator="equal"><formula>"${esc(rule.text.replaceAll('"', '""'))}"</formula></cfRule></conditionalFormatting>`;
  }).join("") + (checks.length ? `<conditionalFormatting sqref="${checks.map((cell) => ref(cell.row, cell.col)).join(" ")}"><cfRule type="cellIs" dxfId="${styles.dxf("#E5F4EC", "#1F7A4D")}" priority="${priority++}" operator="equal"><formula>TRUE</formula></cfRule></conditionalFormatting>` : "");

  const validations = [
    ...snap.cells.map(validationXml).filter(Boolean),
    ...checks.filter((cell) => !cell.validation).map((cell) => `<dataValidation type="list" allowBlank="1" sqref="${ref(cell.row, cell.col)}"><formula1>"TRUE,FALSE"</formula1></dataValidation>`),
  ];
  const validationBlock = validations.length ? `<dataValidations count="${validations.length}">${validations.join("")}</dataValidations>` : "";

  const links = snap.cells.filter((cell) => cell.link);
  const linkXml = links.length
    ? `<hyperlinks>${links
        .map((cell) => {
          const id = `rId${relsOut.length + 1}`;
          relsOut.push({ id, type: "hyperlink", target: String(cell.link), external: true });
          return `<hyperlink ref="${ref(cell.row, cell.col)}" r:id="${id}"/>`;
        })
        .join("")}</hyperlinks>`
    : "";

  let drawing: SheetParts["drawing"] = null;
  let drawingXmlRef = "";
  if (snap.charts.length) {
    counters.drawing += 1;
    const file = `xl/drawings/drawing${counters.drawing}.xml`;
    const charts = snap.charts.map((chart) => {
      counters.chart += 1;
      return { file: `xl/charts/chart${counters.chart}.xml`, xml: chartXml(chart) };
    });
    drawing = { file, xml: drawingXml(snap.charts), charts };
    const id = `rId${relsOut.length + 1}`;
    relsOut.push({ id, type: "drawing", target: `../drawings/drawing${counters.drawing}.xml` });
    drawingXmlRef = `<drawing r:id="${id}"/>`;
  }

  const tables: SheetParts["tables"] = [];
  const cellAt = new Map(snap.cells.map((cell) => [`${cell.row},${cell.col}`, cell]));
  for (const table of snap.tables) {
    counters.table += 1;
    // The snapshot counts a row under the table for its totals; the table is header plus body.
    const last = table.row + Math.max(1, table.rows - 1) - 1;
    const range = `${ref(table.row, table.col)}:${ref(Math.max(last, table.row + 1), table.col + table.cols - 1)}`;
    const used = new Set<string>();
    const columns = Array.from({ length: table.cols }, (_, i) => {
      let name = String(cellAt.get(`${table.row},${table.col + i}`)?.value ?? `Column${i + 1}`) || `Column${i + 1}`;
      while (used.has(name.toLowerCase())) name += " ";
      used.add(name.toLowerCase());
      return `<tableColumn id="${i + 1}" name="${esc(name)}"/>`;
    });
    tables.push({
      file: `xl/tables/table${counters.table}.xml`,
      xml:
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="${counters.table}" name="${esc(table.name)}" displayName="${esc(table.name)}" ref="${range}" totalsRowShown="0">` +
        `<autoFilter ref="${range}"/><tableColumns count="${table.cols}">${columns.join("")}</tableColumns>` +
        `<tableStyleInfo name="TableStyleLight9" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>`,
    });
    relsOut.push({ id: `rId${relsOut.length + 1}`, type: "table", target: `../tables/table${counters.table}.xml` });
  }
  const tableIds = relsOut.filter((item) => item.type === "table").map((item) => `<tablePart r:id="${item.id}"/>`);
  const tableXml = tableIds.length ? `<tableParts count="${tableIds.length}">${tableIds.join("")}</tableParts>` : "";

  const xml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
    `<sheetViews><sheetView workbookViewId="0"${snap.showGridlines ? "" : ' showGridLines="0"'}/></sheetViews>` +
    `<sheetFormatPr defaultRowHeight="15"/>${cols}<sheetData>${rowsXml}</sheetData>${mergeXml}${condXml}${validationBlock}${linkXml}` +
    `<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>${drawingXmlRef}${tableXml}</worksheet>`;
  return { xml, rels: relsOut, tables, drawing };
}

/**
 * The whole workbook as .xlsx bytes. Formula cells carry lang-core's value as their cached result;
 * `cached: false` leaves results out, so a spreadsheet program has to calculate every one itself.
 */
export function workbookXlsx(sheets: ExportSheet[], { cached = true, active }: { cached?: boolean; active?: string } = {}): Uint8Array {
  const styles = createStyles();
  const counters = { table: 0, drawing: 0, chart: 0 };
  const files: { name: string; text: string }[] = [];
  const overrides: string[] = [];
  const workbookRels: { id: string; type: string; target: string }[] = [];
  const entries: string[] = [];
  // At least one sheet must be visible, and the first visible one opens.
  const visible = sheets.some((sheet) => !sheet.hidden);
  sheets.forEach((sheet, index) => {
    const n = index + 1;
    const parts = sheetXml(sheet.snapshot, styles, counters, cached);
    files.push({ name: `xl/worksheets/sheet${n}.xml`, text: parts.xml });
    overrides.push(`<Override PartName="/xl/worksheets/sheet${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`);
    if (parts.rels.length) files.push({ name: `xl/worksheets/_rels/sheet${n}.xml.rels`, text: rels(parts.rels) });
    for (const table of parts.tables) {
      files.push({ name: table.file, text: table.xml });
      overrides.push(`<Override PartName="/${table.file}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>`);
    }
    if (parts.drawing) {
      files.push({ name: parts.drawing.file, text: parts.drawing.xml });
      overrides.push(`<Override PartName="/${parts.drawing.file}" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`);
      const name = parts.drawing.file.split("/").pop()!;
      files.push({ name: `xl/drawings/_rels/${name}.rels`, text: rels(parts.drawing.charts.map((chart, i) => ({ id: `rId${i + 1}`, type: "chart", target: `../charts/${chart.file.split("/").pop()}` }))) });
      for (const chart of parts.drawing.charts) {
        files.push({ name: chart.file, text: chart.xml });
        overrides.push(`<Override PartName="/${chart.file}" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`);
      }
    }
    workbookRels.push({ id: `rId${n}`, type: "worksheet", target: `worksheets/sheet${n}.xml` });
    const hidden = sheet.hidden && visible ? ' state="hidden"' : "";
    entries.push(`<sheet name="${esc(sheet.snapshot.name.slice(0, 31))}" sheetId="${n}"${hidden} r:id="rId${n}"/>`);
  });
  workbookRels.push({ id: `rId${sheets.length + 1}`, type: "styles", target: "styles.xml" });
  const chosen = sheets.findIndex((sheet) => sheet.snapshot.name === active && !sheet.hidden);
  const firstVisible = chosen >= 0 ? chosen : Math.max(0, sheets.findIndex((sheet) => !sheet.hidden));
  files.push(
    {
      name: "xl/workbook.xml",
      text:
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
        `<bookViews><workbookView activeTab="${firstVisible}"/></bookViews><sheets>${entries.join("")}</sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`,
    },
    { name: "xl/_rels/workbook.xml.rels", text: rels(workbookRels) },
    { name: "xl/styles.xml", text: styles.xml() },
    { name: "_rels/.rels", text: rels([{ id: "rId1", type: "officeDocument", target: "xl/workbook.xml" }]) },
  );
  files.unshift({
    name: "[Content_Types].xml",
    text:
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>` +
      `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>` +
      `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${overrides.join("")}</Types>`,
  });
  return zip(files);
}

/** Every sheet of an in-memory workbook, in tab order, hidden ones hidden. */
export function exportFake(
  book: { active: string; sheetList(): { name: string; visible: boolean }[]; snapshot(name: string): SheetSnapshot },
  options: { cached?: boolean } = {},
): Uint8Array {
  return workbookXlsx(
    book.sheetList().map((sheet) => ({ snapshot: book.snapshot(sheet.name), hidden: !sheet.visible })),
    { ...options, active: book.active },
  );
}
