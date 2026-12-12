import type { ChartSnapshot, SheetSnapshot } from "./snapshot";

const COL = 48;

function escape(value: string): string {
  return value
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
}

function format(text: string, numFmt: string | null): string {
  if (!numFmt || text === "" || Number.isNaN(Number(text))) return text;
  const value = Number(text);
  if (numFmt === "0.0%") return `${(value * 100).toFixed(1)}%`;
  if (numFmt === "0.0") return value.toFixed(1);
  if (numFmt === '"$"#,##0') return `$${Math.round(value).toLocaleString("en-US")}`;
  if (numFmt === "#,##0") return Math.round(value).toLocaleString("en-US");
  if (numFmt === "#,##0.0") {
    return value.toLocaleString("en-US", { minimumFractionDigits: 1, maximumFractionDigits: 1 });
  }
  return text;
}

function sheetMarkup(sheet: SheetSnapshot, scale: number): string {
  const heights = sheet.rowHeights.length ? sheet.rowHeights : Array.from({ length: sheet.rows }, () => 20);
  const width = sheet.cols * COL;
  const height = heights.reduce((sum, row) => sum + row, 0);
  const rows = heights.map((row) => `${row}px`).join(" ");
  const cells = sheet.cells
    .filter((cell) => !cell.hidden)
    .map((cell) => {
      const borders = ["top", "bottom", "left", "right"]
        .map((edge) => {
          const color = cell.borders[edge as "top"];
          return color ? `border-${edge}: 1px solid ${color};` : "";
        })
        .join("");
      const style = [
        `grid-row:${cell.row + 1} / span ${cell.mergeRows}`,
        `grid-column:${cell.col + 1} / span ${cell.mergeCols}`,
        cell.fill ? `background:${cell.fill}` : "",
        cell.color ? `color:${cell.color}` : "",
        cell.bold ? "font-weight:700" : "",
        cell.italic ? "font-style:italic" : "",
        cell.size ? `font-size:${cell.size}px` : "",
        cell.align ? `text-align:${cell.align.toLowerCase()}` : "",
        borders,
      ]
        .filter(Boolean)
        .join(";");
      return `<div class="cell" style="${style}">${escape(format(cell.text, cell.numFmt))}</div>`;
    })
    .join("");
  const charts = sheet.charts.map((chart) => chartBox(chart, heights)).join("");
  return `<div class="scale" style="width:${Math.ceil(width * scale)}px;height:${Math.ceil(height * scale)}px"><div class="sheet${sheet.showGridlines ? " grid" : ""}" style="width:${width}px;height:${height}px;grid-template-columns:repeat(${sheet.cols}, ${COL}px);grid-template-rows:${rows};transform:scale(${scale})">${cells}${charts}</div></div>`;
}

const SLICE = ["#0E6B67", "#C4A35A", "#3D6F8C", "#1F7A4D", "#B42318"];

function bars(type: string, values: number[], width: number, height: number): string {
  const max = Math.max(...values, 1);
  if (type === "Line" || type === "Area") {
    const plot = values
      .map((value, index) => {
        const x = values.length <= 1 ? width / 2 : (index / (values.length - 1)) * (width - 24) + 12;
        const y = height - 28 - (value / max) * (height - 48);
        return `${x.toFixed(1)},${y.toFixed(1)}`;
      })
      .join(" ");
    return `<polyline points="${plot}" fill="none" stroke="#0E6B67" stroke-width="2"/>`;
  }
  return values
    .map((value, index) => {
      const slot = (width - 24) / Math.max(values.length, 1);
      const barWidth = Math.max(6, slot - 6);
      const x = 12 + index * slot;
      const bar = (value / max) * (height - 48);
      const y = type === "Bar" ? 36 + index * ((height - 48) / Math.max(values.length, 1)) : height - 28 - bar;
      const w = type === "Bar" ? bar : barWidth;
      const h = type === "Bar" ? Math.max(8, (height - 48) / values.length - 6) : bar;
      const bx = type === "Bar" ? 12 : x;
      return `<rect x="${bx.toFixed(1)}" y="${y.toFixed(1)}" width="${w.toFixed(1)}" height="${h.toFixed(1)}" fill="#0E6B67"/>`;
    })
    .join("");
}

function pie(values: number[], width: number, height: number, donut: boolean): string {
  const total = values.reduce((sum, value) => sum + value, 0) || 1;
  const cx = width / 2;
  const cy = height / 2 + 8;
  const radius = Math.max(12, Math.min(width, height) / 2 - 36);
  let angle = -Math.PI / 2;
  const slices = values.map((value, index) => {
    const sweep = (value / total) * Math.PI * 2;
    const start = angle;
    angle += sweep;
    const x1 = cx + radius * Math.cos(start);
    const y1 = cy + radius * Math.sin(start);
    const x2 = cx + radius * Math.cos(angle);
    const y2 = cy + radius * Math.sin(angle);
    const large = sweep > Math.PI ? 1 : 0;
    return `<path d="M ${cx} ${cy} L ${x1.toFixed(1)} ${y1.toFixed(1)} A ${radius} ${radius} 0 ${large} 1 ${x2.toFixed(1)} ${y2.toFixed(1)} Z" fill="${SLICE[index % SLICE.length]}"/>`;
  });
  const hole = donut ? `<circle cx="${cx}" cy="${cy}" r="${(radius * 0.55).toFixed(1)}" fill="#fff"/>` : "";
  return slices.join("") + hole;
}

function chartBox(chart: ChartSnapshot, heights: number[]): string {
  const top = heights.slice(0, chart.row).reduce((sum, row) => sum + row, 0);
  const left = chart.col * COL;
  const width = chart.cols * COL;
  const height = heights.slice(chart.row, chart.row + chart.rows).reduce((sum, row) => sum + row, 0) || chart.rows * 20;
  const series = chart.series[0];
  const values = series?.values ?? [];
  const graphic = chart.type === "Pie" || chart.type === "Doughnut" ? pie(values, width, height, chart.type === "Doughnut") : bars(chart.type, values, width, height);
  return `<div class="chart" style="left:${left}px;top:${top}px;width:${width}px;height:${height}px"><div class="chart-title">${escape(chart.title)}</div><svg viewBox="0 0 ${width} ${height}" width="${width}" height="${height}">${graphic}</svg></div>`;
}

export function previewHtml(name: string, frames: SheetSnapshot[]): string {
  const last = frames.at(-1);
  const main = last ? sheetMarkup(last, 1) : "<p>Nothing rendered.</p>";
  const strip = frames.map((frame, index) => `<figure><figcaption>${index + 1}</figcaption>${sheetMarkup(frame, 0.22)}</figure>`).join("");
  return `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8"/>
<title>OpenUI preview — ${escape(name)}</title>
<style>
  body { margin: 0; background: #E4EBED; color: #1B2430; font-family: Aptos, "Segoe UI", sans-serif; }
  main { padding: 28px 32px 48px; }
  h1 { font-size: 16px; font-weight: 650; margin: 0 0 4px; }
  p.note { margin: 0 0 16px; color: #5E6A78; font-size: 13px; }
  .sheet { position: relative; display: grid; background: #fff; box-shadow: 0 1px 0 rgba(27,36,48,.08); transform-origin: top left; }
  .sheet.grid .cell { box-shadow: inset -1px -1px 0 #EEF2F4; }
  .cell { box-sizing: border-box; padding: 2px 6px; overflow: hidden; white-space: nowrap; font-size: 12px; line-height: 1.2; }
  .chart { position: absolute; box-sizing: border-box; background: rgba(255,255,255,.92); border: 1px solid #D5DCE3; pointer-events: none; }
  .chart-title { position: absolute; left: 8px; top: 6px; font-size: 12px; font-weight: 700; }
  .strip { display: flex; flex-wrap: wrap; gap: 16px; align-items: flex-start; padding-bottom: 8px; }
  figure { margin: 0; }
  figcaption { font-size: 11px; color: #5E6A78; margin-bottom: 4px; }
  .scale { overflow: hidden; }
</style>
</head>
<body>
<main>
  <h1>${escape(name)}</h1>
  <p class="note">Streamed onto the sheet. The strip is each applied frame.</p>
  ${main}
  <h2 style="font-size:13px;margin:28px 0 10px">Frames</h2>
  <div class="strip">${strip}</div>
</main>
</body>
</html>
`;
}
