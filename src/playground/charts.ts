import type { ChartSnapshot } from "../render/snapshot";
import { theme } from "../render/theme";
import { formatValue } from "./numfmt";

/** Excel's default chart text and lines (Office theme, chart style 1). */
const INK = "#595959";
const GRID = "#D9D9D9";
const AXIS = "#BFBFBF";
const FONT = `Aptos, "Segoe UI", Carlito, Calibri, "Liberation Sans", Arial, sans-serif`;

function esc(text: string): string {
  return text.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;").replaceAll('"', "&quot;");
}

/** Rough width of a label in px at a given font size, for layout only. */
function textWidth(text: string, size: number): number {
  return text.length * size * 0.55;
}

/** Excel's automatic axis: a 1-2-5 step, zero for positive data, and headroom above the largest value. */
export function axisScale(values: number[], minimum: number | undefined, ticks: number): { min: number; max: number; step: number } {
  const finite = values.filter(Number.isFinite);
  let lo = finite.length ? Math.min(...finite) : 0;
  let hi = finite.length ? Math.max(...finite) : 1;
  if (minimum !== undefined) lo = Math.min(minimum, lo);
  else if (lo >= 0) lo = 0;
  if (hi <= 0 && lo < 0) hi = 0;
  if (hi === lo) hi = lo + 1;
  const raw = (hi - lo) / Math.max(ticks, 2);
  const power = Math.pow(10, Math.floor(Math.log10(raw)));
  const step = [1, 2, 5, 10].map((m) => m * power).find((candidate) => candidate >= raw) ?? 10 * power;
  const min = minimum !== undefined ? minimum : Math.floor(lo / step) * step;
  let max = Math.ceil(hi / step) * step;
  if (max - hi < 0.05 * (hi - min)) max += step;
  return { min, max, step };
}

function steps(scale: { min: number; max: number; step: number }): number[] {
  const out: number[] = [];
  for (let value = scale.min; value <= scale.max + scale.step / 1000; value += scale.step) out.push(Number(value.toPrecision(12)));
  return out;
}

function legendBlock(items: { label: string; color: string }[], x: number, y: number, height: number): string {
  const line = 22;
  const top = y + Math.max(0, (height - items.length * line) / 2);
  return items
    .map(
      (item, index) =>
        `<rect x="${x}" y="${top + index * line + 5}" width="9" height="9" fill="${item.color}"/>` +
        `<text x="${x + 14}" y="${top + index * line + 13}" font-size="12" fill="${INK}">${esc(item.label)}</text>`,
    )
    .join("");
}

/**
 * An Excel chart as SVG: title, plot area, gridlines, axes in the source number format, and a
 * legend on the right. Bar charts draw their first category at the bottom, as Excel does.
 */
export function chartSvg(chart: ChartSnapshot, width: number, height: number): string {
  const palette = theme.colors.series;
  const colors = chart.colors ?? [];
  const color = (index: number) => colors[index] || palette[index % palette.length];
  const round = chart.type === "Pie" || chart.type === "Doughnut";
  const series = chart.series.filter((item) => item.values.length > 0);
  const legend = chart.legend ?? (series.length > 1 || round);
  const titleSize = 18.6;
  const top = chart.title ? 46 : 14;
  const parts: string[] = [];
  if (chart.title) {
    parts.push(`<text x="${width / 2}" y="30" text-anchor="middle" font-size="${titleSize}" fill="${INK}">${esc(chart.title)}</text>`);
  }
  const labels = chart.labels;
  const legendItems = round
    ? labels.map((label, index) => ({ label, color: color(index) }))
    : series.map((item, index) => ({ label: item.name, color: color(index) }));
  const legendWidth = legend && legendItems.length
    ? Math.min(width * 0.35, 24 + Math.max(...legendItems.map((item) => textWidth(item.label, 12))))
    : 0;
  // An area chart reaches the plot edges, so its last category label needs room on the right.
  const right = width - 14 - legendWidth - (chart.type === "Area" ? 12 : 0);
  const bottom = height - 12;
  if (legendWidth) parts.push(legendBlock(legendItems, right + 10, top, bottom - top));

  if (round) {
    const values = series[0]?.values ?? [];
    const total = values.reduce((sum, value) => sum + Math.max(0, value), 0);
    const cx = (14 + right) / 2;
    const cy = (top + bottom) / 2;
    const radius = Math.max(8, Math.min(right - 14, bottom - top) / 2 - 4);
    const hole = chart.type === "Doughnut" ? radius * 0.5 : 0;
    let angle = -Math.PI / 2;
    values.forEach((value, index) => {
      if (total <= 0 || value <= 0) return;
      const sweep = (value / total) * Math.PI * 2;
      const start = angle;
      const end = angle + sweep;
      angle = end;
      const fill = color(index);
      if (sweep >= Math.PI * 2 - 1e-9) {
        parts.push(`<circle cx="${cx}" cy="${cy}" r="${radius}" fill="${fill}"/>`);
        return;
      }
      const large = sweep > Math.PI ? 1 : 0;
      const p = (r: number, a: number) => `${(cx + r * Math.cos(a)).toFixed(2)} ${(cy + r * Math.sin(a)).toFixed(2)}`;
      const path = hole
        ? `M ${p(radius, start)} A ${radius} ${radius} 0 ${large} 1 ${p(radius, end)} L ${p(hole, end)} A ${hole} ${hole} 0 ${large} 0 ${p(hole, start)} Z`
        : `M ${cx} ${cy} L ${p(radius, start)} A ${radius} ${radius} 0 ${large} 1 ${p(radius, end)} Z`;
      parts.push(`<path d="${path}" fill="${fill}" stroke="#FFFFFF" stroke-width="1.5"/>`);
    });
    if (hole && values.filter((value) => value > 0).length === 1) {
      parts.push(`<circle cx="${cx}" cy="${cy}" r="${hole}" fill="#FFFFFF"/>`);
    }
    return wrap(width, height, parts);
  }

  const all = series.flatMap((item) => item.values);
  const format = series[0]?.format ?? null;
  const show = (value: number) => formatValue(value, format).text;
  const horizontal = chart.type === "BarClustered" || chart.type === "Bar";
  const count = Math.max(labels.length, ...series.map((item) => item.values.length), 1);

  if (horizontal) {
    const categoryWidth = Math.min(width * 0.35, 10 + Math.max(0, ...labels.map((label) => textWidth(label, 12))));
    const left = 14 + categoryWidth;
    const plotBottom = bottom - 22;
    const scale = axisScale(all, chart.minimum, Math.max(2, Math.floor((right - left) / 70)));
    // The last value label is centred on the right edge of the plot; keep it inside the chart.
    const end = right - textWidth(show(scale.max), 12) / 2;
    const x = (value: number) => left + ((value - scale.min) / (scale.max - scale.min)) * (end - left);
    for (const tick of steps(scale)) {
      parts.push(`<line x1="${x(tick).toFixed(2)}" y1="${top}" x2="${x(tick).toFixed(2)}" y2="${plotBottom}" stroke="${GRID}"/>`);
      parts.push(`<text x="${x(tick)}" y="${plotBottom + 17}" text-anchor="middle" font-size="12" fill="${INK}">${esc(show(tick))}</text>`);
    }
    parts.push(`<line x1="${x(Math.max(scale.min, 0))}" y1="${top}" x2="${x(Math.max(scale.min, 0))}" y2="${plotBottom}" stroke="${AXIS}"/>`);
    const slot = (plotBottom - top) / count;
    const bar = slot / (series.length + 1.82);
    for (let index = 0; index < count; index++) {
      // Excel: the first category is the one nearest the axis origin, at the bottom.
      const y0 = plotBottom - (index + 1) * slot;
      const label = labels[index] ?? "";
      parts.push(`<text x="${left - 8}" y="${y0 + slot / 2 + 4}" text-anchor="end" font-size="12" fill="${INK}">${esc(label)}</text>`);
      series.forEach((item, s) => {
        const value = item.values[index] ?? 0;
        const from = x(Math.max(scale.min, 0));
        const to = x(value);
        const yy = y0 + (slot - bar * series.length) / 2 + (series.length - 1 - s) * bar;
        parts.push(`<rect x="${Math.min(from, to).toFixed(2)}" y="${yy.toFixed(2)}" width="${Math.abs(to - from).toFixed(2)}" height="${bar.toFixed(2)}" fill="${color(s)}"/>`);
      });
    }
    return wrap(width, height, parts);
  }

  const scale = axisScale(all, chart.minimum, Math.max(2, Math.floor((bottom - 22 - top) / 28)));
  const valueLabels = steps(scale).map(show);
  const left = 14 + Math.max(...valueLabels.map((label) => textWidth(label, 12))) + 8;
  const plotBottom = bottom - 22;
  const y = (value: number) => plotBottom - ((value - scale.min) / (scale.max - scale.min)) * (plotBottom - top);
  steps(scale).forEach((tick, index) => {
    parts.push(`<line x1="${left}" y1="${y(tick)}" x2="${right}" y2="${y(tick)}" stroke="${GRID}"/>`);
    parts.push(`<text x="${left - 6}" y="${y(tick) + 4}" text-anchor="end" font-size="12" fill="${INK}">${esc(valueLabels[index])}</text>`);
  });
  const baseline = y(Math.min(Math.max(0, scale.min), scale.max));
  parts.push(`<line x1="${left}" y1="${baseline}" x2="${right}" y2="${baseline}" stroke="${AXIS}"/>`);
  // An area chart puts categories on the tick marks; columns and lines sit between them.
  const onTicks = chart.type === "Area";
  const slot = onTicks ? (right - left) / Math.max(count - 1, 1) : (right - left) / count;
  const cx = (index: number) => (onTicks ? left + index * slot : left + (index + 0.5) * slot);
  const widest = Math.max(1, ...labels.map((label) => textWidth(label, 12) + 10));
  const every = Math.max(1, Math.ceil(widest / Math.max(slot, 1)));
  labels.forEach((label, index) => {
    if (index % every !== 0) return;
    parts.push(`<text x="${cx(index)}" y="${plotBottom + 17}" text-anchor="middle" font-size="12" fill="${INK}">${esc(label)}</text>`);
  });
  // Values past the axis bounds are cut at the plot area, as in Excel.
  const clip = `pg-clip-${++clipIds}`;
  parts.push(`<defs><clipPath id="${clip}"><rect x="${left}" y="${top}" width="${Math.max(0, right - left)}" height="${Math.max(0, plotBottom - top)}"/></clipPath></defs><g clip-path="url(#${clip})">`);
  if (chart.type === "ColumnClustered" || chart.type === "Column") {
    const bar = slot / (series.length + 2.19);
    series.forEach((item, s) => {
      item.values.forEach((value, index) => {
        const x0 = left + index * slot + (slot - bar * series.length) / 2 + s * bar;
        const y1 = y(value);
        parts.push(`<rect x="${x0.toFixed(2)}" y="${Math.min(y1, baseline).toFixed(2)}" width="${bar.toFixed(2)}" height="${Math.abs(baseline - y1).toFixed(2)}" fill="${color(s)}"/>`);
      });
    });
  } else {
    series.forEach((item, s) => {
      const points = item.values.map((value, index) => `${cx(index).toFixed(2)},${y(value).toFixed(2)}`);
      if (chart.type === "Area") {
        const first = cx(0).toFixed(2);
        const last = cx(item.values.length - 1).toFixed(2);
        parts.push(`<polygon points="${first},${baseline} ${points.join(" ")} ${last},${baseline}" fill="${color(s)}"/>`);
      } else {
        parts.push(`<polyline points="${points.join(" ")}" fill="none" stroke="${color(s)}" stroke-width="3" stroke-linejoin="round" stroke-linecap="round"/>`);
      }
    });
  }
  parts.push("</g>");
  return wrap(width, height, parts);
}

let clipIds = 0;

function wrap(width: number, height: number, parts: string[]): string {
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}" font-family='${FONT}'>${parts.join("")}</svg>`;
}
