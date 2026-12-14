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

  const stacked = /Stacked/.test(chart.type);
  // A stacked chart's axis spans the sums of each category, not the single values.
  const totals = stacked
    ? Array.from({ length: Math.max(labels.length, 1) }, (_, index) => series.reduce((sum, item) => sum + (Number.isFinite(item.values[index]) ? item.values[index] : 0), 0))
    : [];
  const all = [...series.flatMap((item) => item.values), ...totals].filter(Number.isFinite);
  const format = series[0]?.format ?? null;
  const show = (value: number) => formatValue(value, format).text;
  const horizontal = chart.type === "BarClustered" || chart.type === "Bar" || chart.type === "BarStacked";
  const count = Math.max(labels.length, ...series.map((item) => item.values.length), 1);
  const below = stacked ? series.map((_, s) => labels.map((__, index) => series.slice(0, s).reduce((sum, item) => sum + (Number.isFinite(item.values[index]) ? item.values[index] : 0), 0))) : [];
  const yTitle = chart.yTitle ? 18 : 0;
  const xTitle = chart.xTitle ? 18 : 0;
  if (chart.xTitle) parts.push(`<text x="${(14 + right) / 2}" y="${bottom}" text-anchor="middle" font-size="12" fill="${INK}">${esc(chart.xTitle)}</text>`);
  if (chart.yTitle) parts.push(`<text transform="translate(16 ${(top + bottom) / 2}) rotate(-90)" text-anchor="middle" font-size="12" fill="${INK}">${esc(chart.yTitle)}</text>`);

  if (chart.type === "Radar") {
    const cx = (14 + right) / 2;
    const cy = (top + bottom) / 2;
    const radius = Math.max(10, Math.min(right - 14, bottom - top) / 2 - 18);
    const scale = axisScale(all, 0, 4);
    const n = Math.max(labels.length, 3);
    const at = (index: number, value: number) => {
      const angle = -Math.PI / 2 + (index / n) * Math.PI * 2;
      const r = (Math.max(0, value - scale.min) / (scale.max - scale.min)) * radius;
      return `${(cx + r * Math.cos(angle)).toFixed(2)},${(cy + r * Math.sin(angle)).toFixed(2)}`;
    };
    for (const tick of steps(scale)) parts.push(`<polygon points="${labels.map((_, index) => at(index, tick)).join(" ")}" fill="none" stroke="${GRID}"/>`);
    labels.forEach((label, index) => {
      parts.push(`<line x1="${cx}" y1="${cy}" x2="${at(index, scale.max).split(",")[0]}" y2="${at(index, scale.max).split(",")[1]}" stroke="${GRID}"/>`);
      const angle = -Math.PI / 2 + (index / n) * Math.PI * 2;
      parts.push(`<text x="${cx + (radius + 10) * Math.cos(angle)}" y="${cy + (radius + 10) * Math.sin(angle) + 4}" text-anchor="middle" font-size="12" fill="${INK}">${esc(label)}</text>`);
    });
    series.forEach((item, s) => {
      parts.push(`<polygon points="${item.values.map((value, index) => at(index, Number.isFinite(value) ? value : 0)).join(" ")}" fill="none" stroke="${color(s)}" stroke-width="2.5"/>`);
    });
    return wrap(width, height, parts);
  }

  if (chart.type === "XYScatter") {
    const xs = labels.map(Number);
    const plotBottom = bottom - 22 - xTitle;
    const yScale = axisScale(all, undefined, Math.max(2, Math.floor((plotBottom - top) / 28)));
    const yLabels = steps(yScale).map(show);
    const left = 14 + yTitle + Math.max(...yLabels.map((label) => textWidth(label, 12))) + 8;
    const xScale = axisScale(xs.filter(Number.isFinite), undefined, Math.max(2, Math.floor((right - left) / 70)));
    const px = (value: number) => left + ((value - xScale.min) / (xScale.max - xScale.min)) * (right - left);
    const py = (value: number) => plotBottom - ((value - yScale.min) / (yScale.max - yScale.min)) * (plotBottom - top);
    steps(yScale).forEach((tick, index) => {
      parts.push(`<line x1="${left}" y1="${py(tick)}" x2="${right}" y2="${py(tick)}" stroke="${GRID}"/>`);
      parts.push(`<text x="${left - 6}" y="${py(tick) + 4}" text-anchor="end" font-size="12" fill="${INK}">${esc(yLabels[index])}</text>`);
    });
    for (const tick of steps(xScale)) parts.push(`<text x="${px(tick)}" y="${plotBottom + 17}" text-anchor="middle" font-size="12" fill="${INK}">${esc(String(tick))}</text>`);
    parts.push(`<line x1="${left}" y1="${plotBottom}" x2="${right}" y2="${plotBottom}" stroke="${AXIS}"/>`);
    series.forEach((item, s) => {
      item.values.forEach((value, index) => {
        if (!Number.isFinite(value) || !Number.isFinite(xs[index])) return;
        parts.push(`<circle cx="${px(xs[index]).toFixed(2)}" cy="${py(value).toFixed(2)}" r="4.5" fill="${color(s)}"/>`);
      });
    });
    return wrap(width, height, parts);
  }

  if (horizontal) {
    const categoryWidth = Math.min(width * 0.35, 10 + Math.max(0, ...labels.map((label) => textWidth(label, 12))));
    const left = 14 + yTitle + categoryWidth;
    const plotBottom = bottom - 22 - xTitle;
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
        const value = Number.isFinite(item.values[index]) ? item.values[index] : 0;
        const base = stacked ? below[s][index] : 0;
        const from = x(Math.max(scale.min, base));
        const to = x(base + value);
        const thick = stacked ? slot / 1.6 : bar;
        const yy = stacked ? y0 + (slot - thick) / 2 : y0 + (slot - bar * series.length) / 2 + (series.length - 1 - s) * bar;
        parts.push(`<rect x="${Math.min(from, to).toFixed(2)}" y="${yy.toFixed(2)}" width="${Math.abs(to - from).toFixed(2)}" height="${thick.toFixed(2)}" fill="${color(s)}"/>`);
      });
    }
    return wrap(width, height, parts);
  }

  const scale = axisScale(all, chart.minimum, Math.max(2, Math.floor((bottom - 22 - xTitle - top) / 28)));
  const valueLabels = steps(scale).map(show);
  const left = 14 + yTitle + Math.max(...valueLabels.map((label) => textWidth(label, 12))) + 8;
  const plotBottom = bottom - 22 - xTitle;
  const y = (value: number) => plotBottom - ((value - scale.min) / (scale.max - scale.min)) * (plotBottom - top);
  steps(scale).forEach((tick, index) => {
    parts.push(`<line x1="${left}" y1="${y(tick)}" x2="${right}" y2="${y(tick)}" stroke="${GRID}"/>`);
    parts.push(`<text x="${left - 6}" y="${y(tick) + 4}" text-anchor="end" font-size="12" fill="${INK}">${esc(valueLabels[index])}</text>`);
  });
  const baseline = y(Math.min(Math.max(0, scale.min), scale.max));
  parts.push(`<line x1="${left}" y1="${baseline}" x2="${right}" y2="${baseline}" stroke="${AXIS}"/>`);
  // An area chart puts categories on the tick marks; columns and lines sit between them.
  const onTicks = chart.type === "Area" || chart.type === "AreaStacked";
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
  if (chart.type === "ColumnClustered" || chart.type === "Column" || chart.type === "ColumnStacked") {
    const bar = stacked ? slot / 1.6 : slot / (series.length + 2.19);
    series.forEach((item, s) => {
      item.values.forEach((raw, index) => {
        if (!Number.isFinite(raw)) return;
        const base = stacked ? below[s][index] : 0;
        const x0 = stacked ? left + index * slot + (slot - bar) / 2 : left + index * slot + (slot - bar * series.length) / 2 + s * bar;
        const y0 = y(base);
        const y1 = y(base + raw);
        parts.push(`<rect x="${x0.toFixed(2)}" y="${Math.min(y1, y0).toFixed(2)}" width="${bar.toFixed(2)}" height="${Math.abs(y0 - y1).toFixed(2)}" fill="${color(s)}"/>`);
      });
    });
  } else {
    // Stacked areas are drawn top series first, so the lower ones stay visible.
    const order = series.map((_, index) => index);
    if (stacked) order.reverse();
    for (const s of order) {
      const item = series[s];
      const value = (index: number) => (Number.isFinite(item.values[index]) ? item.values[index] : 0) + (stacked ? below[s][index] : 0);
      const points = item.values.map((_, index) => `${cx(index).toFixed(2)},${y(value(index)).toFixed(2)}`);
      if (chart.type === "Area" || chart.type === "AreaStacked") {
        const first = cx(0).toFixed(2);
        const last = cx(item.values.length - 1).toFixed(2);
        parts.push(`<polygon points="${first},${baseline} ${points.join(" ")} ${last},${baseline}" fill="${color(s)}"/>`);
      } else if (chart.smooth && item.values.length > 2) {
        const xy = item.values.map((_, index) => [cx(index), y(value(index))]);
        let d = `M ${xy[0][0].toFixed(2)} ${xy[0][1].toFixed(2)}`;
        for (let i = 0; i < xy.length - 1; i++) {
          const p0 = xy[Math.max(i - 1, 0)];
          const p1 = xy[i];
          const p2 = xy[i + 1];
          const p3 = xy[Math.min(i + 2, xy.length - 1)];
          const c1 = [p1[0] + (p2[0] - p0[0]) / 6, p1[1] + (p2[1] - p0[1]) / 6];
          const c2 = [p2[0] - (p3[0] - p1[0]) / 6, p2[1] - (p3[1] - p1[1]) / 6];
          d += ` C ${c1[0].toFixed(2)} ${c1[1].toFixed(2)}, ${c2[0].toFixed(2)} ${c2[1].toFixed(2)}, ${p2[0].toFixed(2)} ${p2[1].toFixed(2)}`;
        }
        parts.push(`<path d="${d}" fill="none" stroke="${color(s)}" stroke-width="3" stroke-linecap="round"/>`);
      } else {
        // A missing value breaks the line, as Excel's gaps setting does.
        const runs: string[][] = [[]];
        item.values.forEach((raw, index) => {
          if (!Number.isFinite(raw)) runs.push([]);
          else runs[runs.length - 1].push(`${cx(index).toFixed(2)},${y(value(index)).toFixed(2)}`);
        });
        for (const run of runs) if (run.length) parts.push(`<polyline points="${run.join(" ")}" fill="none" stroke="${color(s)}" stroke-width="3" stroke-linejoin="round" stroke-linecap="round"/>`);
      }
    }
  }
  parts.push("</g>");
  return wrap(width, height, parts);
}

let clipIds = 0;

function wrap(width: number, height: number, parts: string[]): string {
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}" font-family='${FONT}'>${parts.join("")}</svg>`;
}
