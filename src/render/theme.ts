/** One theme for the sheet. Excel colors are hex, no alpha. */
export const theme = {
  cols: 12,
  colWidth: 60, // points (Office.js columnWidth unit); 60pt = 80px
  gap: 1,
  rowSlot: 3,
  font: "Aptos",
  colors: {
    ink: "#1B2430",
    paper: "#FFFFFF",
    label: "#5E6A78",
    line: "#D5DCE3",
    accent: "#0E6B67",
    accentInk: "#FFFFFF",
    good: "#1F7A4D",
    bad: "#B42318",
    card: "#F3F6F8",
    totals: "#E7F0EF",
    input: "#FFF8E8",
    placeholder: "#EEF1F4",
    placeholderInk: "#8B95A1",
    tag: {
      gray: { fill: "#E7ECF1", ink: "#3D4754" },
      green: { fill: "#E5F4EC", ink: "#1F7A4D" },
      red: { fill: "#FDECEC", ink: "#B42318" },
    },
    /** Chart series, in order. The first is the accent, so a one-series chart is not Excel blue. */
    series: ["#0E6B67", "#C4A35A", "#1F7A4D", "#B42318", "#3D4754"],
  },
  size: {
    body: 12,
    heading: 18,
    title: 20,
    label: 10,
    metric: 22,
    tag: 11,
  },
} as const;

export type TagColor = keyof typeof theme.colors.tag;

export function metricStyle(label: string, value: number): { numFmt: string; color: string } {
  const name = label.toLowerCase();
  const percent = /%|rate|nrr|retention|churn|margin|growth|delta/.test(name);
  if (percent && Math.abs(value) <= 2) {
    return { numFmt: "0.0%", color: value < 0 ? theme.colors.bad : theme.colors.good };
  }
  if (percent) return { numFmt: "0.0", color: value < 0 ? theme.colors.bad : theme.colors.good };
  if (/\$|mrr|arr|revenue|spend|cash|amount|sales|payroll/.test(name)) {
    return { numFmt: '"$"#,##0', color: theme.colors.ink };
  }
  return { numFmt: Number.isInteger(value) ? "#,##0" : "#,##0.0", color: theme.colors.ink };
}
