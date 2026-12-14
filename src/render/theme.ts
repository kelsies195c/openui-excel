/** One theme for the sheet. Excel colors are hex, no alpha. */
export const theme = {
  cols: 12,
  colWidth: 60, // points (Office.js columnWidth unit); 60pt = 80px
  /** A table column never grows past this, in points. */
  maxColWidth: 200,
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
    /** Callouts, tags and badges by variant, as fill and ink. */
    tone: {
      neutral: { fill: "#E7ECF1", ink: "#3D4754" },
      info: { fill: "#E6EEF8", ink: "#2B5AA0" },
      success: { fill: "#E5F4EC", ink: "#1F7A4D" },
      warning: { fill: "#FDF3DC", ink: "#8A5A00" },
      danger: { fill: "#FDECEC", ink: "#B42318" },
    },
    /** Chart series, in order. The first is the accent, so a one-series chart is not Excel blue. Eight distinct hues. */
    series: ["#0E6B67", "#C4A35A", "#3B6FB6", "#B4532A", "#6B4FA0", "#2E8B57", "#C2417A", "#5E6A78"],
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
export type Tone = keyof typeof theme.colors.tone;

/** "error" and "destructive" read as danger, anything unknown as neutral. */
export function toneOf(variant: unknown): Tone {
  const key = String(variant ?? "").toLowerCase();
  if (key === "error" || key === "destructive") return "danger";
  return key in theme.colors.tone ? (key as Tone) : "neutral";
}

/** A rate or a share: shown with a % sign. */
export function isPercentLabel(label: string): boolean {
  // "In progress" and "Completed" are statuses: their numbers are counts.
  if (/in progress|completed\b|not started|done\b/i.test(label) && !/%|percent|rate/i.test(label)) return false;
  return /%|percent|\bpct\b|rate\b|ratio|share|margin|growth|churn|retention|\bnrr\b|conversion|progress|completion|yield|utili[sz]ation|occupancy/i.test(label);
}

/** Money: shown with a $ sign. */
export function isMoneyLabel(label: string): boolean {
  if (/rate|%|percent|count|units?\b|qty|quantity|pages|hours|items|orders|headcount|people|months|years|days|tasks|books|steps|stock|on hand|number|\bnum\b|#|deals\b|customers|users|accounts/i.test(label) && !/\$|cost|price|revenue|amount|payment|value/i.test(label)) return false;
  return /\$|€|£|\bmrr\b|\barr\b|revenue|spend|cash|amount|sales|payroll|price|cost|budget|salary|income|expense|balance|payment|paid|profit|fee|value|interest|loan|principal|debt|savings|rent|bill|wage|burn|deal|pipeline|valuation|ltv|cac|arpu|remaining|left over|leftover|surplus|deficit|income/i.test(label);
}

/** A number that is better when it goes down: a rise is not good news. */
export function isWorseWhenUp(label: string): boolean {
  return /churn|cost|expense|spend|burn|debt|loss|interest|overdue|late|defect|bug|risk|delay|refund|complaint|error|downtime|tax|fee/i.test(label);
}

/** A number that is good news when it goes up. */
function isBetterWhenUp(label: string): boolean {
  return /growth|retention|\bnrr\b|margin|conversion|progress|completion|profit|revenue|sales|savings|score|rating|done/i.test(label);
}

/**
 * Number format and color for a labelled number. `0.024` labelled "Churn" is 2.4%, `6.5` labelled
 * "Annual rate %" is 6.5%, a payment of 1580.17 keeps its cents. Green only when up is good.
 */
export function metricStyle(label: string, value: number): { numFmt: string; color: string } {
  const color = valueColor(label, value);
  if (isPercentLabel(label)) {
    if (Math.abs(value) <= 1.5) return { numFmt: "0.0%", color };
    return { numFmt: '0.0"%"', color };
  }
  if (isMoneyLabel(label)) {
    const cents = !Number.isInteger(value) && Math.abs(value) < 100000;
    return { numFmt: cents ? '"$"#,##0.00' : '"$"#,##0', color };
  }
  if (Number.isInteger(value)) return { numFmt: "#,##0", color };
  return { numFmt: Math.abs(value) < 10 ? "#,##0.00" : "#,##0.0", color };
}

export function valueColor(label: string, value: number): string {
  if (value < 0 && !isWorseWhenUp(label)) return theme.colors.bad;
  if (isPercentLabel(label) && isBetterWhenUp(label) && value > 0) return theme.colors.good;
  return theme.colors.ink;
}

/** Color of a change: a fall in churn or cost is good news. */
export function deltaColor(label: string, delta: number): string {
  if (delta === 0) return theme.colors.label;
  const good = isWorseWhenUp(label) ? delta < 0 : delta > 0;
  return good ? theme.colors.good : theme.colors.bad;
}

/** "LoanAmount", "loan_amount" and "loanAmount" all read "Loan amount". Text with spaces is kept. */
export function humanize(name: string): string {
  const trimmed = name.trim();
  if (!trimmed || /\s/.test(trimmed)) return trimmed;
  const spaced = trimmed
    .replace(/[_-]+/g, " ")
    .replace(/([a-z0-9])([A-Z])/g, "$1 $2")
    .replace(/([A-Z]+)([A-Z][a-z])/g, "$1 $2")
    .trim();
  const words = spaced.split(" ").map((word, index) => (index > 0 && /^[A-Z][a-z]+$/.test(word) ? word.toLowerCase() : word));
  const joined = words.join(" ");
  return joined.charAt(0).toUpperCase() + joined.slice(1);
}
