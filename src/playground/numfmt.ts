/**
 * Excel number formats, as far as the sheets here use them: General, `#,##0`, `0.00`, `0.0%`,
 * quoted literals such as `"$"#,##0.00` and `0.0"%"`, `@`, and sections split by `;`.
 */

export type Shown = { text: string; color?: string };

interface Pattern {
  prefix: string;
  suffix: string;
  decimals: number;
  optionalDecimals: number;
  minInt: number;
  grouping: boolean;
  percent: boolean;
  hasNumber: boolean;
  color?: string;
}

const COLORS: Record<string, string> = {
  red: "#FF0000",
  blue: "#0000FF",
  green: "#00FF00",
  black: "#000000",
  white: "#FFFFFF",
  magenta: "#FF00FF",
  cyan: "#00FFFF",
  yellow: "#FFFF00",
};

const cache = new Map<string, Pattern[]>();

function split(format: string): string[] {
  const sections: string[] = [];
  let current = "";
  let quoted = false;
  for (let i = 0; i < format.length; i++) {
    const ch = format[i];
    if (ch === '"') quoted = !quoted;
    if (ch === "\\" && !quoted) {
      current += ch + (format[i + 1] ?? "");
      i++;
      continue;
    }
    if (ch === ";" && !quoted) {
      sections.push(current);
      current = "";
      continue;
    }
    current += ch;
  }
  sections.push(current);
  return sections;
}

function compile(section: string): Pattern {
  const pattern: Pattern = {
    prefix: "",
    suffix: "",
    decimals: 0,
    optionalDecimals: 0,
    minInt: 0,
    grouping: false,
    percent: false,
    hasNumber: false,
  };
  let inNumber = false;
  let afterNumber = false;
  let afterPoint = false;
  const literal = (text: string) => {
    if (pattern.hasNumber) pattern.suffix += text;
    else pattern.prefix += text;
  };
  for (let i = 0; i < section.length; i++) {
    const ch = section[i];
    if (ch === '"') {
      const end = section.indexOf('"', i + 1);
      const text = section.slice(i + 1, end === -1 ? undefined : end);
      literal(text);
      i = end === -1 ? section.length : end;
      if (pattern.hasNumber) afterNumber = true;
      continue;
    }
    if (ch === "\\") {
      literal(section[i + 1] ?? "");
      i++;
      continue;
    }
    if (ch === "[") {
      const end = section.indexOf("]", i);
      const tag = section.slice(i + 1, end).toLowerCase();
      if (COLORS[tag]) pattern.color = COLORS[tag];
      i = end === -1 ? section.length : end;
      continue;
    }
    if (ch === "_") {
      // Space as wide as the next character.
      literal(" ");
      i++;
      continue;
    }
    if (ch === "*") {
      i++;
      continue;
    }
    if (ch === "0" || ch === "#" || ch === "?") {
      if (afterNumber) {
        literal(ch);
        continue;
      }
      inNumber = true;
      pattern.hasNumber = true;
      if (afterPoint) {
        if (ch === "0") pattern.decimals += 1;
        else pattern.optionalDecimals += 1;
      } else if (ch === "0") pattern.minInt += 1;
      continue;
    }
    if (ch === "," && inNumber && !afterPoint) {
      pattern.grouping = true;
      continue;
    }
    if (ch === "." && !afterNumber) {
      afterPoint = true;
      inNumber = true;
      pattern.hasNumber = true;
      continue;
    }
    if (ch === "%") {
      pattern.percent = true;
      if (pattern.hasNumber) afterNumber = true;
      literal("%");
      continue;
    }
    if (inNumber) afterNumber = true;
    literal(ch);
  }
  return pattern;
}

function sections(format: string): Pattern[] {
  let found = cache.get(format);
  if (!found) {
    found = split(format).map(compile);
    cache.set(format, found);
  }
  return found;
}

function digits(value: number, pattern: Pattern): string {
  const places = pattern.decimals + pattern.optionalDecimals;
  // Excel rounds half away from zero.
  const factor = Math.pow(10, places);
  const rounded = Math.round(Number((Math.abs(value) * factor).toPrecision(15))) / factor;
  let [whole, fraction = ""] = rounded.toFixed(places).split(".");
  if (pattern.optionalDecimals > 0) {
    let keep = fraction.length;
    while (keep > pattern.decimals && fraction[keep - 1] === "0") keep -= 1;
    fraction = fraction.slice(0, keep);
  }
  if (whole === "0" && pattern.minInt === 0) whole = "";
  whole = whole.padStart(pattern.minInt, "0");
  if (pattern.grouping) whole = whole.replace(/\B(?=(\d{3})+(?!\d))/g, ",");
  const point = places > 0 && (fraction.length > 0 || pattern.optionalDecimals === 0) ? "." : "";
  return `${whole}${point}${fraction}`;
}

/** General: up to 11 significant digits, fewer when the column is narrow. */
export function general(value: number, maxChars = 11): string {
  if (!Number.isFinite(value)) return "#NUM!";
  if (Number.isInteger(value) && String(Math.abs(value)).length <= 11) return String(value);
  const abs = Math.abs(value);
  if (abs !== 0 && (abs >= 1e11 || abs < 1e-9)) return value.toExponential(2).replace("e+", "E+").replace("e-", "E-");
  for (let precision = 10; precision >= 1; precision--) {
    const text = String(Number(value.toPrecision(precision)));
    if (text.length <= Math.max(maxChars, 1) || precision === 1) return text;
  }
  return String(value);
}

/** The text Excel shows for a value in a cell with this format. */
export function formatValue(value: string | number | boolean | null, format: string | null, maxChars = 11): Shown {
  if (value === null || value === "") return { text: "" };
  if (typeof value === "boolean") return { text: value ? "TRUE" : "FALSE" };
  if (typeof value === "string") return { text: value };
  if (!format || format === "General" || format === "@") return { text: general(value, maxChars) };
  const parts = sections(format);
  let pattern = parts[0];
  let number = value;
  let sign = value < 0 ? "-" : "";
  if (value < 0 && parts.length > 1 && parts[1]) {
    pattern = parts[1];
    number = Math.abs(value);
    sign = "";
  } else if (value === 0 && parts.length > 2 && parts[2]) {
    pattern = parts[2];
  }
  if (!pattern.hasNumber) return { text: `${pattern.prefix}${pattern.suffix}`, color: pattern.color };
  const scaled = pattern.percent ? number * 100 : number;
  let body = digits(scaled, pattern);
  // A value that rounds to zero loses its minus sign, as in Excel.
  if (sign && !/[1-9]/.test(body)) sign = "";
  if (body === "") body = "0";
  return { text: `${sign}${pattern.prefix}${body}${pattern.suffix}`, color: pattern.color };
}

/** What the formula bar shows for a value: the number itself, or a percentage when the format is one. */
export function editText(value: string | number | boolean | null, format: string | null): string {
  if (value === null) return "";
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (typeof value === "string") return value;
  if (format && sections(format)[0]?.percent) return `${general(value * 100, 15)}%`;
  return general(value, 15);
}
