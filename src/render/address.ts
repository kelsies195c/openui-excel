export function quoteSheet(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_]*$/.test(name) ? name : `'${name.replaceAll("'", "''")}'`;
}

/** `Data` + `A1:E41` → `Data!A1:E41`. Names with spaces are quoted. */
export function qualify(sheet: string, localAddress: string): string {
  const local = localAddress.includes("!") ? localAddress.split("!").slice(1).join("!") : localAddress;
  return `${quoteSheet(sheet)}!${local}`;
}

export function toA1(row: number, col: number): string {
  let n = col + 1;
  let letters = "";
  while (n > 0) {
    const mod = (n - 1) % 26;
    letters = String.fromCharCode(65 + mod) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return `${letters}${row + 1}`;
}

export function columnIndex(letters: string): number {
  return letters.split("").reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
}

/** `Sheet1!B3` or `B3:D4` → the top-left cell, plus the rectangle when there is an end. */
export function parseAddress(address: string): { sheet?: string; row: number; col: number; rows: number; cols: number } | null {
  const trimmed = address.replaceAll("$", "").trim();
  const bang = trimmed.split("!");
  const ref = bang.length > 1 ? bang.slice(1).join("!") : bang[0];
  const sheet = bang.length > 1 ? bang[0].replaceAll("'", "") : undefined;
  const [start, end] = ref.split(":");
  const from = parseCell(start ?? "");
  if (!from) return null;
  const to = end ? parseCell(end) : from;
  if (!to) return null;
  return {
    sheet,
    row: Math.min(from.row, to.row),
    col: Math.min(from.col, to.col),
    rows: Math.abs(to.row - from.row) + 1,
    cols: Math.abs(to.col - from.col) + 1,
  };
}

function parseCell(ref: string): { row: number; col: number } | null {
  const match = /^([A-Za-z]+)(\d+)$/.exec(ref.trim());
  if (!match) return null;
  return { col: columnIndex(match[1].toUpperCase()), row: Number(match[2]) - 1 };
}
