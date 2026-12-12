/** Forty orders for the "Your data" demo. The first row of the sheet is the header. */
export const ORDER_HEADERS = ["date", "region", "product", "units", "revenue"] as const;

const REGIONS = ["West", "East", "North", "South"];
const PRODUCTS = ["Desk", "Lamp", "Chair", "Shelf"];
const PRICES = [120, 45, 220, 80];

export function orderRows(): (string | number)[][] {
  const rows: (string | number)[][] = [];
  for (let i = 0; i < 40; i++) {
    const kind = Math.floor(i / 4) % 4;
    const units = 2 + (i % 5);
    const day = String((i % 28) + 1).padStart(2, "0");
    rows.push([`2026-01-${day}`, REGIONS[i % 4], PRODUCTS[kind], units, units * PRICES[kind]]);
  }
  return rows;
}

export function orderMatrix(): (string | number)[][] {
  return [[...ORDER_HEADERS], ...orderRows()];
}

/** A1 address of the sample table, header included. */
export const ORDER_ADDRESS = "Data!A1:E41";
