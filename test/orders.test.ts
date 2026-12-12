import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { orderMatrix } from "../src/runtime/orders";
import { createOwnedSheet } from "../src/office/registry";
import { describeSelection, retarget, writeOrders } from "../src/office/workbook";
import { orderRows } from "../src/runtime/orders";
import { selectionBrief, shapeValues } from "../src/runtime/range-shape";
import { createSession } from "../src/runtime/session";
import { createFakeExcel } from "./fake-excel";

function revenueOf(rows: (string | number)[][]): number {
  return rows.reduce((sum, row) => sum + Number(row[4]), 0);
}

describe("your data", () => {
  it("turns a header row into typed objects and describes a selection", async () => {
    const shaped = shapeValues(
      [
        ["date", "revenue"],
        [45292, 10],
      ],
      [
        ["General", "General"],
        ["yyyy-mm-dd", '"$"#,##0'],
      ],
    );
    expect(shaped.types).toEqual(["date", "number"]);
    expect(shaped.rows[0]?.date).toBe("2024-01-01");
    expect(shaped.rows[0]?.revenue).toBe(10);

    const fake = createFakeExcel();
    expect(await describeSelection(fake)).toBeNull();
    await fake.run(async (context) => {
      const sheet = context.workbook.worksheets.add("Data");
      sheet.getRangeByIndexes(0, 0, 2, 2).values = [
        ["region", "revenue"],
        ["West", 10],
      ];
      await context.sync();
    });
    fake.selectRange("Data", 0, 0, 2, 2);
    const brief = await describeSelection(fake);
    expect(brief?.address).toBe("Data!A1:B2");
    expect(brief?.headers).toEqual(["region", "revenue"]);
    expect(brief?.dataRows).toBe(1);
    expect(selectionBrief(brief!).includes('Query("read_range"')).toBe(true);
  });

  it("draws the orders dashboard on a new sheet and updates it when Data changes", async () => {
    const fake = createFakeExcel();
    const address = await writeOrders(fake);
    expect(address).toBe("Data!A1:E41");
    const sheet = await createOwnedSheet(fake);
    expect(sheet.name).toBe("OpenUI 1");
    expect(fake.active).toBe("OpenUI 1");

    const session = createSession(fake, { sheetId: sheet.id, intervalMs: 0, sourceDebounceMs: 0 });
    const chunks = retarget(JSON.parse(readFileSync("demos/orders.oui", "utf8")) as string[], address);
    await session.replay(chunks);
    await session.idle();

    const total = revenueOf(orderRows());
    const dash = fake.snapshot("OpenUI 1");
    expect(dash.cells.some((cell) => cell.text === String(total))).toBe(true);
    expect(dash.cells.some((cell) => cell.text === "Chair")).toBe(true);
    expect(dash.charts.map((chart) => chart.type)).toEqual(["ColumnClustered"]);
    expect(dash.tables).toHaveLength(1);
    expect(fake.snapshot("Data").charts).toEqual([]);
    expect(session.errors().filter((error) => error.severity !== "warning")).toEqual([]);

    const first = Number(orderRows()[0][4]);
    fake.triggerChanged("Data!E2", first + 1000);
    await new Promise((resolve) => setTimeout(resolve, 30));
    await session.idle();
    expect(fake.snapshot("OpenUI 1").cells.some((cell) => cell.text === String(total + 1000))).toBe(true);
  });

  it("never writes over a Data sheet that holds the user's own data", async () => {
    const fake = createFakeExcel();
    await fake.run(async (context) => {
      context.workbook.worksheets.add("Data").getRangeByIndexes(0, 0, 2, 2).values = [
        ["mine", "keep"],
        ["a", 1],
      ];
      await context.sync();
    });
    const address = await writeOrders(fake);
    expect(address).toBe("'Sample orders 1'!A1:E41");
    expect(fake.value("Data", 0, 0)).toBe("mine");
    expect(fake.value("Data", 1, 1)).toBe(1);
    expect(fake.value("Sample orders 1", 0, 4)).toBe("revenue");
    const chunks = retarget(JSON.parse(readFileSync("demos/orders.oui", "utf8")) as string[], address);
    expect(chunks.join("")).toContain(`address: "'Sample orders 1'!A1:E41"`);
    expect(chunks.join("")).not.toContain("Data!A1:E41");
  });

  it("reuses a Data sheet that already holds the sample, even with dates stored as serials", async () => {
    const fake = createFakeExcel();
    await fake.run(async (context) => {
      const rows = orderMatrix().map((row, index) => (index === 0 ? row : [46022 + index, ...row.slice(1)]));
      context.workbook.worksheets.add("Data").getRangeByIndexes(0, 0, rows.length, rows[0].length).values = rows;
      await context.sync();
    });
    expect(await writeOrders(fake)).toBe("Data!A1:E41");
    expect(fake.sheetNames()).not.toContain("Sample orders 1");
  });

  it("lists every category and per-column stats for the model", async () => {
    const fake = createFakeExcel();
    await writeOrders(fake);
    fake.selectRange("Data", 0, 0, 41, 5);
    const brief = await describeSelection(fake);
    const text = selectionBrief(brief!);
    for (const product of ["Desk", "Lamp", "Chair", "Shelf"]) expect(text).toContain(`"${product}"`);
    expect(text).toContain("revenue (number): min");
    expect(text).toContain("@Distinct(data.rows.");
    expect(text).not.toContain('["Chair", "Desk", "Lamp"]');
  });

  it("ignores a selection on a sheet OpenUI drew", async () => {
    const fake = createFakeExcel();
    const sheet = await createOwnedSheet(fake);
    await fake.run(async (context) => {
      context.workbook.worksheets.getItem(sheet.id).getRangeByIndexes(0, 0, 3, 2).values = [["a", "b"], ["c", 1], ["d", 2]];
      await context.sync();
    });
    fake.selectRange(sheet.name, 0, 0, 3, 2);
    expect(await describeSelection(fake)).toBeNull();
  });
});
