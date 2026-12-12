import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { describeSelection, nextDashboardSheet, writeOrders } from "../src/office/workbook";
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
    await fake.run(async (context) => {
      context.workbook.worksheets.add("Data").getRangeByIndexes(0, 5, 1, 1).values = [["keep"]];
      await context.sync();
    });
    await writeOrders(fake);
    const name = await nextDashboardSheet(fake);
    expect(name).toBe("OpenUI 1");
    expect(fake.active).toBe("OpenUI 1");
    expect(fake.value("Data", 0, 5)).toBe("keep");

    const session = createSession(fake, { sheetName: name, intervalMs: 0, sourceDebounceMs: 0 });
    const chunks = JSON.parse(readFileSync("demos/orders.oui", "utf8")) as string[];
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
    expect(fake.value("Data", 0, 5)).toBe("keep");
  });
});
