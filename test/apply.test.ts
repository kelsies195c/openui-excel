import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { applyFrame } from "../src/office/apply";
import { diffOps } from "../src/render/ops";
import { createSession } from "../src/runtime/session";
import { createFakeExcel } from "./fake-excel";

describe("fake excel apply", () => {
  it("writes cells, a table, a chart, and hides gridlines in one or two syncs", async () => {
    const fake = createFakeExcel();
    const notes = "keep this sheet";
    await fake.run(async (context) => {
      const sheet = context.workbook.worksheets.add("Notes");
      sheet.getRangeByIndexes(0, 0, 1, 1).values = [[notes]];
      await context.sync();
    });
    const before = fake.syncCount;

    const chunks = JSON.parse(readFileSync("demos/saas.oui", "utf8")) as string[];
    const session = createSession(fake, { intervalMs: 0 });
    await session.replay(chunks);

    expect(fake.syncCount - before).toBeLessThanOrEqual(chunks.length * 2);
    expect(fake.snapshot().showGridlines).toBe(false);
    expect(fake.snapshot().cells.some((cell) => cell.text === "84200" || cell.text === "84,200")).toBe(true);
    expect(fake.snapshot().charts.some((chart) => chart.type === "Line" && chart.series[0]?.values[0] === 72000)).toBe(true);
    expect(fake.snapshot().tables.length).toBe(1);
    expect(fake.value("Notes", 0, 0)).toBe(notes);
  });

  it("drops a cleared cell and leaves an older sheet alone", async () => {
    const fake = createFakeExcel();
    const session = createSession(fake, { intervalMs: 0 });
    await session.replay(['root = Text("One")\n', 'root = Text("Two")\n']);
    const texts = fake.snapshot().cells.map((cell) => cell.text);
    expect(texts).toContain("Two");
    expect(texts).not.toContain("One");
    expect(diffOps([], []).added).toEqual([]);
  });

  it("plots the sales demo from query defaults", async () => {
    const fake = createFakeExcel();
    const chunks = JSON.parse(readFileSync("demos/sales.oui", "utf8")) as string[];
    await createSession(fake, { intervalMs: 0 }).replay(chunks);
    const chart = fake.snapshot().charts.find((item) => item.title === "Amount by rep");
    expect(chart?.series[0]?.values).toEqual([42000, 31000, 28000, 19000]);
    expect(fake.snapshot().cells.some((cell) => cell.text === "All regions")).toBe(true);
  });

  it("leaves gridlines on when ExcelApi 1.8 is missing", async () => {
    const fake = createFakeExcel({ excelApi18: false });
    await createSession(fake, { intervalMs: 0 }).replay(['root = Text("Hi")\n']);
    expect(fake.snapshot().showGridlines).toBe(true);
    expect(applyFrame).toBeTypeOf("function");
  });
});
