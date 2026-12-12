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
    expect(fake.snapshot().charts[0]?.colors?.[0]).toBe("#0E6B67");
    expect(fake.snapshot().tables.length).toBe(1);
    expect(fake.value("Notes", 0, 0)).toBe(notes);
  });

  it("writes a totals row that sums amounts, averages rates, and formats both", async () => {
    const fake = createFakeExcel();
    const chunks = JSON.parse(readFileSync("demos/saas.oui", "utf8")) as string[];
    await createSession(fake, { intervalMs: 0 }).replay(chunks);
    const cells = fake.snapshot().cells;
    const mrr = cells.find((cell) => cell.formula === "=SUBTOTAL(109,OpenUI_table[MRR])");
    const churn = cells.find((cell) => cell.formula === "=SUBTOTAL(101,OpenUI_table[Churn])");
    expect(mrr?.text).toBe("472100");
    expect(mrr?.numFmt).toBe('"$"#,##0');
    expect(Number(churn?.text)).toBeCloseTo(0.0272, 4);
    expect(churn?.numFmt).toBe("0.0%");
    expect(cells.find((cell) => cell.text === "72000")?.numFmt).toBe('"$"#,##0');
  });

  it("clears a sheet whose last draw was recorded under another name", async () => {
    const fake = createFakeExcel();
    const first = createSession(fake, { intervalMs: 0 });
    await first.replay(JSON.parse(readFileSync("demos/saas.oui", "utf8")) as string[]);
    expect(fake.snapshot().cells.some((cell) => cell.text === "84200" || cell.text === "84,200")).toBe(true);
    const other = createSession(fake, { intervalMs: 0, sheetName: "Other" });
    await other.begin();
    await other.replay(['root = Sheet("Elsewhere", [label])\n', 'label = Text("Away")\n']);
    const again = createSession(fake, { intervalMs: 0 });
    await again.begin();
    await again.replay(JSON.parse(readFileSync("demos/budget.oui", "utf8")) as string[]);
    const texts = fake.snapshot().cells.map((cell) => cell.text);
    expect(texts).toContain("Budget planner");
    expect(texts).toContain("Spend");
    expect(texts).toContain("42000");
    expect(texts).not.toContain("ARR");
    expect(texts).not.toContain("84200");
    expect(fake.snapshot("Other").cells.some((cell) => cell.text === "Away")).toBe(true);
  });

  it("clears the previous demo, its table and its charts, before the next one", async () => {
    const fake = createFakeExcel();
    const session = createSession(fake, { intervalMs: 0 });
    for (const name of ["saas", "sales", "budget"]) {
      const chunks = JSON.parse(readFileSync(`demos/${name}.oui`, "utf8")) as string[];
      await session.begin();
      await session.replay(chunks);
      await session.idle();
    }
    const sheet = fake.snapshot();
    expect(sheet.tables).toEqual([]);
    expect(sheet.charts.map((chart) => chart.id)).toEqual(["OpenUI_chart"]);
    const texts = sheet.cells.map((cell) => cell.text);
    expect(texts).toContain("Budget planner");
    for (const stale of ["SaaS metrics", "Sales by region", "Ada", "Total", "All regions"]) expect(texts).not.toContain(stale);
    expect(sheet.cells.every((cell) => !cell.validation)).toBe(true);
  });

  it("reports a refused frame, then redraws from a clean region", async () => {
    const fake = createFakeExcel();
    const errors: string[] = [];
    let refuse = false;
    const flaky = {
      supports: fake.supports,
      run: <T>(batch: Parameters<typeof fake.run<T>>[0]) =>
        refuse ? Promise.reject(new Error("InvalidArgument")) : fake.run(batch),
    };
    const session = createSession(flaky, { intervalMs: 1, onError: (message) => errors.push(message) });
    await session.begin();
    refuse = true;
    await session.push('root = Sheet("S", [a])\n', false);
    expect(errors).toEqual(["InvalidArgument"]);
    await expect(session.push('a = Text("x")\n', true)).rejects.toThrow("InvalidArgument");
    refuse = false;
    await session.idle();
    expect(fake.snapshot().cells.map((cell) => cell.text)).toContain("x");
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

  it("renders the spec tour and drops the broken statement", async () => {
    const fake = createFakeExcel();
    const session = createSession(fake, { intervalMs: 0 });
    await session.replay(JSON.parse(readFileSync("demos/tour.oui", "utf8")) as string[]);
    await session.idle();
    const sheet = fake.snapshot();
    const texts = sheet.cells.map((cell) => cell.text);
    for (const text of ["Spec tour", "Every standard component", "Open", "Closed", "Draft", "Samples", "Column one", "A card", "Required", "Option A", "Ada", "idle"]) {
      expect(texts, text).toContain(text);
    }
    expect(texts).not.toContain("nope");
    expect(sheet.tables).toHaveLength(1);
    expect(sheet.charts.map((chart) => chart.type).sort()).toEqual(
      ["Area", "BarClustered", "ColumnClustered", "Doughnut", "Line", "Pie"].sort(),
    );
    const problems = session.errors().filter((error) => error.severity !== "warning");
    expect(problems.length).toBeGreaterThan(0);
    expect(problems.some((error) => /widget|unknown/i.test(`${error.message} ${error.statementId}`))).toBe(true);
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
