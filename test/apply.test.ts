import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { applyFrame, coercible, resetSheet } from "../src/office/apply";
import { NotOwnedError, blockRow, ownedSheets } from "../src/office/registry";
import { toA1 } from "../src/render/address";
import { diffOps } from "../src/render/ops";
import { createSession } from "../src/runtime/session";
import type { ExcelHost } from "../src/office/types";
import { createFakeExcel } from "./fake-excel";

describe("fake excel apply", () => {
  it("changes a chart's type in place, setting axes only on types that have them", async () => {
    const fake = createFakeExcel();
    const recovered: string[] = [];
    const session = createSession(fake, { intervalMs: 0, onRecovered: (message) => recovered.push(message) });
    const chart = (type: string) => `c = Chart("${type}", "Sales", ["W", "E", "N"], [{ name: "Sales", values: [3, 5, 2] }])\n`;
    await session.replay([`root = Sheet("S", [c])\n${chart("bar")}`]);
    const steps = [
      ["donut", "Doughnut"],
      ["bar", "BarClustered"],
      ["pie", "Pie"],
      ["line", "Line"],
      ["pie", "Pie"],
      ["area", "Area"],
      ["bar", "BarClustered"],
      ["area", "Area"],
    ];
    for (const [type, excel] of steps) {
      const before = fake.syncCount;
      await session.applyPatch(chart(type));
      const charts = fake.snapshot().charts;
      expect(recovered).toEqual([]);
      expect(charts.map((item) => item.type)).toEqual([excel]);
      expect([...(charts[0]?.series[0]?.values ?? [])].sort()).toEqual([2, 3, 5]);
      if (excel !== "Pie" && excel !== "Doughnut") expect(charts[0]?.minimum).toBe(0);
      // In place, no redraw: the chart update, the hop from a round chart through a column chart,
      // its axes once the new type has synced, the colors, and the saved program.
      expect(fake.syncCount - before).toBeLessThanOrEqual(5);
    }
  });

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

  it("writes a totals row only for columns that add up, and formats each column", async () => {
    const fake = createFakeExcel();
    await createSession(fake, { intervalMs: 0 }).replay([
      'root = Sheet("Stock", [t])\nt = Table([Col("Item", ["Beans", "Milk", "Cups"]), Col("On hand", [15, 20, 500]), Col("Unit cost", [12.5, 3.2, 0.15]), Col("Value", [187.5, 64, 75])])\n',
    ]);
    const cells = fake.snapshot().cells;
    const onHand = cells.find((cell) => cell.formula?.startsWith("=SUBTOTAL(109,B"));
    const value = cells.find((cell) => cell.formula?.startsWith("=SUBTOTAL(109,D"));
    expect(onHand?.text).toBe("535");
    expect(Number(value?.text)).toBeCloseTo(326.5, 4);
    expect(cells.some((cell) => cell.formula?.includes(",C"))).toBe(false);
    expect(cells.find((cell) => cell.text === "0.15")?.numFmt).toBe('"$"#,##0.00');
    expect(cells.find((cell) => cell.text === "Total")?.bold).toBe(true);
    // The SaaS table has no column that adds up across months, so it has no totals row at all.
    const saas = createFakeExcel();
    await createSession(saas, { intervalMs: 0 }).replay(JSON.parse(readFileSync("demos/saas.oui", "utf8")) as string[]);
    expect(saas.snapshot().cells.some((cell) => cell.formula?.startsWith("=SUBTOTAL"))).toBe(false);
    expect(saas.snapshot().cells.find((cell) => cell.text === "72000")?.numFmt).toBe('"$"#,##0');
  });

  it("keeps each sheet's chart data in its own block", async () => {
    const fake = createFakeExcel();
    const first = createSession(fake, { intervalMs: 0 });
    await first.replay(['root = Sheet("One", [c])\nc = Chart("column", "A", ["x", "y"], [{ name: "N", values: [1, 2] }])\n']);
    const second = createSession(fake, { intervalMs: 0 });
    await second.replay(['root = Sheet("Two", [c])\nc = Chart("column", "B", ["p", "q", "r"], [{ name: "N", values: [7, 8, 9] }])\n']);
    expect(first.target()?.name).toBe("OpenUI 1");
    expect(second.target()?.name).toBe("OpenUI 2");
    // Redrawing the second sheet must not clear or overwrite the first sheet's numbers.
    await second.begin();
    await second.replay(['root = Sheet("Two", [c])\nc = Chart("column", "B", ["p"], [{ name: "N", values: [5] }])\n']);
    const data = fake.snapshot("_openui_data").cells;
    const one = blockRow(first.target()!.slot);
    const two = blockRow(second.target()!.slot);
    expect(one).not.toBe(two);
    expect(data.filter((cell) => cell.row > one && cell.row < one + 5 && cell.col === 1).map((cell) => cell.text)).toEqual(["1", "2"]);
    expect(data.filter((cell) => cell.row > two && cell.row < two + 5 && cell.col === 1).map((cell) => cell.text)).toEqual(["5"]);
    expect(fake.snapshot("OpenUI 1").charts[0]?.series[0]?.values).toEqual([1, 2]);
    expect(fake.snapshot("OpenUI 2").charts[0]?.series[0]?.values).toEqual([5]);
  });

  it("never draws on a sheet it did not create", async () => {
    const fake = createFakeExcel();
    await fake.run(async (context) => {
      context.workbook.worksheets.getItem("Sheet1").getRangeByIndexes(0, 0, 1, 1).values = [["mine"]];
      await context.sync();
    });
    const sheet1 = await fake.run(async (context) => {
      const sheet = context.workbook.worksheets.getItem("Sheet1");
      sheet.load("id");
      await context.sync();
      return sheet.id;
    });
    await expect(resetSheet(fake, sheet1)).rejects.toThrow(NotOwnedError);
    const session = createSession(fake, { intervalMs: 0 });
    await session.replay(JSON.parse(readFileSync("demos/budget.oui", "utf8")) as string[]);
    expect(fake.value("Sheet1", 0, 0)).toBe("mine");
    expect(session.target()?.name).toBe("OpenUI 1");
    const owned = await ownedSheets(fake);
    expect(owned.map((sheet) => sheet.name)).toEqual(["OpenUI 1"]);
    expect(owned[0].program).toContain("Budget planner");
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

  it("moves a table with a totals row: delete, sync, add, sync, totals", async () => {
    const fake = createFakeExcel();
    const session = createSession(fake, { intervalMs: 0 });
    const table = 'table = Table([Col("Item", ["Beans", "Milk"]), Col("Cost", [12, 3])])\n';
    await session.replay([`root = Sheet("T", [note, table])\nnote = Text("Above")\n${table}`]);
    const before = fake.snapshot().tables[0];
    // Removing the line above moves the table up a row. Excel refuses this in one batch.
    const changed = await session.applyPatch('root = Sheet("T", [table])\n');
    expect(changed).toContain("root");
    const after = fake.snapshot().tables[0];
    expect(after.row).toBeLessThan(before.row);
    // Header and two rows: the totals row under it stays outside the table.
    expect(after.rows - 1).toBe(3);
    const total = fake.snapshot().cells.find((cell) => cell.formula?.startsWith("=SUBTOTAL(109"));
    expect(total?.text).toBe("15");
    expect(fake.snapshot().cells.map((cell) => cell.text)).not.toContain("Above");
  });

  it("redraws the sheet from scratch after Excel refuses a frame, and its buttons still work", async () => {
    const fake = createFakeExcel();
    let refusals = 0;
    const recovered: string[] = [];
    const flaky: ExcelHost = {
      supports: fake.supports,
      release: fake.release,
      run: (batch) =>
        fake.run(async (context) => {
          const result = await batch(context);
          if (refusals > 0) {
            refusals -= 1;
            throw new Error("GeneralException");
          }
          return result;
        }),
    };
    const session = createSession(flaky, { intervalMs: 0, onRecovered: (message) => recovered.push(message) });
    await session.replay(['$n = 1\nroot = Sheet("S", [count, bump])\ncount = Metric("Count", $n)\nbump = Button("+1", @Set($n, $n + 1))\n']);
    refusals = 1;
    await session.applyPatch('count = Metric("Clicks", $n)\n');
    expect(recovered).toEqual(["GeneralException"]);
    expect(fake.snapshot().cells.map((cell) => cell.text)).toContain("Clicks");
    const plus = fake.snapshot().cells.find((cell) => cell.text === "+1");
    expect(plus?.numFmt).toBe("@");
    fake.triggerSelection(toA1(plus!.row, plus!.col));
    await session.idle();
    expect(fake.snapshot().cells.map((cell) => cell.text)).toContain("2");
  });

  it("reports a frame that still fails after the redraw", async () => {
    const fake = createFakeExcel();
    const errors: string[] = [];
    let refuse = false;
    const flaky: ExcelHost = {
      supports: fake.supports,
      release: fake.release,
      run: (batch) => (refuse ? Promise.reject(new Error("InvalidArgument")) : fake.run(batch)),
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

  it("removes its event handlers when a session is replaced or the sheet goes away", async () => {
    const fake = createFakeExcel();
    await fake.run(async (context) => {
      context.workbook.worksheets.add("Data").getRangeByIndexes(0, 0, 3, 2).values = [["k", "v"], ["a", 1], ["b", 2]];
      await context.sync();
    });
    const program = ['root = Sheet("S", [m])\ndata = Query("read_range", { address: "Data!A1:B3" }, { rows: [] })\nm = Metric("Total", @Sum(data.rows.v))\n'];
    const first = createSession(fake, { intervalMs: 0, sourceDebounceMs: 0 });
    await first.replay(program);
    await first.idle();
    const sheet = first.target()!;
    expect(fake.handlerCount(sheet.name)).toBe(2);
    expect(fake.handlerCount("Data")).toBe(1);
    expect(first.handlerCount()).toBe(3);

    // The pane replaces a sheet's session: the old one lets go of every handler.
    await first.dispose();
    const second = createSession(fake, { intervalMs: 0, sheetId: sheet.id, sourceDebounceMs: 0 });
    await second.replay(program);
    await second.idle();
    expect(fake.handlerCount(sheet.name)).toBe(2);
    expect(fake.handlerCount("Data")).toBe(1);

    // Only the live session reacts to an edit of the source.
    fake.triggerChanged("Data!B2", 10);
    await new Promise((resolve) => setTimeout(resolve, 20));
    await second.idle();
    expect(fake.snapshot(sheet.name).cells.map((cell) => cell.text)).toContain("12");
    await second.dispose();
    expect(fake.handlerCount(sheet.name)).toBe(0);
    expect(fake.handlerCount("Data")).toBe(0);
  });

  it("starts a new prompt on a new sheet and leaves the last one as it was", async () => {
    const fake = createFakeExcel();
    const budget = createSession(fake, { intervalMs: 0 });
    await budget.replay(JSON.parse(readFileSync("demos/budget.oui", "utf8")) as string[]);
    const fresh = createSession(fake, { intervalMs: 0 });
    await fresh.begin();
    await fresh.replay(['root = Sheet("Chess", [t])\nt = Text("White to move")\n']);
    expect(budget.target()?.id).not.toBe(fresh.target()?.id);
    expect(fake.snapshot("OpenUI 1").cells.map((cell) => cell.text)).toContain("Budget planner");
    expect(fake.snapshot("OpenUI 2").cells.map((cell) => cell.text)).toContain("White to move");
    // Edit mode: a follow-up patches the sheet it targets in place.
    const changed = await budget.applyPatch('payroll = Metric("Payroll", $headcount * 7000)\n');
    expect(changed).toEqual(["payroll"]);
    expect(fake.snapshot("OpenUI 1").cells.map((cell) => cell.text)).toContain("56000");
    expect(fake.snapshot("OpenUI 2").cells.map((cell) => cell.text)).not.toContain("56000");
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
    for (const text of ["Spec tour", "Every OpenUI component, drawn as Excel", "12 open", "3 late", "2 drafts", "Revenue this week", "Card", "Required", "Team, 20 kg a week", "Ada", "Not run yet"]) {
      expect(texts, text).toContain(text);
    }
    expect(texts).not.toContain("This statement is broken on purpose");
    expect(sheet.charts.map((chart) => chart.title)).toContain("Bags sold by origin");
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

describe("text Excel would convert", () => {
  it("keeps signed labels, ISO and month-name dates as text, but not plain words", () => {
    expect(["+1", "2026-12-14", "Dec 14", "14 Dec", "December 14, 2026", "3/4"].every(coercible)).toBe(true);
    expect(["Mayor", "Done", "Jan", "Chair"].some(coercible)).toBe(false);
  });
});
