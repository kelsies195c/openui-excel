import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { evaluateFormula, type CalcBook } from "../src/office/calc";
import { createFakeExcel, readTyped, type WorkbookEvent } from "../src/office/fake-excel";
import { createOwnedSheet } from "../src/office/registry";
import { describeSelection, retarget, writeOrders } from "../src/office/workbook";
import { axisScale } from "../src/playground/charts";
import { editText, formatValue } from "../src/playground/numfmt";
import type { CellSnapshot } from "../src/render/snapshot";
import { createSession } from "../src/runtime/session";

/** The browser playground drives the add-in's session through these workbook calls. */

function cell(cells: CellSnapshot[], test: (item: CellSnapshot) => boolean): CellSnapshot {
  const found = cells.find(test);
  if (!found) throw new Error("missing cell");
  return found;
}

const LOAN = [
  "$amount = 250000\n$rate = 6.5\n$years = 30\n",
  'root = Sheet("Loan", [inputs, monthly])\n',
  'inputs = Stack([a, r, y], "row")\n',
  'a = Input("amount", "Loan amount", $amount)\n',
  'r = Input("rate", "Annual rate %", $rate)\n',
  'y = Input("years", "Years", $years)\n',
  'monthly = Metric("Monthly payment", @Pmt($rate / 100 / 12, $years * 12, $amount))\n',
];

function book(cells: Record<string, Record<string, string | number | boolean | null>>): CalcBook {
  return {
    sheet(name) {
      const sheet = cells[name];
      if (!sheet) return null;
      return {
        value(row, col) {
          const letter = String.fromCharCode(65 + col);
          return sheet[`${letter}${row + 1}`] ?? null;
        },
      };
    },
  };
}

describe("formula evaluation in the in-memory workbook", () => {
  const values = book({
    Sheet1: { A1: 250000, B1: 6.5, C1: 30, A2: 2, A3: 3, A4: "x", A5: 0 },
    "OpenUI 1": { E4: 42000, I4: 504000 },
  });

  it("computes PMT, arithmetic and sheet-qualified references as Excel does", () => {
    expect(evaluateFormula("=PMT(((B1/100)/12),(C1*12),-(A1))", values, "Sheet1")).toBeCloseTo(1580.17, 2);
    expect(evaluateFormula("=PMT(((B1/100)/12),(15*12),-(A1))", values, "Sheet1")).toBeCloseTo(2177.77, 2);
    expect(evaluateFormula("=('OpenUI 1'!I4-('OpenUI 1'!E4*2))", values, "Sheet1")).toBe(420000);
    expect(evaluateFormula("=1+2*3^2", values, "Sheet1")).toBe(19);
    expect(evaluateFormula("=-2^2", values, "Sheet1")).toBe(4);
  });

  it("covers the totals row and the transpiler's functions", () => {
    expect(evaluateFormula("=SUBTOTAL(109,A2:A5)", values, "Sheet1")).toBe(5);
    expect(evaluateFormula("=SUBTOTAL(101,A2:A3)", values, "Sheet1")).toBe(2.5);
    expect(evaluateFormula('=IF((A2>A3),"up","down")', values, "Sheet1")).toBe("down");
    expect(evaluateFormula("=ROUND(2.345,2)", values, "Sheet1")).toBe(2.35);
    expect(evaluateFormula("=MOD(-3,2)", values, "Sheet1")).toBe(1);
    expect(evaluateFormula("=AND((A2<A3),NOT(FALSE))", values, "Sheet1")).toBe(true);
  });

  it("returns Excel's error values, and nothing for what it does not cover", () => {
    expect(evaluateFormula("=(A2/A5)", values, "Sheet1")).toBe("#DIV/0!");
    expect(evaluateFormula("=(A4*2)", values, "Sheet1")).toBe("#VALUE!");
    expect(evaluateFormula("=(Missing!A1+1)", values, "Sheet1")).toBe("#REF!");
    expect(evaluateFormula("=SUBTOTAL(109,Table1[Amount])", values, "Sheet1")).toBeUndefined();
    expect(evaluateFormula("=VLOOKUP(1,A1:B2,2)", values, "Sheet1")).toBeUndefined();
  });

  it("feeds a chart from formula cells, and the chart follows a recalculation", async () => {
    const fake = createFakeExcel();
    const session = createSession(fake, { intervalMs: 0 });
    await session.replay(JSON.parse(readFileSync("demos/budget.oui", "utf8")) as string[]);
    await session.idle();
    expect(fake.snapshot().charts[0].series[0].values).toEqual([504000, 462000, 420000, 378000, 336000, 294000]);
    // Excel recalculates the chart block before the add-in redraws anything.
    await session.dispose();
    const spend = cell(fake.snapshot().cells, (item) => item.text === "42000");
    fake.edit(fake.active, spend.row, spend.col, "50000");
    expect(fake.snapshot().charts[0].series[0].values).toEqual([504000, 454000, 404000, 354000, 304000, 254000]);
    expect(fake.snapshot().charts[0].series[0].format).toBe('"$"#,##0');
  });
});

describe("a person's input in the playground", () => {
  it("reads typed text the way Excel does", () => {
    expect(readTyped("15")).toEqual({ value: 15, formula: null });
    expect(readTyped("1,250.5")).toEqual({ value: 1250.5, formula: null });
    expect(readTyped("6.5%")).toEqual({ value: 0.065, formula: null, numFmt: "0%" });
    expect(readTyped("$1,200")).toMatchObject({ value: 1200 });
    expect(readTyped("TRUE")).toEqual({ value: true, formula: null });
    expect(readTyped("=A1*2")).toEqual({ value: null, formula: "=A1*2" });
    expect(readTyped("West")).toEqual({ value: "West", formula: null });
    expect(readTyped("")).toEqual({ value: null, formula: null });
  });

  it("recalculates the loan payment when Years is typed over, through onChanged", async () => {
    const fake = createFakeExcel();
    const session = createSession(fake, { intervalMs: 0 });
    await session.replay(LOAN);
    await session.idle();
    const years = cell(fake.snapshot().cells, (item) => item.value === 30);
    const payment = cell(fake.snapshot().cells, (item) => !!item.formula?.startsWith("=PMT("));
    expect(formatValue(payment.value ?? null, payment.numFmt)).toEqual({ text: "$1,580.17" });

    fake.edit(fake.active, years.row, years.col, "15");
    // Like Excel, the formula cell moves at once, before the add-in hears about the edit.
    expect(fake.value(fake.active, payment.row, payment.col)).toBeCloseTo(2177.77, 2);
    await session.idle();
    const after = cell(fake.snapshot().cells, (item) => item.row === payment.row && item.col === payment.col);
    expect(after.formula).toBe(payment.formula);
    expect(formatValue(after.value ?? null, after.numFmt).text).toBe("$2,177.77");
    expect(session.program()).toContain("$years = 30");
  });

  it("picks a dropdown entry by its label and filters the table and its total", async () => {
    const fake = createFakeExcel();
    const session = createSession(fake, { intervalMs: 0 });
    await session.replay(JSON.parse(readFileSync("demos/sales.oui", "utf8")) as string[]);
    await session.idle();
    const filter = cell(fake.snapshot().cells, (item) => !!item.validation);
    expect(filter.validation).toContain("West");
    fake.edit(fake.active, filter.row, filter.col, "West");
    await session.idle();
    const total = cell(fake.snapshot().cells, (item) => !!item.formula?.startsWith("=SUBTOTAL(109"));
    expect(total.value).toBe(73000);
    expect(fake.snapshot().charts.map((chart) => chart.labels)).toEqual([["Ada", "Ben"], ["West"]]);
  });

  it("runs a button from a click and moves the selection back to A1", async () => {
    const fake = createFakeExcel();
    const session = createSession(fake, { intervalMs: 0 });
    await session.replay(['$n = 1\nroot = Sheet("S", [count, bump])\ncount = Metric("Count", $n)\nbump = Button("Add one", @Set($n, $n + 1))\n']);
    await session.idle();
    const bump = cell(fake.snapshot().cells, (item) => item.text === "Add one");
    const events: WorkbookEvent[] = [];
    fake.on((event) => events.push(event));
    fake.select(fake.active, bump.row, bump.col, 1, bump.mergeCols);
    await session.idle();
    await Promise.resolve();
    expect(fake.snapshot().cells.some((item) => item.value === 2)).toBe(true);
    expect(fake.selectionOf(fake.active)).toEqual({ row: 0, col: 0, rows: 1, cols: 1 });
    expect(events.filter((event) => event.type === "selection").length).toBeGreaterThanOrEqual(2);
  });

  it("reads a dragged range on the sample Data sheet, and a Data edit moves the dashboard", async () => {
    const fake = createFakeExcel();
    const address = await writeOrders(fake);
    fake.select("Data", 0, 0, 41, 5);
    expect(fake.active).toBe("Data");
    const brief = await describeSelection(fake);
    expect(brief?.address).toBe("Data!A1:E41");
    expect(brief?.dataRows).toBe(40);

    const session = createSession(fake, { intervalMs: 0, sourceDebounceMs: 0 });
    await session.replay(retarget(JSON.parse(readFileSync("demos/orders.oui", "utf8")) as string[], address));
    await session.idle();
    const revenue = () => fake.snapshot(session.target()!.name).cells.find((item) => item.text === "Revenue");
    const value = () => {
      const label = revenue()!;
      return fake.value(session.target()!.name, label.row + 1, label.col);
    };
    expect(value()).toBe(17455);
    fake.edit("Data", 1, 4, "1240");
    await new Promise((resolve) => setTimeout(resolve, 20));
    await session.idle();
    expect(value()).toBe(18455);
  });

  it("raises activated and deleted events for the pane", async () => {
    const fake = createFakeExcel();
    const events: WorkbookEvent[] = [];
    fake.on((event) => events.push(event));
    const sheet = await createOwnedSheet(fake);
    fake.deleteSheet(sheet.name);
    await Promise.resolve();
    expect(events).toContainEqual({ type: "activated", sheet: sheet.name });
    expect(events).toContainEqual({ type: "deleted", id: sheet.id, sheet: sheet.name });
    expect(fake.sheetList().find((item) => item.name === "_openui_data")?.visible).toBe(false);
  });
});

describe("what the playground grid shows", () => {
  it("formats numbers with the sheet's number formats", () => {
    expect(formatValue(1580.170058, '"$"#,##0.00').text).toBe("$1,580.17");
    expect(formatValue(1010400, '"$"#,##0').text).toBe("$1,010,400");
    expect(formatValue(0.024, "0.0%").text).toBe("2.4%");
    expect(formatValue(6.5, '0.0"%"').text).toBe("6.5%");
    expect(formatValue(-42, "#,##0").text).toBe("-42");
    expect(formatValue(10.08, "#,##0.0").text).toBe("10.1");
    expect(formatValue(1 / 3, null).text).toBe("0.333333333");
    expect(editText(0.065, "0%")).toBe("6.5%");
  });

  it("scales a value axis the way Excel's automatic axis does", () => {
    expect(axisScale([4715, 4485, 4080, 4175], 0, 5)).toEqual({ min: 0, max: 5000, step: 1000 });
    expect(axisScale([250000, 0], 0, 5)).toMatchObject({ min: 0, max: 300000 });
  });
});
