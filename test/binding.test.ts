import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { toA1 } from "../src/render/address";
import type { CellSnapshot } from "../src/render/snapshot";
import { PARK, createSession } from "../src/runtime/session";
import { readRange } from "../src/runtime/tools";
import { writeOrders } from "../src/office/workbook";
import { orderRows } from "../src/runtime/orders";
import { createFakeExcel } from "./fake-excel";

function cell(cells: CellSnapshot[], text: string): CellSnapshot {
  const found = cells.find((item) => item.text === text);
  if (!found) throw new Error(`missing cell ${text}`);
  return found;
}

describe("bindings, buttons, and tools", () => {
  it("writes a live formula for runway and updates it when spend changes", async () => {
    const fake = createFakeExcel();
    const session = createSession(fake, { intervalMs: 0 });
    const chunks = JSON.parse(readFileSync("demos/budget.oui", "utf8")) as string[];
    await session.replay(chunks);

    const spend = cell(fake.snapshot().cells, "42000");
    const runway = cell(fake.snapshot().cells, "12");
    expect(runway.formula).toContain(toA1(spend.row, spend.col));
    expect(fake.snapshot("_openui_data").cells.some((item) => item.formula?.includes("'OpenUI 1'!"))).toBe(true);

    fake.triggerChanged(toA1(spend.row, spend.col), 50000);
    await session.idle();
    expect(fake.snapshot().cells.some((item) => item.text === "10.08")).toBe(true);
    expect(fake.value("Notes", 0, 0)).toBeUndefined();
  });

  it("refetches the SaaS metrics when the period changes", async () => {
    const fake = createFakeExcel();
    const session = createSession(fake, { intervalMs: 0 });
    await session.replay(JSON.parse(readFileSync("demos/saas.oui", "utf8")) as string[]);
    await session.idle();
    expect(fake.snapshot().cells.some((item) => item.text === "84200")).toBe(true);
    const period = cell(fake.snapshot().cells, "Last 30 days");
    fake.triggerChanged(toA1(period.row, period.col), "Last 90 days");
    await session.idle();
    const texts = fake.snapshot().cells.map((item) => item.text);
    expect(texts).toContain("75780");
    expect(texts).toContain(String(75780 * 12));
    expect(fake.snapshot().charts[0]?.series[0]?.values.at(-1)).toBe(75780);
  });

  it("patches the budget chart in place and keeps an edited input", async () => {
    const fake = createFakeExcel();
    const session = createSession(fake, { intervalMs: 0 });
    await session.replay(JSON.parse(readFileSync("demos/budget.oui", "utf8")) as string[]);
    const head = cell(fake.snapshot().cells, "Headcount");
    const reset = cell(fake.snapshot().cells, "Reset inputs");
    const spend = cell(fake.snapshot().cells, "42000");
    fake.triggerChanged(toA1(spend.row, spend.col), 60000);
    await session.idle();
    const changed = await session.applyPatch(readFileSync("demos/budget-edit.oui", "utf8"));
    expect(changed).toEqual(["root", "chart", "burn", "bump", "saved", "save", "savedNote"]);
    const after = fake.snapshot();
    expect(cell(after.cells, "Headcount")).toMatchObject({ row: head.row, col: head.col });
    expect(cell(after.cells, "Reset inputs")).toMatchObject({ row: reset.row, col: reset.col });
    expect(after.cells.some((item) => item.text === "60000")).toBe(true);
    expect(after.cells.some((item) => item.text === "Monthly burn")).toBe(true);
    expect(after.charts.map((chart) => chart.type)).toEqual(["BarClustered"]);
    expect(session.program()).toContain('Chart("bar"');
  });

  it("sets a value and runs a mutation from cell buttons", async () => {
    const fake = createFakeExcel();
    const session = createSession(fake, { intervalMs: 0 });
    await session.replay([
      '$headcount = 8\nroot = Sheet("S", [count, bump, save, note])\ncount = Metric("Headcount", $headcount)\nbump = Button("Add one", @Set($headcount, $headcount + 1))\nsaved = Mutation("save_budget", { headcount: $headcount })\nsave = Button("Save", @Run(saved))\nnote = Text(saved.status)\n',
    ]);
    const add = cell(fake.snapshot().cells, "Add one");
    fake.triggerSelection(toA1(add.row, add.col));
    await session.idle();
    expect(fake.snapshot().cells.some((item) => item.text === "9")).toBe(true);
    const save = cell(fake.snapshot().cells, "Save");
    fake.triggerSelection(toA1(save.row, save.col));
    await session.idle();
    expect(fake.snapshot().cells.some((item) => item.text === "Done ✓")).toBe(true);
  });

  it("resets the budget inputs from the Reset button", async () => {
    const fake = createFakeExcel();
    const session = createSession(fake, { intervalMs: 0 });
    await session.replay(JSON.parse(readFileSync("demos/budget.oui", "utf8")) as string[]);
    const spend = cell(fake.snapshot().cells, "42000");
    fake.triggerChanged(toA1(spend.row, spend.col), 60000);
    await session.idle();
    expect(fake.snapshot().cells.some((item) => item.text === "60000")).toBe(true);
    const reset = cell(fake.snapshot().cells, "Reset inputs");
    fake.triggerSelection(toA1(reset.row, reset.col));
    await session.idle();
    expect(fake.snapshot().cells.some((item) => item.text === "42000")).toBe(true);
    expect(fake.selection).toBe(PARK);
  });

  it("runs a button action from the selection and then leaves the cell", async () => {
    const fake = createFakeExcel();
    const session = createSession(fake, { intervalMs: 0 });
    await session.replay([
      '$flag = 0\nroot = Sheet("S", [go, flag])\ngo = Button("Go", @Set($flag, 1))\nflag = Metric("Flag", $flag)\n',
    ]);
    const go = cell(fake.snapshot().cells, "Go");
    fake.triggerSelection(toA1(go.row, go.col));
    await session.idle();
    expect(cell(fake.snapshot().cells, "1").text).toBe("1");
    expect(fake.selection).toBe(PARK);

    const opened: string[] = [];
    const other = createFakeExcel();
    const listening = createSession(other, {
      intervalMs: 0,
      onAction: (event) => {
        if (event.type === "open_url") opened.push(String(event.params.url));
      },
    });
    await listening.replay(['root = Sheet("S", [go])\ngo = Button("Open", @OpenUrl("https://example.com"))\n']);
    const open = cell(other.snapshot().cells, "Open");
    other.triggerSelection(toA1(open.row, open.col));
    await listening.idle();
    expect(opened).toEqual(["https://example.com"]);
  });

  it("filters the sales table when the select changes and reads a workbook range", async () => {
    const fake = createFakeExcel();
    await fake.run(async (context) => {
      const notes = context.workbook.worksheets.add("Notes");
      notes.getRangeByIndexes(0, 0, 1, 1).values = [["kept"]];
      await context.sync();
    });
    const session = createSession(fake, { intervalMs: 0 });
    const chunks = JSON.parse(readFileSync("demos/sales.oui", "utf8")) as string[];
    await session.replay(chunks);
    await session.idle();
    const region = cell(fake.snapshot().cells, "All regions");
    fake.triggerChanged(toA1(region.row, region.col), "West");
    await session.idle();
    const texts = fake.snapshot().cells.map((item) => item.text);
    expect(texts).toContain("Ada");
    expect(texts).toContain("42000");
    expect(texts).not.toContain("Cio");
    expect(fake.value("Notes", 0, 0)).toBe("kept");

    expect(await readRange(fake, "Notes!A1")).toEqual({
      address: "Notes!A1",
      values: [["kept"]],
      headers: ["kept"],
      types: ["string"],
      rows: [],
    });

    const queried = createSession(fake, { intervalMs: 0 });
    await queried.replay([
      'root = Sheet("R", [label])\n',
      'data = Query("read_range", { address: "Notes!A1" }, { address: "pending", values: [] })\n',
      "label = Text(data.address)\n",
    ]);
    await queried.idle();
    expect(fake.snapshot().cells.some((item) => item.text === "Notes!A1")).toBe(true);
  });

  it("reconnects a reloaded pane to a drawn sheet without drawing it again", async () => {
    const fake = createFakeExcel();
    const first = createSession(fake, { intervalMs: 0 });
    const program = (JSON.parse(readFileSync("demos/budget.oui", "utf8")) as string[]).join("");
    await first.replay([program]);
    const spend = cell(fake.snapshot().cells, "42000");
    fake.triggerChanged(toA1(spend.row, spend.col), 50000);
    await first.idle();
    const sheet = first.target()!;
    // The pane reloads: the old session is gone, the sheet and its saved program stay.
    await first.dispose();
    const writes = fake.syncCount;
    const again = createSession(fake, { intervalMs: 0, sheetId: sheet.id });
    await again.attach(program);
    await again.idle();
    expect(fake.syncCount - writes).toBeLessThan(8);
    expect(fake.snapshot().cells.some((item) => item.text === "50000")).toBe(true);
    expect(fake.handlerCount(sheet.name)).toBe(2);
    // The typed value was read back, so the next edit computes from it.
    const head = cell(fake.snapshot().cells, "8");
    fake.triggerChanged(toA1(head.row, head.col), 10);
    await again.idle();
    expect(fake.snapshot().cells.some((item) => item.text === "65000")).toBe(true);
  });
});

describe("inline controls", () => {
  const dashboard = [
    'root = Sheet("Sales", [filters, kpis, table])\n',
    'data = Query("read_range", { address: "Data!A1:E41" }, { rows: [] })\n',
    '$region = "All"\n$product = "All"\n',
    'filters = Stack([Select("Region", [SelectItem("All", "All regions"), SelectItem("West", "West"), SelectItem("East", "East"), SelectItem("North", "North"), SelectItem("South", "South")], $region), Select("Product", [SelectItem("All", "All products"), SelectItem("Desk", "Desk"), SelectItem("Chair", "Chair"), SelectItem("Lamp", "Lamp"), SelectItem("Shelf", "Shelf")], $product)], "row")\n',
    'byRegion = $region == "All" ? data.rows : @Filter(data.rows, "region", "==", $region)\n',
    'shown = $product == "All" ? byRegion : @Filter(byRegion, "product", "==", $product)\n',
    'kpis = Stack([Metric("Revenue", @Sum(shown.revenue)), Metric("Orders", @Count(shown))], "row")\n',
    'table = Table([Col("Region", shown.region), Col("Product", shown.product), Col("Revenue", shown.revenue)])\n',
  ];

  async function drawDashboard() {
    const fake = createFakeExcel();
    await writeOrders(fake);
    const session = createSession(fake, { intervalMs: 0, sourceDebounceMs: 0 });
    await session.replay(dashboard);
    await session.idle();
    return { fake, session };
  }

  function expected(region: string, product = "All") {
    const rows = orderRows().filter((row) => (region === "All" || row[1] === region) && (product === "All" || row[2] === product));
    return { revenue: rows.reduce((sum, row) => sum + Number(row[4]), 0), orders: rows.length };
  }

  function metric(fake: ReturnType<typeof createFakeExcel>, label: string): string {
    const head = cell(fake.snapshot().cells, label);
    return fake.snapshot().cells.find((item) => item.row === head.row + 1 && item.col === head.col)?.text ?? "";
  }

  it("filters the metrics and the table from a Select written inside a Stack", async () => {
    const { fake, session } = await drawDashboard();
    const all = expected("All");
    expect(metric(fake, "Revenue")).toBe(String(all.revenue));

    const region = cell(fake.snapshot().cells, "All regions");
    fake.triggerChanged(toA1(region.row, region.col), "West");
    await session.idle();
    const west = expected("West");
    expect(west.orders).toBeLessThan(all.orders);
    expect(metric(fake, "Revenue")).toBe(String(west.revenue));
    expect(metric(fake, "Orders")).toBe(String(west.orders));
    expect(fake.snapshot().tables[0]?.rows).toBe(1 + west.orders + 1);
    const regions = fake.snapshot().cells.filter((item) => item.col === 0 && item.row > region.row + 3).map((item) => item.text);
    expect(regions).toContain("West");
    expect(regions).not.toContain("East");

    const product = cell(fake.snapshot().cells, "All products");
    fake.triggerChanged(toA1(product.row, product.col), "Desk");
    await session.idle();
    expect(metric(fake, "Revenue")).toBe(String(expected("West", "Desk").revenue));
  });

  it("keeps the inline Select bound after a follow-up patch to its parent", async () => {
    const { fake, session } = await drawDashboard();
    await session.applyPatch(
      'filters = Stack([Select("Region", [SelectItem("All", "All regions"), SelectItem("West", "West"), SelectItem("East", "East"), SelectItem("North", "North"), SelectItem("South", "South")], $region), Select("Product", [SelectItem("All", "All products"), SelectItem("Desk", "Desk"), SelectItem("Chair", "Chair"), SelectItem("Lamp", "Lamp"), SelectItem("Shelf", "Shelf")], $product), Text("Pick a region")], "row")\n',
    );
    expect(fake.snapshot().cells.some((item) => item.text === "Pick a region")).toBe(true);
    const region = cell(fake.snapshot().cells, "All regions");
    fake.triggerChanged(toA1(region.row, region.col), "East");
    await session.idle();
    expect(metric(fake, "Revenue")).toBe(String(expected("East").revenue));
  });

  it("updates a metric from an Input written inside a Stack, with a live formula", async () => {
    const fake = createFakeExcel();
    const session = createSession(fake, { intervalMs: 0 });
    await session.replay([
      '$amount = 1000\nroot = Sheet("Loan", [Stack([Input("Amount", "1000", $amount)], "row"), double])\ndouble = Metric("Double", $amount * 2)\n',
    ]);
    const amount = cell(fake.snapshot().cells, "1000");
    expect(cell(fake.snapshot().cells, "2000").formula).toContain(toA1(amount.row, amount.col));
    fake.triggerChanged(toA1(amount.row, amount.col), 1500);
    await session.idle();
    expect(metric(fake, "Double")).toBe("3000");
  });

  it("runs an inline Button", async () => {
    const fake = createFakeExcel();
    const session = createSession(fake, { intervalMs: 0 });
    await session.replay(['$n = 1\nroot = Sheet("S", [Stack([Button("Add", @Set($n, $n + 1))], "row"), count])\ncount = Metric("Count", $n)\n']);
    const add = cell(fake.snapshot().cells, "Add");
    fake.triggerSelection(toA1(add.row, add.col));
    await session.idle();
    expect(metric(fake, "Count")).toBe("2");
  });
});

describe("prompt examples", () => {
  it("the reading tracker example logs pages on the chosen book only", async () => {
    const fake = createFakeExcel();
    const prompt = readFileSync("src/library/system-prompt.txt", "utf8");
    const start = prompt.indexOf('root = Sheet("Reading tracker"');
    const program = prompt.slice(start, prompt.indexOf("\n\n", start) + 1 || undefined).split("\n").filter((line) => /^\$?\w+ = /.test(line)).join("\n");
    await createSession(fake, { intervalMs: 0 }).replay([`${program}\n`]);
    const log = cell(fake.snapshot().cells, "Log 50 pages");
    fake.triggerSelection(toA1(log.row, log.col));
    await new Promise((resolve) => setTimeout(resolve, 20));
    const texts = fake.snapshot().cells.map((item) => item.text);
    expect(texts).toContain("170");
    expect(texts).toContain("150");
    expect(texts).not.toContain("120");
  });
});
