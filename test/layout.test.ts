import {
  createParser,
  createStore,
  createStreamingParser,
  evaluateRoot,
  type ParseResult,
} from "@openuidev/lang-core";
import { describe, expect, it } from "vitest";
import { excelLibrary } from "../src/library/excel";
import { renderTree } from "../src/render/layout";
import { cellConflicts, diffOps, type Anchor } from "../src/render/ops";

function draw(source: string, state?: Record<string, unknown>) {
  const result = createParser(excelLibrary.toJSONSchema(), excelLibrary.root).parse(source);
  const store = createStore();
  store.initialize(result.stateDeclarations, state ?? {});
  const root = evaluateRoot(result, {
    ctx: {
      getState: (name) => store.get(name) ?? null,
      resolveRef: () => null,
    },
    library: excelLibrary,
    store,
  });
  return renderTree(root, { state: { ...store.getSnapshot(), ...state } });
}

function frameOf(result: ParseResult) {
  const store = createStore();
  store.initialize(result.stateDeclarations ?? {}, {});
  const root = evaluateRoot(result, {
    ctx: { getState: (name) => store.get(name) ?? null, resolveRef: () => null },
    library: excelLibrary,
    store,
  });
  return renderTree(root, { state: store.getSnapshot() });
}

const dashboard = `
root = Sheet("Pipeline", [kpis, panel])
kpis = Stack([open, won, lost, rate], "row")
open = Metric("Open", 12)
won = Metric("Won", 5)
lost = Metric("Lost", 2)
rate = Metric("Win rate", 0.42)
panel = Card("Deals", [table, chart])
table = Table([Col("Name", ["Ada", "Ben"]), Col("Amount", [10, 20])])
chart = Chart("line", "Amount", ["Ada", "Ben"], [{ name: "Amount", values: [10, 20] }])
`;

describe("layout", () => {
  it("places a sheet with no overlapping cells", () => {
    const frame = draw(dashboard);
    expect(frame.unknown).toEqual([]);
    expect(cellConflicts(frame.ops)).toEqual([]);
    expect(frame.ops.some((op) => op.kind === "table")).toBe(true);
    expect(frame.ops.some((op) => op.kind === "chart" && op.chartType === "line")).toBe(true);
    const win = frame.ops.find((op) => op.kind === "cell" && op.value === 0.42);
    expect(win && win.kind === "cell" && win.numFmt).toBe("0.0%");
  });

  it("keeps the first row-child's column when a later sibling arrives", () => {
    const one = draw('root = Stack([a], "row")\na = Metric("A", 1)');
    const two = draw('root = Stack([a, b], "row")\na = Metric("A", 1)\nb = Metric("B", 2)');
    expect(one.anchors.a).toMatchObject({ row: 0, col: 0, cols: 3 });
    expect(two.anchors.a).toMatchObject({ row: 0, col: 0, cols: 3 });
    expect(two.anchors.b.col).toBe(3);
    expect(cellConflicts(two.ops)).toEqual([]);
  });

  it("does not move earlier anchors backward while streaming", () => {
    const chunks = [
      'root = Sheet("T", [title, row, extra])\n',
      'title = Text("Hello", "heading")\n',
      'row = Stack([a, b], "row")\n',
      'a = Metric("MRR", 10)\n',
      'b = Metric("ARR", 20)\n',
      'extra = Text("Later")\n',
    ];
    const parser = createStreamingParser(excelLibrary.toJSONSchema(), excelLibrary.root);
    let text = "";
    const seen = new Map<string, Anchor>();
    chunks.forEach((chunk, index) => {
      text += chunk;
      parser.push(chunk, index === chunks.length - 1);
      const frame = frameOf(parser.getResult(index === chunks.length - 1));
      expect(cellConflicts(frame.ops), text).toEqual([]);
      expect(frame.unknown, text).toEqual([]);
      for (const [id, anchor] of Object.entries(frame.anchors)) {
        const previous = seen.get(id);
        if (previous) {
          expect(anchor.col, id).toBe(previous.col);
          expect(anchor.row, id).toBeGreaterThanOrEqual(previous.row);
        }
        seen.set(id, anchor);
      }
    });
    expect(seen.get("a")?.col).toBe(0);
    expect(seen.get("b")?.col).toBe(3);
    expect(seen.get("title")?.row).toBe(2);
  });

  it("shows a bound input from state", () => {
    const frame = draw('$n = "Ada"\nroot = Input("name", "Name", $n)');
    const binding = frame.ops.find((op) => op.kind === "binding");
    expect(binding).toMatchObject({ kind: "binding", target: "$n", control: "input" });
    expect(frame.ops.some((op) => op.kind === "cell" && op.value === "Ada")).toBe(true);
  });
});

describe("tables and charts", () => {
  it("formats table columns and totals amounts by sum and rates by average", () => {
    const frame = draw(
      'root = Table([Col("Month", ["Jan", "Feb"]), Col("MRR", [72000, 75400]), Col("Churn", [0.031, 0.029]), Col("Year", [2025, 2026])])',
    );
    const table = frame.ops.find((op) => op.kind === "table");
    expect(table).toMatchObject({
      totals: true,
      formats: [null, '"$"#,##0', "0.0%", "0"],
      summary: [null, "sum", "average", null],
    });
  });

  it("draws one donut slice per label", () => {
    const frame = draw(
      'root = Chart("donut", "Share", ["West", "West", "East"], [{ name: "Amount", values: [1, 2, 4] }])',
    );
    const chart = frame.ops.find((op) => op.kind === "chart");
    expect(chart).toMatchObject({ labels: ["West", "East"], series: [{ name: "Amount", values: [3, 4] }] });
  });

  it("left-aligns a metric value under its label and formats a bound amount", () => {
    const metric = draw('root = Metric("MRR", 84200)');
    expect(metric.ops.find((op) => op.kind === "cell" && op.value === 84200)).toMatchObject({ align: "left" });
    const input = draw('$spend = 42000\nroot = Input("monthly_spend", "", $spend)');
    expect(input.ops.find((op) => op.kind === "cell" && op.value === "Monthly spend")).toBeTruthy();
    expect(input.ops.find((op) => op.kind === "cell" && op.value === 42000)).toMatchObject({ numFmt: '"$"#,##0' });
  });
});

describe("op diff", () => {
  it("emits only the cell that changed", () => {
    const before = draw('root = Stack([a, b])\na = Text("One")\nb = Text("Two")');
    const after = draw('root = Stack([a, b])\na = Text("One")\nb = Text("Three")');
    const diff = diffOps(before.ops, after.ops);
    expect(diff.removed).toEqual([]);
    expect(diff.added).toEqual([]);
    expect(diff.updated.map((op) => (op.kind === "cell" ? op.value : op.kind))).toEqual(["Three"]);
  });

  it("treats an identical frame as empty", () => {
    const frame = draw('root = Text("Same")');
    const diff = diffOps(frame.ops, frame.ops);
    expect(diff.added).toEqual([]);
    expect(diff.removed).toEqual([]);
    expect(diff.updated).toEqual([]);
  });
});
