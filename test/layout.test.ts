import {
  createParser,
  createStore,
  createStreamingParser,
  evaluateRoot,
  type ParseResult,
} from "@openuidev/lang-core";
import { describe, expect, it } from "vitest";
import type { Op } from "../src/render/ops";
import { theme } from "../src/render/theme";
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
  it("formats table columns and totals only the columns that add up", () => {
    const frame = draw(
      'root = Table([Col("Month", ["Jan", "Feb"]), Col("MRR", [72000, 75400]), Col("Churn", [0.031, 0.029]), Col("Year", [2025, 2026])])',
    );
    // MRR is a level, not a flow: summing it across months means nothing, so there is no totals row.
    expect(frame.ops.find((op) => op.kind === "table")).toMatchObject({
      totals: false,
      formats: [null, '"$"#,##0', "0.0%", "0"],
      summary: [null, null, null, null],
    });
    const stock = draw(
      'root = Table([Col("Item", ["Cups", "Lids"]), Col("On hand", [500, 450]), Col("Unit cost", [0.15, 0.1]), Col("Reorder level", [200, 200]), Col("Stock value", [75, 45])])',
    );
    expect(stock.ops.find((op) => op.kind === "table")).toMatchObject({
      totals: true,
      formats: [null, "#,##0", '"$"#,##0.00', "#,##0", '"$"#,##0'],
      summary: [null, "sum", null, null, "sum"],
    });
  });

  it("does not call a fraction a percent unless the label says so", () => {
    const frame = draw('root = Table([Col("Weight kg", [0.4, 0.75]), Col("Share", [0.4, 0.6])])');
    expect(frame.ops.find((op) => op.kind === "table")).toMatchObject({ formats: ["#,##0.00", "0.0%"] });
  });

  it("humanizes labels, colors churn as ink, and words a mutation status", () => {
    const frame = draw('root = Stack([Input("LoanAmount", "", $amount), Metric("Logo churn", 0.024, 0.002), Metric("Net retention", 1.18), Text("success")])');
    const values = frame.ops.filter((op) => op.kind === "cell").map((op) => (op.kind === "cell" ? op.value : null));
    expect(values).toContain("Loan amount");
    expect(values).toContain("Done ✓");
    const churn = frame.ops.find((op) => op.kind === "cell" && op.value === 0.024);
    expect(churn).toMatchObject({ numFmt: "0.0%", font: { color: theme.colors.ink } });
    const rise = frame.ops.find((op) => op.kind === "cell" && typeof op.value === "string" && op.value.startsWith("▲"));
    expect(rise).toMatchObject({ font: { color: theme.colors.bad } });
    const retention = frame.ops.find((op) => op.kind === "cell" && op.value === 1.18);
    expect(retention).toMatchObject({ font: { color: theme.colors.good } });
  });

  it("sizes table columns to their content and keeps controls and charts narrow", () => {
    const frame = draw(
      'root = Sheet("S", [table, go, a, b])\ntable = Table([Col("Reorder level", [10, 15]), Col("Laptop", ["MacBook Air 13-inch M3", "ThinkPad X1"])])\ngo = Button("Go")\na = Chart("bar", "A", ["x"], [{ name: "N", values: [1] }])\nb = Chart("line", "B", ["x"], [{ name: "N", values: [1] }])',
    );
    const widths = frame.ops.find((op) => op.kind === "columns");
    expect(widths?.kind === "columns" && widths.widths[0]).toBeGreaterThan(theme.colWidth);
    expect(widths?.kind === "columns" && widths.widths[1]).toBeGreaterThan(100);
    expect(frame.ops.find((op) => op.kind === "merge" && op.cols === 3)).toBeTruthy();
    const charts = frame.ops.filter((op) => op.kind === "chart");
    expect(charts.map((op) => (op.kind === "chart" ? [op.row, op.col, op.cols] : []))).toEqual([
      [charts[0].kind === "chart" ? charts[0].row : 0, 0, 6],
      [charts[0].kind === "chart" ? charts[0].row : 0, 6, 6],
    ]);
  });

  it("makes a card as wide as its table, not the whole page", () => {
    const frame = draw('root = Sheet("S", [card])\ncard = Card("Monthly", [t])\nt = Table([Col("Month", ["Jan"]), Col("MRR", [1])])');
    const fill = frame.ops.find((op) => op.kind === "fill");
    expect(fill).toMatchObject({ cols: 4 });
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
  it("clears a placeholder's fill across its merge when the real value arrives", () => {
    const before: Op[] = [
      { kind: "cell", row: 3, col: 0, value: "…", fill: "#EEEEEE" },
      { kind: "merge", row: 3, col: 0, rows: 1, cols: 3 },
    ];
    const after: Op[] = [{ kind: "cell", row: 3, col: 0, value: 40 }, { kind: "merge", row: 3, col: 0, rows: 1, cols: 3 }];
    expect(diffOps(before, after).removed).toContainEqual({ kind: "fill", row: 3, col: 0, rows: 1, cols: 3, color: "#EEEEEE" });
  });

  it("emits only the cell that changed", () => {
    const before = draw('root = Stack([a, b])\na = Text("One")\nb = Text("Two")');
    const after = draw('root = Stack([a, b])\na = Text("One")\nb = Text("Three")');
    const diff = diffOps(before.ops, after.ops);
    expect(diff.removed).toEqual([]);
    expect(diff.added).toEqual([]);
    expect(diff.updated.map((op) => (op.kind === "cell" ? op.value : op.kind))).toEqual(["Three"]);
  });

  it("gives inline controls an identity from their parent statement that survives a re-render", () => {
    const source = '$r = "All"\n$q = ""\nroot = Sheet("S", [filters, t])\nfilters = Stack([Select("Region", [SelectItem("All", "All"), SelectItem("West", "West")], $r), Input("Search", "", $q)], "row")\nt = Table([Col("A", [1, 2])])\n';
    const ids = (frame: ReturnType<typeof draw>) => frame.ops.flatMap((op) => (op.kind === "binding" ? [op.statementId] : []));
    const first = draw(source);
    expect(ids(first)).toEqual(["filters.children.0", "filters.children.1"]);
    expect(ids(draw(source, { $r: "West" }))).toEqual(ids(first));
    const patched = draw(source.replace('Input("Search", "", $q)]', 'Input("Search", "", $q), Text("Hint")]'));
    expect(ids(patched)).toEqual(ids(first));
    const inline = draw('root = Sheet("S", [Stack([Table([Col("A", [1, 2])]), Table([Col("B", [3, 4])])])])');
    const names = inline.ops.flatMap((op) => (op.kind === "table" ? [op.name] : []));
    expect(new Set(names).size).toBe(2);
  });

  it("treats an identical frame as empty", () => {
    const frame = draw('root = Text("Same")');
    const diff = diffOps(frame.ops, frame.ops);
    expect(diff.added).toEqual([]);
    expect(diff.removed).toEqual([]);
    expect(diff.updated).toEqual([]);
  });
});
