import { fieldWarnings, undeclaredState } from "../src/runtime/session";
import { readFileSync } from "node:fs";
import {
  createParser,
  createStore,
  evaluateRoot,
  isReactiveAssign,
  parseExpression,
  tokenize,
} from "@openuidev/lang-core";
import { describe, expect, it } from "vitest";
import { excelLibrary, runtimeFunctions, systemPrompt } from "../src/library/excel";
import { transpile } from "../src/render/formula";
import stamp from "../src/generated/conformance.json";
import { conformanceLabel } from "../src/taskpane/conformance";

const propOrder: Record<string, string[]> = {
  Stack: ["children", "direction"],
  Card: ["title", "children"],
  Text: ["text", "variant"],
  Tag: ["text", "color"],
  Metric: ["label", "value", "delta"],
  Button: ["label", "action", "variant", "share"],
  Form: ["name", "children"],
  Input: ["name", "placeholder", "value", "rules"],
  Select: ["name", "items", "value"],
  SelectItem: ["value", "label"],
  Table: ["columns"],
  Col: ["label", "data"],
  Chart: ["type", "title", "labels", "series"],
  Sheet: ["title", "children"],
};

describe("excel library", () => {
  it("keeps the fixture prop order and adds Chart and Sheet at the end", () => {
    expect(excelLibrary.root).toBe("Sheet");
    for (const [name, keys] of Object.entries(propOrder)) {
      expect(Object.keys(excelLibrary.components[name].props.shape), name).toEqual(keys);
    }
  });

  it("parses a sheet and keeps Input.value bound", () => {
    const parser = createParser(excelLibrary.toJSONSchema(), excelLibrary.root);
    const result = parser.parse(`
$n = "Ada"
root = Sheet("Budget", [stack])
stack = Stack([label, field])
label = Metric("Runway", 12)
field = Input("name", "Name", $n)
`);
    expect(result.meta.errors).toEqual([]);
    expect(result.root?.typeName).toBe("Sheet");
    const store = createStore();
    store.initialize(result.stateDeclarations, {});
    const root = evaluateRoot(result, {
      ctx: { getState: (name) => store.get(name) ?? null, resolveRef: () => null },
      library: excelLibrary,
      store,
    });
    const stack = root?.props.children as {
      props: { children: { typeName: string; props: Record<string, unknown> }[] };
    }[];
    const field = stack[0].props.children[1];
    expect(field.typeName).toBe("Input");
    expect(isReactiveAssign(field.props.value)).toBe(true);
  });

  it("matches the committed system prompts", () => {
    expect(readFileSync("src/library/system-prompt.txt", "utf8")).toBe(systemPrompt("fresh"));
    expect(readFileSync("src/library/system-prompt-data.txt", "utf8")).toBe(systemPrompt("data"));
  });

  it("offers no tools without a selection and only read_range with one", () => {
    const fresh = systemPrompt("fresh");
    const data = systemPrompt("data");
    for (const prompt of [fresh, data]) {
      for (const missing of ["TextContent", "FormControl", "CopyToClipboard", "Data!A1:E41", '"sales"', '"metrics"', "save_budget", "Prefer Query"]) {
        expect(prompt, missing).not.toContain(missing);
      }
      expect(prompt).toContain("@Pmt(");
      expect(prompt).toContain("@Pow(");
      expect(prompt).toContain("@Distinct(");
    }
    expect(fresh).not.toContain("Query(");
    expect(fresh).toContain("literal");
    expect(data).toContain("read_range");
  });

  it("evaluates the loan helpers and keeps them as Excel formulas", () => {
    const parser = createParser(excelLibrary.toJSONSchema(), excelLibrary.root);
    const result = parser.parse(`
$amount = 250000
root = Sheet("Loan", [m, p, d])
m = Metric("Monthly payment", @Round(@Pmt(6.5 / 100 / 12, 360, $amount), 2))
p = Metric("Growth", @Pow(2, 10))
d = Text(@Count(@Distinct(["a", "b", "a", "c"])) + " kinds")
`);
    const store = createStore();
    store.initialize(result.stateDeclarations, {});
    const root = evaluateRoot(result, {
      ctx: { functions: runtimeFunctions, getState: (name) => store.get(name) ?? null, resolveRef: () => null },
      library: excelLibrary,
      store,
    });
    const values = (root?.props.children as { props: Record<string, unknown> }[]).map((child) => child.props.value ?? child.props.text);
    expect(values).toEqual([1580.17, 1024, "3 kinds"]);
    expect(transpile(parseExpression(tokenize("@Pmt($r / 12, $n, $p)")), { cells: new Map([["$r", "B2"], ["$n", "C2"], ["$p", "D2"]]) })).toBe(
      "PMT((B2/12),C2,-(D2))",
    );
    expect(transpile(parseExpression(tokenize("@Pow(1 + $r, 12)")), { cells: new Map([["$r", "B2"]]) })).toBe("POWER((1+B2),12)");
  });

  it("builds the pane footer from the conformance stamp", () => {
    const total = stamp.passed + stamp.failed;
    const renderer = stamp.rendererPassed + stamp.rendererFailed;
    expect(conformanceLabel(stamp)).toBe(`OpenUI 1.0 conformance ${stamp.passed}/${total} · renderer ${stamp.rendererPassed}/${renderer}`);
    expect(readFileSync("src/taskpane/main.ts", "utf8")).not.toMatch(/conformance \d+\/\d+/);
  });
});

describe("undeclared state", () => {
  it("reports a $name that was never declared, and names the statement it meant", () => {
    const errors = undeclaredState('remaining = 5\nm = Metric("Left", $remaining)\n$b = 2\nn = Text($b)\nt = Text("costs $5")\n');
    expect(errors).toHaveLength(1);
    expect(errors[0]).toMatchObject({ statementId: "m", hint: "Use remaining (the computed statement), not $remaining." });
    const query = undeclaredState('$data = Query("read_range", { address: "Data!A1:E41" }, { rows: [] })\nm = Metric("Units", @Sum($data.rows.units))\n');
    expect(query.map((error) => error.statementId)).toEqual(["$data"]);
    const circular = undeclaredState('$p = "All"\nshown = $p == "All" ? shown : @Filter(shown, "product", "==", $p)\nm = Metric("shown", 1)\n');
    expect(circular.map((error) => error.statementId)).toEqual(["shown"]);
  });
});

describe("field warnings", () => {
  const columns = () => ({ address: "Data!A1:E41", headers: ["date", "region", "product", "units", "revenue"] });
  it("warns about a field the range does not have, through filters and loops", () => {
    const source = 'data = Query("read_range", { address: "Data!A1:E41" }, { rows: [] })\nshown = @Filter(data.rows, "Region", "==", "West")\nm = Metric("Rev", @Sum(shown.Revenue))\n';
    expect(fieldWarnings(source, columns)).toEqual([
      '"Region" is not a column of Data!A1:E41. Columns: date, region, product, units, revenue.',
      '"Revenue" is not a column of Data!A1:E41. Columns: date, region, product, units, revenue.',
    ]);
  });
  it("does not take a loop variable for a field", () => {
    const source = 'data = Query("read_range", { address: "Data!A1:E41" }, { rows: [] })\ntop = @Sort(@Each(data.rows, "row", { product: row.product, revenue: row.revenue }), "revenue", "desc")\nt = Table([Col("Product", top.product)])\n';
    expect(fieldWarnings(source, columns)).toEqual([]);
  });
});
