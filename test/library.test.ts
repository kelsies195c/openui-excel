import { readFileSync } from "node:fs";
import {
  createParser,
  createStore,
  evaluateRoot,
  generateSystemPrompt,
  isReactiveAssign,
} from "@openuidev/lang-core";
import { describe, expect, it } from "vitest";
import { excelLibrary, excelPromptOptions } from "../src/library/excel";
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

  it("matches the committed system prompt", () => {
    const fresh = generateSystemPrompt({
      library: excelLibrary.toSpec(),
      promptOptions: excelPromptOptions,
    });
    const committed = readFileSync("src/library/system-prompt.txt", "utf8");
    expect(committed.trimEnd()).toBe(fresh.trimEnd());
  });

  it("builds the pane footer from the conformance stamp", () => {
    const total = stamp.passed + stamp.failed;
    const renderer = stamp.rendererPassed + stamp.rendererFailed;
    expect(conformanceLabel(stamp)).toBe(`OpenUI 1.0 conformance ${stamp.passed}/${total} · renderer ${stamp.rendererPassed}/${renderer}`);
    expect(readFileSync("src/taskpane/main.ts", "utf8")).not.toMatch(/conformance \d+\/\d+/);
  });
});
