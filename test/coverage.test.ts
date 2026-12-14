import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { COVERAGE, coverageMarkdown } from "../src/library/coverage";
import { openuiComponents, reactUi } from "../src/library/openui";

describe("default library coverage", () => {
  it("says how every one of the 82 components is drawn, and nothing else", () => {
    expect(Object.keys(COVERAGE).sort()).toEqual([...openuiComponents].sort());
    for (const [name, item] of Object.entries(COVERAGE)) {
      expect(item.excel, name).toBeTruthy();
      expect(item.status === "partial" ? !!item.gap : !item.gap, name).toBe(true);
    }
  });

  it("docs/DEFAULT-LIBRARY.md is current (npm run docs)", () => {
    expect(readFileSync("docs/DEFAULT-LIBRARY.md", "utf8")).toBe(coverageMarkdown(reactUi.spec.componentGroups ?? [], reactUi.version));
  });
});
