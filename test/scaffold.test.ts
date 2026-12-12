import { readFileSync } from "node:fs";
import { resolve } from "node:path";
import { describe, expect, it } from "vitest";
import { sourceLocation } from "../src/host-config";

describe("scaffold", () => {
  it("defaults the add-in origin to localhost", () => {
    const previous = process.env.OPENUI_SOURCE_LOCATION;
    delete process.env.OPENUI_SOURCE_LOCATION;
    expect(sourceLocation()).toBe("https://localhost:3000");
    if (previous === undefined) delete process.env.OPENUI_SOURCE_LOCATION;
    else process.env.OPENUI_SOURCE_LOCATION = previous;
  });

  it("ships an Excel task pane manifest", () => {
    const manifest = readFileSync(resolve("manifest.template.xml"), "utf8");
    expect(manifest).toContain('xsi:type="TaskPaneApp"');
    expect(manifest).toContain("__SOURCE__/taskpane.html");
    expect(manifest).toContain("Workbook");
  });
});
