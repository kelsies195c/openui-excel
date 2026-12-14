import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { createParser, isReactiveSchema } from "@openuidev/lang-core";
import { describe, expect, it } from "vitest";
import { bindableProps } from "../src/library/from-spec";
import { openuiComponents, openuiLibrary, openuiSystemPrompt, reactUi } from "../src/library/openui";
import { openuiRenderer } from "../src/library/renderers";
import { createFakeExcel } from "../src/office/fake-excel";
import { OPENUI_PAINTERS } from "../src/render/openui-paint";
import { cellConflicts } from "../src/render/ops";
import { createSession } from "../src/runtime/session";

type Shape = { shape: Record<string, unknown> };

describe("the OpenUI default library (react-ui openuiLibrary)", () => {
  it("is the vendored @openuidev/react-ui 0.20.3 snapshot", () => {
    expect(reactUi.package).toBe("@openuidev/react-ui");
    expect(reactUi.version).toBe("0.20.3");
    expect(reactUi.export).toBe("openuiLibrary");
    expect(openuiComponents).toHaveLength(82);
    expect(reactUi.spec.root).toBe("Stack");
  });

  it("has upstream's names, in upstream's order", () => {
    expect(Object.keys(openuiLibrary.components)).toEqual(Object.keys(reactUi.spec.components));
    const defs = Object.keys(openuiLibrary.toJSONSchema().$defs ?? {}).filter((name) => name !== "ActionExpression");
    expect(defs.sort()).toEqual([...openuiComponents].sort());
  });

  it("has upstream's props, in order, with $binding on the same ones", () => {
    for (const name of openuiComponents) {
      const props = (openuiLibrary.components[name].props as unknown as Shape).shape;
      const upstream = Object.keys(reactUi.spec.schema.$defs[name]?.properties ?? {});
      expect(Object.keys(props), name).toEqual(upstream);
      const reactive = Object.entries(props).filter(([, schema]) => isReactiveSchema(schema)).map(([key]) => key);
      expect(new Set(reactive), name).toEqual(bindableProps(reactUi.spec.components[name].signature));
    }
  });

  it("prompts exactly as upstream does", () => {
    const prompt = openuiSystemPrompt();
    expect(prompt).toBe(reactUi.prompt);
    expect(prompt.length).toBe(36143);
    expect(createHash("sha256").update(prompt).digest("hex")).toBe(createHash("sha256").update(reactUi.prompt).digest("hex"));
  });

  it("has a painter for every component and nothing else", () => {
    expect(Object.keys(OPENUI_PAINTERS).sort()).toEqual([...openuiComponents].sort());
  });

  it("draws the tour, which uses all 82, with nothing unknown and no overlapping cells", async () => {
    const chunks = JSON.parse(readFileSync("demos/openui-tour.oui", "utf8")) as string[];
    const program = chunks.join("");
    const used = openuiComponents.filter((name) => new RegExp(`\\b${name}\\(`).test(program));
    expect(used).toHaveLength(82);
    const parsed = createParser(openuiLibrary.toJSONSchema(), openuiLibrary.root).parse(program);
    expect(parsed.meta.errors).toEqual([]);
    expect(parsed.meta.orphaned).toEqual([]);

    const fake = createFakeExcel();
    const session = createSession(fake, { intervalMs: 0, library: openuiRenderer });
    await session.replay(chunks);
    await session.idle();
    const frame = session.frame()!;
    expect(frame.unknown).toEqual([]);
    expect(cellConflicts(frame.ops)).toEqual([]);
    const sheet = fake.snapshot();
    expect(sheet.tables.length).toBeGreaterThanOrEqual(1);
    expect(new Set(sheet.charts.map((chart) => chart.type))).toEqual(
      new Set(["ColumnClustered", "Line", "Doughnut", "BarStacked", "Area", "Radar", "XYScatter"]),
    );
  });
});
