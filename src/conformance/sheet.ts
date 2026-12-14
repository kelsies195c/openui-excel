/**
 * The spec's conformance cases run through the add-in itself: its session, its sheet renderer and
 * the in-memory workbook. Level 1 checks that what the expected tree shows is on the sheet; level 2
 * types into input cells and clicks button cells, then compares host events, state and tool calls
 * with interactions.json. Comparison rules: spec/fixtures/1.0/README.md.
 */
import { isDeepStrictEqual } from "node:util";
import type { ActionEvent } from "@openuidev/lang-core";
import { createFixtureLibrary, type FixtureSpec } from "../library/fixture";
import type { RendererLibrary } from "../library/renderers";
import { createFakeExcel, type FakeExcel } from "../office/fake-excel";
import { cellConflicts, type BindingOp, type ButtonOp } from "../render/ops";
import { humanize } from "../render/theme";
import { createSession, type Session } from "../runtime/session";
import { toolsFrom } from "../runtime/tools";

type Dict = Record<string, unknown>;

export interface FixtureCase {
  id: string;
  files: Record<string, string>;
}

/** The fixture library with the one function the cases call. */
export function fixtureRenderer(spec: FixtureSpec): RendererLibrary {
  return {
    kind: "excel",
    library: createFixtureLibrary(spec),
    functions: {
      Upper: { ...(spec.schema.functions?.Upper as object), fn: ({ text }: Dict) => String(text ?? "").toUpperCase() },
    } as never,
  };
}

const json = (value: unknown): unknown => (value === undefined ? null : JSON.parse(JSON.stringify(value)));
const same = (a: unknown, b: unknown) => isDeepStrictEqual(json(a), json(b));
const norm = (value: string) => value.toLowerCase().replace(/[^\p{L}\p{N}]+/gu, "");

/** Props that steer the look or the behaviour, not text a person reads. */
const UNSEEN = new Set(["variant", "direction", "color", "action", "share", "rules", "value"]);

/** Every string and number the expected tree shows. */
function visible(node: unknown, out: string[] = []): string[] {
  if (node == null) return out;
  if (Array.isArray(node)) {
    for (const item of node) visible(item, out);
    return out;
  }
  if (typeof node === "string" || typeof node === "number") {
    if (String(node).trim()) out.push(String(node));
    return out;
  }
  if (typeof node !== "object") return out;
  const record = node as Dict;
  if (record.$binding || record.actions) return out;
  if (typeof record.type === "string" && record.props && typeof record.props === "object") {
    for (const [key, value] of Object.entries(record.props as Dict)) {
      // A Select's value shows as its item's label, which is checked as the item.
      if (UNSEEN.has(key) && !(key === "value" && record.type === "Metric")) continue;
      visible(value, out);
    }
    return out;
  }
  for (const value of Object.values(record)) visible(value, out);
  return out;
}

/** All text on a sheet: cells, table cells, dropdown lists, chart labels and series names. */
function sheetText(fake: FakeExcel, name: string): Set<string> {
  const sheet = fake.snapshot(name);
  const found = new Set<string>();
  const add = (value: unknown) => {
    if (value == null || value === "") return;
    found.add(norm(String(value)));
    found.add(norm(humanize(String(value))));
  };
  const leaves = (value: unknown): void => {
    if (value == null) return;
    if (typeof value === "object") Object.values(value).forEach(leaves);
    else add(value);
  };
  for (const item of sheet.cells) {
    add(item.text);
    // A list or a record in one cell is shown as its JSON text: its values are on the sheet too.
    if (/^[[{]/.test(item.text)) {
      try {
        leaves(JSON.parse(item.text));
      } catch {
        // Not JSON after all.
      }
    }
    for (const option of item.validation?.split(",") ?? []) add(option);
  }
  for (const chart of sheet.charts) {
    chart.labels.forEach(add);
    chart.series.forEach((series) => add(series.name));
  }
  return found;
}

async function draw(files: Record<string, string>, session: Session): Promise<void> {
  if (files["chunks.json"]) {
    const chunks = JSON.parse(files["chunks.json"]) as string[];
    for (let index = 0; index < chunks.length; index++) await session.push(chunks[index], index === chunks.length - 1);
  } else {
    await session.replay([files["input.oui"]]);
    if (files["patch.oui"] !== undefined) await session.applyPatch(files["patch.oui"]);
  }
  await session.idle();
}

/**
 * Level 1 through the sheet: draw the case with the session on the in-memory workbook, then check
 * that nothing is unknown, no two things claim a cell, every value the expected tree shows is on the
 * sheet, and a case whose expected root is null draws nothing.
 */
export async function sheetLevel1(item: FixtureCase, spec: FixtureSpec): Promise<string[]> {
  const expected = JSON.parse(item.files["expected.json"]) as Dict;
  const fake = createFakeExcel();
  // Level 1 has no tools: a Query shows its defaults, as the expected tree does.
  const session = createSession(fake, { intervalMs: 0, library: fixtureRenderer(spec), tools: toolsFrom({}) });
  await draw(item.files, session);
  const frame = session.frame();
  const diffs: string[] = [];
  if (!frame) return ["no frame was drawn"];
  if (frame.unknown.length) diffs.push(`unknown ${frame.unknown.join(", ")}`);
  const overlap = cellConflicts(frame.ops);
  if (overlap.length) diffs.push(`overlap ${overlap.slice(0, 3).join("; ")}`);
  const name = session.target()?.name ?? "";
  if (expected.root == null) {
    const drawn = frame.ops.filter((op) => op.kind === "cell" || op.kind === "table" || op.kind === "chart");
    if (drawn.length) diffs.push(`expected nothing on the sheet, found ${drawn.length} ops`);
    return diffs;
  }
  const onSheet = sheetText(fake, name);
  const missing = [...new Set(visible(expected.root))].filter((value) => !onSheet.has(norm(value)) && !onSheet.has(norm(humanize(value))));
  if (missing.length) diffs.push(`not on the sheet: ${missing.slice(0, 6).map((value) => JSON.stringify(value)).join(", ")}`);
  await session.dispose();
  return diffs;
}

/**
 * Level 2 through the sheet: type into the bound input cells and click the button cells of the
 * in-memory workbook, as a person would, and compare with interactions.json.
 */
export async function sheetLevel2(item: FixtureCase, spec: FixtureSpec): Promise<string[]> {
  const { interactions: steps, expected } = JSON.parse(item.files["interactions.json"]) as { interactions: Dict[]; expected: Dict };
  const events: Dict[] = [];
  const toolCalls: Dict[] = [];
  const tools: Record<string, (args: Dict) => Promise<unknown>> = {};
  const setTool = (name: string, result: unknown) => {
    tools[name] = async (args) => {
      toolCalls.push({ tool: name, args: json(args) });
      return json(result);
    };
  };
  let i = 0;
  for (; i < steps.length && "tool" in steps[i]; i++) setTool(steps[i].tool as string, steps[i].result);

  const fake = createFakeExcel();
  const session = createSession(fake, {
    intervalMs: 0,
    library: fixtureRenderer(spec),
    tools: toolsFrom(tools),
    onAction: (event: ActionEvent) => events.push(event as unknown as Dict),
  });
  const diffs: string[] = [];
  await session.replay([item.files["input.oui"]]);
  await session.idle();
  const sheet = session.target()?.name ?? "";
  for (; i < steps.length; i++) {
    const step = steps[i];
    if ("tool" in step) {
      setTool(step.tool as string, step.result);
      continue;
    }
    const ops = session.frame()?.ops ?? [];
    if ("type" in step) {
      const [id, typed] = step.type as [string, string];
      const field = ops.find((op): op is BindingOp => op.kind === "binding" && op.statementId === id);
      if (!field) {
        diffs.push(`step ${i}: no input cell for ${id}`);
        break;
      }
      if (fake.edit(sheet, field.row, field.col, typed) === false) diffs.push(`step ${i}: the cell refused ${JSON.stringify(typed)}`);
    } else {
      const id = step.click as string;
      const button = ops.find((op): op is ButtonOp => op.kind === "button" && op.statementId === id);
      if (!button) {
        diffs.push(`step ${i}: no button cell for ${id}`);
        break;
      }
      fake.select(sheet, button.row, button.col);
    }
    await session.idle();
  }

  const want = (expected.events as Dict[]) ?? [];
  const eventsOk = want.length === events.length && want.every((entry, k) => Object.entries(entry).every(([key, value]) => same(value, events[k][key])));
  if (!eventsOk) diffs.push(`events: expected ${JSON.stringify(want)}, got ${JSON.stringify(json(events))}`);
  const state = session.state();
  for (const [key, value] of Object.entries((expected.state as Dict) ?? {})) {
    if (!same(value, state[key])) diffs.push(`state ${key}: expected ${JSON.stringify(value)}, got ${JSON.stringify(state[key])}`);
  }
  const calls = toolCalls.filter((call, k) => k === 0 || !same(call, toolCalls[k - 1]));
  if (expected.toolCalls && !same(expected.toolCalls, calls)) diffs.push(`toolCalls: expected ${JSON.stringify(expected.toolCalls)}, got ${JSON.stringify(calls)}`);
  await session.dispose();
  return diffs;
}
