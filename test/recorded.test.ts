import { readdirSync, readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { excelRenderer, openuiRenderer } from "../src/library/renderers";
import { createFakeExcel } from "../src/office/fake-excel";
import { cellConflicts } from "../src/render/ops";
import { createSession } from "../src/runtime/session";
import { DailyCap, LIVE_DEFAULTS, RateLimit, liveLimits } from "../src/server/proxy";
import { EXAMPLES } from "../src/taskpane/examples";
import { friendlyError, ModelError, quota, programText } from "../src/taskpane/stream";

const files = readdirSync("demos/recorded").sort();

describe("recorded model answers", () => {
  it("has one per example prompt and component set, each with the model id", () => {
    const expected = EXAMPLES.filter((item) => !item.data).flatMap((item) => [`${item.id}-excel.json`, `${item.id}-openui.json`]);
    expect(files).toEqual(expected.sort());
    for (const file of files) {
      const record = JSON.parse(readFileSync(`demos/recorded/${file}`, "utf8"));
      expect(record.model).toBeTruthy();
      expect(EXAMPLES.some((item) => item.text === record.request)).toBe(true);
    }
  });

  for (const file of files) {
    it(`${file} draws with no unknown component and no overlap`, async () => {
      const record = JSON.parse(readFileSync(`demos/recorded/${file}`, "utf8"));
      const session = createSession(createFakeExcel(), { intervalMs: 0, library: record.components === "openui" ? openuiRenderer : excelRenderer });
      await session.replay([programText(record.answer, true)]);
      await session.idle();
      const frame = session.frame();
      expect(frame?.unknown).toEqual([]);
      expect(cellConflicts(frame?.ops ?? [])).toEqual([]);
      expect(frame?.ops.length).toBeGreaterThan(5);
      await session.dispose();
    });
  }
});

describe("live model limits", () => {
  it("is off unless OPENUI_LIVE is set", () => {
    expect(liveLimits({}).live).toBe(false);
    expect(liveLimits({ OPENUI_LIVE: "0" }).live).toBe(false);
    expect(liveLimits({ OPENUI_LIVE: "1" })).toEqual({ live: true, ...LIVE_DEFAULTS });
    expect(liveLimits({ OPENUI_LIVE: "true", OPENUI_PER_HOUR: "5", OPENUI_PER_DAY: "x" })).toMatchObject({ perHour: 5, perDay: LIVE_DEFAULTS.perDay });
  });

  it("caps all requests per UTC day and resets the next day", () => {
    let now = Date.parse("2026-12-14T10:00:00Z");
    const cap = new DailyCap(2, () => now);
    expect([cap.take(), cap.take(), cap.take()]).toEqual([true, true, false]);
    expect(cap.remaining()).toBe(0);
    now = Date.parse("2026-12-15T00:00:01Z");
    expect(cap.remaining()).toBe(2);
    expect(cap.take()).toBe(true);
  });

  it("says how many requests an IP has left", () => {
    const limit = new RateLimit(3, 1000, () => 0);
    limit.allow("a");
    expect(limit.remaining("a")).toBe(2);
    expect(limit.remaining("b")).toBe(3);
  });

  it("tells the person when the live model is off or today's budget is spent", () => {
    quota.live = "off";
    expect(friendlyError(new ModelError("x", 503)).title).toBe("The live model is off on this demo.");
    quota.live = "on";
    quota.day = 0;
    expect(friendlyError(new ModelError("x", 429)).title).toBe("Today's model budget for this demo is used up.");
    quota.day = 5;
    expect(friendlyError(new ModelError("x", 429)).title).toBe("The model is busy right now.");
  });
});
