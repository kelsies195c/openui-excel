import { describe, expect, it } from "vitest";
import { createSession } from "../src/runtime/session";
import { followUpPrompt, healRequest, openExternal, readSse } from "../src/taskpane/stream";
import { createFakeExcel } from "./fake-excel";

const SSE = [
  'data: {"choices":[{"delta":{"content":"root = "}}]}',
  "",
  'data: {"choices":[{"delta":{"content":"Text(\\"Hi\\")\\n"}}]}',
  "",
  "data: [DONE]",
  "",
].join("\n");

describe("model stream", () => {
  it("reads content deltas and stops at DONE", async () => {
    const parts: string[] = [];
    const body = new ReadableStream<Uint8Array>({
      start(controller) {
        controller.enqueue(new TextEncoder().encode(SSE));
        controller.close();
      },
    });
    const program = await readSse(body, (text) => parts.push(text));
    expect(parts.join("")).toBe('root = Text("Hi")\n');
    expect(program).toBe('root = Text("Hi")\n');
  });

  it("tells a follow-up to return only the statements that change", () => {
    const text = followUpPrompt("make the chart a bar chart", 'chart = Chart("line", "Cash", labels, [])');
    expect(text).toContain("make the chart a bar chart");
    expect(text).toContain("statements that change");
    expect(text).toContain('Chart("line"');
  });

  it("opens a url with the Office helper when Excel provides one", () => {
    const opened: string[] = [];
    const global = globalThis as { Office?: unknown; window?: unknown };
    const previousOffice = global.Office;
    const previousWindow = global.window;
    global.Office = { context: { ui: { openBrowserWindow: (url: string) => opened.push(`office:${url}`) } } };
    global.window = { open: (url: string) => opened.push(`window:${url}`) };
    openExternal("https://example.com");
    global.Office = undefined;
    openExternal("https://example.com/docs");
    global.Office = previousOffice;
    global.window = previousWindow;
    expect(opened).toEqual(["office:https://example.com", "window:https://example.com/docs"]);
  });

  it("asks for a patch when an error has a message, hint or not", () => {
    expect(healRequest([{ message: "Missing title", hint: "Sheet(title*, children*)" }])).toContain("Sheet(title*");
    expect(healRequest([{ message: "Missing title" }])).toContain("Missing title");
    expect(healRequest([{ hint: "x" }])).toBeNull();
    expect(healRequest([{ message: "Loose", hint: "x", severity: "warning" }])).toBeNull();
  });

  it("merges one correction onto the sheet", async () => {
    const fake = createFakeExcel();
    const session = createSession(fake, { intervalMs: 0 });
    await session.replay(['root = Sheet("S")\n']);
    const follow = healRequest(session.errors());
    expect(follow).toContain("message");
    await session.applyPatch('root = Sheet("S", [label])\nlabel = Text("Fixed")\n');
    expect(fake.snapshot().cells.some((cell) => cell.text === "Fixed")).toBe(true);
    expect(healRequest(session.errors())).toBeNull();
  });
});
