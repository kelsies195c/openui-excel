import { describe, expect, it } from "vitest";
import { createSession } from "../src/runtime/session";
import { healRequest, readSse } from "../src/taskpane/stream";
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

  it("asks for a patch only when an error has a message and a hint", () => {
    expect(healRequest([{ message: "Missing title", hint: "Sheet(title*, children*)" }])).toContain("Sheet(title*");
    expect(healRequest([{ message: "Missing title" }])).toBeNull();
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
