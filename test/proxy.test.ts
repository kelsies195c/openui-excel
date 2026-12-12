import { describe, expect, it } from "vitest";
import { MAX_TOKENS, RATE_LIMIT, RateLimit, clientAddress, prepareChat } from "../src/server/proxy";
import { ModelError, friendlyError, programText, streamChat } from "../src/taskpane/stream";
import { REPLAY_MS, replayGap } from "../src/taskpane/replay";
import { readFileSync } from "node:fs";

describe("chat proxy", () => {
  it("forwards messages and stream, and ignores a client model or token cap", () => {
    const prepared = prepareChat(
      {
        messages: [{ role: "user", content: "hi" }],
        stream: true,
        model: "other",
        max_tokens: 9,
        apiKey: "from-the-browser",
      },
      { apiBase: "https://example.test/v1", apiKey: "server-side", model: "qwen3-next-80b-instruct" },
    );
    expect(prepared.ok).toBe(true);
    if (!prepared.ok) return;
    expect(prepared.url).toBe("https://example.test/v1/chat/completions");
    expect(prepared.headers.Authorization).toBe("Bearer server-side");
    expect(JSON.parse(prepared.body)).toEqual({
      model: "qwen3-next-80b-instruct",
      stream: true,
      max_tokens: MAX_TOKENS,
      messages: [{ role: "user", content: "hi" }],
    });
  });

  it("refuses to call upstream when the server has no key", () => {
    const prepared = prepareChat({ messages: [{ role: "user", content: "hi" }] }, { model: "qwen" });
    expect(prepared).toEqual({ ok: false, status: 503, error: "The model proxy is not configured." });
  });

  it("allows 120 requests an hour per address and says when to come back", () => {
    let now = 1_000;
    expect(RATE_LIMIT).toBe(120);
    const limiter = new RateLimit(RATE_LIMIT, 60 * 60 * 1000, () => now);
    for (let i = 0; i < 120; i++) expect(limiter.allow("10.0.0.1")).toBe(true);
    expect(limiter.allow("10.0.0.1")).toBe(false);
    now += 10 * 60 * 1000;
    expect(limiter.retryAfter("10.0.0.1")).toBe(50 * 60);
    now -= 10 * 60 * 1000;
    expect(limiter.allow("10.0.0.2")).toBe(true);
    now += 60 * 60 * 1000;
    expect(limiter.allow("10.0.0.1")).toBe(true);
    expect(clientAddress({ get: (name) => (name === "x-forwarded-for" ? "10.1.1.1, 10.2.2.2" : null) })).toBe(
      "10.1.1.1",
    );
  });
});

describe("program text", () => {
  it("drops a markdown fence and a think block without feeding them early", () => {
    expect(programText("```openui\nroot", false)).toBe("root");
    expect(programText("<think>planning</think>\nroot = Sheet(\"S\", [])\n```", true)).toBe(
      'root = Sheet("S", [])\n',
    );
    const partial = programText('root = Sheet("S", [])\n```', false);
    expect(partial.endsWith("`")).toBe(false);
    expect(programText('root = Sheet("S", [])\n```', true)).toBe('root = Sheet("S", [])\n');
  });

  it("spaces each recorded demo across about seven seconds", () => {
    for (const name of ["saas", "sales", "budget", "orders", "tour"]) {
      const chunks = JSON.parse(readFileSync(`demos/${name}.oui`, "utf8")) as string[];
      const total = replayGap(chunks.length) * (chunks.length - 1);
      expect(total).toBeGreaterThanOrEqual(6000);
      expect(total).toBeLessThanOrEqual(8000);
      expect(Math.abs(total - REPLAY_MS)).toBeLessThan(chunks.length);
    }
  });
});

describe("stream chat", () => {
  it("posts only messages and stream when the proxy holds the key", async () => {
    const seen = { url: "", authorization: null as string | null, body: "", called: false };
    const fetchImpl: typeof fetch = async (input, init) => {
      const headers = new Headers(init?.headers);
      seen.url = String(input);
      seen.authorization = headers.get("Authorization");
      seen.body = String(init?.body);
      seen.called = true;
      const encoder = new TextEncoder();
      return new Response(
        new ReadableStream({
          start(controller) {
            controller.enqueue(encoder.encode('data: {"choices":[{"delta":{"content":"root"}}]}\n\n'));
            controller.enqueue(encoder.encode("data: [DONE]\n\n"));
            controller.close();
          },
        }),
        { status: 200 },
      );
    };
    const text = await streamChat({ url: "/api/chat", messages: [{ role: "user", content: "hi" }] }, () => {}, fetchImpl);
    expect(seen.called).toBe(true);
    expect(seen.url).toBe("/api/chat");
    expect(seen.authorization).toBeNull();
    expect(JSON.parse(seen.body)).toEqual({
      stream: true,
      messages: [{ role: "user", content: "hi" }],
    });
    expect(text).toBe("root");
  });
});

describe("model errors", () => {
  it("tells a person what happened and when to retry, and that the sheet is unchanged", () => {
    const busy = friendlyError(new ModelError("rate limited", 429, 1800));
    expect(busy.title).toBe("The model is busy right now.");
    expect(busy.detail).toContain("Try again in about 30 minutes");
    expect(busy.detail).toContain("Nothing on the sheet changed");
    expect(friendlyError(new ModelError("offline", 0)).title).toBe("Could not reach the model.");
    expect(friendlyError(new ModelError("no key", 503)).title).toBe("The model is not set up on this server.");
  });

  it("turns a 429 response into a ModelError that carries Retry-After", async () => {
    const refuse = (async () => new Response("slow down", { status: 429, headers: { "Retry-After": "90" } })) as typeof fetch;
    const error = await streamChat({ url: "/api/chat", messages: [] }, () => undefined, refuse).catch((caught) => caught);
    expect(error).toBeInstanceOf(ModelError);
    expect(error).toMatchObject({ status: 429, retryAfter: 90 });
  });
});
