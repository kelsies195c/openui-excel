import { DailyCap, RateLimit, RATE_WINDOW_MS, clientAddress, liveLimits, prepareChat } from "../src/server/proxy";

/**
 * Production proxy. The key is the Worker secret OPENUI_LLM_API_KEY; base URL, model and the add-in
 * origin are vars.
 *
 * The live model is off unless OPENUI_LIVE is "1". When on: OPENUI_PER_HOUR requests per IP per hour
 * (default 20), OPENUI_PER_DAY for everyone per UTC day (default 300) and OPENUI_MAX_BYTES per
 * request body (default 150000). The per-IP count lives in this isolate. The daily count is kept in
 * the KV namespace OPENUI_QUOTA when it is bound (read then write, so two requests in the same
 * instant can both pass); without KV it is per isolate too.
 */
export interface Env {
  OPENUI_LLM_API_BASE?: string;
  OPENUI_LLM_API_KEY?: string;
  OPENUI_LLM_MODEL?: string;
  OPENUI_ALLOWED_ORIGIN?: string;
  OPENUI_LIVE?: string;
  OPENUI_PER_HOUR?: string;
  OPENUI_PER_DAY?: string;
  OPENUI_MAX_BYTES?: string;
  OPENUI_QUOTA?: {
    get(key: string): Promise<string | null>;
    put(key: string, value: string, options?: { expirationTtl?: number }): Promise<void>;
  };
  ASSETS?: { fetch(request: Request): Promise<Response> };
}

let limiter: RateLimit | null = null;
let daily: DailyCap | null = null;

function cors(origin: string): Headers {
  const headers = new Headers();
  if (origin) headers.set("Access-Control-Allow-Origin", origin);
  headers.set("Access-Control-Allow-Methods", "POST, OPTIONS");
  headers.set("Access-Control-Allow-Headers", "Content-Type");
  headers.set("Access-Control-Expose-Headers", "Retry-After, X-OpenUI-Live, X-OpenUI-Hour-Left, X-OpenUI-Day-Left");
  headers.set("Vary", "Origin");
  return headers;
}

function reply(body: string, status: number, headers: Headers): Response {
  return new Response(body, { status, headers });
}

/** Takes one request from today's shared budget and returns what is left, or -1 when none was left. */
async function takeDaily(env: Env, perDay: number): Promise<number> {
  if (env.OPENUI_QUOTA) {
    const key = `day:${new Date().toISOString().slice(0, 10)}`;
    const used = Number((await env.OPENUI_QUOTA.get(key)) ?? 0);
    if (used >= perDay) return -1;
    await env.OPENUI_QUOTA.put(key, String(used + 1), { expirationTtl: 2 * 86400 });
    return perDay - used - 1;
  }
  daily ??= new DailyCap(perDay);
  return daily.take() ? daily.remaining() : -1;
}

export default {
  async fetch(request: Request, env: Env): Promise<Response> {
    const allowed = env.OPENUI_ALLOWED_ORIGIN?.trim() || "";
    const headers = cors(allowed);
    const url = new URL(request.url);
    // As Pages' _worker.js, every other path is the static task pane.
    if (url.pathname !== "/api/chat") return env.ASSETS ? env.ASSETS.fetch(request) : reply("Not found", 404, headers);
    if (request.method === "OPTIONS") return new Response(null, { status: 204, headers });
    if (request.method !== "POST") return reply("POST only", 405, headers);
    const origin = request.headers.get("Origin");
    if (!allowed || origin !== allowed) return reply("Origin not allowed", 403, headers);
    const limits = liveLimits(env);
    headers.set("X-OpenUI-Live", limits.live ? "on" : "off");
    if (!limits.live) return reply("The live model is off on this demo.", 503, headers);
    const declared = Number(request.headers.get("Content-Length") ?? 0);
    if (declared > limits.maxBytes) return reply("Request too large", 413, headers);
    const ip = clientAddress(request.headers);
    limiter ??= new RateLimit(limits.perHour, RATE_WINDOW_MS);
    if (!limiter.allow(ip)) {
      headers.set("Retry-After", String(limiter.retryAfter(ip)));
      headers.set("X-OpenUI-Hour-Left", "0");
      return reply("Too many requests", 429, headers);
    }
    headers.set("X-OpenUI-Hour-Left", String(limiter.remaining(ip)));
    const text = await request.text();
    if (text.length > limits.maxBytes) return reply("Request too large", 413, headers);
    let raw: unknown;
    try {
      raw = JSON.parse(text);
    } catch {
      return reply("Expected JSON", 400, headers);
    }
    const prepared = prepareChat(raw, {
      apiBase: env.OPENUI_LLM_API_BASE,
      apiKey: env.OPENUI_LLM_API_KEY,
      model: env.OPENUI_LLM_MODEL,
    });
    if (!prepared.ok) return reply(prepared.error, prepared.status, headers);
    const left = await takeDaily(env, limits.perDay);
    if (left < 0) {
      headers.set("X-OpenUI-Day-Left", "0");
      return reply("The demo's model budget for today is used up.", 429, headers);
    }
    headers.set("X-OpenUI-Day-Left", String(left));
    const upstream = await fetch(prepared.url, {
      method: "POST",
      headers: prepared.headers,
      body: prepared.body,
    });
    const retry = upstream.headers.get("Retry-After");
    if (retry) headers.set("Retry-After", retry);
    const type = upstream.headers.get("Content-Type");
    if (type) headers.set("Content-Type", type);
    headers.set("Cache-Control", "no-store");
    return new Response(upstream.body, { status: upstream.status, headers });
  },
};
