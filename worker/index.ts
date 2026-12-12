import { RateLimit, clientAddress, prepareChat } from "../src/server/proxy";

/**
 * Production proxy. The key is the Worker secret OPENUI_LLM_API_KEY.
 * Base URL, model, and the add-in origin are vars.
 *
 * The rate limit map lives in this isolate. A different isolate has its own count.
 * Do not treat it as a global quota.
 */
export interface Env {
  OPENUI_LLM_API_BASE?: string;
  OPENUI_LLM_API_KEY?: string;
  OPENUI_LLM_MODEL?: string;
  OPENUI_ALLOWED_ORIGIN?: string;
  ASSETS?: { fetch(request: Request): Promise<Response> };
}

const limiter = new RateLimit();

function cors(origin: string): Headers {
  const headers = new Headers();
  if (origin) headers.set("Access-Control-Allow-Origin", origin);
  headers.set("Access-Control-Allow-Methods", "POST, OPTIONS");
  headers.set("Access-Control-Allow-Headers", "Content-Type");
  headers.set("Vary", "Origin");
  return headers;
}

function reply(body: string, status: number, headers: Headers): Response {
  return new Response(body, { status, headers });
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
    const ip = clientAddress(request.headers);
    if (!limiter.allow(ip)) {
      headers.set("Retry-After", String(limiter.retryAfter(ip)));
      headers.set("Access-Control-Expose-Headers", "Retry-After");
      return reply("Too many requests", 429, headers);
    }
    let raw: unknown;
    try {
      raw = await request.json();
    } catch {
      return reply("Expected JSON", 400, headers);
    }
    const prepared = prepareChat(raw, {
      apiBase: env.OPENUI_LLM_API_BASE,
      apiKey: env.OPENUI_LLM_API_KEY,
      model: env.OPENUI_LLM_MODEL,
    });
    if (!prepared.ok) return reply(prepared.error, prepared.status, headers);
    const upstream = await fetch(prepared.url, {
      method: "POST",
      headers: prepared.headers,
      body: prepared.body,
    });
    const retry = upstream.headers.get("Retry-After");
    if (retry) {
      headers.set("Retry-After", retry);
      headers.set("Access-Control-Expose-Headers", "Retry-After");
    }
    const type = upstream.headers.get("Content-Type");
    if (type) headers.set("Content-Type", type);
    headers.set("Cache-Control", "no-store");
    return new Response(upstream.body, { status: upstream.status, headers });
  },
};
