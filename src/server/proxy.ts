/**
 * Shared chat-proxy rules for the Vite dev server and the Cloudflare Worker.
 * The API key is added by the caller from its own environment. This module never reads or logs it.
 */

export const MAX_TOKENS = 4096;
/** Requests per IP per hour: enough for a judge to try a dozen prompts with follow-ups and fixes. */
export const RATE_LIMIT = 120;
export const RATE_WINDOW_MS = 60 * 60 * 1000;

const ROLES = new Set(["system", "user", "assistant"]);

/**
 * Limits for the public demo. The live model is off unless OPENUI_LIVE is "1" or "true"; when it is
 * on, each IP gets `perHour` requests an hour, everyone together gets `perDay` a UTC day, and a
 * request body may be at most `maxBytes`.
 */
export interface LiveLimits {
  live: boolean;
  perHour: number;
  perDay: number;
  maxBytes: number;
}

export const LIVE_DEFAULTS = { perHour: 20, perDay: 300, maxBytes: 150_000 };

export function liveLimits(env: { OPENUI_LIVE?: string; OPENUI_PER_HOUR?: string; OPENUI_PER_DAY?: string; OPENUI_MAX_BYTES?: string }): LiveLimits {
  const count = (raw: string | undefined, fallback: number) => {
    const value = Number(raw);
    return Number.isInteger(value) && value > 0 ? value : fallback;
  };
  return {
    live: /^(1|true)$/i.test(env.OPENUI_LIVE?.trim() ?? ""),
    perHour: count(env.OPENUI_PER_HOUR, LIVE_DEFAULTS.perHour),
    perDay: count(env.OPENUI_PER_DAY, LIVE_DEFAULTS.perDay),
    maxBytes: count(env.OPENUI_MAX_BYTES, LIVE_DEFAULTS.maxBytes),
  };
}

/** Requests across all IPs in one UTC day. Kept in memory, so it counts one isolate or process. */
export class DailyCap {
  private day = "";
  private used = 0;

  constructor(
    private limit: number,
    private now: () => number = () => Date.now(),
  ) {}

  /** Takes one request if any are left today. */
  take(): boolean {
    const today = new Date(this.now()).toISOString().slice(0, 10);
    if (today !== this.day) {
      this.day = today;
      this.used = 0;
    }
    if (this.used >= this.limit) return false;
    this.used += 1;
    return true;
  }

  remaining(): number {
    const today = new Date(this.now()).toISOString().slice(0, 10);
    return today === this.day ? Math.max(0, this.limit - this.used) : this.limit;
  }
}

export interface ChatEnv {
  apiBase?: string;
  apiKey?: string;
  model?: string;
}

export interface PreparedChat {
  ok: true;
  url: string;
  headers: Record<string, string>;
  body: string;
}

export interface ProxyError {
  ok: false;
  status: number;
  error: string;
}

export class RateLimit {
  private hits = new Map<string, number[]>();

  constructor(
    private limit = RATE_LIMIT,
    private windowMs = RATE_WINDOW_MS,
    private now: () => number = () => Date.now(),
  ) {}

  /** Requests this IP has left in the window. */
  remaining(ip: string): number {
    const at = this.now();
    return Math.max(0, this.limit - (this.hits.get(ip) ?? []).filter((time) => at - time < this.windowMs).length);
  }

  allow(ip: string): boolean {
    const at = this.now();
    const recent = (this.hits.get(ip) ?? []).filter((time) => at - time < this.windowMs);
    if (recent.length >= this.limit) {
      this.hits.set(ip, recent);
      return false;
    }
    recent.push(at);
    this.hits.set(ip, recent);
    return true;
  }

  /** Seconds until this IP may send again, for the Retry-After header. 0 when it may now. */
  retryAfter(ip: string): number {
    const at = this.now();
    const recent = (this.hits.get(ip) ?? []).filter((time) => at - time < this.windowMs);
    if (recent.length < this.limit) return 0;
    const oldest = Math.min(...recent);
    return Math.max(1, Math.ceil((oldest + this.windowMs - at) / 1000));
  }
}

/** First address in X-Forwarded-For, otherwise the platform's connecting IP. */
export function clientAddress(headers: { get(name: string): string | null }): string {
  const forwarded = headers.get("x-forwarded-for");
  if (forwarded) {
    const first = forwarded.split(",")[0]?.trim();
    if (first) return first;
  }
  return headers.get("cf-connecting-ip") || "unknown";
}

/** Keep messages and stream. The model and the token cap come from the server. */
export function prepareChat(raw: unknown, env: ChatEnv): PreparedChat | ProxyError {
  if (!env.apiBase?.trim() || !env.apiKey || !env.model?.trim()) {
    return { ok: false, status: 503, error: "The model proxy is not configured." };
  }
  if (!raw || typeof raw !== "object" || Array.isArray(raw)) {
    return { ok: false, status: 400, error: "Expected a JSON object." };
  }
  const record = raw as Record<string, unknown>;
  if (!Array.isArray(record.messages) || record.messages.length === 0) {
    return { ok: false, status: 400, error: "messages is required." };
  }
  if (record.messages.length > 40) return { ok: false, status: 400, error: "Too many messages." };
  const messages: { role: string; content: string }[] = [];
  for (const item of record.messages) {
    if (!item || typeof item !== "object") {
      return { ok: false, status: 400, error: "Each message needs a role and content." };
    }
    const message = item as Record<string, unknown>;
    if (typeof message.role !== "string" || !ROLES.has(message.role)) {
      return { ok: false, status: 400, error: "Unsupported message role." };
    }
    if (typeof message.content !== "string") {
      return { ok: false, status: 400, error: "Message content must be a string." };
    }
    if (message.content.length > 100_000) return { ok: false, status: 400, error: "A message is too long." };
    messages.push({ role: message.role, content: message.content });
  }
  const base = env.apiBase.trim().replace(/\/$/, "");
  const url = base.endsWith("/chat/completions") ? base : `${base}/chat/completions`;
  return {
    ok: true,
    url,
    headers: {
      "Content-Type": "application/json",
      Authorization: `Bearer ${env.apiKey}`,
    },
    body: JSON.stringify({
      model: env.model.trim(),
      stream: record.stream !== false,
      max_tokens: MAX_TOKENS,
      messages,
    }),
  };
}
