/**
 * Shared chat-proxy rules for the Vite dev server and the Cloudflare Worker.
 * The API key is added by the caller from its own environment. This module never reads or logs it.
 */

export const MAX_TOKENS = 4096;
/** Requests per IP per hour: enough for a judge to try a dozen prompts with follow-ups and fixes. */
export const RATE_LIMIT = 120;
export const RATE_WINDOW_MS = 60 * 60 * 1000;

const ROLES = new Set(["system", "user", "assistant"]);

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
