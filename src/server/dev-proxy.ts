import type { IncomingMessage, ServerResponse } from "node:http";
import type { Plugin } from "vite";
import { RateLimit, prepareChat } from "./proxy";

function readBody(req: IncomingMessage): Promise<string> {
  return new Promise((resolve, reject) => {
    const chunks: Buffer[] = [];
    req.on("data", (chunk: Buffer) => chunks.push(chunk));
    req.on("end", () => resolve(Buffer.concat(chunks).toString("utf8")));
    req.on("error", reject);
  });
}

function chatEnv() {
  return {
    apiBase: process.env.OPENUI_LLM_API_BASE,
    apiKey: process.env.OPENUI_LLM_API_KEY,
    model: process.env.OPENUI_LLM_MODEL,
  };
}

/**
 * POST /api/chat on the dev server. The browser never sees the key.
 * In-memory rate limit: RATE_LIMIT (120) requests per IP per hour, for this process only.
 */
export function chatProxyPlugin(): Plugin {
  const limiter = new RateLimit();
  return {
    name: "openui-chat-proxy",
    configureServer(server) {
      server.middlewares.use((req, res, next) => {
        const path = req.url?.split("?")[0];
        if (path !== "/api/chat") {
          next();
          return;
        }
        void handle(req, res, limiter).catch(() => {
          if (!res.headersSent) res.statusCode = 502;
          res.end("The model proxy failed.");
        });
      });
    },
  };
}

async function handle(req: IncomingMessage, res: ServerResponse, limiter: RateLimit): Promise<void> {
  if (req.method === "OPTIONS") {
    res.statusCode = 204;
    res.end();
    return;
  }
  if (req.method !== "POST") {
    res.statusCode = 405;
    res.end("POST only");
    return;
  }
  const ip = req.socket.remoteAddress || "unknown";
  if (!limiter.allow(ip)) {
    res.statusCode = 429;
    res.setHeader("Retry-After", String(limiter.retryAfter(ip)));
    res.end("Too many requests");
    return;
  }
  let parsed: unknown;
  try {
    parsed = JSON.parse((await readBody(req)) || "{}");
  } catch {
    res.statusCode = 400;
    res.end("Expected JSON");
    return;
  }
  const prepared = prepareChat(parsed, chatEnv());
  if (!prepared.ok) {
    res.statusCode = prepared.status;
    res.end(prepared.error);
    return;
  }
  const upstream = await fetch(prepared.url, {
    method: "POST",
    headers: prepared.headers,
    body: prepared.body,
  });
  res.statusCode = upstream.status;
  const retry = upstream.headers.get("retry-after");
  if (retry) res.setHeader("Retry-After", retry);
  const type = upstream.headers.get("content-type");
  if (type) res.setHeader("Content-Type", type);
  res.setHeader("Cache-Control", "no-store");
  if (!upstream.body) {
    res.end();
    return;
  }
  const reader = upstream.body.getReader();
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    res.write(Buffer.from(value));
  }
  res.end();
}
