export interface ChatMessage {
  role: "system" | "user" | "assistant";
  content: string;
}

export interface HealError {
  message?: string;
  hint?: string;
  statementId?: string;
  severity?: string;
}

/** What a follow-up turn sends: the request, the data the program reads, and the program itself. */
export function followUpPrompt(request: string, program: string, data: string[] = []): string {
  return [
    request.trim(),
    ...data,
    "The sheet already shows this OpenUI program. Return only the statements that change or that are new.",
    "Keep each statement's name. Do not repeat unchanged statements. Do not use markdown.",
    program.trim(),
  ].join("\n\n");
}

/** What a sheet button's @ToAssistant sends: the message, the program, and how to answer. */
export function assistantPrompt(message: string, program: string, state: Record<string, unknown>, data: string[] = []): string {
  return [
    `A person clicked a button on the sheet. The button says: ${message.trim()}`,
    `Current values: ${JSON.stringify(state)}`,
    ...data,
    "Answer the person in plain text first: at most three short sentences, no markdown.",
    "A question gets an answer and nothing else: do not change the sheet, its values, or any $variable.",
    "Only when the button asks for a change (add, update, fix, plan), add the changed statements after the text, inside one block that starts with ```openui and ends with ```.",
    "The sheet shows this OpenUI program:",
    program.trim(),
  ].join("\n\n");
}

/** Split an assistant answer into the text for the pane and an optional OpenUI patch. */
export function splitReply(raw: string): { text: string; patch: string } {
  const cleaned = raw.replace(/<think>[\s\S]*?<\/think>\s*/g, "");
  const fence = /```[a-zA-Z-]*[ \t]*\r?\n([\s\S]*?)(```|$)/.exec(cleaned);
  if (!fence) return { text: cleaned.trim(), patch: "" };
  const text = `${cleaned.slice(0, fence.index)} ${cleaned.slice(fence.index + fence[0].length)}`.replace(/\s+/g, " ").trim();
  return { text, patch: fence[1].trim() };
}

/** What the demo server said is left of its live model budget, from the last call. Null when it did not say. */
export const quota: { live: string | null; hour: number | null; day: number | null } = { live: null, hour: null, day: null };

function readQuota(headers: Headers | undefined): void {
  const number = (name: string) => {
    const raw = headers?.get?.(name);
    return raw == null || raw === "" ? null : Number(raw);
  };
  quota.live = headers?.get?.("X-OpenUI-Live") ?? null;
  quota.hour = number("X-OpenUI-Hour-Left");
  quota.day = number("X-OpenUI-Day-Left");
}

/** A failed model call, with the HTTP status and how long to wait when the server said. */
export class ModelError extends Error {
  constructor(
    message: string,
    readonly status: number,
    readonly retryAfter: number | null = null,
  ) {
    super(message);
    this.name = "ModelError";
  }
}

export interface Friendly {
  title: string;
  detail: string;
}

function minutes(seconds: number): string {
  if (seconds < 90) return "in about a minute";
  return `in about ${Math.ceil(seconds / 60)} minutes`;
}

/** What to tell a person about a failed model call, including when to try again. */
export function friendlyError(error: unknown): Friendly {
  if (error instanceof ModelError) {
    if (error.status === 503 && quota.live === "off") {
      return {
        title: "The live model is off on this demo.",
        detail: "Play a recorded answer instead: the model's own reply to this prompt, saved earlier and streamed as it arrived. Or use your own model under Custom endpoint.",
      };
    }
    if (error.status === 429 && quota.day === 0) {
      return {
        title: "Today's model budget for this demo is used up.",
        detail: "Play a recorded answer instead, use your own model under Custom endpoint, or try again tomorrow (UTC).",
      };
    }
    if (error.status === 429) {
      const when = error.retryAfter ? minutes(error.retryAfter) : "in a minute";
      return {
        title: "The model is busy right now.",
        detail: `Too many requests reached the shared model. Nothing on the sheet changed. Try again ${when}, or play a demo, which needs no model.`,
      };
    }
    if (error.status === 503) {
      return {
        title: "The model is not set up on this server.",
        detail: "The demos still work. To use your own model, open Custom endpoint below.",
      };
    }
    if (error.status === 401 || error.status === 403) {
      return { title: "The model refused the key.", detail: "Check the key under Custom endpoint, then try again." };
    }
    if (error.status === 0) {
      return {
        title: "Could not reach the model.",
        detail: "Check the connection and try again in a few seconds. Nothing on the sheet changed.",
      };
    }
    return {
      title: `The model request failed (${error.status}).`,
      detail: "Nothing on the sheet changed. Try again in a minute.",
    };
  }
  const message = error instanceof Error ? error.message : String(error);
  return { title: "Something went wrong.", detail: message };
}

/** Office on the web blocks window.open. The add-in API is openBrowserWindow. */
export function openExternal(url: string): void {
  const office = (globalThis as { Office?: { context?: { ui?: { openBrowserWindow?: (url: string) => void } } } }).Office;
  const open = office?.context?.ui?.openBrowserWindow;
  if (typeof open === "function") {
    open(url);
    return;
  }
  if (typeof window !== "undefined" && typeof window.open === "function") window.open(url, "_blank", "noopener");
}

/** One follow-up, and only when the parser left a message and a hint. */
export function healRequest(errors: HealError[]): string | null {
  const actionable = errors.filter((error) => error.severity !== "warning" && error.message);
  if (actionable.length === 0) return null;
  const body = actionable.map((error) => ({
    message: error.message,
    hint: error.hint,
    statementId: error.statementId,
  }));
  return `The program has errors. Reply with only the OpenUI Lang statements that fix them.\n${JSON.stringify(body)}`;
}

export function takeEvents(buffer: string): { events: string[]; rest: string } {
  const parts = buffer.split(/\r?\n\r?\n/);
  const rest = parts.pop() ?? "";
  return { events: parts.filter((part) => part.trim().length > 0), rest };
}

/** One SSE event → the next piece of the program, or the end of the stream. */
export function deltaText(event: string): { text: string; done: boolean } {
  const data = event
    .split(/\r?\n/)
    .filter((line) => line.startsWith("data:"))
    .map((line) => line.slice(5).trim())
    .join("");
  if (!data) return { text: "", done: false };
  if (data === "[DONE]") return { text: "", done: true };
  try {
    const parsed = JSON.parse(data) as { choices?: { delta?: { content?: string | null } }[] };
    return { text: parsed.choices?.[0]?.delta?.content ?? "", done: false };
  } catch {
    return { text: "", done: false };
  }
}

/** Read an OpenAI-style event stream. No network of its own. */
export async function readSse(
  body: ReadableStream<Uint8Array>,
  onDelta: (text: string) => unknown,
): Promise<string> {
  const reader = body.getReader();
  const decoder = new TextDecoder();
  let pending = "";
  let program = "";
  for (;;) {
    let chunk: ReadableStreamReadResult<Uint8Array>;
    try {
      chunk = await reader.read();
    } catch {
      // A dropped connection mid-stream is a network failure, not a broken program.
      throw new ModelError("The model stream was cut off.", 0);
    }
    const { value, done } = chunk;
    pending += decoder.decode(value, { stream: !done });
    const taken = takeEvents(pending);
    pending = taken.rest;
    for (const event of taken.events) {
      const delta = deltaText(event);
      if (delta.done) return program;
      if (!delta.text) continue;
      program += delta.text;
      await onDelta(delta.text);
    }
    if (done) break;
  }
  const tail = deltaText(pending);
  if (tail.text) {
    program += tail.text;
    await onDelta(tail.text);
  }
  return program;
}

/**
 * The part of a model reply that is OpenUI Lang.
 * A leading fence or an unclosed think block stays out of the parser until it is finished.
 */
export function programText(raw: string, done: boolean): string {
  let text = raw.replace(/^\uFEFF/, "");
  text = text.replace(/<think>[\s\S]*?<\/think>\s*/g, "");
  const openThink = text.lastIndexOf("<think>");
  if (openThink !== -1) text = text.slice(0, openThink);
  const fence = /^```[a-zA-Z]*[ \t]*\r?\n/.exec(text);
  if (fence) text = text.slice(fence[0].length);
  else if (text.startsWith("```")) return "";
  if (done) return text.replace(/```[ \t]*$/, "");
  return text.replace(/```[ \t]*$/, "").replace(/`{1,2}$/, "");
}

export async function streamChat(
  input: { url: string; apiKey?: string; model?: string; messages: ChatMessage[] },
  onDelta: (text: string) => unknown,
  fetchImpl: typeof fetch = fetch,
): Promise<string> {
  const headers: Record<string, string> = { "Content-Type": "application/json" };
  if (input.apiKey) headers.Authorization = `Bearer ${input.apiKey}`;
  const payload = input.apiKey
    ? { model: input.model, stream: true, messages: input.messages }
    : { stream: true, messages: input.messages };
  let response: Response;
  try {
    response = await fetchImpl(input.url, {
      method: "POST",
      headers,
      body: JSON.stringify(payload),
    });
  } catch {
    throw new ModelError("Could not reach the model.", 0);
  }
  if (!input.apiKey) readQuota(response.headers);
  if (!response.ok || !response.body) {
    const wait = Number(response.headers?.get?.("Retry-After"));
    throw new ModelError(
      `The model request failed (${response.status}).`,
      response.status,
      Number.isFinite(wait) && wait > 0 ? wait : null,
    );
  }
  return readSse(response.body, onDelta);
}
