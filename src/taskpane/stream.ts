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

/** What a follow-up turn sends: the request, plus the program already on the sheet. */
export function followUpPrompt(request: string, program: string): string {
  return [
    request.trim(),
    "The sheet already shows this OpenUI program. Return only the statements that change or that are new.",
    "Keep each statement's name. Do not repeat unchanged statements. Do not use markdown.",
    program.trim(),
  ].join("\n\n");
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
  const actionable = errors.filter((error) => error.severity !== "warning" && error.message && error.hint);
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
    const { value, done } = await reader.read();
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
  const response = await fetchImpl(input.url, {
    method: "POST",
    headers,
    body: JSON.stringify(payload),
  });
  if (!response.ok || !response.body) {
    throw new Error(`The model request failed (${response.status}).`);
  }
  return readSse(response.body, onDelta);
}
